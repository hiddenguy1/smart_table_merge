import argparse
import json
import logging
import re
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

from openpyxl import load_workbook

logger = logging.getLogger(__name__)

DATE_PATTERN = re.compile(r"^\d{4}-\d{2}-\d{2}$")
# 支持的文本日期格式：
#   2024年1月31日 / 2024年01月31日 / 2024年1月（无日则补01）
#   2024/01/31 / 2024/1/31 / 2024.01.31 / 2024.1.31
#   2024-1-31 (非零填充)
#   24/01/31 / 24.01.31 (2位年份，视为20xx)
#   1/31/2024 / 01/31/2024 (美式 M/D/Y)
DATE_TEXT_PATTERNS = [
    re.compile(r"^(\d{4})年(\d{1,2})月(\d{1,2})日?$"),
    re.compile(r"^(\d{4})年(\d{1,2})月$"),
    re.compile(r"^(\d{4})[/.\-](\d{1,2})[/.\-](\d{1,2})$"),
    re.compile(r"^(\d{4})[/.\-](\d{1,2})$"),
]
# 需要特殊处理的格式（2位年份、美式）
_DATE_2DIGIT_YEAR = re.compile(r"^(\d{2})[/.\-](\d{1,2})[/.\-](\d{1,2})$")
_DATE_US_FORMAT = re.compile(r"^(\d{1,2})/(\d{1,2})/(\d{4})$")
YEAR_PATTERN = re.compile(r"(20\d{2})")
PRIMARY_KEY_CN = "客户编号"
PRIMARY_KEY_INTERNAL = "customer_id"
PRIMARY_KEY_ALIASES = {"客户编号", "客户号", "CustomerID", "customer_id", "客户代码"}
PRIMARY_KEY_FALLBACK_CN = "分行号"
PRIMARY_KEY_FALLBACK_ALIASES = {"分行号", "分行编号", "分行代码", "branch_id", "BranchID", "分行ID"}
INVALID_CUSTOMER_ID_TEXTS = {
    "-",
    "—",
    "nan",
    "none",
    "null",
    "n/a",
    "na",
    "#n/a",
    "合计",
    "总计",
    "小计",
    "汇总",
    "备注",
    "说明",
    "注",
    "合并",
}


def normalize_text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, float):
        import math
        if math.isnan(value) or math.isinf(value):
            return ""
    if isinstance(value, datetime):
        value = value.strftime("%Y-%m-%d")
    elif isinstance(value, date):
        value = value.strftime("%Y-%m-%d")
    text = str(value).strip()
    text = re.sub(r"\s+", "", text)
    return text


def as_json_value(value: object) -> object:
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, date):
        return value.strftime("%Y-%m-%d")
    return value


def is_date_text(value: object) -> bool:
    text = normalize_text(value)
    if not text:
        return False
    if DATE_PATTERN.match(text):
        return True
    if any(p.match(text) for p in DATE_TEXT_PATTERNS):
        return True
    if _DATE_2DIGIT_YEAR.match(text):
        return True
    if _DATE_US_FORMAT.match(text):
        return True
    return False


def normalize_customer_id(value: object) -> str:
    """将客户编号标准化为字符串，正确处理 Excel 浮点数和 pandas NaN。"""
    if value is None:
        return ""
    if isinstance(value, float):
        import math
        if math.isnan(value) or math.isinf(value):
            return ""
        if value == int(value):
            int_val = int(value)
            if abs(value) >= 1e15:
                logger.debug("主键 '%s' 为大数值浮点数，可能存在精度丢失", int_val)
            return str(int_val)
        return str(value)
    text = str(value).strip()
    if re.match(r"^\d+\.0$", text):
        text = text[:-2]
    # 处理科学计数法字符串（如 "3.10101199001E+17"）
    if re.match(r"^[\d.]+[eE][+\-]?\d+$", text):
        try:
            text = str(int(float(text)))
        except (ValueError, OverflowError):
            pass
    return text


def is_valid_customer_id(value: object) -> bool:
    """判断是否为有效的客户编号。"""
    if value is None:
        return False
    text = normalize_customer_id(value)
    if not text:
        return False
    lower = text.lower()
    if lower in INVALID_CUSTOMER_ID_TEXTS:
        return False
    if len(text) < 2:
        return False
    # 客户编号至少应包含数字或英文字母，避免把“合计/备注”等文本行当成主键。
    if not re.search(r"[A-Za-z0-9]", text):
        return False
    return True


def to_date_text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    text = normalize_text(value)
    if not text:
        return ""
    if DATE_PATTERN.match(text):
        return text
    for p in DATE_TEXT_PATTERNS:
        m = p.match(text)
        if not m:
            continue
        groups = m.groups()
        year = int(groups[0])
        month = int(groups[1])
        day = int(groups[2]) if len(groups) >= 3 else 1
        try:
            return date(year, month, day).strftime("%Y-%m-%d")
        except ValueError:
            return text
    # 2位年份: 24/01/31 → 2024-01-31
    m = _DATE_2DIGIT_YEAR.match(text)
    if m:
        year = 2000 + int(m.group(1))
        month = int(m.group(2))
        day = int(m.group(3))
        try:
            return date(year, month, day).strftime("%Y-%m-%d")
        except ValueError:
            return text
    # 美式格式: 1/31/2024 → 2024-01-31
    m = _DATE_US_FORMAT.match(text)
    if m:
        month = int(m.group(1))
        day = int(m.group(2))
        year = int(m.group(3))
        try:
            return date(year, month, day).strftime("%Y-%m-%d")
        except ValueError:
            return text
    return text


def uniq_name(name: str, used: Dict[str, int]) -> str:
    n = normalize_text(name) or "字段"
    if n not in used:
        used[n] = 1
        return n
    used[n] += 1
    return f"{n}_{used[n]}"


_UNIQ_TAIL_NUM = re.compile(r"_(\d+)$")


def canonical_field_merge_key(field: str) -> str:
    """将 uniq_name 产生的 xxx_2、xxx_3 归并到语义键 xxx；保留 xxx_2024 年份后缀不走此规则。"""
    if not field or field == PRIMARY_KEY_INTERNAL:
        return field
    m = _UNIQ_TAIL_NUM.search(field)
    if not m:
        return field
    n_str = m.group(1)
    # 带前导零的后缀（如 _001）视为用户自定义编号，不当作去重后缀处理
    if len(n_str) > 1 and n_str.startswith("0"):
        return field
    n = int(n_str)
    if 1900 <= n <= 2099:
        return field
    return field[: m.start()]


def _value_nonempty(v: object) -> bool:
    if v is None:
        return False
    if isinstance(v, str) and not str(v).strip():
        return False
    return True


def _normalize_compare_value(v: object) -> str:
    """标准化值用于比较：统一数字和字符串格式，去除空白。"""
    if v is None:
        return ""
    if isinstance(v, (int, float)):
        return str(v)
    text = str(v).strip()
    # 统一数字格式：去除末尾的 .0
    if re.match(r"^\d+\.0+$", text):
        text = text.split(".")[0]
    return text


def _format_value_for_display(v: object) -> str:
    """把单元格值格式化为可读字符串，用于同主键冲突时的内联展示。"""
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float):
        import math
        if math.isnan(v) or math.isinf(v):
            return ""
        if v == int(v):
            return str(int(v))
        return str(v)
    return str(v).strip()


def _resolve_intra_file_cell_conflicts(
    merged: Dict[str, Dict[str, object]],
    cell_log: Dict[str, Dict[str, List[Tuple[int, object]]]],
) -> None:
    """单文件解析完后，把同主键同字段出现多个不同值的单元格归并展示。

    - 只出现一次：保持 last-write-wins 结果不动
    - 多次出现且所有非空值等价：保留任意一个非空值
    - 多次出现且非空值有差异：拼成 "v1(行N)；v2(行M)" 字符串写回 merged
    """
    for cid, fields in cell_log.items():
        if cid not in merged:
            continue
        for h, entries in fields.items():
            if len(entries) <= 1:
                continue
            nonempty = [(r, v) for r, v in entries if _value_nonempty(v)]
            if len(nonempty) <= 1:
                merged[cid][h] = nonempty[0][1] if nonempty else None
                continue
            normalized = {_normalize_compare_value(v) for _, v in nonempty}
            if len(normalized) == 1:
                merged[cid][h] = nonempty[0][1]
                continue
            parts = [f"{_format_value_for_display(v)}(行{r})" for r, v in nonempty]
            merged[cid][h] = "；".join(parts)


def collapse_uniq_duplicate_row_fields(row: Dict[str, object]) -> None:
    """原地处理重复的 uniq 后缀列名。
    - 值全部相同（或只有一个有值）：合并为单一字段
    - 值不同：保留所有原始字段名，不合并
    """
    buckets: Dict[str, List[Tuple[str, object]]] = defaultdict(list)
    for k, v in list(row.items()):
        if k == PRIMARY_KEY_INTERNAL:
            continue
        buckets[canonical_field_merge_key(k)].append((k, v))

    for canon, pairs in buckets.items():
        if len(pairs) == 1:
            sole_k, sole_v = pairs[0]
            if sole_k != canon:
                row[canon] = sole_v
                del row[sole_k]
            continue

        # 提取所有非空值
        nonempty_pairs = [(k, v) for k, v in pairs if _value_nonempty(v)]

        if len(nonempty_pairs) <= 1:
            # 最多一个有值，直接合并
            merged_val = nonempty_pairs[0][1] if nonempty_pairs else pairs[-1][1]
            row[canon] = merged_val
            for kk, _ in pairs:
                if kk != canon:
                    del row[kk]
            continue

        # 检查所有非空值是否相同
        normalized_values = {_normalize_compare_value(v) for _, v in nonempty_pairs}
        if len(normalized_values) == 1:
            # 值全部相同，合并为单一字段
            merged_val = nonempty_pairs[0][1]
            row[canon] = merged_val
            for kk, _ in pairs:
                if kk != canon:
                    del row[kk]
            continue

        # 值不同，保留所有原始字段名
        # 如果 canon 本身不在 pairs 中，需要将第一个字段重命名为 canon
        # 以保持字段命名的一致性
        canon_present = any(k == canon for k, _ in pairs)
        if not canon_present:
            # 按字母顺序排序，第一个作为 canon
            sorted_pairs = sorted(pairs, key=lambda kv: kv[0])
            first_k, first_v = sorted_pairs[0]
            row[canon] = first_v
            del row[first_k]
            # 其余字段保持原名


def extract_years_from_filename(file_name: str) -> List[str]:
    years = YEAR_PATTERN.findall(str(file_name))
    result: List[str] = []
    seen = set()
    for y in years:
        if y not in seen:
            seen.add(y)
            result.append(y)
    return result


def detect_primary_key(files: List[Path]) -> Tuple[str, set]:
    """扫描所有文件的前5行，自动判断主键类型。
    规则：
      - 所有文件都包含"客户编号"相关别名 → 返回 ("客户编号", PRIMARY_KEY_ALIASES)
      - 所有文件都包含"分行号"相关别名 → 返回 ("分行号", PRIMARY_KEY_FALLBACK_ALIASES)
      - 以上都不满足 → 报错
    """
    has_customer = True
    has_branch = True
    for f in files:
        wb = load_workbook(f, data_only=True, read_only=True)
        try:
            ws = wb.active
            file_has_customer = False
            file_has_branch = False
            for row in ws.iter_rows(min_row=1, max_row=5, values_only=True):
                for v in row:
                    text = normalize_text(v)
                    if any(alias in text for alias in PRIMARY_KEY_ALIASES):
                        file_has_customer = True
                    if any(alias in text for alias in PRIMARY_KEY_FALLBACK_ALIASES):
                        file_has_branch = True
            if not file_has_customer:
                has_customer = False
            if not file_has_branch:
                has_branch = False
        finally:
            wb.close()

    if has_customer:
        return PRIMARY_KEY_CN, PRIMARY_KEY_ALIASES
    if has_branch:
        return PRIMARY_KEY_FALLBACK_CN, PRIMARY_KEY_FALLBACK_ALIASES
    raise ValueError(
        "无法确定主键类型。请确保所有文件都包含'客户编号'或都包含'分行号'。"
    )


def collect_input_files(inputs: Sequence[str]) -> List[Path]:
    files: List[Path] = []
    for raw in inputs:
        p = Path(raw)
        if p.is_dir():
            files.extend(sorted(p.glob("*.xlsx")))
        elif "*" in raw or "?" in raw:
            files.extend(sorted(Path().glob(raw)))
        elif p.exists():
            files.append(p)

    out: List[Path] = []
    seen = set()
    for f in files:
        rp = f.resolve()
        if rp.name.startswith("~$"):
            continue
        if rp not in seen:
            seen.add(rp)
            out.append(f)
    return out


def detect_table_type(path_or_df, key_aliases: Optional[set] = None) -> str:
    """检测表类型。接受 Path 或 pandas DataFrame。"""
    if isinstance(path_or_df, Path) or isinstance(path_or_df, str):
        wb = load_workbook(path_or_df, data_only=True)
        try:
            ws = wb.active
            customer_col = _find_customer_col(ws, ws.max_row, ws.max_column, key_aliases=key_aliases)
            for r in range(1, min(6, ws.max_row) + 1):
                date_hits = 0
                c = 1
                while c <= ws.max_column:
                    if c == customer_col:
                        c += 1
                        continue
                    val = ws.cell(r, c).value
                    merge_width = 1
                    # 考虑合并单元格：非主单元格取主单元格的值，宽度计入 date_hits
                    for rg in ws.merged_cells.ranges:
                        if rg.min_row <= r <= rg.max_row and rg.min_col <= c <= rg.max_col:
                            if rg.min_row == r:
                                val = ws.cell(rg.min_row, rg.min_col).value
                                merge_width = rg.max_col - rg.min_col + 1
                            break
                    if is_date_text(val):
                        date_hits += merge_width
                    c += merge_width
                if date_hits >= 2:
                    # 排除数据行误判：如果主键列有有效客户编号，说明是数据行而非日期表头行
                    pk_val = ws.cell(r, customer_col).value
                    if is_valid_customer_id(pk_val):
                        continue
                    return "multi"
            return "simple"
        finally:
            wb.close()
    else:
        df = path_or_df
        customer_col = _find_customer_col(df, len(df) - 1, len(df.columns) - 1, is_df=True, key_aliases=key_aliases)
        for r in range(min(6, len(df))):
            date_hits = 0
            for c in range(len(df.columns)):
                if c == customer_col:
                    continue
                if is_date_text(df.iat[r, c]):
                    date_hits += 1
            if date_hits >= 2:
                pk_val = df.iat[r, customer_col]
                if is_valid_customer_id(pk_val):
                    continue
                return "multi"
        return "simple"


def _find_customer_col(ws_or_df, max_row: int, max_col: int, *, is_df: bool = False, key_aliases: Optional[set] = None) -> int:
    """自动检测客户编号列。返回 1-based 列号(openpyxl) 或 0-based 索引(df)。"""
    aliases = key_aliases if key_aliases is not None else PRIMARY_KEY_ALIASES
    if is_df:
        row_start, row_end = 0, min(5, max_row + 1)
        col_start, col_end = 0, max_col + 1
    else:
        row_start, row_end = 1, min(5, max_row) + 1
        col_start, col_end = 1, max_col + 1
    for r in range(row_start, row_end):
        for c in range(col_start, col_end):
            if is_df:
                val = ws_or_df.iat[r, c]
            else:
                val = ws_or_df.cell(r, c).value
            text = normalize_text(val)
            if any(alias in text for alias in aliases):
                return c
    return 0 if is_df else 1


def _find_simple_header_row(ws_or_df, max_row: int, max_col: int, *, is_df: bool = False) -> int:
    """检测 simple 表表头所在行。"""
    if is_df:
        row_start, row_end = 0, min(10, max_row + 1)
        col_start, col_end = 0, max_col + 1
        default_row = 0
    else:
        row_start, row_end = 1, min(10, max_row) + 1
        col_start, col_end = 1, max_col + 1
        default_row = 1

    for r in range(row_start, row_end):
        row_texts: List[str] = []
        for c in range(col_start, col_end):
            if is_df:
                val = ws_or_df.iat[r, c]
            else:
                val = ws_or_df.cell(r, c).value
            row_texts.append(normalize_text(val))
        non_empty = [text for text in row_texts if text]
        if any(any(alias in text for alias in PRIMARY_KEY_ALIASES) for text in non_empty):
            return r
    return default_row


def _build_merged_anchor_map(ws, header_end_row: int) -> Dict[Tuple[int, int], Tuple[int, int]]:
    anchor_map: Dict[Tuple[int, int], Tuple[int, int]] = {}
    for rg in ws.merged_cells.ranges:
        if rg.min_row > header_end_row:
            continue
        row_end = min(rg.max_row, header_end_row)
        anchor = (rg.min_row, rg.min_col)
        for r in range(rg.min_row, row_end + 1):
            for c in range(rg.min_col, rg.max_col + 1):
                anchor_map[(r, c)] = anchor
    return anchor_map


def _build_pk_vertical_merge_map(ws, customer_col: int, data_start_row: int) -> Dict[int, object]:
    """构建数据区域主键列的纵向合并映射：行号 -> 锚点单元格值。

    处理"同一客户多行明细、主键列合并显示"的常见银行报表格式。
    """
    pk_value_by_row: Dict[int, object] = {}
    for rg in ws.merged_cells.ranges:
        if rg.min_col != customer_col or rg.max_col != customer_col:
            continue
        if rg.max_row < data_start_row:
            continue
        anchor_value = ws.cell(rg.min_row, rg.min_col).value
        if anchor_value is None:
            continue
        start = max(rg.min_row, data_start_row)
        for r in range(start, rg.max_row + 1):
            pk_value_by_row[r] = anchor_value
    return pk_value_by_row


def _read_pk_cell(ws, row: int, customer_col: int, pk_merge_map: Dict[int, object]) -> object:
    val = ws.cell(row, customer_col).value
    if val is None and row in pk_merge_map:
        return pk_merge_map[row]
    return val


def _get_effective_cell_text(ws, row: int, col: int, anchor_map: Dict[Tuple[int, int], Tuple[int, int]]) -> str:
    anchor = anchor_map.get((row, col))
    if anchor:
        return normalize_text(ws.cell(anchor[0], anchor[1]).value)
    return normalize_text(ws.cell(row, col).value)


def _row_has_horizontal_merge(ws, row: int, customer_col: int) -> bool:
    for rg in ws.merged_cells.ranges:
        if rg.min_row <= row <= rg.max_row and rg.max_col > rg.min_col:
            if not (rg.min_col == customer_col and rg.max_col == customer_col):
                return True
    return False


def _find_header_start_row_ws(ws, header_bottom_row: int, customer_col: int, max_scan_back: int = 6) -> int:
    """向上探测多行表头的起始行。"""
    start_row = header_bottom_row
    lower_bound = max(1, header_bottom_row - max_scan_back)
    for r in range(header_bottom_row - 1, lower_bound - 1, -1):
        non_empty = sum(
            1
            for c in range(1, ws.max_column + 1)
            if c != customer_col and normalize_text(ws.cell(r, c).value)
        )
        if non_empty == 0:
            break
        if non_empty == 1 and not _row_has_horizontal_merge(ws, r, customer_col):
            break
        start_row = r
    return start_row


def _collect_header_path_ws(
    ws,
    col: int,
    start_row: int,
    end_row: int,
    anchor_map: Dict[Tuple[int, int], Tuple[int, int]],
) -> List[str]:
    path: List[str] = []
    for r in range(start_row, end_row + 1):
        value = _get_effective_cell_text(ws, r, col, anchor_map)
        if value and (not path or path[-1] != value):
            path.append(value)
    return path


def _normalize_multi_header_path(raw_path: List[str], date_text: str, metric_text: str) -> List[str]:
    parent_segments = [seg for seg in raw_path
                       if seg and seg != date_text and seg != metric_text and not is_date_text(seg)]
    path = parent_segments[:]
    if date_text:
        path.append(date_text)
    if metric_text:
        path.append(metric_text)
    return path or [date_text, metric_text]


def _normalize_base_header_path(raw_path: List[str], leaf_name: str) -> List[str]:
    path = [seg for seg in raw_path if seg]
    if not path:
        return ["基础信息", leaf_name]
    path[-1] = leaf_name
    if len(path) == 1:
        return ["基础信息", path[0]]
    return path


def _resolve_schema_header_path(header_path: List[str], new_field: str, kind: str) -> List[str]:
    if header_path:
        if kind == "date_metric":
            return list(header_path)
        new_path = list(header_path)
        new_path[-1] = new_field
        return new_path
    return split_field_to_path(new_field)


def parse_multi_table(path: Path, key_aliases: Optional[set] = None) -> Tuple[Dict[str, Dict[str, object]], List[str], Dict[str, object]]:
    wb = load_workbook(path, data_only=True)
    try:
        ws = wb.active

        customer_col = _find_customer_col(ws, ws.max_row, ws.max_column, key_aliases=key_aliases)

        # 提前构建 anchor_map 以正确处理合并单元格的日期检测
        temp_anchor_map = _build_merged_anchor_map(ws, min(6, ws.max_row))
        date_row = None
        for r in range(1, min(6, ws.max_row) + 1):
            hits = 0
            for c in range(1, ws.max_column + 1):
                if c == customer_col:
                    continue
                val = _get_effective_cell_text(ws, r, c, temp_anchor_map)
                if is_date_text(val):
                    hits += 1
            if hits >= 2:
                date_row = r
                break
        if date_row is None:
            date_row = 2
        metric_row = min(date_row + 1, ws.max_row)
        data_start_row = metric_row + 1
        header_start_row = _find_header_start_row_ws(ws, date_row, customer_col)
        anchor_map = _build_merged_anchor_map(ws, metric_row)

        header_used: Dict[str, int] = {}
        col_to_header: Dict[int, str] = {}
        raw_header_path_by_col: Dict[int, List[str]] = {}
        for c in range(1, ws.max_column + 1):
            if c == customer_col:
                continue
            # 使用 effective cell text 处理合并单元格
            date_text = to_date_text(_get_effective_cell_text(ws, date_row, c, anchor_map))
            metric_text = normalize_text(_get_effective_cell_text(ws, metric_row, c, anchor_map))
            if not date_text:
                # 混合表中无日期的 base 列，保留为 simple 列
                base_name = metric_text or normalize_text(_get_effective_cell_text(ws, date_row, c, anchor_map))
                if not base_name:
                    continue
                h = uniq_name(base_name, header_used)
                col_to_header[c] = h
                raw_header_path_by_col[c] = [base_name]
                continue
            if not metric_text:
                metric_text = "指标"
            raw_header_path = _collect_header_path_ws(ws, c, header_start_row, metric_row, anchor_map)
            raw_header_path = _normalize_multi_header_path(raw_header_path, date_text, metric_text)
            h = uniq_name(f"{date_text}__{metric_text}", header_used)
            col_to_header[c] = h
            raw_header_path_by_col[c] = raw_header_path

        merged: Dict[str, Dict[str, object]] = {}
        cell_log: Dict[str, Dict[str, List[Tuple[int, object]]]] = defaultdict(lambda: defaultdict(list))
        dup_warned: set = set()
        pk_merge_map = _build_pk_vertical_merge_map(ws, customer_col, data_start_row)
        for r in range(data_start_row, ws.max_row + 1):
            cid_raw = _read_pk_cell(ws, r, customer_col, pk_merge_map)
            if not is_valid_customer_id(cid_raw):
                continue
            cid = normalize_customer_id(cid_raw)
            if cid in merged and cid not in dup_warned:
                logger.warning("主键 '%s' 在本表重复出现(行 %d)，差异字段将按行号合并展示", cid, r)
                dup_warned.add(cid)
            row = merged.setdefault(cid, {PRIMARY_KEY_INTERNAL: cid})
            for c, h in col_to_header.items():
                v = ws.cell(r, c).value
                cell_log[cid][h].append((r, v))
                row[h] = v
        _resolve_intra_file_cell_conflicts(merged, cell_log)
        cell_log.clear()

        schema_columns = []
        for c, h in col_to_header.items():
            schema_columns.append(
                {
                    "col_index": c,
                    "field": h,
                    "header_path": raw_header_path_by_col.get(c, []),
                    "kind": "date_metric",
                }
            )
        table_schema = {
            "table_type": "multi",
            "sheet_name": ws.title,
            "date_row": date_row,
            "metric_row": metric_row,
            "header_start_row": header_start_row,
            "data_start_row": data_start_row,
            "customer_col": customer_col,
            "columns": schema_columns,
        }
        return merged, list(col_to_header.values()), table_schema
    finally:
        wb.close()


def parse_simple_table(path: Path, key_aliases: Optional[set] = None) -> Tuple[Dict[str, Dict[str, object]], List[str], Dict[str, object]]:
    wb = load_workbook(path, data_only=True)
    try:
        ws = wb.active

        header_row = _find_simple_header_row(ws, ws.max_row, ws.max_column)
        header_start_row = _find_header_start_row_ws(ws, header_row, _find_customer_col(ws, ws.max_row, ws.max_column, key_aliases=key_aliases))
        headers = [normalize_text(ws.cell(header_row, c).value) for c in range(1, ws.max_column + 1)]
        customer_col = _find_customer_col(ws, ws.max_row, ws.max_column, key_aliases=key_aliases)
        anchor_map = _build_merged_anchor_map(ws, header_row)

        header_used: Dict[str, int] = {}
        col_to_header: Dict[int, str] = {}
        raw_header_path_by_col: Dict[int, List[str]] = {}
        for c in range(1, ws.max_column + 1):
            if c == customer_col:
                continue
            raw_header_path = _collect_header_path_ws(ws, c, header_start_row, header_row, anchor_map)
            base = raw_header_path[-1] if raw_header_path else (headers[c - 1] if headers[c - 1] else f"col_{c}")
            col_to_header[c] = uniq_name(base, header_used)
            # header_path 使用原始指标名，不应包含去重后缀（如 _2）
            raw_header_path_by_col[c] = _normalize_base_header_path(raw_header_path, base)

        merged: Dict[str, Dict[str, object]] = {}
        cell_log: Dict[str, Dict[str, List[Tuple[int, object]]]] = defaultdict(lambda: defaultdict(list))
        dup_warned: set = set()
        pk_merge_map = _build_pk_vertical_merge_map(ws, customer_col, header_row + 1)
        for r in range(header_row + 1, ws.max_row + 1):
            cid_raw = _read_pk_cell(ws, r, customer_col, pk_merge_map)
            if not is_valid_customer_id(cid_raw):
                continue
            cid = normalize_customer_id(cid_raw)
            if cid in merged and cid not in dup_warned:
                logger.warning("主键 '%s' 在本表重复出现(行 %d)，差异字段将按行号合并展示", cid, r)
                dup_warned.add(cid)
            row = merged.setdefault(cid, {PRIMARY_KEY_INTERNAL: cid})
            for c, h in col_to_header.items():
                v = ws.cell(r, c).value
                cell_log[cid][h].append((r, v))
                row[h] = v
        _resolve_intra_file_cell_conflicts(merged, cell_log)
        cell_log.clear()

        schema_columns = []
        for c, h in col_to_header.items():
            schema_columns.append(
                {
                    "col_index": c,
                    "field": h,
                    "header_path": raw_header_path_by_col.get(c, ["基础信息", h]),
                    "kind": "base",
                }
            )
        table_schema = {
            "table_type": "simple",
            "sheet_name": ws.title,
            "header_start_row": header_start_row,
            "header_row": header_row,
            "customer_col": customer_col,
            "data_start_row": header_row + 1,
            "columns": schema_columns,
        }
        return merged, list(col_to_header.values()), table_schema
    finally:
        wb.close()


def split_field_to_path(field: str) -> List[str]:
    parts = [normalize_text(p) for p in str(field).split("__")]
    parts = [p for p in parts if p]
    if not parts:
        return ["基础信息", "字段"]
    if is_date_text(parts[0]):
        return parts
    if len(parts) == 1:
        return ["基础信息", parts[0]]
    return ["基础信息"] + parts


def merge_n_tables(files: List[Path]) -> Tuple[List[Dict[str, object]], Dict[str, List[str]], List[Dict[str, object]], str]:
    pk_cn, pk_aliases = detect_primary_key(files)

    all_rows: Dict[str, Dict[str, object]] = {}
    source_headers: Dict[str, List[str]] = {}
    table_schemas: List[Dict[str, object]] = []

    parsed_parts: List[Tuple[Path, Dict[str, Dict[str, object]], List[str], str, Dict[str, object]]] = []
    header_occurrences: Dict[str, int] = {}

    for file in files:
        t = detect_table_type(file, pk_aliases)
        if t == "multi":
            part_rows, part_headers, schema = parse_multi_table(file, pk_aliases)
        else:
            part_rows, part_headers, schema = parse_simple_table(file, pk_aliases)

        years = extract_years_from_filename(file.name)
        file_year = years[0] if years else ""
        parsed_parts.append((file, part_rows, part_headers, file_year, schema))
        for h in part_headers:
            header_occurrences[h] = header_occurrences.get(h, 0) + 1

    global_used: Dict[str, int] = {}
    for file, part_rows, part_headers, file_year, schema in parsed_parts:
        rename: Dict[str, str] = {}
        for h in part_headers:
            if header_occurrences.get(h, 0) > 1 and file_year and "__" not in h:
                base = f"{h}_{file_year}"
            else:
                base = h
            # 使用 canonical key 进行全局去重，避免表内去重后缀与全局去重后缀冲突
            canon = canonical_field_merge_key(base)
            rename[h] = uniq_name(canon, global_used)
        source_headers[file.name] = [rename[h] for h in part_headers]

        schema_columns = []
        for col in schema["columns"]:
            old_field = col["field"]
            new_field = rename.get(old_field, old_field)
            schema_columns.append(
                {
                    "col_index": col["col_index"],
                    "field": new_field,
                    "header_path": _resolve_schema_header_path(col.get("header_path", []), new_field, col.get("kind", "base")),
                    "kind": col.get("kind", "base"),
                }
            )
        table_schemas.append(
            {
                "file": str(file),
                "file_name": file.name,
                "table_type": schema["table_type"],
                "sheet_name": schema["sheet_name"],
                "data_start_row": schema["data_start_row"],
                "columns": schema_columns,
            }
        )

        for cid, row in part_rows.items():
            out = all_rows.setdefault(cid, {PRIMARY_KEY_INTERNAL: cid})
            for old_h, new_h in rename.items():
                if old_h in row:
                    out[new_h] = row[old_h]

    for _cid, rec in all_rows.items():
        collapse_uniq_duplicate_row_fields(rec)

    rows = [all_rows[k] for k in sorted(all_rows.keys())]
    return rows, source_headers, table_schemas, pk_cn


def build_column_map(
    rows: List[Dict[str, object]],
    source_headers: Dict[str, List[str]],
    table_schemas: Optional[List[Dict[str, object]]] = None,
) -> List[Dict[str, object]]:
    all_fields = {h for row in rows for h in row.keys() if h != PRIMARY_KEY_INTERNAL}
    # 按 source_headers 中的首次出现顺序保留字段，而非字母序
    merged_headers: List[str] = []
    for file_name, headers in source_headers.items():
        for h in headers:
            if h in all_fields and h not in merged_headers:
                merged_headers.append(h)
    header_sources: Dict[str, List[str]] = {}
    for file_name, headers in source_headers.items():
        for h in headers:
            header_sources.setdefault(h, []).append(file_name)
    header_paths: Dict[str, List[str]] = {}
    header_kinds: Dict[str, str] = {}
    for schema in table_schemas or []:
        for col in schema.get("columns", []):
            field = col.get("field")
            if not field:
                continue
            header_paths[field] = col.get("header_path", [])
            header_kinds[field] = col.get("kind", "base")

    column_map = []
    for h in merged_headers:
        path = header_paths.get(h) or split_field_to_path(h)
        kind = header_kinds.get(h) or ("date_metric" if path and is_date_text(path[-2] if len(path) >= 2 else path[0]) else "base")
        column_map.append(
            {
                "field": h,
                "header_path": path,
                "kind": kind,
                "source_files": header_sources.get(h, []),
            }
        )
    return column_map


def convert_rows_for_json(rows: List[Dict[str, object]], pk_cn: str = PRIMARY_KEY_CN) -> List[Dict[str, object]]:
    out_rows: List[Dict[str, object]] = []
    for row in rows:
        new_row: Dict[str, object] = {}
        for k, v in row.items():
            if k == PRIMARY_KEY_INTERNAL:
                new_row[pk_cn] = as_json_value(v)
            else:
                new_row[k] = as_json_value(v)
        out_rows.append(new_row)
    return out_rows


def main() -> None:
    parser = argparse.ArgumentParser(description="第1步：N张Excel按层级合并为JSON")
    parser.add_argument("--inputs", nargs="+", required=True, help="输入xlsx，可传目录/通配符/文件")
    parser.add_argument("--output-json", required=True, help="输出json路径")
    args = parser.parse_args()

    files = collect_input_files(args.inputs)
    if not files:
        raise FileNotFoundError("没有找到可用的输入xlsx文件")

    rows, source_headers, table_schemas, pk_cn = merge_n_tables(files)
    column_map = build_column_map(rows, source_headers, table_schemas)
    merged_headers = [item["field"] for item in column_map]
    payload = {
        "datasetMeta": {
            "primary_key": pk_cn,
            "input_files": [str(f) for f in files],
            "source_file_count": len(files),
            "customer_count": len(rows),
            "column_count": len(column_map),
        },
        "tableSchema": table_schemas,
        "columnMap": column_map,
        # 兼容 merged_headers.json 的扁平字段样式
        "merged_headers": merged_headers,
        "rows": convert_rows_for_json(rows, pk_cn),
    }
    compact_payload = {
        "input_files": [str(f) for f in files],
        "source_headers": source_headers,
        "merged_header_count": len(merged_headers),
        "merged_headers": merged_headers,
    }

    output_path = Path(args.output_json)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    compact_path = output_path.with_name(f"{output_path.stem}_headers.json")
    compact_path.write_text(json.dumps(compact_payload, ensure_ascii=False, indent=2), encoding="utf-8")

    print("Step1 completed:")
    print(f" - output_json: {output_path}")
    print(f" - compact_headers_json: {compact_path}")
    print(f" - source_file_count: {len(files)}")
    print(f" - customer_count: {len(rows)}")
    print(f" - column_count: {len(column_map)}")


def merge_n_tables_fast(
    files: List[Path],
    progress_cb=None,
) -> Tuple[List[Dict[str, object]], Dict[str, List[str]], List[Dict[str, object]], str]:
    """pandas + calamine 加速版合并。progress_cb(current, total, message) 可选。"""
    import pandas as pd

    pk_cn, pk_aliases = detect_primary_key(files)

    total = len(files)
    all_rows: Dict[str, Dict[str, object]] = {}
    source_headers: Dict[str, List[str]] = {}
    table_schemas: List[Dict[str, object]] = []

    parsed_parts: List[Tuple[Path, Dict[str, Dict[str, object]], List[str], str, Dict[str, object]]] = []
    header_occurrences: Dict[str, int] = {}

    for idx, file in enumerate(files):
        if progress_cb:
            progress_cb(idx, total * 2, f"解析 {file.name}")

        try:
            df = pd.read_excel(file, engine="calamine", header=None)
        except Exception:
            df = pd.read_excel(file, engine="openpyxl", header=None)
        wb = load_workbook(file, data_only=True)
        ws = wb.active

        t = detect_table_type(file, pk_aliases)

        if t == "multi":
            part_rows, part_headers, schema = _parse_multi_from_df(df, ws=ws, key_aliases=pk_aliases)
        else:
            part_rows, part_headers, schema = _parse_simple_from_df(df, ws=ws, key_aliases=pk_aliases)

        wb.close()

        years = extract_years_from_filename(file.name)
        file_year = years[0] if years else ""
        parsed_parts.append((file, part_rows, part_headers, file_year, schema))
        for h in part_headers:
            header_occurrences[h] = header_occurrences.get(h, 0) + 1

    # 全局去重 + 合并（同 merge_n_tables 逻辑）
    global_used: Dict[str, int] = {}
    for file, part_rows, part_headers, file_year, schema in parsed_parts:
        rename: Dict[str, str] = {}
        for h in part_headers:
            if header_occurrences.get(h, 0) > 1 and file_year and "__" not in h:
                base = f"{h}_{file_year}"
            else:
                base = h
            # 使用 canonical key 进行全局去重，避免表内去重后缀与全局去重后缀冲突
            canon = canonical_field_merge_key(base)
            rename[h] = uniq_name(canon, global_used)
        source_headers[file.name] = [rename[h] for h in part_headers]

        schema_columns = []
        for col in schema["columns"]:
            old_field = col["field"]
            new_field = rename.get(old_field, old_field)
            schema_columns.append(
                {
                    "col_index": col["col_index"],
                    "field": new_field,
                    "header_path": _resolve_schema_header_path(col.get("header_path", []), new_field, col.get("kind", "base")),
                    "kind": col.get("kind", "base"),
                }
            )
        table_schemas.append(
            {
                "file": str(file),
                "file_name": file.name,
                "table_type": schema["table_type"],
                "sheet_name": schema["sheet_name"],
                "data_start_row": schema["data_start_row"],
                "columns": schema_columns,
            }
        )

        for cid, row in part_rows.items():
            out = all_rows.setdefault(cid, {PRIMARY_KEY_INTERNAL: cid})
            for old_h, new_h in rename.items():
                if old_h in row:
                    out[new_h] = row[old_h]

    if progress_cb:
        progress_cb(total, total * 2, "合并完成")

    for _cid, rec in all_rows.items():
        collapse_uniq_duplicate_row_fields(rec)

    rows = [all_rows[k] for k in sorted(all_rows.keys())]
    return rows, source_headers, table_schemas, pk_cn


def _parse_multi_from_df(
    df,
    ws=None,
    key_aliases: Optional[set] = None,
) -> Tuple[Dict[str, Dict[str, object]], List[str], Dict[str, object]]:
    """从 pandas DataFrame 解析 multi 类型表。"""
    import pandas as pd

    customer_col = _find_customer_col(df, len(df) - 1, len(df.columns) - 1, is_df=True, key_aliases=key_aliases)

    date_row = None
    if ws is not None:
        # 使用 openpyxl ws 进行合并单元格感知的日期检测
        ws_customer_col = customer_col + 1
        for r in range(1, min(6, ws.max_row) + 1):
            date_hits = 0
            c = 1
            while c <= ws.max_column:
                if c == ws_customer_col:
                    c += 1
                    continue
                val = ws.cell(r, c).value
                merge_width = 1
                for rg in ws.merged_cells.ranges:
                    if rg.min_row <= r <= rg.max_row and rg.min_col <= c <= rg.max_col:
                        if rg.min_row == r:
                            val = ws.cell(rg.min_row, rg.min_col).value
                            merge_width = rg.max_col - rg.min_col + 1
                        break
                if is_date_text(val):
                    date_hits += merge_width
                c += merge_width
            if date_hits >= 2:
                date_row = r - 1  # 转回 0-based
                break
    if date_row is None:
        for r in range(min(6, len(df))):
            hits = 0
            for c in range(len(df.columns)):
                if c == customer_col:
                    continue
                if is_date_text(df.iat[r, c]):
                    hits += 1
            if hits >= 2:
                date_row = r
                break
    if date_row is None:
        date_row = 1
    metric_row = min(date_row + 1, len(df) - 1)
    data_start = metric_row + 1
    header_start_row = 1
    anchor_map: Dict[Tuple[int, int], Tuple[int, int]] = {}
    if ws is not None:
        header_start_row = _find_header_start_row_ws(ws, date_row + 1, customer_col + 1)
        anchor_map = _build_merged_anchor_map(ws, metric_row + 1)

    header_used: Dict[str, int] = {}
    col_to_header: Dict[int, str] = {}
    raw_header_path_by_col: Dict[int, List[str]] = {}

    for c in range(len(df.columns)):
        if c == customer_col:
            continue
        # 优先使用 ws 的合并单元格感知读取
        if ws is not None and anchor_map:
            date_text = to_date_text(_get_effective_cell_text(ws, date_row + 1, c + 1, anchor_map))
            metric_text = normalize_text(_get_effective_cell_text(ws, metric_row + 1, c + 1, anchor_map))
        else:
            date_text = to_date_text(df.iat[date_row, c])
            metric_text = normalize_text(df.iat[metric_row, c])
        if not date_text:
            # 混合表中无日期的 base 列（如"客户名称"、"客户类型"），保留为 simple 列
            base_name = metric_text
            if not base_name:
                if ws is not None and anchor_map:
                    base_name = normalize_text(_get_effective_cell_text(ws, date_row + 1, c + 1, anchor_map))
                else:
                    base_name = normalize_text(df.iat[date_row, c])
            if not base_name:
                continue
            h = uniq_name(base_name, header_used)
            col_to_header[c] = h
            raw_header_path_by_col[c] = [base_name]
            continue
        if not metric_text:
            metric_text = "指标"
        raw_header_path = [date_text, metric_text]
        if ws is not None:
            raw_header_path = _collect_header_path_ws(ws, c + 1, header_start_row, metric_row + 1, anchor_map)
            raw_header_path = _normalize_multi_header_path(raw_header_path, date_text, metric_text)
        h = uniq_name(f"{date_text}__{metric_text}", header_used)
        col_to_header[c] = h
        raw_header_path_by_col[c] = raw_header_path

    merged: Dict[str, Dict[str, object]] = {}
    cell_log: Dict[str, Dict[str, List[Tuple[int, object]]]] = defaultdict(lambda: defaultdict(list))
    dup_warned: set = set()
    pk_merge_map: Dict[int, object] = {}
    if ws is not None:
        pk_merge_map = _build_pk_vertical_merge_map(ws, customer_col + 1, data_start + 1)
    for r in range(data_start, len(df)):
        cid_raw = df.iat[r, customer_col]
        if not is_valid_customer_id(cid_raw):
            # 尝试从 ws 合并单元格映射获取主键
            excel_row = r + 1
            if excel_row in pk_merge_map:
                cid_raw = pk_merge_map[excel_row]
            else:
                continue
        if not is_valid_customer_id(cid_raw):
            continue
        cid = normalize_customer_id(cid_raw)
        excel_row = r + 1
        if cid in merged and cid not in dup_warned:
            logger.warning("主键 '%s' 在本表重复出现(行 %d)，差异字段将按行号合并展示", cid, excel_row)
            dup_warned.add(cid)
        row = merged.setdefault(cid, {PRIMARY_KEY_INTERNAL: cid})
        for c, h in col_to_header.items():
            val = df.iat[r, c]
            if pd.isna(val):
                val = None
            cell_log[cid][h].append((excel_row, val))
            row[h] = val
    _resolve_intra_file_cell_conflicts(merged, cell_log)
    cell_log.clear()

    schema_columns = []
    for c, h in col_to_header.items():
        schema_columns.append(
            {"col_index": c + 1, "field": h, "header_path": raw_header_path_by_col.get(c, []), "kind": "date_metric"}
        )
    return merged, list(col_to_header.values()), {
        "table_type": "multi", "sheet_name": "Sheet1",
        "date_row": date_row + 1, "metric_row": metric_row + 1, "data_start_row": data_start + 1,
        "header_start_row": header_start_row,
        "customer_col": customer_col + 1,
        "columns": schema_columns,
    }


def _parse_simple_from_df(
    df,
    ws=None,
    key_aliases: Optional[set] = None,
) -> Tuple[Dict[str, Dict[str, object]], List[str], Dict[str, object]]:
    """从 pandas DataFrame 解析 simple 类型表。"""
    import pandas as pd
    header_row = _find_simple_header_row(df, len(df) - 1, len(df.columns) - 1, is_df=True)
    headers = [normalize_text(df.iat[header_row, c]) for c in range(len(df.columns))]
    customer_col = _find_customer_col(df, len(df) - 1, len(df.columns) - 1, is_df=True, key_aliases=key_aliases)
    header_start_row = header_row + 1
    anchor_map: Dict[Tuple[int, int], Tuple[int, int]] = {}
    if ws is not None:
        header_start_row = _find_header_start_row_ws(ws, header_row + 1, customer_col + 1)
        anchor_map = _build_merged_anchor_map(ws, header_row + 1)

    header_used: Dict[str, int] = {}
    col_to_header: Dict[int, str] = {}
    raw_header_path_by_col: Dict[int, List[str]] = {}
    for c in range(len(headers)):
        if c == customer_col:
            continue
        raw_header_path = []
        if ws is not None:
            raw_header_path = _collect_header_path_ws(ws, c + 1, header_start_row, header_row + 1, anchor_map)
        base = raw_header_path[-1] if raw_header_path else (headers[c] if headers[c] else f"col_{c}")
        col_to_header[c] = uniq_name(base, header_used)
        raw_header_path_by_col[c] = _normalize_base_header_path(raw_header_path, base)

    merged: Dict[str, Dict[str, object]] = {}
    cell_log: Dict[str, Dict[str, List[Tuple[int, object]]]] = defaultdict(lambda: defaultdict(list))
    dup_warned: set = set()
    merged: Dict[str, Dict[str, object]] = {}
    cell_log: Dict[str, Dict[str, List[Tuple[int, object]]]] = defaultdict(lambda: defaultdict(list))
    dup_warned: set = set()
    pk_merge_map: Dict[int, object] = {}
    if ws is not None:
        pk_merge_map = _build_pk_vertical_merge_map(ws, customer_col + 1, header_row + 2)
    for r in range(header_row + 1, len(df)):
        cid_raw = df.iat[r, customer_col]
        if not is_valid_customer_id(cid_raw):
            excel_row = r + 1
            if excel_row in pk_merge_map:
                cid_raw = pk_merge_map[excel_row]
            else:
                continue
        if not is_valid_customer_id(cid_raw):
            continue
        cid = normalize_customer_id(cid_raw)
        excel_row = r + 1
        if cid in merged and cid not in dup_warned:
            logger.warning("主键 '%s' 在本表重复出现(行 %d)，差异字段将按行号合并展示", cid, excel_row)
            dup_warned.add(cid)
        row = merged.setdefault(cid, {PRIMARY_KEY_INTERNAL: cid})
        for c, h in col_to_header.items():
            val = df.iat[r, c]
            if pd.isna(val):
                val = None
            cell_log[cid][h].append((excel_row, val))
            row[h] = val
    _resolve_intra_file_cell_conflicts(merged, cell_log)
    cell_log.clear()

    schema_columns = []
    for c, h in col_to_header.items():
        schema_columns.append(
            {"col_index": c + 1, "field": h, "header_path": raw_header_path_by_col.get(c, ["基础信息", h]), "kind": "base"}
        )
    return merged, list(col_to_header.values()), {
        "table_type": "simple", "sheet_name": "Sheet1",
        "header_start_row": header_start_row,
        "header_row": header_row + 1, "customer_col": customer_col + 1, "data_start_row": header_row + 2,
        "columns": schema_columns,
    }


if __name__ == "__main__":
    main()
