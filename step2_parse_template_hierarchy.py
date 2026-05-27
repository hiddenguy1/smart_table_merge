import argparse
import json
import logging
import re
from datetime import date, datetime
from functools import lru_cache
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

logger = logging.getLogger(__name__)


DATE_PATTERN = re.compile(r"^\d{4}-\d{2}-\d{2}$")
YEAR_PATTERN = re.compile(r"(20\d{2})")
PRIMARY_KEY_ALIASES = {"客户编号", "客户号", "customerid", "customer_id", "客户代码"}
PRIMARY_KEY_FALLBACK_ALIASES = {"分行号", "分行编号", "分行代码", "branch_id", "BranchID", "分行ID"}
SUMMARY_TEXTS = {"合计", "总计", "小计", "汇总", "备注", "说明", "注", "合并"}
PLACEHOLDER_TOKENS = {"...", "…", "-", "--", "---", "—", "——", "_", "__", "*", "**", "＊", "/", "//"}
RELATIVE_DATE_HINTS = ("当天", "最新", "最近", "本期", "当前", "latest")

_UNIQ_TAIL_NUM = re.compile(r"_(\d+)$")


def canonical_field_merge_key(field: str) -> str:
    """将 uniq_name 产生的 xxx_2、xxx_3 归并到语义键 xxx；保留 xxx_2024 年份后缀不走此规则。"""
    if not field:
        return field
    m = _UNIQ_TAIL_NUM.search(field)
    if not m:
        return field
    name = field[: m.start()]
    IDENTIFIER_KEYWORDS = {"名称","姓名","名字","编码","代码","号","号码",
                           "电话","手机","地址","邮箱","类型","类别","状态",
                           "备注","说明","性别","年龄","生日","出生日期","日期","时间"
                           }
    if any(kw in name for kw in IDENTIFIER_KEYWORDS):
        return name
    n_str = m.group(1)
    # 带前导零的后缀（如 _001）视为用户自定义编号，不当作去重后缀处理
    if len(n_str) > 1 and n_str.startswith("0"):
        return field
    n = int(n_str)
    if 1900 <= n <= 2099:
        return field
    return name


def normalize_text(value: object) -> str:
    if isinstance(value, datetime):
        value = value.strftime("%Y-%m-%d")
    elif isinstance(value, date):
        value = value.strftime("%Y-%m-%d")
    text = str(value or "").strip()
    # 全角括号转半角，与源表格式统一
    text = text.replace("（", "(").replace("）", ")")
    text = re.sub(r"\s+", "", text)
    return text


def is_date_text(value: object) -> bool:
    return bool(DATE_PATTERN.match(normalize_text(value)))


def is_date_with_today_suffix(value: object) -> bool:
    return bool(re.match(r"^\d{4}-\d{2}-\d{2}\(当天\)$", normalize_text(value)))


def is_dynamic_date(value: object) -> bool:
    """如 '2026-xx-xx（当天）' 这种含占位符的动态日期。"""
    return bool(re.match(r"^\d{4}-xx-xx", normalize_text(value)))


def is_placeholder_text(value: object) -> bool:
    return normalize_text(value) in PLACEHOLDER_TOKENS


def has_relative_date_hint(value: object) -> bool:
    text = normalize_text(value).lower()
    return any(hint.lower() in text for hint in RELATIVE_DATE_HINTS)


def parse_date_semantics(value: object, fallback_year: str = "") -> Dict[str, str]:
    """
    将模板里的日期文本解析为语义，而不是固定格式。
    mode:
      - exact: 精确日期
      - latest_in_year: 指定年份内取最新
      - latest_any: 全局取最新
      - unknown: 非日期语义
    """
    text = normalize_text(value)
    year_match = YEAR_PATTERN.findall(text)
    year = year_match[0] if year_match else fallback_year
    if is_date_text(text):
        return {"mode": "exact", "year": year, "date_value": text}
    if is_dynamic_date(text):
        return {"mode": "latest_in_year" if year else "latest_any", "year": year, "date_value": ""}
    if has_relative_date_hint(text):
        return {"mode": "latest_in_year" if year else "latest_any", "year": year, "date_value": ""}
    if is_placeholder_text(text):
        return {"mode": "latest_in_year" if year else "latest_any", "year": year, "date_value": ""}
    return {"mode": "unknown", "year": year, "date_value": ""}


def find_template_field_row(ws, scan_rows: int = 20) -> int:
    found_rows: List[int] = []
    for r in range(1, min(scan_rows, ws.max_row) + 1):
        vals = [normalize_text(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
        all_pk_aliases = PRIMARY_KEY_ALIASES | PRIMARY_KEY_FALLBACK_ALIASES
        if any(alias in vals for alias in all_pk_aliases):
            found_rows.append(r)
    return max(found_rows) if found_rows else 1


def _looks_like_customer_id_text(value: object) -> bool:
    text = normalize_text(value)
    if not text:
        return False
    lower = text.lower()
    if lower in SUMMARY_TEXTS:
        return False
    if lower in PRIMARY_KEY_ALIASES:
        return False
    if is_date_text(text):
        return False
    if len(text) < 2:
        return False
    return bool(re.search(r"[A-Za-z0-9]", text))


def _row_looks_like_data(ws, row: int) -> bool:
    """判断某行是否像数据行（含客户编号/数值），而非表头行。"""
    total = ws.max_column
    if total < 1:
        return False
    numeric_count = 0
    customer_like_count = 0
    non_empty_count = 0
    for c in range(1, total + 1):
        val = ws.cell(row, c).value
        if val is None:
            continue
        non_empty_count += 1
        if isinstance(val, (int, float)):
            numeric_count += 1
        elif isinstance(val, str):
            stripped = val.strip()
            if stripped.replace(".", "", 1).replace("-", "", 1).isdigit() and len(stripped) >= 3:
                numeric_count += 1
        if _looks_like_customer_id_text(val):
            customer_like_count += 1

    # 稀疏数据行：仅一个非空单元格且为纯数字（如模板示例数据 ['1001', None, None]）
    if non_empty_count == 1 and numeric_count == 1:
        return True
    if customer_like_count >= 1 and non_empty_count >= 2:
        return True
    return numeric_count >= max(2, total * 0.3)


def find_header_end_row(ws, field_row: int, scan_rows: int = 30) -> int:
    last = field_row
    for r in range(field_row, min(scan_rows, ws.max_row) + 1):
        if r > field_row and _row_looks_like_data(ws, r):
            break
        non_empty = sum(1 for c in range(1, ws.max_column + 1) if normalize_text(ws.cell(r, c).value))
        if non_empty > 0:
            last = r
    return last


def build_merged_anchor_map(ws, header_end_row: int) -> Dict[Tuple[int, int], Tuple[int, int]]:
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


def get_effective_cell_value(ws, row: int, col: int, anchor_map: Dict[Tuple[int, int], Tuple[int, int]]) -> str:
    anchor = anchor_map.get((row, col))
    if anchor:
        return normalize_text(ws.cell(anchor[0], anchor[1]).value)
    return normalize_text(ws.cell(row, col).value)


def build_hierarchy_tree(columns: List[Dict[str, object]]) -> List[Dict[str, object]]:
    root: Dict[str, object] = {"children": {}}
    for col in columns:
        path = col["header_path"]
        node = root
        for p in path:
            children: Dict[str, object] = node.setdefault("children", {})  # type: ignore[assignment]
            if p not in children:
                children[p] = {"name": p, "children": {}, "leaf_fields": []}
            node = children[p]
        node.setdefault("leaf_fields", []).append(col["template_field"])

    def to_list(node: Dict[str, object]) -> List[Dict[str, object]]:
        children = node.get("children", {})
        out: List[Dict[str, object]] = []
        for _, child in sorted(children.items(), key=lambda x: x[0]):
            child_node = {
                "name": child["name"],
                "children": to_list(child),
            }
            leaf_fields = child.get("leaf_fields", [])
            if leaf_fields:
                child_node["leaf_fields"] = leaf_fields
            out.append(child_node)
        return out

    return to_list(root)


# ---------- 特征签名提取 ----------

def extract_keywords(text: str) -> List[str]:
    """从文本中提取有意义的中文/英文关键词（去掉标点、括号内容中的括号本身）。"""
    # 去掉括号，保留内容：活期存款年日均（合计）万 → 活期存款年日均合计万
    cleaned = re.sub(r"[（）()]", "", text)
    # 去掉日期格式
    cleaned = re.sub(r"\d{4}-\d{2}-\d{2}", "", cleaned)
    cleaned = re.sub(r"\d{4}-xx-xx.*", "", cleaned)
    # 去掉纯数字和常见无意义词
    cleaned = re.sub(r"^\d+$", "", cleaned)
    if not cleaned:
        return []
    # 按常见分隔符拆分
    parts = re.split(r"[_\s\-/\\]", cleaned)
    return [p for p in parts if len(p) >= 2]


def normalize_metric_signature(text: str) -> str:
    """归一化指标文本，便于做“同一指标族”的匹配。"""
    normalized = normalize_text(text)
    normalized = re.sub(r"\d{4}-\d{2}-\d{2}", "", normalized)
    normalized = re.sub(r"\d{4}-xx-xx.*", "", normalized)
    normalized = re.sub(r"20\d{2}", "", normalized)
    normalized = normalized.replace("（", "(").replace("）", ")")
    normalized = re.sub(r"[（）()_/\-\\]", "", normalized)
    normalized = normalized.replace("...", "").replace("…", "")
    normalized = normalized.replace("-", "").replace("—", "")
    return normalized


def extract_year_from_path(header_path: List[str]) -> str:
    """从 header_path 中提取年份信息。"""
    for segment in reversed(header_path):
        years = YEAR_PATTERN.findall(segment)
        if years:
            return years[0]
    return ""


def extract_column_signature(col: Dict) -> Dict:
    """为 template 每列提取特征签名，用于后续匹配。"""
    field_name = col["template_field"]
    hint = col.get("hint", "")
    header_path = col.get("header_path", [])
    fill_type = col.get("fill_type", "direct")

    # 合并 field + hint 中的关键词
    raw_keywords = extract_keywords(field_name) + extract_keywords(hint)
    # 去重保序
    seen = set()
    keywords = []
    for k in raw_keywords:
        if k not in seen:
            seen.add(k)
            keywords.append(k)

    # 日期相关：通过 fill_type 判断，从 template_field 或 header_path 中提取日期部分
    date_value = None
    date_semantics = {"mode": "unknown", "year": "", "date_value": ""}
    metric_hint_texts: List[str] = []
    if fill_type == "date_metric":
        if "__" in field_name:
            date_part, metric_part = field_name.split("__", 1)
            date_value = date_part
            if metric_part and not is_placeholder_text(metric_part):
                metric_hint_texts.append(metric_part)
            date_semantics = parse_date_semantics(date_part, extract_year_from_path(header_path))
        elif is_date_text(field_name):
            date_value = field_name
            date_semantics = parse_date_semantics(field_name, extract_year_from_path(header_path))
        else:
            # field_name 本身不含日期时，从 header_path 中找动态日期
            date_part = ""
            for seg in header_path:
                if is_dynamic_date(seg) or is_date_with_today_suffix(seg) or is_date_text(seg):
                    date_part = seg
                    break
            if date_part:
                date_value = date_part
                date_semantics = parse_date_semantics(date_part, extract_year_from_path(header_path))
            else:
                date_semantics = parse_date_semantics(field_name, extract_year_from_path(header_path))
    if hint and not is_placeholder_text(hint):
        metric_hint_texts.append(hint)
    for seg in header_path:
        if not seg:
            continue
        if is_date_text(seg) or is_dynamic_date(seg) or is_placeholder_text(seg) or has_relative_date_hint(seg):
            continue
        metric_hint_texts.append(seg)

    # 年份
    year_hint = extract_year_from_path(header_path)

    return {
        **col,
        "keywords": keywords,
        "date_value": date_value,
        "year_hint": year_hint,
        "date_semantics": date_semantics,
        "metric_hint_texts": metric_hint_texts,
        "metric_signature": normalize_metric_signature(" ".join(metric_hint_texts)),
    }


def build_date_metric_index(merged_columns: List[Dict]) -> List[Dict]:
    """为 merged 的日期指标列建立可检索索引。"""
    indexed: List[Dict] = []
    for col in merged_columns:
        if col.get("kind") != "date_metric":
            continue
        field = str(col.get("field", ""))
        if "__" not in field:
            continue
        date_part, metric_part = field.split("__", 1)
        if not is_date_text(date_part):
            continue
        indexed.append(
            {
                "field": field,
                "date": date_part,
                "year": date_part[:4],
                "metric": metric_part,
                "metric_signature": normalize_metric_signature(metric_part),
                "header_path": col.get("header_path", []),
            }
        )
    return indexed


# ---------- 自动映射 ----------

@lru_cache(maxsize=2048)
def _cached_keywords(text: str) -> frozenset:
    return frozenset(extract_keywords(text))


def _text_overlap_score(a: str, b: str) -> float:
    """简单的文本重叠评分：a 中的关键词有多少出现在 b 中。"""
    if not a or not b:
        return 0.0
    kw_a = _cached_keywords(a)
    kw_b = _cached_keywords(b)
    if not kw_a:
        return 0.0
    overlap = kw_a & kw_b
    return len(overlap) / len(kw_a)


def auto_map(
    template_columns: List[Dict],
    merged_columns: List[Dict],
    primary_key_cn: str = "客户编号",
    primary_key_aliases: Optional[set] = None,
) -> List[Dict]:
    """
    自动匹配 template 列到 step1 合并后的字段。

    merged_columns 格式: [{ field, header_path, kind, source_files }, ...]
    返回: [{ template_col, template_field, matched_field, confidence, match_method }, ...]
    """
    # 为 template 列提取签名
    signed_cols = [extract_column_signature(c) for c in template_columns]
    # 合并字段列表
    merged_fields = [c["field"] for c in merged_columns]
    merged_by_field = {c["field"]: c for c in merged_columns}
    date_metric_index = build_date_metric_index(merged_columns)

    # 仅「日期指标」字段互斥占用；基础字段允许多列模板共用同一数据源列（常见于仅出现在部分原表的客户行）
    used_date_metrics: set = set()
    mappings: List[Dict] = []

    def _consume_if_date_metric(field_name: Optional[str]) -> None:
        if not field_name:
            return
        mc = merged_by_field.get(field_name)
        if mc and mc.get("kind") == "date_metric":
            used_date_metrics.add(field_name)

    def _can_bind(field_name: str) -> bool:
        mc = merged_by_field.get(field_name)
        if not mc:
            return False
        if mc.get("kind") != "date_metric":
            return True
        return field_name not in used_date_metrics

    def _mk(tc: Dict, matched_field, confidence: str, method: str, matched_fields: list = None) -> Dict:
        return {
            "template_col": tc["excel_col"],
            "col_index": tc["col_index"],
            "template_field": tc["template_field"],
            "header_path": tc.get("header_path", []),
            "matched_field": matched_field,
            "matched_fields": matched_fields or ([matched_field] if matched_field else []),
            "confidence": confidence,
            "match_method": method,
        }

    all_pk_aliases = primary_key_aliases if primary_key_aliases is not None else (PRIMARY_KEY_ALIASES | PRIMARY_KEY_FALLBACK_ALIASES)

    # 主键别名映射：从 merged_columns 中找到实际的主键字段
    actual_pk_field = None
    for mc in merged_columns:
        field = mc["field"]
        if field in all_pk_aliases or any(alias in field for alias in all_pk_aliases):
            actual_pk_field = field
            break
    if not actual_pk_field:
        actual_pk_field = primary_key_cn

    # 同义词映射（template用词 → step1可能出现的用词）
    SYNONYMS = {
        "净利息": ["利息收入"],
        "利息收入": ["净利息"],
        "年利润收入": ["年利息收入"],
        "年利息收入": ["年利润收入"],
        "分行": ["分行名称", "所属分行"],
        "开户时间": ["开户日期"],
        "销户时间": ["销户日期"],
        "客户经理": ["主办经理"],
    }

    def _has_synonym_match(template_kw: str, merged_text: str) -> bool:
        """检查 template 关键词是否有同义词出现在 merged 文本中。"""
        for key, synonyms in SYNONYMS.items():
            if key in template_kw:
                for syn in synonyms:
                    if syn in merged_text:
                        return True
            if any(s in template_kw for s in synonyms):
                if key in merged_text:
                    return True
        return False

    def _score_metric_match(tc: Dict, merged_metric: str) -> float:
        score = 0.0
        merged_sig = normalize_metric_signature(merged_metric)
        if tc.get("metric_signature") and tc["metric_signature"] == merged_sig:
            score += 1.2

        hint = tc.get("hint", "")
        if hint and not is_placeholder_text(hint):
            score = max(score, _text_overlap_score(hint, merged_metric))

        for text in tc.get("metric_hint_texts", []):
            if not text or is_placeholder_text(text):
                continue
            score = max(score, _text_overlap_score(text, merged_metric))
            if normalize_metric_signature(text) == merged_sig:
                score += 0.8
            if _has_synonym_match(text, merged_metric):
                score += 0.4
            if text in merged_metric:
                score += 0.2
        return score

    # 第一轮：精确匹配 + 路径段匹配 + 主键匹配
    for tc in signed_cols:
        field = tc["template_field"]
        norm_path = tc.get("normalized_path", [])
        # 主键特殊处理
        if field in all_pk_aliases:
            mappings.append(_mk(tc, actual_pk_field, "high", "primary_key"))
            tc["_matched"] = True
            continue
        # 先用 template_field 精确匹配
        if field in merged_fields and _can_bind(field):
            mappings.append(_mk(tc, field, "high", "exact"))
            _consume_if_date_metric(field)
            tc["_matched"] = True
            continue
        # 用 normalized_path 中的每个段去精确匹配 merged field
        matched_segment = False
        for seg in norm_path:
            if seg != field and seg in merged_fields and _can_bind(seg):
                mappings.append(_mk(tc, seg, "high", "path_segment"))
                _consume_if_date_metric(seg)
                tc["_matched"] = True
                matched_segment = True
                break
        if matched_segment:
            continue
        # 用两段组合匹配（如 日期__指标）
        if len(norm_path) >= 2:
            for i in range(len(norm_path)):
                for j in range(i + 1, len(norm_path)):
                    combo = f"{norm_path[i]}__{norm_path[j]}"
                    if combo in merged_fields and _can_bind(combo):
                        mappings.append(_mk(tc, combo, "high", "path_combo"))
                        _consume_if_date_metric(combo)
                        tc["_matched"] = True
                        matched_segment = True
                        break
                if matched_segment:
                    break
        if matched_segment:
            continue

    # 第二轮：日期 + hint 联合匹配
    for tc in signed_cols:
        if tc.get("_matched"):
            continue
        if tc.get("date_value") or tc.get("fill_type") == "date_metric":
            date_val = tc.get("date_value")
            if not date_val and "__" in tc["template_field"]:
                date_val = tc["template_field"].split("__", 1)[0]
            elif not date_val:
                date_val = tc["template_field"]
            hint = tc.get("hint", "")
            year = tc.get("year_hint", "")
            # 在 merged 中找 日期__hint关键词 的字段
            best = None
            best_score = 0
            for mf in merged_fields:
                if not _can_bind(mf):
                    continue
                mc = merged_by_field[mf]
                if mc.get("kind") != "date_metric":
                    continue
                # merged field 格式: "2025-01-31__活期存款日均(合计)万"
                if "__" in mf:
                    parts = mf.split("__", 1)
                    mf_date, mf_metric = parts[0], parts[1]
                else:
                    mf_date, mf_metric = mf, ""

                # 日期必须匹配
                if mf_date != date_val:
                    continue

                # hint 关键词匹配评分
                score = _text_overlap_score(hint, mf_metric)
                # 年份消歧
                if year and year in mf:
                    score += 0.5
                if score > best_score:
                    best_score = score
                    best = mf

            if best and best_score > 0.2:
                mappings.append(_mk(tc, best, "high" if best_score > 0.5 else "medium", "date_hint"))
                _consume_if_date_metric(best)
                tc["_matched"] = True

    # 第二轮半：动态/占位日期列 → 按指标族匹配最新日期
    for tc in signed_cols:
        if tc.get("_matched"):
            continue
        if tc.get("fill_type") != "date_metric":
            continue
        date_semantics = tc.get("date_semantics", {"mode": "unknown", "year": "", "date_value": ""})
        if date_semantics.get("mode") not in {"latest_in_year", "latest_any"}:
            continue

        preferred_year = date_semantics.get("year") or tc.get("year_hint", "")

        def _pick_best(allow_used: bool) -> Tuple[Optional[str], float]:
            candidates = date_metric_index if allow_used else [item for item in date_metric_index if _can_bind(item["field"])]
            if preferred_year:
                year_candidates = [item for item in candidates if item["year"] == preferred_year]
                if year_candidates:
                    candidates = year_candidates

            best_local = None
            best_score_local = 0.0
            best_date_local = ""
            for item in candidates:
                score = _score_metric_match(tc, item["metric"])
                if preferred_year and item["year"] == preferred_year:
                    score += 0.2
                if score > best_score_local or (score == best_score_local and score > 0 and item["date"] > best_date_local):
                    best_score_local = score
                    best_local = item["field"]
                    best_date_local = item["date"]
            return best_local, best_score_local

        best, best_score = _pick_best(allow_used=False)
        match_method = "dynamic_date_latest"
        if (not best or best_score <= 0.15):
            best, best_score = _pick_best(allow_used=True)
            match_method = "dynamic_date_latest_reuse"

        if best and best_score > 0.15:
            conf = "high" if best_score > 0.5 else "medium"
            mappings.append(_mk(tc, best, conf, match_method))
            if match_method == "dynamic_date_latest":
                _consume_if_date_metric(best)
            tc["_matched"] = True

    # 第三轮：hint 关键词匹配（非日期字段）
    for tc in signed_cols:
        if tc.get("_matched"):
            continue
        if tc.get("date_value") or tc.get("fill_type") == "date_metric":
            continue

        hint = tc.get("hint", "")
        field = tc["template_field"]
        year = tc.get("year_hint", "")
        keywords = tc.get("keywords", [])

        best = None
        best_score = 0
        for mf in merged_fields:
            if not _can_bind(mf):
                continue
            mc = merged_by_field[mf]
            # 不匹配日期指标字段
            if mc.get("kind") == "date_metric":
                continue

            # hint 文本和 merged field 的重叠度
            score = _text_overlap_score(hint, mf)
            # field 本身的重叠度
            score2 = _text_overlap_score(field, mf)
            score = max(score, score2)

            # 同义词匹配加成
            if _has_synonym_match(field, mf) or _has_synonym_match(hint, mf):
                score += 0.4

            # 额外：检查 header_path 中的段是否匹配
            for seg in tc.get("header_path", []):
                if seg and seg in mf:
                    score += 0.3
                    break

            # 年份消歧
            if year:
                mc_path = mc.get("header_path", [])
                mc_text = "__".join(str(p) for p in mc_path)
                if year in mf or year in mc_text:
                    score += 0.3

            if score > best_score:
                best_score = score
                best = mf

        if best and best_score > 0.3:
            mappings.append(_mk(tc, best, "high" if best_score > 0.6 else "medium", "keyword"))
            _consume_if_date_metric(best)
            tc["_matched"] = True

    # 第四轮：包含 / 后缀匹配（模板短名 ↔ 合并后带年份或 uniq 后缀的字段名）
    for tc in signed_cols:
        if tc.get("_matched"):
            continue
        if tc.get("date_value") or tc.get("fill_type") == "date_metric":
            continue

        tf = normalize_text(tc["template_field"])
        path_segs = [normalize_text(s) for s in (tc.get("normalized_path") or tc.get("header_path") or []) if normalize_text(s)]

        best = None
        best_score = 0.0
        for mf in merged_fields:
            if not _can_bind(mf):
                continue
            mc = merged_by_field.get(mf)
            if not mc or mc.get("kind") == "date_metric":
                continue

            mf_n = normalize_text(mf)
            score = 0.0
            if tf and mf_n:
                if mf_n == tf:
                    score = 1.0
                elif len(tf) >= 2:
                    if mf_n.endswith("_" + tf):
                        score = 0.88
                    elif mf_n.startswith(tf + "_"):
                        score = 0.82
                    elif tf in mf_n:
                        score = 0.75
            for seg in path_segs:
                if seg and seg != tf and len(seg) >= 2 and seg in mf_n:
                    score = max(score, 0.7)
                    break

            if score > best_score:
                best_score = score
                best = mf

        if best and best_score >= 0.7:
            conf = "high" if best_score >= 0.85 else "medium"
            mappings.append(_mk(tc, best, conf, "contains_suffix"))
            _consume_if_date_metric(best)
            tc["_matched"] = True

    # 未匹配的 template 列
    unmatched_columns: List[str] = []
    for tc in signed_cols:
        if tc.get("_matched"):
            continue
        mappings.append(_mk(tc, None, "none", "unmatched"))
        unmatched_columns.append(
            f"{tc.get('excel_col', '?')}:{tc.get('template_field', '?')}"
        )
    if unmatched_columns:
        logger.warning(
            "模板共有 %d 个列未能自动匹配到任何数据字段，导出时这些列将为空: %s",
            len(unmatched_columns),
            unmatched_columns,
        )

    # 后处理：为已匹配的字段查找同族字段（值不同导致保留的多字段）
    merged_by_field = {c["field"]: c for c in merged_columns}
    for m in mappings:
        main_field = m.get("matched_field")
        if not main_field:
            continue
        main_canon = canonical_field_merge_key(main_field)
        siblings = []
        for mc in merged_columns:
            mf = mc["field"]
            if mf == main_field:
                continue
            if canonical_field_merge_key(mf) == main_canon:
                siblings.append(mf)
        if siblings:
            m["matched_fields"] = [main_field] + sorted(siblings)
            # 标注来源文件
            m["field_sources"] = {}
            for f in m["matched_fields"]:
                mc = merged_by_field.get(f)
                if mc:
                    m["field_sources"][f] = mc.get("source_files", [])

    return mappings


# ---------- 解析 template ----------

def parse_template_hierarchy(template_path: Path) -> Dict[str, object]:
    wb = load_workbook(template_path)
    ws = wb.active

    field_row = find_template_field_row(ws)
    header_end_row = find_header_end_row(ws, field_row)
    anchor_map = build_merged_anchor_map(ws, header_end_row)

    # ---- 第一遍：收集所有列的基础信息 ----
    raw_cols: List[Dict] = []
    for c in range(1, ws.max_column + 1):
        field_name = get_effective_cell_value(ws, field_row, c, anchor_map)
        if not field_name:
            continue

        # 保留原始多层级路径（所有表头行）
        raw_header_path: List[str] = []
        for r in range(1, header_end_row + 1):
            v = get_effective_cell_value(ws, r, c, anchor_map)
            if v and (not raw_header_path or raw_header_path[-1] != v):
                raw_header_path.append(v)

        date_semantics = parse_date_semantics(field_name)
        path_has_dynamic_date = any(
            is_dynamic_date(seg) or is_date_with_today_suffix(seg) for seg in raw_header_path
        )
        if (
            is_date_text(field_name)
            or is_date_with_today_suffix(field_name)
            or is_dynamic_date(field_name)
            or path_has_dynamic_date
            or (is_placeholder_text(field_name) and extract_year_from_path(raw_header_path))
            or (has_relative_date_hint(field_name) and extract_year_from_path(raw_header_path))
        ):
            fill_type = "date_metric"
        else:
            fill_type = "direct"

        # hint 提取：日期列取 field_row+1 行（指标名），非日期列取 field_row-1 行（上级分类）
        if fill_type == "date_metric" and header_end_row > field_row:
            metric_hint = get_effective_cell_value(ws, field_row + 1, c, anchor_map) if field_row < ws.max_row else ""
            if metric_hint == field_name and field_row + 1 < header_end_row:
                metric_hint = get_effective_cell_value(ws, field_row + 2, c, anchor_map)
            hint = metric_hint
        else:
            hint = get_effective_cell_value(ws, field_row - 1, c, anchor_map) if field_row > 1 else ""

        # 日期列 hint 为空时，从相邻列推断指标名（扩大搜索到 ±5 列）
        if fill_type == "date_metric" and not hint:
            for dist in range(1, 6):
                for sign in (-1, 1):
                    nc = c + sign * dist
                    if 1 <= nc <= ws.max_column:
                        neighbor_hint = get_effective_cell_value(ws, field_row + 1, nc, anchor_map) if field_row < ws.max_row else ""
                        if neighbor_hint and not is_date_text(neighbor_hint) and not is_dynamic_date(neighbor_hint):
                            hint = neighbor_hint
                            break
                if hint:
                    break

        # 仍然为空时，尝试从同一合并区域的兄弟列推断
        if fill_type == "date_metric" and not hint:
            for rg in ws.merged_cells.ranges:
                if rg.min_col <= c <= rg.max_col and rg.min_row <= field_row <= rg.max_row:
                    for sc in range(rg.min_col, rg.max_col + 1):
                        if sc == c:
                            continue
                        sibling_hint = get_effective_cell_value(ws, field_row + 1, sc, anchor_map) if field_row < ws.max_row else ""
                        if sibling_hint and not is_date_text(sibling_hint) and not is_dynamic_date(sibling_hint):
                            hint = sibling_hint
                            break
                    break

        # 日期列 header_path 不完整时，从相邻列补齐层级（扩大搜索到 ±5 列）
        if fill_type == "date_metric" and len(raw_header_path) <= 1:
            path_found = False
            for dist in range(1, 6):
                for sign in (-1, 1):
                    nc = c + sign * dist
                    if nc < 1 or nc > ws.max_column:
                        continue
                    neighbor_path: List[str] = []
                    for r in range(1, header_end_row + 1):
                        v = get_effective_cell_value(ws, r, nc, anchor_map)
                        if v and (not neighbor_path or neighbor_path[-1] != v):
                            neighbor_path.append(v)
                    if len(neighbor_path) >= 3:
                        rebuilt = [neighbor_path[0], field_name, neighbor_path[-1]]
                        if hint:
                            rebuilt[-1] = hint
                        raw_header_path.clear()
                        raw_header_path.extend(rebuilt)
                        path_found = True
                        break
                    elif len(neighbor_path) >= 2:
                        parent = neighbor_path[0]
                        metric = hint or neighbor_path[-1]
                        if is_date_text(parent) or is_dynamic_date(parent):
                            rebuilt = [field_name, metric]
                        else:
                            rebuilt = [parent, field_name, metric]
                        raw_header_path.clear()
                        raw_header_path.extend(rebuilt)
                        path_found = True
                        break
                if path_found:
                    break

        # 从上级路径提取年份（用于消歧）
        parent_year = ""
        for seg in raw_header_path[:-1]:
            years = YEAR_PATTERN.findall(seg)
            if years:
                parent_year = years[0]
                break

        raw_cols.append({
            "col_index": c,
            "excel_col": get_column_letter(c),
            "field_name": field_name,
            "header_path": raw_header_path,
            "hint": hint,
            "fill_type": fill_type,
            "parent_year": parent_year,
            "normalized_field": "__".join(raw_header_path),
            "normalized_path": list(raw_header_path),
        })

    # ---- 统计非日期字段名出现次数（用于消歧） ----
    non_date_field_counts: Dict[str, int] = {}
    for rc in raw_cols:
        if rc["fill_type"] != "date_metric":
            non_date_field_counts[rc["field_name"]] = non_date_field_counts.get(rc["field_name"], 0) + 1

    # ---- 第二遍：构建最终 template_field ----
    columns: List[Dict[str, object]] = []
    for rc in raw_cols:
        field_name = rc["field_name"]
        fill_type = rc["fill_type"]
        parent_year = rc["parent_year"]

        if fill_type == "date_metric" and (is_date_text(field_name) or is_dynamic_date(field_name) or is_date_with_today_suffix(field_name)):
            # 日期列 → 日期__指标（如 2025-01-31__活期存款年日均(合计)万）
            metric_seg = rc["hint"]
            template_field = f"{field_name}__{metric_seg}" if metric_seg else field_name
        else:
            # 非日期列 → 与 step1 格式对齐
            # 同名字段（如 2025/2026 下的 AUM年日均）加年份后缀消歧
            if non_date_field_counts.get(field_name, 0) > 1 and parent_year:
                template_field = f"{field_name}_{parent_year}"
            else:
                template_field = field_name

        columns.append({
            "col_index": rc["col_index"],
            "excel_col": rc["excel_col"],
            "template_field": template_field,
            "header_path": rc["header_path"],
            "hint": rc["hint"],
            "fill_type": rc["fill_type"],
            "normalized_field": rc["normalized_field"],
            "normalized_path": rc["normalized_path"],
        })

    merged_ranges = []
    for rg in ws.merged_cells.ranges:
        if rg.min_row > header_end_row:
            continue
        merged_ranges.append(
            {
                "range": str(rg),
                "min_row": rg.min_row,
                "max_row": rg.max_row,
                "min_col": rg.min_col,
                "max_col": rg.max_col,
                "anchor_value": normalize_text(ws.cell(rg.min_row, rg.min_col).value),
            }
        )

    template_headers = [col["template_field"] for col in columns]
    template_header_paths = ["__".join(col["header_path"]) for col in columns]
    payload = {
        "template_file": str(template_path),
        "sheet_name": ws.title,
        "field_row": field_row,
        "header_end_row": header_end_row,
        "data_start_row": header_end_row + 1,
        "header_rows": list(range(1, header_end_row + 1)),
        "merged_ranges_in_header": merged_ranges,
        "columns": columns,
        "template_headers": template_headers,
        "template_header_paths": template_header_paths,
        "hierarchy_tree": build_hierarchy_tree(columns),
    }
    return payload


# ---------- CLI ----------

def main() -> None:
    parser = argparse.ArgumentParser(description="第2步：解析 template 表头层级 + 自动映射")
    parser.add_argument("--template", required=True, help="template.xlsx 路径")
    parser.add_argument("--output-json", required=True, help="输出 json 路径")
    parser.add_argument("--merged-json", default=None, help="step1 输出的合并 json（用于自动映射）")
    args = parser.parse_args()

    template_path = Path(args.template)
    out_path = Path(args.output_json)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    payload = parse_template_hierarchy(template_path)

    # 如果提供了 merged-json，自动映射
    mapping_result = None
    if args.merged_json:
        merged_path = Path(args.merged_json)
        merged_data = json.loads(merged_path.read_text(encoding="utf-8"))
        merged_columns = merged_data.get("columnMap", [])
        if not merged_columns:
            # 兼容旧格式
            headers = merged_data.get("merged_headers", [])
            merged_columns = [{"field": h, "header_path": [h], "kind": "base"} for h in headers]
        mapping_result = auto_map(payload["columns"], merged_columns)
        payload["mapping"] = mapping_result

        # 统计
        matched = sum(1 for m in mapping_result if m["matched_field"])
        total = len(mapping_result)
        print(f"映射结果: {matched}/{total} 列已匹配")

    out_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    compact_path = out_path.with_name(f"{out_path.stem}_headers.json")
    compact_payload = {
        "template_file": str(template_path),
        "template_header_count": len(payload["template_headers"]),
        "template_headers": payload["template_headers"],
        "template_header_paths": payload["template_header_paths"],
    }
    if mapping_result:
        compact_payload["mapping_summary"] = {
            "total": len(mapping_result),
            "matched": sum(1 for m in mapping_result if m["matched_field"]),
            "high_confidence": sum(1 for m in mapping_result if m.get("confidence") == "high"),
            "unmatched": [m["template_field"] for m in mapping_result if not m["matched_field"]],
        }
    compact_path.write_text(json.dumps(compact_payload, ensure_ascii=False, indent=2), encoding="utf-8")

    print("Step2 completed:")
    print(f" - template: {template_path}")
    print(f" - output_json: {out_path}")
    print(f" - compact_headers_json: {compact_path}")
    print(f" - field_row: {payload['field_row']}")
    print(f" - header_end_row: {payload['header_end_row']}")
    print(f" - column_count: {len(payload['columns'])}")


if __name__ == "__main__":
    main()
