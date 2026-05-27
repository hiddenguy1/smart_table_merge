"""Step3：导出 xlsx 文件（带多行层级表头）。

两种模式：
  - 无模板导出：直接用 step1 合并数据的 header_path 构建多行表头
  - 按模板导出：用 template 的 header_path 构建，通过 mapping 填充数据
"""

import logging
import re
import tempfile
from pathlib import Path
from typing import Dict, List, Optional

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from step1_merge_to_json import PRIMARY_KEY_CN, PRIMARY_KEY_INTERNAL, as_json_value

logger = logging.getLogger(__name__)

# ---------- 样式常量 ----------

THIN = Side(style="thin", color="C8C8C8")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

FILL_LEVELS = [
    PatternFill("solid", fgColor="1F4E78"),  # 深蓝（第1行）
    PatternFill("solid", fgColor="2E75B6"),  # 中蓝（第2行）
    PatternFill("solid", fgColor="D9E1F2"),  # 浅蓝（第3行+）
]
FONT_WHITE = Font(color="FFFFFF", bold=True)
FONT_DARK = Font(color="1F1F1F", bold=True)


def _apply_header_style(ws, header_rows: int, total_cols: int) -> None:
    """给表头区域应用样式。"""
    for c in range(1, total_cols + 1):
        for r in range(1, header_rows + 1):
            cell = ws.cell(row=r, column=c)
            cell.alignment = CENTER
            cell.border = BORDER
            level_idx = min(r - 1, len(FILL_LEVELS) - 1)
            cell.fill = FILL_LEVELS[level_idx]
            cell.font = FONT_WHITE if level_idx < 2 else FONT_DARK


def _merge_horizontal_headers(ws, header_rows: int, total_cols: int) -> None:
    """对每一层表头，横向合并相同值的连续单元格。"""
    for level in range(1, header_rows + 1):
        start_col = 1
        while start_col <= total_cols:
            current = ws.cell(row=level, column=start_col).value
            end_col = start_col
            while end_col + 1 <= total_cols and ws.cell(row=level, column=end_col + 1).value == current:
                end_col += 1
            if end_col > start_col:
                ws.merge_cells(start_row=level, start_column=start_col, end_row=level, end_column=end_col)
            start_col = end_col + 1


def _display_width(text: str) -> int:
    """计算字符串的显示宽度，中文/全角字符按 2 计算。"""
    width = 0
    for ch in text:
        if '\u4e00' <= ch <= '\u9fff' or '\u3000' <= ch <= '\u303f' or '\uff00' <= ch <= '\uffef':
            width += 2
        else:
            width += 1
    return width


def _auto_column_width(ws, header_rows: int, total_cols: int) -> None:
    """自动设置列宽，正确处理中文字符宽度。"""
    for c in range(1, total_cols + 1):
        max_width = 0
        for r in range(1, header_rows + 1):
            v = ws.cell(row=r, column=c).value
            if v:
                max_width = max(max_width, _display_width(str(v)))
        col_letter = get_column_letter(c)
        ws.column_dimensions[col_letter].width = max(10, min(35, max_width + 3))


# ---------- 模式 A：无模板导出 ----------

def export_without_template(
    columns: List[Dict],
    rows: List[Dict],
    output_path: Optional[Path] = None,
    primary_key_cn: Optional[str] = None,
) -> Path:
    """
    直接用 step1 合并数据导出 xlsx。

    columns: task.columns（有 field, header_path, kind）
    rows: task.rows（内部格式，以 customer_id 为 key）
    primary_key_cn: 主键中文名，缺省取 PRIMARY_KEY_CN（"客户编号"）。
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "合并数据"

    # 空表场景：允许 columns 为空，只导出主键表头（0 行数据）
    columns = columns or []

    # 1. 在列首插入主键列
    pk_cn = primary_key_cn or PRIMARY_KEY_CN
    pk_col = {
        "field": PRIMARY_KEY_INTERNAL,
        "header_path": [pk_cn],
        "kind": "base",
    }
    all_cols = [pk_col] + columns

    total_cols = len(all_cols)

    # 2. header_path 长度统一为 max
    header_rows = max(len(c.get("header_path", [])) for c in all_cols)

    # 3. 写入多行表头
    for ci, col in enumerate(all_cols, start=1):
        path = col.get("header_path", [col["field"]])
        # 补齐：短的 path 顶部用第一个值填充
        pad_count = header_rows - len(path)
        for ri in range(header_rows):
            if ri < pad_count:
                val = path[0]  # 顶部用第一段
            else:
                val = path[ri - pad_count]
            ws.cell(row=ri + 1, column=ci, value=val)

    # 4. 横向合并 + 样式
    _merge_horizontal_headers(ws, header_rows, total_cols)
    _apply_header_style(ws, header_rows, total_cols)

    # 5. 写入数据行
    if rows and columns:
        all_row_keys = set()
        for row in rows:
            all_row_keys.update(row.keys())
        missing_fields = [col["field"] for col in columns if col["field"] not in all_row_keys]
        if missing_fields:
            logger.warning("以下列在数据中无对应字段，将输出为空列: %s", missing_fields)

    data_start = header_rows + 1
    for ri, row in enumerate(rows):
        out_row = data_start + ri
        # 主键
        ws.cell(row=out_row, column=1, value=as_json_value(row.get(PRIMARY_KEY_INTERNAL)))
        ws.cell(row=out_row, column=1).border = BORDER
        # 各字段
        for ci, col in enumerate(columns, start=2):
            val = row.get(col["field"])
            ws.cell(row=out_row, column=ci, value=as_json_value(val))
            ws.cell(row=out_row, column=ci).border = BORDER

    # 6. 列宽 + 冻结
    _auto_column_width(ws, header_rows, total_cols)
    ws.freeze_panes = f"A{header_rows + 1}"

    # 7. 保存
    if output_path is None:
        tmp = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
        output_path = Path(tmp.name)
        tmp.close()
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path


def _merge_field_values(row: Dict, fields: List[str], field_sources: Dict[str, List[str]]) -> str:
    """合并多个同族字段的值，值不同则标注来源。"""
    entries = []
    for f in fields:
        v = row.get(f)
        if v is None or (isinstance(v, str) and not v.strip()):
            continue
        nv = str(v).strip()
        sources = field_sources.get(f, [])
        source_name = ""
        if sources:
            source_str = sources[0]
            source_name = Path(source_str).name if "/" in source_str or "\\" in source_str else source_str
        entries.append((nv, source_name))

    if not entries:
        return ""
    if len(entries) == 1:
        return entries[0][0]

    # 检查所有值是否相同
    values = [e[0] for e in entries]
    if len(set(values)) == 1:
        return values[0]

    # 值不同，标注来源
    parts = []
    for val, src in entries:
        if src:
            parts.append(f"{val}({src})")
        else:
            parts.append(val)
    return "；".join(parts)


# ---------- 模式 B：按模板导出 ----------

def export_with_template(
    template_columns: List[Dict],
    mapping: List[Dict],
    rows: List[Dict],
    output_path: Optional[Path] = None,
    primary_key_cn: Optional[str] = None,
) -> Path:
    """
    按 template 格式导出 xlsx。

    template_columns: task.template_columns（有 col_index, header_path, ...）
    mapping: task.mapping（有 col_index, matched_field, matched_fields, ...）
    rows: task.rows（内部格式，以 customer_id 为 key）
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "导出数据"

    if not template_columns or not mapping:
        raise ValueError("模板数据或映射为空")

    sorted_tc = sorted(template_columns, key=lambda x: x["col_index"])
    sorted_map = sorted(mapping, key=lambda x: x["col_index"])

    total_cols = len(sorted_tc)

    # 1. 确定 header 行数
    header_rows = max(len(tc.get("header_path", [])) for tc in sorted_tc)

    # 2. 构建 col_index → matched_field(s) 映射
    col_to_fields: Dict[int, List[str]] = {}
    col_to_sources: Dict[int, Dict[str, List[str]]] = {}
    for m in sorted_map:
        fields = m.get("matched_fields", [])
        if m.get("matched_field") and fields:
            col_to_fields[m["col_index"]] = fields
            col_to_sources[m["col_index"]] = m.get("field_sources", {})

    # 3. 写入多行表头（动态日期用真实日期替换）
    for ci, tc in enumerate(sorted_tc, start=1):
        path = list(tc.get("header_path", [tc["template_field"]]))
        col_idx = tc["col_index"]
        matched_fields = col_to_fields.get(col_idx, [])
        matched_field = matched_fields[0] if matched_fields else ""

        # 动态日期替换：header_path 中的 2026-xx-xx 占位符 → matched_field 中的真实日期
        if matched_field:
            real_date = matched_field.split("__")[0] if "__" in matched_field else ""
            has_dynamic_date = any(re.search(r"\d{4}-xx-xx", seg) for seg in path)
            if has_dynamic_date and real_date:
                path = [real_date if re.search(r"\d{4}-xx-xx", seg) else seg for seg in path]
            # 同义词/异名映射：将模板字段名替换为数据实际字段名
            template_name = tc.get("template_field", "")
            if template_name and template_name != matched_field:
                matched_name = matched_field.split("__", 1)[1] if "__" in matched_field else matched_field
                for i in range(len(path) - 1, -1, -1):
                    if path[i] == template_name:
                        path[i] = matched_name
                        break

        pad_count = header_rows - len(path)
        for ri in range(header_rows):
            if ri < pad_count:
                val = path[0]
            else:
                val = path[ri - pad_count]
            ws.cell(row=ri + 1, column=ci, value=val)

    # 4. 横向合并 + 样式
    _merge_horizontal_headers(ws, header_rows, total_cols)
    _apply_header_style(ws, header_rows, total_cols)

    # 5. 写入数据行
    data_start = header_rows + 1
    pk_cn = primary_key_cn or PRIMARY_KEY_CN
    for ri, row in enumerate(rows):
        out_row = data_start + ri
        for ci, tc in enumerate(sorted_tc, start=1):
            col_idx = tc["col_index"]
            fields = col_to_fields.get(col_idx, [])

            if not fields:
                val = None
            elif len(fields) == 1:
                field = fields[0]
                if field == pk_cn or field in {"客户编号", "分行号"}:
                    val = row.get(PRIMARY_KEY_INTERNAL)
                else:
                    val = row.get(field)
            else:
                # 多字段合并显示
                val = _merge_field_values(row, fields, col_to_sources.get(col_idx, {}))

            ws.cell(row=out_row, column=ci, value=as_json_value(val))
            ws.cell(row=out_row, column=ci).border = BORDER

    # 6. 列宽 + 冻结
    _auto_column_width(ws, header_rows, total_cols)
    ws.freeze_panes = f"A{header_rows + 1}"

    # 7. 保存
    if output_path is None:
        tmp = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
        output_path = Path(tmp.name)
        tmp.close()
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path
