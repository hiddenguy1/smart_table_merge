"""一站式表格合并 + 导出。

用法:
  # 无模板导出
  python merge_and_export.py data1.xlsx data2.xlsx ...

  # 按模板导出
  python merge_and_export.py data1.xlsx data2.xlsx ... --template template.xlsx

  # 指定输出路径
  python merge_and_export.py data1.xlsx data2.xlsx ... --output result.xlsx
"""

import argparse
import sys
import time
from pathlib import Path
from typing import List, Optional, Union

# 显式优先当前目录，避免误导入上一级历史副本。
sys.path.insert(0, str(Path(__file__).resolve().parent))

from step1_merge_to_json import build_column_map, merge_n_tables_fast
from step2_parse_template_hierarchy import auto_map, parse_template_hierarchy
from step3_export_xlsx import export_with_template, export_without_template


def merge_and_export(
    data_files: List[Union[str, Path]],
    template_file: Optional[Union[str, Path]] = None,
    output_path: Optional[Union[str, Path]] = None,
) -> Path:
    """
    一站式：合并 N 个表格 → (可选)模板映射 → 导出 xlsx。

    参数:
        data_files:    N 个数据 xlsx 文件路径
        template_file: 可选模板 xlsx，提供时按模板格式导出
        output_path:   输出文件路径，默认当前目录下 output.xlsx

    返回:
        导出的 xlsx 文件路径
    """
    # ---------- 参数校验 ----------
    file_paths = [Path(f) for f in data_files]
    for fp in file_paths:
        if not fp.exists():
            raise FileNotFoundError(f"文件不存在: {fp}")
        if not fp.suffix.lower() == ".xlsx":
            raise ValueError(f"仅支持 xlsx 文件: {fp}")

    if template_file:
        template_path = Path(template_file)
        if not template_path.exists():
            raise FileNotFoundError(f"模板文件不存在: {template_path}")
    else:
        template_path = None

    # ---------- Step 1: 合并表格 ----------
    print(f"[Step1] 合并 {len(file_paths)} 个表格...")
    t0 = time.time()

    def progress_cb(current, total, msg):
        pct = int(current / max(total, 1) * 100)
        print(f"  [{pct:3d}%] {msg}", end="\r")

    rows, source_headers, table_schemas = merge_n_tables_fast(file_paths, progress_cb=progress_cb)
    columns = build_column_map(rows, source_headers, table_schemas)
    print(f"\n  合并完成: {len(rows)} 个客户, {len(columns)} 个字段 ({time.time() - t0:.1f}s)")

    # ---------- Step 2 + 3: 按模板导出 / 无模板导出 ----------
    if template_path:
        print(f"[Step2] 解析模板: {template_path.name}")
        t1 = time.time()

        template_result = parse_template_hierarchy(template_path)
        template_columns = template_result["columns"]

        mapping = auto_map(template_columns, columns)
        matched = sum(1 for m in mapping if m["matched_field"])
        print(f"  映射完成: {matched}/{len(mapping)} 列已匹配 ({time.time() - t1:.1f}s)")

        # 打印映射摘要
        for m in mapping:
            status = m.get("matched_field") or "MISS"
            method = m.get("match_method", "")
            print(f"    {m['template_col']:>3s}  {m['template_field']:<45s}  →  {status:<45s}  [{method}]")

        print(f"[Step3] 按模板导出...")
        out = output_path or "output_template.xlsx"
        result = export_with_template(template_columns, mapping, rows, Path(out))
    else:
        print(f"[Step3] 无模板导出...")
        out = output_path or "output_merged.xlsx"
        result = export_without_template(columns, rows, Path(out))

    print(f"  导出完成: {result}")
    return result


# ---------- CLI ----------
if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="一站式表格合并 + 导出")
    parser.add_argument("data_files", nargs="+", help="数据 xlsx 文件（至少 1 个）")
    parser.add_argument("--template", "-t", default=None, help="模板 xlsx 文件（可选）")
    parser.add_argument("--output", "-o", default=None, help="输出 xlsx 路径（默认 output.xlsx）")
    args = parser.parse_args()

    result = merge_and_export(args.data_files, args.template, args.output)
    print(f"\nDone → {result}")
