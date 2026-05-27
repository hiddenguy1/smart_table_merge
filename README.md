# 智能表格合并导出工具

将多张银行客户数据表格合并为一张带多行层级表头的 xlsx 文件，可选按模板格式导出。

## 环境要求

- Python 3.10+
- 依赖：`pandas`, `openpyxl`, `python-calamine`

```bash
pip install pandas openpyxl python-calamine
```

## 快速开始

### 1. 无模板导出

直接合并多张表，自动构建层级表头：

```bash
python merge_and_export.py data/test_20261231/*.xlsx -o output_merged.xlsx
```

### 2. 按模板导出

提供模板 xlsx，自动解析模板表头层级并映射数据字段：

```bash
python merge_and_export.py data/test_20261231/*.xlsx -t data/template.xlsx -o output_template.xlsx
```

---

## 参数说明

| 参数 | 缩写 | 说明 |
|------|------|------|
| `data_files` | - | 数据 xlsx 文件路径，至少 1 个 |
| `--template` | `-t` | 模板 xlsx 文件（可选） |
| `--output` | `-o` | 输出文件路径（默认 `output.xlsx`） |

## 代码调用

```python
from merge_and_export import merge_and_export

# 无模板
merge_and_export(["table1.xlsx", "table2.xlsx", "table3.xlsx"])

# 按模板导出
merge_and_export(
    ["table1.xlsx", "table2.xlsx"],
    template_file="template.xlsx",
    output_path="result.xlsx",
)
```

## 处理流程

1. **Step1 合并**：自动识别每张表的类型（时序表/普通表），按客户编号合并所有数据
2. **Step2 映射**（可选）：解析模板表头层级，自动匹配模板列到数据字段
3. **Step3 导出**：生成带多行层级表头的 xlsx 文件，含合并单元格和样式

## 同名字段冲突处理

当多个数据文件存在相同字段名（如两张表都有"存款余额"）时：

- **值相同**：自动合并为一个字段，保留单一值
- **值不同**：保留为多个字段（如 `存款余额`、`存款余额_2`），导出时用分号分割并标注来源文件：
  ```
  100(tableA.xlsx)；1000(tableB.xlsx)
  ```
- **年份后缀字段**（如 `存款余额_2025`、`存款余额_2026`）始终保持独立，不受影响
- **跨文件去重与表内去重不冲突**：单张表内的重复列（如 `客户名称`、`客户名称_2`）在全局合并时会正确分配为 `客户名称`、`客户名称_2`、`客户名称_3`、`客户名称_4` 等，确保所有文件的数据都被保留，不会相互覆盖

## 重复字段处理

单张表内出现重复列名（如两个"客户名称"列）时：
- Step1 自动识别并保留为 `客户名称`、`客户名称_2`
- 若值相同则合并为一列；若值不同则按同名字段冲突逻辑处理

## Web 服务与离线部署

- Web 服务入口：`app/main.py`
- 本地启动：执行 `start.bat`
- 离线安装：执行 `install.bat`
- 有网环境打包离线交付包：执行 `pack.bat`
- 详细说明见：`OFFLINE_DEPLOY.md`

## 数据目录结构

```
data/
├── template.xlsx          # 模板文件
├── template_v2.xlsx       # 模板文件 v2
├── test_20260210/         # 2026-02-10 快照数据
│   ├── test_table1.xlsx
│   ├── test_table2.xlsx
│   ├── ...
│   └── test_table6_2026.xlsx
├── test_20260401/
├── test_20261231/
└── ...
```

每个快照目录包含 6 张 xlsx 表格（table1~table6），涵盖客户基础信息、存款、收益等不同维度数据。

## 近期修复与改进

### 功能修复

#### 纵向合并主键单元格支持（P0）

银行报表中常见"同一客户多行明细、主键列纵向合并"的格式。此前这些非锚点行的主键值为 None，会被静默跳过导致数据丢失。

- 新增 `_build_pk_vertical_merge_map()` 函数，扫描数据区域主键列的合并范围
- 新增 `_read_pk_cell()` 辅助函数，优先使用锚点单元格的值
- `parse_multi_table` 和 `parse_simple_table` 两处数据循环均已适配

#### 日期文本格式识别扩展（P1）

此前仅支持 ISO 格式 `YYYY-MM-DD`（Excel datetime 对象会自动转换，但文本格式日期无法识别）。现在额外支持：

| 格式 | 示例 |
|------|------|
| 中文完整 | `2024年1月31日`、`2024年01月31日` |
| 中文年月 | `2024年1月`（日默认补 01） |
| 斜杠/点分隔 | `2024/01/31`、`2024.1.31` |
| 非零填充 | `2024-1-31` |
| 年月 | `2024/01`、`2024.01`（日默认补 01） |

所有格式统一规整为 ISO `YYYY-MM-DD` 再参与后续处理。

#### 大数值客户编号精度处理（P2）

- 科学计数法字符串（如 `"3.10101E+17"`）现在能被正确还原为整数字符串
- 大数值浮点数（≥1e15）在转换时记录 debug 日志提示精度可能丢失
- 注意：Excel 本身对超过 15 位的数字会丢失精度，建议源表中将此类主键设为文本格式

#### 模板未匹配列告警（P2）

自动映射完成后，若存在未能匹配到数据字段的模板列，会输出一条 warning 级别汇总日志，标注 Excel 列号和模板字段名，便于排查导出空列的原因。

### 性能与健壮性改进

| 改动 | 文件 | 说明 |
|------|------|------|
| cell_log 内存释放 | step1 | `_resolve_intra_file_cell_conflicts` 调用后立即 `.clear()` |
| 关键词提取缓存 | step2 | `_text_overlap_score` 使用 `@lru_cache` 缓存关键词集合，避免 N×M 重复提取 |
| JSON 解析错误区分 | app/main.py | 转发接口单独捕获 `ValueError/KeyError`，区分"响应格式错误"和"网络连接失败" |
| 导出空列检测 | step3 | 写入数据前校验 columns 与 rows 的字段兼容性，空列记录 warning |
