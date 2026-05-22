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
