# Step1 / Step2 / Step3 技术文档

## Step1：多表合并（step1_merge_to_json.py）

### 功能

将 N 张银行客户数据 xlsx 文件合并为一张统一的数据表。每张表以"客户编号"为主键，合并后每个客户一行，包含所有来源表的全部字段。

### 处理流程

1. **表格类型识别**：自动判断每张表是"时序表"（multi）还是"普通表"（simple）
   - 时序表：表头行中存在 >= 2 个日期格式列（如 `2025-01-31`, `2025-02-28`），日期列展开为 `日期__指标` 格式字段
   - 普通表：无日期列，直接按列名作为字段

2. **解析与合并**：
   - 每张表独立解析，提取行数据（以 `customer_id` 为 key）和表头信息
   - 所有表按 `customer_id` 合并，同一客户在不同表中的数据合并到一行
   - 字段名去重：同名指标加年份后缀消歧（如 `AUM年日均_2025`、`AUM年日均_2026`）
   - **同名字段冲突处理**：多个文件存在相同字段名时，若值不同则保留为多个字段（如 `存款余额`、`存款余额_2`），Step3 导出时合并显示并标注来源

3. **构建列元数据**：
   - 每个字段生成 `header_path`（层级路径），如 `["2025-01-31", "活期存款日均(合计)万"]` 或 `["基础信息", "客户名称"]`
   - 标记字段类型：`base`（基础字段）/ `date_metric`（日期指标）
   - 统计填充率、唯一值数、样本值

### 核心函数

| 函数 | 说明 |
|------|------|
| `merge_n_tables_fast(files, progress_cb)` | 加速版合并（pandas+calamine），返回 `(rows, source_headers, table_schemas)` |
| `merge_n_tables(files)` | 纯 openpyxl 版合并 |
| `build_column_map(rows, source_headers, table_schemas=None)` | 构建列元数据列表，优先保留源表解析出的完整 `header_path` |
| `convert_rows_for_json(rows)` | 将内部 key `customer_id` 转为中文 `客户编号` |
| `detect_table_type(path)` | 判断表格类型，返回 `"multi"` 或 `"simple"` |
| `parse_multi_table(path)` | 解析时序表，列名转为 `日期__指标` 格式 |
| `parse_simple_table(path)` | 解析普通表 |
| `collapse_uniq_duplicate_row_fields(row)` | 处理重复后缀列名：值相同则合并，值不同则保留多个字段 |
| `_normalize_compare_value(v)` | 标准化值用于比较（统一数字/字符串格式） |

### 输出数据格式

```python
# rows（内部格式，customer_id 为 key）
[{"customer_id": "C001", "2025-01-31__活期存款日均(合计)万": 280.59, "基础信息__客户名称": "张三", ...}, ...]

# columns（列元数据）
[{"field": "2025-01-31__活期存款日均(合计)万", "header_path": ["2025-01-31", "活期存款日均(合计)万"], "kind": "date_metric", "source_files": ["test_table3.xlsx"]}, ...]
```

---

## Step2：模板解析 + 自动映射（step2_parse_template_hierarchy.py）

### 功能

解析用户提供的 xlsx 模板文件，提取多行合并表头的层级结构，然后自动将模板列映射到 Step1 合并后的数据字段。

### 处理流程

**第一部分：模板表头解析**

1. 自动定位"客户编号"所在行（field_row），确定表头区域范围
2. 处理合并单元格：通过 `merged_cells.ranges` 构建 anchor map，让合并区域的每个单元格都能获取到实际值
3. 为每列构建 `header_path`：从上到下收集所有不重复的表头层级值
4. 识别动态日期占位符（如 `2026-xx-xx(当天)`、`...`、`-`、`当天`、`最新`），从相邻列推断指标名并补齐路径
5. 构建 `template_field`：
   - 日期列 → `日期__指标`（如 `2025-01-31__活期存款年日均(合计)万`）
   - 非日期列 → 直接用字段名，同名加年份后缀（如 `AUM年日均(合计)万_2025`）

**第二部分：自动映射（语义匹配 + 多轮兜底）**

| 轮次 | 策略 | 适用场景 |
|------|------|----------|
| 第1轮 | 精确匹配 | 主键别名识别、字段名完全一致、header_path 段组合匹配 |
| 第2轮 | 日期+指标联合 | 日期精确匹配 + 指标名关键词重叠度评分 |
| 第2.5轮 | 动态日期语义匹配 | 将 `2026-xx-xx(当天)`、`最新`、`...` 等解析为语义，再按指标索引选择最新可用日期 |
| 第3轮 | 模糊匹配 | 同义词扩展（如"净利息"↔"利息收入"）+ 关键词重叠度评分 |
| 后处理 | 同族字段聚合 | 为已匹配的字段自动查找同族字段（`xx_2`, `xx_3` 等），记录到 `matched_fields` |

动态日期列不再只依赖字符串近似匹配，而是先把模板列解析为 `exact`、`latest_in_year`、`latest_any` 等日期语义，再结合指标签名和已构建的日期指标索引完成映射。每次匹配输出置信度（high/medium/none）和匹配方式。

### 核心函数

| 函数 | 说明 |
|------|------|
| `parse_template_hierarchy(template_path)` | 解析模板 xlsx，返回列信息、合并范围、层级树 |
| `auto_map(template_columns, merged_columns)` | 自动映射模板列到数据字段，包含动态日期语义匹配 |
| `extract_column_signature(col)` | 提取列特征签名（关键词、日期语义、指标签名、年份） |
| `build_hierarchy_tree(columns)` | 从 header_path 构建树形结构 |
| `is_dynamic_date(value)` | 判断是否为动态日期（`2026-xx-xx`） |
| `extract_keywords(text)` | 从文本提取中文/英文关键词（去括号、去日期） |
| `canonical_field_merge_key(field)` | 将 `xx_2`, `xx_3` 归并到语义键 `xx`，保留年份后缀 |

### 映射结果格式

```python
{
    "template_col": "AJ",                     # Excel 列号
    "col_index": 36,                           # 列序号
    "template_field": "2025-01-31__活期存款年日均(合计)万",
    "header_path": ["存款月日均(万元)", "活期存款日均(合计)万", "2025-01-31"],
    "matched_field": "2025-01-31__活期存款年日均(合计)万",  # 主匹配字段
    "matched_fields": ["2025-01-31__活期存款年日均(合计)万"],  # 所有匹配字段（含同族）
    "field_sources": {},                        # 字段来源文件映射
    "confidence": "high",                      # high / medium / none
    "match_method": "date_hint",               # 匹配方式
}
```

---

## Step3：导出 xlsx（step3_export_xlsx.py）

### 功能

将合并后的数据导出为带多行层级表头的 xlsx 文件。支持两种模式。

### 模式 A：无模板导出（export_without_template）

直接用 Step1 的 `header_path` 构建表头。

**流程**：
1. 在首列插入"客户编号"主键列
2. 按 `header_path` 构建多行表头（短的 path 顶部用第一段填充）
3. 横向合并同层同值连续单元格
4. 写入数据行（每行每列加边框）
5. 应用蓝色渐变样式
6. 自动列宽 + 冻结窗格

### 模式 B：按模板导出（export_with_template）

按模板的表头结构导出，完整保留模板列顺序和结构；未匹配到的数据列保持为空白。

**流程**：
1. 保留模板中的全部列，并插入主键列
2. 用模板的 `header_path` 构建多行表头
3. 动态日期替换：`2026-xx-xx(当天)` → 替换为实际匹配到的真实日期（如 `2026-12-30`）
4. 横向合并 + 样式
5. 通过 mapping 的 `matched_fields` 从数据行取值；未匹配列留空
6. **同名字段合并显示**：一列对应多个字段时，值相同显示单一值，值不同显示 `value1(来源1)；value2(来源2)`
7. 自动列宽 + 冻结窗格

### 样式规范

| 表头层级 | 背景色 | 字体 |
|----------|--------|------|
| 第1行 | 深蓝 `#1F4E78` | 白色加粗 |
| 第2行 | 中蓝 `#2E75B6` | 白色加粗 |
| 第3行+ | 浅蓝 `#D9E1F2` | 深色加粗 |

所有单元格：居中对齐、自动换行、细边框 `#C8C8C8`。

### 核心函数

| 函数 | 说明 |
|------|------|
| `export_without_template(columns, rows, output_path)` | 无模板导出 |
| `export_with_template(template_columns, mapping, rows, output_path)` | 按模板导出 |
| `_merge_horizontal_headers(ws, header_rows, total_cols)` | 横向合并同值单元格 |
| `_apply_header_style(ws, header_rows, total_cols)` | 应用表头样式 |
| `_auto_column_width(ws, header_rows, total_cols)` | 自动调整列宽 |

---

## 文件依赖关系

```
merge_and_export.py（一站式入口）
  ├── step1_merge_to_json.py          → merge_n_tables_fast, build_column_map
  ├── step2_parse_template_hierarchy.py → parse_template_hierarchy, auto_map
  └── step3_export_xlsx.py            → export_with_template, export_without_template
```

---

## Web 服务模式（前后端）

除命令行脚本外，项目还提供了基于 FastAPI 的 Web 服务，支持浏览器上传文件、异步处理、任务追踪、结果下载和管理员后管查看。

### 启动服务

```bash
cd D:/pingan/智能图表整合/presentation

# 方式一：直接启动
python -m uvicorn app.main:app --host 0.0.0.0 --port 8000

# 方式二：使用启动脚本
start.bat
```

启动后浏览器访问 http://127.0.0.1:8000

### 依赖

```bash
pip install fastapi uvicorn python-multipart pandas openpyxl python-calamine
```

### 操作流程

1. **上传数据文件**：提交 N 个业务数据文件，并可选上传 1 个模板文件
2. **异步处理**：服务端后台执行 Step1 → Step2（可选）→ Step3
3. **轮询任务状态**：前端通过 `task_id` 查询进度和处理结果
4. **下载结果**：任务完成后下载导出的 xlsx
5. **管理员查看**：后管可按用户、状态查看任务和统计信息

### API 接口

| 方法 | 路径 | 说明 |
|------|------|------|
| `GET /` | `index()` | 示例前端页面 |
| `POST /api/process` | `api_process(files, template)` | 上传数据文件和可选模板，创建异步任务 |
| `GET /api/tasks` | `api_user_tasks()` | 查询当前用户的任务列表 |
| `GET /api/task/{id}/status` | `api_task_status(id)` | 查询当前用户任务状态 |
| `GET /api/task/{id}/download` | `api_task_download(id)` | 下载当前用户任务结果 |
| `GET /admin/` | `admin_page()` | 管理页 |
| `GET /admin/tasks` | `admin_list_tasks()` | 管理员查询任务列表 |
| `GET /admin/task/{id}` | `admin_task_detail(id)` | 管理员查看任务详情 |
| `GET /admin/task/{id}/download` | `admin_task_download(id)` | 管理员下载任务结果 |
| `DELETE /admin/task/{id}` | `admin_delete_task(id)` | 管理员删除任务及文件 |
| `GET /admin/stats` | `admin_stats()` | 任务统计 |
| `POST /admin/cleanup` | `admin_cleanup(days)` | 清理过期任务 |

### 用户隔离

业务接口 `/api/*` 通过请求头 `X-User-Id` 区分用户：

- 每个用户只能看到自己创建的任务
- 上传、查状态、下载都必须带 `X-User-Id`
- `/admin/*` 为管理员视角，不受该请求头限制

### 文件结构

```
app/
├── main.py              # FastAPI 后端，业务接口 + 后管接口 + 后台流水线
├── db.py                # SQLite 持久化
└── static/
    ├── index.html       # 示例前端页面
    └── admin.html       # 后管页面
```

---

## 部署命令速查

下面这部分给部署同学或运维同学使用。

### 1. 开发环境直接启动

在项目目录执行：

```bash
cd D:/pingan/智能图表整合/presentation
python -m uvicorn app.main:app --host 0.0.0.0 --port 8000
```

或者直接使用启动脚本：

```bat
cd /d D:\pingan\智能图表整合\presentation
start.bat
```

指定端口启动：

```bat
cd /d D:\pingan\智能图表整合\presentation
start.bat 9000
```

### 2. 首次安装依赖

```bat
cd /d D:\pingan\智能图表整合\presentation
install.bat
```

### 3. 生成离线交付包

在有网机器执行：

```bat
cd /d D:\pingan\智能图表整合\presentation
pack.bat
```

执行完成后会生成：

```text
presentation/offline_bundle/
```

### 4. 离线机器安装

将 `offline_bundle` 整个目录复制到离线机器后执行：

```bat
cd /d D:\your_path\offline_bundle
install.bat
start.bat
```

### 5. 服务访问地址

- 示例前端：`http://127.0.0.1:8000/`
- 管理后台：`http://127.0.0.1:8000/admin/`
- Swagger 文档：`http://127.0.0.1:8000/docs`

### 6. 部署注意事项

- 离线环境建议使用和打包机相同的 Python 小版本
- `numpy`、`pandas`、`python-calamine` 等包和 Python 小版本有关
- 运行后会自动生成 `venv/`、`app/uploads/`、`app/outputs/`、`app/data/tasks.db`
- 更详细的离线说明见 `OFFLINE_DEPLOY.md`

---

## 前端同事接口速查

下面这部分给前端同事快速对接使用；完整版本请查看 `API_DOC.md`。

### 接口基地址

```text
http://{host}:8000
```

### 请求头

业务接口都必须带：

```text
X-User-Id: zhangsan
```

说明：

- `X-User-Id` 用于用户隔离
- 同一个用户只能看到和下载自己提交的任务
- 管理接口 `/admin/*` 不要求该请求头

### 核心调用链路

```text
1. POST /api/process
2. GET  /api/task/{task_id}/status
3. GET  /api/task/{task_id}/download
```

### 1. 提交任务

**POST** `/api/process`

- Content-Type：`multipart/form-data`
- 表单字段：
- `files`: 多个数据文件，必填
- `template`: 模板文件，可选

成功响应示例：

```json
{
  "task_id": "a1b2c3d4",
  "status": "pending",
  "message": "任务已创建，正在处理中"
}
```

### 2. 查询我的任务列表

**GET** `/api/tasks`

常用查询参数：

- `status`
- `page`
- `size`

### 3. 查询任务状态

**GET** `/api/task/{task_id}/status`

前端建议每 `500ms ~ 1s` 轮询一次，直到 `status` 变为：

- `done`
- `failed`

完成时响应里会带：

```json
{
  "task_id": "a1b2c3d4",
  "status": "done",
  "progress": 100,
  "message": "处理完成",
  "result": {
    "customer_count": 128,
    "column_count": 56,
    "has_template": true,
    "matched_count": 52,
    "total_mapping": 56
  }
}
```

### 4. 下载结果文件

**GET** `/api/task/{task_id}/download`

注意：

- 只有任务完成后才能下载
- 下载请求同样必须带 `X-User-Id`
- 推荐前端使用 `fetch + blob` 方式下载

### JavaScript 对接示例

```javascript
const USER_ID = 'zhangsan';
const headers = { 'X-User-Id': USER_ID };

async function submitTask(dataFiles, templateFile) {
  const form = new FormData();
  for (const file of dataFiles) form.append('files', file);
  if (templateFile) form.append('template', templateFile);

  const resp = await fetch('/api/process', {
    method: 'POST',
    headers,
    body: form,
  });
  return await resp.json();
}

async function getTaskStatus(taskId) {
  const resp = await fetch(`/api/task/${taskId}/status`, { headers });
  return await resp.json();
}

async function downloadTask(taskId) {
  const resp = await fetch(`/api/task/${taskId}/download`, { headers });
  if (!resp.ok) {
    const err = await resp.json();
    throw new Error(err.error || '下载失败');
  }
  const blob = await resp.blob();
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `result_${taskId}.xlsx`;
  a.click();
  URL.revokeObjectURL(url);
}
```

### 完整文档位置

- 面向前端的完整接口文档：`API_DOC.md`
- 可在线查看 Swagger：`/docs`
