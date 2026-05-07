# 智能表格合并 — API 接口文档

> 服务地址：`http://{host}:8000`
> Swagger 文档：`http://{host}:8000/docs`

---

## 概述

本服务提供银行客户数据表格的自动合并与导出功能。用户上传 N 个数据 xlsx 文件（+ 可选模板文件），系统自动完成合并、字段映射、格式化导出。

### 核心流程

```
1. POST /api/process             → 上传文件，获得 task_id
2. GET  /api/task/{id}/status    → 轮询进度（建议间隔 500ms~1s）
3. GET  /api/task/{id}/download  → 任务完成后下载结果 xlsx
```

### 用户隔离

所有业务接口 `/api/*` 通过 **请求头 `X-User-Id`** 识别用户身份：

- 每个用户只能看到自己创建的任务
- `X-User-Id` 为必填项，可传工号、用户名等唯一标识
- 后管接口 `/admin/*` 不受此限制，可查看所有用户的任务

```
X-User-Id: zhangsan
```

### 同名字段冲突处理

当多个数据文件存在相同字段名（如两张表都有"存款余额"）时：

- **值相同**：自动合并为一个字段
- **值不同**：导出时合并显示并标注来源，格式为 `value1(表格A.xlsx)；value2(表格B.xlsx)`
- 单张表内的重复列（如两个"客户名称"）同样按此规则处理

### 运行限制与自动清理

- 上传接口参数位置：
  - Header: `X-User-Id`
  - FormData: `files`、`template`
- 默认限制：
  - 数据文件最多 `20` 个
  - 单个数据文件最大 `30MB`
  - 模板文件最大 `10MB`
  - 单次上传总大小最大 `200MB`
  - 服务端默认最多同时处理 `2` 个任务，超出的任务会先进入排队状态
- 自动清理：
  - 任务完成或失败后，会自动删除本次上传的临时文件
  - 服务启动时会自动清理 `7` 天前的已完成/失败任务
  - 清理时会同时删除数据库记录和导出的结果文件

---

## 业务接口

### 1. 提交任务

**POST** `/api/process`

上传数据文件和可选模板，创建异步处理任务。

#### 请求

- Content-Type: `multipart/form-data`
- 请求头: `X-User-Id: {用户标识}` **（必填）**

#### 参数位置

- Header: `X-User-Id`
- FormData: `files`、`template`
- Query: 无
- Path: 无

| 字段 | 类型 | 必填 | 说明 |
|------|------|------|------|
| `files` | File[] | 是 | 数据 xlsx 文件，至少 1 个，支持多个 |
| `template` | File | 否 | 模板 xlsx 文件（提供时按模板格式输出） |

#### 上传限制

- `files` 最多 20 个
- 单个数据文件最大 30MB
- `template` 仅支持 `.xlsx`，最大 10MB
- 整个请求总大小最大 200MB

#### 请求示例

```bash
# 无模板
curl -X POST http://localhost:8000/api/process \
  -H "X-User-Id: zhangsan" \
  -F "files=@table1.xlsx" \
  -F "files=@table2.xlsx" \
  -F "files=@table3.xlsx"

# 有模板
curl -X POST http://localhost:8000/api/process \
  -H "X-User-Id: zhangsan" \
  -F "files=@table1.xlsx" \
  -F "files=@table2.xlsx" \
  -F "template=@template.xlsx"
```

#### JavaScript 示例

```javascript
const USER_ID = 'zhangsan'; // 当前登录用户的标识

const form = new FormData();
for (const file of dataFiles) {
  form.append('files', file);
}
if (templateFile) {
  form.append('template', templateFile);
}

const resp = await fetch('/api/process', {
  method: 'POST',
  headers: { 'X-User-Id': USER_ID },
  body: form,
});
const data = await resp.json();
// data.task_id → 用于后续查询
```

#### 响应

```json
{
  "task_id": "a1b2c3d4",
  "status": "pending",
  "message": "任务已创建，正在处理中"
}
```

#### 错误响应 (400)

```json
{
  "error": "没有有效的 xlsx 数据文件"
}
```

```json
{
  "error": "数据文件数量过多，最多允许上传 20 个文件"
}
```

```json
{
  "error": "数据文件 xxx.xlsx 过大，单文件最大 30 MB"
}
```

---

### 2. 查询我的任务列表

**GET** `/api/tasks`

查询当前用户的所有任务（仅返回自己创建的任务）。

- 请求头: `X-User-Id: {用户标识}` **（必填）**

| 查询参数 | 类型 | 默认值 | 说明 |
|----------|------|--------|------|
| `status` | string | 无 | 按状态筛选: `pending` / `processing` / `done` / `failed` |
| `page` | int | 1 | 页码 |
| `size` | int | 50 | 每页条数 (1~200) |

#### 响应

```json
{
  "total": 5,
  "page": 1,
  "size": 50,
  "total_pages": 1,
  "items": [
    {
      "task_id": "a1b2c3d4",
      "user_id": "zhangsan",
      "status": "done",
      "progress": 100,
      "message": "处理完成",
      "created_at": "2026-04-12 14:30:00",
      "finished_at": "2026-04-12 14:30:05",
      "source_files": ["table1.xlsx", "table2.xlsx"],
      "template_file": "template.xlsx",
      "customer_count": 128,
      "column_count": 56,
      "matched_count": 52,
      "total_mapping": 56
    }
  ]
}
```

---

### 3. 查询任务状态

**GET** `/api/task/{task_id}/status`

轮询任务处理进度。建议客户端以 500ms ~ 1s 间隔轮询，直到 `status` 变为 `done` 或 `failed`。

- 请求头: `X-User-Id: {用户标识}` **（必填，只能查询自己的任务）**

#### 路径参数

| 参数 | 类型 | 说明 |
|------|------|------|
| `task_id` | string | 任务ID |

#### 响应 — 处理中

```json
{
  "task_id": "a1b2c3d4",
  "status": "processing",
  "progress": 45,
  "message": "解析模板表头...",
  "created_at": "2026-04-12 14:30:00",
  "finished_at": null
}
```

#### 响应 — 完成

```json
{
  "task_id": "a1b2c3d4",
  "status": "done",
  "progress": 100,
  "message": "处理完成",
  "created_at": "2026-04-12 14:30:00",
  "finished_at": "2026-04-12 14:30:05",
  "result": {
    "customer_count": 128,
    "column_count": 56,
    "has_template": true,
    "matched_count": 52,
    "total_mapping": 56
  }
}
```

#### 响应 — 失败

```json
{
  "task_id": "a1b2c3d4",
  "status": "failed",
  "progress": 40,
  "message": "处理失败: 模板格式异常",
  "created_at": "2026-04-12 14:30:00",
  "finished_at": "2026-04-12 14:30:03",
  "error": "模板格式异常"
}
```

#### status 字段取值

| 值 | 含义 | 说明 |
|------|------|------|
| `pending` | 等待中 | 任务已创建，尚未开始处理 |
| `processing` | 处理中 | 正在合并/映射/导出 |
| `done` | 完成 | 处理完成，可以下载 |
| `failed` | 失败 | 处理失败，查看 error 字段 |

#### progress 字段范围

| 范围 | 阶段 |
|------|------|
| 0 ~ 40 | Step1: 合并数据表 |
| 40 ~ 70 | Step2: 解析模板 + 字段映射 |
| 70 ~ 100 | Step3: 生成 Excel 文件 |

#### 错误响应 (404)

```json
{
  "error": "任务不存在"
}
```

---

### 4. 下载结果

**GET** `/api/task/{task_id}/download`

下载处理完成的 xlsx 文件。仅当 `status === "done"` 时可调用。

- 请求头: `X-User-Id: {用户标识}` **（必填，只能下载自己的任务）**

#### 路径参数

| 参数 | 类型 | 说明 |
|------|------|------|
| `task_id` | string | 任务ID |

#### 响应

- 成功：返回 xlsx 文件流
  - Content-Type: `application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`
  - Content-Disposition: `attachment; filename="merged_{task_id}.xlsx"`

- 失败 (400/404)：返回 JSON 错误

```json
{
  "error": "任务未完成"
}
```

#### JavaScript 示例

```javascript
// 方式一：fetch + Blob 下载（推荐，可携带 X-User-Id）
const resp = await fetch(`/api/task/${taskId}/download`, {
  headers: { 'X-User-Id': USER_ID },
});
if (!resp.ok) {
  const err = await resp.json();
  console.error(err.error);
  return;
}
const blob = await resp.blob();
const url = URL.createObjectURL(blob);
const a = document.createElement('a');
a.href = url;
a.download = `result_${taskId}.xlsx`;
a.click();
URL.revokeObjectURL(url);
```

---

## 后管接口

> 这些接口供内部后台管理使用，非业务必需。

### 5. 任务列表（管理员）

**GET** `/admin/tasks`

| 查询参数 | 类型 | 默认值 | 说明 |
|----------|------|--------|------|
| `status` | string | 无 | 按状态筛选: `pending` / `processing` / `done` / `failed` |
| `user_id` | string | 无 | 按用户筛选 |
| `page` | int | 1 | 页码 |
| `size` | int | 50 | 每页条数 (1~200) |

#### 响应

```json
{
  "total": 86,
  "page": 1,
  "size": 50,
  "total_pages": 2,
  "items": [
    {
      "task_id": "a1b2c3d4",
      "status": "done",
      "progress": 100,
      "message": "处理完成",
      "created_at": "2026-04-12 14:30:00",
      "finished_at": "2026-04-12 14:30:05",
      "source_files": ["table1.xlsx", "table2.xlsx"],
      "template_file": "template.xlsx",
      "customer_count": 128,
      "column_count": 56,
      "matched_count": 52,
      "total_mapping": 56,
      "output_path": "app/outputs/result_a1b2c3d4.xlsx",
      "error": null
    }
  ]
}
```

### 6. 任务详情（管理员）

**GET** `/admin/task/{task_id}`

返回单个任务的完整信息（同 `items` 中的单条记录格式）。

### 7. 下载结果（管理员）

**GET** `/admin/task/{task_id}/download`

管理员直接下载任务输出文件，不需要 `X-User-Id`。

### 8. 删除任务（管理员）

**DELETE** `/admin/task/{task_id}`

删除任务记录及其关联文件。

```json
{
  "ok": true,
  "message": "任务 a1b2c3d4 已删除"
}
```

### 9. 统计概览（管理员）

**GET** `/admin/stats`

```json
{
  "total": 86,
  "done": 72,
  "failed": 5,
  "processing": 2,
  "pending": 7,
  "success_rate": 0.8372
}
```

### 10. 清理过期任务（管理员）

**POST** `/admin/cleanup?days=7`

清理 N 天前的已完成/失败任务记录，并同时删除关联的结果文件。

| 查询参数 | 类型 | 默认值 | 说明 |
|----------|------|--------|------|
| `days` | int | 7 | 清理多少天前的任务 |

```json
{
  "ok": true,
  "cleaned": 12,
  "message": "已清理 12 条过期任务"
}
```

---

## 跨域 (CORS)

服务已启用 CORS，允许所有来源访问（`Access-Control-Allow-Origin: *`）。前端可直接跨域调用。

---

## 错误处理

所有接口的错误响应统一格式：

```json
{
  "error": "错误描述信息"
}
```

HTTP 状态码：
- `400` — 请求参数错误
- `404` — 资源不存在
- `500` — 服务器内部错误

---

## 完整前端对接示例

```html
<script>
const USER_ID = 'zhangsan'; // 当前登录用户标识
const AUTH_HEADERS = { 'X-User-Id': USER_ID };

// === 1. 上传文件，创建任务 ===
async function submitTask(dataFiles, templateFile) {
  const form = new FormData();
  for (const f of dataFiles) form.append('files', f);
  if (templateFile) form.append('template', templateFile);

  const resp = await fetch('/api/process', {
    method: 'POST',
    headers: AUTH_HEADERS,
    body: form,
  });
  const data = await resp.json();
  if (data.error) throw new Error(data.error);
  return data.task_id;
}

// === 2. 查询我的任务列表 ===
async function getMyTasks() {
  const resp = await fetch('/api/tasks', { headers: AUTH_HEADERS });
  return await resp.json(); // { total, items: [...] }
}

// === 3. 轮询状态 ===
function pollTask(taskId, onProgress, onDone, onError) {
  const timer = setInterval(async () => {
    const resp = await fetch(`/api/task/${taskId}/status`, { headers: AUTH_HEADERS });
    const data = await resp.json();

    onProgress(data.progress, data.message);

    if (data.status === 'done') {
      clearInterval(timer);
      onDone(data);
    } else if (data.status === 'failed') {
      clearInterval(timer);
      onError(data.error || data.message);
    }
  }, 800);
  return timer;
}

// === 4. 下载结果 ===
// 注意：window.open 无法设置请求头，推荐用 fetch + Blob 方式
async function downloadResult(taskId) {
  const resp = await fetch(`/api/task/${taskId}/download`, { headers: AUTH_HEADERS });
  if (!resp.ok) { const err = await resp.json(); throw new Error(err.error); }
  const blob = await resp.blob();
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `result_${taskId}.xlsx`;
  a.click();
  URL.revokeObjectURL(url);
}

// === 使用示例 ===
const taskId = await submitTask(myDataFiles, myTemplate);
pollTask(taskId,
  (pct, msg) => console.log(`${pct}% - ${msg}`),
  async (data) => {
    console.log('完成!', data.result);
    await downloadResult(taskId);
  },
  (err) => console.error('失败:', err)
);
</script>
```

---

## 部署

```bash
# 安装依赖
pip install -r requirements.txt

# 启动服务（默认端口 8000）
python -m uvicorn app.main:app --host 0.0.0.0 --port 8000

# 访问
# 示例前端:  http://localhost:8000/
# 后台管理:  http://localhost:8000/admin/
# API 文档:  http://localhost:8000/docs
```
