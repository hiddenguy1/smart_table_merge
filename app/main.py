"""智能表格合并 — FastAPI 后端。

业务接口 /api/*  ：供前端团队对接（上传、查状态、下载）
后管接口 /admin/* ：供内部查看任务列表、详情、统计
"""

import asyncio
import logging
import os
import re
import shutil
import sys
import uuid
from datetime import datetime
from logging.handlers import TimedRotatingFileHandler
from pathlib import Path
from typing import Dict, List, Optional

from fastapi import FastAPI, File, Header, Query, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse
from starlette.concurrency import run_in_threadpool

import httpx

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from step1_merge_to_json import (
    PRIMARY_KEY_CN,
    PRIMARY_KEY_INTERNAL,
    as_json_value,
    build_column_map,
    convert_rows_for_json,
    merge_n_tables_fast,
)
from step2_parse_template_hierarchy import auto_map, parse_template_hierarchy
from step3_export_xlsx import export_with_template, export_without_template

from app.db import (
    create_task,
    delete_task as db_delete_task,
    get_stats,
    list_expired_tasks,
    get_task,
    get_task_for_user,
    init_db,
    list_tasks,
    update_task,
)

# ---------- App ----------

app = FastAPI(title="智能表格合并", version="2.0.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

STATIC_DIR = Path(__file__).parent / "static"
UPLOAD_DIR = Path(__file__).parent / "uploads"
OUTPUT_DIR = Path(__file__).parent / "outputs"
LOG_DIR = Path(__file__).parent / "logs"
UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
LOG_DIR.mkdir(parents=True, exist_ok=True)

# ---------- 日志：按天轮转，保留 7 天 ----------
LOG_BACKUP_DAYS = max(1, int(os.environ.get("LOG_BACKUP_DAYS", "7")))
_log_formatter = logging.Formatter(
    "%(asctime)s %(levelname)s %(name)s: %(message)s"
)
_log_file_handler = TimedRotatingFileHandler(
    LOG_DIR / "app.log",
    when="midnight",
    interval=1,
    backupCount=LOG_BACKUP_DAYS,
    encoding="utf-8",
)
_log_file_handler.setFormatter(_log_formatter)
for _log_name in ("uvicorn", "uvicorn.error", "uvicorn.access"):
    _lg = logging.getLogger(_log_name)
    _lg.addHandler(_log_file_handler)
    if _lg.level == logging.NOTSET:
        _lg.setLevel(logging.INFO)

# ---------- 分析应用转发配置 ----------
ANALYSIS_APP_URL = os.environ.get("ANALYSIS_APP_URL", "").rstrip("/")
ANALYSIS_UPLOAD_PATH = os.environ.get("ANALYSIS_UPLOAD_PATH", "/api/upload")
ANALYSIS_REDIRECT_PATH = os.environ.get("ANALYSIS_REDIRECT_PATH", "")
ANALYSIS_FILE_FIELD = os.environ.get("ANALYSIS_FILE_FIELD", "file")

MAX_DATA_FILES = max(1, int(os.environ.get("MAX_DATA_FILES", "20")))
MAX_DATA_FILE_MB = max(1, int(os.environ.get("MAX_DATA_FILE_MB", "10")))
MAX_TEMPLATE_FILE_MB = max(1, int(os.environ.get("MAX_TEMPLATE_FILE_MB", "10")))
MAX_TOTAL_UPLOAD_MB = max(1, int(os.environ.get("MAX_TOTAL_UPLOAD_MB", "200")))
MAX_CONCURRENT_TASKS = max(1, int(os.environ.get("MAX_CONCURRENT_TASKS", "10")))

MAX_DATA_FILE_BYTES = MAX_DATA_FILE_MB * 1024 * 1024
MAX_TEMPLATE_FILE_BYTES = MAX_TEMPLATE_FILE_MB * 1024 * 1024
MAX_TOTAL_UPLOAD_BYTES = MAX_TOTAL_UPLOAD_MB * 1024 * 1024

TASK_SEMAPHORE = asyncio.Semaphore(MAX_CONCURRENT_TASKS)

logger = logging.getLogger("uvicorn.error")


@app.on_event("startup")
async def startup():
    init_db()
    asyncio.create_task(_async_cleanup_expired_tasks(days=7))


# ---------- 请求验证 ----------

_TASK_ID_RE = re.compile(r"^[a-f0-9]{8}$")


def _validate_task_id(task_id: str) -> Optional[JSONResponse]:
    """校验 task_id 格式，不符合则返回错误响应。"""
    if not task_id or not _TASK_ID_RE.match(task_id):
        return JSONResponse({"error": "无效的任务 ID"}, status_code=400)
    return None


# =====================================================================
#  业务接口  /api/*
#  通过 X-User-Id 请求头识别用户，每个用户只能看到自己的任务
# =====================================================================

def _get_user_id(x_user_id: Optional[str] = Header(None)) -> str:
    """从请求头提取用户标识，未传则返回空字符串（匿名用户）。"""
    return (x_user_id or "").strip()


def _get_upload_size(upload: UploadFile) -> int:
    """获取上传文件大小，并恢复原始文件指针位置。"""
    current = upload.file.tell()
    upload.file.seek(0, os.SEEK_END)
    size = upload.file.tell()
    upload.file.seek(current)
    return size


def _delete_task_files(task: Dict) -> None:
    """删除任务相关的上传目录和输出文件。"""
    task_upload_dir = UPLOAD_DIR / task["task_id"]
    shutil.rmtree(task_upload_dir, ignore_errors=True)
    if task.get("output_path"):
        Path(task["output_path"]).unlink(missing_ok=True)


def _cleanup_expired_tasks(days: int = 7) -> int:
    """清理过期任务记录及其关联文件。"""
    expired_tasks = list_expired_tasks(days=days)
    cleaned = 0
    for task in expired_tasks:
        _delete_task_files(task)
        if db_delete_task(task["task_id"]):
            cleaned += 1
    return cleaned


async def _async_cleanup_expired_tasks(days: int = 7) -> None:
    """异步执行过期任务清理，避免阻塞 startup。"""
    try:
        await run_in_threadpool(_cleanup_expired_tasks, days)
    except Exception as exc:
        logger.warning("Startup cleanup failed: %s", exc)


@app.post("/api/process")
async def api_process(
    files: List[UploadFile] = File(..., description="N 个数据 xlsx 文件"),
    template: Optional[UploadFile] = File(None, description="可选，模板 xlsx 文件"),
    x_user_id: Optional[str] = Header(None, description="用户标识"),
):
    """一站式接口：上传数据文件（+ 可选模板）→ 返回 task_id。"""
    user_id = _get_user_id(x_user_id)
    if not user_id:
        return JSONResponse({"error": "缺少用户标识，请在请求头中传入 X-User-Id"}, status_code=400)

    valid_files = [
        f for f in files
        if f.filename and not f.filename.startswith("~$") and f.filename.lower().endswith((".xlsx", ".xls"))
    ]
    if len(valid_files) > MAX_DATA_FILES:
        return JSONResponse(
            {"error": f"数据文件数量过多，最多允许上传 {MAX_DATA_FILES} 个文件"},
            status_code=400,
        )

    total_upload_size = 0
    for f in valid_files:
        file_size = _get_upload_size(f)
        total_upload_size += file_size
        if file_size > MAX_DATA_FILE_BYTES:
            return JSONResponse(
                {"error": f"数据文件 {f.filename} 过大，单文件最大 {MAX_DATA_FILE_MB} MB"},
                status_code=400,
            )

    if template and template.filename:
        if not template.filename.lower().endswith(".xlsx"):
            return JSONResponse({"error": "模板文件必须为 .xlsx 格式"}, status_code=400)

        template_size = _get_upload_size(template)
        total_upload_size += template_size
        if template_size > MAX_TEMPLATE_FILE_BYTES:
            return JSONResponse(
                {"error": f"模板文件过大，最大 {MAX_TEMPLATE_FILE_MB} MB"},
                status_code=400,
            )

    if total_upload_size > MAX_TOTAL_UPLOAD_BYTES:
        return JSONResponse(
            {"error": f"上传内容总大小超限，最大 {MAX_TOTAL_UPLOAD_MB} MB"},
            status_code=400,
        )

    task_id = uuid.uuid4().hex[:8]
    task_dir = UPLOAD_DIR / task_id
    task_dir.mkdir(parents=True, exist_ok=True)

    # 保存数据文件
    saved_data: List[Path] = []
    file_names: List[str] = []
    for f in valid_files:
        safe_name = Path(f.filename).name
        if not safe_name:
            continue
        dest = task_dir / safe_name
        with open(dest, "wb") as out:
            shutil.copyfileobj(f.file, out)
        saved_data.append(dest)
        file_names.append(safe_name)

    if not saved_data:
        shutil.rmtree(task_dir, ignore_errors=True)
        return JSONResponse({"error": "没有有效的 xlsx 数据文件"}, status_code=400)

    # 保存模板文件（可选）
    template_path: Optional[Path] = None
    template_name: Optional[str] = None
    if template and template.filename and template.filename.lower().endswith(".xlsx"):
        safe_template_name = Path(template.filename).name
        template_path = task_dir / f"_template_{safe_template_name}"
        with open(template_path, "wb") as out:
            shutil.copyfileobj(template.file, out)
        template_name = safe_template_name

    # 创建任务记录（绑定 user_id）
    create_task(task_id, file_names, template_name, user_id=user_id)

    # 启动后台处理
    asyncio.create_task(_run_pipeline(task_id, saved_data, template_path))

    return {"task_id": task_id, "status": "pending", "message": "任务已创建，正在处理中"}


@app.get("/api/tasks")
async def api_user_tasks(
    x_user_id: Optional[str] = Header(None, description="用户标识"),
    status: Optional[str] = Query(None, description="按状态筛选"),
    page: int = Query(1, ge=1),
    size: int = Query(50, ge=1, le=200),
):
    """查询当前用户的任务列表（仅返回自己的任务）。"""
    user_id = _get_user_id(x_user_id)
    if not user_id:
        return JSONResponse({"error": "缺少用户标识，请在请求头中传入 X-User-Id"}, status_code=400)
    return list_tasks(status=status, user_id=user_id, page=page, size=size)


@app.get("/api/task/{task_id}/status")
async def api_task_status(
    task_id: str,
    x_user_id: Optional[str] = Header(None, description="用户标识"),
):
    """查询任务处理进度（仅限自己的任务）。"""
    err = _validate_task_id(task_id)
    if err:
        return err
    user_id = _get_user_id(x_user_id)
    if not user_id:
        return JSONResponse({"error": "缺少用户标识，请在请求头中传入 X-User-Id"}, status_code=400)

    task = get_task_for_user(task_id, user_id)
    if not task:
        return JSONResponse({"error": "任务不存在"}, status_code=404)

    resp = {
        "task_id": task["task_id"],
        "status": task["status"],
        "progress": task["progress"],
        "message": task["message"],
        "created_at": task["created_at"],
        "finished_at": task["finished_at"],
    }
    if task["status"] == "done":
        resp["result"] = {
            "customer_count": task["customer_count"],
            "column_count": task["column_count"],
            "has_template": task["template_file"] is not None,
            "matched_count": task["matched_count"],
            "total_mapping": task["total_mapping"],
        }
    if task["error"]:
        resp["error"] = task["error"]
    return resp


@app.get("/api/task/{task_id}/download")
async def api_task_download(
    task_id: str,
    x_user_id: Optional[str] = Header(None, description="用户标识"),
):
    """下载处理结果 xlsx 文件（仅限自己的任务）。"""
    err = _validate_task_id(task_id)
    if err:
        return err
    user_id = _get_user_id(x_user_id)
    if not user_id:
        return JSONResponse({"error": "缺少用户标识，请在请求头中传入 X-User-Id"}, status_code=400)

    task = get_task_for_user(task_id, user_id)
    if not task:
        return JSONResponse({"error": "任务不存在"}, status_code=404)
    if task["status"] != "done":
        return JSONResponse({"error": "任务未完成"}, status_code=400)
    if not task["output_path"] or not Path(task["output_path"]).exists():
        return JSONResponse({"error": "输出文件不存在"}, status_code=404)

    output_path = Path(task["output_path"])
    filename = f"merged_{task_id}.xlsx"
    return FileResponse(
        output_path,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=filename,
    )


@app.post("/api/task/{task_id}/forward")
async def api_task_forward(
    task_id: str,
    x_user_id: Optional[str] = Header(None, description="用户标识"),
):
    """将处理结果转发到分析应用。

    后端读取输出文件，POST multipart/form-data 到分析应用的上传接口，
    返回分析应用的跳转 URL 供前端 window.open。
    """
    err = _validate_task_id(task_id)
    if err:
        return err

    if not ANALYSIS_APP_URL:
        return JSONResponse(
            {"error": "未配置分析应用地址，请设置环境变量 ANALYSIS_APP_URL"},
            status_code=501,
        )

    user_id = _get_user_id(x_user_id)
    if not user_id:
        return JSONResponse(
            {"error": "缺少用户标识，请在请求头中传入 X-User-Id"},
            status_code=400,
        )

    task = get_task_for_user(task_id, user_id)
    if not task:
        return JSONResponse({"error": "任务不存在"}, status_code=404)
    if task["status"] != "done":
        return JSONResponse({"error": "任务未完成"}, status_code=400)
    if not task["output_path"] or not Path(task["output_path"]).exists():
        return JSONResponse({"error": "输出文件不存在"}, status_code=404)

    output_path = Path(task["output_path"])
    upload_url = f"{ANALYSIS_APP_URL}{ANALYSIS_UPLOAD_PATH}"

    try:
        async with httpx.AsyncClient(timeout=120) as client:
            with open(output_path, "rb") as f:
                resp = await client.post(
                    upload_url,
                    files={ANALYSIS_FILE_FIELD: (output_path.name, f,
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
                )
        resp.raise_for_status()
        body = resp.json()
    except httpx.HTTPStatusError as exc:
        logger.error("转发失败 [%s]: %s", exc.response.status_code, exc.response.text[:500])
        return JSONResponse(
            {"error": f"分析应用返回错误 ({exc.response.status_code})"},
            status_code=502,
        )
    except (ValueError, KeyError) as exc:
        logger.error("分析应用响应解析失败: %s", exc)
        return JSONResponse(
            {"error": f"分析应用返回了非预期格式的响应: {exc}"},
            status_code=502,
        )
    except Exception as exc:
        logger.error("转发异常: %s", exc)
        return JSONResponse(
            {"error": f"无法连接分析应用: {exc}"},
            status_code=502,
        )

    # 构建跳转 URL
    redirect_url = body.get("redirect_url") or body.get("url")
    if not redirect_url and ANALYSIS_REDIRECT_PATH:
        # 尝试从返回体中取 task_id / id 拼接跳转地址
        analysis_id = body.get("task_id") or body.get("id") or ""
        redirect_url = f"{ANALYSIS_APP_URL}{ANALYSIS_REDIRECT_PATH}"
        if analysis_id:
            sep = "&" if "?" in redirect_url else "?"
            redirect_url = f"{redirect_url}{sep}task_id={analysis_id}"

    if not redirect_url:
        redirect_url = ANALYSIS_APP_URL

    return {"ok": True, "redirect_url": redirect_url, "detail": body}


# =====================================================================
#  后管接口  /admin/*
# =====================================================================

@app.get("/admin/")
async def admin_page():
    """后管页面。"""
    admin_html = STATIC_DIR / "admin.html"
    if admin_html.exists():
        return FileResponse(admin_html)
    return JSONResponse({"message": "后管页面未部署"})


@app.get("/admin/tasks")
async def admin_list_tasks(
    status: Optional[str] = Query(None, description="按状态筛选: pending/processing/done/failed"),
    user_id: Optional[str] = Query(None, description="按用户筛选"),
    page: int = Query(1, ge=1),
    size: int = Query(50, ge=1, le=200),
):
    """任务列表（分页），管理员可看所有用户，可选按 user_id 筛选。"""
    return list_tasks(status=status, user_id=user_id, page=page, size=size)


@app.get("/admin/task/{task_id}")
async def admin_task_detail(task_id: str):
    """任务详情。"""
    err = _validate_task_id(task_id)
    if err:
        return err
    task = get_task(task_id)
    if not task:
        return JSONResponse({"error": "任务不存在"}, status_code=404)
    return task


@app.get("/admin/task/{task_id}/download")
async def admin_task_download(task_id: str):
    """管理员下载任务结果文件。"""
    err = _validate_task_id(task_id)
    if err:
        return err
    task = get_task(task_id)
    if not task:
        return JSONResponse({"error": "任务不存在"}, status_code=404)
    if task["status"] != "done":
        return JSONResponse({"error": "任务未完成"}, status_code=400)
    if not task["output_path"] or not Path(task["output_path"]).exists():
        return JSONResponse({"error": "输出文件不存在"}, status_code=404)

    output_path = Path(task["output_path"])
    filename = f"merged_{task_id}.xlsx"
    return FileResponse(
        output_path,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=filename,
    )


@app.delete("/admin/task/{task_id}")
async def admin_delete_task(task_id: str):
    """删除任务及其文件。"""
    err = _validate_task_id(task_id)
    if err:
        return err
    task = get_task(task_id)
    if not task:
        return JSONResponse({"error": "任务不存在"}, status_code=404)

    _delete_task_files(task)
    db_delete_task(task_id)
    return {"ok": True, "message": f"任务 {task_id} 已删除"}


@app.get("/admin/stats")
async def admin_stats():
    """统计概览。"""
    return get_stats()


@app.post("/admin/cleanup")
async def admin_cleanup(days: int = Query(7, ge=1)):
    """清理过期任务。"""
    count = _cleanup_expired_tasks(days=days)
    return {"ok": True, "cleaned": count, "message": f"已清理 {count} 条过期任务"}


# =====================================================================
#  示例前端页面
# =====================================================================

@app.get("/")
async def index():
    """示例前端页面。"""
    index_html = STATIC_DIR / "index.html"
    if index_html.exists():
        return FileResponse(index_html)
    return JSONResponse({"message": "服务运行中", "docs": "/docs"})


# =====================================================================
#  后台处理流水线
# =====================================================================

async def _run_pipeline(
    task_id: str,
    data_files: List[Path],
    template_path: Optional[Path],
):
    """后台执行完整的 Step1 → Step2(可选) → Step3 流水线。"""
    from app.db import close_db
    try:
        update_task(task_id, status="pending", progress=0, message="排队中，等待处理...")

        async with TASK_SEMAPHORE:
            update_task(task_id, status="processing", progress=0, message="开始处理...")

            # Step1: 合并
            result = await run_in_threadpool(
                _step1_merge, task_id, data_files
            )
            rows, columns, source_headers, pk_cn = result["rows"], result["columns"], result["source_headers"], result["primary_key_cn"]

            # Step2 + Step3: 根据是否有模板选择路径
            if template_path and template_path.exists():
                output_path = await run_in_threadpool(
                    _step2_and_step3_with_template, task_id, rows, columns, template_path, pk_cn
                )
            else:
                output_path = await run_in_threadpool(
                    _step3_without_template, task_id, rows, columns, pk_cn
                )

            update_task(
                task_id,
                status="done",
                progress=100,
                message="处理完成",
                output_path=str(output_path),
                finished_at=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            )

    except FileNotFoundError as e:
        logger.error("任务 %s 文件未找到: %s", task_id, e)
        update_task(
            task_id,
            status="failed",
            message=f"文件未找到: {e}",
            error=str(e),
            finished_at=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        )
    except ValueError as e:
        logger.error("任务 %s 数据校验失败: %s", task_id, e)
        update_task(
            task_id,
            status="failed",
            message=f"数据校验失败: {e}",
            error=str(e),
            finished_at=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        )
    except Exception as e:
        logger.error("任务 %s 处理失败: %s", task_id, e, exc_info=True)
        update_task(
            task_id,
            status="failed",
            message=f"处理失败: {e}",
            error=str(e),
            finished_at=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        )
    finally:
        # 清理上传的数据文件（保留输出文件）
        task_upload_dir = UPLOAD_DIR / task_id
        shutil.rmtree(task_upload_dir, ignore_errors=True)
        close_db()


def _step1_merge(task_id: str, data_files: List[Path]) -> Dict:
    """Step1: 合并 N 张表。"""
    total_steps = len(data_files) * 2

    def progress_cb(current, total, msg):
        pct = min(int(current / max(total, 1) * 40), 40)
        update_task(task_id, progress=pct, message=f"合并中: {msg}")

    rows, source_headers, table_schemas, pk_cn = merge_n_tables_fast(data_files, progress_cb=progress_cb)
    columns = build_column_map(rows, source_headers, table_schemas)

    update_task(
        task_id,
        progress=40,
        message=f"合并完成: {len(rows)} 个{pk_cn}, {len(columns)} 个字段",
        customer_count=len(rows),
        column_count=len(columns),
    )

    return {"rows": rows, "columns": columns, "source_headers": source_headers, "primary_key_cn": pk_cn}


def _step2_and_step3_with_template(
    task_id: str,
    rows: List[Dict],
    columns: List[Dict],
    template_path: Path,
    primary_key_cn: str,
) -> Path:
    """Step2: 解析模板 + 自动映射 → Step3: 按模板导出。"""
    update_task(task_id, progress=45, message="解析模板表头...")

    template_result = parse_template_hierarchy(template_path)
    template_columns = template_result["columns"]

    update_task(task_id, progress=55, message="自动映射字段...")

    mapping = auto_map(template_columns, columns, primary_key_cn=primary_key_cn)
    matched = sum(1 for m in mapping if m.get("matched_field"))

    update_task(
        task_id,
        progress=70,
        message=f"映射完成: {matched}/{len(mapping)} 列已匹配，正在生成文件...",
        matched_count=matched,
        total_mapping=len(mapping),
    )

    output_path = OUTPUT_DIR / f"result_{task_id}.xlsx"
    export_with_template(template_columns, mapping, rows, output_path, primary_key_cn=primary_key_cn)

    return output_path


def _step3_without_template(
    task_id: str,
    rows: List[Dict],
    columns: List[Dict],
    primary_key_cn: str,
) -> Path:
    """Step3: 无模板导出。"""
    update_task(task_id, progress=70, message="正在生成文件...")

    output_path = OUTPUT_DIR / f"result_{task_id}.xlsx"
    export_without_template(columns, rows, output_path, primary_key_cn=primary_key_cn)

    return output_path
