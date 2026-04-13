# 离线部署说明

本目录已经整理为可单独交付的服务目录，适合从有网环境打包后，复制到离线环境安装。

## 目录说明

- `app/`：FastAPI 服务、静态页面、SQLite 持久化
- `step1_merge_to_json.py` / `step2_parse_template_hierarchy.py` / `step3_export_xlsx.py`：核心处理逻辑
- `merge_and_export.py`：命令行一站式入口
- `requirements.txt`：运行依赖
- `install.bat`：安装脚本
- `start.bat`：启动脚本
- `pack.bat`：有网环境打包脚本

## 有网环境打包

在当前目录执行：

```bat
pack.bat
```

执行完成后会生成：

```text
offline_bundle/
```

该目录已经包含：

- 运行所需源码
- `requirements.txt`
- 启动/安装脚本
- `wheels/` 离线依赖包

说明：

- 打包时会自动排除运行期目录，如 `app/uploads`、`app/outputs`、`app/data`
- 测试产物目录不需要交付
- 如需附带示例数据，可手动把 `data/` 中需要的模板或样例复制到 `offline_bundle/`

## 离线环境安装

1. 将 `offline_bundle/` 整个目录复制到目标机器
2. 双击或执行 `install.bat`
3. 安装完成后，执行 `start.bat`

默认启动地址：

- 示例前端：`http://127.0.0.1:8000/`
- 后台管理：`http://127.0.0.1:8000/admin/`
- Swagger：`http://127.0.0.1:8000/docs`

如果要改端口：

```bat
start.bat 9000
```

## 环境要求

- Windows
- Python 版本需与打包机保持相同的小版本（例如打包机是 3.13，则离线机也建议使用 3.13）
- 建议目标机器已安装 Python，并勾选加入 PATH；如果没有加入 PATH，也可以安装 `py launcher`

说明：

- 当前离线包中的部分 wheel 为 Python 版本相关包，例如 `numpy`、`pandas`、`python-calamine`
- 因此离线安装时，目标机器的 Python 小版本应与打包时使用的 Python 小版本一致
- 如果你计划交付到固定版本环境，建议始终在同版本 Python 下执行 `pack.bat`

## 运行期文件

首次启动后会自动生成以下目录/文件：

- `venv/`：虚拟环境
- `app/uploads/`：任务上传文件
- `app/outputs/`：导出结果
- `app/data/tasks.db`：SQLite 任务库

这些都属于运行期文件，不建议在打包时一起带入。
