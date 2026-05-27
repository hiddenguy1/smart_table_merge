# 智能表格合并导出工具 — 测试策略

> 生成日期: 2026-05-22
> 测试工程师: @tester

---

## 1. 项目概述

智能表格合并工具是一个将多张银行客户数据表格合并为带多行层级表头 xlsx 文件的服务。

**核心模块:**
- `step1_merge_to_json.py` — 多表合并（~40 个函数）
- `step2_parse_template_hierarchy.py` — 模板解析与字段映射（~20 个函数）
- `step3_export_xlsx.py` — 导出 xlsx（~7 个函数）
- `app/main.py` — FastAPI Web 服务（~15 个端点）
- `app/db.py` — SQLite 持久化（~10 个函数）

**现有测试数据:**
- 12 组日期快照数据（test_20260210 ~ test_20261231）
- 20 个边界测试场景（data/test_scenarios/）
- 4 组 API 测试数据（data/test_api/）
- 冲突测试数据（data/test_conflict/）
- 分支测试数据（data/test_branch/）
- 现实测试数据（data/test_realistic/, data/test_realistic2/）

**当前测试状态:** 无自动化测试套件，仅有手工测试数据。

---

## 2. 已验证功能（手工运行结果）

| 场景 | 结果 | 备注 |
|------|------|------|
| test_basic_simple | PASS | 3行6列，字段正确合并 |
| test_basic_multi | PASS | 时序表日期指标展开正确 |
| test_empty_cells | PASS | 空值保留为 None，不丢失数据 |
| test_header_only | PASS | 空表输出 0 行，不报错 |
| test_template_match | PASS | 4/4 列 100% 匹配 |
| test_template_synonym | PASS | "净利息"->"利息收入" 同义词映射成功 |
| test_template_dynamic | PASS | 动态日期列正确匹配 |
| test_cross_file_diff | PASS | 冲突字段保留为 "存款余额" 和 "存款余额_2" |
| test_branch_pk | PASS | 正确识别 "分行号" 为主键 |
| test_20261231 完整流程 | PASS | 100 行数据，6 个文件合并成功 |
| API /api/process | PASS | 任务创建成功，返回 task_id |
| API /api/task/{id}/status | PASS | 状态轮询正常，进度更新正确 |
| API 无 X-User-Id | PASS | 返回 400 错误提示 |
| API 无效文件类型 | PASS | 返回 "没有有效的 xlsx 数据文件" |
| Admin /admin/stats | PASS | 统计信息返回正确 |
| 端到端导出（含模板） | PASS | xlsx 文件生成成功 |

---

## 3. 测试覆盖缺口（高风险区域）

### 3.1 无自动化测试
- 零个单元测试、零个集成测试
- 所有验证依赖手工运行
- 回归测试成本极高

### 3.2 Step1 未覆盖场景
- `merge_n_tables`（纯 openpyxl 版）vs `merge_n_tables_fast`（pandas 版）结果一致性
- 重复主键行内冲突的合并展示逻辑（行号标注）
- 复杂合并单元格的时序表解析
- 文件名年份提取的边界情况（无年份、多年份）
- 超大文件（>30MB）的内存和性能表现

### 3.3 Step2 未覆盖场景
- 置信度为 "none" 的模板列处理
- 多轮映射的优先级是否正确（exact > date_hint > keyword）
- `matched_fields` 同族字段聚合逻辑
- 复杂多层合并单元格模板解析
- 模板字段行定位失败的情况

### 3.4 Step3 未覆盖场景
- 同名字段合并显示：`value1(来源1)；value2(来源2)`
- 横向合并单元格边界情况（单列、全列相同）
- 中文宽度计算的准确性
- 样式应用在大数据量下的性能
- 输出文件损坏/权限不足的异常处理

### 3.5 API 未覆盖场景
- 并发任务处理（信号量限制）
- 文件大小限制边界（刚好 30MB、31MB）
- 模板文件大小限制
- 总上传大小限制（200MB）
- 文件数量限制（20 个）
- 跨用户任务隔离（X-User-Id 安全性）
- 任务过期自动清理
- 分析应用转发（ANALYSIS_APP_URL）
- 并发上传导致的目录冲突
- 服务重启后的任务状态恢复

### 3.6 DB 未覆盖场景
- WAL 模式并发读写
- 数据库文件损坏恢复
- 大分页查询性能

### 3.7 前端未覆盖场景
- 浏览器兼容性
- 大文件上传进度
- 轮询停止条件（done/failed）
- 网络断线重连

---

## 4. 测试策略

### 4.1 单元测试（pytest）

**优先级: P0 — 必须立即实现**

推荐框架：`pytest` + `pytest-asyncio`

```
tests/
  conftest.py              # 共享 fixture
  unit/
    test_step1/
      test_normalize.py    # normalize_text, normalize_customer_id, is_valid_customer_id
      test_detect.py       # detect_table_type, detect_primary_key
      test_parse.py        # parse_simple_table, parse_multi_table
      test_merge.py        # merge_n_tables_fast, build_column_map
      test_conflicts.py    # collapse_uniq_duplicate_row_fields
    test_step2/
      test_template_parse.py    # parse_template_hierarchy
      test_auto_map.py          # auto_map, extract_column_signature
      test_date_semantics.py    # parse_date_semantics, is_dynamic_date
    test_step3/
      test_export.py       # export_without_template, export_with_template
      test_styles.py       # _apply_header_style, _merge_horizontal_headers
    test_db/
      test_crud.py         # create_task, update_task, get_task, list_tasks
      test_user_isolation.py   # get_task_for_user
      test_cleanup.py      # list_expired_tasks, get_stats
```

**关键测试用例:**

| 模块 | 用例 | 输入 | 期望 |
|------|------|------|------|
| step1 | normalize_customer_id | `float('nan')` | `""` |
| step1 | normalize_customer_id | `123.0` | `"123"` |
| step1 | is_valid_customer_id | `"合计"` | `False` |
| step1 | is_valid_customer_id | `"C001"` | `True` |
| step1 | detect_table_type | 含 2+ 日期列的文件 | `"multi"` |
| step1 | detect_table_type | 无日期列的文件 | `"simple"` |
| step1 | merge_n_tables_fast | 重复列同值文件 | 合并为一个字段 |
| step1 | merge_n_tables_fast | 重复列异值文件 | 保留为 field, field_2 |
| step1 | build_column_map | 合并后 rows | 正确 header_path, kind, source_files |
| step2 | parse_template_hierarchy | 含合并单元格的模板 | 正确解析 header_path |
| step2 | auto_map | 精确匹配场景 | confidence="high", match_method="exact" |
| step2 | auto_map | 同义词场景 | confidence="medium", match_method="keyword" |
| step2 | auto_map | 无匹配场景 | confidence="none", matched_field=None |
| step3 | export_without_template | columns + rows | 生成有效 xlsx 文件 |
| step3 | export_with_template | template + mapping + rows | 按模板结构输出 |
| db | get_task_for_user | 其他用户的 task_id | `None` |
| db | get_task_for_user | 自己的 task_id | 返回任务字典 |

### 4.2 集成测试

**优先级: P0 — 必须立即实现**

| 场景 | 命令/脚本 | 断言 |
|------|-----------|------|
| 无模板完整流程 | step1 + step3 | 输出文件存在，行数/列数正确 |
| 有模板完整流程 | step1 + step2 + step3 | 输出文件存在，匹配率正确 |
| 20 个场景批量验证 | 遍历 test_scenarios | 全部通过 |
| 冲突处理验证 | test_cross_file_diff | 输出含来源标注 |
| 日期快照批量验证 | 遍历 test_2026* | 全部成功合并 |

### 4.3 API 测试

**优先级: P1 — 尽快实现**

| 端点 | 测试场景 | 期望 |
|------|----------|------|
| POST /api/process | 缺少 X-User-Id | 400, "缺少用户标识" |
| POST /api/process | 无文件 | 400, "没有有效的 xlsx 数据文件" |
| POST /api/process | >20 个文件 | 400, "最多允许上传 20 个文件" |
| POST /api/process | >30MB 文件 | 400, 单文件过大 |
| POST /api/process | 非 .xlsx 模板 | 400, "模板文件必须为 .xlsx 格式" |
| POST /api/process | 有效请求 | 200, 返回 task_id, status=pending |
| GET /api/task/{id}/status | 正确用户 | 200, 返回进度和状态 |
| GET /api/task/{id}/status | 错误用户 | 404, "任务不存在" |
| GET /api/task/{id}/status | 不存在的 id | 404, "任务不存在" |
| GET /api/task/{id}/download | 任务未完成 | 400, "任务未完成" |
| GET /api/task/{id}/download | 任务完成 | 200, xlsx 文件流 |
| GET /api/tasks | 分页 | 正确分页结构 |
| DELETE /admin/task/{id} | 删除存在的任务 | 200, ok=true |
| GET /admin/stats | 获取统计 | 返回 total/done/failed 等 |
| POST /admin/cleanup | 清理过期任务 | 返回 cleaned 数量 |

**并发测试:**
- 同时提交 3+ 任务，验证信号量限制（MAX_CONCURRENT_TASKS）
- 验证排队任务正确转为 processing

### 4.4 性能测试

**优先级: P2 — 后续实现**

| 场景 | 指标 | 阈值 |
|------|------|------|
| 单文件 1000 行 x 50 列 | 合并时间 | < 3s |
| 10 个文件 x 100 行 | 端到端时间 | < 10s |
| 单文件 30MB | 上传+处理 | < 60s |
| 100 个并发任务查询 | 响应时间 | < 100ms |
| 数据库 10000 条任务 | 分页查询 | < 500ms |

### 4.5 端到端测试

**优先级: P1 — 尽快实现**

```bash
# 示例 E2E 测试脚本
python -c "
from step1_merge_to_json import merge_n_tables_fast, build_column_map
from step2_parse_template_hierarchy import parse_template_hierarchy, auto_map
from step3_export_xlsx import export_with_template
from pathlib import Path

# E2E: 带模板
data_files = list(Path('data/test_20261231').glob('*.xlsx'))
rows, sh, ts, pk = merge_n_tables_fast(data_files)
columns = build_column_map(rows, sh, ts)
tmpl = parse_template_hierarchy(Path('data/template.xlsx'))
mapping = auto_map(tmpl['columns'], columns, primary_key_cn=pk)
export_with_template(tmpl['columns'], mapping, rows, Path('/tmp/e2e_output.xlsx'), primary_key_cn=pk)
assert Path('/tmp/e2e_output.xlsx').exists()
print(f'E2E template: {len(rows)} rows, {len(mapping)} cols')

# E2E: 无模板
from step3_export_xlsx import export_without_template
export_without_template(columns, rows, Path('/tmp/e2e_no_template.xlsx'), primary_key_cn=pk)
assert Path('/tmp/e2e_no_template.xlsx').exists()
print('E2E no-template: OK')
"
```

---

## 5. 具体测试用例清单

### 5.1 Step1 测试用例（~25 个）

```
TC-S1-001: normalize_text — datetime 转字符串
TC-S1-002: normalize_customer_id — 浮点数 123.0 -> "123"
TC-S1-003: normalize_customer_id — NaN -> ""
TC-S1-004: is_valid_customer_id — "合计" -> False
TC-S1-005: is_valid_customer_id — "-" -> False
TC-S1-006: is_valid_customer_id — "C001" -> True
TC-S1-007: is_valid_customer_id — 单字符 "A" -> False
TC-S1-008: detect_table_type — 含 2+ 日期列 -> "multi"
TC-S1-009: detect_table_type — 无日期列 -> "simple"
TC-S1-010: detect_primary_key — 含 "客户编号" -> ("客户编号", aliases)
TC-S1-011: detect_primary_key — 含 "分行号" -> ("分行号", aliases)
TC-S1-012: parse_simple_table — 正常表 -> rows 字典
TC-S1-013: parse_multi_table — 时序表 -> 日期__指标字段
TC-S1-014: merge_n_tables_fast — 单文件 -> 原样输出
TC-S1-015: merge_n_tables_fast — 多文件同字段同值 -> 合并
TC-S1-016: merge_n_tables_fast — 多文件同字段异值 -> field, field_2
TC-S1-017: merge_n_tables_fast — 年份后缀字段 -> 独立保留
TC-S1-018: merge_n_tables_fast — 重复主键行内冲突 -> 行号标注
TC-S1-019: build_column_map — 正确 header_path
TC-S1-020: build_column_map — 正确 kind (base/date_metric)
TC-S1-021: build_column_map — 正确 source_files
TC-S1-022: collapse_uniq_duplicate_row_fields — 同值合并
TC-S1-023: collapse_uniq_duplicate_row_fields — 异值保留
TC-S1-024: convert_rows_for_json — customer_id -> 客户编号
TC-S1-025: extract_years_from_filename — "2025年数据.xlsx" -> ["2025"]
```

### 5.2 Step2 测试用例（~20 个）

```
TC-S2-001: parse_template_hierarchy — 正确识别 field_row
TC-S2-002: parse_template_hierarchy — 合并单元格解析
TC-S2-003: parse_template_hierarchy — 动态日期占位符识别
TC-S2-004: parse_template_hierarchy — 3 层表头路径
TC-S2-005: auto_map — 精确匹配 -> high/exact
TC-S2-006: auto_map — 日期+指标联合匹配 -> high/date_hint
TC-S2-007: auto_map — 动态日期语义匹配 -> medium/latest
TC-S2-008: auto_map — 同义词匹配 -> medium/keyword
TC-S2-009: auto_map — 无匹配 -> none/None
TC-S2-010: auto_map — 主键别名识别
TC-S2-011: auto_map — 同族字段聚合
TC-S2-012: extract_column_signature — 正确提取关键词
TC-S2-013: extract_column_signature — 正确解析日期语义
TC-S2-014: build_hierarchy_tree — 树形结构正确
TC-S2-015: is_dynamic_date — "2026-xx-xx" -> True
TC-S2-016: is_dynamic_date — "2025-01-31" -> False
TC-S2-017: parse_date_semantics — exact 模式
TC-S2-018: parse_date_semantics — latest_in_year 模式
TC-S2-019: canonical_field_merge_key — "xxx_2" -> "xxx"
TC-S2-020: canonical_field_merge_key — "xxx_2025" -> "xxx_2025"
```

### 5.3 Step3 测试用例（~15 个）

```
TC-S3-001: export_without_template — 生成有效 xlsx
TC-S3-002: export_without_template — 首列为客户编号
TC-S3-003: export_without_template — 表头样式正确
TC-S3-004: export_without_template — 横向合并正确
TC-S3-005: export_with_template — 按模板列顺序输出
TC-S3-006: export_with_template — 未匹配列为空
TC-S3-007: export_with_template — 动态日期替换为实际日期
TC-S3-008: export_with_template — 同名字段合并显示
TC-S3-009: export_with_template — 值相同显示单一值
TC-S3-010: export_with_template — 值不同显示来源标注
TC-S3-011: _merge_horizontal_headers — 单列不合并
TC-S3-012: _merge_horizontal_headers — 连续同值合并
TC-S3-013: _auto_column_width — 中文字符宽度正确
TC-S3-014: _display_width — 中文按 2 计算
TC-S3-015: _apply_header_style — 3 层颜色正确
```

### 5.4 API 测试用例（~20 个）

```
TC-API-001: POST /api/process — 缺少 X-User-Id -> 400
TC-API-002: POST /api/process — 无文件 -> 400
TC-API-003: POST /api/process — 仅 ~$ 临时文件 -> 400
TC-API-004: POST /api/process — 21 个文件 -> 400
TC-API-005: POST /api/process — >30MB 文件 -> 400
TC-API-006: POST /api/process — 非 xlsx 模板 -> 400
TC-API-007: POST /api/process — >10MB 模板 -> 400
TC-API-008: POST /api/process — >200MB 总大小 -> 400
TC-API-009: POST /api/process — 有效请求 -> 200, task_id
TC-API-010: GET /api/task/{id}/status — 正确用户 -> 200
TC-API-011: GET /api/task/{id}/status — 错误用户 -> 404
TC-API-012: GET /api/task/{id}/status — 不存在 -> 404
TC-API-013: GET /api/task/{id}/download — 未完成 -> 400
TC-API-014: GET /api/task/{id}/download — 完成 -> xlsx 流
TC-API-015: GET /api/task/{id}/download — 文件丢失 -> 404
TC-API-016: GET /api/tasks — 分页正确
TC-API-017: DELETE /admin/task/{id} — 删除成功
TC-API-018: GET /admin/stats — 统计正确
TC-API-019: POST /admin/cleanup — 清理过期任务
TC-API-020: 并发 — 超出信号量限制的任务排队
```

### 5.5 DB 测试用例（~10 个）

```
TC-DB-001: create_task — 正确插入
TC-DB-002: get_task — 正确查询
TC-DB-003: get_task_for_user — 归属校验通过
TC-DB-004: get_task_for_user — 归属校验失败 -> None
TC-DB-005: update_task — 正确更新
TC-DB-006: list_tasks — 分页正确
TC-DB-007: list_tasks — 状态筛选正确
TC-DB-008: list_tasks — 用户筛选正确
TC-DB-009: get_stats — 统计正确
TC-DB-010: list_expired_tasks — 返回过期任务
```

---

## 6. 实施计划

### Phase 1: 基础设施（1 天）
- [ ] 安装 pytest, pytest-asyncio, httpx
- [ ] 创建 `tests/` 目录结构
- [ ] 编写 `conftest.py`（共享 fixture：临时目录、测试数据路径、内存数据库）

### Phase 2: 核心单元测试（3 天）
- [ ] step1 单元测试（~25 个用例）
- [ ] step2 单元测试（~20 个用例）
- [ ] step3 单元测试（~15 个用例）
- [ ] db 单元测试（~10 个用例）

### Phase 3: 集成与 API 测试（2 天）
- [ ] 集成测试：20 个场景批量验证
- [ ] API 测试：~20 个端点
- [ ] E2E 测试：完整流程验证

### Phase 4: CI 集成（1 天）
- [ ] 配置 GitHub Actions / 本地 CI
- [ ] 测试覆盖率报告（pytest-cov）
- [ ] 目标覆盖率：step1/step2/step3 >= 80%，api/db >= 70%

---

## 7. 风险与建议

| 风险 | 等级 | 建议 |
|------|------|------|
| 无自动化测试，回归成本高 | 高 | 优先实现 Phase 1-2 |
| pandas/calamine 版本兼容性 | 中 | 锁定依赖版本，CI 多版本测试 |
| 大文件内存溢出 | 中 | 增加流式处理测试，监控内存 |
| 并发任务竞争条件 | 中 | 增加并发 API 测试 |
| SQLite WAL 模式数据损坏 | 低 | 定期备份，增加恢复测试 |
| 模板匹配准确率不确定 | 中 | 收集真实模板，建立匹配准确率基线 |
