# Implementation Plan: ATP 系统测试用例库

## Overview

按五个阶段实施。已完成项已勾选；未勾选项见每项下的说明。现有脚本用例、Task、TaskLog、Report 和旧 `/api` 接口只做兼容联动，未改动其请求/响应契约。

实现文件（`ATP/` 下）：

- 模型/迁移：`backend/models/case_library.py`、`backend/database/migrations/versions/003_system_case_library.py`
- 校验/DTO：`backend/schemas/case_extra_schema.py`、`backend/schemas/case_dto.py`
- 服务：`backend/services/{case_library_common,case_library_serializers,version_service,batch_copy_service,template_sync_service,case_run_link}.py`
- 接口（`/api/v1`）：`backend/api/{projects,case_stages,case_templates,case_project,coverage,template_proposals}.py`
- 联动钩子：`backend/services/task_service.py`（创建关联 / 结束回写 / 取消回写）、`backend/services/report_service.py`（报告回写）
- 前端：`frontend/src/api/systemCaseLibrary.ts`、`frontend/src/components/{ProjectSwitcher,CaseContentForm,CaseExtraForm,VersionDiffView}.vue`、`frontend/src/views/{TemplateLibrary,ProjectCaseLibrary,CoverageMatrix,TemplateProposal,CaseStageConfig}View.vue`、`router/index.ts`、`layouts/MainLayout.vue`、`views/TaskListView.vue`
- 文档：`docs/ATP使用说明.md` 第十五至十七章

## Tasks

## Phase 1：基础与项目

- [x] 1.1 核实技术栈并记录差异
  - 前端为 Vue 3 + Element Plus（非 React）；接口目录为 `api/`（非 `routers/`）；默认库实际为 MySQL（`.env`），模型/迁移同时兼容 SQLite。
- [x] 1.2 开放问题采用默认方案
  - 阶段 `EVT/DVT/PVT/MP/其他`（`CASE_STAGES`）；版本号 `^[A-Za-z0-9._-]{1,32}$`；版本全部保留；项目用例同样版本化。
- [x] 1.3 九张表的 SQLAlchemy 模型（原文八张 + `atp_project_member`）
- [x] 1.4 Alembic 迁移 003，已在临时 SQLite 验证 upgrade → downgrade → re-upgrade
- [x] 1.5 项目 CRUD 与项目级权限（非成员一律 403，不泄露项目存在性；归档项目仅 admin 可见）
- [x] 1.6 阶段配置接口；新建项目时初始化五个内置阶段
- [x] 1.7 三类扩展字段严格 schema（拒绝未知字段、类型错配）
- [x] 1.8 前端全局项目切换器

## Phase 2：公共模板库与版本

- [x] 2.1 模板 CRUD（仅 admin 写；按类别校验扩展字段；被引用时禁止删除）
- [x] 2.2 `version_service` 快照（新建和每次编辑都插入不可变版本）
- [x] 2.3 模板版本列表与详情（含每版本被复制次数）
- [x] 2.4 字段级递归差异（JSON Pointer 路径，`extra` 展开到字段）
- [x] 2.5 复用次数（批量复制同一事务内递增）
- [x] 2.6 前端模板库列表（分类 Tab、检索、复用次数）
- [x] 2.7 前端模板编辑器（按类别动态表单，含测量值/公差）
- [x] 2.8 前端版本历史与并排差异视图

## Phase 3：批量复制与项目用例

- [x] 3.1 `batch_copy_service`（预检、冲突检测 标题+阶段+版本号、skip/overwrite/keep_both、强事务）
- [x] 3.2 `POST /case-templates/batch-copy`
- [x] 3.3 项目用例 CRUD（多维筛选；停用阶段禁止新建）
- [x] 3.4 项目用例版本快照与历史
- [x] 3.5 从历史版本另存为新版本
- [x] 3.6 前端批量复制四步向导（勾选→配置→确认→结果，结果页跳转并高亮）
- [x] 3.7 前端项目用例列表（筛选 + 更新标记）
- [x] 3.8 前端用例详情（来源模板、版本历史、执行时间线）

## Phase 4：更新提示与反哺

- [x] 4.1 模板新版本时标记引用它的项目用例 `update_available`
- [x] 4.2 同步模板更新（覆盖模板字段，保留负责人/阶段/版本号/执行参数/关联脚本/执行记录）
- [x] 4.3 本地有修改时需二次确认（`LOCAL_MODIFIED`，前端二次确认后 `force=true`）
- [x] 4.4 忽略更新（直到模板再次发布新版本）
- [x] 4.5 提案提交与审核（剔除项目专属字段；待审提案不进模板库；并发终审只成功一次；驳回必须填原因）
- [x] 4.6 前端更新提示与差异视图
- [x] 4.7 前端提案管理页（admin 审核；其他用户查看自己的提案和驳回原因）

## Phase 5：联动、矩阵与验收

- [x] 5.1 关联脚本用例与「执行」跳转（任务创建页预填；手动执行登记；都没有时提示 `NO_SCRIPT_CASE_LINKED`）
- [x] 5.2 任务/报告结果回写 `atp_case_run`（幂等；自定义步骤走任务创建钩子，命令序列走 `link-tasks` + 查询时刷新）
- [x] 5.3 覆盖矩阵接口（型号×阶段 × 三类，最新执行结果，空白格标记）
- [x] 5.4 前端覆盖矩阵（空白格高亮、点击下钻带筛选）
- [ ] 5.5 接口自动化测试（覆盖全部 AC 的非期望场景）
  - 本次按约定未新增测试文件。已用临时端到端脚本跑过 46 项检查（验收清单 1–15 中除真机外的场景），全部通过，脚本已删除。需要时可据此转成 `backend/tests/test_case_library.py`。
- [ ] 5.6 真机端到端联调：建模板 → 批量复制 → 编辑 → 执行 → 回写 → 矩阵
  - 需在真实设备与 MySQL 环境手工验证，尤其是 MySQL 上执行迁移 003。
- [x] 5.7 使用说明新增第十五至十七章，更新功能清单与菜单一览

## Notes

- 回归：现有后端测试 246 项通过；`tests/test_device_service.py` 有 3 项失败，失败点在 `services/device_service.py`（本次未改动该文件），属于既有问题。
- 前端 `npm run build`（vue-tsc + vite）通过。
- 不在本期范围：缺陷模块（AC-9.5 的「创建缺陷」入口未做）、提案 1 年保留期的自动清理（配置项 `CASE_PROPOSAL_RETENTION_DAYS` 已预留）。

## Task Dependency Graph

```json
{
  "waves": [
    {"id": 0, "tasks": ["1.1", "1.2", "1.3", "1.7"]},
    {"id": 1, "tasks": ["1.4", "1.5", "1.6", "1.8"]},
    {"id": 2, "tasks": ["2.1", "2.2", "2.3", "2.4", "2.5"]},
    {"id": 3, "tasks": ["2.6", "2.7", "2.8"]},
    {"id": 4, "tasks": ["3.1", "3.2", "3.3", "3.4", "3.5"]},
    {"id": 5, "tasks": ["3.6", "3.7", "3.8"]},
    {"id": 6, "tasks": ["4.1", "4.2", "4.3", "4.4", "4.5"]},
    {"id": 7, "tasks": ["4.6", "4.7"]},
    {"id": 8, "tasks": ["5.1", "5.2", "5.3"]},
    {"id": 9, "tasks": ["5.4", "5.5"]},
    {"id": 10, "tasks": ["5.6", "5.7"]}
  ]
}
```
