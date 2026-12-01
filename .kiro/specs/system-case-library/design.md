# Design Document: ATP 系统测试用例库

## Overview

本设计实现《ATP 自动化测试平台·系统测试用例库需求文档 v1.0》：项目管理、阶段与自定义版本、公共模板和不可变版本、批量复制、项目用例和不可变版本、模板更新提示/同步/忽略、模板提案审核、覆盖矩阵，以及与现有脚本用例、任务、报告的联动。

固定技术决策：

- 前端使用 Vue 3 + TypeScript + Vite + Element Plus、Vue Router、Pinia、Axios，不引入 React。
- 后端使用 FastAPI、async SQLAlchemy、Alembic、JWT；接口模块放在 `ATP/backend/api/`，不建立 `routers/`。
- 新接口统一使用 `/api/v1`，响应兼容 `ApiResponse<T>`：`{code, message, data}`。
- 使用原文八张业务表，并仅为授权项目和成员隔离补充 `atp_project_member`，共九张新表。
- 模板版本、项目用例版本全部保留且不可变；`atp_case_run` 固定关联执行时的项目用例版本。
- 旧脚本只通过 `linked_script_case_id` 关联，不修改旧脚本模块、表、文件和已有 `/api` 契约。

## Architecture

```mermaid
graph TD
  UI[Vue 3 + TS + Element Plus] --> CLIENT[Axios /api/v1]
  CLIENT --> API[backend/api]
  API --> AUTH[JWT + 平台权限 + atp_project_member]
  API --> SVC[系统用例库 services]
  SVC --> DB[(async SQLAlchemy)]
  DB --> TABLES[原文八表 + atp_project_member]
  SVC --> LEGACY[现有 TestCase / Task / TaskLog / Report]
  LEGACY --> SCRIPT[linked_script_case_id only]
```

## Components and Interfaces

| 位置 | 职责 |
|---|---|
| `backend/api/` | `/api/v1` 路由、JWT 依赖、参数和响应适配 |
| `backend/schemas/` | Pydantic DTO、版本正则、三类 `extra` 严格 schema |
| `backend/services/` | 授权、版本、复制、同步、提案、矩阵、运行联动和事务 |
| `backend/models/` | 九张表的 SQLAlchemy 模型 |
| `backend/database/migrations/` | Alembic upgrade/downgrade |
| `frontend/src/` | Vue 页面、API client、Pinia store、路由和权限展示 |

## Data Models

| 表名 | 关键字段与约束 | 职责 |
|---|---|---|
| `atp_project` | `id`, `project_code` unique, `name`, `description`, `status`, audit fields | 项目主记录 |
| `atp_project_member` | `id`, `project_id` FK, `user_id` FK, `role`, audit fields；unique(project,user) | **原文模型缺口补充**，实现项目成员授权隔离 |
| `atp_case_stage` | `id`, `project_id` FK, `name`, `sort_order`, `is_default`, `enabled`, `custom_versions_json`；unique(project,name) | 默认/自定义阶段及项目自定义版本 |
| `atp_case_template` | `id`, `template_key` unique, `name`, `category`, `case_type`, `tags_json`, `status`, `current_version_id`, audit fields | 公共模板主记录 |
| `atp_template_version` | `id`, `template_id` FK, `version`, `title`, `preconditions_json`, `steps_json`, `expected_result`, `case_type`, `extra_json`, `content_hash`, audit fields；unique(template,version) | 完整不可变模板版本 |
| `atp_case_project` | `id`, `project_id` FK, `case_key`, `name`, `stage_id`, `custom_version`, `owner_id`, `priority`, `tags_json`, `notes`, `execution_params_json`, `source_template_id`, `source_template_version_id`, `ignored_template_version_id`, `current_version_id`, `status`, audit fields；unique(project,case_key) | 项目用例、来源和项目专属字段 |
| `atp_case_project_version` | `id`, `case_project_id` FK, `version`, full content, `case_type`, `extra_json`, `project_fields_json`, `linked_script_case_id`, `source_template_version_id`, `content_hash`, audit fields；unique(case_project,version) | 完整不可变项目用例版本 |
| `atp_case_run` | `id`, project/case/version FKs, `linked_script_case_id`, `task_id`, `report_id`, `status`, `execution_params_json`, `duration_ms`, `error_summary`, timestamps | 固定版本的执行历史及任务/报告桥接 |
| `atp_template_proposal` | project/version FKs, nullable `target_template_id`, `proposal_type`, `content_json`, `reason`, `status`, submit/review fields, nullable `created_template_version_id` | 模板提案及一次性审核 |

九张表之外不新增替代系统用例、快照、执行映射或 Diff 业务表。同步预览差异按请求计算；执行历史由 `atp_case_run` 保存。

### 类型、约束和迁移

- 主键、时间和 JSON 使用 SQLAlchemy 可移植类型；核心查询不依赖数据库专属 JSON 运算。
- `atp_template_version` 与 `atp_case_project_version` 只开放 INSERT/SELECT。内容变化插入新完整版本，再更新主记录 `current_version_id`。
- 版本号统一按 `^[A-Za-z0-9._-]{1,32}$` 校验；复合唯一约束作为并发最终防线。
- 完整版本按稳定 JSON 规范化并计算 SHA-256；数组保留顺序。
- Alembic 按外键顺序创建九表，降级只删除九表，不修改任何已有表或数据。

## Validation

### 三类 `extra` JSON

提供互斥的 `FirmwareExtraV1`、`StructureExtraV1`、`HardwareExtraV1` Pydantic 模型。模型按 v1.0 原文字段定义使用严格类型和 `extra="forbid"`，校验必填项、枚举、数值范围及嵌套结构。模板、项目用例、复制、同步、提案审批和执行前复用同一校验器；`case_type` 与 schema 不匹配时返回 422。

### 权限矩阵

| 动作 | platform admin | owner | project admin | editor | viewer |
|---|---:|---:|---:|---:|---:|
| 项目/用例/矩阵/运行只读 | ✓ | ✓ | ✓ | ✓ | ✓ |
| 项目设置与成员 | ✓ | ✓ | ✓ | － | － |
| 阶段与自定义版本 | ✓ | ✓ | ✓ | － | － |
| 用例、复制、同步/忽略、执行、提案 | ✓ | ✓ | ✓ | ✓ | － |
| 公共模板维护/审核 | ✓ | 按平台模板权限 | 按平台模板权限 | － | － |

项目列表、详情、矩阵、提案和运行查询均在 SQL 层使用“平台管理员 OR `EXISTS atp_project_member`”限制范围。owner 转移在一个事务内先增加新 owner，再降级旧 owner，任何序列不得产生零 owner。

## Copy, Sync and Proposal

### 阶段与版本

项目创建事务插入 `EVT/DVT/PVT/MP/其他`。自定义阶段仅影响所属项目。项目自定义版本绑定项目和阶段，按统一正则校验并在同项目同阶段唯一。已被引用的阶段/版本只能停用，历史仍显示原值。

### 批量复制

请求包含目标项目、模板版本列表、统一冲突策略和幂等键。服务先预检全部项目权限、模板版本、`extra` 和冲突，再在单事务执行：

- `skip`：保留冲突项目用例并返回跳过。
- `overwrite`：保留项目用例主记录，只新增完整不可变项目版本。
- `keep_both`：以确定性后缀生成项目内唯一标识和名称，创建独立项目用例。

内容使用序列化级深拷贝并记录来源模板版本。除显式 skip 外任一失败导致整批回滚。相同幂等键与相同请求摘要返回首次结果；同键不同摘要返回 409。

### 模板更新、同步和忽略

更新候选为模板当前版本晚于项目来源版本，且不等于被忽略版本。预览返回字段级变更和项目/模板版本 ID、hash，不写数据库。提交时重新核对令牌，任一端变化返回 409。

同步采用目标模板的标题、前置条件、步骤、期望、类型和 `extra`，并从当前项目版本原样保留项目、阶段、自定义版本、负责人、优先级、项目标签、备注、执行参数及 `linked_script_case_id`。同步只新增项目版本。忽略只记录被忽略模板版本；更高版本出现时重新提示，撤销忽略不改变项目内容。

### 提案审核

提案保存指定项目版本的公共内容快照，剔除项目专属字段。状态为 `pending → approved|rejected`。条件更新 `WHERE status='pending'` 保证并发终审最多一次。批准更新模板时新增模板版本；批准新模板时原子创建模板和首版本；拒绝不创建模板数据。

## Coverage and Execution

### 覆盖矩阵

矩阵不新增表。查询先按项目成员、阶段、自定义版本、分类、类型、负责人、优先级、标签和状态限定用例，再用可移植子查询为每个项目用例选择指定维度下最新有效 `atp_case_run`。无运行映射为 `not_run`，其他映射为稳定状态。聚合和下钻复用同一过滤条件；停用/归档维度保留历史可复现性。

### 现有链路联动

项目版本仅保存 `linked_script_case_id`。执行服务先使用旧模块公开查询能力验证脚本，再复用现有 Task、TaskLog、设备锁、执行器及 ReportService，并创建固定项目版本的 `atp_case_run`。任务/报告回写通过 task/run ID 幂等定位，更新状态、report ID、耗时和去敏错误。旧 `/api/test-cases`、`/api/tasks`、`/api/reports` 契约保持不变。

## API and Frontend

所有新接口位于 `/api/v1`：

| 资源 | 主要接口 |
|---|---|
| 项目/成员 | `/projects`，`/projects/{id}/members` |
| 阶段/项目版本 | `/projects/{id}/stages`，`/stages/{id}/versions` |
| 模板/版本 | `/case-templates`，`/case-templates/{id}/versions` |
| 批量复制 | `POST /projects/{id}/cases:batch-copy` |
| 项目用例/版本 | `/projects/{id}/cases`，`/project-cases/{id}/versions` |
| 更新同步/忽略 | `/project-cases/{id}/template-update`，`/sync:preview`，`/sync`，`/ignore-template-version` |
| 提案/审核 | `/project-case-versions/{id}/proposals`，`/template-proposals/{id}:approve|:reject` |
| 覆盖矩阵 | `/projects/{id}/coverage-matrix` 及 `/cases` 下钻 |
| 运行历史 | `/project-case-versions/{id}/runs`，`/projects/{id}/case-runs`，`/case-runs/{id}` |

Vue 页面包括项目/成员/阶段配置、模板和版本历史、项目用例和版本历史、批量复制向导、更新同步/忽略、提案审核、覆盖矩阵下钻、运行及 Task/Report 追溯。前端按权限控制入口，但服务端独立鉴权；409 时保留用户输入和选择。

## Correctness Properties

### Property 1: 版本字符串接受条件

任意字符串被阶段自定义版本、模板版本和项目用例版本接受，当且仅当匹配 `^[A-Za-z0-9._-]{1,32}$`；同一父实体下并发创建相同版本最多一个成功。

**Validates: Requirements 2.3, 2.4, 3.2, 5.3**

### Property 2: 两类版本永久不可变

任意模板版本或项目用例版本在后续编辑、同步、覆盖复制、归档和执行后，其行、内容和 hash 均不改变或删除，只能新增版本。

**Validates: Requirements 3.3, 3.5, 5.4, 5.5, 5.6, 6.4**

### Property 3: 三类 extra schema 互斥且严格

任意 `case_type` 和 JSON 被接受，当且仅当满足该类型 v1.0 schema；删除必填字段、改变严格类型、增加未声明字段或使用另一类型结构均被拒绝。

**Validates: Requirements 3.4, 5.4**

### Property 4: 批量复制深拷贝隔离

任意合法模板版本复制后的项目版本公共内容与源值相等；后续新增任一侧版本不会改变另一侧已有版本。

**Validates: Requirements 4.1, 4.2, 5.6**

### Property 5: 三种冲突策略语义

任意冲突集合中，`skip` 保持冲突项不变，`overwrite` 只新增项目版本，`keep_both` 创建唯一项目用例；非冲突项均正确创建来源关系。

**Validates: Requirements 4.3, 4.4, 4.5**

### Property 6: 批量原子性与幂等

任意非 skip 故障点发生后，要么全部预期写入存在，要么全部不存在；相同幂等键和请求重复任意次数与执行一次结果相同。

**Validates: Requirements 4.6, 4.7**

### Property 7: 同步保留项目专属字段

同步后公共字段等于目标模板，所有项目专属字段等于同步前项目值，旧项目版本和旧模板版本保持不变。

**Validates: Requirements 6.2, 6.3, 6.4**

### Property 8: 忽略范围正确

忽略模板版本 V 后不提示 V；出现更高版本时重新提示；撤销忽略恢复提示，整个过程不改变项目内容或项目版本数量。

**Validates: Requirements 6.5, 6.6**

### Property 9: 同步并发令牌

预览后只要项目当前版本或目标模板版本变化，旧令牌提交必返回 409 且不新增项目版本。

**Validates: Requirements 6.7**

### Property 10: 提案终审唯一

同一 pending 提案的并发审核最多一个成功；批准恰好创建一个模板版本，拒绝不创建模板版本，项目专属字段永不进入模板版本。

**Validates: Requirements 7.2, 7.3, 7.4, 7.5, 7.6**

### Property 11: 默认阶段与项目隔离

每个项目创建后恰有 `EVT/DVT/PVT/MP/其他`；对一个项目的阶段或自定义版本操作不改变其他项目，停用不破坏历史引用。

**Validates: Requirements 2.1, 2.2, 2.5**

### Property 12: 执行关联固定且回写幂等

每个成功受理的执行始终指向执行时项目版本和脚本 ID；重复任务/报告回写任意次数与回写一次结果相同。

**Validates: Requirements 9.3, 9.4, 9.5, 9.6, 9.8**

### Property 13: 旧模块零改写

复制、同步、提案或关联执行不改变旧脚本文件和旧脚本用例记录；项目版本只保存 `linked_script_case_id`，旧执行链自身允许的任务/报告写入除外。

**Validates: Requirements 9.1, 9.2, 9.7**

### Property 14: 项目数据隔离

项目列表、详情、矩阵、提案和运行数据仅来自用户在 `atp_project_member` 获授权的项目（平台管理员例外）；成员变更不能使 owner 数降为零。

**Validates: Requirements 1.3, 1.4, 1.5, 8.5**

### Property 15: 矩阵聚合可推导

矩阵每个阶段/自定义版本单元格计数，等于按相同条件分组并为每个用例选择最新有效运行后的计数；下钻明细数与聚合数一致。

**Validates: Requirements 8.1, 8.2, 8.3, 8.6**

## Error Handling

- 401：JWT 缺失/失效；403：权限不足；404：资源不存在；409：版本重复、幂等冲突、同步令牌过期、提案已审核；422：版本格式或 `extra` 错误。
- 所有错误使用 `ApiResponse` 兼容外壳。数据库异常完整回滚并映射稳定错误码，不暴露 SQL、JWT、其他项目数据或设备凭据。
- 任务在数据库提交后启动；启动失败时把现有 Task 和 `atp_case_run` 标为失败，并保留运行历史。

## Testing Strategy

- 单元/属性测试：版本规则、三类 `extra`、hash、不可变版本、三种复制策略、同步字段、提案状态机、矩阵和权限。
- API 集成测试：401/403/404/409/422、稳定分页、成员隔离、强事务、同步/忽略、提案、运行追溯。
- 迁移测试：空库、已有 ATP 库升级和降级，只创建/删除九张指定表。
- 兼容回归：现有脚本用例、Task、TaskLog、Report 和 `/api` 测试；文件 hash/数据快照证明旧模块未被改写。
- 前端验证：`vue-tsc`、Vite production build、组件交互和权限渲染，确认没有 React 依赖。
- 数据库兼容：SQLite 必测；其他支持方言进行 Alembic/SQLAlchemy 编译及可用环境集成测试。