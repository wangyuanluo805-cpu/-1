# 状态机审计 — 商标上报工具（trademark-web）

> 只读诊断。逐字段列：合法值 | 谁能改 | 改后在哪可见 | 是否可回退。

## cases.status（案件状态，核心字段）

| 合法值 | 谁能改 | 改后在哪可见 | 是否可回退 |
|--------|--------|--------------|-----------|
| `draft`（默认） | admin 建单/编辑；client 提交需求单 | 案件列表、工作台 | — |
| `confirmed` | admin `/lock` 端点；client 下单后由状态流转 | 案件列表（锁定标记） | **可**：无后端回退端点，需直接改库或再走 status-log |
| `已提交商标局` / `已受理` / `初审公告` / `注册公告` / `已注册`（中文 5 态） | admin `/api/case/<id>/status-log` POST | 案件列表时间线、客户自助端（`_customer_display_status`） | **可**：status-log 追加任意状态即可覆盖 |

**⚠️ 后端无白名单**：`api_case_status_log_add`（app.py:2116）对 `status` 只做非空校验，任意字符串都写入 `case_status_log.status` 并**同步覆盖 `cases.status`**。即 admin 可写入任意非法状态（如 `foo`），导致前端 `statusOptions`（5 个合法中文态）外的脏值，`_customer_display_status`（app.py:1809）会把未知态归为「草稿」。

## case_status_log.status（生命周期时间线，只增）

| 合法值 | 谁能改 | 改后在哪可见 | 是否可回退 |
|--------|--------|--------------|-----------|
| 任意字符串（前端限定 5 个中文态，后端不限） | admin `/api/case/<id>/status-log` POST | 案件详情时间线弹窗 | 无编辑/删除端点，**不可回退**（只增，历史不可改） |

## renewal_monitor.status（续展监控状态）

| 合法值 | 谁能改 | 改后在哪可见 | 是否可回退 |
|--------|--------|--------------|-----------|
| `active`（默认，监控中） | admin 手动添加/导入；PUT 恢复 | 监控列表（默认筛选「监控中」） | — |
| `converted`（已转案件） | 转案件/批量转案件成功后自动置 | 监控列表「已转案件」（默认隐藏） | **可**：PUT 回 `active` |
| `discarded`（已放弃） | admin PUT `/api/renewal-monitor/<id>` | 监控列表「已放弃」（筛选可见） | **可**：PUT 回 `active`（restoreMonitor） |

> ⚠️ 已知问题：`discardMonitor`（index.html:1615）**无 confirm 二次确认**，点「放弃」立即 PUT discarded，与 `deleteMonitor`/`toCase` 的 confirm 不一致（见 bug-log）。

## deadlines.status（期限事件状态）

| 合法值 | 谁能改 | 改后在哪可见 | 是否可回退 |
|--------|--------|--------------|-----------|
| `pending`（默认） | 生成期限事件时默认 | 客户详情、工作台临期角标 | — |
| `done` | admin `/api/deadline/<id>/status` POST | 客户详情 | **可**：POST 回 pending |
| `dismissed` | admin 同上 | 客户详情 | **可**：POST 回 pending |

> 该字段有白名单校验（app.py:1731 `status not in ('pending','done','dismissed')` → 400），是唯一带后端枚举校验的状态字段。

## users.disabled（账号禁用）

| 合法值 | 谁能改 | 改后在哪可见 | 是否可回退 |
|--------|--------|--------------|-----------|
| `0`（默认启用） | admin `/api/admin/users/<id>/toggle` POST 切换 | 用户管理列表 | — |
| `1`（禁用） | admin 同上（**不能禁用 admin**，app.py:3759） | 用户管理列表 | **可**：toggle 切回 |

## 三个已知问题（写入 bug-log）

1. **toCase 未刷新监控列表**（index.html:1666）：`toCase` 成功后切到续展表单，但不调 `loadMonitor()`/`loadAlerts()`，被转条目仍显示「监控中」直到手动刷新（对照 discardMonitor/restoreMonitor 均刷新）。
2. **无 generated_at 字段**：cases 无「最近生成文件时间」字段，文件生成动作不落时间戳，无法追溯最后导出时间。
3. **discard 无二次确认**（index.html:1615）：`discardMonitor` 直接 PUT 无 confirm，误点即放弃（对照 deleteMonitor:1636、toCase:1667 均有 confirm）。
