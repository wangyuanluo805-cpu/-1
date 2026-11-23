# 缺陷登记 — 商标上报工具（trademark-web）

> 只读诊断产物。每条一行，不合并。B2/B3/B4 审计发现的差异逐条登记。
> 状态：✅已修 / ⚠️未修（仅登记不改）/ ❓待确认

| 编号 | 现象 | 影响面 | 根因一句话 | 验证方式（可执行断言） | 状态 |
|------|------|--------|-----------|----------------------|------|
| BUG-001 | 智能推荐选 80 项落库只剩 20 项 | 数据（商品明细静默丢失，案件 BY-IP2026111001 存 80 剩 20） | 前端 `saveItems` 只取 `self.goods`，智能推荐商品未并入 `self.goods` 被丢弃 | 选 80 项保存后 `SELECT COUNT(*) FROM case_items WHERE case_id=?` 应为 80 | ✅ 已修（前端只传 code + 后端反查，见 write-routes #31） |
| BUG-002 | 多类案件金额漏算超项加收（case 108 应 7280 实 6400） | 财务（少收 ¥880） | 历史补录「按类别数核定」只乘类别数，未含每类超出 10 项 +¥80 | 按 classify.html 公式重算 case 108：8×800+3×80+8×80=7280 ≠ 6400 | ⚠️ 未修（历史补录遗留） |
| BUG-003 | 类别与商品明细不一致（case 31 类别 9/28/35 有记录但 0 商品） | 数据（3 个空类别混入计费/导出） | case_categories 有 8 类，case_items 只覆盖 5 类 | `SELECT category FROM case_categories WHERE case_id=31` 与 `SELECT DISTINCT category FROM case_items WHERE case_id=31` 差集={9,28,35} | ⚠️ 未修（仅登记，不补数据） |
| BUG-004 | 孤儿监控 4 件：case 87→mon117、case 94→mon118、case 96→mon83、case 97→mon17（renewal_monitor_id 指向已删除监控） | 数据（关联断裂，续展追溯失效） | 监控条目被删除后 cases.renewal_monitor_id 未置空 | `SELECT c.id, c.renewal_monitor_id FROM cases c WHERE c.renewal_monitor_id IS NOT NULL AND c.renewal_monitor_id NOT IN (SELECT id FROM renewal_monitor)` 返回 4 行：(87,117)(94,118)(96,83)(97,17) | ⚠️ 未修（仅登记，根因待查：监控是被删还是 id 错填） |
| BUG-005 | 费用描述项数陈旧（case 108 描述「8类2项」实际约 90 项） | 体验（描述误导） | `_auto_case_fee` 用提交时 item_count，历史补录手填 2 项后未更新 | 比对 fees.description 与 case_items 实际 COUNT | ⚠️ 未修 |
| BUG-006 | 续展/变更/转让无自动价格（900 为口头价） | 财务（价格不可追溯、无公式） | 仅注册类 classify.html 有 fee 计算，续展/变更/转让表单无价格逻辑 | grep renewal_form/change_form/transfer_form 无 fee 计算；fees 默认空 | ⚠️ 未修（登记，B 段不改业务） |
| BUG-007 | toCase 成功后不刷新监控列表 | 体验（被转条目仍显示「监控中」直到手动刷新） | `toCase`（index.html:1666）成功后只切表单，未调 `loadMonitor()/loadAlerts()` | 点「转为案件」后观察列表条目状态未变「已转案件」 | ⚠️ 未修 |
| BUG-008 | 无 generated_at 字段 | 数据（无法追溯最后生成文件时间） | cases 表无文件生成时间戳列 | `PRAGMA table_info(cases)` 无 generated_at | ⚠️ 未修（加列需评估，本次不改表结构） |
| BUG-009 | 放弃监控无二次确认 | 体验（误点即放弃） | `discardMonitor`（index.html:1615）直接 PUT 无 confirm | 点「放弃」无弹窗直接变「已放弃」，对照 deleteMonitor/toCase 均有 confirm | ⚠️ 未修 |
| BUG-010 | portal_demand 信任前端商品名 + 费用总额 | 数据/财务（client 可伪造商品名/金额） | `api_portal_demand`（app.py:1990）商品 name/类别/fee_total 全取前端提交值，后端不重算 | client 提交 `fee_total=1` 后查 fees.amount=1（无校验） | ⚠️ 未修（登记，见 write-routes 🔴） |
| BUG-011 | 历史图样路径映射与物理位置不一致（case 108 图样 500） | 数据/体验（详情页+确认书 DOCX 取不到图） | `_image_filepath`/`/trademark/uploads/` 只查 `private/attachments/`，case 108 文件遗留 `uploads/` 目录 | 修复前 `curl /trademark/uploads/case_108_1794536058.jpg` = 500；修复后 = 200 | ✅ 已修（只读回退到 legacy uploads/，见 50R） |
| BUG-012 | 验收测试误写生产库（case 108 trademark_image 被测试上传覆盖） | 流程（真实案件数据被污染） | 指令-50 A4/A5 上传测试直接作用于真实 case 108，未用临时 case | 断言：验收上传/拒绝留痕测试必须写入新建临时 case，不得改动任何真实 case 字段 | ⚠️ 流程整改（本次 50R 起：测试写入只允许临时 case） |
| BUG-013 | 新案件列表 categories 读错表显示为空 | 数据/体验（工作台+案件列表 categories 空） | `_workbench_cases`/`api_cases` 的 categories 子查询取 `case_registrations`（转让表），新案件类别在 `case_categories` 故为空；且 case 31 类别漂移（9/28/35 有记录 0 商品） | `SELECT c.id FROM cases c WHERE c.case_type='new' AND COALESCE((SELECT GROUP_CONCAT(category) FROM case_categories WHERE case_id=c.id),'') != (SELECT GROUP_CONCAT(DISTINCT category) FROM case_items WHERE case_id=c.id)` 修复前 8 条、修复后 0 条 | ✅ 已修（50S：COALESCE 双表 + items 保存同步 case_categories + backfill） |
| BUG-014 | 费用台账「口径」列未加 | 体验（台账无待核定/已核定标识） | 前端 index.html fees 表未加口径列；本次仅后端 api_fees_summary 透出 caliber 字段 | `GET /api/fees/summary` 返回 fees[].caliber 应='待核定'（notes 含待人工核定）或 '已核定'；前端列待单独改版 | ⚠️ 后端已透出，前端列未加（登记，超出本次范围） |

> 本次 B 段「只诊断、不改业务、不补数据」，以上 ⚠️ 项均未改动，仅登记存档。
> 50R 补正：BUG-004 补全 renewal_monitor_id 值；新增 BUG-011（已修）、BUG-012（流程整改）。
> 50S 补正：新增 BUG-013（categories 读错表，已修）、BUG-014（费用台账口径列，后端已透出）。
