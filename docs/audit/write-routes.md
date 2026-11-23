# 写入路径审计 — 商标上报工具（trademark-web）

> 只读诊断，不改业务。枚举 app.py 全部 POST/PUT/DELETE 写入路由，标注数据来源。
> 数据来源四类：**A 表单**（前端表单字段，后端白名单/校验）、**B 后端回填**（从 DB 读数据生成，不信任前端）、**C 只传 codes/id 反查**（前端只传主键/编码，后端查库）、**D 不确定/信任前端**。
> ⚠️ 标红 = 前端内存列表直传，需警惕。

| # | 路由 | 方法 | 作用 | 数据来源 |
|---|------|------|------|---------|
| 1 | `/trademark/login` | POST | 密码登录 | A 表单（username/password） |
| 2 | `/trademark/register` | POST | 手机号注册 | A 表单（phone/code） |
| 3 | `/trademark/api/sms/send` | POST | 发短信验证码 | A 表单（phone） |
| 4 | `/trademark/api/poa/generate` | POST | 生成委托书 | A 表单（poa 字段） |
| 5 | `/trademark/api/case` | POST | 新建/编辑案件（含 registrations、fee_total） | A 表单（fields 白名单） |
| 6 | `/trademark/api/case/<id>/upload-image` | POST | 上传商标图样 | 文件上传 |
| 7 | `/trademark/api/case/<id>/lock` | POST | 锁定案件 draft→confirmed | C 只传 id |
| 8 | `/trademark/api/case/<id>` | DELETE | 删除案件 | C 只传 id |
| 9 | `/trademark/api/customer/<id>` | POST | 更新客户档案（含 credit_code_hash 重算） | A 表单（fields 白名单） |
| 10 | `/trademark/api/customer/<id>/followup` | POST | 新增跟进记录 | A 表单（channel/content） |
| 11 | `/trademark/api/deadline/<id>/status` | POST | 更新期限状态 | C 只传 id + status（白名单校验） |
| 12 | `/trademark/api/customer/profile` | POST | 客户改自己档案 | A 表单（contact 字段白名单） |
| 13 | `/trademark/api/classify/upload-image` | POST | 下单页图样上传 | 文件上传 |
| 14 | `/trademark/api/upload-temp-image` | POST | 下单页图样上传（临时） | 文件上传 |
| 15 | `/trademark/api/portal/demand` | POST | 🔴 提交自助需求单（存 cases+类别+商品+费用） | **D 信任前端**：商品 name/类似群/类别 全用前端提交值；`fee_total` 直接落库不重算 |
| 16 | `/trademark/api/case/<id>/status-log` | POST | 追加生命周期状态（🔴 status 无白名单） | A 表单（status/notes，任意文本可写入 cases.status） |
| 17 | `/trademark/api/case/<id>/fees` | POST | 添加费用（🔴 amount 无范围校验） | A 表单（description/amount/paid，float 直落） |
| 18 | `/trademark/api/fees/<id>` | DELETE | 删除费用 | C 只传 id |
| 19 | `/trademark/api/renewal/import` | POST | 续展表单导入 xlsx（返回数组，不落库） | 文件上传 |
| 20 | `/trademark/api/renewal-monitor` | POST | 手动添加监控 | A 表单 |
| 21 | `/trademark/api/renewal-monitor/import` | POST | 权大师 xlsx 导入落库 | 文件上传（解析→落库） |
| 22 | `/trademark/api/renewal-monitor/<id>` | DELETE | 删除监控 | C 只传 id |
| 23 | `/trademark/api/renewal-monitor/batch-delete` | POST | 批量删除监控 | C 只传 ids |
| 24 | `/trademark/api/renewal-monitor/batch-update` | PUT | 批量更新公司信息（同步 cases） | A 表单（allowed 白名单） |
| 25 | `/trademark/api/renewal-monitor/<id>` | PUT | 单条更新监控（同步 cases） | A 表单（updatable 白名单） |
| 26 | `/trademark/api/renewal-monitor/<id>/generate` | POST | 生成续展文件 ZIP | B 后端回填（从 monitor 读数据） |
| 27 | `/trademark/api/renewal-monitor/batch-generate` | POST | 批量生成文件 ZIP | B 后端回填 |
| 28 | `/trademark/api/renewal-monitor/<id>/to-case` | POST | 监控转案件（幂等） | B 后端回填（从 monitor 读数据） |
| 29 | `/trademark/api/renewal-monitor/batch-to-case` | POST | 批量转案件（幂等） | B 后端回填 |
| 30 | `/trademark/api/case/<id>/categories` | POST | 更新案件类别 | A 表单（categories 数组） |
| 31 | `/trademark/api/case/<id>/items` | POST | 保存商品明细（已修复：只传 code 反查） | C 只传 codes 反查（code→goods 表） |
| 32 | `/trademark/api/goods/smart-recommend` | POST | 智能推荐商品 | C 只传 category 反查 |
| 33 | `/trademark/api/admin/users` | POST | 创建客户账号 | A 表单（phone/password） |
| 34 | `/trademark/api/admin/users/<id>/toggle` | POST | 禁用/启用账号 | C 只传 id |
| 35 | `/trademark/api/admin/users/<id>` | DELETE | 删除账号（案件归属转管理员） | C 只传 id |

## 结论

- **数据来源分类**：A 表单 20 处、B 后端回填 4 处、C 只传 codes/id 8 处、文件上传 6 处、**D 信任前端 1 处**（`api_portal_demand`，见下）。
- **🔴 前端内存列表直传（信任前端商品 name + fee_total）**：仅 `api_portal_demand`（app.py:1990）。客户可调，商品名/类似群/类别/费用全部取前端提交值，`_auto_case_fee` 不再重算价格。登记 bug-log，本次 B 段不改业务。
- **🔴 无白名单的自由文本写入**：`api_case_status_log_add`（status 任意字符串直写 cases.status，无枚举校验）、`api_case_fees_add`（amount 任意 float，无范围校验）。见 bug-log / status-machines。
- 其余 20 处 A 表单均有字段白名单或校验；31/32 号已改为「只传 code 反查」（修复了智能推荐丢商品的历史 bug，见 bug-log BUG-001）。
