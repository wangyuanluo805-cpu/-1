# API / 路由 权限矩阵

> 自动生成：`python3 scripts/gen_permission_matrix.py`（只读解析 app.py）。
> 角色：admin=仅管理员；client=仅客户端；any=任意登录用户；public=公开。
> 页面鉴权不符 → 302 跳转；API 鉴权不符 → 401/403 JSON。

路由总数=132｜公开=13｜仅admin=83

| 路由 | 方法 | 装饰器 | 角色 | 公开? | 备注 |
|------|------|--------|------|-------|------|
| `/favicon.ico` | GET | — | public | 是 | 无鉴权 |
| `/favicon.svg` | GET | — | public | 是 | 无鉴权 |
| `/trademark/` | GET | role_required('admin') | admin | 否 | 页面 302 跳转 |
| `/trademark/admin/users` | GET | admin_required | admin | 否 | 页面 302 跳转 |
| `/trademark/api/admin/users` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/admin/users` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/admin/users/<int:user_id>` | DELETE | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/admin/users/<int:user_id>/toggle` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/audit-log` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/case` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/case/<int:case_id>` | DELETE | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/case/<int:case_id>` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/case/<int:case_id>/categories` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/case/<int:case_id>/confirm-docx` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/case/<int:case_id>/confirm-pdf` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/case/<int:case_id>/download-all` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/case/<int:case_id>/export` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/case/<int:case_id>/fees` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/case/<int:case_id>/fees` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/case/<int:case_id>/goods-import-xlsx` | GET | api_login_required | any | 否 | API JSON 401/403 |
| `/trademark/api/case/<int:case_id>/items` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/case/<int:case_id>/items` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/case/<int:case_id>/lock` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/case/<int:case_id>/payments` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/case/<int:case_id>/payments` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/case/<int:case_id>/power-attorney-docx` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/case/<int:case_id>/power-attorney-pdf` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/case/<int:case_id>/status-log` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/case/<int:case_id>/status-log` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/case/<int:case_id>/upload-image` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/case/auto-desc` | GET | api_login_required | any | 否 | API JSON 401/403 |
| `/trademark/api/cases` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/category/suggest` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/change/<int:case_id>/generate` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/classify/upload-image` | POST | api_login_required | any | 否 | API JSON 401/403 |
| `/trademark/api/customer/<int:customer_id>` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/customer/<int:customer_id>` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/customer/<int:customer_id>/followup` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/customer/industry-recommend` | GET | api_login_required | any | 否 | API JSON 401/403 |
| `/trademark/api/customer/lookup` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/customer/my-cases` | GET | api_login_required | any | 否 | API JSON 401/403 |
| `/trademark/api/customer/payments` | POST | api_login_required | any | 否 | API JSON 401/403 |
| `/trademark/api/customer/profile` | GET | api_login_required | any | 否 | API JSON 401/403 |
| `/trademark/api/customer/profile` | POST | api_login_required | any | 否 | API JSON 401/403 |
| `/trademark/api/customers` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/dashboard` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/deadline/<int:deadline_id>/status` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/fees/<int:fee_id>` | DELETE | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/fees/summary` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/goods` | GET | api_login_required | any | 否 | API JSON 401/403 |
| `/trademark/api/goods/category-hits` | GET | api_login_required | any | 否 | API JSON 401/403 |
| `/trademark/api/goods/groups` | GET | api_login_required | any | 否 | API JSON 401/403 |
| `/trademark/api/goods/search` | GET | api_login_required | any | 否 | API JSON 401/403 |
| `/trademark/api/goods/smart-recommend` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/group-names` | GET | api_login_required | any | 否 | API JSON 401/403 |
| `/trademark/api/industry/recommend` | GET | api_login_required | any | 否 | API JSON 401/403 |
| `/trademark/api/next-case-no` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/orders` | GET | api_admin_required | admin | 否 | API JSON 401/403 |
| `/trademark/api/orders/<int:order_id>/accept` | POST | api_admin_required | admin | 否 | API JSON 401/403 |
| `/trademark/api/orders/<int:order_id>/assign` | POST | api_admin_required | admin | 否 | API JSON 401/403 |
| `/trademark/api/orders/<int:order_id>/reassign` | POST | api_admin_required | admin | 否 | API JSON 401/403 |
| `/trademark/api/orders/<int:order_id>/return` | POST | api_admin_required | admin | 否 | API JSON 401/403 |
| `/trademark/api/orders/<int:order_id>/status` | POST | api_admin_required | admin | 否 | API JSON 401/403 |
| `/trademark/api/orders/handlers` | GET | api_admin_required | admin | 否 | API JSON 401/403 |
| `/trademark/api/orders/pending-count` | GET | api_admin_required | admin | 否 | API JSON 401/403 |
| `/trademark/api/payment-config` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/payment-config` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/payments/<int:pid>/confirm` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/payments/<int:pid>/reject` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/payments/pending` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/poa/generate` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/portal/demand` | POST | api_login_required | any | 否 | API JSON 401/403 |
| `/trademark/api/portal/my-demands` | GET | api_login_required | any | 否 | API JSON 401/403 |
| `/trademark/api/pricing` | GET | — | public | 是 | 无鉴权 |
| `/trademark/api/renewal-alerts` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/renewal-monitor` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/renewal-monitor` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/renewal-monitor/<int:monitor_id>` | DELETE | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/renewal-monitor/<int:monitor_id>` | PUT | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/renewal-monitor/<int:monitor_id>/generate` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/renewal-monitor/<int:monitor_id>/to-case` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/renewal-monitor/batch-delete` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/renewal-monitor/batch-generate` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/renewal-monitor/batch-to-case` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/renewal-monitor/batch-update` | PUT | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/renewal-monitor/import` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/renewal-monitor/template` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/renewal/<int:case_id>/generate` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/renewal/import` | POST | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/renewal/template` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/search` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/sms/send` | POST | — | public | 是 | 无鉴权 |
| `/trademark/api/transfer/<int:case_id>/generate` | GET | role_required('admin') | admin | 否 | API JSON 401/403 |
| `/trademark/api/upload-temp-image` | POST | api_login_required | any | 否 | API JSON 401/403 |
| `/trademark/case/<int:case_id>` | GET | login_required | any | 否 | 页面 302 跳转 |
| `/trademark/case/<int:case_id>/confirm` | GET | login_required | any | 否 | 页面 302 跳转 |
| `/trademark/case/<int:case_id>/edit` | GET | login_required | any | 否 | 页面 302 跳转 |
| `/trademark/case/<int:case_id>/goods` | GET | login_required | any | 否 | 页面 302 跳转 |
| `/trademark/case/new` | GET | login_required | any | 否 | 页面 302 跳转 |
| `/trademark/cases` | GET | role_required('admin') | admin | 否 | 页面 302 跳转 |
| `/trademark/change/<int:case_id>` | GET | login_required | any | 否 | 页面 302 跳转 |
| `/trademark/change/new` | GET | login_required | any | 否 | 页面 302 跳转 |
| `/trademark/classify` | GET | login_required | any | 否 | 页面 302 跳转 |
| `/trademark/classify-image/<path:subpath>` | GET | login_required | any | 否 | 页面 302 跳转 |
| `/trademark/confirm` | GET | — | public | 是 | 无鉴权 |
| `/trademark/customer/` | GET | role_required('client') | client | 否 | 页面 302 跳转 |
| `/trademark/customer/<int:customer_id>` | GET | role_required('admin') | admin | 否 | 页面 302 跳转 |
| `/trademark/customer/case/<int:case_id>/bill` | GET | login_required | any | 否 | 页面 302 跳转 |
| `/trademark/customers` | GET | role_required('admin') | admin | 否 | 页面 302 跳转 |
| `/trademark/dashboard` | GET | role_required('admin') | admin | 否 | 页面 302 跳转 |
| `/trademark/favicon.ico` | GET | — | public | 是 | 无鉴权 |
| `/trademark/favicon.svg` | GET | — | public | 是 | 无鉴权 |
| `/trademark/fees` | GET | role_required('admin') | admin | 否 | 页面 302 跳转 |
| `/trademark/file/<token>` | GET | api_login_required | any | 否 | 页面 302 跳转 |
| `/trademark/goods-browser` | GET | login_required | any | 否 | 页面 302 跳转 |
| `/trademark/goods_select` | GET | — | public | 是 | 无鉴权 |
| `/trademark/login` | GET | — | public | 是 | 无鉴权 |
| `/trademark/login` | POST | — | public | 是 | 无鉴权 |
| `/trademark/logout` | GET | — | public | 是 | 无鉴权 |
| `/trademark/logs` | GET | role_required('admin') | admin | 否 | 页面 302 跳转 |
| `/trademark/orders` | GET | role_required('admin') | admin | 否 | 页面 302 跳转 |
| `/trademark/poa` | GET | login_required | any | 否 | 页面 302 跳转 |
| `/trademark/portal` | GET | login_required | any | 否 | 页面 302 跳转 |
| `/trademark/register` | GET | — | public | 是 | 无鉴权 |
| `/trademark/register` | POST | — | public | 是 | 无鉴权 |
| `/trademark/renewal/<int:case_id>` | GET | login_required | any | 否 | 页面 302 跳转 |
| `/trademark/renewal/new` | GET | login_required | any | 否 | 页面 302 跳转 |
| `/trademark/renewals` | GET | role_required('admin') | admin | 否 | 页面 302 跳转 |
| `/trademark/transfer/<int:case_id>` | GET | login_required | any | 否 | 页面 302 跳转 |
| `/trademark/transfer/new` | GET | login_required | any | 否 | 页面 302 跳转 |
| `/trademark/uploads/<filename>` | GET | role_required('admin') | admin | 否 | 页面 302 跳转 |
| `/trademark/users` | GET | role_required('admin') | admin | 否 | 页面 302 跳转 |

## 待人工确认：仅 login_required 的数据路由

> `login_required`/`api_login_required` 不区分角色，client 登录态也可能进入。
> 这些路由涉及案件/客户/账单/上传数据，需确认函数内是否做了归属校验（如 `_case_access_allowed`）。
> **本清单仅为候选，未改任何代码，交元哥定夺。**

| 路由 | 方法 | 装饰器 | 备注 |
|------|------|--------|------|
| `/trademark/api/case/<int:case_id>/goods-import-xlsx` | GET | api_login_required | api_case_goods_import_xlsx |
| `/trademark/api/case/auto-desc` | GET | api_login_required | api_case_auto_desc |
| `/trademark/api/customer/industry-recommend` | GET | api_login_required | api_customer_industry_recommend |
| `/trademark/api/customer/my-cases` | GET | api_login_required | api_customer_my_cases |
| `/trademark/api/customer/payments` | POST | api_login_required | api_customer_payments_add |
| `/trademark/api/customer/profile` | GET | api_login_required | api_customer_profile |
| `/trademark/api/customer/profile` | POST | api_login_required | api_customer_profile_update |
| `/trademark/api/portal/demand` | POST | api_login_required | api_portal_demand |
| `/trademark/api/portal/my-demands` | GET | api_login_required | api_my_demands |
| `/trademark/case/<int:case_id>` | GET | login_required | case_detail |
| `/trademark/case/<int:case_id>/confirm` | GET | login_required | confirm |
| `/trademark/case/<int:case_id>/edit` | GET | login_required | case_edit |
| `/trademark/case/<int:case_id>/goods` | GET | login_required | goods_select |
| `/trademark/case/new` | GET | login_required | case_new |
| `/trademark/customer/case/<int:case_id>/bill` | GET | login_required | customer_bill |
| `/trademark/file/<token>` | GET | api_login_required | serve_file |
| `/trademark/portal` | GET | login_required | client_portal |
