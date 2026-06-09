# CLAUDE.md — 商标上报工具

> 项目层 | 上级通用配置：`C:\Users\罗抱抱\Desktop\CLAUDE.md`
> 本文件记录商标上报工具特有的技术细节。

## 项目概述

读取 NCL 商标分类数据库 + 客户填报模板 → 自动生成四 Sheet Excel 商标注册申请文件。

## 本地路径

- **项目根目录**：`C:\Users\罗抱抱\Desktop\claude-code\商标上报工具\`
- **核心脚本**：`rebuild_tool.py`
- **数据库**：`goods_database_new.xlsx`（商品/服务项目数据库）
- **分类参考**：`NCL12-2025_官方.xlsx`（尼斯分类官方数据）
- **转换脚本**：`convert_ncl.py`（NCL 官方数据转换）
- **输出文件**：`trademark_tool_NEW.xlsx`
- **模板文件**：`商标注册自动化工具.xlsx`

## 服务器路径

| 路径 | 用途 |
|------|------|
| `/root/trademark-tool/` | 服务器端商标工具目录 |
| `/root/trademark-tool/rebuild_tool.py` | 核心生成脚本 |
| `/root/trademark-tool/goods_database_new.xlsx` | 商品数据库 |
| `/root/trademark-tool/trademark_tool_NEW.xlsx` | 生成输出 |

## 关键规则

| 规则 | 原因 |
|------|------|
| 禁止用 `''` 初始化 A 列单元格 | COUNTA 会计数空字符串，导致全公式链崩溃 |
| 修改 Sheet 1 行号后必须同步 Sheet 3 引用 | 行号偏移会导致信息带入错位 |
| 改完必须在 Excel 中实测联动效果 | 公式正确≠Excel 中联动正确 |
| 确认书格式对照 Word 模板设计 | 打印盖章是刚性需求 |
| B 列宽度至少 10 | 防止大数字显示 ### |

## 经验教训

### 开发铁律（2026.05）
- 开工前必须拿参考样本（如 Word 确认书模板）对照设计，"功能可用" ≠ "用户能直接用"
- 打印确认书使用黑白简洁风格，与数据 Sheet 的蓝色表头分离，打印/盖章场景的格式是刚性需求
- 改完必须在 Excel 中实测联动效果，公式正确≠Excel 中联动正确

> 最后更新：2026.06.04

## Web 应用（2026.06.04 新增）

商标上报工具已 Web 化，支持异地使用：

| 页面 | 地址 |
|------|------|
| 登录 | `https://tianshengzhihe.com.cn/trademark/login` |
| 案件列表 | `https://tianshengzhihe.com.cn/trademark/` |

**登录账号**：beyondream / beyondream

**功能**：新建案件 → 填写申请人信息（含商标图样上传） → 搜索勾选商品 → 预览打印确认书 → 锁定案件 → 下载商标局导入表(.xlsx)

**关键功能（v2.0，2026.06.04）**：
- 商标图样上传（JPG/PNG ≤200KB），拖拽+点击，客户端校验
- 确认书按 Word 模板格式：楷体14pt，A4 单页，商品+图样双栏并列
- 案件锁定机制（状态：draft → confirmed，锁定后不可修改）
- localStorage 草稿自动保存（每5秒）
- 确认书签章线右对齐，页宽25%

**服务器**：
- 路径：`/opt/trademark-web/`
- 端口：5055（内部）
- 服务：`systemctl status trademark-web`
- 数据库：`/opt/trademark-web/trademark.db`（SQLite，11,073 条商品）
- 上传目录：`/opt/trademark-web/uploads/`
- 数据库新增字段：`trademark_image TEXT`, `status TEXT DEFAULT 'draft'`

**v2.1 更新（2026.06.04）**：
- 申请人地址 + 日期：后端增加必填校验（前端 required + 后端拦截空值）
- 商标说明：输入商标名称后自动生成模板文字并填入文本框（中文名称/图样/颜色组合自动适配）
- 案件表单布局：左右双栏（左侧表单 + 右侧商标图样上传），视觉更紧凑
- Git 仓库：`https://github.com/wangyuanluo805-cpu/trademark-tool`

**v2.2 更新（2026.06.04）**：
- 多用户系统：管理员（admin）+ 客户（client）角色分离，cases 表增加 user_id 外键
- 管理员全局可见所有案件，客户仅见自己案件
- 管理员可创建/禁用/删除客户账号（后台管理页 `/trademark/admin/users`）
- 手机号+短信验证码注册（SMS 当前 DEV_MODE，生产需配置阿里云 AK）
- 登录页：密码登录 + 手机注册双标签页
- 申请人地址：省/市/区三级联动下拉菜单（JSON 嵌入，31省约3000条）
- 注册类别：1-45 类下拉菜单带名称（如"第25类-服装鞋帽"）
- 全部字段增加商标局官方填写指引（灰色提示文字）
- 商品选择页：搜索框加大居中 + 「智能推荐」按钮
- 智能推荐：每个类别自动选10个类似群 × 含义最广商品（名称最短算法）
- 数据库新增：sms_codes 表、similar_groups 表
- 认证 token 增加 role + user_id 字段，新增 admin_required 装饰器

> 工作总结详见 `工作总结_20260604.md`。原有 Excel 工具（`rebuild_tool.py` + `商标注册自动化工具.xlsx`）保留不变，作为离线备选方案。
