# 开始执行任务前，仔细阅读本文件

> 本文记录商标上报工具开发中反复出现的错误模式。每次开始任务前读一遍，避免重蹈覆辙。

---

## 模式一：Python `in` 子串匹配陷阱

**现象**：用 `in` 检查拼接字符串中的关键词时，子串意外命中。

**典型案例**：
- `'renewal' in 'renewal_transfer'` → True（应为 False）
- `'续展' in '撤回商标续展注册申请'` → True（应为 False）
- `kw in clean` 匹配 checkbox 文本时，"商标续展注册申请"命中"撤回商标续展注册申请"

**正确做法**：
- 拼接标识符场景（如 `renewal_transfer`）：用 `scenario.split('_')` 拆分后再 `in parts`
- 前缀匹配场景（checkbox 关键词）：用 `str.startswith(kw)` 替代 `kw in str`
- **禁止直接用 `in` 做关键词匹配，除非确认不存在子串关系**

---

## 模式二：Alpine.js mixin 属性 vs 函数混淆

**现象**：模板中 `x-for="p in provinces"` 引用不存在的属性，Alpine 静默报错，整个组件事件绑定全部失效（保存按钮、下拉菜单等无反应）。

**根因**：`regionMixin()` 提供的 `getProvinces()`/`getCities()`/`getDistricts()` 是**函数**，不是计算属性。模板中必须用函数调用语法。

**发生位置**：`transfer_form.html`、`change_form.html`（从旧版本复制时带入）

**正确做法**：
```html
<!-- ❌ 错误 — provinces 未定义 -->
<template x-for="p in provinces" :key="p">

<!-- ✅ 正确 — 函数调用 -->
<template x-for="p in getProvinces()" :key="p">
```

**检查方法**：修改任何一个 Alpine 模板后，打开浏览器 F12 控制台，看是否有 `undefined is not iterable` 或类似错误。有错误 = 所有按钮都无效。

---

## 模式三：python-docx 模板填充前未检查 run 结构

**现象**：`_fill_paragraph_label` 找不到下划线占位符，退化为段尾追加，导致内容出现在错误位置。

**根因**：模板可能使用：
- Word 自动编号（`decimalEnclosedCircle`）代替文字 ①
- 带前缀的下划线（`①______`）被 `strip('_')` 过滤
- 域代码（field codes）代替普通文本
- 表格内嵌套段落

**铁律**：填充任何模板字段前，**必须先用 python3 读取模板，逐 run 打印结构**：
```python
from docx import Document
doc = Document('template.docx')
for i, p in enumerate(doc.paragraphs):
    if '关键词' in p.text:
        for j, run in enumerate(p.runs):
            print(f'  run[{j}]: {repr(run.text[:80])}')
```

**禁止行为**：假设模板有下划线占位符就直接用 `_fill_paragraph_label`。先读结构，再选策略。

---

## 模式四：同类模板修改未同步

**现象**：4 个表单模板（case/renewal/transfer/change）结构相似，在一个上修了 bug 但其他三个仍有同样问题。

**已发生**：
- 类别三栏布局 → renew 改完，其他三个遗漏
- `provinces`→`getProvinces()` → transfer/change 遗漏
- 地址区域格式 → 续展已对齐，transfer/change 未对齐

**铁律**：修改任何一个 `*_form.html` 中的 UI 模式后，**立即 grep 另外三个文件检查是否需要同样改动**。

```bash
grep -n '同样模式的关键字' templates/{case,renewal,transfer,change}_form.html
```

---

## 模式五：部署后跳过浏览器验证

**现象**：`curl` 返回 200/302 就报告"部署成功"，但浏览器中页面空白、按钮无反应、下拉菜单打不开。

**根因**：curl 只验证 HTTP 层可达，不验证 JS 运行时、DOM 渲染、事件绑定。

**已发生**：
- 保存按钮无反应（Alpine 初始化失败）
- 省市区下拉无选项（`provinces` 未定义）
- 类别布局未刷新（浏览器缓存 + 未目视检查）

**铁律（来自全局 CLAUDE.md 交付前强制自检清单）**：
- [ ] 浏览器打开最终 URL，不是 curl
- [ ] 逐页目视检查布局/颜色/字号/间距
- [ ] 每个按钮点一遍，每个下拉打开一次
- [ ] F12 控制台无红色报错
- [ ] **以上四项全部通过才能报告"已完成"**

---

## 模式六：委托书场景参数设计缺陷

**现象**：`scenario` 参数用下划线拼接表示多场景组合（`renewal_transfer`），但下游用 `in` 做子串匹配导致逻辑错误。

**正确设计**：场景参数要么用独立 flags，要么在入口处拆分。不要在消费方用字符串 `in` 判断。

**当前正确实现**：
```python
# 入口：_fill_transfer_poa_pair 传纯场景名
fill_power_of_attorney(monitor, 'transfer', ...)

# 消费方：split 后精确匹配
parts = scenario.split('_')
if 'renewal' in parts: ...
if 'transfer' in parts: ...
```

---

> 最后更新：2026.07.08 — 本次会话沉淀 6 条反复错误模式
