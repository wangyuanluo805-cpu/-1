# legacy_tests — 遗留回归脚本（禁在生产运行）

本目录 5 个脚本为 2026-07-14 遗留回归脚本，
使用 app.test_client() 直连生产库 /opt/trademark-web/trademark.db
并会创建测试案件（TEST-V39-SINGLE 等）。

⚠ 禁止在生产环境直接运行。后续须改造为独立 tmpdir 数据库后方可使用。

文件清单：
- test_v310_confirm_table.py
- test_v36_all_fixes.py
- test_v37_category.py
- test_v38_compliance.py
- test_v39_renewal.py
