"""双目录统一：uploads/（legacy 只读回退目录）文件复制到 private/attachments/。

规则：
- 同名且 md5 相同 → 跳过
- 同名但 md5 不同 → 复制为 <原名>_legacy.<ext>，记日志，不覆盖
- 无同名 → 复制
- 复制后校验 md5；不删除 legacy 原件（保留 30 天只读回退期）

对账表：legacy 文件数 / 已迁 / 跳过 / 冲突 / DB 引用解析失败数（必须为 0）。

用法：
    python scripts/migrate_legacy_uploads.py [web目录]

默认 web 目录：web/（本脚本同级上一级）。
"""
import os
import sys
import hashlib
import shutil

WEB_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT_WEB = WEB_DIR


def md5(path):
    h = hashlib.md5()
    with open(path, 'rb') as f:
        for chunk in iter(lambda: f.read(65536), b''):
            h.update(chunk)
    return h.hexdigest()


def main():
    web_dir = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_WEB
    legacy_dir = os.path.join(web_dir, 'uploads')
    target_dir = os.path.join(web_dir, 'private', 'attachments')
    if not os.path.isdir(legacy_dir):
        print(f'legacy 目录不存在：{legacy_dir}')
        sys.exit(1)
    os.makedirs(target_dir, exist_ok=True)

    # DB 引用解析：收集 cases / renewal_monitor 里的裸文件名（非 / 开头、非空）
    db_refs = set()
    db_path = os.path.join(web_dir, 'trademark.db')
    if os.path.isfile(db_path):
        import sqlite3
        conn = sqlite3.connect(db_path)
        for (v,) in conn.execute(
            "SELECT trademark_image FROM cases "
            "WHERE trademark_image IS NOT NULL AND trademark_image != '' "
            "AND trademark_image NOT LIKE '/%'"
        ):
            db_refs.add(v)
        for (v,) in conn.execute(
            "SELECT trademark_image FROM renewal_monitor "
            "WHERE trademark_image IS NOT NULL AND trademark_image != '' "
            "AND trademark_image NOT LIKE '/%'"
        ):
            db_refs.add(v)
        conn.close()

    legacy_files = sorted(
        f for f in os.listdir(legacy_dir)
        if os.path.isfile(os.path.join(legacy_dir, f))
    )

    migrated = skipped = conflict = verify_fail = 0
    for fname in legacy_files:
        src = os.path.join(legacy_dir, fname)
        dst = os.path.join(target_dir, fname)
        src_md5 = md5(src)
        if os.path.exists(dst):
            if md5(dst) == src_md5:
                skipped += 1
                continue
            base, ext = os.path.splitext(fname)
            newname = f'{base}_legacy{ext}'
            newdst = os.path.join(target_dir, newname)
            shutil.copy2(src, newdst)
            if md5(newdst) != src_md5:
                verify_fail += 1
                print(f'  [校验失败] {fname} -> {newname}')
            conflict += 1
            print(f'  [冲突] {fname} -> {newname}（同名不同内容，不覆盖）')
        else:
            shutil.copy2(src, dst)
            if md5(dst) != src_md5:
                verify_fail += 1
                print(f'  [校验失败] {fname}')
            migrated += 1
            print(f'  [迁移] {fname}')

    # DB 引用解析失败：DB 引用的裸文件名在 legacy 目录缺失（文件物理丢失）
    resolve_fail = 0
    for ref in sorted(db_refs):
        if not os.path.isfile(os.path.join(legacy_dir, ref)):
            resolve_fail += 1
            print(f'  [解析失败] DB 引用 {ref} 在 legacy 目录缺失')

    print('—— 对账表 ——')
    print(f'legacy 文件数：{len(legacy_files)}')
    print(f'已迁：{migrated}')
    print(f'跳过：{skipped}')
    print(f'冲突：{conflict}')
    print(f'DB 引用解析失败数：{resolve_fail}（必须为 0）')
    print(f'复制后校验失败：{verify_fail}（必须为 0）')


if __name__ == '__main__':
    main()
