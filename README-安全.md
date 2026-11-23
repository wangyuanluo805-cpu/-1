# README-安全 — 商标上报工具（trademark-web）字段加密与备份

> 部署位置：`/opt/trademark-web/README-安全.md`
> 适用：`/opt/trademark-web/`（Flask + SQLite，服务 `trademark-web`，端口 5055）
> 本文档描述证件字段加密、查重哈希、数据库备份的密钥体系与运维操作。禁止把任何密钥/口令写进代码、注释、日志或 git。

---

## ① 密钥名称 / 存放位置 / 生成命令

| 密钥 | 用途 | 算法 | 长度 |
|------|------|------|------|
| `TSZH_FIELD_KEY` | 证件字段加解密（`customers.credit_code/id_number`、`cases.credit_code/id_number`） | AES-256-GCM | 32 字节 base64 |
| `TSZH_DEDUP_KEY` | 查重哈希（`customers.credit_code_hash`，不可逆） | HMAC-SHA256 | 32 字节 base64 |

**存放位置**：`/opt/trademark-web/.env`（权限 `600`，systemd `EnvironmentFile` 只启动时读一次）。

**生成命令**（两把各自独立生成，禁止共用）：

```bash
openssl rand -base64 32   # 生成 TSZH_FIELD_KEY
openssl rand -base64 32   # 生成 TSZH_DEDUP_KEY
```

**写入 .env**：

```bash
TSZH_FIELD_KEY=<上面第一把的 base64>
TSZH_DEDUP_KEY=<上面第二把的 base64>
```

> ⚠️ 两把 key **禁止互相回退**：代码里 `_get_field_key()` 与 `_get_dedup_key()` 各自独立读取，任一缺失或不足 32 字节直接 `raise RuntimeError`，服务拒绝启动（fail-fast，无静默 fallback）。

---

## ② 密钥轮换步骤与影响面

### 轮换 `TSZH_FIELD_KEY`（字段加密 key）

**影响面**：历史已加密的 `customers` / `cases` 证件字段全部用旧 key 加密，换 key 后旧密文无法解密，**必须先解密重加密**。

**步骤**（先在备份上演练，再动生产）：

1. 备份数据库：`cp /opt/trademark-web/trademark.db /opt/trademark-web/trademark.db.bak.$(date +%Y%m%d)`
2. 生成新 key，改 `/opt/trademark-web/.env` 里的 `TSZH_FIELD_KEY`
3. **先用旧 key 解回明文**：临时保留旧 key，写一个临时脚本用旧 key 批量 `decrypt_field` 回写明文（或从最近一次 `.db.enc` 备份还原旧明文后再用新 key 重加密）
4. 用新 key 重跑迁移：
   ```bash
   cd /opt/trademark-web
   python3 scripts/encrypt_existing.py   # customers 表
   python3 scripts/encrypt_cases.py      # cases 表
   ```
5. `systemctl restart trademark-web`，验收表单回显明文、导出含明文。

> 两个脚本幂等（已带 `v1.` 前缀的自动跳过），可重复跑。

### 轮换 `TSZH_DEDUP_KEY`（查重哈希 key）

**影响面**：`customers.credit_code_hash` 全部用旧 key 计算，换 key 后旧哈希查重全部失效，**必须重算哈希**。

**步骤**：

1. 备份数据库（同上）
2. 生成新 key，改 `/opt/trademark-web/.env` 里的 `TSZH_DEDUP_KEY`
3. 重算哈希（脚本内部先解密出明文，再用新 key 算 hash，幂等）：
   ```bash
   cd /opt/trademark-web
   python3 scripts/rebuild_lookup_hash.py
   ```
4. `systemctl restart trademark-web`，验收客户查重命中正常。

### 轮换备份口令（`TSZH_BACKUP_KEY` / `/opt/scripts/.backup_pass`）

**影响面**：历史 `.db.enc` 备份用旧口令加密，换口令后无法解密旧备份。

**步骤**：

1. 若需要保留历史备份，先用旧口令解密旧 `.db.enc`，再用新口令重加密（见 ④ 解密/加密命令）。
2. 更新 `/opt/scripts/.backup_pass`（权限 `600`）或环境变量 `TSZH_BACKUP_KEY`。
3. 下一次 cron（每天 3:07）即用新口令加密新备份。

---

## ③ 密文格式

证件字段密文格式（`encrypt_field` 输出）：

```
v1.<base64url(nonce12 + ct)>
```

- 前缀 `v1.` 是密文标记（也是「是否已加密」的判断依据，脚本据此跳过已加密行）。
- `nonce` = 12 字节随机数（每次加密都不同，因此**同一明文加密结果不同**，非确定性）。
- `ct` = AES-GCM 密文 + 16 字节 GCM 认证 tag（拼接在密文末尾）。
- 整体 `nonce + ct` 做 base64url（URL-safe，无 `+/`）编码。

查重哈希格式（`lookup_hash` 输出）：

```
HMAC-SHA256(TSZH_DEDUP_KEY, "credit_code:" + 明文)  → 64 位 hex 字符串
```

> 哈希是**确定性**的（同明文同 key 结果一致），用于等值查重，不可逆。

---

## ④ 数据库备份解密与恢复

**备份机制**：cron 每天 3:07 运行 `/opt/scripts/backup_dbs.py`，对所有生产库做 SQLite 在线备份到 `/var/backups/databases/`，其中 `5055-trademark` 含证件明文，备份后立即用 `openssl` AES-256-CBC 加密成 `.db.enc` 并删除明文备份。保留期 7 天。

**备份口令**：环境变量 `TSZH_BACKUP_KEY`，未设置则读 `/opt/scripts/.backup_pass`（权限 600）。

**三条核心命令**：

```bash
# 1) 手动触发备份
python3 /opt/scripts/backup_dbs.py

# 2) 解密某天备份（恢复前必须先解密）
openssl enc -d -aes-256-cbc -pbkdf2 -salt \
  -pass pass:$(cat /opt/scripts/.backup_pass) \
  -in /var/backups/databases/5055-trademark_YYYYMMDD.db.enc \
  -out /var/backups/databases/5055-trademark_YYYYMMDD.restore.db

# 3) 恢复（停服 → 替换 → 起服）
systemctl stop trademark-web
cp /var/backups/databases/5055-trademark_YYYYMMDD.restore.db /opt/trademark-web/trademark.db
chown root:root /opt/trademark-web/trademark.db
systemctl start trademark-web
systemctl status trademark-web
```

> 恢复后需确认 `systemctl is-active trademark-web` = `active`，并跑一遍 `scripts/rebuild_lookup_hash.py`（若 `.env` 的 key 与备份时的 key 不一致）。
