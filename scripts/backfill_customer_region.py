#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""J5 一次性回填：按 region_mixin 同名省市县解析 customers.contact_address → province/city/district/street。
只解析「省+市+区」三级全命中的；解析不出写入 evidence/j5/unresolved_customers.csv，绝不瞎填。
只读 contact_address 原值（不改不删），只写 4 个新列。"""
import os, json, sqlite3, csv, sys

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DB = os.environ.get('TM_DB') or os.path.join(BASE, 'trademark.db')
REGION_JS = os.path.join(BASE, 'static', 'js', 'region_mixin.js')
EV_DIR = os.path.join(BASE, 'evidence', 'j5')


def load_region():
    txt = open(REGION_JS, encoding='utf-8').read()
    i = txt.index('_regionData:')
    j = txt.index('{', i)
    depth = 0
    for k in range(j, len(txt)):
        c = txt[k]
        if c == '{':
            depth += 1
        elif c == '}':
            depth -= 1
            if depth == 0:
                return json.loads(txt[j:k + 1])
    raise ValueError('regionData 解析失败')


def parse_addr(addr, region):
    """复刻 region_mixin.parseAddress：首个命中的省→首个命中省内的 city；该 city 内最后一个命中 district 生效。"""
    if not addr:
        return None
    for prov, cities in region.items():
        if prov not in addr:
            continue
        for city, d in cities.items():
            if city not in addr:
                continue
            dsts = d if isinstance(d, list) else list(d.keys())
            hit = None
            for dist in dsts:
                if dist in addr:
                    idx = addr.index(dist) + len(dist)
                    hit = (prov, city, dist, addr[idx:].strip())
            if hit:
                return hit
    return None


def main():
    os.makedirs(EV_DIR, exist_ok=True)
    region = load_region()
    conn = sqlite3.connect(DB)
    conn.row_factory = sqlite3.Row
    rows = conn.execute(
        "SELECT id, name, IFNULL(contact_address,'') AS addr FROM customers ORDER BY id"
    ).fetchall()
    resolved = 0
    unresolved = []
    for r in rows:
        addr = (r['addr'] or '').strip()
        hit = parse_addr(addr, region)
        if hit:
            prov, city, dist, street = hit
            conn.execute(
                "UPDATE customers SET province=?, city=?, district=?, street=? WHERE id=?",
                (prov, city, dist, street, r['id'])
            )
            resolved += 1
            print('RESOLVED id=%s -> %s/%s/%s | street=%s' % (r['id'], prov, city, dist, street[:40]))
        else:
            unresolved.append((r['id'], r['name'], r['addr']))
    conn.commit()
    csv_path = os.path.join(EV_DIR, 'unresolved_customers.csv')
    with open(csv_path, 'w', newline='', encoding='utf-8-sig') as f:
        w = csv.writer(f)
        w.writerow(['id', 'name', 'contact_address'])
        for row in unresolved:
            w.writerow(row)
    prov_cnt = conn.execute("SELECT COUNT(*) FROM customers WHERE IFNULL(province,'')<>''").fetchone()[0]
    print('SUMMARY resolved=%d unresolved=%d province_nonempty=%d csv=%s' %
          (resolved, len(unresolved), prov_cnt, csv_path))
    conn.close()
    return 0


if __name__ == '__main__':
    sys.exit(main())
