"""数据完整性只读审计脚本（幂等，纯 SELECT，不写库、不改数据）。

对 cases / case_items / case_categories / customers / renewal_monitor / fees 做 6 条对账，
输出人读表 + JSON。跑两次结果一致（无随机、无写入）。

用法：
    python scripts/audit_integrity.py [数据库路径]

默认数据库路径：web/trademark.db（本脚本同级上一级）。

说明（与计划差异，如实报告）：
  - 计划 ①「case_items vs cases.item_count」、②「cases.categories 逗号串项数 vs item_count」
    引用的列在 cases 表中不存在（无 item_count 列、无 categories 逗号串列）。
    实际 schema：商品明细在 case_items（case_id/goods_code/goods_name/category/...），
    类别在多对多表 case_categories（case_id, category），cases 仅存单个 category(INTEGER) 旧列。
  - 故 ① 改为「按案统计 case_items 行数 + 标记 case_type='new' 但 0 商品的案件」；
    ② 改为「case_categories 条数 vs case_items 覆盖的 distinct category 数，标记 0 商品的类别」。
  - ④ 的「页面显示值」无独立落库，记为「无落库显示值」（页面 fee 由 classify.html 前端实时算）。
"""
import os
import sys
import json
import sqlite3

WEB_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT_DB = os.path.join(WEB_DIR, 'trademark.db')


def q(db, sql, args=()):
    return db.execute(sql, args).fetchall()


def main():
    db_path = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_DB
    if not os.path.isfile(db_path):
        print(f'数据库不存在：{db_path}')
        sys.exit(1)

    conn = sqlite3.connect(f'file:{db_path}?mode=ro', uri=True)
    conn.row_factory = sqlite3.Row
    out = {}  # JSON 结果

    print('#' * 70)
    print('数据完整性审计（只读）')
    print(f'数据库：{db_path}')
    print('#' * 70)

    # ── ① 商品明细行数 vs 案件 ──
    print('\n【① case_items 商品明细 vs 案件】')
    rows = q(conn, '''
        SELECT c.id, c.case_no, c.case_type,
               (SELECT COUNT(*) FROM case_items ci WHERE ci.case_id=c.id) AS item_cnt,
               (SELECT COUNT(*) FROM case_categories cc WHERE cc.case_id=c.id) AS cat_cnt
        FROM cases c ORDER BY c.id
    ''')
    empty_new = [r for r in rows if r['case_type'] == 'new' and r['item_cnt'] == 0]
    zero_item_with_cat = [r for r in rows if r['item_cnt'] == 0 and r['cat_cnt'] > 0]
    print(f'  案件总数={len(rows)}')
    print(f'  case_type=new 且 0 商品（草稿未选商品，正常）：{len(empty_new)} 件')
    for r in empty_new:
        print(f'    - id={r["id"]} {r["case_no"]}')
    print(f'  有类别但 0 商品（case_categories 非空 / case_items 空，异常）：{len(zero_item_with_cat)} 件')
    for r in zero_item_with_cat:
        print(f'    - id={r["id"]} {r["case_no"]} cat_cnt={r["cat_cnt"]}')
    out['1'] = {
        'case_total': len(rows),
        'empty_new_count': len(empty_new),
        'empty_new_ids': [r['id'] for r in empty_new],
        'zero_item_with_cat_count': len(zero_item_with_cat),
        'zero_item_with_cat_ids': [r['id'] for r in zero_item_with_cat],
    }

    # ── ② case_categories 条数 vs case_items 覆盖类别 ──
    print('\n【② case_categories vs case_items 覆盖类别】')
    # 每案的 case_categories 类别集合 与 case_items 实际出现类别集合 差异
    cat_rows = q(conn, '''
        SELECT c.id, c.case_no, c.case_type,
               (SELECT COUNT(*) FROM case_categories cc WHERE cc.case_id=c.id) AS cat_cnt,
               (SELECT COUNT(DISTINCT ci.category) FROM case_items ci WHERE ci.case_id=c.id) AS item_cat_cnt
        FROM cases c ORDER BY c.id
    ''')
    mismatched = [r for r in cat_rows if r['cat_cnt'] != r['item_cat_cnt']]
    # 0 商品的类别：case_categories 有但 case_items 无
    zero_cats = []
    for r in cat_rows:
        cid = r['id']
        cc = q(conn, 'SELECT category FROM case_categories WHERE case_id=?', (cid,))
        ic = q(conn, 'SELECT DISTINCT category FROM case_items WHERE case_id=?', (cid,))
        cc_set = {x['category'] for x in cc}
        ic_set = {x['category'] for x in ic}
        empty_cats = sorted(cc_set - ic_set)
        if empty_cats:
            zero_cats.append({'case_id': cid, 'case_no': r['case_no'], 'empty_categories': empty_cats})
    print(f'  cat_cnt != item_distinct_cat_cnt 的案件：{len(mismatched)} 件')
    for r in mismatched:
        print(f'    - id={r["id"]} {r["case_no"]} case_categories={r["cat_cnt"]} item覆盖类别={r["item_cat_cnt"]}')
    print(f'  有类别但该类别下 0 商品（case_categories 存在 / case_items 无对应）的案件：{len(zero_cats)} 件')
    for z in zero_cats:
        print(f'    - id={z["case_id"]} {z["case_no"]} 空类别={z["empty_categories"]}')
    out['2'] = {
        'cat_item_mismatch_count': len(mismatched),
        'cat_item_mismatch': [{'id': r['id'], 'case_no': r['case_no'],
                               'cat_cnt': r['cat_cnt'], 'item_cat_cnt': r['item_cat_cnt']} for r in mismatched],
        'zero_goods_categories': zero_cats,
    }

    # ── ③ 五表单 customer_id 非空率 / 命中率 ──
    print('\n【③ 五表单 customer_id 非空率/命中率】')
    rows = q(conn, '''
        SELECT case_type,
               COUNT(*) AS total,
               SUM(customer_id IS NOT NULL) AS has_cid,
               SUM(customer_id IS NOT NULL AND customer_id IN (SELECT id FROM customers)) AS hit
        FROM cases GROUP BY case_type ORDER BY case_type
    ''')
    for r in rows:
        hit_rate = (r['hit'] / r['total'] * 100) if r['total'] else 0
        print(f'  {r["case_type"]:>8}: 总={r["total"]} 非空={r["has_cid"]} 命中={r["hit"]} 命中率={hit_rate:.1f}%')
    out['3'] = [dict(r) for r in rows]

    # ── ④ 金额三向：form_extra.fee_total 之和 vs fees.sum(amount) ──
    print('\n【④ 金额三向对账】')
    fe_sum = 0.0
    fe_rows = []
    for r in q(conn, 'SELECT id, case_no, form_extra FROM cases'):
        try:
            j = json.loads(r['form_extra'] or '{}')
            ft = j.get('fee_total')
            if ft is not None:
                try:
                    ftv = float(ft)
                    fe_sum += ftv
                    fe_rows.append((r['id'], r['case_no'], ftv))
                except (TypeError, ValueError):
                    pass
        except Exception:
            pass
    fees_sum = q(conn, 'SELECT COALESCE(SUM(amount),0) s FROM fees')[0]['s']
    print(f'  form_extra.fee_total 之和 = {fe_sum:.2f}（{len(fe_rows)} 条有 fee_total）')
    print(f'  fees.sum(amount)        = {fees_sum:.2f}')
    print(f'  页面显示值              = 无落库显示值（classify.html 前端实时算，不落库）')
    out['4'] = {
        'form_extra_fee_total_sum': round(fe_sum, 2),
        'form_extra_fee_total_rows': fe_rows,
        'fees_amount_sum': round(fees_sum, 2),
        'page_display_value': '无落库显示值',
    }

    # ── ⑤ 孤儿案件：cases.customer_id NOT IN customers ──
    print('\n【⑤ 孤儿案件（customer_id 指向不存在客户）】')
    orphans = q(conn, '''
        SELECT c.id, c.case_no, c.customer_id FROM cases c
        WHERE c.customer_id IS NOT NULL AND c.customer_id NOT IN (SELECT id FROM customers)
    ''')
    print(f'  孤儿案件={len(orphans)} 件')
    for r in orphans:
        print(f'    - id={r["id"]} {r["case_no"]} customer_id={r["customer_id"]}')
    out['5'] = [dict(r) for r in orphans]

    # ── ⑥ 孤儿监控：cases.renewal_monitor_id 非空且 NOT IN renewal_monitor ──
    print('\n【⑥ 孤儿监控（renewal_monitor_id 指向不存在监控）】')
    orph_mon = q(conn, '''
        SELECT c.id, c.case_no, c.renewal_monitor_id FROM cases c
        WHERE c.renewal_monitor_id IS NOT NULL
          AND c.renewal_monitor_id NOT IN (SELECT id FROM renewal_monitor)
    ''')
    print(f'  孤儿监控={len(orph_mon)} 件')
    for r in orph_mon:
        print(f'    - id={r["id"]} {r["case_no"]} renewal_monitor_id={r["renewal_monitor_id"]}')
    out['6'] = [dict(r) for r in orph_mon]

    conn.close()

    # ── JSON 输出 ──
    json_path = os.path.join(os.path.dirname(db_path), 'audit_integrity.json')
    with open(json_path, 'w', encoding='utf-8') as f:
        json.dump(out, f, ensure_ascii=False, indent=2, default=str)
    print('\n' + '=' * 70)
    print(f'JSON 结果已写：{json_path}')
    print('=' * 70)


if __name__ == '__main__':
    main()
