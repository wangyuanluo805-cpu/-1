content = open('/opt/trademark-web/app.py').read()

old = '''    db = get_db()
    cases = db.execute(
        "SELECT c.*, (SELECT COUNT(*) FROM case_items WHERE case_id=c.id) AS item_count "
        "FROM cases c ORDER BY c.updated_at DESC"
    ).fetchall()
    db.close()
    return render_template('index.html', cases=cases)'''

new = '''    db = get_db()
    rows = db.execute(
        "SELECT c.*, (SELECT COUNT(*) FROM case_items WHERE case_id=c.id) AS item_count "
        "FROM cases c ORDER BY c.updated_at DESC"
    ).fetchall()
    db.close()
    cases = [dict(r) for r in rows]
    return render_template('index.html', cases=cases)'''

content = content.replace(old, new)
open('/opt/trademark-web/app.py', 'w').write(content)
print('Fixed index route')
