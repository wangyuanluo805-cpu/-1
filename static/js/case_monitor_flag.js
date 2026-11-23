// 续展案件「来源监控」标签：区分「来源监控已删除」vs「手动创建」
// 依据 audit_log 中是否存在 action='清理孤儿监控引用' 且 target_id=case_id 的记录。
// 同一判断函数，index.html（列表）与 renewal_form.html（顶部提示）共用，禁止各写一遍。
(function () {
  var clearedIds = null;

  window.loadClearedMonitorIds = async function () {
    if (clearedIds) return clearedIds;
    var set = new Set();
    try {
      var r = await fetch('/trademark/api/audit-log?limit=5000');
      if (r.ok) {
        var logs = await r.json();
        (logs || []).forEach(function (e) {
          if (e.action === '清理孤儿监控引用' && e.target_id != null) {
            set.add(Number(e.target_id));
          }
        });
      }
    } catch (err) {}
    clearedIds = set;
    return set;
  };

  // 返回续展案件「来源监控」标签：'来源监控已删除' / '手动创建' / ''（非续展或有关联监控）
  window.monitorSourceLabel = function (c) {
    if (!c || c.case_type !== 'renewal') return '';
    if (c.renewal_monitor_id) return '';
    if (clearedIds && clearedIds.has(Number(c.id))) return '来源监控已删除';
    return '手动创建';
  };
})();
