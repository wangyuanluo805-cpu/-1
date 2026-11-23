/* 时间展示统一口径：库内一律存 UTC，展示时统一 +8（Asia/Shanghai，无夏令时） */
(function () {
  function parseUtc(s) {
    var m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})(?::(\d{2}))?/);
    if (!m) return null;
    return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3], +m[4], +m[5], +(m[6] || 0)));
  }
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  window.tzShift = function (s) {
    var d = parseUtc(s);
    if (!d) return s || '';
    d = new Date(d.getTime() + 8 * 3600 * 1000);
    return d.getUTCFullYear() + '-' + pad(d.getUTCMonth() + 1) + '-' + pad(d.getUTCDate()) +
      ' ' + pad(d.getUTCHours()) + ':' + pad(d.getUTCMinutes()) + ':' + pad(d.getUTCSeconds());
  };
  window.tzDate = function (s) { return window.tzShift(s).slice(0, 10); };
  window.tzMD = function (s) { return window.tzShift(s).slice(5, 16); };
  window.tzMDshort = function (s) { return window.tzShift(s).slice(5, 10); };
})();
