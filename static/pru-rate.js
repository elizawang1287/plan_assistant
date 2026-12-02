/* 保诚官网「保费兑换率」美元兑港币 —— 全站统一取用
 * 规则：
 *   1) 后端 /api/pru-rate 已按香港日期缓存，一天最多访问保诚官网一次；
 *   2) 前端把当天取到的值存在 localStorage，同一天内任何页面打开都会自动带上，
 *      不必每页再点一次按钮；
 *   3) 仍可随时手改输入框，改了只影响当前页面，不会写回共享值。
 * 用法：
 *   PRU_RATE.bind({input:'hkdRate', btn:'btnPruRate', note:'rateNote', after: fn});
 */
(function () {
  var KEY = 'pru_usd_hkd';
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function todayLocal() {
    var d = new Date();
    return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
  }
  function readCache() {
    try {
      var o = JSON.parse(localStorage.getItem(KEY) || 'null');
      if (o && o.rate && o.day === todayLocal()) return o;
    } catch (e) {}
    return null;
  }
  function writeCache(o) {
    try { localStorage.setItem(KEY, JSON.stringify(o)); } catch (e) {}
  }
  function noteOf(o) {
    return '保诚官网 · 生效日 ' + (o.effective_date || '未知') + ' · USD/HKD ' + o.rate;
  }
  function fetchRate(force) {
    return fetch('/api/pru-rate' + (force ? '?force=1' : ''), { credentials: 'same-origin' })
      .then(function (r) {
        return r.json().then(function (d) {
          if (!r.ok || !d.ok) throw new Error(d.error || ('HTTP ' + r.status));
          var o = {
            day: todayLocal(),
            rate: d.usd_hkd,
            effective_date: d.effective_date,
            fetched_at: d.fetched_at || '',
            stale: !!d.stale
          };
          writeCache(o);
          return o;
        });
      });
  }
  function bind(opts) {
    opts = opts || {};
    var input = typeof opts.input === 'string' ? document.getElementById(opts.input) : opts.input;
    var btn = typeof opts.btn === 'string' ? document.getElementById(opts.btn) : opts.btn;
    var note = typeof opts.note === 'string' ? document.getElementById(opts.note) : opts.note;
    if (!input) return;
    function applyNote(o, manual) {
      if (!note) return;
      if (manual) { note.style.color = '#888'; note.textContent = '手动设定 ' + input.value; return; }
      note.style.color = o.stale ? '#c65900' : '#0f7a3d';
      note.textContent = (o.stale ? '（官网暂时取不到，用上次的值）' : '') + noteOf(o);
    }
    // 打开页面即自动套用当天共享值
    var c = readCache();
    if (c && opts.autoApply !== false) {
      input.value = c.rate;
      applyNote(c);
      if (typeof opts.after === 'function') opts.after(c);
    }
    if (btn) {
      btn.onclick = function () {
        var old = btn.textContent;
        btn.disabled = true; btn.textContent = '取汇率…';
        if (note) { note.style.color = '#888'; note.textContent = '读取官网…'; }
        fetchRate(false).then(function (o) {
          input.value = o.rate;
          applyNote(o);
          if (typeof opts.after === 'function') opts.after(o);
          if (typeof opts.onChange === 'function') opts.onChange(o);
        }).catch(function (err) {
          if (note) { note.style.color = '#c00'; note.textContent = '取汇率失败：' + err.message + '（可直接手填）'; }
        }).then(function () {
          btn.disabled = false; btn.textContent = old;
        });
      };
    }
    if (opts.manualNote !== false) {
      input.addEventListener('input', function () { applyNote(null, true); });
    }
  }
  function currentRate(fallback) {
    var c = readCache();
    return c ? c.rate : fallback;
  }
  window.PRU_RATE = { readCache: readCache, fetchRate: fetchRate, bind: bind, noteOf: noteOf, currentRate: currentRate };
})();
