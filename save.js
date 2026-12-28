// Saves answers to the Google Sheet when the form is opened with a personal link (#k=code).
// Without a personal link the form works as before and saves only in this browser.
var SAVE_URL = 'https://script.google.com/macros/s/AKfycbwJLyDvad3IYHuLWHm9zwA5U7Q6vFJBO9epKmU7zyK1_XAHFH49gdzeaIGIzpBDfxea/exec';

function FormSync(o) { // o: form, key, get(), set(answers), rows(), name(), ready(), status element
  var m = /[#&]k=([^&]*)/.exec(location.hash), code = m ? m[1].toLowerCase() : '';
  var on = !!(code && SAVE_URL), key = o.key + (code ? ':' + code : '');
  var dirty = {}, n = 0, busy = false, loaded = false, timer = 0, wait = 0, stopped = false;
  var api = { on: on, key: key };
  window.addEventListener('hashchange', function () { location.reload(); });

  function say(t) { o.status.textContent = t; }
  function bad(t) { say(t); o.bad(t); }
  function call(body, keep) {
    body.code = code; body.form = o.form;
    var c = new AbortController(), t = setTimeout(function () { c.abort(); }, 30000), s = JSON.stringify(body);
    // text/plain avoids a CORS preflight, which Apps Script cannot answer
    return fetch(SAVE_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: s, signal: c.signal, keepalive: !!keep && s.length < 20000 })
      .then(function (r) { return r.json(); }).finally(function () { clearTimeout(t); });
  }
  function later(ms) { clearTimeout(timer); timer = setTimeout(api.flush, ms); }
  function failed(error) {
    if (error === 'code') { stopped = true; bad('הקישור האישי לא תקין. בקשו קישור חדש ממי ששלח אותו.'); return; }
    if (error === 'big') { stopped = true; say('התשובות ארוכות מדי לשמירה. העתיקו ושלחו אותן בסוף השאלון.'); return; }
    wait = Math.min(wait ? wait * 2 : 4000, 60000);
    say(loaded || api.hadLocal ? 'אין חיבור כרגע. התשובות שמורות במכשיר הזה ויישלחו שוב.' : 'טוען את התשובות. מנסים שוב…');
    later(wait);
  }
  function load() {
    busy = true; say('טוען תשובות שמורות…');
    call({ action: 'load' }).then(function (r) {
      busy = false;
      if (!r.ok) return failed(r.error);
      wait = 0;
      var a = r.answers || {}, mine = o.get();
      Object.keys(dirty).forEach(function (k) { if (mine[k] === undefined) delete a[k]; else a[k] = mine[k]; });
      loaded = true; o.set(a); say('כל התשובות נשמרו');
      if (Object.keys(dirty).length) later(500);
    }).catch(function () { busy = false; failed(); });
  }
  api.dirty = function () { return Object.keys(dirty); };
  api.start = function (hadLocal, unsent) {
    api.hadLocal = hadLocal;
    (unsent || []).forEach(function (k) { dirty[k] = ++n; });
    if (code && !/^[a-f0-9]{32}$/.test(code)) { on = api.on = false; return bad('הקישור האישי לא שלם. פתחו שוב את הקישור המלא שקיבלתם.'); }
    if (!on) return say('התשובות נשמרות רק במכשיר הזה');
    load();
  };
  api.mark = function (keys) {
    if (!on) return;
    keys.forEach(function (k) { dirty[k] = ++n; });
    if (stopped) return;
    say('שומר…'); if (!wait) later(2000);
  };
  api.flush = function (keep) {
    if (!on || stopped || busy) return;
    if (!loaded) return load();
    var sent = Object.assign({}, dirty), keys = Object.keys(sent), a = o.get(), ch = {};
    if (!keys.length) return;
    keys.forEach(function (k) { ch[k] = a[k] === undefined ? null : a[k]; });
    busy = true; clearTimeout(timer);
    call({ action: 'save', changes: ch, rows: o.rows(), name: o.name() }, keep === true).then(function (r) {
      busy = false;
      if (!r.ok) return failed(r.error);
      wait = 0;
      keys.forEach(function (k) { if (dirty[k] === sent[k]) delete dirty[k]; });
      o.saved();
      if (Object.keys(dirty).length) later(300); else say('כל התשובות נשמרו');
    }).catch(function () { busy = false; failed(); });
  };
  window.addEventListener('online', function () { wait = 0; api.flush(); });
  document.addEventListener('visibilitychange', function () { if (document.visibilityState === 'hidden') api.flush(true); });
  return api;
}
