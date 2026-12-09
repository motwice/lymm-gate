/* Lymm Gate: offline-first QR check-in.
   The guest list lives on the phone (localStorage). Every scan is applied locally at once and
   queued; the queue is sent to the Google Sheet whenever there is signal. */
(function () {
  'use strict';
  const CFG = window.GATE_CONFIG || {};
  const $ = id => document.getElementById(id);
  const K = { auth: 'lg_auth', guests: 'lg_guests', queue: 'lg_queue', synced: 'lg_synced', sound: 'lg_sound', dupes: 'lg_dupes' };
  const load = (k, d) => { try { const v = JSON.parse(localStorage.getItem(k)); return v == null ? d : v; } catch (e) { return d; } };
  const save = (k, v) => localStorage.setItem(k, JSON.stringify(v));

  let auth = load(K.auth, null);
  let guests = load(K.guests, {});      // code -> {c,n,p,t,s,inAt,inGate}
  let queue = load(K.queue, []);        // [{id,c,at,gate,a}]
  let lastSync = load(K.synced, 0);
  let dupes = load(K.dupes, 0);
  let sound = load(K.sound, true);
  let syncing = false, online = navigator.onLine, lastError = '';

  document.title = (CFG.EVENT_NAME || 'Gate') + ' · Gate';
  $('evName').textContent = (CFG.EVENT_NAME || 'Gate') + ' gate';

  /* ---------- API ---------- */
  async function api(payload, timeoutMs) {
    if (!CFG.API_URL) throw new Error('The app is not connected to the guest sheet yet.');
    const ctl = new AbortController();
    const t = setTimeout(() => ctl.abort(), timeoutMs || 20000);
    try {
      // text/plain keeps this a "simple" request, which Google Apps Script accepts from any site.
      const r = await fetch(CFG.API_URL, { method: 'POST', body: JSON.stringify(payload), signal: ctl.signal,
        headers: { 'Content-Type': 'text/plain;charset=utf-8' }, redirect: 'follow' });
      const j = await r.json();
      if (!j.ok) throw Object.assign(new Error(j.error || 'Server error'), { server: true });
      return j;
    } finally { clearTimeout(t); }
  }

  function setGuestsFromServer(rows) {
    const g = {};
    rows.forEach(r => { g[r[0]] = { c: r[0], n: r[1], p: r[2], t: r[3], s: r[4], inAt: r[5] || 0, inGate: r[6] || '' }; });
    // Re-apply scans this phone made that the server hasn't confirmed yet.
    queue.forEach(ev => applyEvent(g, ev));
    guests = g; save(K.guests, guests);
  }
  function applyEvent(g, ev) {
    const x = g[ev.c]; if (!x) return;
    if (ev.a === 'in' && !x.inAt) { x.inAt = ev.at; x.inGate = ev.gate; }
    if (ev.a === 'undo' && x.inAt === ev.at0) { x.inAt = 0; x.inGate = ''; }
  }

  async function sync(manual) {
    if (syncing || !auth) return;
    syncing = true; renderNet();
    const sending = queue.slice();
    try {
      const j = await api({ a: 'sync', pin: auth.pin, gate: auth.gate, events: sending });
      const done = new Set(j.done || []);
      queue = queue.filter(e => !done.has(e.id)); save(K.queue, queue);
      if (j.dupes && j.dupes.length) { dupes += j.dupes.length; save(K.dupes, dupes); }
      setGuestsFromServer(j.guests || []);
      lastSync = Date.now(); save(K.synced, lastSync);
      online = true; lastError = '';
    } catch (e) {
      online = false; lastError = e.message || String(e);
      if (e.server && /pin/i.test(lastError)) { lastError = 'PIN was changed. Sign out and sign in again.'; }
      if (manual) alertLine(lastError);
    } finally { syncing = false; renderAll(); }
  }

  /* ---------- Setup ---------- */
  $('setupGo').onclick = async () => {
    const gate = $('gateIn').value.trim(), pin = $('pinIn').value.trim();
    if (!gate || !pin) { $('setupErr').textContent = 'Enter your name and the PIN.'; return; }
    $('setupGo').disabled = true; $('setupErr').textContent = 'Downloading the guest list…';
    try {
      const j = await api({ a: 'sync', pin, gate, events: [] }, 45000);
      auth = { gate, pin }; save(K.auth, auth);
      setGuestsFromServer(j.guests || []);
      lastSync = Date.now(); save(K.synced, lastSync);
      $('setupErr').textContent = ''; show();
    } catch (e) {
      $('setupErr').textContent = e.server ? e.message : (navigator.onLine === false
        ? 'No signal. The first sign-in on this phone needs internet to download the guest list. After that, scanning works offline.'
        : 'Could not reach the guest list. Check signal and try again. (' + e.message + ')');
    } finally { $('setupGo').disabled = false; }
  };

  /* ---------- Check-in logic ---------- */
  function uid() { return Date.now().toString(36) + Math.random().toString(36).slice(2, 8); }
  function checkIn(code, override) {
    const ev = { id: uid(), c: code, at: Date.now(), gate: auth.gate, a: 'in' };
    if (override) ev.override = 1;
    applyEvent(guests, ev); queue.push(ev);
    save(K.guests, guests); save(K.queue, queue);
    renderCounts(); renderNet(); sync();
    return ev;
  }
  function undo(code, at0) {
    const ev = { id: uid(), c: code, at: Date.now(), gate: auth.gate, a: 'undo', at0 };
    applyEvent(guests, ev); queue.push(ev);
    save(K.guests, guests); save(K.queue, queue);
    renderCounts(); renderNet(); sync();
  }
  function parseCode(raw) {
    const s = String(raw || '').trim().toUpperCase();
    const m = s.match(/[A-Z]{2,5}-[A-Z0-9]{5,10}/);
    return m ? m[0] : s;
  }
  const fmtTime = ms => new Date(ms).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
  const fmtDay = ms => new Date(ms).toLocaleDateString([], { weekday: 'short', day: 'numeric', month: 'short' });
  const whenTxt = ms => (new Date(ms).toDateString() === new Date().toDateString() ? '' : fmtDay(ms) + ' ') + fmtTime(ms);
  const STATUS = { unpaid: 'NOT PAID', unapproved: 'NOT APPROVED', cancelled: 'CANCELLED' };

  function handleCode(raw) {
    const code = parseCode(raw);
    const g = guests[code];
    if (!g) { beep(false); return result('bad', '✕', 'Not on the list', '', code + '<br>Do not let in. Ask them to contact the organizers.', [['OK', null, true]]); }
    if (g.inAt) { beep(false); return result('bad', '!', 'Already checked in', g.n, 'at ' + whenTxt(g.inAt) + (g.inGate ? ' · ' + esc(g.inGate) : ''), [['OK', null, true]]); }
    if (g.s !== 'ok') {
      beep(false);
      return result('warn', '!', STATUS[g.s] || g.s, g.n, (g.t ? esc(g.t) + ' · ' : '') + 'Check with the organizers before letting in.',
        [['Let in anyway', () => { const ev = checkIn(code, true); welcome(g, ev); }], ['Don\'t let in', null, true]]);
    }
    const ev = checkIn(code);
    welcome(g, ev);
  }
  function welcome(g, ev) {
    beep(true);
    result('ok', '✓', 'Welcome', g.n, g.t ? esc(g.t) : '', [['Undo', () => { undo(g.c, ev.at); }], ['Next', null, true]], 2600);
  }

  /* ---------- Result overlay ---------- */
  let resultTimer = null, resultOpen = false, cooldownUntil = 0;
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
  function result(kind, icon, title, name, subHtml, actions, autoMs) {
    resultOpen = true;
    const el = $('result'); el.className = 'result ' + kind;
    $('rIcon').textContent = icon; $('rTitle').textContent = title; $('rName').textContent = name || ''; $('rSub').innerHTML = subHtml || '';
    const box = $('rActions'); box.innerHTML = '';
    actions.forEach(([label, fn, main]) => {
      const b = document.createElement('button'); b.textContent = label; if (main) b.className = 'main';
      b.onclick = () => { closeResult(); if (fn) fn(); };
      box.appendChild(b);
    });
    clearTimeout(resultTimer);
    if (autoMs) resultTimer = setTimeout(closeResult, autoMs);
    if (navigator.vibrate) navigator.vibrate(kind === 'ok' ? 80 : [200, 80, 200]);
  }
  function closeResult() {
    clearTimeout(resultTimer); resultOpen = false; $('result').className = 'result hidden';
    cooldownUntil = Date.now() + 900; lastSeen = ''; renderFind();
  }

  /* ---------- Sound ---------- */
  let actx = null;
  function beep(good) {
    if (!sound) return;
    try {
      actx = actx || new (window.AudioContext || window.webkitAudioContext)();
      const o = actx.createOscillator(), gn = actx.createGain();
      o.type = 'square'; o.frequency.value = good ? 1320 : 220;
      gn.gain.value = 0.08; o.connect(gn); gn.connect(actx.destination);
      o.start(); o.stop(actx.currentTime + (good ? 0.12 : 0.45));
    } catch (e) { }
  }

  /* ---------- Camera scanning ---------- */
  const video = $('video');
  const canvas = document.createElement('canvas');
  const ctx = canvas.getContext('2d', { willReadFrequently: true });
  let stream = null, detector = null, scanTimer = null, lastSeen = '', lastSeenAt = 0;
  if ('BarcodeDetector' in window) { try { detector = new BarcodeDetector({ formats: ['qr_code'] }); } catch (e) { detector = null; } }

  async function startCam() {
    if (stream) return;
    try {
      stream = await navigator.mediaDevices.getUserMedia({ video: { facingMode: { ideal: 'environment' }, width: { ideal: 1280 }, height: { ideal: 720 } }, audio: false });
      video.srcObject = stream; await video.play();
      $('camStart').classList.add('hidden');
      loop();
    } catch (e) {
      stream = null;
      $('camMsg').textContent = /NotAllowed|Permission/i.test(e.name + e.message)
        ? 'Camera permission was blocked. Allow camera for this site in your browser settings, then tap below.'
        : 'Camera could not start (' + e.message + ').';
      $('camStart').classList.remove('hidden');
    }
  }
  function stopCam() {
    clearTimeout(scanTimer);
    if (stream) { stream.getTracks().forEach(t => t.stop()); stream = null; }
  }
  async function loop() {
    if (!stream) return;
    if (!resultOpen && Date.now() > cooldownUntil && video.readyState >= 2) {
      let text = null;
      try {
        if (detector) {
          const codes = await detector.detect(video);
          if (codes.length) text = codes[0].rawValue;
        } else {
          const w = video.videoWidth, h = video.videoHeight, s = Math.min(1, 720 / Math.max(w, h));
          canvas.width = Math.round(w * s); canvas.height = Math.round(h * s);
          ctx.drawImage(video, 0, 0, canvas.width, canvas.height);
          const img = ctx.getImageData(0, 0, canvas.width, canvas.height);
          const r = jsQR(img.data, img.width, img.height, { inversionAttempts: 'dontInvert' });
          if (r) text = r.data;
        }
      } catch (e) { detector = null; }
      // Ignore the same code held in front of the camera right after it was handled.
      if (text && !(text === lastSeen && Date.now() - lastSeenAt < 4000)) {
        lastSeen = text; lastSeenAt = Date.now(); handleCode(text);
      }
    }
    scanTimer = setTimeout(loop, detector ? 120 : 150);
  }
  $('camBtn').onclick = startCam;

  /* ---------- Find by name ---------- */
  function norm(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9؀-ۿ]/g, ''); }
  function renderFind() {
    if ($('findView').classList.contains('hidden')) return;
    const q = norm($('q').value);
    const list = $('list'); list.innerHTML = '';
    if (q.length < 2) { list.innerHTML = '<div class="empty">Type at least 2 letters of a name, a phone number or a code.</div>'; return; }
    const hits = Object.values(guests).filter(g => norm(g.n).includes(q) || norm(g.p).includes(q) || norm(g.c).includes(q))
      .sort((a, b) => a.n.localeCompare(b.n)).slice(0, 60);
    if (!hits.length) { list.innerHTML = '<div class="empty">No one found. They may not be on the list.</div>'; return; }
    hits.forEach(g => {
      const row = document.createElement('div'); row.className = 'row';
      const sub = [g.t, g.p].filter(Boolean).map(esc).join(' · ');
      row.innerHTML = '<div class="who"><b>' + esc(g.n) + '</b><span>' + sub + '</span></div>';
      if (g.inAt) row.insertAdjacentHTML('beforeend', '<span class="tag in">In ' + whenTxt(g.inAt) + '</span>');
      else if (g.s !== 'ok') row.insertAdjacentHTML('beforeend', '<span class="tag no">' + (STATUS[g.s] || g.s) + '</span>');
      if (!g.inAt) {
        const b = document.createElement('button'); b.textContent = 'Check in';
        b.onclick = () => handleCode(g.c);
        row.appendChild(b);
      }
      list.appendChild(row);
    });
  }
  $('q').oninput = renderFind;

  function setTab(scan) {
    $('tabScan').classList.toggle('on', scan); $('tabFind').classList.toggle('on', !scan);
    $('scanView').classList.toggle('hidden', !scan); $('findView').classList.toggle('hidden', scan);
    if (scan) startCam(); else { stopCam(); renderFind(); setTimeout(() => $('q').focus(), 50); }
  }
  $('tabScan').onclick = () => setTab(true);
  $('tabFind').onclick = () => setTab(false);

  /* ---------- Status / menu ---------- */
  function ago(ms) {
    if (!ms) return 'never';
    const m = Math.round((Date.now() - ms) / 60000);
    return m < 1 ? 'just now' : m < 60 ? m + ' min ago' : Math.round(m / 60) + ' h ago';
  }
  function renderCounts() {
    const all = Object.values(guests);
    $('cIn').textContent = all.filter(g => g.inAt).length;
    $('cAll').textContent = all.filter(g => g.s === 'ok').length;
  }
  function renderNet() {
    const dot = $('netDot'), txt = $('netTxt');
    dot.className = 'dot';
    if (syncing) { dot.classList.add('wait'); txt.textContent = 'Syncing…'; }
    else if (!online) { dot.classList.add('off'); txt.textContent = queue.length ? 'Offline · ' + queue.length + ' to send' : 'Offline · OK'; }
    else if (queue.length) { dot.classList.add('wait'); txt.textContent = queue.length + ' to send'; }
    else txt.textContent = 'Synced';
  }
  function renderAll() { renderCounts(); renderNet(); renderFind(); }
  function alertLine(msg) { $('mSync').textContent = msg; }
  function renderMenu() {
    $('mGate').textContent = 'Signed in as ' + auth.gate + ' · ' + Object.keys(guests).length + ' guests on this phone';
    $('mSync').textContent = 'Last synced ' + ago(lastSync) + (queue.length ? ' · ' + queue.length + ' check-ins waiting to send' : ' · nothing waiting')
      + (dupes ? ' · ' + dupes + ' double scans flagged in the sheet' : '') + (lastError && !online ? ' · ' + lastError : '');
    $('mSound').textContent = 'Sound: ' + (sound ? 'on' : 'off');
  }
  $('menuBtn').onclick = () => { renderMenu(); $('menu').classList.remove('hidden'); };
  $('mClose').onclick = () => $('menu').classList.add('hidden');
  $('menu').onclick = e => { if (e.target.id === 'menu') $('menu').classList.add('hidden'); };
  $('mSyncNow').onclick = async () => { $('mSync').textContent = 'Syncing…'; await sync(true); if (online) renderMenu(); };
  $('mSound').onclick = () => { sound = !sound; save(K.sound, sound); renderMenu(); };
  $('mOut').onclick = () => {
    if (queue.length && !confirm(queue.length + ' check-ins have not been sent yet. Signing out will lose them. Sign out anyway?')) return;
    if (!queue.length && !confirm('Sign out of this phone?')) return;
    [K.auth, K.guests, K.queue, K.synced, K.dupes].forEach(k => localStorage.removeItem(k));
    location.reload();
  };

  /* ---------- Boot ---------- */
  function show() {
    const signedIn = !!auth;
    $('setup').classList.toggle('hidden', signedIn);
    $('main').classList.toggle('hidden', !signedIn);
    if (signedIn) { renderAll(); setTab(true); sync(); }
  }
  window.addEventListener('online', () => sync());
  window.addEventListener('offline', () => { online = false; renderNet(); });
  document.addEventListener('visibilitychange', () => {
    if (!auth) return;
    if (document.hidden) stopCam();
    else { if (!$('scanView').classList.contains('hidden')) startCam(); sync(); }
  });
  setInterval(() => { if (auth) sync(); }, 20000);
  setInterval(() => { if (auth) renderNet(); }, 5000);
  if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => { });
  if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => { });
  show();

  // Test hook (used only by automated tests).
  window.__gate = { handleCode, sync, state: () => ({ guests, queue, online }) };
})();
