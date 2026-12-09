// Ticket page: link looks like t.html#LYM-ABC1234/Guest%20Name. Everything is drawn on the phone, no server needed.
(function () {
  var C = window.GATE_CONFIG || {};
  var $ = function (id) { return document.getElementById(id); };
  $('ev').textContent = C.EVENT_NAME || '';
  $('dates').textContent = [C.EVENT_DATES, C.CITY].filter(Boolean).join(' · ');
  var h = decodeURIComponent(location.hash.slice(1));
  var i = h.indexOf('/');
  var code = (i < 0 ? h : h.slice(0, i)).trim().toUpperCase();
  var name = i < 0 ? '' : h.slice(i + 1).trim();
  if (!/^[A-Z]{2,5}-[A-Z0-9]{5,10}$/.test(code)) {
    $('ticket').style.display = 'none'; $('bad').style.display = 'block'; return;
  }
  var qr = qrcode(0, 'M'); qr.addData(code); qr.make();
  $('qr').innerHTML = qr.createSvgTag({ cellSize: 8, margin: 2, scalable: true }).replace(/fill="white"/g, 'fill="#dccfb4"').replace(/fill="black"/g, 'fill="#1a1a19"');
  $('name').textContent = name;
  $('code').textContent = code;
  document.title = (C.EVENT_NAME || 'Ticket') + (name ? ' · ' + name : '');
  if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(function () {});
})();
