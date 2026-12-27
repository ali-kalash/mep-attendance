(function () {
  'use strict';

  var API = window.MEP_ATTENDANCE_API;
  var $ = function (id) { return document.getElementById(id); };
  var params = new URLSearchParams(location.search);
  var token = params.get('k') || '';
  var busy = false;
  var current = null;

  var SUBS = {
    in: function (s) { return 'Start of shift · ' + s.in; },
    bout: function (s) { return 'Break starts · ' + s.bout; },
    bin: function (s) { return 'Back from break · ' + s.bin; },
    out: function (s) { return 'End of shift · ' + s.out; }
  };
  var CHECK = '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="#147D87" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M5 12.5l4.5 4.5L19 7.5"/></svg>';

  /* ---------- device key (one per phone browser) ---------- */
  // The key is kept in the page address (d=...) as well as in the browser's storage.
  // Some iPhone browsers (private mode, links opened inside WhatsApp) forget storage,
  // so the saved Home Screen link brings the same key back every time.
  function deviceKey() {
    var k = params.get('d');
    if (k && /^[A-Za-z0-9-]{16,64}$/.test(k)) {
      try { localStorage.setItem('mep_att_device', k); } catch (e) {}
      return k;
    }
    k = null;
    try { k = localStorage.getItem('mep_att_device'); } catch (e) {}
    if (!k) {
      k = (window.crypto && crypto.randomUUID) ? crypto.randomUUID()
        : 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, function (c) {
            var r = Math.random() * 16 | 0; return (c === 'x' ? r : (r & 3 | 8)).toString(16);
          });
      try { localStorage.setItem('mep_att_device', k); } catch (e) {}
    }
    return k;
  }

  /* ---------- server calls ---------- */
  function call(body) {
    body.token = token;
    body.device = deviceKey();
    body.ua = navigator.userAgent;
    return fetch(API, { method: 'POST', body: JSON.stringify(body) })
      .then(function (r) { return r.json(); });
  }

  /* ---------- views ---------- */
  function show(id) {
    ['vLoading', 'vMessage', 'vMain'].forEach(function (v) { $(v).hidden = v !== id; });
  }

  function message(title, text, code, iconColor) {
    $('msgTitle').textContent = title;
    $('msgText').textContent = text;
    $('msgCode').hidden = !code;
    $('msgCode').textContent = code || '';
    $('msgIcon').innerHTML = '<svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="' + (iconColor || '#147D87') +
      '" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="7" y="2" width="10" height="20" rx="2"/><path d="M11 18h2"/></svg>';
    show('vMessage');
  }

  function handleError(res) {
    var e = res && res.error;
    if (e === 'device_pending') {
      message('Waiting for approval', 'This phone is new. Ask Ali to approve it, then tap "Check again". After that, add this page to your Home Screen and always open it from there. Your device code is:', res.code);
    } else if (e === 'device_rejected') {
      message('Phone not allowed', 'This phone is not approved for attendance. Please use your registered phone, or ask Ali.', res.code, '#8A3B1C');
    } else if (e === 'unknown_link') {
      message('Link not recognised', 'Please open the personal link that Ali sent you.', null, '#8A3B1C');
    } else {
      message('Something went wrong', 'Please check your internet connection and try again.', null, '#8A3B1C');
    }
  }

  function pillColors(s) {
    if (s === 'Present') return ['#E3F2F3', '#0F5F67'];
    if (s === 'Late') return ['#F4ECDA', '#6E5520'];
    if (s && s.indexOf('Absent') === 0) return ['#F6E3DC', '#8A3B1C'];
    if (s === 'Leave') return ['#E2ECF6', '#1F4E79'];
    if (s === 'Today') return ['#147D87', '#FFFFFF'];
    return ['#EEF2F3', '#596669'];
  }

  function render(st) {
    current = st;
    try { localStorage.setItem('mep_att_state_' + token, JSON.stringify(st)); } catch (e) {}
    if (st.next) warmLocation(); else stopLocation();
    $('hello').textContent = greeting() + ', ' + st.name;
    $('dateText').textContent = st.today;

    var pill = $('statusPill');
    pill.hidden = !st.status;
    if (st.status) {
      var c = pillColors(st.status);
      pill.textContent = st.status;
      pill.style.background = c[0];
      pill.style.color = c[1];
    }

    var grid = $('steps');
    grid.innerHTML = '';
    st.steps.forEach(function (s) {
      var b = document.createElement('button');
      b.type = 'button';
      if (s.time) {
        b.className = 'step done';
        b.disabled = true;
        b.innerHTML = '<span class="lbl">' + CHECK + esc(s.label) + '</span><span class="tm">' + esc(s.time) + '</span>';
      } else if (s.key === st.next) {
        b.className = 'step active';
        b.innerHTML = '<span class="sub">' + esc(SUBS[s.key](st.settings)) + '</span><span class="lbl">' + esc(s.label) + '</span>';
        b.addEventListener('click', function () { punch(s.key, b); });
      } else {
        b.className = 'step locked';
        b.disabled = true;
        b.innerHTML = '<span class="sub">' + esc(SUBS[s.key](st.settings)) + '</span><span class="lbl">' + esc(s.label) + '</span>';
      }
      grid.appendChild(b);
    });

    var wk = $('week');
    wk.innerHTML = '';
    st.week.forEach(function (d) {
      var status = d.status || (d.today ? 'Today' : '');
      var c = pillColors(status);
      var row = document.createElement('div');
      row.className = 'trow' + (d.today ? ' today' : '') + (status === 'Weekend' ? ' weekend' : '');
      var t = d.t.map(function (x) { return x ? x.replace(/\s?(am|pm)$/i, '') : (status === 'Weekend' ? '' : '—'); });
      row.innerHTML = '<span class="d"><span>' + esc(d.day) + '</span><small>' + esc(d.date) + '</small></span>' +
        '<span>' + esc(t[0]) + '</span><span>' + esc(t[1]) + '</span><span>' + esc(t[2]) + '</span><span>' + esc(t[3]) + '</span>' +
        (status ? '<span class="tpill" style="background:' + c[0] + ';color:' + c[1] + '">' +
          esc(status === 'Absent - completed shift' ? 'Absent*' : status) + '</span>' : '<span></span>');
      wk.appendChild(row);
    });
    $('weekRange').textContent = st.week[0].date + ' – ' + st.week[6].date;
    var standalone = window.navigator.standalone === true ||
      (window.matchMedia && window.matchMedia('(display-mode: standalone)').matches);
    $('homeTip').hidden = standalone;
    show('vMain');
  }

  function alertMsg(text, ok) {
    var a = $('alert');
    a.textContent = text;
    a.className = 'alert' + (ok ? ' ok' : '');
    a.hidden = !text;
  }

  /* ---------- tap ---------- */
  function punch(step, btn) {
    if (busy) return;
    busy = true;
    btn.classList.add('busy');
    alertMsg('');
    btn.querySelector('.sub').textContent = 'Checking your location…';

    if (!navigator.geolocation) { done(); alertMsg('This browser cannot share location. Please use Chrome or Safari.'); return; }

    var send = function (pos) {
      btn.querySelector('.sub').textContent = 'Saving…';
      call({ action: 'punch', step: step, lat: pos.coords.latitude, lng: pos.coords.longitude, acc: pos.coords.accuracy })
        .then(function (res) {
          busy = false;
          if (res.ok) { render(res); alertMsg(res.recorded + ' recorded at ' + res.serverTime + '.', true); return; }
          if (res.error === 'outside_office') { done(); alertMsg('You seem to be outside the office (about ' + res.distance + ' m away). "In" can only be recorded at the office.'); return; }
          if (res.error === 'location_not_precise') { done(); alertMsg('Your location is not precise enough (about ' + res.accuracy + ' m). Turn on Precise Location for your browser, then try again.'); return; }
          if (res.error === 'out_of_order' && res.state) { render(res.state); alertMsg('This step was already recorded. The page is now up to date.'); return; }
          if (res.error === 'no_location') { done(); alertMsg('Location was not received. Please try again.'); return; }
          handleError(res);
        })
        .catch(function () { done(); alertMsg('No connection to the server. Please try again.'); });
    };

    // Use the location the phone already found while the page was open, if it is recent.
    var fresh = lastPos && (Date.now() - lastPos.at < 60000) && (step !== 'in' || lastPos.coords.accuracy <= 100);
    if (fresh) { send(lastPos); return; }

    var precise = step === 'in';
    navigator.geolocation.getCurrentPosition(function (pos) {
      lastPos = { coords: pos.coords, at: Date.now() };
      send(lastPos);
    }, function (err) {
      if (!precise && lastPos) { send(lastPos); return; }   // any earlier fix is enough away from the office
      done();
      if (err.code === 1) alertMsg('Location permission is off. Allow location for this page in your browser settings, then try again.');
      else alertMsg('Could not get your location. Move near a window or turn on Wi-Fi, then try again.');
    }, precise ? { enableHighAccuracy: true, timeout: 15000, maximumAge: 30000 }
               : { enableHighAccuracy: false, timeout: 8000, maximumAge: 300000 });

    function done() { busy = false; if (current) render(current); }
  }

  /* ---------- helpers ---------- */
  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }
  function greeting() {
    var h = new Date().getHours();
    return h < 12 ? 'Good morning' : (h < 17 ? 'Good afternoon' : 'Good evening');
  }
  function tick() {
    var d = new Date(), h = d.getHours(), m = d.getMinutes();
    var ap = h >= 12 ? 'PM' : 'AM';
    $('clock').textContent = (h % 12 || 12) + ':' + String(m).padStart(2, '0') + ' ' + ap;
  }

  /* ---------- location found in the background while the page is open ---------- */
  var lastPos = null, watchId = null;
  function warmLocation() {
    if (watchId !== null || !navigator.geolocation) return;
    try {
      watchId = navigator.geolocation.watchPosition(function (pos) {
        lastPos = { coords: pos.coords, at: Date.now() };
      }, function () {}, { enableHighAccuracy: true, maximumAge: 30000, timeout: 60000 });
    } catch (e) {}
  }
  function stopLocation() {
    if (watchId !== null) { try { navigator.geolocation.clearWatch(watchId); } catch (e) {} watchId = null; }
  }

  /* Show the last known screen at once, then refresh it from the server. */
  function showCached() {
    try {
      var st = JSON.parse(localStorage.getItem('mep_att_state_' + token) || 'null');
      var today = new Date();
      var iso = today.getFullYear() + '-' + String(today.getMonth() + 1).padStart(2, '0') + '-' + String(today.getDate()).padStart(2, '0');
      if (st && st.date === iso) { render(st); return true; }
    } catch (e) {}
    return false;
  }

  function pinKeyInAddress() {
    if (params.get('d')) return;
    params.set('d', deviceKey());
    try { history.replaceState(null, '', location.pathname + '?' + params.toString()); } catch (e) {}
  }

  function load() {
    if (!token) { message('Link not recognised', 'Please open the personal link that Ali sent you.', null, '#8A3B1C'); return; }
    if (!API || API.indexOf('https://') !== 0) { message('Not set up yet', 'The attendance server address is missing.', null, '#8A3B1C'); return; }
    pinKeyInAddress();
    if ($('vMain').hidden) showCached();
    call({ action: 'state' }).then(function (res) {
      if (res.ok) render(res); else handleError(res);
    }).catch(function () { handleError(null); });
  }

  $('msgRetry').addEventListener('click', function () { show('vLoading'); load(); });
  tick();
  setInterval(tick, 15000);
  setInterval(function () { if (!busy && !$('vMain').hidden) load(); }, 120000);
  load();
})();
