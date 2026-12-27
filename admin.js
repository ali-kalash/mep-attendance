(function () {
  'use strict';

  var API = window.MEP_ATTENDANCE_API;
  var $ = function (id) { return document.getElementById(id); };
  var params = new URLSearchParams(location.search);
  // The admin key comes from the link (?a=) the first time and is then remembered,
  // so the installed app (which opens plain admin.html) still knows it.
  var adminKey = params.get('a') || '';
  try {
    if (adminKey) localStorage.setItem('mep_admin_key', adminKey);
    else adminKey = localStorage.getItem('mep_admin_key') || '';
  } catch (e) {}
  var tab = 'today';
  var data = null;          // last overview
  var month = null;         // last month opened

  var STATUS_AR = { 'Present': 'حاضر', 'Late': 'متأخر', 'Absent': 'غائب', 'Absent - completed shift': 'غائب (أكمل الدوام)',
    'Leave': 'إجازة', 'Weekend': 'عطلة', 'Not started': 'لم يبدأ', 'Left': 'غادر العمل' };
  var ERR_AR = { bad_time: 'وقت غير مفهوم. اكتب مثلاً 9:05 am أو 14:30.', bad_date: 'تاريخ غير مفهوم. اكتب مثلاً 26-12-2026.',
    bad_name: 'الاسم بالأحرف الإنجليزية فقط (مثل Negin).', name_taken: 'هذا الاسم موجود مسبقاً.', not_found: 'العنصر غير موجود، حدّث الصفحة.' };

  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function ar(s) { return STATUS_AR[s] || s || ''; }
  function pillColors(s) {
    if (s === 'Present') return ['#E3F2F3', '#0F5F67'];
    if (s === 'Late') return ['#F4ECDA', '#6E5520'];
    if (s && s.indexOf('Absent') === 0) return ['#F6E3DC', '#8A3B1C'];
    if (s === 'Leave') return ['#E2ECF6', '#1F4E79'];
    return ['#EEF2F3', '#596669'];
  }
  function pill(s) {
    if (!s) return '';
    var c = pillColors(s);
    return '<span class="tpill" style="background:' + c[0] + ';color:' + c[1] + '">' + esc(ar(s)) + '</span>';
  }

  /* ---------- device key (same idea as the staff page, separate storage) ---------- */
  function deviceKey() {
    var k = params.get('d');
    if (k && /^[A-Za-z0-9-]{16,64}$/.test(k)) { try { localStorage.setItem('mep_admin_device', k); } catch (e) {} return k; }
    k = null;
    try { k = localStorage.getItem('mep_admin_device'); } catch (e) {}
    if (!k) {
      k = (window.crypto && crypto.randomUUID) ? crypto.randomUUID()
        : 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, function (c) { var r = Math.random() * 16 | 0; return (c === 'x' ? r : (r & 3 | 8)).toString(16); });
      try { localStorage.setItem('mep_admin_device', k); } catch (e) {}
    }
    return k;
  }
  function pinKey() {
    if (params.get('d') || !params.get('a')) return;
    params.set('d', deviceKey());
    try { history.replaceState(null, '', location.pathname + '?' + params.toString()); } catch (e) {}
  }

  function call(op, body) {
    body = body || {};
    body.action = 'admin'; body.op = op; body.admin = adminKey; body.device = deviceKey(); body.ua = navigator.userAgent;
    return fetch(API, { method: 'POST', body: JSON.stringify(body) }).then(function (r) { return r.json(); })
      .then(function (res) {
        if (!res.ok && (res.error === 'device_pending' || res.error === 'device_rejected' || res.error === 'unknown_link')) { gate(res); throw res; }
        return res;
      });
  }

  /* ---------- screens ---------- */
  function show(id) { ['vLoading', 'vMessage', 'vMain'].forEach(function (v) { $(v).hidden = v !== id; }); }
  function gate(res) {
    var e = res && res.error;
    $('msgCode').hidden = true;
    if (e === 'device_pending') {
      $('msgTitle').textContent = 'جهاز جديد بانتظار الموافقة';
      $('msgText').textContent = 'افتح ورقة Devices في الجدول، وغيّر حالة السطر Admin الذي يحمل هذا الرمز إلى Approved (أو وافق عليه من لوحة التحكم على جهاز آخر معتمد)، ثم اضغط "تحقق مرة أخرى".';
      $('msgCode').textContent = res.code; $('msgCode').hidden = false;
    } else if (e === 'device_rejected') {
      $('msgTitle').textContent = 'هذا الجهاز مرفوض'; $('msgText').textContent = 'غيّر حالته في ورقة Devices إلى Approved إذا كان جهازك.';
      $('msgCode').textContent = res.code; $('msgCode').hidden = false;
    } else if (e === 'unknown_link') {
      $('msgTitle').textContent = 'الرابط غير صحيح'; $('msgText').textContent = 'افتح رابط لوحة التحكم الكامل (فيه ?a=).';
    } else {
      $('msgTitle').textContent = 'تعذر الاتصال'; $('msgText').textContent = 'تحقق من الإنترنت وحاول مرة أخرى.';
    }
    show('vMessage');
  }
  function alertMsg(text, ok) {
    var a = $('alert');
    a.hidden = !text; a.textContent = text || ''; a.className = 'alert' + (ok ? ' ok' : '');
    if (text) setTimeout(function () { if (a.textContent === text) a.hidden = true; }, 5000);
  }
  function fail(res) {
    if (res && (res.error === 'device_pending' || res.error === 'device_rejected' || res.error === 'unknown_link')) return;
    alertMsg((res && ERR_AR[res.error]) || 'حدث خطأ' + (res && res.message ? ': ' + res.message : '، حاول مرة أخرى.'));
  }

  /* ---------- dialog ---------- */
  function openDlg(title, html) { $('dlgTitle').textContent = title; $('dlgBody').innerHTML = html; $('overlay').hidden = false; }
  function closeDlg() { $('overlay').hidden = true; $('dlgBody').innerHTML = ''; }
  $('dlgClose').onclick = closeDlg;
  $('overlay').addEventListener('click', function (e) { if (e.target === $('overlay')) closeDlg(); });

  /* ---------- tabs ---------- */
  $('tabs').addEventListener('click', function (e) {
    var b = e.target.closest('button[data-tab]'); if (!b) return;
    setTab(b.getAttribute('data-tab'));
  });
  function setTab(t) {
    tab = t; month = null;
    Array.prototype.forEach.call($('tabs').children, function (b) { b.classList.toggle('on', b.getAttribute('data-tab') === t); });
    ({ today: renderToday, staff: renderStaff, devices: loadDevices, log: loadLog, settings: renderSettings })[t]();
  }

  function loadOverview(then) {
    return call('overview').then(function (res) {
      if (!res.ok) return fail(res);
      data = res;
      $('todayText').textContent = res.today;
      $('timeText').textContent = 'وقت الخادم ' + res.serverTime;
      $('pendingDot').hidden = !res.pendingDevices;
      show('vMain');
      if (then) then();
    }).catch(fail);
  }

  /* ---------- Today ---------- */
  function timesBox(t) {
    var L = ['In', 'Brk out', 'Brk in', 'Out'];
    return '<div class="times">' + t.map(function (x, i) { return '<div><small>' + L[i] + '</small>' + esc(x || '—') + '</div>'; }).join('') + '</div>';
  }
  function renderToday() {
    if (!data) return;
    var h = '<div class="cards">' + data.employees.map(function (e, i) {
      if (e.missing) return '<div class="card"><b>' + esc(e.name) + '</b><p class="hint">الورقة ' + esc(e.sheet) + ' غير موجودة.</p></div>';
      return '<div class="card emp" data-i="' + i + '"><div class="emp-top"><span class="emp-name">' + esc(e.name) + '</span>' + pill(e.status) + '</div>' +
        timesBox(e.t) + (e.notes ? '<p class="hint">' + esc(e.notes) + '</p>' : '') + '</div>';
    }).join('') + '</div><p class="hint" style="margin-top:10px">اضغط على أي موظف لفتح شهره وتعديل أي يوم.</p>';
    $('pane').innerHTML = h;
    $('pane').querySelectorAll('.emp').forEach(function (el) {
      el.onclick = function () { openMonth(data.employees[Number(el.getAttribute('data-i'))].sheet); };
    });
  }

  /* ---------- Month of one employee ---------- */
  function openMonth(sheet) {
    $('pane').innerHTML = '<div class="card center"><p class="muted">جارٍ التحميل…</p></div>';
    call('month', { sheet: sheet }).then(function (res) { if (!res.ok) return fail(res); month = res; renderMonth(); }).catch(fail);
  }
  function renderMonth() {
    var m = month, todayN = new Date().getDate();
    var counts = Object.keys(m.count).map(function (k) { return pill(k).replace('</span>', ' ' + m.count[k] + '</span>'); }).join('');
    var rows = m.days.map(function (d) {
      return '<tr class="click' + (d.day === todayN ? ' today' : '') + '" data-day="' + d.day + '"><td>' + esc(d.name.slice(0, 3)) + ' ' + esc(d.date.slice(0, 5)) + '</td>' +
        d.t.map(function (x) { return '<td>' + esc(x) + '</td>'; }).join('') + '<td>' + esc(d.leave) + '</td><td>' + pill(d.status) + '</td><td>' + esc(d.approved) + '</td><td>' + esc(d.notes) + '</td></tr>';
    }).join('');
    $('pane').innerHTML =
      '<div class="row-actions" style="margin-bottom:10px"><button class="btn" id="back">→ رجوع</button><button class="btn" id="mset">إعدادات الدوام</button></div>' +
      '<div class="card"><div class="emp-top"><span class="emp-name">' + esc(m.sheet) + ' · <span dir="ltr">' + esc(m.month) + '</span></span></div>' +
      '<div class="counts" style="margin:10px 0">' + counts + '</div>' +
      '<div class="scroll"><table class="mtable"><thead><tr><th>Day</th><th>In</th><th>Brk out</th><th>Brk in</th><th>Out</th><th>Leave</th><th>Status</th><th>Approved in</th><th>Notes</th></tr></thead><tbody>' + rows + '</tbody></table></div>' +
      '<p class="hint" style="margin-top:8px">اضغط على أي يوم لتعديله.</p></div>';
    $('back').onclick = function () { setTab(tab); };
    $('mset').onclick = editSettings;
    $('pane').querySelectorAll('tr.click').forEach(function (tr) { tr.onclick = function () { editDay(Number(tr.getAttribute('data-day'))); }; });
  }
  function editDay(n) {
    var d = month.days.filter(function (x) { return x.day === n; })[0];
    var opt = ['', 'Leave', 'Absent', 'Present'].map(function (v) { return '<option value="' + v + '"' + (d.leave === v ? ' selected' : '') + '>' + (v || '—') + '</option>'; }).join('');
    openDlg(month.sheet + ' · ' + d.name + ' ' + d.date,
      '<div class="form">' +
      '<div class="four">' + ['In', 'Break out', 'Break in', 'Out'].map(function (l, i) { return '<label>' + l + '<input id="t' + i + '" value="' + esc(d.t[i]) + '" placeholder="—" dir="ltr"></label>'; }).join('') + '</div>' +
      '<div class="two"><label>Leave (الحالة اليدوية)<select id="lv">' + opt + '</select></label>' +
      '<label>Approved in (وقت بداية مسموح)<input id="ap" value="' + esc(d.approved) + '" placeholder="10:00 am"></label></div>' +
      '<label>Notes<input id="nt" value="' + esc(d.notes) + '"></label>' +
      '<label>سبب التعديل (يُحفظ في السجل)<input id="rs" placeholder="مثال: ضغطت Out بالخطأ"></label>' +
      '<p class="hint">اترك الخانة فارغة لمسح الوقت. أمثلة: 9:05 am، 2 pm، 14:30.</p>' +
      '<div class="row-actions"><button class="btn primary" id="save">حفظ</button><button class="btn danger" id="clr">مسح اليوم</button></div></div>');
    function send(clear) {
      var body = { sheet: month.sheet, day: n,
        t: clear ? ['', '', '', ''] : [0, 1, 2, 3].map(function (i) { return $('t' + i).value; }),
        leave: clear ? '' : $('lv').value, approved: clear ? '' : $('ap').value, notes: clear ? '' : $('nt').value, reason: $('rs').value };
      $('save').disabled = $('clr').disabled = true;
      call('setDay', body).then(function (res) {
        if (!res.ok) { $('save').disabled = $('clr').disabled = false; return fail(res); }
        month = res; closeDlg(); renderMonth(); alertMsg('تم الحفظ.', true); loadOverview();
      }).catch(function (e) { $('save').disabled = $('clr').disabled = false; fail(e); });
    }
    $('save').onclick = function () { send(false); };
    $('clr').onclick = function () { if (confirm('مسح كل ما في هذا اليوم؟')) send(true); };
  }
  function editSettings() {
    var s = month.settings;
    var f = function (id, label, v, ph) { return '<label>' + label + '<input id="' + id + '" value="' + esc(v) + '" placeholder="' + ph + '"></label>'; };
    openDlg('إعدادات دوام ' + month.sheet,
      '<div class="form"><div class="two">' + f('s1', 'بداية الدوام', s.start, '9:00 am') + f('s2', 'غائب ابتداءً من', s.absentFrom, '10:00 am') +
      f('s3', 'بداية الاستراحة', s.bout, '2:00 pm') + f('s4', 'نهاية الاستراحة', s.bin, '4:00 pm') + f('s5', 'نهاية الدوام', s.out, '7:00 pm') + '<span></span>' +
      f('s6', 'تاريخ البدء', s.startDate, '26-12-2026') + f('s7', 'تاريخ ترك العمل', s.endDate, 'فارغ') + '</div>' +
      '<div class="row-actions"><button class="btn primary" id="save">حفظ</button></div></div>');
    $('save').onclick = function () {
      $('save').disabled = true;
      call('setSettings', { sheet: month.sheet, settings: { start: $('s1').value, absentFrom: $('s2').value, bout: $('s3').value, bin: $('s4').value, out: $('s5').value, startDate: $('s6').value, endDate: $('s7').value } })
        .then(function (res) { if (!res.ok) { $('save').disabled = false; return fail(res); } month = res; closeDlg(); renderMonth(); alertMsg('تم الحفظ.', true); })
        .catch(function (e) { $('save').disabled = false; fail(e); });
    };
  }

  /* ---------- Staff ---------- */
  function renderStaff() {
    if (!data) return;
    var h = '<div class="row-actions" style="margin-bottom:10px"><button class="btn primary" id="add">+ إضافة موظف</button></div><div class="list">' +
      data.employees.map(function (e, i) {
        return '<div class="card"><div class="emp-top"><span class="emp-name">' + esc(e.name) + '</span><span class="muted small">' + esc(e.sheet) + '</span></div>' +
          '<p class="hint mono" dir="ltr" style="margin:8px 0;word-break:break-all">' + esc(e.link) + '</p>' +
          '<div class="row-actions"><button class="btn" data-a="month" data-i="' + i + '">الشهر</button>' +
          '<button class="btn" data-a="copy" data-i="' + i + '">نسخ الرابط</button>' +
          '<a class="btn" style="display:inline-flex;align-items:center;text-decoration:none" target="_blank" rel="noopener" href="https://wa.me/?text=' + encodeURIComponent(e.link) + '">إرسال واتساب</a>' +
          '<button class="btn danger" data-a="end" data-i="' + i + '">إنهاء العمل</button></div></div>';
      }).join('') + '</div>';
    $('pane').innerHTML = h;
    $('add').onclick = addEmployee;
    $('pane').querySelectorAll('button[data-a]').forEach(function (b) {
      var e = data.employees[Number(b.getAttribute('data-i'))], a = b.getAttribute('data-a');
      b.onclick = function () {
        if (a === 'month') openMonth(e.sheet);
        if (a === 'copy') { (navigator.clipboard ? navigator.clipboard.writeText(e.link) : Promise.reject()).then(function () { alertMsg('تم نسخ الرابط.', true); }, function () { prompt('انسخ الرابط:', e.link); }); }
        if (a === 'end') endEmployee(e);
      };
    });
  }
  function todayStr() { var d = new Date(); return ('0' + d.getDate()).slice(-2) + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + d.getFullYear(); }
  function addEmployee() {
    openDlg('إضافة موظف',
      '<div class="form"><label>الاسم (بالإنجليزية، يصبح اسم الورقة)<input id="nm" placeholder="Negin" autocapitalize="words"></label>' +
      '<label>تاريخ البدء<input id="sd" value="' + todayStr() + '"></label>' +
      '<p class="hint">تُنشأ ورقة جديدة بنفس أعمدة ومعادلات بقية الموظفين، ويُضاف سطر في Employees برابط شخصي.</p>' +
      '<div class="row-actions"><button class="btn primary" id="save">إضافة</button></div><div id="res"></div></div>');
    $('save').onclick = function () {
      $('save').disabled = true;
      call('addEmployee', { name: $('nm').value, start: $('sd').value }).then(function (res) {
        if (!res.ok) { $('save').disabled = false; return fail(res); }
        $('res').innerHTML = '<p class="alert ok">تمت الإضافة. الرابط الشخصي:</p><p class="hint mono" dir="ltr" style="word-break:break-all">' + esc(res.link) + '</p>' +
          '<a class="btn primary" style="display:inline-flex;align-items:center;text-decoration:none" target="_blank" rel="noopener" href="https://wa.me/?text=' + encodeURIComponent(res.link) + '">إرسال واتساب</a>';
        loadOverview();
      }).catch(function (e) { $('save').disabled = false; fail(e); });
    };
  }
  function endEmployee(e) {
    openDlg('إنهاء عمل ' + e.name,
      '<div class="form"><label>آخر يوم عمل<input id="ed" value="' + todayStr() + '"></label>' +
      '<p class="hint">يتوقف رابطها، وتُرفض أجهزتها، وتبقى ورقتها كسجل. الأيام بعد هذا التاريخ تظهر "Left".</p>' +
      '<div class="row-actions"><button class="btn danger" id="save">تأكيد الإنهاء</button></div></div>');
    $('save').onclick = function () {
      if (!confirm('إنهاء عمل ' + e.name + '؟')) return;
      $('save').disabled = true;
      call('endEmployee', { sheet: e.sheet, end: $('ed').value }).then(function (res) {
        if (!res.ok) { $('save').disabled = false; return fail(res); }
        closeDlg(); alertMsg('تم.', true); loadOverview(renderStaff);
      }).catch(function (x) { $('save').disabled = false; fail(x); });
    };
  }

  /* ---------- Devices ---------- */
  function loadDevices() {
    $('pane').innerHTML = '<div class="card center"><p class="muted">جارٍ التحميل…</p></div>';
    call('devices').then(function (res) { if (!res.ok) return fail(res); renderDevices(res.devices); }).catch(fail);
  }
  function renderDevices(list) {
    $('pendingDot').hidden = !list.some(function (d) { return d.status === 'Pending'; });
    var mine = deviceKey();
    $('pane').innerHTML = '<div class="list">' + list.map(function (d, i) {
      return '<div class="card dev"><div><div class="emp-name">' + esc(d.name) + ' · <span class="mono" dir="ltr">' + esc(d.code) + '</span>' + (d.key === mine ? ' <span class="muted small">(هذا الجهاز)</span>' : '') + '</div>' +
        '<p class="hint">' + esc(d.info) + ' · سُجّل ' + esc(d.registered) + '</p></div>' +
        '<div class="row-actions">' + pill(d.status === 'Approved' ? 'Present' : d.status === 'Rejected' ? 'Absent' : '').replace(/>[^<]*</, '>' + (d.status === 'Approved' ? 'معتمد' : d.status === 'Rejected' ? 'مرفوض' : '') + '<') +
        (d.status === 'Pending' ? '<span class="tpill" style="background:#F4ECDA;color:#6E5520">بانتظار الموافقة</span>' : '') +
        (d.status !== 'Approved' ? '<button class="btn primary" data-s="Approved" data-i="' + i + '">موافقة</button>' : '') +
        (d.status !== 'Rejected' && d.key !== mine ? '<button class="btn danger" data-s="Rejected" data-i="' + i + '">رفض</button>' : '') +
        (d.key !== mine ? '<button class="btn" data-s="Delete" data-i="' + i + '">حذف</button>' : '') + '</div></div>';
    }).join('') + '</div><p class="hint" style="margin-top:10px">لكل موظف جهاز واحد معتمد. عند تغيير هاتف الموظف: وافق على الجديد واحذف أو ارفض القديم.</p>';
    $('pane').querySelectorAll('button[data-s]').forEach(function (b) {
      b.onclick = function () {
        var d = list[Number(b.getAttribute('data-i'))], s = b.getAttribute('data-s');
        if (s === 'Delete' && !confirm('حذف جهاز ' + d.name + ' ' + d.code + '؟')) return;
        b.disabled = true;
        call('setDevice', { deviceKey: d.key, status: s }).then(function (res) { if (!res.ok) { b.disabled = false; return fail(res); } renderDevices(res.devices); alertMsg('تم.', true); }).catch(fail);
      };
    });
  }

  /* ---------- Log ---------- */
  var ACT = { in: 'In', bout: 'Break out', bin: 'Break in', out: 'Out', register: 'تسجيل جهاز' };
  var RES = { manual: 'يدوي', recorded: 'سُجّل', pending: 'بانتظار الموافقة', outside_office: 'خارج المكتب', location_not_precise: 'الموقع غير دقيق', out_of_order: 'بغير الترتيب', no_location: 'بلا موقع' };
  function loadLog() {
    $('pane').innerHTML = '<div class="card center"><p class="muted">جارٍ التحميل…</p></div>';
    call('log', { limit: 150 }).then(function (res) {
      if (!res.ok) return fail(res);
      $('pane').innerHTML = '<div class="card scroll"><table class="mtable"><thead><tr><th>Time</th><th>Who</th><th>Action</th><th>Result</th><th>m from office</th><th>Map</th><th>Server ms</th><th>Note</th></tr></thead><tbody>' +
        res.rows.map(function (r) {
          return '<tr><td>' + esc(r.time) + '</td><td>' + esc(r.name) + '</td><td>' + esc(ACT[r.action] || r.action) + '</td><td>' + esc(RES[r.result] || r.result) + '</td><td>' + esc(r.dist) + '</td><td>' +
            (r.map ? '<a href="' + esc(r.map) + '" target="_blank" rel="noopener">خريطة</a>' : '') + '</td><td>' + esc(r.ms) + '</td><td>' + esc(r.note) + '</td></tr>';
        }).join('') + '</tbody></table></div>';
    }).catch(fail);
  }

  /* ---------- Settings ---------- */
  function renderSettings() {
    if (!data) return;
    $('pane').innerHTML = '<div class="card form"><label>نطاق المكتب لزر In (متر)<input id="rad" inputmode="numeric" value="' + esc(data.config.RadiusMeters) + '"></label>' +
      '<label>بريد تنبيه الأجهزة الجديدة<input id="ml" dir="ltr" value="' + esc(data.config.NotifyEmail) + '"></label>' +
      '<div class="row-actions"><button class="btn primary" id="save">حفظ</button></div>' +
      '<p class="hint">أوقات الدوام وتاريخ البدء والترك لكل موظف: من "الموظفون" ← الشهر ← إعدادات الدوام.</p></div>';
    $('save').onclick = function () {
      $('save').disabled = true;
      call('setConfig', { config: { RadiusMeters: $('rad').value, NotifyEmail: $('ml').value } }).then(function (res) {
        $('save').disabled = false; if (!res.ok) return fail(res); alertMsg('تم الحفظ.', true); loadOverview();
      }).catch(function (e) { $('save').disabled = false; fail(e); });
    };
  }

  /* ---------- start ---------- */
  function start() {
    if (!adminKey) return gate({ error: 'unknown_link' });
    if (!API || API.indexOf('https://') !== 0) return gate({});
    pinKey();
    show('vLoading');
    loadOverview(function () { setTab(tab); });
  }
  $('msgRetry').onclick = start;
  document.addEventListener('visibilitychange', function () { if (!document.hidden && data && tab === 'today' && !month && $('overlay').hidden) loadOverview(renderToday); });
  start();
})();
