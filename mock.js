/* mock.js — ใช้เฉพาะโหมดทดลอง (?mock=1) ไม่จำเป็นต้องอัปโหลดขึ้นเว็บจริง */
(function () {
/* LOGIC-START — pure logic (no Google services), copied into mock.js  */
/* ================================================================== */

function ymd_(d) { return [+d.slice(0, 4), +d.slice(5, 7) - 1, +d.slice(8, 10)]; }
function addDays(d, n) {
  var p = ymd_(d);
  return new Date(Date.UTC(p[0], p[1], p[2]) + n * 86400000).toISOString().slice(0, 10);
}
function dayOfWeek(d) { // 0 = Monday … 6 = Sunday
  var p = ymd_(d);
  return (new Date(Date.UTC(p[0], p[1], p[2])).getUTCDay() + 6) % 7;
}
function daysBetween(a, b) { // b - a in days
  var x = ymd_(a), y = ymd_(b);
  return Math.round((Date.UTC(y[0], y[1], y[2]) - Date.UTC(x[0], x[1], x[2])) / 86400000);
}
var DEFAULT_RULES = { windowDays: 28, lv1: 21, lv2: 42, lv3: 63, lv4: 84, lv5: 168, lv5Window: 56, band: 1, streakMin: 3 };
var KINDS = ['none', 'rabbit', 'wolf', 'bull', 'lion', 'eagle'];

function rulesOf(rules) {
  var R = {};
  Object.keys(DEFAULT_RULES).forEach(function (k) { R[k] = (rules && rules[k] != null && rules[k] !== '') ? Number(rules[k]) : DEFAULT_RULES[k]; });
  return R;
}

/** index per user: types done per day, latest body numbers per day, latest activity per (day,type) */
function indexActs(acts) {
  var I = {};
  acts.forEach(function (a) {
    var u = I[a.userId] || (I[a.userId] = { days: {}, body: {}, latest: {}, first: a.date });
    if (a.date < u.first) u.first = a.date;
    var t = u.days[a.date] || (u.days[a.date] = {});
    t[a.type] = true;
    var key = a.date + '|' + a.type;
    if (!u.latest[key] || u.latest[key].at <= a.at) u.latest[key] = a;
    if (a.type === 'body' && a.weight != null && (!u.body[a.date] || u.body[a.date].at <= a.at)) u.body[a.date] = a;
  });
  return I;
}

/** หัวใจ: กดซ้ำ = เอาออก (นับคู่/คี่ต่อคน) */
function likeCounts(likes, meId) {
  var toggles = {}, count = {}, mine = {};
  likes.forEach(function (l) { var k = l.userId + '|' + l.activityId; toggles[k] = !toggles[k]; });
  Object.keys(toggles).forEach(function (k) {
    if (!toggles[k]) return;
    var i = k.indexOf('|'), who = k.slice(0, i), id = k.slice(i + 1);
    count[id] = (count[id] || 0) + 1;
    if (who === meId) mine[id] = true;
  });
  return { count: count, mine: mine };
}

function userStats(I, userId, today, R) {
  var u = I[userId] || { days: {}, body: {}, latest: {}, first: today };
  function pts(d) { var t = u.days[d]; return t ? (t.meal ? 1 : 0) + (t.exercise ? 1 : 0) + (t.body ? 1 : 0) : 0; }
  function sum(from, to) { var s = 0, d = from; while (d <= to) { s += pts(d); d = addDays(d, 1); } return s; }
  function rankAt(d) {
    var s = sum(addDays(d, -(R.windowDays - 1)), d);
    var r = s >= R.lv4 ? 4 : s >= R.lv3 ? 3 : s >= R.lv2 ? 2 : s >= R.lv1 ? 1 : 0;
    if (sum(addDays(d, -(R.lv5Window - 1)), d) >= R.lv5) r = 5;
    return r;
  }
  var score = sum(addDays(today, -(R.windowDays - 1)), today);
  var score8 = sum(addDays(today, -(R.lv5Window - 1)), today);
  var rank = rankAt(today);
  var ever = rank >= 1;
  // เคยได้กระต่ายมาก่อนไหม (ถ้าเคยแล้วหลุด = ม้าแกลบ) + ไฟยาวสุด
  var run = 0, window = [], best = 0, cur = 0, d = u.first;
  while (d <= today) {
    var p = pts(d);
    if (!ever && d < today) {
      window.push(p); run += p;
      if (window.length > R.windowDays) run -= window.shift();
      if (run >= R.lv1) ever = true;
    }
    if (p >= R.streakMin) { cur++; if (cur > best) best = cur; } else if (d < today) cur = 0;
    d = addDays(d, 1);
  }
  // ไฟวันติด: นับวันที่ทำครบติดกัน วันนี้ยังไม่ครบก็ยังไม่ดับ (นับถึงเมื่อวาน)
  var streak = 0, s0 = pts(today) >= R.streakMin ? today : addDays(today, -1);
  while (pts(s0) >= R.streakMin) { streak++; s0 = addDays(s0, -1); }
  var kind = rank > 0 ? KINDS[rank] : ever ? 'pony' : 'none';
  var t = u.days[today] || {};

  // ---- weight ----
  var bodyDates = Object.keys(u.body).sort();
  function avg7(d) {
    var s = 0, n = 0;
    for (var i = 0; i < 7; i++) { var b = u.body[addDays(d, -i)]; if (b) { s += b.weight; n++; } }
    return n ? s / n : null;
  }
  var w = null;
  if (bodyDates.length) {
    var startW = u.body[bodyDates[0]].weight;
    var curW = avg7(today);
    if (curW == null) curW = u.body[bodyDates[bodyDates.length - 1]].weight;
    curW = Math.round(curW * 100) / 100;
    var nextKg = Math.ceil(curW - 1e-9) - 1;
    var remain = Math.round((curW - nextKg) * 100) / 100;
    w = {
      start: startW, current: Math.round(curW * 10) / 10, days: bodyDates.length,
      lostKg: Math.round((startW - curW) * 10) / 10,
      lostPct: Math.round((startW - curW) / startW * 1000) / 10,
      nextKg: nextKg, remain: Math.round(remain * 10) / 10,
      progress: Math.max(0, Math.min(100, Math.round((1 - remain) * 100)))
    };
  }
  var prev = null; // ตัวเลขครั้งก่อน (ก่อนวันนี้) ไว้โชว์ใต้ช่องกรอก
  for (var i = bodyDates.length - 1; i >= 0; i--) if (bodyDates[i] < today) { prev = u.body[bodyDates[i]]; break; }
  return { score: score, score8: score8, rank: rank, ever: ever, kind: kind, pts: pts, avg7: avg7, u: u, weight: w,
    streak: streak, bestStreak: best,
    prevBody: prev ? { date: prev.date, weight: prev.weight, fat: prev.fat, water: prev.water } : null,
    today: { meal: !!t.meal, exercise: !!t.exercise, body: !!t.body, n: pts(today) } };
}

function withGoal(w, goal, st, today, R) {
  if (!w) return w;
  w = JSON.parse(JSON.stringify(w));
  if (goal == null) return w;
  w.goal = goal;
  w.toGoal = Math.round((w.current - goal) * 10) / 10;
  w.reached = w.current <= goal + 0.05;
  var days = 0;
  if (w.reached) {
    var d = today;
    while (days < 3650) {
      var a = st.avg7(d);
      if (a == null || a > goal + R.band) break;
      days++; d = addDays(d, -1);
    }
  }
  w.maintainDays = days;
  return w;
}

function nextGoal(st, R) {
  if (st.rank >= 5) return null;
  if (st.rank === 4) return { kind: 'eagle', points: Math.max(1, R.lv5 - st.score8), eight: true };
  var goals = [R.lv1, R.lv2, R.lv3, R.lv4];
  return { kind: KINDS[st.rank + 1], points: Math.max(1, goals[st.rank] - st.score) };
}

function computeState(members, acts, likes, today, nowMs, meId, rules) {
  var R = rulesOf(rules);
  var I = indexActs(acts);
  var byId = {}, stats = {};
  members.forEach(function (m) { byId[m.userId] = m; stats[m.userId] = userStats(I, m.userId, today, R); });
  var L = likeCounts(likes, meId);

  var feed = acts
    .filter(function (a) {
      if (!byId[a.userId] || nowMs - a.at > 24 * 3600 * 1000 || a.at > nowMs + 60000) return false;
      return I[a.userId].latest[a.date + '|' + a.type] === a;
    })
    .sort(function (a, b) { return b.at - a.at; })
    .slice(0, 15)
    .map(function (a) {
      var m = byId[a.userId], st = stats[a.userId];
      return {
        id: a.id, at: a.at, type: a.type, nickname: m.nickname, picture: m.picture || '', pk: m.pk, kind: st.kind,
        me: a.userId === meId, photo: a.photo || '', weight: a.type === 'body' ? a.weight : null,
        lossPct: a.type === 'body' && st.weight && st.weight.lostPct > 0 ? st.weight.lostPct : null,
        hearts: L.count[a.id] || 0, liked: !!L.mine[a.id]
      };
    });

  var ranking = members.map(function (m) {
    var st = stats[m.userId];
    return {
      pk: m.pk, nickname: m.nickname, picture: m.picture || '', kind: st.kind, me: m.userId === meId,
      score: st.score, todayN: st.today.n, streak: st.streak,
      lossPct: st.weight && st.weight.days >= 2 ? st.weight.lostPct : null
    };
  });

  var done = members.filter(function (m) { return stats[m.userId].today.n >= 3; })
    .map(function (m) {
      var last = 0, u = I[m.userId];
      ['meal', 'exercise', 'body'].forEach(function (t) { var a = u.latest[today + '|' + t]; if (a && a.at > last) last = a.at; });
      return { pk: m.pk, nickname: m.nickname, picture: m.picture || '', me: m.userId === meId, at: last };
    })
    .sort(function (a, b) { return a.at - b.at; }); // คนที่ครบก่อนขึ้นก่อน

  var out = {
    today: today, rules: R,
    totalMembers: members.length,
    doneToday: done.length, doneList: done,
    feed: feed, ranking: ranking
  };

  var me = byId[meId];
  if (me) {
    var st = stats[meId];
    var last7 = [];
    for (var i = 6; i >= 0; i--) { var d = addDays(today, -i); last7.push({ date: d, dow: dayOfWeek(d), n: st.pts(d) }); }
    out.me = {
      pk: me.pk, nickname: me.nickname, picture: me.picture || '',
      kind: st.kind, rank: st.rank, score: st.score, score8: st.score8,
      today: st.today, next: nextGoal(st, R), last7: last7,
      streak: st.streak, bestStreak: st.bestStreak, prevBody: st.prevBody,
      weight: withGoal(st.weight, me.goal, st, today, R),
      goal: me.goal
    };
  }
  return out;
}

/** รายงาน: ตาราง 30 วัน + อัลบั้มรูป — เพื่อนในฝูงเห็นตัวเลขจริงเหมือนกัน */
function computeProfile(members, acts, likes, today, meId, pk, rules) {
  var R = rulesOf(rules);
  var m = null;
  members.forEach(function (x) { if (x.pk === pk || (!pk && x.userId === meId)) m = x; });
  if (!m) return null;
  var I = indexActs(acts);
  var st = userStats(I, m.userId, today, R);
  var L = likeCounts(likes, meId);
  var joined = m.joined && m.joined <= today ? m.joined : (st.u.first < today ? st.u.first : today);
  var out = {
    pk: m.pk, nickname: m.nickname, picture: m.picture || '', self: m.userId === meId, kind: st.kind, score: st.score,
    streak: st.streak, bestStreak: st.bestStreak, joined: joined, daysIn: daysBetween(joined, today) + 1,
    weight: withGoal(st.weight, m.goal, st, today, R), goal: m.goal,
    table: [], photos: []
  };
  var bodyDates = Object.keys(st.u.body).sort();
  if (bodyDates.length) {
    var from = addDays(today, -29);
    if (bodyDates[0] > from) from = bodyDates[0];
    for (var d = from; d <= today; d = addDays(d, 1)) {
      var b = st.u.body[d];
      out.table.push({ date: d, weight: b ? b.weight : null, fat: b ? b.fat : null, water: b ? b.water : null });
    }
  }
  var latest = st.u.latest;
  out.photos = Object.keys(latest).map(function (k) { return latest[k]; })
    .filter(function (a) { return a.type !== 'body' && a.photo; })
    .sort(function (a, b) { return b.at - a.at; })
    .slice(0, 120)
    .map(function (a) { return { id: a.id, type: a.type, date: a.date, photo: a.photo, hearts: L.count[a.id] || 0, liked: !!L.mine[a.id] }; });
  return out;
}


  function bkk(ms) { return new Date(ms + 7 * 3600000).toISOString().slice(0, 10); }
  var ME = 'me';
  function PHOTO(kind, i) {
    var bg = kind === 'meal' ? ['#F4D9B5', '#E8C79A', '#F1E0C4'][i % 3] : ['#CFE3D6', '#BFD6E8', '#D9E6CF'][i % 3];
    var fg = kind === 'meal' ? '#B45A12' : '#1E5B3F';
    var shape = kind === 'meal'
      ? '<circle cx="100" cy="100" r="62" fill="#fff"/><circle cx="100" cy="100" r="46" fill="' + fg + '" opacity=".25"/><circle cx="84" cy="92" r="12" fill="#5E9E4B"/><circle cx="112" cy="110" r="14" fill="#E9822A"/>'
      : '<rect x="40" y="90" width="120" height="16" rx="8" fill="' + fg + '"/><rect x="30" y="70" width="18" height="56" rx="6" fill="' + fg + '"/><rect x="152" y="70" width="18" height="56" rx="6" fill="' + fg + '"/>';
    return 'data:image/svg+xml,' + encodeURIComponent('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 200 200"><rect width="200" height="200" fill="' + bg + '"/>' + shape + '</svg>');
  }
  var names = ['แดง', 'Fiat', 'แจ๋ว', 'น้อง', 'โอ๋', 'บีม', 'นุ่น', 'ต้น'];
  var members = [], acts = [], likes = [];
  var now = Date.now(), today = bkk(now), nid = 0;
  function add(u, d, type, at, extra) {
    acts.push(Object.assign({ id: 'a' + (nid++), at: at, userId: u, date: d, type: type, photo: type === 'body' ? '' : PHOTO(type, nid), weight: null, fat: null, water: null }, extra || {}));
  }
  var seed = 11;
  function rnd() { seed = (seed * 9301 + 49297) % 233280; return seed / 233280; }
  var habits = [0.97, 0.99, 0.8, 0.55, 0.35, 0.7, 0.9, 0.6];
  names.forEach(function (n, i) {
    var u = 'u' + i;
    members.push({ userId: u, pk: 'p' + i, nickname: n, joined: '2026-10-01', picture: '', goal: null });
    var w0 = 62 + i * 4.3, gone = i === 3; // น้อง: เคยดี แล้วหายไป
    for (var d = 50; d >= 1; d--) {
      if (gone && d < 22 && d > 2) continue;
      var date = addDays(today, -d), base = now - d * 86400000;
      ['meal', 'exercise', 'body'].forEach(function (t, j) {
        if (rnd() < habits[i]) add(u, date, t, base - (8 - j * 3) * 3600000, t === 'body' ? { weight: Math.round((w0 - (50 - d) * 0.06 * habits[i] + (rnd() - 0.5) * 0.6) * 10) / 10, fat: Math.round((30 - (50 - d) * 0.03 + (rnd() - 0.5) * 0.4) * 10) / 10, water: Math.round((50 + (50 - d) * 0.02) * 10) / 10 } : null);
      });
    }
    // today
    ['meal', 'exercise', 'body'].forEach(function (t, j) {
      if (rnd() < habits[i] * 0.8) add(u, today, t, now - (20 + i * 23 + j * 37) * 60000, t === 'body' ? { weight: Math.round((w0 - 50 * 0.06 * habits[i]) * 10) / 10, fat: 28.5, water: 51 } : null);
    });
  });
  acts.forEach(function (a) { if (a.date === today && a.type === 'meal') for (var k = 0; k < 1 + (a.id.length % 4); k++) likes.push({ userId: 'u' + k, activityId: a.id }); });
  var registered = new URLSearchParams(location.search).get('new') !== '1';
  var meGoal = 74;
  if (registered) {
    members.push({ userId: ME, pk: 'pme', nickname: 'กานต์', joined: addDays(today, -30), picture: '', goal: meGoal });
    for (var d = 30; d >= 1; d--) {
      if (d === 9 || d === 17) continue;
      var date = addDays(today, -d), base = now - d * 86400000;
      add(ME, date, 'meal', base - 5 * 3600000);
      if (d % 3) add(ME, date, 'exercise', base - 4 * 3600000);
      add(ME, date, 'body', base - 9 * 3600000, { weight: Math.round((76.8 - (30 - d) * 0.085 + Math.sin(d * 1.7) * 0.3) * 10) / 10, fat: Math.round((30.2 - (30 - d) * 0.06) * 10) / 10, water: Math.round((49.8 + (30 - d) * 0.045) * 10) / 10 });
    }
  }
  var Q = new URLSearchParams(location.search);
  if (Q.get('goal') === 'reached') meGoal = 75.5;
  if (Q.get('goal') === 'none') meGoal = null;
  members.forEach(function (m) { if (m.userId === ME) m.goal = meGoal; });

  if (Q.get('lvup') === '1' && registered) { // ตัวอย่างเลเวลอัพ: ให้ขาดอีก 1 คะแนนถึงหมาป่า
    for (var guard = 0; guard < 200; guard++) {
      if (computeState(members, acts, likes, today, now, ME, {}).me.score <= 41) break;
      for (var ix = 0; ix < acts.length; ix++) { var aa = acts[ix]; if (aa.userId === ME && aa.date < today && aa.date >= addDays(today, -27)) { acts.splice(ix, 1); break; } }
    }
  }
  function state() { return computeState(members, acts, likes, bkk(Date.now()), Date.now(), ME, {}); }
  function api(action, data) {
    data = data || {};
    var res;
    if (action === 'auth') res = { ok: true, token: 'mock', registered: registered, state: registered ? state() : null };
    else if (action === 'register') {
      registered = true;
      members = members.filter(function (m) { return m.userId !== ME; });
      var g = parseFloat(data.goalWeight);
      members.push({ userId: ME, pk: 'pme', nickname: data.nickname, joined: bkk(Date.now()), picture: '', goal: g > 0 ? g : null });
      res = { ok: true, state: state() };
    }
    else if (action === 'state') res = { ok: true, state: state() };
    else if (action === 'submit') {
      var before = state().me;
      if (data.type === 'body') {
        var w = parseFloat(data.weight);
        if (!(w >= 25 && w <= 300)) res = { ok: false, error: 'BAD_WEIGHT' };
        else add(ME, bkk(Date.now()), 'body', Date.now(), { weight: w, fat: parseFloat(data.fat) || null, water: parseFloat(data.water) || null });
      } else {
        add(ME, bkk(Date.now()), data.type, Date.now(), { photo: data.image });
      }
      if (!res) res = { ok: true, before: before, state: state() };
    }
    else if (action === 'like') { likes.push({ userId: ME, activityId: data.activityId }); res = { ok: true, state: state() }; }
    else if (action === 'profile') {
      var p = computeProfile(members, acts, likes, bkk(Date.now()), ME, data.pk || '', {});
      res = p ? { ok: true, profile: p } : { ok: false, error: 'NOT_FOUND' };
    }
    else if (action === 'settings') {
      members.forEach(function (m) {
        if (m.userId !== ME) return;
        if (data.hasOwnProperty('goalWeight')) { var g2 = parseFloat(data.goalWeight); m.goal = g2 > 0 ? g2 : null; }
      });
      res = { ok: true, state: state() };
    }
    return new Promise(function (r) { setTimeout(function () { r(JSON.parse(JSON.stringify(res))); }, 150); });
  }
  var liff = {
    init: function () { return Promise.resolve(); },
    isLoggedIn: function () { return true; },
    login: function () {},
    getIDToken: function () { return 'mock'; },
    getDecodedIDToken: function () { return { name: 'Karn' }; },
    getContext: function () { return { type: 'external' }; },
    isApiAvailable: function () { return true; },
    shareTargetPicker: function (m) { window.__lastShare = m; return Promise.resolve({ status: 'success' }); },
    sendMessages: function (m) { window.__lastShare = m; return Promise.resolve(); }
  };
  window.FSMock = { boot: function () { return Promise.resolve({ api: api, liff: liff }); } };
})();
