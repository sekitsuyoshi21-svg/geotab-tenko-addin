/* モービルアイ警報レポート — MyGeotab Add-in
 * MyGeotab のモービルアイ（ME）のルールの警報（例外イベント）を、一覧・サマリー・ランキング・ドライバー分析で見る。
 * シールドプラス（Shield+）の警報（PCW / PDZ の L_REAR・R_REAR）も含める。
 * ルールの見分け方はドライバー安全レポート（tenkoReport.js）と同じ。
 * ファイル名(mobileyeReport.html)と geotab.addin.mobileyeReport の名前は一致させること。
 */
(function () {
  'use strict';

  window.geotab = window.geotab || {};
  geotab.addin = geotab.addin || {};

  var VERSION = '1.5.2';

  // ドライバーを表示するか（運転手を MyGeotab で確定しない運用のため、表示しない＝車両だけで見る）
  var USE_DRIVER = false;

  // ===== 対象の会社（グループ） ===============================================
  // このページは、この名前の MyGeotab グループの車両だけを表示する（下のグループに入った車両も含む）。
  // 車両が増えた時は、MyGeotab でその車両をこのグループに入れれば自動で表示される。
  // URL に ?group=名前 を付けると別のグループにできる。空にすると MyGeotab 上部のグループの選択に従う。
  var COMPANY_GROUP = (function () {
    var m = /[?&]group=([^&]*)/.exec(location.search);
    return m ? decodeURIComponent(m[1].replace(/\+/g, ' ')) : 'ミヤコーバス';
  })();

  // ===== 警報の種類 =========================================================
  // モービルアイのルール：名前が「ME」で始まる、Mobileye・モービルアイを含む、またはシールドプラスのルール
  var ME_RULE = /^\s*ME(?![a-z])|[Mm]obileye|モービルアイ|[Ss][Hh][Ii][Ee][Ll][Dd]|シールド|(?:PCW|PDZ)[\s_-]*[LR]_?(?:REAR|FRONT)|[LR]_(?:REAR|FRONT)/;
  var SHIELD_RULE = /shield|シールド|(?:PCW|PDZ)[\s_-]*[LR]_?(?:REAR|FRONT)|[LR]_(?:REAR|FRONT)/i;
  // 機器の状態を表すルール（運転の警報ではないので数えない）
  var SKIP_RULE = /タンパー|tamper|改ざん|エラー|error|メンテナンス|maintenance|フェイルセーフ|fail\s*safe|接続/i;

  // group：me＝モービルアイ、shield＝シールドプラス。color はグラフ・タグの色
  var TYPES = [
    { key: 'fcw',    label: '追突警報',          group: 'me', color: '#c62828' },
    { key: 'ufcw',   label: '低速時追突警報',    group: 'me', color: '#ef6c00' },
    { key: 'hmw',    label: '車間警報',          group: 'me', color: '#d4a017' },
    { key: 'ldwL',   label: '左車線逸脱警報',    group: 'me', color: '#1565c0' },
    { key: 'ldwR',   label: '右車線逸脱警報',    group: 'me', color: '#42a5f5' },
    { key: 'ldw',    label: '車線逸脱警報',      group: 'me', color: '#1e88e5' },
    { key: 'pcw',    label: '歩行者警報',        group: 'me', color: '#7b1fa2' },
    // v1.5.1：シールドプラスの色。PCW＝赤系、PDZ＝青系（藍色）で分ける。
    //   PCW は左後方（左折の巻き込み）を最も目立つ鮮やかな赤、右後方は淡い赤。
    //   PDZ は件数が多く、濃い色だとグラフで目立ちすぎるため、軽い緑（左後方をやや濃く）にしている
    { key: 'shPcwL', label: 'シールド+ PCW 左後方', group: 'shield', color: '#d50000' },
    { key: 'shPcwR', label: 'シールド+ PCW 右後方', group: 'shield', color: '#e57373' },
    { key: 'shPdzL', label: 'シールド+ PDZ 左後方', group: 'shield', color: '#8cc98f' },
    { key: 'shPdzR', label: 'シールド+ PDZ 右後方', group: 'shield', color: '#bfe3c0' },
    { key: 'shOther', label: 'シールド+ その他',   group: 'shield', color: '#9e9d24' },
    { key: 'other',  label: 'その他のME警報',    group: 'me', color: '#757575' }
  ];
  var TYPE = {}; TYPES.forEach(function (t) { TYPE[t.key] = t; });
  var GROUP_LABEL = { me: 'モービルアイ', shield: 'シールドプラス' };

  // 改善事項（その種類の警報が多い時に出す文）
  var ADVICE = {
    fcw:    '追突警報が多い：前の車との距離を十分にとり、早めのブレーキを心がける',
    ufcw:   '低速時追突警報が多い：渋滞や発進のときの前方確認を徹底し、わき見をしない',
    hmw:    '車間警報が多い：車間時間2秒以上を目安に、前の車との車間をとる',
    ldwL:   '左側への車線逸脱が多い：視線の配分とレーン維持、疲れ・眠気がないかを確認',
    ldwR:   '右側への車線逸脱が多い：視線の配分とレーン維持、疲れ・眠気がないかを確認',
    ldw:    '車線逸脱が多い：視線の配分とレーン維持、疲れ・眠気がないかを確認',
    pcw:    '歩行者警報が多い：交差点や生活道路では速度を落とし、歩行者・自転車に注意',
    shPcwL: 'シールド+（左後方の歩行者・自転車との衝突警告）が多い：左折時の巻き込み確認（ミラー・目視）を徹底',
    shPcwR: 'シールド+（右後方の歩行者・自転車との衝突警告）が多い：右折・車線変更時の後方確認を徹底',
    shPdzL: 'シールド+（左後方の危険ゾーン）が多い：発進・左折前に車両の左側の歩行者・自転車を確認',
    shPdzR: 'シールド+（右後方の危険ゾーン）が多い：発進・右折前に車両の右側の歩行者・自転車を確認',
    shOther: 'シールド+の警報が多い：発進・右左折前に車両の周りを確認',
    other:  'モービルアイの警報が多い：警報の内容を確認し、運転を振り返る'
  };

  // 振り返りのアドバイスポイント（what：警報の意味、points：確認すること）
  var EDU = {
    fcw:    { what: '前の車にこのままでは衝突するおそれがある時に鳴る警報です。', points: ['前の車との距離を十分にとる', '前の車のブレーキランプに早めに気づけるよう、先の交通まで見る', 'スマートフォン・機器の操作などのわき見をしない'] },
    ufcw:   { what: '渋滞や発進の時など、低い速度で前の車に近づきすぎた時に鳴る警報です。', points: ['発進の前に、前の車が動いたことを確かめる', '渋滞中も前の車との間をあける', '停車中のわき見・考えごとに注意する'] },
    hmw:    { what: '前の車との車間時間（追いつくまでの時間）が短い時に鳴る警報です。', points: ['車間時間2秒以上を目安にする（前の車が通った目印を「ゼロ、イチ、ニ」と数えてから通過）', '雨・夜間・高速道路では、さらに車間をとる', '割り込まれても、車間をとり直す'] },
    ldwL:   { what: 'ウインカーを出さずに、左側の車線をはみ出した時に鳴る警報です。', points: ['左に寄る時・車線を変える時はウインカーを出す', '視線を遠くに置き、車線の中央を保つ', '疲れ・眠気がある時は早めに休憩する'] },
    ldwR:   { what: 'ウインカーを出さずに、右側の車線をはみ出した時に鳴る警報です。', points: ['右に寄る時・車線を変える時はウインカーを出す', '視線を遠くに置き、車線の中央を保つ', '疲れ・眠気がある時は早めに休憩する'] },
    ldw:    { what: 'ウインカーを出さずに車線をはみ出した時に鳴る警報です。', points: ['車線を変える時はウインカーを出す', '視線を遠くに置き、車線の中央を保つ', '疲れ・眠気がある時は早めに休憩する'] },
    pcw:    { what: '前方の歩行者・自転車にこのままでは衝突するおそれがある時に鳴る警報です。', points: ['交差点・生活道路・バス停の付近では速度を落とす', '横断歩道の手前では、歩行者がいないかを必ず確かめる', '夕方・夜間は歩行者が見えにくいことを意識する'] },
    shPcwL: { what: '車両の左後方（左側面）の歩行者・自転車と衝突するおそれがある時に鳴る、シールドプラスの警報です。', points: ['左折する時は、ミラーと目視で左後方の巻き込みを確認する', '左折の前に、十分に左に寄り、速度を落とす', 'バス停の発着時は、車両の左側の乗客・自転車に注意する'] },
    shPcwR: { what: '車両の右後方（右側面）の歩行者・自転車と衝突するおそれがある時に鳴る、シールドプラスの警報です。', points: ['右折・車線変更の時は、ミラーと目視で右後方を確認する', '右折の時は、横断歩道を渡る歩行者・自転車に注意する', 'ハンドルを切る前に、もう一度後方を確認する'] },
    shPdzL: { what: '車両の左側の危険ゾーン（死角）に歩行者・自転車がいる時に鳴る、シールドプラスの警報です。', points: ['発進・左折の前に、車両の左側に人や自転車がいないかを確かめる', 'バス停を発車する時は、ミラーと目視で左側を確認する', '警報が鳴ったら、すぐに止まれる速度で動く'] },
    shPdzR: { what: '車両の右側の危険ゾーン（死角）に歩行者・自転車がいる時に鳴る、シールドプラスの警報です。', points: ['発進・右折の前に、車両の右側に人や自転車がいないかを確かめる', '車線変更・右折の前に、ミラーと目視で右側を確認する', '警報が鳴ったら、すぐに止まれる速度で動く'] },
    shOther: { what: '車両の周りの歩行者・自転車に近づいた時に鳴る、シールドプラスの警報です。', points: ['発進・右左折の前に、車両の周りを確かめる', 'ミラーと目視で死角を確認する'] },
    other:  { what: 'モービルアイが危険を知らせた警報です。', points: ['警報が鳴った場面を振り返り、原因を確かめる'] }
  };

  // ルール名から警報の種類を決める（ME のルールでなければ null）
  function typeOfRule(rule) {
    var n = (rule && rule.name) || '';
    if (!ME_RULE.test(n) || SKIP_RULE.test(n)) return null;
    if (SHIELD_RULE.test(n)) {
      var dz = /PDZ|(^|[^A-Z])DZ|危険ゾーン|danger/i.test(n);
      var fcw = /PCW|FCW|衝突/i.test(n);
      var left = /(^|[^A-Z])L_|左|left/i.test(n), right = /(^|[^A-Z])R_|右|right/i.test(n);
      if (dz && left) return 'shPdzL';
      if (dz && right) return 'shPdzR';
      if (fcw && left) return 'shPcwL';
      if (fcw && right) return 'shPcwR';
      return 'shOther';
    }
    if (/低速|urban/i.test(n)) return 'ufcw';
    if (/追突|前方衝突|forward\s*collision|fcw/i.test(n)) return 'fcw';
    if (/車間|headway|hmw/i.test(n)) return 'hmw';
    if (/車線|lane|ldw/i.test(n)) return /左|left/i.test(n) ? 'ldwL' : /右|right/i.test(n) ? 'ldwR' : 'ldw';
    if (/歩行者|pedestrian|pcw/i.test(n)) return 'pcw';
    return 'other';
  }

  // Geotab の急加速・急減速のルール（相関分析で使う）。accel：急加速、brake：急減速
  var HARSH_LABEL = { accel: '急加速', brake: '急減速' };
  function harshKind(rule) {
    var id = rule && rule.id, n = (rule && rule.name) || '';
    if (id === 'RuleJackrabbitStartsId') return 'accel';
    if (id === 'RuleHarshBrakingId') return 'brake';
    if (typeOfRule(rule)) return null;   // モービルアイのルールは除く
    if (/急加速|急発進|harsh\s*accel|hard\s*accel|jackrabbit/i.test(n)) return 'accel';
    if (/急減速|急ブレーキ|急制動|harsh\s*brak|hard\s*brak/i.test(n)) return 'brake';
    return null;
  }

  var UNKNOWN_DRIVER = { UnknownDriverId: 1, NoDriverId: 1 };
  var UNKNOWN_KEY = '_unknown';
  var LIVE_MS = 5 * 60 * 1000;   // 期間に今日を含む時、5分ごとに読み込み直す
  var LIST_PAGE = 200;

  // ===== ユーティリティ =====================================================
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function ymd(d) { return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); }
  function md(d) { return (d.getMonth() + 1) + '/' + d.getDate(); }
  function parseYmd(s) { var p = String(s).split('-'); return new Date(+p[0], +p[1] - 1, +p[2]); }
  function addDays(d, n) { return new Date(d.getFullYear(), d.getMonth(), d.getDate() + n); }
  function today() { var d = new Date(); return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
  function idOf(x) { return !x ? null : (typeof x === 'string' ? x : x.id); }
  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }
  function $(id) { return document.getElementById(id); }
  function num(n) { return Math.round(n).toLocaleString(); }
  function f1(n) { return (Math.round(n * 10) / 10).toFixed(1); }
  function f2(n) { return (Math.round(n * 100) / 100).toFixed(2); }
  function dt(t) { var d = new Date(t); return d.getFullYear() + '/' + pad(d.getMonth() + 1) + '/' + pad(d.getDate()) + ' ' + pad(d.getHours()) + ':' + pad(d.getMinutes()) + ':' + pad(d.getSeconds()); }
  function hms(d) { return pad(d.getHours()) + ':' + pad(d.getMinutes()) + ':' + pad(d.getSeconds()); }
  var WD = ['日', '月', '火', '水', '木', '金', '土'];

  var store = {
    get: function (k) { try { return JSON.parse(localStorage.getItem('meReport:' + k)); } catch (e) { return null; } },
    set: function (k, v) { try { localStorage.setItem('meReport:' + k, JSON.stringify(v)); } catch (e) { /* 保存できなくても動作は続ける */ } }
  };

  function multiCall(api, calls) {
    return new Promise(function (resolve, reject) { api.multiCall(calls, resolve, reject); });
  }
  // 呼び出しが多い時は分けて送る
  function multiChunk(api, calls, size) {
    size = size || 100;
    var out = [], i = 0;
    function next() {
      if (i >= calls.length) return Promise.resolve(out);
      var part = calls.slice(i, i + size); i += size;
      return multiCall(api, part).then(function (r) { out = out.concat(r); return next(); });
    }
    return next();
  }

  // ドライバーの表示名（漢字の名前は「名」欄に姓が入っていることが多いので firstName lastName の順。ドライバー安全レポートと同じ）
  var CJK = /[぀-ヿ㐀-鿿豈-﫿]/;
  function displayName(u) {
    var first = (u.firstName || '').trim(), last = (u.lastName || '').trim();
    var parts = CJK.test(first + last) ? [first, last] : [last, first];
    return parts.filter(Boolean).join(' ') || u.name || u.id;
  }

  // ===== データの読み込み ===================================================
  // 期間 [from, to+1日) と、同じ長さの前の期間の警報・走行を読み込む
  // グループ名の比べ方：空白を除き、長音・ダッシュの違い（ー ― ‐ - －）を同じとみなす
  function normName(s) { return String(s || '').replace(/[\s　]/g, '').replace(/[ー―‐\-－−–—]/g, 'ー').toLowerCase(); }

  // 対象の会社のグループ（とその下のグループ）を探す。見つからなければ null
  function findCompanyGroups(api) {
    if (!COMPANY_GROUP) return Promise.resolve(null);
    return multiCall(api, [['Get', { typeName: 'Group' }]]).then(function (r) {
      var all = r[0] || [], want = normName(COMPANY_GROUP), byId = {};
      all.forEach(function (g) { byId[g.id] = g; });
      var hit = all.filter(function (g) { return normName(g.name) === want; });
      if (!hit.length) hit = all.filter(function (g) { return g.name && normName(g.name).indexOf(want) >= 0; });
      if (!hit.length) return [];
      var ids = {}, stack = hit.map(function (g) { return g.id; });
      while (stack.length) {
        var id = stack.pop(); if (ids[id]) continue; ids[id] = 1;
        ((byId[id] && byId[id].children) || []).forEach(function (c) { stack.push(idOf(c)); });
      }
      return Object.keys(ids).map(function (id) { return { id: id }; });
    });
  }

  function loadData(api, state, from, to) {
    var end = addDays(to, 1);
    var days = Math.round((end - from) / 86400000);
    var prevFrom = addDays(from, -days);
    return findCompanyGroups(api).then(function (company) {
      if (company && !company.length) throw new Error('グループ「' + COMPANY_GROUP + '」が MyGeotab に見つかりません。グループの名前を確認してください。');
      var groups = company || (state && typeof state.getGroupFilter === 'function' ? state.getGroupFilter() : null);
      var devSearch = groups && groups.length ? { groups: groups } : {};
      return loadWith(devSearch);
    });

    function loadWith(devSearch) {
    return multiCall(api, [
      ['Get', { typeName: 'Rule' }],
      ['Get', { typeName: 'Device', search: devSearch }],
      ['Get', { typeName: 'User', search: { isDriver: true } }],
      ['Get', { typeName: 'Trip', search: { fromDate: prevFrom.toISOString(), toDate: end.toISOString() } }]
    ]).then(function (r) {
      var rules = (r[0] || []).map(function (x) { return { id: x.id, name: x.name, type: typeOfRule(x) }; }).filter(function (x) { return x.type; });
      // 相関分析用：Geotab の急加速・急減速のルール
      var harshRules = (r[0] || []).map(function (x) { return { id: x.id, name: x.name, kind: harshKind(x) }; }).filter(function (x) { return x.kind; });
      var calls = rules.concat(harshRules).map(function (x) {
        return ['Get', { typeName: 'ExceptionEvent', search: { fromDate: prevFrom.toISOString(), toDate: end.toISOString(), ruleSearch: { id: x.id } } }];
      });
      return multiChunk(api, calls).then(function (evs) {
        return { rules: rules, allRules: r[0] || [], devices: r[1] || [], users: r[2] || [], trips: r[3] || [], evByRule: evs.slice(0, rules.length),
          harshRules: harshRules, harshByRule: evs.slice(rules.length),
          from: from, end: end, prevFrom: prevFrom, days: days };
      });
    });
    }
  }

  // 読み込んだデータを、車両・ドライバー・種類ごとに使える形にする
  function build(raw) {
    var devName = {}, allowed = {}, drvName = {};
    raw.devices.forEach(function (d) { allowed[d.id] = 1; devName[d.id] = d.name || d.id; });
    raw.users.forEach(function (u) { drvName[u.id] = displayName(u); });
    var tFrom = raw.from.getTime(), tEnd = raw.end.getTime(), tPrev = raw.prevFrom.getTime();

    var tripsByDev = {}, km = { cur: { dev: {}, drv: {}, all: 0 }, prev: { dev: {}, drv: {}, all: 0 } };
    raw.trips.forEach(function (t) {
      var dev = idOf(t.device); if (!allowed[dev]) return;
      var s = new Date(t.start).getTime(), e = new Date(t.stop || t.start).getTime();
      var drv = idOf(t.driver); if (!drv || UNKNOWN_DRIVER[drv]) drv = null;
      (tripsByDev[dev] = tripsByDev[dev] || []).push({ s: s, e: e, drv: drv });
      if (s < tPrev || s >= tEnd) return;
      var slot = s >= tFrom ? km.cur : km.prev, d = t.distance || 0, dk = drv || UNKNOWN_KEY;
      slot.all += d; slot.dev[dev] = (slot.dev[dev] || 0) + d; slot.drv[dk] = (slot.drv[dk] || 0) + d;
    });
    function driverAt(dev, t) {
      var list = tripsByDev[dev] || [];
      for (var i = 0; i < list.length; i++) if (t >= list[i].s - 60000 && t <= list[i].e + 60000) return list[i].drv;
      return null;
    }

    var events = [], prevEvents = [];
    raw.rules.forEach(function (rule, i) {
      (raw.evByRule[i] || []).forEach(function (x) {
        var dev = idOf(x.device); if (!allowed[dev]) return;
        var t = new Date(x.activeFrom).getTime(); if (t < tPrev || t >= tEnd) return;
        var drv = idOf(x.driver); if (!drv || UNKNOWN_DRIVER[drv]) drv = driverAt(dev, t);
        var end = x.activeTo ? new Date(x.activeTo).getTime() : NaN;
        var sec = (end - t) / 1000;
        var e = { id: x.id, t: t, dev: dev, drv: drv || UNKNOWN_KEY, type: rule.type, rule: rule.name,
          sec: isFinite(sec) && sec > 0 && sec < 86400 ? sec : null };
        (t >= tFrom ? events : prevEvents).push(e);
      });
    });
    events.sort(function (a, b) { return b.t - a.t; });
    var harsh = [];
    (raw.harshRules || []).forEach(function (rule, i) {
      (raw.harshByRule[i] || []).forEach(function (x) {
        var dev = idOf(x.device); if (!allowed[dev]) return;
        var t = new Date(x.activeFrom).getTime(); if (t < tFrom || t >= tEnd) return;
        harsh.push({ t: t, dev: dev, kind: rule.kind });
      });
    });
    return { events: events, prevEvents: prevEvents, km: km, harsh: harsh, harshRules: raw.harshRules || [], devName: devName, drvName: drvName, rules: raw.rules, allRules: raw.allRules,
      from: raw.from, end: raw.end, days: raw.days, deviceCount: raw.devices.length };
  }

  // ===== グラフ（SVG・HTML） ================================================
  function hbars(rows, unit) {
    var max = Math.max.apply(null, rows.map(function (r) { return r.v; }).concat([1]));
    if (!rows.length) return '<div class="me-empty">データがありません</div>';
    return '<div class="me-hbar">' + rows.map(function (r) {
      return '<span class="lbl" title="' + esc(r.label) + '">' + esc(r.label) + '</span>' +
        '<span class="track"><span class="fill" style="width:' + (r.v / max * 100) + '%;background:' + r.color + '"></span></span>' +
        '<span class="v">' + num(r.v) + (unit || '') + '</span>';
    }).join('') + '</div>';
  }
  // 縦の棒グラフ。series：[{color, values[]}] を積み上げる。labels：横軸の文字
  // マウスを乗せると出す内訳の吹き出し用に、グラフのデータを覚えておく
  var CHARTS = {}, chartSeq = 0;
  function vbars(labels, series, opt) {
    opt = opt || {};
    var id = 'c' + (++chartSeq);
    CHARTS[id] = { labels: labels, series: series, fmt: opt.fmt };
    var W = opt.w || 760, H = opt.h || 220, ml = 36, mr = 8, mt = 10, mb = 28;
    var n = labels.length;
    // opt.fit：1本あたりの幅（px）。棒の本数に合わせてグラフの幅を変える（少ない時は狭く、多い時は広く。最大 fitMax）。
    //   max-width を付けるので、本数が少ない時に横に引き伸ばされない
    var fitStyle = '';
    if (opt.fit) {
      W = Math.round(Math.min(Math.max(ml + mr + n * opt.fit, opt.fitMin || 360), opt.fitMax || 1100));
      fitStyle = ' style="max-width:' + W + 'px"';
    }
    var totals = labels.map(function (_, i) { return series.reduce(function (a, s) { return a + (s.values[i] || 0); }, 0); });
    var max = Math.max.apply(null, totals.concat([1]));
    var step = max <= 5 ? 1 : Math.pow(10, Math.floor(Math.log10(max))) * (max / Math.pow(10, Math.floor(Math.log10(max))) > 5 ? 2 : 1);
    var top = Math.ceil(max / step) * step;
    var bw = (W - ml - mr) / n, s = '<svg class="me-svg" viewBox="0 0 ' + W + ' ' + H + '"' + fitStyle + ' role="img" data-chart="' + id + '">';
    for (var g = 0; g <= top; g += step) {
      var y = mt + (H - mt - mb) * (1 - g / top);
      s += '<line x1="' + ml + '" x2="' + (W - mr) + '" y1="' + y + '" y2="' + y + '" stroke="#e5e7eb"/>' +
        '<text x="' + (ml - 6) + '" y="' + (y + 4) + '" font-size="11" text-anchor="end" fill="#6b7280">' + g + '</text>';
    }
    var every = Math.ceil(n / (opt.maxLabels || 31));
    labels.forEach(function (lb, i) {
      var x = ml + i * bw, base = H - mb;
      series.forEach(function (se) {
        var v = se.values[i] || 0; if (!v) return;
        var h = (H - mt - mb) * v / top;
        s += '<rect x="' + (x + bw * 0.15) + '" y="' + (base - h) + '" width="' + (bw * 0.7) + '" height="' + h + '" fill="' + se.color + '"/>';
        base -= h;
      });
      if (i % every === 0) s += '<text x="' + (x + bw / 2) + '" y="' + (H - 10) + '" font-size="11" text-anchor="middle" fill="#6b7280">' + esc(lb) + '</text>';
    });
    // マウスを乗せる範囲（列ごとに、上から下まで）。内訳は showTip で出す
    labels.forEach(function (lb, i) {
      s += '<rect class="me-hit" data-i="' + i + '" x="' + (ml + i * bw) + '" y="' + mt + '" width="' + bw + '" height="' + (H - mt - mb) + '"/>';
    });
    return s + '</svg>';
  }
  // 吹き出し：その列（日・時間帯・曜日）の警報の内訳
  function tipEl() {
    var t = $('me-tip');
    if (!t) { t = document.createElement('div'); t.id = 'me-tip'; t.className = 'me-tip'; t.hidden = true; document.body.appendChild(t); }
    return t;
  }
  function showTip(hit, ev) {
    var svg = hit.ownerSVGElement, c = svg && CHARTS[svg.getAttribute('data-chart')]; if (!c) return;
    var i = +hit.getAttribute('data-i'), lb = c.labels[i];
    var rows = c.series.map(function (se) { return { name: se.name, color: se.color, v: se.values[i] || 0 }; })
      .filter(function (r) { return r.v; }).sort(function (a, b) { return b.v - a.v; });
    var total = rows.reduce(function (a, r) { return a + r.v; }, 0), t = tipEl();
    t.innerHTML = '<b>' + esc(c.fmt ? c.fmt(lb, i) : lb) + '</b>　合計 ' + total + '件' +
      (rows.length ? '<table>' + rows.map(function (r) {
        return '<tr><td><i style="background:' + r.color + '"></i>' + esc(r.name) + '</td><td class="r">' + r.v + '件</td></tr>';
      }).join('') + '</table>' : '<div class="me-sub">警報はありません</div>');
    t.hidden = false;
    var x = ev.clientX + 14, y = ev.clientY + 14, w = t.offsetWidth, h = t.offsetHeight;
    if (x + w > window.innerWidth - 8) x = ev.clientX - w - 14;
    if (y + h > window.innerHeight - 8) y = ev.clientY - h - 14;
    t.style.left = Math.max(8, x) + 'px'; t.style.top = Math.max(8, y) + 'px';
  }
  document.addEventListener('mousemove', function (ev) {
    var hit = ev.target && ev.target.closest ? ev.target.closest('.me-hit') : null;
    if (hit) showTip(hit, ev); else { var t = $('me-tip'); if (t) t.hidden = true; }
  });
  function legend(keys) {
    return '<div class="me-legend">' + keys.map(function (k) { return '<span><i style="background:' + TYPE[k].color + '"></i>' + esc(TYPE[k].label) + '</span>'; }).join('') + '</div>';
  }

  // ===== Excel（.xlsx）出力 ==================================================
  // 外部のライブラリを使わずに、最小限の .xlsx（無圧縮の zip）を作る
  var CRC_T = (function () {
    var t = [], c, n, k;
    for (n = 0; n < 256; n++) { c = n; for (k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; }
    return t;
  })();
  function crc32(b) { var c = 0xFFFFFFFF; for (var i = 0; i < b.length; i++) c = CRC_T[(c ^ b[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
  function utf8(s) { return new TextEncoder().encode(s); }
  function zipStore(files) {   // files：[{name, data(Uint8Array)}]
    var parts = [], central = [], off = 0, d = new Date();
    var dosT = (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1);
    var dosD = ((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
    function hdr(size) { var b = new Uint8Array(size); return { b: b, v: new DataView(b.buffer) }; }
    files.forEach(function (f) {
      var name = utf8(f.name), crc = crc32(f.data), h = hdr(30);
      h.v.setUint32(0, 0x04034b50, true); h.v.setUint16(4, 20, true); h.v.setUint16(6, 0x0800, true); h.v.setUint16(8, 0, true);
      h.v.setUint16(10, dosT, true); h.v.setUint16(12, dosD, true); h.v.setUint32(14, crc, true);
      h.v.setUint32(18, f.data.length, true); h.v.setUint32(22, f.data.length, true); h.v.setUint16(26, name.length, true); h.v.setUint16(28, 0, true);
      parts.push(h.b, name, f.data);
      var c = hdr(46);
      c.v.setUint32(0, 0x02014b50, true); c.v.setUint16(4, 20, true); c.v.setUint16(6, 20, true); c.v.setUint16(8, 0x0800, true); c.v.setUint16(10, 0, true);
      c.v.setUint16(12, dosT, true); c.v.setUint16(14, dosD, true); c.v.setUint32(16, crc, true);
      c.v.setUint32(20, f.data.length, true); c.v.setUint32(24, f.data.length, true); c.v.setUint16(28, name.length, true);
      c.v.setUint32(42, off, true);
      central.push(c.b, name);
      off += 30 + name.length + f.data.length;
    });
    var cdSize = central.reduce(function (a, b) { return a + b.length; }, 0), e = hdr(22);
    e.v.setUint32(0, 0x06054b50, true); e.v.setUint16(8, files.length, true); e.v.setUint16(10, files.length, true);
    e.v.setUint32(12, cdSize, true); e.v.setUint32(16, off, true);
    return new Blob(parts.concat(central, [e.b]), { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }
  function xesc(s) { return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, ''); }
  function colName(i) { var s = ''; i++; while (i) { var m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }
  function xlsxBlob(sheetName, aoa, opt) {
    opt = opt || {};
    var bold = {}; (opt.boldRows || []).forEach(function (r) { bold[r] = 1; });
    var cols = opt.widths ? '<cols>' + opt.widths.map(function (w, i) { return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>'; }).join('') + '</cols>' : '';
    var rowsXml = aoa.map(function (row, r) {
      return '<row r="' + (r + 1) + '">' + row.map(function (v, c) {
        var ref = colName(c) + (r + 1), st = bold[r] ? ' s="1"' : '';
        if (v === '' || v == null) return '';
        if (typeof v === 'number' && isFinite(v)) return '<c r="' + ref + '"' + st + '><v>' + v + '</v></c>';
        return '<c r="' + ref + '" t="inlineStr"' + st + '><is><t xml:space="preserve">' + xesc(v) + '</t></is></c>';
      }).join('') + '</row>';
    }).join('');
    var X = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
    return zipStore([
      { name: '[Content_Types].xml', data: utf8(X + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>') },
      { name: '_rels/.rels', data: utf8(X + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>') },
      { name: 'xl/workbook.xml', data: utf8(X + '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="' + xesc(sheetName) + '" sheetId="1" r:id="rId1"/></sheets></workbook>') },
      { name: 'xl/_rels/workbook.xml.rels', data: utf8(X + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>') },
      { name: 'xl/styles.xml', data: utf8(X + '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Yu Gothic"/></font><font><b/><sz val="11"/><name val="Yu Gothic"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs></styleSheet>') },
      { name: 'xl/worksheets/sheet1.xml', data: utf8(X + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' + cols + '<sheetData>' + rowsXml + '</sheetData></worksheet>') }
    ]);
  }

  // ===== アプリ本体 =========================================================
  function createApp() {
    var api, state, data = null, loading = false, liveTimer = null;
    var view = {
      tab: store.get('tab') || 'list',
      types: store.get('types') || [],        // 選んだ種類（空＝すべて）
      by: USE_DRIVER ? (store.get('by') || 'driver') : 'device',   // ランキング・分析：driver / device
      who: null, q: '', shown: LIST_PAGE
    };

    function msg(text, err) { var m = $('me-msg'); m.hidden = !text; m.textContent = text || ''; m.className = 'me-msg' + (err ? ' err' : ''); }
    // 「7日」＝今日を含めてちょうど7日間（6日前〜今日）。「今日」＝1日
    function presetFrom(days) { return addDays(today(), -(Math.max(1, days) - 1)); }
    function range() {
      var from = $('me-from').value ? parseYmd($('me-from').value) : presetFrom(7);
      var to = $('me-to').value ? parseYmd($('me-to').value) : today();
      if (to < from) { var x = from; from = to; to = x; }
      return { from: from, to: to };
    }
    function setPreset(days) {
      $('me-to').value = ymd(today());
      $('me-from').value = ymd(presetFrom(days));
      store.set('days', days);
      markPresets(); load();
    }
    function markPresets() {
      var r = range(), isToday = ymd(r.to) === ymd(today()), days = Math.round((r.to - r.from) / 86400000) + 1;
      Array.prototype.forEach.call(document.querySelectorAll('.me-chip[data-days]'), function (b) {
        b.classList.toggle('on', isToday && +b.dataset.days === days);
      });
    }

    function load() {
      if (!api || loading) return;
      loading = true;
      var r = range();
      msg('読み込み中…');
      loadData(api, state, r.from, r.to).then(function (raw) {
        var sameRange = data && data.from.getTime() === raw.from.getTime() && data.end.getTime() === raw.end.getTime();
        data = build(raw);
        loading = false;
        if (!sameRange) { mapFitted = false; mapSel = null; }   // 期間を変えた時は、地図を警報の範囲に合わせ直す
        msg(data.rules.length ? '' : 'モービルアイのルールが見つかりません。MyGeotab のルール画面で「ME…」のルールがあるか確認してください。', !data.rules.length);
        $('me-updated').textContent = '更新 ' + hms(new Date());
        setLive();
        view.shown = LIST_PAGE;
        render();
      }).catch(function (e) {
        loading = false;
        msg('データを読み込めませんでした：' + (e && e.message ? e.message : e), true);
      });
    }
    function setLive() {
      var r = range(), live = ymd(r.to) >= ymd(today());
      $('me-live').classList.toggle('on', live);
      $('me-live').textContent = live ? 'Live' : '期間指定';
      $('me-live').title = live ? '期間に今日を含むため、5分ごとに自動で読み込み直します' : '過去の期間のため、自動では読み込み直しません';
      $('me-live-dot').classList.toggle('on', live);
      clearInterval(liveTimer);
      if (live) liveTimer = setInterval(function () { if (!document.hidden) load(); }, LIVE_MS);
    }

    // ----- 絞り込み -----
    function typeOn(k) { return !view.types.length || view.types.indexOf(k) >= 0; }
    function evs(list) { return (list || data.events).filter(function (e) { return typeOn(e.type); }); }
    function usedTypes() {
      var seen = {}; data.rules.forEach(function (r) { seen[r.type] = 1; });
      data.events.forEach(function (e) { seen[e.type] = 1; });
      return TYPES.filter(function (t) { return seen[t.key]; }).map(function (t) { return t.key; });
    }
    function nameOf(by, id) {
      if (by === 'device') return data.devName[id] || id;
      return id === UNKNOWN_KEY ? 'ドライバー不明' : (data.drvName[id] || id);
    }
    function keyOfEv(by, e) { return by === 'device' ? e.dev : e.drv; }

    // ----- 描画 -----
    function render() {
      if (!data) return;
      CHARTS = {};   // 前の描画のグラフのデータは捨てる
      renderChips();
      var list = evs();
      $('me-count').textContent = num(list.length) + ' 件';
      $('me-tab-n').textContent = '(' + num(list.length) + ')';
      Array.prototype.forEach.call(document.querySelectorAll('.me-tab'), function (b) { b.classList.toggle('on', b.dataset.tab === view.tab); });
      ['list', 'summary', 'rank', 'driver', 'edu'].forEach(function (k) { $('me-p-' + k).hidden = k !== view.tab; });
      if (view.tab === 'list') renderList(list);
      else if (view.tab === 'summary') renderSummary(list);
      else if (view.tab === 'edu') renderEdu(list);
      else if (view.tab === 'rank') renderRank(list);
      else renderDriver(list);
      renderRules();
    }

    function renderChips() {
      var cnt = {}; data.events.forEach(function (e) { cnt[e.type] = (cnt[e.type] || 0) + 1; });
      // シールドプラスもモービルアイの一部なので、見出しは「モービルアイ」1つだけにする
      var keys = usedTypes(), html = keys.length ? '<span class="me-group-label">モービルアイ</span>' : '';
      keys.forEach(function (k) {
        var t = TYPE[k];
        var on = view.types.indexOf(k) >= 0, off = view.types.length && !on;
        html += '<button type="button" class="me-chip me-type-chip' + (on ? ' on' : '') + (off ? ' off' : '') + '" data-type="' + k + '">' +
          '<i style="background:' + t.color + '"></i>' + esc(t.label) + ' <span class="n">' + (cnt[k] || 0) + '</span></button>';
      });
      $('me-type-chips').innerHTML = html || '<span class="me-sub">モービルアイのルールがありません</span>';
      $('me-type-all').hidden = !view.types.length;
    }

    // 警報一覧
    function renderList(list) {
      // 絞り込み（v1.5.2）：全角・半角と大文字・小文字をそろえ、空白は無視。空白で区切った語はすべて含むもの（例：「PCW 右」「pcw右」）。
      //   「みぎ」「ひだり」でも右・左の警報に当たるようにする
      var norm = function (s) { return String(s || '').normalize('NFKC').toLowerCase().replace(/\s+/g, ''); };
      var terms = view.q.normalize('NFKC').trim().split(/\s+/).map(norm).filter(Boolean);
      var rows = terms.length ? list.filter(function (e) {
        var lb = TYPE[e.type].label;
        var hay = norm((USE_DRIVER ? nameOf('driver', e.drv) + ' ' : '') + nameOf('device', e.dev) + ' ' + lb + ' ' + e.rule +
          (/[右左]/.test(lb) ? ' ' + lb.replace(/右/g, 'みぎ').replace(/左/g, 'ひだり') : ''));   // 「PCWみぎ」でも当たるように
        return terms.every(function (t) { return hay.indexOf(t) >= 0; }) || hay.indexOf(terms.join('')) >= 0;
      }) : list;
      var shown = rows.slice(0, view.shown);
      var html = '<div class="me-tools"><input type="search" id="me-q" placeholder="' + (USE_DRIVER ? 'ドライバー・' : '') + '車両・警報で絞り込み" value="' + esc(view.q) + '">' +
        '<span class="me-spacer"></span><button type="button" class="me-btn" id="me-csv">CSV出力</button></div>';
      html += '<div class="me-split"><div class="me-listpane">' +
        '<div class="me-listhead"><span><b>' + num(rows.length) + ' 件</b> / GPS取得 <span id="me-gps">' + num(gpsCount(rows)) + '</span>件</span>' +
        (rows.length > shown.length ? '<span class="me-sub">先頭 ' + num(shown.length) + '件を表示</span>' : '') + '</div>';
      if (!rows.length) html += '<div class="me-empty me-list-empty">この期間・条件の警報はありません</div>';
      else {
        html += '<div class="me-tablewrap" id="me-listwrap"><table class="me-table me-listtable"><thead><tr><th>警報種別</th><th>日時</th>' + (USE_DRIVER ? '<th>ドライバー</th>' : '') + '<th>車両</th><th>位置情報</th></tr></thead><tbody>' +
          shown.map(function (e) {
            var t = TYPE[e.type];
            return '<tr class="click' + (e.id === mapSel ? ' sel' : '') + '" data-ev="' + esc(e.id) + '" title="' + esc(e.rule) + (e.sec != null ? '（' + f1(e.sec) + '秒）' : '') + '\nクリックすると右の地図でこの警報の場所を表示します">' +
              '<td><span class="me-tag" style="background:' + t.color + '">' + esc(t.label) + '</span></td>' +
              '<td>' + dtShort(e.t) + '</td>' +
              (USE_DRIVER ? '<td>' + esc(nameOf('driver', e.drv)) + '</td>' : '') + '<td class="me-devcell">' + esc(nameOf('device', e.dev)) + '</td>' +
              '<td class="me-addrcell" data-addr="' + esc(e.id) + '">' + addrHtml(e) + '</td></tr>';
          }).join('') + '</tbody></table></div>';
        if (rows.length > shown.length) html += '<button type="button" class="me-btn me-more" id="me-more">さらに ' + Math.min(LIST_PAGE, rows.length - shown.length) + '件を表示</button>';
      }
      html += '</div><div class="me-mapslot" id="me-mapslot"><div id="me-mapnote" class="me-mapnote" hidden></div>' +
        '<div id="me-maphint" class="me-maphint"' + (mapSel ? ' hidden' : '') + '>← 警報を選択すると地図上に表示します</div></div></div>';
      $('me-p-list').innerHTML = html;
      bindListTools(rows);
      listRows = rows;
      attachMap(shown);
    }
    function dtShort(t) { var d = new Date(t); return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()) + ' ' + pad(d.getHours()) + ':' + pad(d.getMinutes()); }
    function gpsCount(rows) { return rows.filter(function (e) { return posCache[e.id]; }).length; }
    // 位置情報の欄：住所 → 調べ中 → 位置情報なし
    function addrHtml(e) {
      if (addrCache[e.id]) return '<span title="' + esc(addrCache[e.id]) + '">' + esc(String(addrCache[e.id]).replace(/^日本、\s*/, '')) + '</span>';
      if (posCache[e.id] === false) return '<span class="me-sub">位置情報なし</span>';
      return '<span class="me-sub">取得中…</span>';
    }
    function refreshAddrCells() {
      Array.prototype.forEach.call(document.querySelectorAll('td[data-addr]'), function (td) {
        var e = evById[td.dataset.addr]; if (e) td.innerHTML = addrHtml(e);
      });
      var g = $('me-gps'); if (g) g.textContent = num(gpsCount(listRows));
    }
    var listRows = [], evById = {};

    // ----- 警報一覧の右の地図 -----
    // 位置は、警報の時刻の前後30秒の位置記録（LogRecord）からいちばん近いものを使う
    var mapObj = null, mapEl = null, mapLayer = null, mapMarks = {}, mapSel = null, mapFitted = false, mapGen = 0;
    var posCache = {};   // 警報ID → {lat, lng, at} / false（位置記録なし）
    var addrCache = {};
    function posCall(e) {
      return ['Get', { typeName: 'LogRecord', search: { deviceSearch: { id: e.dev },
        fromDate: new Date(e.t - 30000).toISOString(), toDate: new Date(e.t + 30000).toISOString() } }];
    }
    function nearestPos(e, recs) {
      var list = (recs || []).filter(function (p) { return p.latitude && p.longitude; });
      if (!list.length) return false;
      list.sort(function (a, b) { return Math.abs(new Date(a.dateTime) - e.t) - Math.abs(new Date(b.dateTime) - e.t); });
      return { lat: list[0].latitude, lng: list[0].longitude };
    }
    function mapNote(text) { var n = $('me-mapnote'); if (n) { n.textContent = text || ''; n.hidden = !text; } }
    function attachMap(shown) {
      var slot = $('me-mapslot'); if (!slot) return;
      if (!window.L) { mapNote('地図を読み込めませんでした（インターネットの接続を確認してください）'); return; }
      if (!mapEl) {
        mapEl = document.createElement('div'); mapEl.id = 'me-map';
        slot.appendChild(mapEl);
        mapObj = L.map(mapEl, { zoomControl: true }).setView([36.5, 138], 5);   // 最初は日本全体
        L.tileLayer('https://tile.openstreetmap.org/{z}/{x}/{y}.png', { maxZoom: 19, attribution: '&copy; OpenStreetMap contributors' }).addTo(mapObj);
        mapLayer = L.layerGroup().addTo(mapObj);
      } else slot.appendChild(mapEl);
      setTimeout(function () { mapObj.invalidateSize(); }, 0);
      drawMarks(shown);
      loadPositions(shown);
    }
    // 表示中の警報の位置をまとめて調べる（まだ調べていないものだけ）
    function loadPositions(shown) {
      shown.forEach(function (e) { evById[e.id] = e; });
      var need = shown.filter(function (e) { return !(e.id in posCache); }), gen = ++mapGen;
      if (!need.length) { refreshAddrCells(); loadAddresses(shown, gen); return; }
      mapNote('警報の場所を調べています…（' + num(need.length) + '件）');
      multiChunk(api, need.map(posCall), 50).then(function (res) {
        need.forEach(function (e, i) { posCache[e.id] = nearestPos(e, res[i]); });
        if (gen !== mapGen) return;
        mapNote('');
        drawMarks(shown); refreshAddrCells(); loadAddresses(shown, gen);
      }).catch(function () { if (gen === mapGen) mapNote('警報の場所を調べられませんでした'); });
    }
    // 場所が分かった警報の住所をまとめて調べる（100件ずつ）
    function loadAddresses(shown, gen) {
      var need = shown.filter(function (e) { return posCache[e.id] && !addrCache[e.id]; });
      if (!need.length) return;
      var calls = [], groups = [];
      for (var i = 0; i < need.length; i += 100) {
        var part = need.slice(i, i + 100); groups.push(part);
        calls.push(['GetAddresses', { coordinates: part.map(function (e) { return { x: posCache[e.id].lng, y: posCache[e.id].lat }; }) }]);
      }
      multiChunk(api, calls, 10).then(function (res) {
        groups.forEach(function (part, gi) {
          part.forEach(function (e, j) {
            var a = res[gi] && res[gi][j], p = posCache[e.id];
            addrCache[e.id] = (a && a.formattedAddress) || (p.lat.toFixed(5) + ', ' + p.lng.toFixed(5));
          });
        });
        if (gen === mapGen) refreshAddrCells();
      }).catch(function () {
        need.forEach(function (e) { var p = posCache[e.id]; addrCache[e.id] = p.lat.toFixed(5) + ', ' + p.lng.toFixed(5); });
        if (gen === mapGen) refreshAddrCells();
      });
    }
    function drawMarks(shown) {
      if (!mapObj) return;
      mapLayer.clearLayers(); mapMarks = {};
      var pts = [];
      shown.forEach(function (e) {
        var p = posCache[e.id]; if (!p) return;
        var sel = e.id === mapSel;
        var m = L.circleMarker([p.lat, p.lng], { radius: sel ? 10 : 6, color: '#fff', weight: 2, fillColor: TYPE[e.type].color, fillOpacity: sel ? 1 : 0.85 })
          .on('click', function () { selectEvent(e.id, false); });
        m.bindTooltip(TYPE[e.type].label + '　' + dt(e.t));
        m.addTo(mapLayer); mapMarks[e.id] = m; pts.push([p.lat, p.lng]);
      });
      if (mapSel && mapMarks[mapSel]) mapMarks[mapSel].bringToFront();
      if (!mapFitted && pts.length && !mapSel) { mapObj.fitBounds(pts, { padding: [30, 30], maxZoom: 15 }); mapFitted = true; }
    }
    // 一覧の行・地図の点をクリックした時：その警報の場所へ移動して、内容を表示する
    function selectEvent(evId, fromList) {
      var e = data.events.filter(function (x) { return x.id === evId; })[0]; if (!e || !mapObj) return;
      mapSel = evId;
      var hint = $('me-maphint'); if (hint) hint.hidden = true;
      Array.prototype.forEach.call(document.querySelectorAll('#me-p-list tr[data-ev]'), function (tr) { tr.classList.toggle('sel', tr.dataset.ev === evId); });
      if (!fromList) {
        var tr = document.querySelector('#me-p-list tr[data-ev="' + (window.CSS && CSS.escape ? CSS.escape(evId) : evId) + '"]');
        if (tr) tr.scrollIntoView({ block: 'nearest' });
      }
      var go = function () {
        var p = posCache[evId];
        if (!p) { mapLayer && mapObj.closePopup(); mapNote('この警報の位置情報を取得できませんでした'); return; }
        mapNote('');
        var shown = Object.keys(mapMarks);
        if (!mapMarks[evId]) {   // 表示中の一覧にない時（念のため）
          mapMarks[evId] = L.circleMarker([p.lat, p.lng], { radius: 10, color: '#fff', weight: 2, fillColor: TYPE[e.type].color, fillOpacity: 1 }).addTo(mapLayer);
        }
        shown.forEach(function (id) { var m = mapMarks[id]; if (m && m.setRadius) { m.setRadius(id === evId ? 10 : 6); m.setStyle({ fillOpacity: id === evId ? 1 : 0.85 }); } });
        mapMarks[evId].bringToFront();
        mapObj.setView([p.lat, p.lng], Math.max(mapObj.getZoom(), 16));
        var gmap = 'https://www.google.com/maps?q=' + p.lat + ',' + p.lng;
        var body = function (addr) {
          return '<div class="me-pop"><b style="color:' + TYPE[e.type].color + '">' + esc(TYPE[e.type].label) + '</b><br>' +
            esc(dt(e.t)) + '<br>' + esc(nameOf('device', e.dev)) + (e.sec != null ? '（' + f1(e.sec) + '秒）' : '') +
            '<br><span class="me-sub">' + (addr ? esc(addr) : '住所を調べています…') + '</span>' +
            '<br><a href="' + gmap + '" target="_blank" rel="noopener">Googleマップで開く</a></div>';
        };
        var pop = L.popup({ offset: [0, -6] }).setLatLng([p.lat, p.lng]).setContent(body(addrCache[evId])).openOn(mapObj);
        if (!addrCache[evId]) {
          multiCall(api, [['GetAddresses', { coordinates: [{ x: p.lng, y: p.lat }] }]]).then(function (r) {
            var a = r && r[0] && r[0][0]; addrCache[evId] = (a && a.formattedAddress) || (p.lat.toFixed(5) + ', ' + p.lng.toFixed(5));
            if (mapSel === evId) pop.setContent(body(addrCache[evId]));
            refreshAddrCells();
          }).catch(function () { addrCache[evId] = p.lat.toFixed(5) + ', ' + p.lng.toFixed(5); if (mapSel === evId) pop.setContent(body(addrCache[evId])); });
        }
      };
      if (evId in posCache) go();
      else {
        mapNote('この警報の場所を調べています…');
        multiCall(api, [posCall(e)]).then(function (r) { posCache[evId] = nearestPos(e, r[0]); refreshAddrCells(); if (mapSel === evId) { go(); } })
          .catch(function () { mapNote('この警報の場所を調べられませんでした'); });
      }
    }
    function bindListTools(rows) {
      var q = $('me-q');
      // 日本語入力（変換中）の間は一覧を描き直さない。描き直すと入力欄が作り直され、変換中の文字（「m」など）が確定してしまうため。
      //   変換を確定した時（compositionend）にまとめて絞り込む
      var composing = false;
      var applyQ = function () { view.q = q.value; view.shown = LIST_PAGE; var pos = q.selectionStart; render(); var q2 = $('me-q'); q2.focus(); try { q2.setSelectionRange(pos, pos); } catch (e) { /* 無視 */ } };
      q.addEventListener('compositionstart', function () { composing = true; });
      q.addEventListener('compositionend', function () { composing = false; applyQ(); });
      q.addEventListener('input', function (ev) { if (composing || ev.isComposing) return; applyQ(); });
      var more = $('me-more'); if (more) more.addEventListener('click', function () { view.shown += LIST_PAGE; render(); });
      $('me-csv').addEventListener('click', function () { exportCsv(rows || []); });
    }
    function exportCsv(rows) {
      var head = ['日時', '曜日', '警報'].concat(USE_DRIVER ? ['ドライバー'] : [], ['車両', '継続時間（秒）', 'ルール名']);
      var lines = [head].concat(rows.map(function (e) {
        var t = TYPE[e.type];
        return [dt(e.t), WD[new Date(e.t).getDay()], t.label].concat(USE_DRIVER ? [nameOf('driver', e.drv)] : [], [nameOf('device', e.dev), e.sec != null ? f1(e.sec) : '', e.rule]);
      })).map(function (r) { return r.map(function (c) { c = String(c); return /[",\n]/.test(c) ? '"' + c.replace(/"/g, '""') + '"' : c; }).join(','); });
      var blob = new Blob(['﻿' + lines.join('\r\n')], { type: 'text/csv' });
      var a = document.createElement('a'), r = range();
      a.href = URL.createObjectURL(blob);
      a.download = 'モービルアイ警報_' + ymd(r.from) + '_' + ymd(r.to) + '.csv';
      document.body.appendChild(a); a.click(); setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
    }
    // 集計の共通部品
    function countBy(list, fn) { var c = {}; list.forEach(function (e) { var k = fn(e); c[k] = (c[k] || 0) + 1; }); return c; }
    function dayLabels() {
      var out = []; for (var i = 0; i < data.days; i++) out.push(addDays(data.from, i)); return out;
    }
    function dailySeries(list, keys) {
      var days = dayLabels(), idx = {}; days.forEach(function (d, i) { idx[ymd(d)] = i; });
      return keys.map(function (k) {
        var v = days.map(function () { return 0; });
        list.forEach(function (e) { if (e.type === k) { var i = idx[ymd(new Date(e.t))]; if (i != null) v[i]++; } });
        return { color: TYPE[k].color, name: TYPE[k].label, values: v };
      });
    }
    function hourSeries(list, keys) {
      return keys.map(function (k) {
        var v = []; for (var h = 0; h < 24; h++) v.push(0);
        list.forEach(function (e) { if (e.type === k) v[new Date(e.t).getHours()]++; });
        return { color: TYPE[k].color, name: TYPE[k].label, values: v };
      });
    }
    function wdSeries(list, keys) {
      return keys.map(function (k) {
        var v = [0, 0, 0, 0, 0, 0, 0];
        list.forEach(function (e) { if (e.type === k) v[(new Date(e.t).getDay() + 6) % 7]++; });   // 月曜始まり
        return { color: TYPE[k].color, name: TYPE[k].label, values: v };
      });
    }
    function typeRows(list) {
      var c = countBy(list, function (e) { return e.type; });
      return TYPES.filter(function (t) { return c[t.key]; }).map(function (t) { return { label: t.label, v: c[t.key], color: t.color, key: t.key }; })
        .sort(function (a, b) { return b.v - a.v; });
    }
    function presentKeys(list) { var c = countBy(list, function (e) { return e.type; }); return TYPES.filter(function (t) { return c[t.key]; }).map(function (t) { return t.key; }); }
    // 前の期間との比べ方（v1.5.2）：前の期間が少ない（10件未満）時は % にせず件数で、3倍以上は「約N倍」で表す
    //   （例：前の期間 1件 → 1425件 を「142400%増」と出さない）
    var FEW_PREV = 10;
    function changeWords(cur, prev) {
      if (cur === prev) return '変わっていません';
      if (prev < FEW_PREV) return '前の期間は ' + num(prev) + '件だけで、' + (cur > prev ? num(cur - prev) + '件増えています' : num(prev - cur) + '件減っています');
      if (cur >= prev * 3) return '約' + f1(cur / prev) + '倍に増えています';
      var ch = Math.round((cur - prev) / prev * 100);
      return ch > 0 ? ch + '% 増えています' : ch < 0 ? (-ch) + '% 減っています' : 'ほぼ変わっていません';
    }
    function changeText(cur, prev) {
      if (!prev) return { text: '前の期間：0件', cls: '' };
      var cls = cur > prev ? 'up' : cur < prev ? 'down' : '';
      if (prev < FEW_PREV) return { text: '前の期間 ' + num(prev) + '件（' + (cur >= prev ? '+' : '') + num(cur - prev) + '件）', cls: cls };
      if (cur >= prev * 3) return { text: '前の期間の約' + f1(cur / prev) + '倍（' + num(prev) + '件）', cls: cls };
      var ch = Math.round((cur - prev) / prev * 100);
      return { text: '前の期間より ' + (ch > 0 ? '+' : '') + ch + '%（' + num(prev) + '件）', cls: ch > 0 ? 'up' : ch < 0 ? 'down' : '' };
    }
    function hourCounts(list) { var v = []; for (var h = 0; h < 24; h++) v.push(0); list.forEach(function (e) { v[new Date(e.t).getHours()]++; }); return v; }
    function peakHour(list) {
      var v = hourCounts(list), best = -1, bi = null;
      v.forEach(function (n, h) { if (n > best) { best = n; bi = h; } });
      return best > 0 ? { h: bi, n: best } : null;
    }

    // サマリー
    // 元の「モービルアイ警報データ」のサマリーと同じ並び：
    // 見出し（PDF出力）→ 種類別カード → 車両ランキング → 日次 → 時間別 → 警報多発地点
    var sumView = { mode: store.get('sumMode') || 'count', all: false, map: store.get('sumMap') || 'spot' };
    function renderSummary(list) {
      var prev = evs(data.prevEvents), km = data.km.cur.all, ch = changeText(list.length, prev.length);
      var keys = presentKeys(list), tc = countBy(list, function (e) { return e.type; });
      var r = range();
      var html = '<div class="me-sumbar"><div><strong>警報データサマリー</strong><span>' + (COMPANY_GROUP ? esc(COMPANY_GROUP) + '・' : '') + '選択期間の警報傾向（' + md(r.from) + '〜' + md(r.to) + '・' + data.days + '日間）</span></div>' +
        '<button type="button" class="me-btn me-btn-strong" id="me-sum-pdf">PDF出力</button></div>';
      // 種類別カード（最初に合計）
      html += '<div class="me-cards">' +
        card('合計', list.length, '#25477b', ch.text + (km ? '・100kmあたり ' + f2(list.length / km * 100) + '件' : ''), ch.cls) +
        keys.map(function (k) {
          return card(TYPE[k].label, tc[k], TYPE[k].color, '全体の ' + Math.round(tc[k] / list.length * 100) + '%');
        }).join('') + '</div>';
      if (!list.length) { $('me-p-summary').innerHTML = html + '<div class="me-box me-empty">この期間・条件の警報はありません</div>'; bindSummary(list); return; }

      // 車両ランキング（色分けした横棒・上位10台）
      var rows = entityRows('device', list).filter(function (x) { return x.n > 0; });
      var per = sumView.mode === 'per100';
      rows.forEach(function (x) { x.val = per ? (x.rate == null ? -1 : x.rate) : x.n; });
      rows.sort(function (a, b) { return b.val - a.val || b.n - a.n; });
      var shownRows = sumView.all ? rows : rows.slice(0, 10);
      html += '<div class="me-box me-sum-rank"><div class="me-boxhead"><h2>車両ランキング<small>' + (per ? '走行100kmあたりの警報件数' : '警報の件数') + 'が多い順</small></h2>' +
        '<span class="me-seg" id="me-sum-mode"><button type="button" data-mode="count" class="' + (per ? '' : 'on') + '">実数</button><button type="button" data-mode="per100" class="' + (per ? 'on' : '') + '">100kmあたり</button></span></div>' +
        legend(keys) + rankBars(shownRows, keys, per) +
        (rows.length > 10 ? '<button type="button" class="me-link" id="me-sum-all">' + (sumView.all ? '上位10台に戻す' : 'すべて表示（' + rows.length + '台）') + '</button>' : '') +
        '</div>';

      // v1.5.2：日次と時間別のグラフを半分の幅にして横に並べる（狭い画面では縦に並ぶ）。
      //   グラフの幅は棒の本数に合わせる（fit）。半分の幅の枠より広くならないよう、日次は最大 700
      html += '<div class="me-grid2 me-charts2">' +
        '<div class="me-box"><h2>日次警報データ</h2>' + vbars(dayLabels().map(md), dailySeries(list, keys), { fit: 48, fitMax: 700, h: 200, maxLabels: 10, fmt: dayFmt }) + legend(keys) + '</div>' +
        '<div class="me-box"><h2>時間別警報データ<small>何時台に多いか</small></h2>' + vbars(hourLabels(), hourSeries(list, keys), { fit: 22, h: 200, maxLabels: 24, fmt: hourFmt }) + legend(keys) + '</div>' +
        '</div>';
      html += '<div class="me-box me-hot"><div class="me-boxhead"><h2>警報多発地点<small id="me-hot-sub"></small></h2>' +
        '<span class="me-seg" id="me-hot-mode"><button type="button" data-map="spot" class="' + (sumView.map === 'spot' ? 'on' : '') + '">地点</button><button type="button" data-map="heat" class="' + (sumView.map === 'heat' ? 'on' : '') + '">ヒートマップ</button></span></div>' +
        '<div class="me-hotslot" id="me-hotslot"><div id="me-hotnote" class="me-mapnote" hidden></div></div>' +
        '<div id="me-hotlist" class="me-hotlist"></div></div>';
      $('me-p-summary').innerHTML = html;
      bindSummary(list);
      attachHotMap(list);
    }
    // 色分けした横棒（車両ごと）。rows には val（並べ替えの値）が入っている
    function rankBars(rows, keys, per) {
      var maxV = Math.max.apply(null, rows.map(function (x) { return x.val; }).concat([0.0001]));
      return '<div class="me-rankbars">' + rows.map(function (x, i) {
        var segs = keys.map(function (k) {
          var c = x.c[k] || 0; if (!c) return '';
          var w = (per ? (x.rate || 0) * c / x.n : c) / maxV * 100;
          return '<span style="width:' + w + '%;background:' + TYPE[k].color + '" title="' + esc(TYPE[k].label) + '：' + c + '件"></span>';
        }).join('');
        return '<div class="me-rankrow click" data-who="' + esc(x.id) + '" title="クリックすると車両分析を開きます">' +
          '<span class="me-rankno' + (i < 3 && x.n ? ' top' : '') + '">' + (i + 1) + '</span>' +
          '<span class="me-rankname"><b>' + esc(x.name) + '</b><small>' + (x.km ? num(x.km) + ' km走行' : '走行距離なし') + '</small></span>' +
          '<span class="me-rankbar">' + segs + '</span>' +
          '<span class="me-rankval">' + (per ? (x.rate == null ? '–' : f2(x.rate)) + '<small>件/100km</small>' : num(x.n) + '<small>件</small>') + '</span></div>';
      }).join('') + '</div>';
    }
    function card(label, n, color, desc, cls) {
      return '<div class="me-card"><span class="me-card-n" style="color:' + color + '">' + num(n || 0) + '</span>' +
        '<span class="me-card-l">' + esc(label) + '</span>' + (desc ? '<span class="me-card-d ' + (cls || '') + '">' + esc(desc) + '</span>' : '') +
        '<i style="background:' + color + '"></i></div>';
    }
    function bindSummary(list) {
      var pdf = $('me-sum-pdf'); if (pdf) pdf.addEventListener('click', function () { printPanel('summary'); });
      Array.prototype.forEach.call(document.querySelectorAll('#me-sum-mode button'), function (b) {
        b.addEventListener('click', function () { sumView.mode = b.dataset.mode; store.set('sumMode', sumView.mode); render(); });
      });
      var all = $('me-sum-all'); if (all) all.addEventListener('click', function () { sumView.all = !sumView.all; render(); });
      Array.prototype.forEach.call(document.querySelectorAll('#me-p-summary .me-rankrow[data-who]'), function (row) {
        row.addEventListener('click', function () { view.who = row.dataset.who; view.tab = 'driver'; store.set('tab', 'driver'); render(); window.scrollTo(0, 0); });
      });
      Array.prototype.forEach.call(document.querySelectorAll('#me-hot-mode button'), function (b) {
        b.addEventListener('click', function () {
          sumView.map = b.dataset.map; store.set('sumMap', sumView.map);
          Array.prototype.forEach.call(document.querySelectorAll('#me-hot-mode button'), function (x) { x.classList.toggle('on', x === b); });
          drawHot(hotList);
        });
      });
    }

    // ----- 警報多発地点の地図 -----
    var hotObj = null, hotEl = null, hotLayer = null, hotGen = 0, hotList = [], hotFitKey = '', spotAddr = {};
    var HOT_MAX = 3000;   // 位置を調べる警報の上限（多すぎると時間がかかるため）
    function hotNote(t) { var n = $('me-hotnote'); if (n) { n.textContent = t || ''; n.hidden = !t; } }
    function attachHotMap(list) {
      var slot = $('me-hotslot'); if (!slot) return;
      if (!window.L) { hotNote('地図を読み込めませんでした（インターネットの接続を確認してください）'); return; }
      if (!hotEl) {
        hotEl = document.createElement('div'); hotEl.id = 'me-hotmap'; slot.appendChild(hotEl);
        hotObj = L.map(hotEl).setView([36.5, 138], 5);
        L.tileLayer('https://tile.openstreetmap.org/{z}/{x}/{y}.png', { maxZoom: 19, attribution: '&copy; OpenStreetMap contributors' }).addTo(hotObj);
        hotLayer = L.layerGroup().addTo(hotObj);
      } else slot.appendChild(hotEl);
      setTimeout(function () { hotObj.invalidateSize(); }, 0);
      var target = list.slice(0, HOT_MAX), gen = ++hotGen;
      hotList = target;
      target.forEach(function (e) { evById[e.id] = e; });
      var need = target.filter(function (e) { return !(e.id in posCache); });
      $('me-hot-sub').textContent = list.length > HOT_MAX ? '新しい順に ' + num(HOT_MAX) + '件まで' : '';
      drawHot(target);
      if (!need.length) return;
      hotNote('警報の場所を調べています…（' + num(need.length) + '件）');
      multiChunk(api, need.map(posCall), 50).then(function (res) {
        need.forEach(function (e, i) { posCache[e.id] = nearestPos(e, res[i]); });
        if (gen !== hotGen) return;
        hotNote(''); drawHot(target);
      }).catch(function () { if (gen === hotGen) hotNote('警報の場所を調べられませんでした'); });
    }
    // 約100m四方ごとにまとめて「地点」にする
    function hotSpots(list) {
      var g = {};
      list.forEach(function (e) {
        var p = posCache[e.id]; if (!p) return;
        var k = (Math.round(p.lat * 1000) / 1000) + ',' + (Math.round(p.lng * 1000) / 1000);
        var s = g[k] || (g[k] = { key: k, lat: 0, lng: 0, n: 0, c: {}, ids: [], addr: spotAddr[k] });
        s.lat += p.lat; s.lng += p.lng; s.n++; s.c[e.type] = (s.c[e.type] || 0) + 1; s.ids.push(e.id);
      });
      return Object.keys(g).map(function (k) { var s = g[k]; s.lat /= s.n; s.lng /= s.n; return s; }).sort(function (a, b) { return b.n - a.n; });
    }
    function drawHot(list) {
      if (!hotObj) return;
      hotLayer.clearLayers();
      var spots = hotSpots(list), pts = [];
      if (sumView.map === 'heat' && L.heatLayer) {
        var heat = [];
        list.forEach(function (e) { var p = posCache[e.id]; if (p) heat.push([p.lat, p.lng, 1]); });
        if (heat.length) L.heatLayer(heat, { radius: 22, blur: 18, maxZoom: 16, minOpacity: 0.35 }).addTo(hotLayer);
      } else {
        var maxN = spots.length ? spots[0].n : 1;
        spots.forEach(function (s) {
          var top = Object.keys(s.c).sort(function (a, b) { return s.c[b] - s.c[a]; })[0];
          var m = L.circleMarker([s.lat, s.lng], { radius: 5 + 13 * Math.sqrt(s.n / maxN), color: '#fff', weight: 2, fillColor: TYPE[top].color, fillOpacity: 0.85 });
          m.bindTooltip(s.n + '件（最多：' + TYPE[top].label + '）');
          m.on('click', function () { spotPopup(s, m); });
          m.addTo(hotLayer);
        });
      }
      spots.forEach(function (s) { pts.push([s.lat, s.lng]); });
      var fitKey = list.length + ':' + spots.length;
      if (pts.length && fitKey !== hotFitKey) { hotObj.fitBounds(pts, { padding: [30, 30], maxZoom: 15 }); hotFitKey = fitKey; }
      renderHotList(spots.slice(0, 5));
    }
    function spotBody(s, addr) {
      var rows = Object.keys(s.c).sort(function (a, b) { return s.c[b] - s.c[a]; });
      return '<div class="me-pop"><b>この地点の警報 ' + s.n + '件</b><br><span class="me-sub">' + (addr ? esc(addr) : '住所を調べています…') + '</span>' +
        rows.map(function (k) { return '<br><i class="me-dotc" style="background:' + TYPE[k].color + '"></i>' + esc(TYPE[k].label) + '　' + s.c[k] + '件'; }).join('') +
        '<br><a href="https://www.google.com/maps?q=' + s.lat + ',' + s.lng + '" target="_blank" rel="noopener">Googleマップで開く</a></div>';
    }
    function spotPopup(s, m) {
      var pop = L.popup().setLatLng([s.lat, s.lng]).setContent(spotBody(s, s.addr)).openOn(hotObj);
      if (s.addr) return;
      multiCall(api, [['GetAddresses', { coordinates: [{ x: s.lng, y: s.lat }] }]]).then(function (r) {
        var a = r && r[0] && r[0][0]; s.addr = spotAddr[s.key] = ((a && a.formattedAddress) || '').replace(/^日本、\s*/, '') || (s.lat.toFixed(5) + ', ' + s.lng.toFixed(5));
        pop.setContent(spotBody(s, s.addr));
      }).catch(function () { /* 住所なしでも表示は続ける */ });
    }
    // 地図の下：件数の多い地点 上位5か所
    function renderHotList(top) {
      var box = $('me-hotlist'); if (!box) return;
      if (!top.length) { box.innerHTML = ''; return; }
      box.innerHTML = '<h3>警報の多い地点（上位' + top.length + 'か所）</h3><ol>' + top.map(function (s, i) {
        var keys = Object.keys(s.c).sort(function (a, b) { return s.c[b] - s.c[a]; });
        return '<li data-spot="' + i + '"><b>' + s.n + '件</b> <span class="me-hotaddr">' + (s.addr ? esc(s.addr) : '住所を調べています…') + '</span> ' +
          keys.slice(0, 3).map(function (k) { return '<span class="me-tag" style="background:' + TYPE[k].color + '">' + esc(TYPE[k].label) + ' ' + s.c[k] + '</span>'; }).join(' ') + '</li>';
      }).join('') + '</ol>';
      Array.prototype.forEach.call(box.querySelectorAll('li[data-spot]'), function (li) {
        li.addEventListener('click', function () { var s = top[+li.dataset.spot]; hotObj.setView([s.lat, s.lng], 16); spotPopup(s); });
      });
      var need = top.filter(function (s) { return !s.addr; });
      if (!need.length) return;
      multiCall(api, [['GetAddresses', { coordinates: need.map(function (s) { return { x: s.lng, y: s.lat }; }) }]]).then(function (r) {
        need.forEach(function (s, j) { var a = r && r[0] && r[0][j]; s.addr = spotAddr[s.key] = ((a && a.formattedAddress) || '').replace(/^日本、\s*/, '') || (s.lat.toFixed(5) + ', ' + s.lng.toFixed(5)); });
        Array.prototype.forEach.call(box.querySelectorAll('li[data-spot]'), function (li) { var s = top[+li.dataset.spot]; li.querySelector('.me-hotaddr').textContent = s.addr || ''; });
      }).catch(function () { /* 住所なしでも表示は続ける */ });
    }

    // PDF出力：印刷画面を開く（「PDFに保存」を選ぶとPDFになる）
    function printPanel(name) {
      document.body.classList.add('me-printing', 'me-printing-' + name);
      var done = function () { document.body.classList.remove('me-printing', 'me-printing-' + name); window.removeEventListener('afterprint', done); };
      window.addEventListener('afterprint', done);
      if (hotObj) hotObj.invalidateSize();
      if (eduObj) eduObj.invalidateSize();
      setTimeout(function () { window.print(); setTimeout(done, 1000); }, 300);
    }
    function dayFmt(lb, i) { var d = addDays(data.from, i); return md(d) + '（' + WD[d.getDay()] + '）'; }
    function hourFmt(lb) { return pad(+lb) + ':00〜' + pad(+lb) + ':59'; }
    function hourLabels() { var o = []; for (var h = 0; h < 24; h++) o.push(String(h)); return o; }
    function kpi(label, value, sub, cls) {
      return '<div class="me-kpi"><span>' + esc(label) + '</span><strong>' + esc(value) + '</strong>' + (sub ? '<small class="' + (cls || '') + '">' + esc(sub) + '</small>' : '') + '</div>';
    }

    // ランキング用の行（対象ごとの件数・距離・100kmあたり）
    function entityRows(by, list) {
      var g = {}, kmMap = by === 'device' ? data.km.cur.dev : data.km.cur.drv;
      list.forEach(function (e) { var k = keyOfEv(by, e); (g[k] = g[k] || []).push(e); });
      Object.keys(kmMap).forEach(function (k) { if (!g[k] && kmMap[k] > 1) g[k] = []; });
      return Object.keys(g).map(function (k) {
        var l = g[k], c = countBy(l, function (e) { return e.type; }), top = null;
        Object.keys(c).forEach(function (t) { if (!top || c[t] > c[top]) top = t; });
        var d = kmMap[k] || 0;
        return { id: k, name: nameOf(by, k), n: l.length, km: d, rate: d > 0 ? l.length / d * 100 : null, top: top, c: c };
      });
    }
    // ランキング（元の「ランキング」画面と同じ形：期間の選択・色分けした横棒・Excel／PDF出力）
    var rankView = { mode: store.get('rankMode') || 'count' };
    function monthRange(v) {   // 'YYYY-MM' → その月の1日〜末日（今月は今日まで）
      var p = String(v).split('-'), from = new Date(+p[0], +p[1] - 1, 1), to = new Date(+p[0], +p[1], 0);
      if (to > today()) to = today();
      return { from: from, to: to };
    }
    function rankPeriods() {
      var t = today(), y = addDays(t, -1);
      return {
        yesterday: { from: y, to: y },
        week: { from: presetFrom(7), to: t },
        month: { from: new Date(t.getFullYear(), t.getMonth() - 1, t.getDate() + 1), to: t }
      };
    }
    function rankRows(list) {
      var per = rankView.mode === 'per100';
      var rows = entityRows('device', list);
      rows.forEach(function (x) { x.val = per ? (x.rate == null ? -1 : x.rate) : x.n; });
      rows.sort(function (a, b) { return b.val - a.val || b.n - a.n || a.name.localeCompare(b.name, 'ja'); });
      return rows;
    }
    function renderRank(list) {
      var r = range(), keys = presentKeys(list), per = rankView.mode === 'per100';
      var P = rankPeriods(), cur = ymd(r.from) + '_' + ymd(r.to), on = '';
      Object.keys(P).forEach(function (k) { if (ymd(P[k].from) + '_' + ymd(P[k].to) === cur) on = k; });
      var mv = r.from.getDate() === 1 && ymd(monthRange(ymd(r.from).slice(0, 7)).to) === ymd(r.to) ? ymd(r.from).slice(0, 7) : '';
      var html = '<div class="me-sumbar"><div><strong>警報ランキング</strong><span>' + (COMPANY_GROUP ? esc(COMPANY_GROUP) + '・' : '') + '車両ごとの警報（' + ymd(r.from).replace(/-/g, '/') + '〜' + ymd(r.to).replace(/-/g, '/') + '・' + data.days + '日間）</span></div>' +
        '<span class="me-btns"><button type="button" class="me-btn" id="me-rank-xlsx">Excel出力</button><button type="button" class="me-btn me-btn-strong" id="me-rank-pdf">PDF出力</button></span></div>';
      html += '<div class="me-rank-tools">' +
        '<label class="me-month' + (mv ? ' on' : '') + '">月を選択 <input type="month" id="me-rank-month" value="' + mv + '" max="' + ymd(today()).slice(0, 7) + '"></label>' +
        '<span class="me-seg" id="me-rank-period">' +
        [['yesterday', '昨日'], ['week', '過去1週間'], ['month', '過去1ヵ月']].map(function (p) {
          return '<button type="button" data-p="' + p[0] + '" class="' + (on === p[0] ? 'on' : '') + '">' + p[1] + '</button>';
        }).join('') + '</span>' +
        '<span class="me-seg" id="me-rank-mode"><button type="button" data-mode="count" class="' + (per ? '' : 'on') + '">警報実数</button><button type="button" data-mode="per100" class="' + (per ? 'on' : '') + '">100kmあたり</button></span></div>';
      var rows = rankRows(list);
      if (!rows.length) { $('me-p-rank').innerHTML = html + '<div class="me-box me-empty">この期間・条件の警報はありません</div>'; bindRank(rows, keys); return; }
      var total = list.length, km = data.km.cur.all;
      html += '<div class="me-box me-rank-box"><div class="me-boxhead"><h2>車両別の警報<small>' + (per ? '走行100kmあたりの警報件数' : '警報の件数') + 'が多い順・' + rows.length + '台・合計 ' + num(total) + '件' +
        (km ? '（100kmあたり ' + f2(total / km * 100) + '件）' : '') + '</small></h2></div>' +
        legend(keys) + rankBars(rows, keys, per) +
        '<p class="me-sub me-rank-note">行をクリックすると、その車両の車両分析を開きます。' + (per ? '走行が50km未満の車両は、100kmあたりの値が大きく出やすいので参考にしてください。' : '') + '</p></div>';
      $('me-p-rank').innerHTML = html;
      bindRank(rows, keys);
    }
    function setRange(from, to) {
      $('me-from').value = ymd(from); $('me-to').value = ymd(to);
      markPresets(); load();
    }
    function bindRank(rows, keys) {
      $('me-rank-pdf').addEventListener('click', function () { printPanel('rank'); });
      $('me-rank-xlsx').addEventListener('click', function () { exportRankXlsx(rows, keys); });
      $('me-rank-month').addEventListener('change', function () { if (this.value) { var m = monthRange(this.value); setRange(m.from, m.to); } });
      Array.prototype.forEach.call(document.querySelectorAll('#me-rank-period button'), function (b) {
        b.addEventListener('click', function () { var p = rankPeriods()[b.dataset.p]; setRange(p.from, p.to); });
      });
      Array.prototype.forEach.call(document.querySelectorAll('#me-rank-mode button'), function (b) {
        b.addEventListener('click', function () { rankView.mode = b.dataset.mode; store.set('rankMode', rankView.mode); render(); });
      });
      Array.prototype.forEach.call(document.querySelectorAll('#me-p-rank .me-rankrow[data-who]'), function (row) {
        row.addEventListener('click', function () { view.who = row.dataset.who; view.tab = 'driver'; store.set('tab', 'driver'); render(); window.scrollTo(0, 0); });
      });
    }
    function exportRankXlsx(rows, keys) {
      var r = range(), aoa = [
        ['モービルアイ警報ランキング' + (COMPANY_GROUP ? '（' + COMPANY_GROUP + '）' : '')],
        ['期間', ymd(r.from).replace(/-/g, '/') + '〜' + ymd(r.to).replace(/-/g, '/') + '（' + data.days + '日間）'],
        ['並び順', rankView.mode === 'per100' ? '走行100kmあたりの警報件数が多い順' : '警報の件数が多い順'],
        [],
        ['順位', '車両', '警報合計', '走行距離（km）', '100kmあたり（件）'].concat(keys.map(function (k) { return TYPE[k].label; }))
      ];
      var head = aoa.length - 1;
      rows.forEach(function (x, i) {
        aoa.push([i + 1, x.name, x.n, Math.round(x.km * 10) / 10, x.rate == null ? '' : Math.round(x.rate * 100) / 100].concat(keys.map(function (k) { return x.c[k] || 0; })));
      });
      var blob = xlsxBlob('ランキング', aoa, { boldRows: [0, head], widths: [6, 22, 10, 14, 16].concat(keys.map(function () { return 14; })) });
      var a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = 'モービルアイ警報ランキング_' + ymd(r.from) + '_' + ymd(r.to) + '.xlsx';
      document.body.appendChild(a); a.click(); setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
    }
    function seg() {
      if (!USE_DRIVER) return '';
      return '<span class="me-seg"><button type="button" data-by="driver" class="' + (view.by === 'driver' ? 'on' : '') + '">人</button>' +
        '<button type="button" data-by="device" class="' + (view.by === 'device' ? 'on' : '') + '">車両</button></span>';
    }
    function bindSeg() {
      Array.prototype.forEach.call(document.querySelectorAll('.me-seg button[data-by]'), function (b) {
        b.addEventListener('click', function () { if (view.by === b.dataset.by) return; view.by = b.dataset.by; view.who = null; store.set('by', view.by); render(); });
      });
    }

    // ドライバー分析
    function renderDriver(list) {
      var by = view.by, rows = entityRows(by, list).sort(function (a, b) { return a.name.localeCompare(b.name, 'ja'); });
      if (view.who && !rows.some(function (r) { return r.id === view.who; })) view.who = null;
      if (!view.who && rows.length) view.who = rows.slice().sort(function (a, b) { return b.n - a.n; })[0].id;
      var html = '<div class="me-pick"><h2>' + (by === 'device' ? '車両分析' : 'ドライバー分析') + '</h2>' +
        '<span class="me-sub">モービルアイの警報と走行距離から分析</span>' + seg() +
        '<label>' + (by === 'device' ? '車両' : 'ドライバー') + ' <select id="me-who">' +
        rows.map(function (r) { return '<option value="' + esc(r.id) + '"' + (r.id === view.who ? ' selected' : '') + '>' + esc(r.name) + '（' + r.n + '件）</option>'; }).join('') +
        '</select></label>' + (rows.length ? '<button type="button" class="me-btn me-btn-strong" id="me-ana-pdf">PDF出力</button>' : '') + '</div>';
      if (!view.who) { $('me-p-driver').innerHTML = html + '<div class="me-box me-empty">データがありません</div>'; bindSeg(); return; }
      var me = list.filter(function (e) { return keyOfEv(by, e) === view.who; });
      var prev = evs(data.prevEvents).filter(function (e) { return keyOfEv(by, e) === view.who; });
      var row = rows.filter(function (r) { return r.id === view.who; })[0];
      var tr = typeRows(me), top = tr[0], pk = peakHour(me), ch = changeText(me.length, prev.length);
      var fleetKm = data.km.cur.all, fleetRate = fleetKm ? list.length / fleetKm * 100 : null;
      html += '<div class="me-kpis">' +
        kpi('警報合計', num(me.length) + '件', ch.text, ch.cls) +
        kpi('最多警報', top ? top.label : '–', top ? top.v + '件（' + Math.round(top.v / me.length * 100) + '%）' : '') +
        kpi('警報ピーク時間', pk ? pad(pk.h) + ':00台' : '–', pk ? pk.n + '件' : '') +
        kpi('警報種別数', tr.length + '種類', '') +
        kpi('100kmあたり', row.rate == null ? '–' : f2(row.rate) + '件', '走行 ' + num(row.km) + 'km' + (fleetRate != null ? '・全体 ' + f2(fleetRate) + '件' : '')) +
        '</div>';
      html += '<div class="me-box me-advice"><h2>分析サマリー / 改善事項</h2><div class="me-grid2">' +
        '<div><h3>傾向</h3>' + trendHtml(me, prev, row, fleetRate, tr, pk) + '</div>' +
        '<div><h3>改善事項</h3>' + adviceHtml(me, row, fleetRate, tr) + '</div></div></div>';
      var recent = me.slice(0, 10);
      if (me.length) {
        var keys = presentKeys(me), tb = trendBuckets(anaView.trend);
        html += '<div class="me-box"><div class="me-boxhead"><h2>警報の推移</h2>' +
          '<span class="me-seg" id="me-ana-trend">' + [['day', '日次'], ['week', '週次'], ['month', '月次']].map(function (p) {
            return '<button type="button" data-trend="' + p[0] + '" class="' + (anaView.trend === p[0] ? 'on' : '') + '">' + p[1] + '</button>';
          }).join('') + '</span></div>' +
          vbars(tb.labels, keys.map(function (k) {
            var v = tb.labels.map(function () { return 0; });
            me.forEach(function (e) { if (e.type === k) { var i = tb.index(e.t); if (i >= 0) v[i]++; } });
            return { color: TYPE[k].color, name: TYPE[k].label, values: v };
          }), { fit: 56, h: 200, maxLabels: 16, fmt: tb.fmt }) + legend(keys) + '</div>';   // v1.5.2：本数に合わせて幅を変える
        html += '<div class="me-grid2">' +
          '<div class="me-box"><h2>警報内訳</h2>' + donut(tr, me.length) + '</div>' +
          '<div class="me-box"><h2>時間帯別</h2>' + vbars(hourLabels(), hourSeries(me, keys), { fit: 22, h: 200, maxLabels: 24, fmt: hourFmt }) + legend(keys) + '</div>' +
          '</div>';
      }
      html += corrHtml(list);
      html += '<div class="me-box"><h2>直近の警報<small>新しい順に' + recent.length + '件</small></h2>' +
        (recent.length ? '<div class="me-tablewrap"><table class="me-table me-recent"><thead><tr><th>日時</th><th>警報種別</th><th class="r">継続時間</th><th>位置情報</th></tr></thead><tbody>' +
          recent.map(function (e) {
            var t = TYPE[e.type];
            return '<tr><td>' + dtShort(e.t) + '</td><td><span class="me-tag" style="background:' + t.color + '">' + esc(t.label) + '</span></td>' +
              '<td class="r">' + (e.sec != null ? f1(e.sec) + '秒' : '<span class="me-sub">–</span>') + '</td>' +
              '<td class="me-addrcell" data-addr="' + esc(e.id) + '">' + addrHtml(e) + '</td></tr>';
          }).join('') + '</tbody></table></div>' : '<div class="me-empty">この期間の警報はありません</div>') + '</div>';
      $('me-p-driver').innerHTML = html;
      bindSeg();
      $('me-who').addEventListener('change', function () { view.who = this.value; render(); });
      $('me-ana-pdf').addEventListener('click', function () { printPanel('driver'); });
      Array.prototype.forEach.call(document.querySelectorAll('#me-ana-trend button'), function (b) {
        b.addEventListener('click', function () { anaView.trend = b.dataset.trend; store.set('anaTrend', anaView.trend); render(); });
      });
      Array.prototype.forEach.call(document.querySelectorAll('#me-corr-mode button'), function (b) {
        b.addEventListener('click', function () { anaView.corrMode = b.dataset.mode; store.set('corrMode', anaView.corrMode); render(); });
      });
      ['x', 'y'].forEach(function (ax) {
        var s = $('me-corr-' + ax); if (s) s.addEventListener('change', function () { anaView[ax] = this.value; store.set('corr' + ax.toUpperCase(), this.value); render(); });
      });
      fillAddrs(recent);
    }

    // ----- 振り返り（車両ごとに A4 1枚の振り返りシート） -----
    function renderEdu(list) {
      var rows = entityRows('device', list).sort(function (a, b) { return a.name.localeCompare(b.name, 'ja'); });
      if (view.who && !rows.some(function (r) { return r.id === view.who; })) view.who = null;
      if (!view.who && rows.length) view.who = rows.slice().sort(function (a, b) { return b.n - a.n; })[0].id;
      var html = '<div class="me-pick me-edu-tools"><h2>振り返り</h2><span class="me-sub">車両ごとの安全運転 振り返りシート（A4 1枚）。印刷して乗務員へのアドバイスに使えます</span>' +
        '<label>車両 <select id="me-edu-who">' + rows.map(function (r) {
          return '<option value="' + esc(r.id) + '"' + (r.id === view.who ? ' selected' : '') + '>' + esc(r.name) + '（' + r.n + '件）</option>';
        }).join('') + '</select></label>' +
        (rows.length ? '<button type="button" class="me-btn me-btn-strong" id="me-edu-pdf">印刷 / PDF出力</button>' : '') + '</div>';
      if (!view.who) { $('me-p-edu').innerHTML = html + '<div class="me-box me-empty">データがありません</div>'; return; }

      var me = list.filter(function (e) { return e.dev === view.who; });
      var prev = evs(data.prevEvents).filter(function (e) { return e.dev === view.who; });
      var row = rows.filter(function (r) { return r.id === view.who; })[0];
      var km = row.km, prevKm = data.km.prev.dev[view.who] || 0;
      var fleetRate = data.km.cur.all ? list.length / data.km.cur.all * 100 : null;
      var rate = km > 0 ? me.length / km * 100 : null, prevRate = prevKm > 0 ? prev.length / prevKm * 100 : null;
      var r = range(), prevTo = addDays(r.from, -1), prevFrom = addDays(r.from, -data.days);
      var cc = countBy(me, function (e) { return e.type; }), pc = countBy(prev, function (e) { return e.type; });
      var keys = TYPES.filter(function (t) { return cc[t.key] || pc[t.key]; }).map(function (t) { return t.key; })
        .sort(function (a, b) { return (cc[b] || 0) - (cc[a] || 0) || (pc[b] || 0) - (pc[a] || 0); });
      var maxC = Math.max.apply(null, keys.map(function (k) { return Math.max(cc[k] || 0, pc[k] || 0); }).concat([1]));
      function diff(c, p) {
        var d = c - p; if (!d) return '<span class="me-sub">±0</span>';
        return '<span class="' + (d > 0 ? 'me-up' : 'me-down') + '">' + (d > 0 ? '▲ +' : '▼ ') + d + '</span>';
      }
      var ymdS = function (d) { return ymd(d).replace(/-/g, '/'); };

      var p = '<div class="me-edu-page" id="me-edu-page">';
      // 見出し
      p += '<div class="me-edu-head"><div><h1>安全運転 振り返りシート</h1><span>モービルアイ警報から見た運転の傾向</span></div>' +
        '<table class="me-edu-meta"><tr><th>車両</th><td><b>' + esc(row.name) + '</b></td></tr>' +
        (COMPANY_GROUP ? '<tr><th>会社</th><td>' + esc(COMPANY_GROUP) + '</td></tr>' : '') +
        '<tr><th>対象期間</th><td>' + ymdS(r.from) + '〜' + ymdS(r.to) + '（' + data.days + '日間）</td></tr>' +
        '<tr><th>作成日</th><td>' + ymdS(today()) + '</td></tr></table></div>';
      // 数字
      var ch = changeText(me.length, prev.length), top = keys.length && cc[keys[0]] ? keys[0] : null;
      p += '<div class="me-edu-kpis">' +
        eduKpi('警報の合計', num(me.length) + '件', ch.text, ch.cls) +
        eduKpi('走行100kmあたり', rate == null ? '–' : f2(rate) + '件', fleetRate != null ? '全車両の平均 ' + f2(fleetRate) + '件' : '', rate != null && fleetRate && rate > fleetRate * 1.2 ? 'up' : rate != null && fleetRate && rate < fleetRate * 0.8 ? 'down' : '') +
        eduKpi('走行距離', num(km) + 'km', prevKm ? '前の期間 ' + num(prevKm) + 'km' : '') +
        eduKpi('いちばん多い警報', top ? TYPE[top].label : 'なし', top ? cc[top] + '件（' + Math.round(cc[top] / me.length * 100) + '%）' : '') +
        '</div>';
      // 種類別：今回と前回（左）、時間帯・曜日（右）
      p += '<div class="me-edu-grid"><div class="me-edu-sec"><h2>警報の種類別　今回と前回の比べ</h2>' +
        (keys.length ? '<table class="me-edu-table"><thead><tr><th>警報の種類</th><th class="r">今回</th><th class="r">前回</th><th class="r">増減</th><th class="me-edu-barcol"></th></tr></thead><tbody>' +
          keys.map(function (k) {
            var c = cc[k] || 0, pv = pc[k] || 0;
            return '<tr><td><i class="me-dotc" style="background:' + TYPE[k].color + '"></i>' + esc(TYPE[k].label) + '</td><td class="r"><b>' + c + '</b></td><td class="r">' + pv + '</td><td class="r">' + diff(c, pv) + '</td>' +
              '<td class="me-edu-barcol"><span class="me-edu-bar now" style="width:' + (c / maxC * 100) + '%;background:' + TYPE[k].color + '"></span><span class="me-edu-bar before" style="width:' + (pv / maxC * 100) + '%"></span></td></tr>';
          }).join('') + '<tr class="me-edu-total"><td>合計</td><td class="r"><b>' + me.length + '</b></td><td class="r">' + prev.length + '</td><td class="r">' + diff(me.length, prev.length) + '</td><td class="me-edu-barcol me-sub">色の棒＝今回、灰色＝前回</td></tr></tbody></table>' +
          '<p class="me-sub me-edu-note">前回＝すぐ前の同じ長さの期間（' + ymdS(prevFrom) + '〜' + ymdS(prevTo) + '）' + (prevRate != null && rate != null ? '。100kmあたりは 前回 ' + f2(prevRate) + '件 → 今回 ' + f2(rate) + '件' : '') + '</p>'
          : '<p>この期間・前の期間とも警報はありません。</p>') + '</div>';
      // 時間帯・曜日
      var hc = hourCounts(me), wd = [0, 0, 0, 0, 0, 0, 0];
      me.forEach(function (e) { wd[(new Date(e.t).getDay() + 6) % 7]++; });
      p += '<div>' +
        '<div class="me-edu-sec"><h2>時間帯別</h2>' + vbars(hourLabels(), [{ name: '警報', color: '#25477b', values: hc }], { w: 380, h: 120, maxLabels: 12, fmt: hourFmt }) + eduWhen(hc, me.length) + '</div>' +
        '<div class="me-edu-sec"><h2>曜日別</h2>' + vbars(['月', '火', '水', '木', '金', '土', '日'], [{ name: '警報', color: '#25477b', values: wd }], { w: 380, h: 120, maxLabels: 12, fmt: function (lb) { return lb + '曜日'; } }) + eduWday(wd, me.length) + '</div></div></div>';
      // 場所
      p += '<div class="me-edu-sec"><h2>警報の多い場所</h2><div class="me-edu-two me-edu-mapwrap">' +
        '<div class="me-edu-mapslot" id="me-edu-mapslot"><div id="me-edu-note" class="me-mapnote" hidden></div></div>' +
        '<div id="me-edu-spots" class="me-edu-spots"><p class="me-sub">場所を調べています…</p></div></div></div>';
      // アドバイスポイント
      var focus = keys.filter(function (k) { return cc[k]; }).slice(0, 3);
      p += '<div class="me-edu-sec"><h2>アドバイスポイント</h2>' + (focus.length ? '<div class="me-edu-points">' + focus.map(function (k) {
        var g = EDU[k] || EDU.other, c = cc[k], pv = pc[k] || 0;
        return '<div class="me-edu-point" style="border-color:' + TYPE[k].color + '"><div class="me-edu-ph"><span class="me-tag" style="background:' + TYPE[k].color + '">' + esc(TYPE[k].label) + '</span>' +
          '<b>' + c + '件</b><span class="me-sub">（前回 ' + pv + '件）</span></div><p>' + esc(g.what) + '</p><ul>' +
          g.points.map(function (x) { return '<li>' + esc(x) + '</li>'; }).join('') + '</ul></div>';
      }).join('') + '</div>' : '<p>この期間の警報はありません。この調子で安全運転を続けましょう。</p>') +
        eduExtra(me, hc, rate, fleetRate, km) + '</div>';
      // 確認欄（手書き）
      p += '<div class="me-edu-sign"><div><span>アドバイス日</span><i></i></div><div><span>アドバイザー</span><i></i></div><div><span>乗務員</span><i></i></div></div>' +
        '<div class="me-edu-memo"><span>振り返りメモ（乗務員の気づき・次の目標）</span><i></i></div>';
      p += '</div>';
      $('me-p-edu').innerHTML = html + p;
      $('me-edu-who').addEventListener('change', function () { view.who = this.value; render(); });
      $('me-edu-pdf').addEventListener('click', function () { printPanel('edu'); });
      attachEduMap(me);
    }
    function eduKpi(label, value, sub, cls) {
      return '<div class="me-edu-kpi"><span>' + esc(label) + '</span><strong>' + esc(value) + '</strong>' + (sub ? '<small class="' + (cls === 'up' ? 'me-up' : cls === 'down' ? 'me-down' : '') + '">' + esc(sub) + '</small>' : '') + '</div>';
    }
    function eduWhen(hc, total) {
      if (!total) return '';
      var best = 0, bi = 0; for (var h = 0; h < 24; h++) { var s = hc[h] + hc[(h + 1) % 24]; if (s > best) { best = s; bi = h; } }
      return '<p class="me-edu-cap">多い時間帯：<b>' + bi + '時〜' + ((bi + 2) % 24) + '時</b>（' + best + '件・' + Math.round(best / total * 100) + '%）</p>';
    }
    function eduWday(wd, total) {
      if (!total) return '';
      var names = ['月', '火', '水', '木', '金', '土', '日'], bi = 0; wd.forEach(function (n, i) { if (n > wd[bi]) bi = i; });
      return '<p class="me-edu-cap">多い曜日：<b>' + names[bi] + '曜日</b>（' + wd[bi] + '件）</p>';
    }
    function eduExtra(me, hc, rate, fleetRate, km) {
      var items = [];
      var night = 0; hc.forEach(function (n, h) { if (h >= 22 || h < 5) night += n; });
      if (me.length >= 5 && night / me.length >= 0.3) items.push('夜間・早朝（22時〜5時）の警報が多くなっています。休憩のとり方や眠気がないかを確認しましょう。');
      if (rate != null && fleetRate && km >= 50 && rate >= fleetRate * 1.5) items.push('走行100kmあたりの警報が、全車両の平均の ' + f1(rate / fleetRate) + '倍です。警報の場面を一緒に振り返りましょう。');
      if (rate != null && fleetRate && km >= 50 && rate <= fleetRate * 0.7 && me.length) items.push('走行100kmあたりの警報は、全車両の平均より少なく良好です。この調子を続けましょう。');
      return items.length ? '<ul class="me-edu-extra">' + items.map(function (x) { return '<li>' + esc(x) + '</li>'; }).join('') + '</ul>' : '';
    }
    // 振り返りの地図（警報の多い場所）
    var eduObj = null, eduEl = null, eduLayer = null, eduGen = 0;
    function eduNote(t) { var n = $('me-edu-note'); if (n) { n.textContent = t || ''; n.hidden = !t; } }
    function attachEduMap(me) {
      var slot = $('me-edu-mapslot'); if (!slot) return;
      if (!window.L) { eduNote('地図を読み込めませんでした（インターネットの接続を確認してください）'); eduSpots([]); return; }
      if (!eduEl) {
        eduEl = document.createElement('div'); eduEl.id = 'me-edu-map'; slot.appendChild(eduEl);
        eduObj = L.map(eduEl, { zoomControl: true }).setView([36.5, 138], 5);
        L.tileLayer('https://tile.openstreetmap.org/{z}/{x}/{y}.png', { maxZoom: 19, attribution: '&copy; OpenStreetMap contributors' }).addTo(eduObj);
        eduLayer = L.layerGroup().addTo(eduObj);
      } else slot.appendChild(eduEl);
      var target = me.slice(0, 1000), gen = ++eduGen;
      setTimeout(function () { eduObj.invalidateSize(); drawEdu(target); }, 0);
      var need = target.filter(function (e) { return !(e.id in posCache); });
      if (!need.length) return;
      eduNote('警報の場所を調べています…（' + num(need.length) + '件）');
      multiChunk(api, need.map(posCall), 50).then(function (res) {
        need.forEach(function (e, i) { posCache[e.id] = nearestPos(e, res[i]); });
        if (gen !== eduGen) return;
        eduNote(''); drawEdu(target);
      }).catch(function () { if (gen === eduGen) eduNote('警報の場所を調べられませんでした'); });
    }
    function drawEdu(list) {
      if (!eduObj) return;
      eduLayer.clearLayers();
      var spots = hotSpots(list), maxN = spots.length ? spots[0].n : 1;
      spots.forEach(function (s, i) {
        var top = Object.keys(s.c).sort(function (a, b) { return s.c[b] - s.c[a]; })[0];
        var m = L.circleMarker([s.lat, s.lng], { radius: 4 + 11 * Math.sqrt(s.n / maxN), color: '#fff', weight: 1.5, fillColor: TYPE[top].color, fillOpacity: 0.85 });
        m.bindTooltip(s.n + '件（最多：' + TYPE[top].label + '）');
        m.addTo(eduLayer);
        if (i < 3) L.marker([s.lat, s.lng], { icon: L.divIcon({ className: 'me-edu-pin', html: '<span>' + (i + 1) + '</span>', iconSize: [22, 22], iconAnchor: [11, 26] }) }).addTo(eduLayer);
      });
      if (spots.length) eduObj.fitBounds(spots.map(function (s) { return [s.lat, s.lng]; }), { padding: [24, 24], maxZoom: 15 });
      eduSpots(spots.slice(0, 3));
    }
    function eduSpots(top) {
      var box = $('me-edu-spots'); if (!box) return;
      if (!top.length) { box.innerHTML = '<p class="me-sub">場所が分かる警報はありません</p>'; return; }
      function draw() {
        box.innerHTML = '<ol>' + top.map(function (s) {
          var keys = Object.keys(s.c).sort(function (a, b) { return s.c[b] - s.c[a]; });
          return '<li><b>' + s.n + '件</b>　' + (s.addr ? esc(s.addr) : '<span class="me-sub">住所を調べています…</span>') + '<br>' +
            keys.slice(0, 3).map(function (k) { return '<span class="me-tag" style="background:' + TYPE[k].color + '">' + esc(TYPE[k].label) + ' ' + s.c[k] + '</span>'; }).join(' ') + '</li>';
        }).join('') + '</ol><p class="me-sub">地図の番号は、警報の多い順です。同じ場所で繰り返し警報が出ていないか、道路の状況と合わせて確認しましょう。</p>';
      }
      draw();
      var need = top.filter(function (s) { return !s.addr; });
      if (!need.length) return;
      multiCall(api, [['GetAddresses', { coordinates: need.map(function (s) { return { x: s.lng, y: s.lat }; }) }]]).then(function (res) {
        need.forEach(function (s, j) { var a = res && res[0] && res[0][j]; s.addr = spotAddr[s.key] = ((a && a.formattedAddress) || '').replace(/^日本、\s*/, '') || (s.lat.toFixed(5) + ', ' + s.lng.toFixed(5)); });
        if ($('me-edu-spots') === box) draw();
      }).catch(function () { /* 住所なしでも表示は続ける */ });
    }

    // ----- 車両分析の部品 -----
    var anaView = { trend: store.get('anaTrend') || 'day', corrMode: store.get('corrMode') || 'count', x: store.get('corrX') || 'brake', y: store.get('corrY') || 'me' };
    // 直近の警報の住所：位置 → 住所の順に調べる（地図は動かさない）
    function fillAddrs(rows) {
      rows.forEach(function (e) { evById[e.id] = e; });
      var need = rows.filter(function (e) { return !(e.id in posCache); });
      var p = need.length ? multiChunk(api, need.map(posCall), 50).then(function (res) { need.forEach(function (e, i) { posCache[e.id] = nearestPos(e, res[i]); }); }) : Promise.resolve();
      p.then(function () { refreshAddrCells(); loadAddresses(rows, mapGen); }).catch(function () { /* 住所なしでも表示は続ける */ });
    }
    // 推移のまとめ方：日次・週次（月曜始まり）・月次
    function trendBuckets(mode) {
      var from = data.from, last = addDays(data.end, -1), labels = [], starts = [];
      if (mode === 'week') {
        var w = addDays(from, -((from.getDay() + 6) % 7));
        for (; w <= last; w = addDays(w, 7)) { starts.push(w); labels.push(md(w) + '〜'); }
        return { labels: labels, index: function (t) { var d = new Date(t); return Math.floor((new Date(d.getFullYear(), d.getMonth(), d.getDate()) - starts[0]) / (7 * 86400000)); },
          fmt: function (lb, i) { return md(starts[i]) + '〜' + md(addDays(starts[i], 6)) + 'の週'; } };
      }
      if (mode === 'month') {
        for (var m = new Date(from.getFullYear(), from.getMonth(), 1); m <= last; m = new Date(m.getFullYear(), m.getMonth() + 1, 1)) { starts.push(m); labels.push(m.getFullYear() + '/' + (m.getMonth() + 1)); }
        return { labels: labels, index: function (t) { var d = new Date(t); return (d.getFullYear() - starts[0].getFullYear()) * 12 + d.getMonth() - starts[0].getMonth(); },
          fmt: function (lb) { return lb.replace('/', '年') + '月'; } };
      }
      return { labels: dayLabels().map(md), index: function (t) { var d = new Date(t); return Math.round((new Date(d.getFullYear(), d.getMonth(), d.getDate()) - from) / 86400000); }, fmt: dayFmt };
    }
    // 警報内訳のドーナツ（右に件数と割合）
    function donut(rows, total) {
      var R = 70, r = 44, cx = 90, cy = 90, a0 = -Math.PI / 2, s = '<svg class="me-donut" viewBox="0 0 180 180" role="img">';
      rows.forEach(function (x) {
        var a1 = a0 + 2 * Math.PI * x.v / total;
        if (x.v === total) s += '<circle cx="' + cx + '" cy="' + cy + '" r="' + ((R + r) / 2) + '" fill="none" stroke="' + x.color + '" stroke-width="' + (R - r) + '"><title>' + esc(x.label) + '：' + x.v + '件</title></circle>';
        else {
          var big = a1 - a0 > Math.PI ? 1 : 0, p = function (rad, a) { return (cx + rad * Math.cos(a)).toFixed(2) + ' ' + (cy + rad * Math.sin(a)).toFixed(2); };
          s += '<path d="M' + p(R, a0) + ' A' + R + ' ' + R + ' 0 ' + big + ' 1 ' + p(R, a1) + ' L' + p(r, a1) + ' A' + r + ' ' + r + ' 0 ' + big + ' 0 ' + p(r, a0) + 'Z" fill="' + x.color + '" stroke="#fff" stroke-width="1.5"><title>' + esc(x.label) + '：' + x.v + '件</title></path>';
        }
        a0 = a1;
      });
      s += '<text x="90" y="88" text-anchor="middle" font-size="22" font-weight="700" fill="#25477b">' + num(total) + '</text><text x="90" y="106" text-anchor="middle" font-size="11" fill="#667085">件</text></svg>';
      return '<div class="me-donutwrap">' + s + '<table class="me-donutlegend">' + rows.map(function (x) {
        return '<tr><td><i style="background:' + x.color + '"></i>' + esc(x.label) + '</td><td class="r">' + num(x.v) + '件</td><td class="r me-sub">' + Math.round(x.v / total * 100) + '%</td></tr>';
      }).join('') + '</table></div>';
    }
    // 相関分析：車両ごとに、X軸とY軸の値を点で表す（例：急減速が多い車両ほどモービルアイの警報も多いか）
    function corrOptions(list) {
      return [['me', 'モービルアイ警報（合計）']].concat(presentKeys(list).map(function (k) { return [k, TYPE[k].label]; }),
        [['accel', '急加速（Geotab）'], ['brake', '急減速（Geotab）']]);
    }
    function corrHtml(list) {
      var opts = corrOptions(list), ok = {}; opts.forEach(function (o) { ok[o[0]] = o[1]; });
      if (!ok[anaView.x]) anaView.x = 'brake';
      if (!ok[anaView.y]) anaView.y = 'me';
      var per = anaView.corrMode === 'per100';
      var hc = {}; data.harsh.forEach(function (h) { var c = hc[h.dev] || (hc[h.dev] = { accel: 0, brake: 0 }); c[h.kind]++; });
      function val(row, m) { var v = m === 'me' ? row.n : m === 'accel' || m === 'brake' ? ((hc[row.id] || {})[m] || 0) : (row.c[m] || 0); return per ? v / row.km * 100 : v; }
      var rows = entityRows('device', list).filter(function (x) { return !per || x.km > 0; });
      var pts = rows.map(function (x) { return { id: x.id, name: x.name, x: val(x, anaView.x), y: val(x, anaView.y) }; });
      var sel = function (ax) {
        return '<select id="me-corr-' + ax + '">' + opts.map(function (o) { return '<option value="' + o[0] + '"' + (anaView[ax] === o[0] ? ' selected' : '') + '>' + esc(o[1]) + '</option>'; }).join('') + '</select>';
      };
      var html = '<div class="me-box me-corr"><div class="me-boxhead"><h2>相関分析<small>車両ごとに比べて、2つの値に関係があるかを見ます</small></h2>' +
        '<span class="me-seg" id="me-corr-mode"><button type="button" data-mode="count" class="' + (per ? '' : 'on') + '">実数</button><button type="button" data-mode="per100" class="' + (per ? 'on' : '') + '">100km平均</button></span></div>' +
        '<div class="me-corr-axes"><label>X軸（横） ' + sel('x') + '</label><label>Y軸（縦） ' + sel('y') + '</label></div>';
      if (!data.harshRules.length && (anaView.x === 'accel' || anaView.x === 'brake' || anaView.y === 'accel' || anaView.y === 'brake'))
        html += '<p class="me-sub">MyGeotab に急加速・急減速のルールが見つからないため、0件として表示しています。</p>';
      var r = pearson(pts);
      html += '<div class="me-corr-body">' + scatter(pts, ok[anaView.x] + (per ? '（100kmあたり）' : '（件）'), ok[anaView.y] + (per ? '（100kmあたり）' : '（件）'), per) +
        '<div class="me-corr-r">' + (r == null
          ? '<b>相関係数 –</b><p class="me-sub">比べるには、値に差がある車両が3台以上必要です（今は' + pts.length + '台）。</p>'
          : '<b>相関係数 r = ' + r.toFixed(2) + '</b><p>' + esc(corrWord(r)) + '</p><p class="me-sub">対象 ' + pts.length + '台。r は −1〜1 の値で、1 に近いほど「X が多い車両ほど Y も多い」、−1 に近いほど「X が多い車両ほど Y は少ない」関係です。</p>') +
        '</div></div></div>';
      return html;
    }
    function pearson(pts) {
      var n = pts.length; if (n < 3) return null;
      var mx = 0, my = 0; pts.forEach(function (p) { mx += p.x; my += p.y; }); mx /= n; my /= n;
      var sxy = 0, sxx = 0, syy = 0; pts.forEach(function (p) { sxy += (p.x - mx) * (p.y - my); sxx += (p.x - mx) * (p.x - mx); syy += (p.y - my) * (p.y - my); });
      return sxx && syy ? sxy / Math.sqrt(sxx * syy) : null;
    }
    function corrWord(r) {
      var a = Math.abs(r), w = a >= 0.7 ? '強い' : a >= 0.4 ? '中程度の' : a >= 0.2 ? '弱い' : '';
      if (!w) return 'ほとんど相関はありません。';
      return w + (r > 0 ? '正の相関があります（X が多い車両ほど Y も多い傾向）。' : '負の相関があります（X が多い車両ほど Y は少ない傾向）。');
    }
    function scatter(pts, xl, yl, per) {
      var W = 560, H = 320, ml = 48, mr = 16, mt = 12, mb = 42;
      // 目盛り：4区切りで、きりのよい数（1・2・5 の倍数）にする
      function axis(m) {
        if (m <= 0) return { top: per ? 1 : 4, step: per ? 0.25 : 1 };
        var raw = m / 4, p = Math.pow(10, Math.floor(Math.log10(raw))), f = raw / p;
        var step = (f <= 1 ? 1 : f <= 2 ? 2 : f <= 5 ? 5 : 10) * p;
        if (!per && step < 1) step = 1;
        return { top: Math.ceil(m / step) * step, step: step };
      }
      var ax = axis(Math.max.apply(null, pts.map(function (p) { return p.x; }).concat([0]))), ay = axis(Math.max.apply(null, pts.map(function (p) { return p.y; }).concat([0])));
      var xm = ax.top, ym = ay.top;
      var X = function (v) { return ml + (W - ml - mr) * v / xm; }, Y = function (v) { return H - mb - (H - mt - mb) * v / ym; };
      var fmt = function (v) { return per ? (Math.round(v * 100) / 100).toString() : num(v); };
      var s = '<svg class="me-svg me-scatter" viewBox="0 0 ' + W + ' ' + H + '" role="img">';
      for (var gy = 0; gy <= ym + 1e-9; gy += ay.step) {
        s += '<line x1="' + ml + '" x2="' + (W - mr) + '" y1="' + Y(gy) + '" y2="' + Y(gy) + '" stroke="#e5e7eb"/><text x="' + (ml - 6) + '" y="' + (Y(gy) + 4) + '" font-size="11" text-anchor="end" fill="#6b7280">' + fmt(gy) + '</text>';
      }
      for (var gx = 0; gx <= xm + 1e-9; gx += ax.step) {
        s += '<line x1="' + X(gx) + '" x2="' + X(gx) + '" y1="' + mt + '" y2="' + (H - mb) + '" stroke="#f0f2f5"/><text x="' + X(gx) + '" y="' + (H - mb + 15) + '" font-size="11" text-anchor="middle" fill="#6b7280">' + fmt(gx) + '</text>';
      }
      s += '<text x="' + ((ml + W - mr) / 2) + '" y="' + (H - 6) + '" font-size="12" text-anchor="middle" fill="#344054">' + esc(xl) + '</text>' +
        '<text transform="translate(13 ' + ((mt + H - mb) / 2) + ') rotate(-90)" font-size="12" text-anchor="middle" fill="#344054">' + esc(yl) + '</text>';
      // 回帰直線（3台以上の時）
      if (pts.length >= 3) {
        var n = pts.length, mx = 0, my = 0; pts.forEach(function (p) { mx += p.x; my += p.y; }); mx /= n; my /= n;
        var sxy = 0, sxx = 0; pts.forEach(function (p) { sxy += (p.x - mx) * (p.y - my); sxx += (p.x - mx) * (p.x - mx); });
        if (sxx) {
          var b = sxy / sxx, a = my - b * mx, x1 = 0, x2 = xm, y1 = a, y2 = a + b * xm;
          // グラフの枠に収める
          if (y1 < 0) { x1 = -a / b; y1 = 0; } if (y1 > ym) { x1 = (ym - a) / b; y1 = ym; }
          if (y2 < 0) { x2 = -a / b; y2 = 0; } if (y2 > ym) { x2 = (ym - a) / b; y2 = ym; }
          s += '<line x1="' + X(x1) + '" y1="' + Y(y1) + '" x2="' + X(x2) + '" y2="' + Y(y2) + '" stroke="#98a2b3" stroke-width="1.5" stroke-dasharray="5 4"/>';
        }
      }
      pts.slice().sort(function (p) { return p.id === view.who ? 1 : -1; }).forEach(function (p) {
        var me = p.id === view.who;
        s += '<circle cx="' + X(p.x) + '" cy="' + Y(p.y) + '" r="' + (me ? 8 : 6) + '" fill="' + (me ? '#c62828' : '#25477b') + '" fill-opacity="' + (me ? 1 : 0.7) + '" stroke="#fff" stroke-width="2"><title>' + esc(p.name) + '\nX：' + fmt(p.x) + '　Y：' + fmt(p.y) + '</title></circle>';
        var right = X(p.x) > W - 140;   // 右端に近い時は、名前を点の左に出す
        if (me) s += '<text x="' + (X(p.x) + (right ? -11 : 11)) + '" y="' + (Y(p.y) - 9) + '" font-size="12" font-weight="700" fill="#c62828" text-anchor="' + (right ? 'end' : 'start') + '">' + esc(p.name) + '</text>';
      });
      return s + '</svg>';
    }
    function whoRows(me, by) {
      var other = by === 'device' ? 'driver' : 'device', c = countBy(me, function (e) { return keyOfEv(other, e); });
      return Object.keys(c).map(function (k) { return { label: nameOf(other, k), v: c[k], color: '#1f3a68' }; }).sort(function (a, b) { return b.v - a.v; }).slice(0, 10);
    }
    function trendHtml(me, prev, row, fleetRate, tr, pk) {
      if (!me.length) return '<p>この期間の警報はありません。</p>';
      var out = [];
      var s = '1日平均 ' + f1(me.length / data.days) + '件。';
      if (tr[0]) s += '最多は ' + tr[0].label + '（' + Math.round(tr[0].v / me.length * 100) + '%）。';
      out.push(s);
      if (prev.length) {
        var cw = changeWords(me.length, prev.length);
        out.push(prev.length < FEW_PREV ? '前の同じ長さの期間と比べて、' + cw + '。'
          : '前の同じ長さの期間（' + num(prev.length) + '件）より ' + cw + '。');
      } else out.push('前の同じ長さの期間は警報がありませんでした。');
      if (row.rate != null && fleetRate) {
        var ratio = row.rate / fleetRate;
        out.push('走行100kmあたり ' + f2(row.rate) + '件で、全体（' + f2(fleetRate) + '件）の ' + f1(ratio) + '倍' + (row.km < 50 ? '（走行が短いため参考）' : '') + '。');
      }
      if (pk) out.push('警報が多い時間帯は ' + pad(pk.h) + ':00台（' + pk.n + '件）。');
      var sh = me.filter(function (e) { return TYPE[e.type].group === 'shield'; }).length;
      if (sh) out.push('シールドプラスの警報は ' + sh + '件（' + Math.round(sh / me.length * 100) + '%）。');
      return out.map(function (x) { return '<p>' + esc(x) + '</p>'; }).join('');
    }
    function adviceHtml(me, row, fleetRate, tr) {
      if (!me.length) return '<p>特にありません。この調子で安全運転を続けましょう。</p>';
      var items = [];
      tr.slice(0, 3).forEach(function (r) { if (r.v >= 3 || r.v / me.length >= 0.3) items.push(ADVICE[r.key]); });
      if (!items.length && tr[0]) items.push(ADVICE[tr[0].key]);
      var hc = hourCounts(me), night = 0; hc.forEach(function (n, h) { if (h >= 22 || h < 5) night += n; });
      if (me.length >= 5 && night / me.length >= 0.3) items.push('夜間・早朝（22時〜5時）の警報が多い：休憩のとり方や眠気の有無を確認');
      if (row.rate != null && fleetRate && row.km >= 50 && row.rate >= fleetRate * 1.5) items.push('100kmあたりの警報が全体平均の1.5倍以上：映像や記録を一緒に振り返り、重点的に指導');
      return '<ul>' + items.map(function (x) { return '<li>' + esc(x) + '</li>'; }).join('') + '</ul>';
    }

    function renderRules() {
      var byType = {};
      data.rules.forEach(function (r) { (byType[r.type] = byType[r.type] || []).push(r.name); });
      var skipped = data.allRules.filter(function (r) { return ME_RULE.test(r.name || '') && !typeOfRule(r); }).map(function (r) { return r.name; });
      $('me-rules-body').innerHTML = '<table>' + TYPES.filter(function (t) { return byType[t.key]; }).map(function (t) {
        return '<tr><td><span class="me-tag" style="background:' + t.color + '">' + esc(t.label) + '</span></td><td>' + byType[t.key].map(esc).join('、') + '</td></tr>';
      }).join('') + (skipped.length ? '<tr><td class="me-sub">集計しない</td><td class="me-sub">' + skipped.map(esc).join('、') + '（機器の状態）</td></tr>' : '') + '</table>' +
        '<p class="me-sub">バージョン ' + VERSION + '</p>';
    }

    // ----- 画面の操作 -----
    var bound = false;
    function bindUi() {
      if (bound) return; bound = true;
      var days = store.get('days'); if (!days) days = days === 0 ? 1 : 7;   // 以前の「今日」は 0 で保存していた
      $('me-to').value = ymd(today()); $('me-from').value = ymd(presetFrom(days));
      if (COMPANY_GROUP) { $('me-company').textContent = COMPANY_GROUP; $('me-company').hidden = false; }
      markPresets();
      Array.prototype.forEach.call(document.querySelectorAll('.me-chip[data-days]'), function (b) {
        b.addEventListener('click', function () { setPreset(+b.dataset.days); });
      });
      ['me-from', 'me-to'].forEach(function (id) { $(id).addEventListener('change', function () { markPresets(); load(); }); });
      $('me-reload').addEventListener('click', load);
      $('me-type-chips').addEventListener('click', function (ev) {
        var b = ev.target.closest('[data-type]'); if (!b) return;
        var k = b.dataset.type, i = view.types.indexOf(k);
        if (i >= 0) view.types.splice(i, 1); else view.types.push(k);
        if (data && view.types.length >= usedTypes().length) view.types = [];
        store.set('types', view.types); view.shown = LIST_PAGE; render();
      });
      $('me-type-all').addEventListener('click', function () { view.types = []; store.set('types', []); render(); });
      Array.prototype.forEach.call(document.querySelectorAll('.me-tab'), function (b) {
        b.addEventListener('click', function () { view.tab = b.dataset.tab; store.set('tab', view.tab); render(); });
      });
      $('me-p-list').addEventListener('click', function (ev) {
        var tr = ev.target.closest('tr[data-ev]'); if (tr) selectEvent(tr.dataset.ev, true);
      });
    }

    return {
      initialize: function (freshApi, freshState, callback) { api = freshApi; state = freshState; bindUi(); callback(); },
      focus: function (freshApi, freshState) { api = freshApi; state = freshState; load(); },
      blur: function () { clearInterval(liveTimer); }
    };
  }

  geotab.addin.mobileyeReport = function () { return createApp(); };

  // ===== デモ（MyGeotab の外で開いた時、または ?demo=1） =====================
  function makeDemoApi() {
    var seed = 7; function rnd() { seed = (seed * 9301 + 49297) % 233280; return seed / 233280; }
    var rules = [
      { id: 'r-fcw', name: 'ME追突警報' }, { id: 'r-ufcw', name: 'ME低速時追突警報' }, { id: 'r-hmw', name: 'ME車間警報' },
      { id: 'r-ldwl', name: 'ME車線逸脱警報-左' }, { id: 'r-ldwr', name: 'ME車線逸脱警報-右' }, { id: 'r-pcw', name: 'ME歩行者警報' },
      { id: 'r-tamper', name: 'MEタンパーアラート' },
      { id: 'r-spl', name: 'MEシールドプラス PCW L_REAR BACK' }, { id: 'r-spr', name: 'MEシールドプラス PCW R_REAR BACK' },
      { id: 'r-sdl', name: 'MEシールドプラス PDZ L_REAR BACK' }, { id: 'r-sdr', name: 'MEシールドプラス PDZ R_REAR BACK' },
      { id: 'RuleHarshBrakingId', name: '急ブレーキ' }, { id: 'RuleJackrabbitStartsId', name: '急発進' }
    ];
    var rate = { 'r-fcw': 0.8, 'r-ufcw': 0.4, 'r-hmw': 2.5, 'r-ldwl': 1.2, 'r-ldwr': 3.0, 'r-pcw': 0.3, 'r-spl': 1.0, 'r-spr': 0.3, 'r-sdl': 1.5, 'r-sdr': 0.5,
      RuleHarshBrakingId: 0.5, RuleJackrabbitStartsId: 0.3 };
    var people = [['古田', '和宏'], ['中村', '孝志'], ['谷', '良秀'], ['幅下', '好政'], ['佐藤', '誠'], ['鈴木', '健'], ['高橋', '翔'], ['伊藤', '大輔']];
    var devs = ['名古屋101い8840', '名古屋102あ1161', '宮城200か3102', '宮城200か3208', '宮城200か3315', '宮城200か3401', '宮城200か3512', '宮城200か3620'];
    var trips = [], ex = {}, t0 = addDays(today(), -200);
    for (var d = 0; d <= 200; d++) {
      var day = addDays(t0, d); if (day.getDay() === 0) continue;
      devs.forEach(function (name, i) {
        if (rnd() < 0.1) return;
        var km = 120 + rnd() * 120, drv = i === 4 && rnd() < 0.5 ? null : 'u' + i, mult = 0.6 + i * 0.15;
        var st = new Date(day.getFullYear(), day.getMonth(), day.getDate(), 6 + Math.floor(rnd() * 3));
        var en = new Date(st.getTime() + (8 + rnd() * 4) * 3600000);
        trips.push({ device: { id: 'd' + i }, driver: drv ? { id: drv } : 'UnknownDriverId', start: st.toISOString(), stop: en.toISOString(), distance: km });
        Object.keys(rate).forEach(function (rid) {
          var lambda = rate[rid] * mult * km / 100 * (i === 0 && /r-ldwr|r-spl/.test(rid) ? 2.5 : 1), n = 0, L = Math.exp(-lambda), p = 1;
          do { n++; p *= rnd(); } while (p > L); n--;
          for (var k = 0; k < n; k++) {
            var h = rnd() < 0.15 ? 4 + Math.floor(rnd() * 2) : 6 + Math.floor(rnd() * 13);
            var at = new Date(day.getFullYear(), day.getMonth(), day.getDate(), h, Math.floor(rnd() * 60), Math.floor(rnd() * 60));
            if (at.getTime() > Date.now()) continue;   // まだ来ていない時刻の警報は作らない
            (ex[rid] = ex[rid] || []).push({ id: rid + '-' + d + '-' + i + '-' + k, rule: { id: rid }, device: { id: 'd' + i },
              driver: drv ? { id: drv } : 'UnknownDriverId', activeFrom: at.toISOString(), activeTo: new Date(at.getTime() + 1000 + rnd() * 4000).toISOString() });
          }
        });
      });
    }
    function inRange(list, s, key) {
      var f = s.fromDate ? new Date(s.fromDate).getTime() : -Infinity, t = s.toDate ? new Date(s.toDate).getTime() : Infinity;
      return list.filter(function (x) { var v = new Date(x[key]).getTime(); return v >= f && v < t; });
    }
    function get(p) {
      var s = p.search || {};
      if (p.coordinates) return p.coordinates.map(function (c, i) { return { formattedAddress: '日本、〒980-00' + (10 + i % 80) + ' 宮城県仙台市青葉区 ' + (1 + i % 9) + '丁目' }; });
      if (p.typeName === 'Rule') return rules;
      // デモ：ミヤコーバス（下に「仙台営業所」）に宮城ナンバーの6台、ほかは別の会社
      if (p.typeName === 'Group') return [
        { id: 'GroupCompanyId', name: '', children: [{ id: 'g-miyako' }, { id: 'g-other' }] },
        { id: 'g-miyako', name: 'ミヤコーバス', children: [{ id: 'g-sendai' }] },
        { id: 'g-sendai', name: '仙台営業所', children: [] },
        { id: 'g-other', name: '名古屋観光', children: [] }];
      if (p.typeName === 'Device') {
        var gs = ((s.groups || []).map(function (g) { return g.id; }));
        return devs.map(function (n, i) { return { id: 'd' + i, name: n, groups: [{ id: i < 2 ? 'g-other' : i % 2 ? 'g-sendai' : 'g-miyako' }] }; })
          .filter(function (d) { return !gs.length || gs.indexOf(d.groups[0].id) >= 0; });
      }
      if (p.typeName === 'User') return people.map(function (x, i) { return { id: 'u' + i, firstName: x[0], lastName: x[1], name: 'demo' + i }; });
      if (p.typeName === 'Trip') return inRange(trips, s, 'start');
      if (p.typeName === 'ExceptionEvent') return inRange(ex[s.ruleSearch.id] || [], s, 'activeFrom');
      if (p.typeName === 'LogRecord') return [{ latitude: 35.09 + rnd() * 0.1, longitude: 136.85 + rnd() * 0.1, dateTime: s.fromDate }];
      return [];
    }
    return {
      call: function (m, p, ok) { setTimeout(function () { ok(get(p)); }, 50); },
      multiCall: function (calls, ok) { setTimeout(function () { ok(calls.map(function (c) { return get(c[1]); })); }, 150); }
    };
  }

  var isDemo = location.protocol === 'file:' || /[?&]demo=1\b/.test(location.search);
  if (isDemo) {
    document.addEventListener('DOMContentLoaded', function () {
      $('me-demo').hidden = false;
      var app = geotab.addin.mobileyeReport(), demoApi = makeDemoApi(), demoState = { getGroupFilter: function () { return []; } };
      app.initialize(demoApi, demoState, function () { app.focus(demoApi, demoState); });
    });
  }
})();
