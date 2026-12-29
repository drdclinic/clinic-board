/* 재고관리 화면 */
(function () {
  "use strict";
  var DB = InvDB.db, INC = InvDB.INC, DEL = InvDB.DEL;

  // ---------------- 기본 설정 ----------------
  var TEAMS = { n: "간호", s: "피부" };
  var CATS = ["보톡스", "필러", "리프팅", "스킨부스터", "콜라겐볼륨", "약품", "소모품", "화장품"];
  var PREFIX = { "보톡스": "B", "필러": "F", "리프팅": "L", "스킨부스터": "S", "콜라겐볼륨": "V", "약품": "D", "소모품": "M", "화장품": "C" };
  var SALES = ["보톡스", "필러", "리프팅", "스킨부스터", "콜라겐볼륨", "윤곽/V라인", "색소", "바디/체형", "여드름/모공", "관리/수액", "제모", "기타"];
  var TYPES = { "in": "입고", out: "사용", ret: "반품", brw: "차용", adj: "조정", open: "기초재고" };
  var TARGET_MONTHS = 2;    // 적정재고 = 월평균 사용량 × 2 (기존 시트의 '추천 재고량'과 같은 기준)
  var AVG_MONTHS = 6;       // 최근 6개월(이번 달 제외) 평균
  var EXP_DAYS = 60;        // 유효기간 임박 기준
  var XLSX_URL = window.XLSX_URL || "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js";

  // ---------------- 상태 ----------------
  var S = {
    user: null, items: {}, seq: {}, stock: {}, sums: {}, sales: {}, pending: [], expiring: [], monthTx: [],
    loaded: { items: false, stock: false },
    team: load("team", "all"), tab: "stock",
    f: { q: "", cat: "", st: "", inactive: false },
    txMonth: thisMonth(), txF: { type: "", q: "" },
    repYear: new Date().getFullYear(), repMonth: thisMonth(), repTeam: "all",
    itemF: { q: "", cat: "", inactive: false },
    count: null
  };
  var unsubs = [], txUnsub = null;

  // ---------------- 작은 도구들 ----------------
  function $(s, el) { return (el || document).querySelector(s); }
  function $$(s, el) { return Array.prototype.slice.call((el || document).querySelectorAll(s)); }
  function esc(v) { return String(v === null || v === undefined ? "" : v).replace(/[&<>"']/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]; }); }
  function pad(n) { return (n < 10 ? "0" : "") + n; }
  function today() { var d = new Date(); return d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate()); }
  function thisMonth() { return today().slice(0, 7); }
  function addMonths(ym, k) { var y = +ym.slice(0, 4), m = +ym.slice(5, 7) - 1 + k; y += Math.floor(m / 12); m = ((m % 12) + 12) % 12; return y + "-" + pad(m + 1); }
  function addDays(d, k) { var x = new Date(d + "T00:00:00"); x.setDate(x.getDate() + k); return x.getFullYear() + "-" + pad(x.getMonth() + 1) + "-" + pad(x.getDate()); }
  function dayDiff(a, b) { return Math.round((new Date(b + "T00:00:00") - new Date(a + "T00:00:00")) / 86400000); }
  function fmt(n, d) { if (n === null || n === undefined || isNaN(n)) return "-"; var r = Math.pow(10, d || 0); return (Math.round(n * r) / r).toLocaleString("ko-KR"); }
  function won(n) { return n === null || n === undefined || isNaN(n) ? "-" : Math.round(n).toLocaleString("ko-KR") + "원"; }
  function num(v) { if (typeof v === "number") return v; var s = String(v || "").replace(/[,\s원]/g, ""); if (s === "" || s === "-") return null; var n = Number(s); return isFinite(n) ? n : null; }
  function load(k, d) { try { var v = localStorage.getItem("inv-" + k); return v === null ? d : JSON.parse(v); } catch (e) { return d; } }
  function store(k, v) { try { localStorage.setItem("inv-" + k, JSON.stringify(v)); } catch (e) { } }
  function ymLabel(ym) { return ym.slice(0, 4) + "년 " + (+ym.slice(5, 7)) + "월"; }
  function md(d) { return d ? (+d.slice(5, 7)) + "/" + (+d.slice(8, 10)) : ""; }
  function canEdit() { return S.user && S.user.canEdit; }
  function myName() { return load("name", ""); }

  function toast(msg, bad) {
    var t = $("#toast"); t.textContent = msg; t.className = "toast show" + (bad ? " bad" : "");
    clearTimeout(toast.t); toast.t = setTimeout(function () { t.className = "toast"; }, bad ? 6000 : 2600);
  }
  function fail(e) {
    var c = e && e.code || "";
    console.error(e);
    if (c.indexOf("permission") >= 0) toast("저장 권한이 없습니다. 보기 전용 계정이거나 Firebase 보안 규칙에 재고관리(inv) 허용이 필요합니다. 설정 탭 안내를 확인해 주세요.", true);
    else toast("저장하지 못했습니다: " + (e && e.message || e), true);
  }
  function setStatus(s) { $("#status").textContent = s; }

  // ---------------- 품목·재고 계산 ----------------
  function itemList() {
    return Object.keys(S.items).map(function (id) { var it = S.items[id]; it.id = id; return it; });
  }
  function byCode(a, b) { return (a.code || "").localeCompare(b.code || "", "ko", { numeric: true }); }
  function inTeam(it, team) { return team === "all" ? true : !!(it.teams && it.teams[team]); }
  function stockOf(id, team) {
    var s = S.stock[id] || {};
    if (team === "all") return (s.n || 0) + (s.s || 0);
    return s[team] || 0;
  }
  function recentMonths() { var out = [], m = thisMonth(); for (var i = 1; i <= AVG_MONTHS; i++) out.push(addMonths(m, -i)); return out; }
  function sumField(id, team, ym, f) {
    var doc = S.sums[ym]; if (!doc || !doc[id]) return 0;
    if (team === "all") return ((doc[id].n || {})[f] || 0) + ((doc[id].s || {})[f] || 0);
    return (doc[id][team] || {})[f] || 0;
  }
  // 월평균 사용량: 최근 6개월 중 기록이 있는 달만 평균
  function avgUse(id, team) {
    var ms = recentMonths().filter(function (m) { return S.sums[m] && Object.keys(S.sums[m]).length; });
    if (!ms.length) return null;
    var t = 0; ms.forEach(function (m) { t += sumField(id, team, m, "o"); });
    return t / ms.length;
  }
  function manualMin(it, team) {
    var mn = it.min || {};
    if (team === "all") { var a = mn.n, b = mn.s; if ((a === null || a === undefined) && (b === null || b === undefined)) return null; return (a || 0) + (b || 0); }
    return mn[team] === null || mn[team] === undefined ? null : mn[team];
  }
  function pendingQty(id, team) {
    var q = 0; S.pending.forEach(function (t) { if (t.item === id && (team === "all" || t.team === team)) q += t.qty; }); return q;
  }
  function info(it, team) {
    var stock = stockOf(it.id, team), avg = avgUse(it.id, team), mn = manualMin(it, team);
    var target = mn !== null ? mn : avg ? Math.ceil(avg * TARGET_MONTHS) : null;
    var st = "none", label = "기준 없음";
    if (stock <= 0 && (target || avg)) { st = "out"; label = "재고 없음"; }
    else if (target !== null && target > 0) {
      var low = mn !== null ? target / TARGET_MONTHS : avg;
      if (stock < low) { st = "order"; label = "주문 필요"; }
      else if (stock < target) { st = "low"; label = "부족"; }
      else { st = "ok"; label = "충분"; }
    } else if (stock > 0) { st = "ok"; label = "충분"; }
    if (stock <= 0 && !target && !avg) { st = "none"; label = "사용 기록 없음"; }
    return { stock: stock, avg: avg, target: target, st: st, label: label, months: avg ? stock / avg : null, pend: pendingQty(it.id, team) };
  }
  function itemName(t) { var it = t.item && S.items[t.item]; return it ? it.name : (t.iname || "(삭제된 품목)"); }

  // ---------------- 기록 저장 (재고·월합계 함께) ----------------
  function effects(t, sign, acc) {
    if (!t || t.nostock || !t.item) return;
    if (t.type === "in" && t.status !== "done") return;
    var q = +t.qty || 0, id = t.item, team = t.team, ym = (t.date || "").slice(0, 7);
    function st(d) { acc.stock[id + "." + team] = (acc.stock[id + "." + team] || 0) + sign * d; }
    function sm(f, d) { if (!d) return; var m = acc.sum[ym] = acc.sum[ym] || {}; m[id + "." + team + "." + f] = (m[id + "." + team + "." + f] || 0) + sign * d; }
    if (t.type === "in") { st(q); sm("i", q); sm("ia", (t.unit || 0) * q); }
    else if (t.type === "ret") { st(-q); sm("i", -q); sm("ia", -(t.amt ? t.amt / 1.1 : 0)); }
    else if (t.type === "out") { st(-q); sm("o", q); sm("oa", (t.cost || 0) * q); }
    else if (t.type === "brw") { st(q); }
    else if (t.type === "adj") { st(q); sm("a", q); }
    else if (t.type === "open") { st(q); }
  }
  function effectOps(acc) {
    var ops = [], s = {};
    Object.keys(acc.stock).forEach(function (k) { if (Math.abs(acc.stock[k]) > 1e-9) s[k] = INC(acc.stock[k]); });
    if (Object.keys(s).length) ops.push({ op: "merge", path: "inv/stock", data: s });
    Object.keys(acc.sum).forEach(function (ym) {
      var d = {}; Object.keys(acc.sum[ym]).forEach(function (k) { if (Math.abs(acc.sum[ym][k]) > 1e-9) d[k] = INC(acc.sum[ym][k]); });
      if (Object.keys(d).length) ops.push({ op: "merge", path: "inv_sum/" + ym, data: d });
    });
    return ops;
  }
  function cleanTx(t) {
    var o = {};
    Object.keys(t).forEach(function (k) { if (k !== "id" && t[k] !== undefined && t[k] !== "") o[k] = t[k]; });
    o.month = (o.date || "").slice(0, 7);
    o.ts = Date.now();
    return o;
  }
  // old: 기존 기록(수정/삭제 시), neu: 새 기록(삭제면 null)
  function saveTx(old, neu, extraOps) {
    var acc = { stock: {}, sum: {} };
    effects(old, -1, acc); effects(neu, +1, acc);
    var ops = [];
    if (neu) { var id = (old && old.id) || neu.id || DB.newId(); ops.push({ op: "set", path: "inv_tx/" + id, data: cleanTx(neu) }); }
    else if (old) ops.push({ op: "delete", path: "inv_tx/" + old.id });
    return DB.commit(ops.concat(effectOps(acc), extraOps || []));
  }
  function saveMany(list, extraOps) {
    var chunks = [], i;
    for (i = 0; i < list.length; i += 400) chunks.push(list.slice(i, i + 400));
    var p = Promise.resolve();
    chunks.forEach(function (ch, idx) {
      p = p.then(function () {
        var acc = { stock: {}, sum: {} }, ops = [];
        ch.forEach(function (t) { effects(t, 1, acc); ops.push({ op: "set", path: "inv_tx/" + DB.newId(), data: cleanTx(t) }); });
        return DB.commit(ops.concat(effectOps(acc), idx === chunks.length - 1 ? (extraOps || []) : []));
      });
    });
    return p;
  }
  function priceOp(id, unit) { var d = {}; d["it." + id + ".price"] = unit; return { op: "merge", path: "inv/items", data: d }; }

  // ---------------- 데이터 연결 ----------------
  function startData() {
    stopData();
    setStatus("불러오는 중…");
    var err = function (e) { setStatus("데이터를 불러오지 못했습니다" + (e && e.code && e.code.indexOf("permission") >= 0 ? " (권한 없음 — 설정 탭 안내 참고)" : ". 새로고침해 주세요.")); };
    unsubs.push(DB.listenDoc("inv/items", function (d) { S.items = (d && d.it) || {}; S.seq = (d && d.seq) || {}; S.loaded.items = true; ready(); }, err));
    unsubs.push(DB.listenDoc("inv/stock", function (d) { S.stock = d || {}; S.loaded.stock = true; ready(); }, err));
    unsubs.push(DB.listenDoc("inv/sales", function (d) { S.sales = d || {}; render(); }, err));
    var ms = [thisMonth()].concat(recentMonths());
    ms.forEach(function (m) { unsubs.push(DB.listenDoc("inv_sum/" + m, function (d) { S.sums[m] = d || {}; render(); }, err)); });
    unsubs.push(DB.listenQuery("inv_tx", [["status", "==", "ordered"]], function (docs) {
      S.pending = docs.map(function (d) { var t = d.data; t.id = d.id; return t; }).sort(function (a, b) { return (a.odate || "").localeCompare(b.odate || ""); });
      render();
    }, err));
    unsubs.push(DB.listenQuery("inv_tx", [["exp", "<=", addDays(today(), EXP_DAYS)]], function (docs) {
      S.expiring = docs.map(function (d) { var t = d.data; t.id = d.id; return t; })
        .filter(function (t) { return t.type === "in" && t.status === "done" && !t.expDone && t.item; })
        .sort(function (a, b) { return a.exp.localeCompare(b.exp); });
      render();
    }, err));
  }
  function ready() {
    if (S.loaded.items && S.loaded.stock) setStatus(DB.demo ? "체험 모드 · 이 기기에만 저장" : canEdit() ? "실시간 연결됨" : "실시간 연결됨 · 보기 전용");
    render();
  }
  function stopData() {
    unsubs.forEach(function (u) { try { u(); } catch (e) { } }); unsubs = [];
    if (txUnsub) { try { txUnsub(); } catch (e) { } txUnsub = null; }
  }
  function listenMonthTx() {
    if (txUnsub) { try { txUnsub(); } catch (e) { } }
    S.monthTx = null;
    var m = S.txMonth;
    txUnsub = DB.listenQuery("inv_tx", [["month", "==", m]], function (docs) {
      if (m !== S.txMonth) return;
      S.monthTx = docs.map(function (d) { var t = d.data; t.id = d.id; return t; });
      render();
    }, function (e) { fail(e); });
  }
  function ensureSums(months) {
    var need = months.filter(function (m) { return !(m in S.sums); });
    if (!need.length) return Promise.resolve();
    return Promise.all(need.map(function (m) { return DB.getDoc("inv_sum/" + m).then(function (d) { S.sums[m] = d || {}; }); }));
  }

  // ---------------- 화면 그리기 ----------------
  var renderQueued = false;
  function render() {
    if (renderQueued) return; renderQueued = true;
    requestAnimationFrame(function () { renderQueued = false; renderNow(); });
  }
  function renderNow() {
    document.body.classList.toggle("ro", !canEdit());
    var tabOn = ["count", "report", "items", "settings"].indexOf(S.tab) >= 0 ? "more" : S.tab;
    $$(".tab").forEach(function (b) { b.classList.toggle("on", b.dataset.tab === tabOn); });
    $$("#teamsw button").forEach(function (b) { b.classList.toggle("on", b.dataset.team === S.team); });
    var main = $("#main");
    // 입력 중인 칸을 다시 그려도 커서가 유지되도록
    var a = document.activeElement, key = a && main.contains(a) ? a.getAttribute("data-k") : null, sel = null;
    if (key && a.selectionStart !== undefined) { try { sel = [a.selectionStart, a.selectionEnd]; } catch (e) { } }
    var scroll = window.scrollY;
    main.innerHTML = S.fatal ? '<div class="card welcome"><h2>연결할 수 없습니다</h2><p>' + esc(S.fatal) + '</p><p><a class="btn pri" href="?demo=1">체험 모드로 열기</a></p></div>' : VIEWS[S.tab]();
    if (key) { var b = main.querySelector('[data-k="' + key + '"]'); if (b) { b.focus(); if (sel && b.setSelectionRange) try { b.setSelectionRange(sel[0], sel[1]); } catch (e) { } } }
    window.scrollTo(0, scroll);
    var badge = $("#ordbadge"), n = orderCandidates(S.team).length;
    badge.textContent = n; badge.hidden = !n;
  }
  function teamLabel(t) { return t === "all" ? "전체" : TEAMS[t]; }
  function badge(st, label) { return '<span class="badge b-' + st + '">' + esc(label) + "</span>"; }
  function empty(msg) { return '<div class="empty">' + msg + "</div>"; }
  function noData() {
    return '<div class="card welcome"><h2>아직 등록된 품목이 없습니다</h2><p>기존 구글시트 재고관리 파일이 있다면 <b>설정 → 엑셀 가져오기</b>에서 한 번에 옮길 수 있습니다.</p>' +
      (canEdit() ? '<p><button class="btn pri" data-act="goto" data-tab="settings">엑셀 가져오러 가기</button> <button class="btn" data-act="item-new">품목 직접 추가</button></p>' : "") + "</div>";
  }

  var VIEWS = {};

  // ===== 1. 재고 현황 =====
  VIEWS.stock = function () {
    if (!S.loaded.items) return empty("불러오는 중…");
    var list = itemList();
    if (!list.length) return noData();
    var team = S.team, f = S.f, q = f.q.trim().toLowerCase();
    var rows = list.filter(function (it) { return (f.inactive || it.active !== false) && inTeam(it, team); })
      .map(function (it) { return { it: it, x: info(it, team) }; });
    var cnt = { order: 0, low: 0, out: 0 };
    rows.forEach(function (r) { if (r.x.st === "order" || r.x.st === "out") cnt.order++; else if (r.x.st === "low") cnt.low++; });
    var exp = S.expiring.filter(function (t) { return (team === "all" || t.team === team) && stockOf(t.item, t.team) > 0; });
    var pend = S.pending.filter(function (t) { return team === "all" || t.team === team; });
    var value = 0; rows.forEach(function (r) { value += Math.max(r.x.stock, 0) * (r.it.price || 0); });

    var shown = rows.filter(function (r) {
      var it = r.it;
      if (f.cat && it.cat !== f.cat) return false;
      if (f.st === "need" && !(r.x.st === "order" || r.x.st === "out" || r.x.st === "low")) return false;
      if (f.st === "low" && r.x.st !== "low") return false;
      if (f.st === "ok" && r.x.st !== "ok") return false;
      if (q && (it.name + " " + it.code + " " + (it.vendor || "") + " " + (it.spec || "")).toLowerCase().indexOf(q) < 0) return false;
      return true;
    });
    var rank = { out: 0, order: 1, low: 2, ok: 3, none: 4 };
    if (f.st === "need") shown.sort(function (a, b) { return (a.x.months === null ? 99 : a.x.months) - (b.x.months === null ? 99 : b.x.months); });
    else shown.sort(function (a, b) { return CATS.indexOf(a.it.cat) - CATS.indexOf(b.it.cat) || byCode(a.it, b.it); });

    var h = "";
    var need = cnt.order + cnt.low;
    if (need) h += '<div class="banner b-red"><div><b>주문할 것 ' + need + '개</b><span>' + (cnt.order ? "급한 것 " + cnt.order + "개 · " : "") + '2개월분이 안 남은 품목</span></div><span class="grow"></span>' +
      '<button class="btn" data-act="fst" data-v="need">' + (f.st === "need" ? "전체 보기" : "이것만 보기") + '</button><button class="btn pri" data-act="goto" data-tab="order">주문 목록</button></div>';
    if (pend.length) h += '<div class="banner b-blue"><div><b>도착 기다리는 주문 ' + pend.length + '건</b><span>물건이 오면 입고 확인을 눌러 주세요</span></div><span class="grow"></span><button class="btn" data-act="goto" data-tab="tx">확인하기</button></div>';
    if (exp.length) {
      h += '<details class="banner b-amber"><summary><b>유효기간 임박 ' + exp.length + '건</b> <span>' + EXP_DAYS + '일 이내 · 눌러서 보기</span></summary><ul class="explist">' +
        exp.slice(0, 20).map(function (t) {
          var dd = dayDiff(today(), t.exp);
          return '<li><span class="' + (dd < 0 ? "red" : dd <= 30 ? "amber" : "") + '">' + (dd < 0 ? "지남 " + (-dd) + "일" : "D-" + dd) + "</span> " + esc(itemName(t)) +
            ' <span class="sub">' + esc(TEAMS[t.team]) + " · " + esc(t.exp) + (t.lot ? " · 로트 " + esc(t.lot) : "") + "</span>" +
            (canEdit() ? ' <button class="lnk" data-act="exp-done" data-id="' + t.id + '">다 씀</button>' : "") + "</li>";
        }).join("") + "</ul></details>";
    }
    h += '<div class="tools"><input type="search" class="inp grow" data-k="sq" data-bind="f.q" placeholder="🔍 품목 찾기" value="' + esc(f.q) + '"></div>';
    h += '<div class="chips">' + ['<button class="chip' + (!f.cat ? " on" : "") + '" data-act="fcat" data-v="">전체</button>'].concat(CATS.map(function (c) {
      return '<button class="chip' + (f.cat === c ? " on" : "") + '" data-act="fcat" data-v="' + c + '">' + c + "</button>";
    })).join("") + "</div>";
    h += '<div class="list">' + (shown.length ? shown.map(function (r) {
      var it = r.it, x = r.x;
      var teamSplit = team === "all" && it.teams && it.teams.n && it.teams.s ? '<div class="rsub">간호 ' + fmt(stockOf(it.id, "n")) + " · 피부 " + fmt(stockOf(it.id, "s")) + "</div>" : "";
      var warn = x.st === "out" || x.st === "order" || x.st === "low";
      return '<button class="row st-' + x.st + (it.active === false ? " off" : "") + '" data-act="item" data-id="' + it.id + '">' +
        '<div class="rmain"><div class="rname">' + esc(it.name) + "</div>" + (it.spec ? '<div class="rsub">' + esc(it.spec) + "</div>" : "") + "</div>" +
        '<div class="rqty"><b>' + fmt(x.stock) + "</b> " + esc(it.unit || "") + teamSplit + "</div>" +
        '<div class="rst">' + (warn ? badge(x.st, x.st === "low" ? "곧 부족" : x.label) : x.pend ? '<span class="badge b-blue">주문중</span>' : "") + "</div></button>";
    }).join("") : empty("찾는 품목이 없습니다.")) + "</div>";
    return h;
  };

  // ===== 2. 입출고 기록 =====
  VIEWS.tx = function () {
    if (S.monthTx === null || S.monthTx === undefined) { if (!txUnsub) listenMonthTx(); }
    var team = S.team, h = "";
    var pend = S.pending.filter(function (t) { return team === "all" || t.team === team; });
    if (pend.length) {
      h += '<div class="card"><div class="ch"><b>주문 후 아직 안 들어온 것 ' + pend.length + "건</b><span class=sub>물건이 오면 ‘입고 확인’을 눌러 주세요. 그때 재고에 더해집니다.</span></div>" +
        '<div class="tbl"><table><thead><tr><th>주문일</th><th>팀</th><th>품목</th><th class=r>수량</th><th>거래처</th><th>주문자</th><th></th></tr></thead><tbody>' +
        pend.map(function (t) {
          var late = dayDiff(t.odate || t.date, today());
          return "<tr><td>" + md(t.odate || t.date) + (late >= 7 ? ' <span class="badge b-low">' + late + "일째</span>" : "") + "</td><td>" + TEAMS[t.team] + "</td><td>" + esc(itemName(t)) + '</td><td class=r>' + fmt(t.qty) + "</td><td>" + esc(t.vendor || "") + "</td><td>" + esc(t.by || "") + "</td>" +
            '<td class="nowrap">' + (canEdit() ? '<button class="btn sm pri" data-act="recv" data-id="' + t.id + '">입고 확인</button> <button class="btn sm" data-act="tx-edit" data-id="' + t.id + '" data-pend="1">수정</button>' : "") + "</td></tr>";
        }).join("") + "</tbody></table></div></div>";
    }
    h += '<div class="tools"><div class="mnav"><button class="btn" data-act="txm" data-v="-1" aria-label="이전 달">‹</button><b>' + ymLabel(S.txMonth) + '</b><button class="btn" data-act="txm" data-v="1" aria-label="다음 달">›</button></div>' +
      '<select class="inp" data-bind="txF.type"><option value="">종류 전체</option>' + Object.keys(TYPES).map(function (k) { return '<option value="' + k + '"' + (S.txF.type === k ? " selected" : "") + ">" + TYPES[k] + "</option>"; }).join("") + "</select>" +
      '<input type="search" class="inp grow" data-k="tq" data-bind="txF.q" placeholder="품목·사람·메모 검색" value="' + esc(S.txF.q) + '"></div>';
    if (!S.monthTx) return h + empty("불러오는 중…");
    var q = S.txF.q.trim().toLowerCase();
    var list = S.monthTx.filter(function (t) {
      if (t.status === "ordered") return false;
      if (team !== "all" && t.team !== team) return false;
      if (S.txF.type && t.type !== S.txF.type) return false;
      if (q && (itemName(t) + " " + (t.by || "") + " " + (t.chk || "") + " " + (t.note || "") + " " + (t.vendor || "")).toLowerCase().indexOf(q) < 0) return false;
      return true;
    }).sort(function (a, b) { return (b.date || "").localeCompare(a.date || "") || (b.ts || 0) - (a.ts || 0); });
    var tin = 0, tout = 0;
    list.forEach(function (t) { if (t.type === "in" && t.amt) tin += t.amt; if (t.type === "out") tout += (t.cost || 0) * t.qty; });
    h += '<div class="sub small">' + list.length + "건 · 입고 금액 " + won(tin) + " (VAT 포함) · 사용 원가 " + won(tout) + " (VAT 제외)</div>";
    if (!list.length) return h + empty("이 달 기록이 없습니다.");
    h += '<div class="tbl"><table class="txt"><thead><tr><th>날짜</th><th>종류</th><th>팀</th><th>품목</th><th class=r>수량</th><th class=r>금액·단가</th><th>담당</th><th>메모</th><th></th></tr></thead><tbody>' +
      list.map(function (t) {
        var it = S.items[t.item] || {};
        var sign = t.type === "out" || t.type === "ret" ? "−" : (t.type === "adj" || t.type === "brw") && t.qty < 0 ? "−" : "+";
        var money = "";
        if (t.type === "in") money = (t.amt ? won(t.amt) : "") + (t.unit ? '<div class="sub">개당 ' + fmt(t.unit) + priceChange(t) + "</div>" : "");
        else if (t.type === "out") money = '<span class="sub">원가 ' + won((t.cost || 0) * t.qty) + "</span>";
        else if (t.type === "ret" && t.amt) money = won(-t.amt);
        var who = [t.by, t.chk ? "확인 " + t.chk : ""].filter(Boolean).join(" · ");
        var note = [t.vendor && t.type === "in" ? t.vendor : "", t.lot ? "로트 " + t.lot : "", t.exp ? "유효 " + t.exp : "", t.note].filter(Boolean).join(" · ");
        return "<tr" + (t.nostock ? ' class="dim"' : "") + "><td>" + md(t.date) + '</td><td><span class="ty ty-' + t.type + '">' + TYPES[t.type] + "</span></td><td>" + (TEAMS[t.team] || "") + "</td><td>" + esc(itemName(t)) +
          (t.nostock ? ' <span class="sub">(재고 미반영)</span>' : "") + '</td><td class="r nowrap">' + sign + fmt(Math.abs(t.qty)) + " " + esc(it.unit || "") + '</td><td class="r">' + money + "</td><td>" + esc(who) + '</td><td class="note">' + esc(note) + "</td>" +
          "<td>" + (canEdit() && t.type !== "open" ? '<button class="btn sm" data-act="tx-edit" data-id="' + t.id + '">수정</button>' : "") + "</td></tr>";
      }).join("") + "</tbody></table></div>";
    return h;
  };
  function priceChange(t) {
    if (!t.prevUnit || !t.unit) return "";
    var d = t.unit - t.prevUnit;
    if (Math.abs(d) < 1) return "";
    return d > 0 ? ' <span class="red">▲' + fmt(d) + "</span>" : ' <span class="blue">▼' + fmt(-d) + "</span>";
  }

  // ===== 3. 주문 목록 =====
  function orderCandidates(team) {
    var out = [];
    itemList().forEach(function (it) {
      if (it.active === false) return;
      var teams = team === "all" ? ["n", "s"] : [team];
      teams.forEach(function (tm) {
        if (!inTeam(it, tm)) return;
        var x = info(it, tm);
        if (!(x.st === "order" || x.st === "out" || x.st === "low")) return;
        var need = Math.max(0, Math.ceil((x.target || 0) - x.stock - x.pend));
        if (need <= 0) return;
        out.push({ it: it, team: tm, x: x, need: need });
      });
    });
    return out;
  }
  VIEWS.order = function () {
    if (!S.loaded.items) return empty("불러오는 중…");
    var list = orderCandidates(S.team);
    var sel = S.orderSel = S.orderSel || {};
    var h = '<div class="card"><div class="ch"><b>주문 목록</b><span class="sub">적정재고보다 적은 품목입니다. 추천 수량 = 적정재고 − 현재 재고 − 이미 주문한 수량. 수량은 고쳐서 쓰면 됩니다.</span></div></div>';
    if (!list.length) return h + empty("지금 주문이 필요한 품목이 없습니다. 👍");
    var groups = {};
    list.forEach(function (r) { var v = r.it.vendor || "거래처 미지정"; (groups[v] = groups[v] || []).push(r); });
    Object.keys(groups).sort().forEach(function (v) {
      var g = groups[v];
      g.sort(function (a, b) { return (a.x.months || 0) - (b.x.months || 0); });
      var total = 0;
      h += '<div class="card"><div class="ch"><b>' + esc(v) + "</b><span class=sub>" + g.length + '개 품목</span><span class="grow"></span><button class="btn sm" data-act="ord-copy" data-v="' + esc(v) + '">주문 문자 복사</button>' +
        (canEdit() ? ' <button class="btn sm pri" data-act="ord-save" data-v="' + esc(v) + '">주문했어요 (기록)</button>' : "") + '</div><div class="tbl"><table><thead><tr><th></th><th>품목</th><th>팀</th><th class=r>현재</th><th class=r>적정</th><th class=r>월평균 사용</th><th class=r>주문 수량</th><th class=r>예상 금액</th></tr></thead><tbody>';
      g.forEach(function (r) {
        var k = r.it.id + "_" + r.team;
        if (!(k in sel)) sel[k] = { on: true, qty: r.need };
        var s = sel[k], amt = (r.it.price || 0) * (s.qty || 0) * 1.1;
        if (s.on) total += amt;
        h += "<tr><td><input type=checkbox data-act=\"ord-on\" data-v=\"" + k + "\"" + (s.on ? " checked" : "") + "></td><td>" + esc(r.it.name) + ' <span class="sub">' + esc(r.it.spec || "") + "</span> " + badge(r.x.st, r.x.label) + "</td><td>" + TEAMS[r.team] +
          '</td><td class=r>' + fmt(r.x.stock) + "</td><td class=r>" + fmt(r.x.target) + "</td><td class=r>" + fmt(r.x.avg, 1) + '</td><td class=r><input class="inp qty" inputmode="numeric" data-k="oq' + k + '" data-act="ord-qty" data-v="' + k + '" value="' + esc(s.qty) + '"> ' + esc(r.it.unit || "") + "</td><td class=r>" + won(amt) + "</td></tr>";
      });
      h += '</tbody><tfoot><tr><td colspan=7 class=r>선택 합계 (VAT 포함 추정)</td><td class=r><b>' + won(total) + "</b></td></tr></tfoot></table></div></div>";
    });
    return h;
  };

  // ===== 4. 재고 실사 =====
  VIEWS.count = function () {
    if (!S.loaded.items) return empty("불러오는 중…");
    var team = S.team;
    var h = '<div class="card"><div class="ch"><b>재고 실사 (월말 재고 세기)</b></div><p class="sub">실제로 센 수량을 적고 저장하면, 전산 재고와의 차이가 자동으로 기록됩니다. 모자란 만큼은 <b>사용</b>으로(기존 월간표의 ‘출고’와 같음), 남는 만큼은 <b>조정</b>으로 남습니다. 적던 내용은 이 기기에 임시 저장되어 창을 닫아도 남아 있습니다.</p></div>';
    if (team === "all") return h + '<div class="card center"><p>어느 팀 재고를 셀까요?</p><button class="btn pri" data-act="team" data-team="n">간호</button> <button class="btn pri" data-act="team" data-team="s">피부</button></div>';
    var C = S.count = S.count && S.count.team === team ? S.count : load("count-" + team, null) || { team: team, date: today(), v: {}, asUse: true, q: "", onlyLeft: false };
    var list = itemList().filter(function (it) { return it.active !== false && inTeam(it, team); }).sort(function (a, b) { return CATS.indexOf(a.cat) - CATS.indexOf(b.cat) || byCode(a, b); });
    var done = 0, diffN = 0;
    list.forEach(function (it) { var v = C.v[it.id]; if (v !== undefined && v !== "") { done++; if (num(v) !== stockOf(it.id, team)) diffN++; } });
    h += '<div class="tools"><b>' + TEAMS[team] + '팀</b><label>실사일 <input type="date" class="inp" data-k="cdate" data-cnt="date" value="' + esc(C.date) + '"></label>' +
      '<label class="chk"><input type="checkbox" data-cnt="asUse"' + (C.asUse ? " checked" : "") + "> 모자란 수량은 ‘사용’으로 기록</label>" +
      '<label class="chk"><input type="checkbox" data-cnt="onlyLeft"' + (C.onlyLeft ? " checked" : "") + "> 아직 안 센 것만</label>" +
      '<input type="search" class="inp grow" data-k="cq" data-cnt="q" placeholder="품목 찾기" value="' + esc(C.q) + '"></div>';
    h += '<div class="sticky-bar"><span>' + done + " / " + list.length + "개 입력 · 차이 " + diffN + "개</span><span class=grow></span>" +
      '<button class="btn" data-act="cnt-clear">입력 지우기</button> ' + (canEdit() ? '<button class="btn pri" data-act="cnt-save"' + (done ? "" : " disabled") + ">실사 저장</button>" : "") + "</div>";
    var q = (C.q || "").trim().toLowerCase(), cat = "";
    h += '<div class="tbl"><table class="cnt"><thead><tr><th>품목</th><th class=r>전산 재고</th><th class=r>실제 수량</th><th class=r>차이</th></tr></thead><tbody>';
    list.forEach(function (it) {
      var v = C.v[it.id];
      if (C.onlyLeft && v !== undefined && v !== "") return;
      if (q && (it.name + " " + it.code).toLowerCase().indexOf(q) < 0) return;
      if (it.cat !== cat) { cat = it.cat; h += '<tr class="grp"><td colspan=4>' + esc(cat) + "</td></tr>"; }
      var sys = stockOf(it.id, team), d = v === undefined || v === "" ? null : num(v) - sys;
      h += "<tr><td>" + esc(it.name) + ' <span class="sub">' + esc(it.code) + (it.spec ? " · " + esc(it.spec) : "") + "</span></td><td class=r>" + fmt(sys) + " " + esc(it.unit || "") +
        '</td><td class=r><input class="inp qty" inputmode="decimal" data-k="c' + it.id + '" data-cv="' + it.id + '" value="' + esc(v === undefined ? "" : v) + '"></td><td class="r ' + (d === null ? "" : d < 0 ? "red" : d > 0 ? "blue" : "") + '">' + (d === null ? "" : d === 0 ? "일치" : (d > 0 ? "+" : "") + fmt(d)) + "</td></tr>";
    });
    h += "</tbody></table></div>";
    return h;
  };

  // ===== 5. 월간 보고 =====
  VIEWS.report = function () {
    var y = S.repYear, months = []; for (var m = 1; m <= 12; m++) months.push(y + "-" + pad(m));
    var missing = months.filter(function (m) { return !(m in S.sums); });
    if (missing.length) { ensureSums(months).then(render, fail); return empty("불러오는 중…"); }
    var team = S.repTeam, ym = S.repMonth;
    if (ym.slice(0, 4) !== String(y)) ym = S.repMonth = y + "-" + (String(y) === thisMonth().slice(0, 4) ? thisMonth().slice(5) : "12");
    var list = itemList();
    function tot(mm, f, filt) { var s = 0; list.forEach(function (it) { if (!filt || filt(it)) s += sumField(it.id, team, mm, f); }); return s; }
    var sale = S.sales[ym] || {}, salesTotal = sale.total || 0;
    var oa = tot(ym, "oa"), ia = tot(ym, "ia");
    var h = '<div class="tools"><div class="mnav"><button class="btn" data-act="repy" data-v="-1">‹</button><b>' + y + '년</b><button class="btn" data-act="repy" data-v="1">›</button></div>' +
      '<select class="inp" data-bind="repMonth">' + months.map(function (m) { return '<option value="' + m + '"' + (m === ym ? " selected" : "") + ">" + (+m.slice(5)) + "월</option>"; }).join("") + "</select>" +
      '<div class="seg">' + ["all", "n", "s"].map(function (t) { return '<button class="' + (team === t ? "on" : "") + '" data-act="rept" data-v="' + t + '">' + teamLabel(t) + "</button>"; }).join("") + "</div>" +
      '<span class="grow"></span><button class="btn" data-act="export">엑셀로 내려받기</button></div>';
    h += '<div class="sum4"><div class="stat"><b class=sm>' + won(ia) + '</b><span>' + (+ym.slice(5)) + '월 입고 금액 (VAT 제외)</span></div><div class="stat"><b class=sm>' + won(oa) + "</b><span>" + (+ym.slice(5)) + '월 사용 원가</span></div>' +
      '<div class="stat"><b class=sm>' + (salesTotal ? won(salesTotal) : "-") + '</b><span>매출 (직접 입력)</span></div><div class="stat"><b class=sm>' + (salesTotal ? fmt(oa / salesTotal * 100, 1) + "%" : "-") + "</b><span>원가율 (사용 원가 ÷ 매출)</span></div></div>";
    // 카테고리별
    var value = {};
    list.forEach(function (it) { value[it.cat] = (value[it.cat] || 0) + Math.max(stockOf(it.id, team), 0) * (it.price || 0); });
    h += '<div class="card"><div class="ch"><b>' + (+ym.slice(5)) + '월 카테고리별</b><span class=sub>재고 금액은 지금 시점 기준</span></div><div class="tbl"><table><thead><tr><th>카테고리</th><th class=r>입고 금액</th><th class=r>사용 원가</th><th class=r>현재 재고 금액</th></tr></thead><tbody>';
    var T = [0, 0, 0];
    CATS.forEach(function (c) {
      var a = tot(ym, "ia", function (it) { return it.cat === c; }), b = tot(ym, "oa", function (it) { return it.cat === c; }), v = value[c] || 0;
      T[0] += a; T[1] += b; T[2] += v;
      h += "<tr><td>" + c + "</td><td class=r>" + won(a) + "</td><td class=r>" + won(b) + "</td><td class=r>" + won(v) + "</td></tr>";
    });
    h += "</tbody><tfoot><tr><td>합계</td><td class=r>" + won(T[0]) + "</td><td class=r>" + won(T[1]) + "</td><td class=r>" + won(T[2]) + "</td></tr></tfoot></table></div></div>";
    // 매출 분류별 원가율
    h += '<div class="card"><div class="ch"><b>' + (+ym.slice(5)) + '월 시술 분류별 원가율</b><span class=sub>품목의 ‘세부 카테고리’ 기준. 매출은 칸을 눌러 입력 (원 단위)</span></div><div class="tbl"><table><thead><tr><th>분류</th><th class=r>매출</th><th class=r>사용 원가</th><th class=r>원가율</th></tr></thead><tbody>';
    var cs = sale.c || {}, sumSales = 0;
    SALES.forEach(function (c) {
      var b = tot(ym, "oa", function (it) { return it.sub === c; }), sv = cs[c] || 0; sumSales += sv;
      h += "<tr><td>" + c + '</td><td class=r>' + (canEdit() ? '<input class="inp money" inputmode="numeric" data-k="sl' + c + '" data-sale="' + esc(c) + '" value="' + (sv ? fmt(sv) : "") + '" placeholder="0">' : won(sv)) + "</td><td class=r>" + won(b) + "</td><td class=r>" + (sv ? fmt(b / sv * 100, 1) + "%" : "-") + "</td></tr>";
    });
    var noSub = tot(ym, "oa", function (it) { return !it.sub || SALES.indexOf(it.sub) < 0; });
    h += '<tr><td class=sub>분류 없음 (소모품 등)</td><td></td><td class=r>' + won(noSub) + "</td><td></td></tr>";
    h += '</tbody><tfoot><tr><td>총매출</td><td class=r>' + (canEdit() ? '<input class="inp money" inputmode="numeric" data-k="sltotal" data-sale="__total" value="' + (salesTotal ? fmt(salesTotal) : "") + '" placeholder="' + (sumSales ? fmt(sumSales) : "0") + '">' : won(salesTotal)) + "</td><td class=r>" + won(oa) + "</td><td class=r>" + (salesTotal ? fmt(oa / salesTotal * 100, 1) + "%" : "-") + "</td></tr></tfoot></table></div></div>";
    // 연간 추이
    h += '<div class="card"><div class="ch"><b>' + y + '년 월별 추이</b></div><div class="tbl"><table><thead><tr><th>월</th><th class=r>입고 금액</th><th class=r>사용 원가</th><th class=r>매출</th><th class=r>원가율</th></tr></thead><tbody>';
    var Y = [0, 0, 0];
    months.forEach(function (mm) {
      var a = tot(mm, "ia"), b = tot(mm, "oa"), sv = (S.sales[mm] || {}).total || 0; Y[0] += a; Y[1] += b; Y[2] += sv;
      h += "<tr" + (mm === ym ? ' class="hl"' : "") + "><td>" + (+mm.slice(5)) + "월</td><td class=r>" + won(a) + "</td><td class=r>" + won(b) + "</td><td class=r>" + (sv ? won(sv) : "-") + "</td><td class=r>" + (sv ? fmt(b / sv * 100, 1) + "%" : "-") + "</td></tr>";
    });
    h += "</tbody><tfoot><tr><td>합계</td><td class=r>" + won(Y[0]) + "</td><td class=r>" + won(Y[1]) + "</td><td class=r>" + (Y[2] ? won(Y[2]) : "-") + "</td><td class=r>" + (Y[2] ? fmt(Y[1] / Y[2] * 100, 1) + "%" : "-") + "</td></tr></tfoot></table></div></div>";
    // 품목별 월 사용량
    var rows = list.filter(function (it) { return inTeam(it, team); }).map(function (it) {
      var o = months.map(function (mm) { return sumField(it.id, team, mm, "o"); }), s = o.reduce(function (a, b) { return a + b; }, 0);
      return { it: it, o: o, s: s };
    }).filter(function (r) { return r.s; }).sort(function (a, b) { return CATS.indexOf(a.it.cat) - CATS.indexOf(b.it.cat) || byCode(a.it, b.it); });
    h += '<details class="card"' + (S.repOpen ? " open" : "") + ' id="repdet"><summary class="ch"><b>품목별 월 사용량 (' + teamLabel(team) + ') · ' + rows.length + '개</b><span class=sub>눌러서 펼치기 · 기존 ‘월간재고현황’의 출고와 같은 값</span></summary><div class="tbl"><table class="wide"><thead><tr><th>품목</th>' +
      months.map(function (mm) { return "<th class=r>" + (+mm.slice(5)) + "월</th>"; }).join("") + "<th class=r>합계</th><th class=r>현재</th></tr></thead><tbody>" +
      (rows.length ? rows.map(function (r) {
        return "<tr><td class=nowrap>" + esc(r.it.name) + "</td>" + r.o.map(function (v) { return "<td class=r>" + (v ? fmt(v) : '<span class="sub">·</span>') + "</td>"; }).join("") + "<td class=r><b>" + fmt(r.s) + "</b></td><td class=r>" + fmt(stockOf(r.it.id, team)) + "</td></tr>";
      }).join("") : '<tr><td colspan=15 class="sub center">사용 기록이 없습니다.</td></tr>') + "</tbody></table></div></details>";
    return h;
  };

  // ===== 더보기 =====
  VIEWS.more = function () {
    var L = [["count", "월말 재고 세기 (실사)", "센 수량만 넣으면 사용량이 자동으로 계산돼요"], ["report", "월간 보고", "입고 금액, 사용 원가, 원가율"], ["items", "품목 관리", "품목 추가·수정, 코드 자동 부여"], ["settings", "설정", "내 이름, 엑셀 가져오기·백업, 사용 안내"]];
    return '<div class="morelist">' + L.map(function (x) { return '<button class="card morebtn" data-act="goto" data-tab="' + x[0] + '"><b>' + x[1] + '</b><span class="sub">' + x[2] + "</span></button>"; }).join("") + "</div>";
  };

  // ===== 6. 품목 관리 =====
  VIEWS.items = function () {
    if (!S.loaded.items) return empty("불러오는 중…");
    var f = S.itemF, q = f.q.trim().toLowerCase();
    var list = itemList().filter(function (it) {
      if (!f.inactive && it.active === false) return false;
      if (f.cat && it.cat !== f.cat) return false;
      if (q && (it.name + " " + it.code + " " + (it.vendor || "") + " " + (it.sub || "")).toLowerCase().indexOf(q) < 0) return false;
      return true;
    }).sort(function (a, b) { return CATS.indexOf(a.cat) - CATS.indexOf(b.cat) || byCode(a, b); });
    var h = '<div class="tools"><input type="search" class="inp grow" data-k="iq" data-bind="itemF.q" placeholder="품목명·코드·거래처" value="' + esc(f.q) + '">' +
      '<select class="inp" data-bind="itemF.cat"><option value="">카테고리 전체</option>' + CATS.map(function (c) { return '<option' + (f.cat === c ? " selected" : "") + ">" + c + "</option>"; }).join("") + "</select>" +
      '<label class="chk"><input type="checkbox" data-bind="itemF.inactive"' + (f.inactive ? " checked" : "") + "> 사용 안 함 포함</label>" +
      (canEdit() ? '<button class="btn pri" data-act="item-new">+ 품목 추가</button>' : "") + "</div>";
    h += '<div class="sub small">' + list.length + "개 · 품목코드는 카테고리를 고르면 자동으로 붙습니다. 이름을 바꿔도 모든 기록에 자동 반영됩니다.</div>";
    h += '<div class="tbl"><table><thead><tr><th>코드</th><th>품목명</th><th>카테고리</th><th>세부</th><th>거래처</th><th>규격 / 단위</th><th class=r>최신 단가</th><th>사용 팀</th><th></th></tr></thead><tbody>' +
      list.map(function (it) {
        return "<tr" + (it.active === false ? ' class="dim"' : "") + "><td class=nowrap>" + esc(it.code) + "</td><td>" + esc(it.name) + (it.note ? '<div class="sub">' + esc(it.note) + "</div>" : "") + "</td><td>" + esc(it.cat) + "</td><td>" + esc(it.sub || "") + "</td><td>" + esc(it.vendor || "") +
          "</td><td>" + esc(it.spec || "") + (it.unit ? " / " + esc(it.unit) : "") + "</td><td class=r>" + fmt(it.price) + "</td><td>" + ["n", "s"].filter(function (t) { return it.teams && it.teams[t]; }).map(function (t) { return TEAMS[t]; }).join(", ") +
          "</td><td>" + (canEdit() ? '<button class="btn sm" data-act="item-edit" data-id="' + it.id + '">수정</button>' : "") + "</td></tr>";
      }).join("") + "</tbody></table></div>";
    return h;
  };

  // ===== 7. 설정 =====
  VIEWS.settings = function () {
    var h = '<div class="card"><div class="ch"><b>내 이름</b></div><p class="sub">입고·사용을 적을 때 주문자/담당자 칸에 자동으로 들어갑니다. (이 기기에만 저장)</p>' +
      '<div class="tools"><input class="inp" data-k="myname" id="myname" value="' + esc(myName()) + '" placeholder="예: 혜민"><button class="btn" data-act="save-name">저장</button></div></div>';
    h += '<div class="card"><div class="ch"><b>엑셀 가져오기 (기존 구글시트에서 옮기기)</b></div>' +
      '<p class="sub">구글시트에서 <b>파일 → 다운로드 → Microsoft Excel(.xlsx)</b>로 받은 파일을 고르세요. 품목리스트, 간호/피부 입고기록, 간호/피부 월간재고현황을 읽습니다.</p>' +
      '<ul class="sub"><li>기초재고와 월별 출고는 ‘기초재고’, ‘사용’ 기록으로 들어가서, 사이트 재고가 엑셀 마지막 달 재고와 같아집니다.</li><li>입고기록은 그대로 옮겨져 단가 변동을 볼 수 있습니다. 올해 이전 입고는 기초재고에 이미 들어 있으므로 기록만 남깁니다.</li>' +
      '<li>월간표의 월 입고 수량과 입고기록 합계가 다른 달은 차이만큼 ‘조정’ 기록이 생깁니다.</li><li>품목리스트에 없는 물건(건전지 등)은 기록만 남고 재고는 세지 않습니다.</li></ul>' +
      (canEdit() ? '<div class="tools"><label>월간재고현황 연도 <input class="inp yr" type="number" id="impyear" value="' + new Date().getFullYear() + '"></label><input type="file" id="impfile" accept=".xlsx,.xls"></div><div id="impres">' + (S.impHtml || "") + '</div>' : '<p class="sub">수정 권한이 있는 계정으로 로그인해야 가져올 수 있습니다.</p>') + "</div>";
    h += '<div class="card"><div class="ch"><b>백업</b></div><p class="sub">품목, 현재 재고, 모든 입출고 기록, 월별 합계를 엑셀 파일 하나로 내려받습니다. 한 달에 한 번 정도 받아 두면 안전합니다.</p><button class="btn" data-act="export">엑셀 백업 내려받기</button></div>';
    h += '<div class="card"><div class="ch"><b>처음 쓰는 분을 위한 안내</b></div><ul class="sub">' +
      "<li><b>물건을 주문했을 때</b>: 아래 ‘+ 입고’ → ‘주문만 함’으로 저장 (또는 주문 탭에서 ‘주문했어요’). 물건이 오면 기록 탭에서 ‘입고 확인’.</li>" +
      "<li><b>물건이 바로 들어왔을 때</b>: ‘+ 입고’ → ‘입고 완료’. 거래 금액(VAT 포함)을 넣으면 개당 단가(VAT 제외)와 지난번 대비 오르내림이 자동 계산됩니다.</li>" +
      "<li><b>사용</b>: 매번 적어도 되고, 월말에 ‘실사’ 탭에서 센 수량만 넣어도 됩니다. 차이가 사용량으로 기록됩니다.</li>" +
      "<li><b>반품</b>은 ‘반품’, 다른 병원과 빌리고 빌려준 것은 ‘차용’으로 적습니다. 차용은 재고에는 반영되지만 입고·사용 합계에는 들어가지 않습니다 (기존 시트 규칙과 같음).</li>" +
      "<li>보기 전용 비밀번호로 로그인하면 볼 수만 있습니다.</li></ul></div>";
    if (!DB.demo) h += '<div class="card"><div class="ch"><b>저장이 안 될 때 (관리자용)</b></div><p class="sub">“저장 권한이 없습니다”가 뜨면 Firebase 콘솔 → Firestore Database → 규칙에 아래 내용이 포함되어 있는지 확인해 주세요. </p><pre class="code">match /inv/{doc} {\n  allow read: if request.auth != null;\n  allow write: if request.auth.token.email == "staff@inventory.app";\n}\nmatch /inv_sum/{doc} {\n  allow read: if request.auth != null;\n  allow write: if request.auth.token.email == "staff@inventory.app";\n}\nmatch /inv_tx/{doc} {\n  allow read: if request.auth != null;\n  allow write: if request.auth.token.email == "staff@inventory.app";\n}</pre></div>';
    else h += '<div class="card"><div class="ch"><b>체험 모드</b></div><p class="sub">지금은 체험 모드입니다. 입력한 내용은 이 브라우저에만 저장되고 실제 데이터에는 영향이 없습니다.</p><button class="btn" data-act="demo-reset">체험 데이터 모두 지우기</button> <a class="btn" href="./">실제 화면으로</a></div>';
    return h;
  };

  // ---------------- 모달 ----------------
  function openModal(html, onMount) {
    var m = $("#modal");
    m.innerHTML = '<div class="mbox" role="dialog" aria-modal="true">' + html + "</div>";
    m.hidden = false; document.body.classList.add("noscroll");
    if (onMount) onMount(m.firstChild);
    var f = m.querySelector("[autofocus]"); if (f) setTimeout(function () { f.focus(); }, 30);
  }
  function closeModal() { var m = $("#modal"); m.hidden = true; m.innerHTML = ""; document.body.classList.remove("noscroll"); }

  // 품목 고르기 (검색형)
  function itemPicker(box, team, selected, onPick) {
    var inp = box.querySelector(".pick-inp"), res = box.querySelector(".pick-res");
    function show() {
      var q = inp.value.trim().toLowerCase();
      var list = itemList().filter(function (it) { return it.active !== false; })
        .filter(function (it) { return !q || (it.name + " " + it.code + " " + (it.vendor || "")).toLowerCase().indexOf(q) >= 0; })
        .sort(function (a, b) { var ta = inTeam(a, team) ? 0 : 1, tb = inTeam(b, team) ? 0 : 1; return ta - tb || byCode(a, b); }).slice(0, 40);
      res.innerHTML = list.map(function (it) { return '<button type="button" data-id="' + it.id + '"><b>' + esc(it.name) + '</b> <span class="sub">' + esc(it.code) + (it.spec ? " · " + esc(it.spec) : "") + " · 재고 " + fmt(stockOf(it.id, team)) + "</span></button>"; }).join("") || '<div class="sub pad">찾는 품목이 없습니다. 품목 탭에서 먼저 추가해 주세요.</div>';
      res.hidden = false;
    }
    inp.addEventListener("input", show);
    inp.addEventListener("focus", show);
    res.addEventListener("mousedown", function (e) { e.preventDefault(); });
    res.addEventListener("click", function (e) {
      var b = e.target.closest("button[data-id]"); if (!b) return;
      var it = S.items[b.dataset.id]; inp.value = it.name + " (" + it.code + ")"; res.hidden = true; onPick(b.dataset.id);
    });
    inp.addEventListener("blur", function () { setTimeout(function () { res.hidden = true; }, 150); });
    if (selected && S.items[selected]) inp.value = S.items[selected].name + " (" + S.items[selected].code + ")";
  }

  // 입출고 입력/수정
  function txForm(opts) {
    if (!canEdit()) return;
    opts = opts || {};
    var old = opts.old || null;
    var t = old ? JSON.parse(JSON.stringify(old)) : { type: opts.type || "in", team: S.team !== "all" ? S.team : load("lastTeam", "n"), item: opts.item || null, qty: "", date: today(), odate: today(), status: "done", by: myName() };
    if (old) t.id = old.id;
    var other = ["ret", "brw", "adj"].indexOf(t.type) >= 0;
    var typeBtns = ["in", "out", "ret", "brw", "adj"].map(function (k) { var x = ["ret", "brw", "adj"].indexOf(k) >= 0; return '<button type="button" data-ty="' + k + '" class="' + (t.type === k ? "on" : "") + (x ? " xty" : "") + '"' + (x && !other ? " hidden" : "") + (old ? " disabled" : "") + ">" + TYPES[k] + "</button>"; }).join("") +
      (old || other ? "" : '<button type="button" id="moreTy">반품·차용·조정</button>');
    openModal('<form id="txf"><div class="mh"><b>' + (old ? "기록 수정" : "새 기록") + '</b><button type="button" class="x" data-close aria-label="닫기">×</button></div>' +
      '<div class="seg full" id="tyseg">' + typeBtns + "</div>" +
      '<div class="fg"><label>팀</label><div class="seg" id="tmseg"><button type="button" data-tm="n">간호</button><button type="button" data-tm="s">피부</button></div></div>' +
      '<div class="fg pick"><label>품목</label><input class="inp pick-inp" placeholder="이름이나 코드로 찾기" autocomplete="off"' + (old ? "" : " autofocus") + '><div class="pick-res" hidden></div><div id="iteminfo" class="sub"></div></div>' +
      '<div id="tyfields"></div>' +
      '<div class="fg"><label>메모</label><input class="inp" name="note" value="' + esc(t.note || "") + '"></div>' +
      '<div class="err" id="txerr"></div>' +
      '<div class="mf">' + (old ? '<button type="button" class="btn danger" id="txdel">삭제</button>' : "") + '<span class="grow"></span><button type="button" class="btn" data-close>취소</button><button class="btn pri" type="submit">저장</button></div></form>', function (box) {
      var form = box.querySelector("#txf");
      function seg() {
        $$("#tyseg button", box).forEach(function (b) { b.classList.toggle("on", b.dataset.ty === t.type); });
        $$("#tmseg button", box).forEach(function (b) { b.classList.toggle("on", b.dataset.tm === t.team); });
      }
      function itemInfo() {
        var it = S.items[t.item], el = box.querySelector("#iteminfo");
        if (!it) { el.textContent = ""; return; }
        el.innerHTML = "현재 재고: 간호 " + fmt(stockOf(t.item, "n")) + " · 피부 " + fmt(stockOf(t.item, "s")) + " " + esc(it.unit || "") + (it.price ? " · 최신 단가 " + fmt(it.price) + "원" : "") + (it.vendor ? " · " + esc(it.vendor) : "");
      }
      function v(n) { return t[n] === undefined || t[n] === null ? "" : t[n]; }
      function fields() {
        var it = S.items[t.item] || {}, u = esc(it.unit || ""), h = "";
        if (t.type === "in") {
          h += '<div class="fg"><label>상태</label><div class="seg" id="stseg"><button type="button" data-st="done">들어왔어요</button><button type="button" data-st="ordered">주문만 했어요</button></div></div>' +
            '<div class="row2"><div class="fg"><label>수량 (' + (u || "단위") + ')</label><input class="inp big" name="qty" inputmode="decimal" value="' + esc(v("qty")) + '" required></div>' +
            '<div class="fg"><label>금액 (VAT 포함 총액, 몰라도 됨)</label><input class="inp big" name="amt" inputmode="numeric" value="' + esc(t.amt ? fmt(t.amt) : "") + '"></div></div>' +
            '<div class="sub calc" id="calc"></div>' +
            '<details class="more-f"' + (t._more ? " open" : "") + '><summary>더 적기 (날짜, 거래처, 받은 사람, 유효기간)</summary>' +
            '<div class="row2"><div class="fg"><label>주문일</label><input type="date" class="inp" name="odate" value="' + esc(v("odate")) + '"></div>' +
            '<div class="fg rdate"><label>입고일</label><input type="date" class="inp" name="date" value="' + esc(t.status === "done" ? v("date") : today()) + '"></div></div>' +
            '<div class="row2"><div class="fg"><label>거래처</label><input class="inp" name="vendor" value="' + esc(old ? v("vendor") : it.vendor || "") + '"></div>' +
            '<div class="fg"><label>주문자</label><input class="inp" name="by" value="' + esc(v("by")) + '"></div></div>' +
            '<div class="row2 rdate"><div class="fg"><label>받은 사람</label><input class="inp" name="chk" value="' + esc(old ? v("chk") : t.status === "done" ? myName() : "") + '"></div>' +
            '<div class="fg"><label>유효기간</label><input type="date" class="inp" name="exp" value="' + esc(v("exp")) + '"></div></div>' +
            '<div class="fg rdate"><label>로트번호</label><input class="inp" name="lot" value="' + esc(v("lot")) + '"></div>' +
            '<label class="chk" style="margin-top:10px"><input type="checkbox" name="setprice" checked> 이 단가를 품목의 ‘최신 단가’로 저장</label></details>';
        } else if (t.type === "out") {
          h += '<div class="fg"><label>사용 수량 (' + (u || "단위") + ')</label><input class="inp big" name="qty" inputmode="decimal" value="' + esc(v("qty")) + '" required></div>' +
            '<details class="more-f"' + (t._more ? " open" : "") + '><summary>더 적기 (날짜, 담당자)</summary><div class="row2"><div class="fg"><label>날짜</label><input type="date" class="inp" name="date" value="' + esc(v("date")) + '"></div>' +
            '<div class="fg"><label>담당자</label><input class="inp" name="by" value="' + esc(v("by")) + '"></div></div></details>';
        } else if (t.type === "ret") {
          h += '<div class="row2"><div class="fg"><label>반품일</label><input type="date" class="inp" name="date" value="' + esc(v("date")) + '"></div><div class="fg"><label>반품 수량</label><input class="inp" name="qty" inputmode="decimal" value="' + esc(v("qty")) + '" required></div></div>' +
            '<div class="row2"><div class="fg"><label>환불 금액 (VAT 포함, 선택)</label><input class="inp" name="amt" inputmode="numeric" value="' + esc(t.amt ? fmt(t.amt) : "") + '"></div><div class="fg"><label>담당자</label><input class="inp" name="by" value="' + esc(v("by")) + '"></div></div>';
        } else if (t.type === "brw" || t.type === "adj") {
          var neg = old ? t.qty < 0 : t.type === "adj";
          h += '<div class="fg"><label>' + (t.type === "brw" ? "방향" : "재고를") + '</label><div class="seg" id="dirseg"><button type="button" data-dir="1">' + (t.type === "brw" ? "빌려옴 (재고 +)" : "늘림 (+)") + '</button><button type="button" data-dir="-1">' + (t.type === "brw" ? "빌려줌 (재고 −)" : "줄임 (− 분실·파손·폐기)") + "</button></div></div>" +
            '<div class="row2"><div class="fg"><label>날짜</label><input type="date" class="inp" name="date" value="' + esc(v("date")) + '"></div><div class="fg"><label>수량</label><input class="inp" name="qty" inputmode="decimal" value="' + esc(t.qty === "" ? "" : Math.abs(t.qty)) + '" required></div></div>' +
            (t.type === "brw" ? '<div class="fg"><label>상대 병원/곳</label><input class="inp" name="vendor" value="' + esc(v("vendor")) + '"></div>' : "") +
            '<div class="fg"><label>담당자</label><input class="inp" name="by" value="' + esc(v("by")) + '"></div>';
          t._dir = neg ? -1 : 1;
        }
        box.querySelector("#tyfields").innerHTML = h;
        var mf = box.querySelector("#tyfields details.more-f"); if (mf) mf.addEventListener("toggle", function () { t._more = mf.open; });
        box.classList.toggle("ordered", t.type === "in" && t.status === "ordered");
        $$("#stseg button", box).forEach(function (b) { b.classList.toggle("on", b.dataset.st === t.status); });
        $$("#dirseg button", box).forEach(function (b) { b.classList.toggle("on", +b.dataset.dir === t._dir); });
        calc();
      }
      function calc() {
        var el = box.querySelector("#calc"); if (!el) return;
        var q = num(form.qty && form.qty.value), a = num(form.amt && form.amt.value), it = S.items[t.item];
        if (q && a) {
          var unit = Math.round(a / 1.1 / q), prev = it && it.price, d = prev ? unit - prev : 0;
          el.innerHTML = "개당 단가 (VAT 제외): <b>" + fmt(unit) + "원</b>" + (prev && Math.abs(d) >= 1 ? (d > 0 ? ' <span class="red">▲ ' + fmt(d) + "원 올랐어요</span>" : ' <span class="blue">▼ ' + fmt(-d) + "원 내렸어요</span>") + ' <span class="sub">(이전 ' + fmt(prev) + "원)</span>" : prev ? ' <span class="sub">이전과 같음</span>' : "");
        } else el.textContent = "";
      }
      box.addEventListener("click", function (e) {
        var b = e.target.closest("button"); if (!b) return;
        if (b.hasAttribute("data-close")) return closeModal();
        if (b.id === "moreTy") { $$(".xty", box).forEach(function (x) { x.hidden = false; }); b.remove(); return; }
        if (b.dataset.ty) { collect(); t.type = b.dataset.ty; seg(); fields(); }
        if (b.dataset.tm) { t.team = b.dataset.tm; seg(); }
        if (b.dataset.st) { collect(); t.status = b.dataset.st; if (t.status === "done" && !t.chk) t.chk = myName(); fields(); }
        if (b.dataset.dir) { t._dir = +b.dataset.dir; $$("#dirseg button", box).forEach(function (x) { x.classList.toggle("on", +x.dataset.dir === t._dir); }); }
        if (b.id === "txdel") {
          if (!confirm("이 기록을 삭제할까요? 재고와 월 합계도 함께 되돌려집니다.")) return;
          saveTx(old, null).then(function () { closeModal(); toast("삭제했습니다."); }, fail);
        }
      });
      form.addEventListener("input", function (e) { if (e.target.name === "qty" || e.target.name === "amt") calc(); });
      function collect() {
        ["odate", "date", "qty", "amt", "vendor", "by", "chk", "exp", "lot", "note"].forEach(function (n) { if (form[n]) t[n] = form[n].value.trim(); });
      }
      itemPicker(box.querySelector(".pick"), t.team, t.item, function (id) { collect(); t.item = id; itemInfo(); fields(); });
      seg(); itemInfo(); fields();
      form.addEventListener("submit", function (e) {
        e.preventDefault(); collect();
        var err = box.querySelector("#txerr"); err.textContent = "";
        if (!t.item || !S.items[t.item]) { if (!(old && old.iname)) { err.textContent = "품목을 골라 주세요."; return; } }
        var q = num(t.qty);
        if (!q || q <= 0) { err.textContent = "수량을 0보다 크게 입력해 주세요."; return; }
        if (!t.date) { err.textContent = "날짜를 입력해 주세요."; return; }
        var it = S.items[t.item] || {}, n = { type: t.type, team: t.team, item: t.item || null, qty: q, date: t.date, by: t.by, note: t.note };
        if (old && old.iname) { n.iname = old.iname; n.nostock = true; }
        if (old && old.nostock) n.nostock = true;
        if (old && old.src) n.src = old.src;
        var extra = [];
        if (t.type === "in") {
          n.status = t.status; n.odate = t.odate || t.date; n.vendor = t.vendor; n.amt = num(t.amt);
          if (t.status === "ordered") { n.date = n.odate; }
          else { n.chk = t.chk; n.exp = t.exp; n.lot = t.lot; }
          if (n.amt) { n.unit = Math.round(n.amt / 1.1 / q); if (it.price) n.prevUnit = old && old.prevUnit ? old.prevUnit : it.price; }
          if (n.unit && form.setprice && form.setprice.checked && t.item && t.status === "done") extra.push(priceOp(t.item, n.unit));
        } else if (t.type === "out") { n.cost = old && old.cost !== undefined && old.item === t.item ? old.cost : it.price || 0; }
        else if (t.type === "ret") { n.amt = num(t.amt); }
        else if (t.type === "brw" || t.type === "adj") { n.qty = q * (t._dir || 1); if (t.type === "brw") n.vendor = t.vendor; }
        if (old && old.expDone) n.expDone = true;
        if (old) n.id = old.id;
        store("lastTeam", t.team);
        if (t.type === "out" && q > stockOf(t.item, t.team) + (old && old.type === "out" && old.item === t.item && old.team === t.team ? old.qty : 0)) {
          if (!confirm("사용 수량이 현재 재고(" + fmt(stockOf(t.item, t.team)) + ")보다 많습니다. 그래도 저장할까요?")) return;
        }
        saveTx(old, n, extra).then(function () { closeModal(); toast((old ? "수정" : TYPES[n.type] + (n.status === "ordered" ? "(주문)" : "")) + " 저장했습니다."); }, fail);
      });
    });
  }

  // 입고 확인 (주문 → 입고)
  function recvForm(t) {
    var it = S.items[t.item] || {};
    openModal('<form id="rf"><div class="mh"><b>입고 확인</b><button type="button" class="x" data-close>×</button></div>' +
      '<p><b>' + esc(itemName(t)) + "</b> · " + TEAMS[t.team] + " · 주문 " + fmt(t.qty) + " " + esc(it.unit || "") + " (" + esc(t.odate || "") + ")</p>" +
      '<div class="row2"><div class="fg"><label>입고일</label><input type="date" class="inp" name="date" value="' + today() + '"></div><div class="fg"><label>실제 들어온 수량</label><input class="inp" name="qty" inputmode="decimal" value="' + esc(t.qty) + '"></div></div>' +
      '<div class="row2"><div class="fg"><label>거래 금액 (VAT 포함)</label><input class="inp" name="amt" inputmode="numeric" value="' + esc(t.amt ? fmt(t.amt) : "") + '"></div><div class="fg"><label>확인자</label><input class="inp" name="chk" value="' + esc(myName()) + '"></div></div>' +
      '<div class="row2"><div class="fg"><label>유효기간 (선택)</label><input type="date" class="inp" name="exp"></div><div class="fg"><label>로트번호 (선택)</label><input class="inp" name="lot"></div></div>' +
      '<div class="err" id="rerr"></div><div class="mf"><span class="grow"></span><button type="button" class="btn" data-close>취소</button><button class="btn pri">입고 확인</button></div></form>', function (box) {
      box.addEventListener("click", function (e) { if (e.target.closest("[data-close]")) closeModal(); });
      box.querySelector("#rf").addEventListener("submit", function (e) {
        e.preventDefault();
        var f = e.target, q = num(f.qty.value), a = num(f.amt.value);
        if (!q || q <= 0) { box.querySelector("#rerr").textContent = "수량을 확인해 주세요."; return; }
        var n = JSON.parse(JSON.stringify(t)); delete n.id;
        n.status = "done"; n.date = f.date.value || today(); n.qty = q; n.chk = f.chk.value.trim(); n.exp = f.exp.value; n.lot = f.lot.value.trim(); n.amt = a;
        var extra = [];
        if (a) { n.unit = Math.round(a / 1.1 / q); if (it.price) n.prevUnit = it.price; if (t.item) extra.push(priceOp(t.item, n.unit)); }
        n.id = t.id;
        saveTx(t, n, extra).then(function () { closeModal(); toast("입고 확인했습니다. 재고에 더해졌어요."); }, fail);
      });
    });
  }

  // 품목 상세
  function itemDetail(id) {
    var it = S.items[id]; if (!it) return;
    var rows = ["n", "s"].filter(function (t) { return inTeam(it, t) || stockOf(id, t); }).map(function (t) {
      var x = info(it, t);
      return "<tr><td>" + TEAMS[t] + "</td><td class=r><b>" + fmt(x.stock) + "</b></td><td class=r>" + fmt(x.avg, 1) + "</td><td class=r>" + fmt(x.target) + (manualMin(it, t) !== null ? ' <span class="sub">(직접)</span>' : "") + "</td><td>" + badge(x.st, x.label) + (x.pend ? ' <span class="blue">주문중 ' + fmt(x.pend) + "</span>" : "") + "</td></tr>";
    }).join("");
    var ms = recentMonths().slice().reverse();
    openModal('<div class="mh"><b>' + esc(it.name) + '</b><button type="button" class="x" data-close>×</button></div>' +
      '<p class="sub">' + esc(it.code) + " · " + esc(it.cat) + (it.sub ? " / " + esc(it.sub) : "") + (it.spec ? " · " + esc(it.spec) : "") + (it.unit ? " · 단위 " + esc(it.unit) : "") + (it.vendor ? " · " + esc(it.vendor) : "") + " · 최신 단가 " + fmt(it.price) + "원" + (it.note ? "<br>" + esc(it.note) : "") + "</p>" +
      '<div class="tbl"><table><thead><tr><th>팀</th><th class=r>재고</th><th class=r>월평균 사용</th><th class=r>적정</th><th>상태</th></tr></thead><tbody>' + rows + "</tbody></table></div>" +
      '<div class="tbl"><table><thead><tr><th>최근 사용량</th>' + ms.map(function (m) { return "<th class=r>" + (+m.slice(5)) + "월</th>"; }).join("") + "</tr></thead><tbody>" +
      ["n", "s"].filter(function (t) { return inTeam(it, t); }).map(function (t) { return "<tr><td>" + TEAMS[t] + "</td>" + ms.map(function (m) { return "<td class=r>" + fmt(sumField(id, t, m, "o")) + "</td>"; }).join("") + "</tr>"; }).join("") + "</tbody></table></div>" +
      '<div class="ch"><b>기록</b><span class="sub" id="hcount">불러오는 중…</span></div><div id="hist" class="tbl"></div>' +
      '<div class="mf">' + (canEdit() ? '<button class="btn" data-a="edit">품목 수정</button><span class="grow"></span><button class="btn" data-a="out">− 사용</button><button class="btn pri" data-a="in">+ 입고</button>' : '<span class="grow"></span><button class="btn" data-close>닫기</button>') + "</div>", function (box) {
      box.addEventListener("click", function (e) {
        var b = e.target.closest("button"); if (!b) return;
        if (b.hasAttribute("data-close")) closeModal();
        else if (b.dataset.a === "edit") itemForm(id);
        else if (b.dataset.a === "in" || b.dataset.a === "out") txForm({ type: b.dataset.a, item: id });
        else if (b.dataset.txid) { var t = (box._hist || []).filter(function (x) { return x.id === b.dataset.txid; })[0]; if (t) txForm({ old: t }); }
      });
      DB.getQuery("inv_tx", [["item", "==", id]]).then(function (docs) {
        var list = docs.map(function (d) { var t = d.data; t.id = d.id; return t; }).sort(function (a, b) { return (b.date || "").localeCompare(a.date || "") || (b.ts || 0) - (a.ts || 0); });
        box._hist = list;
        var c = box.querySelector("#hcount"); if (!c) return;
        c.textContent = list.length + "건 (최근 순)";
        box.querySelector("#hist").innerHTML = "<table><thead><tr><th>날짜</th><th>종류</th><th>팀</th><th class=r>수량</th><th class=r>개당 단가</th><th>담당·메모</th><th></th></tr></thead><tbody>" + list.slice(0, 60).map(function (t) {
          var sign = t.type === "out" || t.type === "ret" || ((t.type === "adj" || t.type === "brw") && t.qty < 0) ? "−" : "+";
          return "<tr" + (t.nostock ? ' class="dim"' : "") + "><td class=nowrap>" + esc(t.date) + '</td><td><span class="ty ty-' + t.type + '">' + TYPES[t.type] + (t.status === "ordered" ? "(주문)" : "") + "</span></td><td>" + TEAMS[t.team] + "</td><td class=r>" + sign + fmt(Math.abs(t.qty)) + "</td><td class=r>" + (t.unit ? fmt(t.unit) + priceChange(t) : "") + "</td><td>" + esc([t.vendor && t.type === "in" ? t.vendor : "", t.by, t.note].filter(Boolean).join(" · ")) + "</td><td>" +
            (canEdit() && t.type !== "open" ? '<button class="btn sm" data-txid="' + t.id + '">수정</button>' : "") + "</td></tr>";
        }).join("") + "</tbody></table>";
      }, function (e) { var c = box.querySelector("#hcount"); if (c) c.textContent = "기록을 불러오지 못했습니다."; });
    });
  }

  // 품목 추가/수정
  function itemForm(id) {
    if (!canEdit()) return;
    var it = id ? JSON.parse(JSON.stringify(S.items[id])) : { cat: S.itemF.cat || "소모품", sub: "", active: true, teams: { n: S.team !== "s", s: S.team === "s" }, min: { n: null, s: null }, price: 0 };
    var opt = function (list, cur, blank) { return (blank ? '<option value="">' + blank + "</option>" : "") + list.map(function (c) { return "<option" + (c === cur ? " selected" : "") + ">" + c + "</option>"; }).join(""); };
    var vendors = {}; itemList().forEach(function (x) { if (x.vendor) vendors[x.vendor] = 1; });
    openModal('<form id="itf"><div class="mh"><b>' + (id ? "품목 수정 · " + esc(it.code) : "새 품목") + '</b><button type="button" class="x" data-close>×</button></div>' +
      '<div class="row2"><div class="fg"><label>카테고리</label><select class="inp" name="cat">' + opt(CATS, it.cat) + '</select></div><div class="fg"><label>세부 카테고리 (매출 분류)</label><select class="inp" name="sub">' + opt(SALES, it.sub, "없음") + "</select></div></div>" +
      '<div class="sub" id="codeinfo"></div>' +
      '<div class="fg"><label>품목명</label><input class="inp" name="name" value="' + esc(it.name || "") + '" required autofocus></div><div class="sub" id="dupinfo"></div>' +
      '<div class="row2"><div class="fg"><label>거래처</label><input class="inp" name="vendor" list="vendorlist" value="' + esc(it.vendor || "") + '"><datalist id="vendorlist">' + Object.keys(vendors).sort().map(function (v) { return '<option value="' + esc(v) + '">'; }).join("") + '</datalist></div><div class="fg"><label>최신 단가 (VAT 제외)</label><input class="inp" name="price" inputmode="numeric" value="' + esc(it.price ? fmt(it.price) : "") + '"></div></div>' +
      '<div class="row2"><div class="fg"><label>규격</label><input class="inp" name="spec" value="' + esc(it.spec || "") + '" placeholder="예: 100U/Vial"></div><div class="fg"><label>단위 (재고를 세는 단위)</label><input class="inp" name="unit" value="' + esc(it.unit || "") + '" placeholder="예: Vial, EA, BOX"></div></div>' +
      '<div class="fg"><label>사용 팀</label><label class="chk"><input type="checkbox" name="tn"' + (it.teams.n ? " checked" : "") + '> 간호</label> <label class="chk"><input type="checkbox" name="ts"' + (it.teams.s ? " checked" : "") + "> 피부</label></div>" +
      '<div class="row2"><div class="fg"><label>적정재고 직접 지정 · 간호</label><input class="inp" name="mn" inputmode="numeric" value="' + esc(it.min && it.min.n !== null && it.min.n !== undefined ? it.min.n : "") + '" placeholder="비우면 자동"></div><div class="fg"><label>적정재고 직접 지정 · 피부</label><input class="inp" name="ms" inputmode="numeric" value="' + esc(it.min && it.min.s !== null && it.min.s !== undefined ? it.min.s : "") + '" placeholder="비우면 자동"></div></div>' +
      '<div class="fg"><label>비고</label><input class="inp" name="note" value="' + esc(it.note || "") + '" placeholder="예: 100Vial 이상 주문 시 최저가"></div>' +
      '<label class="chk"><input type="checkbox" name="active"' + (it.active !== false ? " checked" : "") + "> 사용 중 (끄면 목록·주문에서 숨김, 기록은 남음)</label>" +
      '<div class="err" id="iterr"></div><div class="mf"><span class="grow"></span><button type="button" class="btn" data-close>취소</button><button class="btn pri">저장</button></div></form>', function (box) {
      var f = box.querySelector("#itf");
      function codeInfo() {
        var c = f.cat.value, el = box.querySelector("#codeinfo");
        if (!id) el.textContent = "품목코드는 저장할 때 자동으로 붙습니다 (" + PREFIX[c] + "로 시작).";
        else if (c !== it.cat) el.innerHTML = '<label class="chk"><input type="checkbox" name="recode" checked> 카테고리에 맞게 새 코드(' + PREFIX[c] + "…)로 바꾸기 — 기존 기록은 그대로 이 품목에 연결됩니다</label>";
        else el.textContent = "";
      }
      function dup() {
        var n = f.name.value.trim().replace(/\s+/g, "").toLowerCase(), el = box.querySelector("#dupinfo");
        var d = n && itemList().filter(function (x) { return x.id !== id && x.name.replace(/\s+/g, "").toLowerCase() === n; })[0];
        el.innerHTML = d ? '<span class="red">같은 이름의 품목이 이미 있습니다: ' + esc(d.code) + "</span>" : "";
      }
      f.cat.addEventListener("change", codeInfo); f.name.addEventListener("input", dup); codeInfo();
      box.addEventListener("click", function (e) { if (e.target.closest("[data-close]")) closeModal(); });
      f.addEventListener("submit", function (e) {
        e.preventDefault();
        var n = {
          cat: f.cat.value, sub: f.sub.value, name: f.name.value.trim(), vendor: f.vendor.value.trim(), price: num(f.price.value) || 0,
          spec: f.spec.value.trim(), unit: f.unit.value.trim(), note: f.note.value.trim(), active: f.active.checked,
          teams: { n: f.tn.checked, s: f.ts.checked }, min: { n: num(f.mn.value), s: num(f.ms.value) }
        };
        if (!n.name) { box.querySelector("#iterr").textContent = "품목명을 입력해 주세요."; return; }
        if (!n.teams.n && !n.teams.s) { box.querySelector("#iterr").textContent = "사용 팀을 하나 이상 골라 주세요."; return; }
        var needCode = !id || (f.recode && f.recode.checked && n.cat !== it.cat);
        var iid = id || "i" + DB.newId().slice(0, 12);
        var p;
        if (needCode) {
          p = DB.transact("inv/items", function (doc) {
            var pre = PREFIX[n.cat], seq = (doc && doc.seq) || {}, mx = seq[pre] || 0, all = (doc && doc.it) || {};
            Object.keys(all).forEach(function (k) { var m = String(all[k].code || "").match(/^([A-Z]+)(\d+)$/); if (m && m[1] === pre) mx = Math.max(mx, +m[2]); });
            var next = mx + 1; n.code = pre + ("000" + next).slice(-4);
            var d = {}; d["it." + iid] = n; d["seq." + pre] = next;
            return { ops: [{ op: "merge", path: "inv/items", data: d }], result: n.code };
          });
        } else {
          n.code = it.code;
          var d = {}; d["it." + iid] = n;
          p = DB.commit([{ op: "merge", path: "inv/items", data: d }]).then(function () { return n.code; });
        }
        p.then(function (code) { closeModal(); toast((id ? "수정했습니다" : "추가했습니다") + " · " + code); }, fail);
      });
    });
  }

  // ---------------- 실사 저장 ----------------
  function saveCount() {
    var C = S.count, team = C.team, list = [];
    Object.keys(C.v).forEach(function (id) {
      var v = num(C.v[id]); if (v === null || !S.items[id]) return;
      var d = v - stockOf(id, team); if (Math.abs(d) < 1e-9) return;
      if (d < 0 && C.asUse) list.push({ type: "out", team: team, item: id, qty: -d, date: C.date, cost: S.items[id].price || 0, by: myName(), note: "재고 실사 (" + C.date + ")", status: "done" });
      else list.push({ type: "adj", team: team, item: id, qty: d, date: C.date, by: myName(), note: "재고 실사 차이 (" + C.date + ")", status: "done" });
    });
    if (!list.length) { if (confirm("전산 재고와 모두 일치합니다. 입력 내용을 지울까요?")) clearCount(); return; }
    if (!confirm(TEAMS[team] + "팀 " + list.length + "개 품목의 차이를 기록합니다. 저장할까요?")) return;
    saveMany(list).then(function () { toast("실사 저장 완료 · " + list.length + "건 기록"); clearCount(); }, fail);
  }
  function clearCount() { var t = S.count.team; S.count = { team: t, date: today(), v: {}, asUse: true, q: "", onlyLeft: false }; store("count-" + t, null); render(); }

  // ---------------- 주문 ----------------
  function orderLines(vendor) {
    return orderCandidates(S.team).filter(function (r) { return (r.it.vendor || "거래처 미지정") === vendor; })
      .map(function (r) { var s = S.orderSel[r.it.id + "_" + r.team] || {}; return { r: r, on: s.on !== false, qty: num(s.qty) }; })
      .filter(function (l) { return l.on && l.qty > 0; });
  }
  function copyOrder(vendor) {
    var lines = orderLines(vendor);
    if (!lines.length) return toast("선택된 품목이 없습니다.", true);
    var txt = "[" + vendor + "] 주문 부탁드립니다.\n" + lines.map(function (l) { return "- " + l.r.it.name + (l.r.it.spec ? " (" + l.r.it.spec + ")" : "") + " " + fmt(l.qty) + (l.r.it.unit || "개"); }).join("\n");
    var done = function () { toast("복사했습니다. 카톡이나 문자에 붙여 넣으세요."); };
    if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(txt).then(done, function () { prompt("아래 내용을 복사해 주세요", txt); });
    else prompt("아래 내용을 복사해 주세요", txt);
  }
  function saveOrder(vendor) {
    var lines = orderLines(vendor);
    if (!lines.length) return toast("선택된 품목이 없습니다.", true);
    if (!confirm(vendor + " " + lines.length + "개 품목을 ‘주문함’으로 기록할까요? 물건이 오면 기록 탭에서 ‘입고 확인’을 눌러 주세요.")) return;
    var list = lines.map(function (l) { return { type: "in", status: "ordered", team: l.r.team, item: l.r.it.id, qty: l.qty, date: today(), odate: today(), vendor: vendor, by: myName(), note: "주문 목록에서 기록" }; });
    saveMany(list).then(function () { lines.forEach(function (l) { delete S.orderSel[l.r.it.id + "_" + l.r.team]; }); toast("주문 기록 완료 · " + list.length + "건"); }, fail);
  }

  // ---------------- 엑셀 (가져오기 / 내려받기) ----------------
  function loadXLSX() {
    if (window.XLSX) return Promise.resolve(window.XLSX);
    return new Promise(function (ok, no) {
      var s = document.createElement("script"); s.src = XLSX_URL;
      s.onload = function () { ok(window.XLSX); }; s.onerror = function () { no(new Error("엑셀 도구를 불러오지 못했습니다. 인터넷 연결을 확인해 주세요.")); };
      document.head.appendChild(s);
    });
  }
  function setImp(h) { S.impHtml = h; render(); }
  function importFile(file) {
    setImp('<p class="sub">파일을 읽는 중…</p>');
    var year = +$("#impyear").value || new Date().getFullYear();
    loadXLSX().then(function (X) {
      return file.arrayBuffer().then(function (buf) { return X.read(buf, { type: "array" }); }).then(function (wb) { return InvImport.parse(X, wb, { year: year }); });
    }).then(function (r) {
      var R = r.report, has = Object.keys(S.items).length;
      S.impData = r;
      var teamRows = Object.keys(R.teams).map(function (t) { var x = R.teams[t]; return "<li>" + TEAMS[t] + ": 월간표 " + x.rows + "개 품목 · 엑셀 마지막 달 재고 합계 " + fmt(x.lastStock) + " → 사이트 재고 합계 " + fmt(x.siteStock) + (x.siteStock !== x.lastStock ? " <span class=sub>(차이는 월간표에 아직 안 들어간 이번 달 입고, 월간표에 없는 품목의 입고)</span>" : "") + "</li>"; }).join("");
      setImp('<div class="card inner"><b>읽은 내용</b><ul><li>품목 ' + R.items + "개</li><li>입고기록 " + R.receipts + "건 (그중 " + year + "년 이전 " + R.receiptsHistory + "건, 품목리스트에 없는 물건 " + R.receiptsNoItem + "건은 기록만)</li>" +
        "<li>기초재고 " + R.opens + "건 · 월별 사용 " + R.outs + "건 · 입고 차이 보정 " + R.adjusts + "건</li>" + teamRows + "</ul>" +
        (R.warnings.length ? '<details><summary>건너뛴 줄 ' + R.warnings.length + "개 보기</summary><ul class=sub>" + R.warnings.map(function (w) { return "<li>" + esc(w) + "</li>"; }).join("") + "</ul></details>" : "") +
        (has ? '<p class="red">이미 사이트에 품목 ' + has + "개가 있습니다. 가져오면 <b>사이트의 기존 품목·재고·기록을 모두 지우고</b> 엑셀 내용으로 바꿉니다. 먼저 백업을 내려받아 두세요.</p>" : "") +
        '<button class="btn pri" data-act="imp-go" data-has="' + (has ? 1 : 0) + '">' + (has ? "모두 지우고 가져오기" : "가져오기") + "</button></div>");
    }).catch(function (e) { setImp('<p class="red">' + esc(e.message || e) + "</p>"); });
  }
  function runImport(has) {
    var r = S.impData; if (!r) return;
    if (has && !confirm("정말 기존 데이터를 모두 지우고 엑셀 내용으로 바꿀까요? 되돌릴 수 없습니다.")) return;
    S.impData = null;
    setImp('<p class="sub"><b>옮기는 중…</b> 1~2분 걸릴 수 있습니다. 창을 닫지 마세요.</p>');
    doImport(r).then(function () { S.sums = {}; startData(); setImp('<p class="blue"><b>가져오기 완료!</b> 재고 탭에서 확인해 보세요.</p>'); toast("가져오기 완료"); },
      function (e) { fail(e); setImp('<p class="red">중간에 멈췄습니다. 파일을 다시 골라 시도해 주세요.</p>'); });
  }
  function wipeAll() {
    return DB.getQuery("inv_tx", []).then(function (docs) {
      var paths = docs.map(function (d) { return "inv_tx/" + d.id; });
      var months = {}; docs.forEach(function (d) { if (d.data.date) months[d.data.date.slice(0, 7)] = 1; });
      Object.keys(S.sums).forEach(function (m) { months[m] = 1; });
      Object.keys(months).forEach(function (m) { paths.push("inv_sum/" + m); });
      paths.push("inv/stock", "inv/items");
      var p = Promise.resolve();
      for (var i = 0; i < paths.length; i += 450) (function (ch) { p = p.then(function () { return DB.commit(ch.map(function (x) { return { op: "delete", path: x }; })); }); })(paths.slice(i, i + 450));
      return p;
    });
  }
  function doImport(r) {
    var idMap = r.items;
    return wipeAll().then(function () {
      return DB.commit([{ op: "set", path: "inv/items", data: { it: idMap, seq: r.seq } }]);
    }).then(function () {
      // 사용(출고)의 원가는 그 품목의 최신 단가로
      return saveMany(r.tx);
    });
  }
  function exportAll() {
    toast("엑셀 파일을 만드는 중…");
    Promise.all([loadXLSX(), DB.getQuery("inv_tx", [])]).then(function (a) {
      var X = a[0], txs = a[1].map(function (d) { return d.data; });
      var items = itemList().sort(function (a, b) { return CATS.indexOf(a.cat) - CATS.indexOf(b.cat) || byCode(a, b); });
      var wb = X.utils.book_new();
      var s1 = [["카테고리", "세부 카테고리", "품목코드", "거래처명", "품목명", "규격", "단위", "최신 단가(VAT 제외)", "사용여부", "간호 재고", "피부 재고", "간호 적정", "피부 적정", "비고"]].concat(items.map(function (it) {
        return [it.cat, it.sub || "", it.code, it.vendor || "", it.name, it.spec || "", it.unit || "", it.price || 0, it.active === false ? "N" : "Y", stockOf(it.id, "n"), stockOf(it.id, "s"), info(it, "n").target, info(it, "s").target, it.note || ""];
      }));
      X.utils.book_append_sheet(wb, X.utils.aoa_to_sheet(s1), "품목·현재재고");
      var s2 = [["날짜", "종류", "상태", "팀", "품목코드", "품목명", "수량", "거래금액(VAT포함)", "개당단가(VAT제외)", "사용원가(개당)", "거래처/상대", "주문일", "담당/주문자", "확인자", "로트", "유효기간", "메모"]].concat(
        txs.sort(function (a, b) { return (a.date || "").localeCompare(b.date || ""); }).map(function (t) {
          var it = S.items[t.item] || {};
          return [t.date, TYPES[t.type], t.status === "ordered" ? "주문(미입고)" : t.nostock ? "기록만" : "", TEAMS[t.team] || "", it.code || "", it.name || t.iname || "", t.qty, t.amt || "", t.unit || "", t.cost || "", t.vendor || "", t.odate || "", t.by || "", t.chk || "", t.lot || "", t.exp || "", t.note || ""];
        }));
      X.utils.book_append_sheet(wb, X.utils.aoa_to_sheet(s2), "입출고기록");
      // 월별 입고/사용 (팀별, 기존 월간재고현황 모양)
      var byMonth = {};
      txs.forEach(function (t) {
        if (t.nostock || !t.item || (t.type === "in" && t.status !== "done")) return;
        var y = (t.date || "").slice(0, 4), m = +(t.date || "").slice(5, 7), k = t.team + "|" + y + "|" + t.item;
        var r = byMonth[k] = byMonth[k] || { i: {}, o: {} };
        if (t.type === "in") r.i[m] = (r.i[m] || 0) + t.qty; else if (t.type === "ret") r.i[m] = (r.i[m] || 0) - t.qty; else if (t.type === "out") r.o[m] = (r.o[m] || 0) + t.qty;
      });
      var years = {}; Object.keys(byMonth).forEach(function (k) { years[k.split("|")[1]] = 1; });
      Object.keys(years).sort().reverse().slice(0, 2).forEach(function (y) {
        ["n", "s"].forEach(function (team) {
          var head = ["품목코드", "품목명"]; for (var m = 1; m <= 12; m++) head.push(m + "월입고", m + "월사용");
          var rows = [head];
          items.forEach(function (it) {
            var r = byMonth[team + "|" + y + "|" + it.id]; if (!r) return;
            var row = [it.code, it.name]; for (var m2 = 1; m2 <= 12; m2++) row.push(r.i[m2] || 0, r.o[m2] || 0);
            rows.push(row);
          });
          X.utils.book_append_sheet(wb, X.utils.aoa_to_sheet(rows), TEAMS[team] + "_" + y + "_월별");
        });
      });
      X.writeFile(wb, "재고관리_백업_" + today() + ".xlsx");
    }).catch(fail);
  }

  // ---------------- 이벤트 ----------------
  function setPath(path, v) { var p = path.split("."), o = S; for (var i = 0; i < p.length - 1; i++) o = o[p[i]]; o[p[p.length - 1]] = v; }
  document.addEventListener("click", function (e) {
    var b = e.target.closest("[data-act]"); if (!b || b.closest("#modal")) return;
    var a = b.dataset.act, v = b.dataset.v;
    if (a === "goto") go(b.dataset.tab);
    else if (a === "team") setTeam(b.dataset.team);
    else if (a === "fst") { S.f.st = S.f.st === v ? "" : v; render(); }
    else if (a === "fcat") { S.f.cat = v; render(); }
    else if (a === "item") itemDetail(b.dataset.id);
    else if (a === "item-new") itemForm(null);
    else if (a === "item-edit") itemForm(b.dataset.id);
    else if (a === "add-in") txForm({ type: "in" });
    else if (a === "add-out") txForm({ type: "out" });
    else if (a === "txm") { S.txMonth = addMonths(S.txMonth, +v); listenMonthTx(); render(); }
    else if (a === "tx-edit") {
      var t = (S.monthTx || []).concat(S.pending).filter(function (x) { return x.id === b.dataset.id; })[0];
      if (t) txForm({ old: t });
    }
    else if (a === "recv") { var p = S.pending.filter(function (x) { return x.id === b.dataset.id; })[0]; if (p) recvForm(p); }
    else if (a === "exp-done") {
      var x = S.expiring.filter(function (t) { return t.id === b.dataset.id; })[0];
      if (x && confirm("‘" + itemName(x) + "’ (" + x.exp + ") 묶음을 다 쓰거나 정리했다고 표시할까요? 목록에서 사라집니다.")) { var d = {}; d.expDone = true; DB.commit([{ op: "merge", path: "inv_tx/" + x.id, data: d }]).then(function () { toast("정리 표시했습니다."); }, fail); }
    }
    else if (a === "ord-on") { S.orderSel[v].on = b.checked; render(); }
    else if (a === "ord-copy") copyOrder(v);
    else if (a === "ord-save") saveOrder(v);
    else if (a === "cnt-save") saveCount();
    else if (a === "cnt-clear") { if (confirm("실사 입력 내용을 지울까요?")) clearCount(); }
    else if (a === "repy") { S.repYear += +v; render(); }
    else if (a === "rept") { S.repTeam = v; render(); }
    else if (a === "export") exportAll();
    else if (a === "imp-go") runImport(b.dataset.has === "1");
    else if (a === "save-name") { store("name", $("#myname").value.trim()); toast("저장했습니다."); }
    else if (a === "demo-reset") { if (confirm("체험 데이터를 모두 지울까요?")) { DB.reset(); S.sums = {}; startData(); } }
  });
  document.addEventListener("input", function (e) {
    var el = e.target; if (el.closest("#modal")) return;
    if (el.dataset.bind && el.type !== "checkbox" && el.tagName === "INPUT") { setPath(el.dataset.bind, el.value); render(); }
    else if (el.dataset.cv) { S.count.v[el.dataset.cv] = el.value; store("count-" + S.count.team, S.count); render(); }
    else if (el.dataset.cnt === "q") { S.count.q = el.value; render(); }
    else if (el.dataset.act === "ord-qty") { S.orderSel[el.dataset.v].qty = el.value; clearTimeout(el._t); el._t = setTimeout(render, 400); }
  });
  document.addEventListener("toggle", function (e) { if (e.target.id === "repdet") S.repOpen = e.target.open; }, true);
  document.addEventListener("change", function (e) {
    var el = e.target; if (el.closest("#modal")) return;
    if (el.dataset.bind && (el.type === "checkbox" || el.tagName === "SELECT")) { setPath(el.dataset.bind, el.type === "checkbox" ? el.checked : el.value); render(); }
    else if (el.dataset.cnt === "date") { S.count.date = el.value; store("count-" + S.count.team, S.count); }
    else if (el.dataset.cnt === "asUse" || el.dataset.cnt === "onlyLeft") { S.count[el.dataset.cnt] = el.checked; store("count-" + S.count.team, S.count); render(); }
    else if (el.id === "impfile" && el.files[0]) importFile(el.files[0]);
    else if (el.dataset.sale) {
      var val = num(el.value) || 0, ym = S.repMonth, d = {};
      if (el.dataset.sale === "__total") d[ym + ".total"] = val; else d[ym + ".c." + el.dataset.sale] = val;
      DB.commit([{ op: "merge", path: "inv/sales", data: d }]).then(function () { toast("매출 저장"); }, fail);
    }
  });
  $("#modal").addEventListener("mousedown", function (e) { if (e.target.id === "modal") $("#modal")._down = true; });
  $("#modal").addEventListener("click", function (e) { if (e.target.id === "modal" && $("#modal")._down) closeModal(); $("#modal")._down = false; });
  document.addEventListener("keydown", function (e) { if (e.key === "Escape" && !$("#modal").hidden) closeModal(); });

  function go(tab) { S.tab = tab; if (tab === "tx" && !txUnsub) listenMonthTx(); render(); window.scrollTo(0, 0); }
  function setTeam(t) { S.team = t; store("team", t); render(); }
  $$(".tab").forEach(function (b) { b.addEventListener("click", function () { go(b.dataset.tab); }); });
  $$("#teamsw button").forEach(function (b) { b.addEventListener("click", function () { setTeam(b.dataset.team); }); });
  $("#fab-in").addEventListener("click", function () { txForm({ type: "in" }); });
  $("#fab-out").addEventListener("click", function () { txForm({ type: "out" }); });

  // ---------------- 로그인 ----------------
  function showLogin(on) { $("#login").style.display = on ? "flex" : "none"; $("#logout").hidden = on || DB.demo; if (on) setTimeout(function () { $("#lpw").focus(); }, 0); }
  DB.start(function (u) {
    S.user = u;
    if (u) { showLogin(false); startData(); }
    else { stopData(); S.items = {}; S.loaded = { items: false, stock: false }; setStatus("로그인이 필요합니다."); showLogin(true); render(); }
  }, function (msg) { setStatus(msg); S.fatal = msg; render(); });
  $("#lform").addEventListener("submit", function (e) {
    e.preventDefault();
    var pw = $("#lpw").value, er = $("#lerr"); er.textContent = ""; if (!pw) return;
    DB.login(pw).then(function () { $("#lpw").value = ""; }, function (err) {
      var c = err && err.code || "";
      er.textContent = c.indexOf("too-many") >= 0 ? "시도가 너무 많습니다. 잠시 후 다시 해 주세요." : c.indexOf("network") >= 0 ? "인터넷 연결을 확인해 주세요." : "비밀번호가 맞지 않습니다.";
    });
  });
  $("#logout").addEventListener("click", function () { if (confirm("이 기기에서 로그아웃할까요? ")) DB.logout(); });
  if (DB.demo) document.body.classList.add("demo");
  render();

  // 테스트용
  window.__inv = { S: S, info: info };
})();
