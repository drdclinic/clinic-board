/*
 * 기존 "재고관리" 구글시트(엑셀로 내려받은 파일)를 읽어 사이트 데이터로 바꾸는 부분.
 * 열 위치를 고정하지 않고, 3행 근처의 제목(품목명, 수량 …)을 찾아서 읽습니다.
 * 브라우저와 Node(테스트) 양쪽에서 씁니다.
 */
(function (root) {
  "use strict";

  var TEAMS = { n: "간호", s: "피부" };

  function clean(v) {
    if (v === null || v === undefined) return "";
    return String(v).replace(/\s+/g, " ").trim();
  }
  function key(v) { return clean(v).replace(/\s+/g, "").toLowerCase(); }
  function num(v) {
    if (typeof v === "number") return isFinite(v) ? v : null;
    var s = clean(v).replace(/[,원₩\s]/g, "");
    if (!s) return null;
    var n = Number(s);
    return isFinite(n) ? n : null;
  }
  function pad(n) { return (n < 10 ? "0" : "") + n; }
  // 엑셀 날짜(일련번호/문자열/Date) → "YYYY-MM-DD"
  function ymd(v) {
    if (v === null || v === undefined || v === "") return "";
    if (v instanceof Date && !isNaN(v)) return v.getFullYear() + "-" + pad(v.getMonth() + 1) + "-" + pad(v.getDate());
    if (typeof v === "number" && v > 20000 && v < 80000) {
      var d = new Date(Math.round((v - 25569) * 86400000));
      return d.getUTCFullYear() + "-" + pad(d.getUTCMonth() + 1) + "-" + pad(d.getUTCDate());
    }
    var m = clean(v).match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
    if (m) return m[1] + "-" + pad(+m[2]) + "-" + pad(+m[3]);
    return "";
  }
  function daysBetween(a, b) { return Math.round((Date.parse(b + "T00:00:00Z") - Date.parse(a + "T00:00:00Z")) / 86400000); }
  function lastDay(y, m) { return new Date(Date.UTC(y, m, 0)).getUTCDate(); }

  function rows(XLSX, wb, name) {
    var real = null;
    wb.SheetNames.forEach(function (n) { if (n.trim() === name) real = n; });
    if (!real) return null;
    return XLSX.utils.sheet_to_json(wb.Sheets[real], { header: 1, raw: true, defval: null, blankrows: true });
  }
  // 제목 행 찾기: needles 가 모두 들어 있는 첫 행
  function findHeader(data, needles) {
    for (var r = 0; r < Math.min(data.length, 10); r++) {
      var row = data[r] || [], map = {};
      row.forEach(function (c, i) { var k = key(c); if (k && !(k in map)) map[k] = i; });
      var ok = needles.every(function (n) { return Object.keys(map).some(function (k) { return k.indexOf(key(n)) === 0; }); });
      if (ok) return { row: r, map: map };
    }
    return null;
  }
  function col(h, label) {
    var k = key(label);
    if (k in h.map) return h.map[k];
    for (var m in h.map) if (m.indexOf(k) === 0) return h.map[m];
    return -1;
  }

  var CAT_PREFIX = { "보톡스": "B", "필러": "F", "리프팅": "L", "스킨부스터": "S", "콜라겐볼륨": "V", "약품": "D", "소모품": "M", "화장품": "C" };
  function catName(v) { return clean(v).replace(/^\d+\s*[.)]\s*/, ""); }

  function randId(prefix) {
    var s = "", c = "abcdefghijkmnpqrstuvwxyz23456789";
    for (var i = 0; i < 10; i++) s += c.charAt(Math.floor(Math.random() * c.length));
    return prefix + s;
  }

  /**
   * opts.year: 월간재고현황이 몇 년도 표인지 (기본: 오늘 연도)
   * 결과: { items:{id:item}, seq:{prefix:n}, tx:[...], stock:{id:{n,s}}, report:{...} }
   */
  function parse(XLSX, wb, opts) {
    opts = opts || {};
    var year = opts.year || new Date().getFullYear();
    var todayStr = opts.today || ymd(new Date());
    var report = { warnings: [], items: 0, receipts: 0, receiptsHistory: 0, receiptsNoItem: 0, outs: 0, opens: 0, adjusts: 0, teams: {} };
    var items = {}, byCode = {}, byName = {}, seq = {};

    // ---------- 1) 품목리스트 ----------
    var d = rows(XLSX, wb, "품목리스트");
    if (!d) throw new Error("'품목리스트' 시트를 찾지 못했습니다. 기존 재고관리 파일이 맞는지 확인해 주세요.");
    var h = findHeader(d, ["카테고리", "품목명"]);
    if (!h) throw new Error("'품목리스트' 시트에서 제목 줄(카테고리, 품목명)을 찾지 못했습니다.");
    var C = { cat: col(h, "카테고리"), sub: col(h, "세부카테고리"), code: col(h, "품목코드"), vendor: col(h, "거래처명"), name: col(h, "품목명"),
      spec: col(h, "규격"), unit: col(h, "단위"), price: col(h, "최신단가"), active: col(h, "사용여부"), note: col(h, "비고") };
    // 옛 스크립트가 쓰던 "카테고리:번호" 기록(L3 등)도 읽어서 번호가 겹치지 않게 함
    (d[h.row] || []).forEach(function (c) {
      clean(c).split(",").forEach(function (part) {
        var p = part.split(":");
        if (p.length === 2) {
          var pre = CAT_PREFIX[catName(p[0])], n = parseInt(p[1], 10);
          if (pre && !isNaN(n)) seq[pre] = Math.max(seq[pre] || 0, n);
        }
      });
    });
    function g(row, i) { return i < 0 ? null : row[i]; }
    for (var r = h.row + 1; r < d.length; r++) {
      var row = d[r] || [];
      var name = clean(g(row, C.name));
      if (!name) continue;
      var cat = catName(g(row, C.cat)) || "소모품";
      var code = clean(g(row, C.code)).toUpperCase();
      var pre = CAT_PREFIX[cat] || "X";
      var m = code.match(/^([A-Z]+)(\d+)$/);
      if (m) seq[m[1]] = Math.max(seq[m[1]] || 0, parseInt(m[2], 10));
      var sub = clean(g(row, C.sub));
      if (sub.toLowerCase() === "x") sub = "";
      var it = {
        code: code, cat: cat, sub: sub, vendor: clean(g(row, C.vendor)), name: name,
        spec: clean(g(row, C.spec)), unit: clean(g(row, C.unit)), price: num(g(row, C.price)) || 0,
        active: clean(g(row, C.active)).toUpperCase() !== "N", note: clean(g(row, C.note)),
        teams: { n: false, s: false }, min: { n: null, s: null }
      };
      var id = randId("i");
      items[id] = it;
      if (code) byCode[code] = id;
      if (!byName[key(name)]) byName[key(name)] = id;
      report.items++;
    }
    // 코드가 비어 있는 품목은 새 번호 부여
    Object.keys(items).forEach(function (id) {
      var it = items[id];
      if (it.code) return;
      var p = CAT_PREFIX[it.cat] || "X";
      seq[p] = (seq[p] || 0) + 1;
      it.code = p + ("000" + seq[p]).slice(-4);
      byCode[it.code] = id;
    });

    function findItem(code, name) {
      code = clean(code).toUpperCase();
      if (code && byCode[code]) return byCode[code];
      var k = key(name);
      return k && byName[k] ? byName[k] : null;
    }

    var tx = [], stock = {};
    function bump(id, team, q) {
      if (!stock[id]) stock[id] = { n: 0, s: 0 };
      stock[id][team] += q;
    }
    // 이 해(year) 월별 입고 수량 (입고기록 기준) → 월간표와 비교
    var recvByMonth = {}; // id|team|m -> qty

    // ---------- 2) 팀별 입고기록 ----------
    Object.keys(TEAMS).forEach(function (team) {
      var sheet = TEAMS[team] + "_입고기록";
      var d2 = rows(XLSX, wb, sheet);
      if (!d2) { report.warnings.push("'" + sheet + "' 시트가 없어 건너뛰었습니다."); return; }
      var h2 = findHeader(d2, ["품목명", "수량"]);
      if (!h2) { report.warnings.push("'" + sheet + "' 제목 줄을 찾지 못해 건너뛰었습니다."); return; }
      var K = { odate: col(h2, "주문일"), code: col(h2, "품목코드"), vendor: col(h2, "거래처명"), name: col(h2, "품목명"), qty: col(h2, "수량"),
        amt: col(h2, "거래금액"), by: col(h2, "주문자"), rdate: col(h2, "입고일"), chk: col(h2, "확인자"), note: col(h2, "비고") };
      for (var r2 = h2.row + 1; r2 < d2.length; r2++) {
        var row2 = d2[r2] || [];
        var nm = clean(g(row2, K.name));
        if (!nm) continue;
        var q = num(g(row2, K.qty));
        if (q === null || q === 0) { report.warnings.push(sheet + " " + (r2 + 1) + "행 '" + nm + "': 수량이 없어 건너뛰었습니다."); continue; }
        var odate = ymd(g(row2, K.odate)), rdate = ymd(g(row2, K.rdate));
        // 주문일·입고일 연도 오타 보정 (예: 2025-12-24 주문인데 입고일을 2026-12-30으로 적은 경우)
        //  - 입고일이 오늘보다 뒤면 입고일 연도가 틀린 것, 아니면 주문일 연도가 틀린 것으로 봄
        if (odate && rdate && daysBetween(odate, rdate) > 200) {
          var future = rdate > todayStr;
          var fixed = future ? odate.slice(0, 4) + rdate.slice(4) : rdate.slice(0, 4) + odate.slice(4);
          var gap = future ? daysBetween(odate, fixed) : daysBetween(fixed, rdate);
          if (gap >= 0 && gap <= 60) {
            report.fixedDates = (report.fixedDates || 0) + 1;
            report.warnings.push(sheet + " " + (r2 + 1) + "행 '" + nm + "': " + (future ? "입고일 " + rdate : "주문일 " + odate) + " → " + fixed + " (연도 오타로 보고 고침)");
            if (future) rdate = fixed; else odate = fixed;
          }
        }
        var date = rdate || odate;
        if (!date) { report.warnings.push(sheet + " " + (r2 + 1) + "행 '" + nm + "': 날짜가 없어 건너뛰었습니다."); continue; }
        var amt = num(g(row2, K.amt));
        var id2 = findItem(g(row2, K.code), nm);
        var type = q < 0 ? "ret" : "in";
        var t = {
          type: type, team: team, item: id2, iname: id2 ? "" : nm, qty: Math.abs(q), date: date, odate: odate || date,
          status: "done", amt: amt !== null ? Math.abs(amt) : null,
          unit: amt ? Math.round(Math.abs(amt) / 1.1 / Math.abs(q)) : null,
          vendor: clean(g(row2, K.vendor)), by: clean(g(row2, K.by)), chk: clean(g(row2, K.chk)), note: clean(g(row2, K.note)), src: "excel"
        };
        var y = +date.slice(0, 4);
        if (!id2) { t.nostock = true; report.receiptsNoItem++; }
        else {
          items[id2].teams[team] = true;
          if (y < year) { t.nostock = true; report.receiptsHistory++; }   // 기초재고에 이미 들어 있음
          else if (y === year) {
            var k2 = id2 + "|" + team + "|" + (+date.slice(5, 7));
            recvByMonth[k2] = (recvByMonth[k2] || 0) + (type === "in" ? t.qty : -t.qty);
            bump(id2, team, type === "in" ? t.qty : -t.qty);
          } else bump(id2, team, type === "in" ? t.qty : -t.qty);
        }
        tx.push(t);
        report.receipts++;
      }
    });

    // ---------- 3) 팀별 월간재고현황 → 기초재고, 월별 사용(출고) ----------
    Object.keys(TEAMS).forEach(function (team) {
      var sheet = TEAMS[team] + "_월간재고현황";
      var d3 = rows(XLSX, wb, sheet);
      if (!d3) { report.warnings.push("'" + sheet + "' 시트가 없어 건너뛰었습니다."); return; }
      var h3 = findHeader(d3, ["품목명", "기초재고"]);
      if (!h3) { report.warnings.push("'" + sheet + "' 제목 줄을 찾지 못해 건너뛰었습니다."); return; }
      var cCode = col(h3, "품목코드"), cName = col(h3, "품목명"), cOpen = col(h3, "기초재고");
      var mc = {};
      for (var mm = 1; mm <= 12; mm++) mc[mm] = { i: col(h3, mm + "월입고"), o: col(h3, mm + "월출고"), s: col(h3, mm + "월재고") };
      var tr = report.teams[team] = { rows: 0, lastStock: 0, siteStock: 0, mismatch: [] };
      for (var r3 = h3.row + 1; r3 < d3.length; r3++) {
        var row3 = d3[r3] || [];
        var nm3 = clean(g(row3, cName));
        if (!nm3) continue;
        var id3 = findItem(g(row3, cCode), nm3);
        if (!id3) { report.warnings.push(sheet + " " + (r3 + 1) + "행 '" + nm3 + "': 품목리스트에 없어 건너뛰었습니다."); continue; }
        tr.rows++;
        items[id3].teams[team] = true;
        var open = num(g(row3, cOpen)) || 0;
        if (open) {
          tx.push({ type: "open", team: team, item: id3, qty: open, date: year + "-01-01", status: "done", note: "엑셀 기초재고", src: "excel" });
          bump(id3, team, open);
          report.opens++;
        }
        var sheetStock = open;
        for (var m3 = 1; m3 <= 12; m3++) {
          var inV = num(g(row3, mc[m3].i)), outV = num(g(row3, mc[m3].o));
          var end = year + "-" + pad(m3) + "-" + pad(lastDay(year, m3));
          if (inV !== null) {
            sheetStock += inV;
            // 월간표 입고와 입고기록 합계가 다르면 차이를 보정 기록으로 남김 (재고가 엑셀과 같아지도록)
            var diff = inV - (recvByMonth[id3 + "|" + team + "|" + m3] || 0);
            if (Math.abs(diff) > 1e-9) {
              tx.push({ type: "adj", team: team, item: id3, qty: diff, date: end, status: "done", note: "엑셀 이관: 월간표 입고(" + inV + ")와 입고기록 차이 보정", src: "excel" });
              bump(id3, team, diff);
              report.adjusts++;
            }
          }
          if (outV !== null && outV !== 0) {
            sheetStock -= outV;
            var it3 = items[id3];
            tx.push({ type: "out", team: team, item: id3, qty: outV, date: end, status: "done", cost: it3.price || 0, note: "엑셀 이관: " + m3 + "월 사용량", src: "excel" });
            bump(id3, team, -outV);
            report.outs++;
          }
        }
        tr.lastStock += sheetStock;
      }
    });
    // 엑셀 월간표에 없는 달의 입고(예: 이번 달)는 그대로 재고에 더해짐 → 보고용 합계
    Object.keys(report.teams).forEach(function (team) {
      var s = 0;
      Object.keys(stock).forEach(function (id) { s += stock[id][team] || 0; });
      report.teams[team].siteStock = s;
    });
    // 이력이 전혀 없는 품목은 팀 표시가 없으므로 간호에 기본 표시
    Object.keys(items).forEach(function (id) {
      var t = items[id].teams;
      if (!t.n && !t.s) t.n = true;
    });
    // 단가 변동(▲▼) 표시용: 같은 품목의 바로 전 입고 단가
    var last = {};
    tx.filter(function (t) { return t.type === "in" && t.item && t.unit; })
      .sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; })
      .forEach(function (t) { if (last[t.item]) t.prevUnit = last[t.item]; last[t.item] = t.unit; });
    report.tx = tx.length;
    return { items: items, seq: seq, tx: tx, stock: stock, report: report };
  }

  var api = { parse: parse, ymd: ymd, CAT_PREFIX: CAT_PREFIX };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.InvImport = api;
})(this);
