/*
 * 저장소 연결 부분.
 *  - 실제: 재고관리 전용 Firebase(Firestore) 프로젝트와 로그인 (시술 현황판과 따로)
 *  - 체험(주소 끝에 ?demo=1): 이 기기 브라우저에만 저장, 실제 데이터에 영향 없음
 *
 * 데이터 구조 (읽기 횟수를 줄이려고 큰 문서 몇 개 + 기록 문서들로 나눔)
 *  inv/items          : it.<품목id> = {code, cat, sub, vendor, name, spec, unit, price, active, note, teams, min}, seq.<접두어> = 마지막 번호
 *  inv/stock          : <품목id>.<n|s> = 현재 재고
 *  inv/sales          : <YYYY-MM> = {total, c:{분류:금액}}
 *  inv_sum/<YYYY-MM>  : <품목id>.<n|s> = {i:입고수량, o:사용수량, ia:입고금액, oa:사용원가, a:조정수량}
 *  inv_tx/<id>        : 입고·사용·반품·차용·조정 기록 한 건
 */
(function (root) {
  "use strict";

  // ===== 재고관리 전용 Firebase 설정 (시술 현황판과 따로) =====
  // Firebase 콘솔에서 재고관리용 새 프로젝트를 만들고 받은 값을 붙여넣으세요.
  var FIREBASE_CONFIG = {
    apiKey: "여기에-붙여넣기",
    authDomain: "",
    projectId: "",
    storageBucket: "",
    messagingSenderId: "",
    appId: ""
  };
  var EDIT_EMAIL = "staff@inventory.app"; // 수정용 계정 (Firebase 인증에서 만들 이메일)
  var VIEW_EMAIL = "view@inventory.app";  // 보기 전용 계정
  // ============================================================

  var INC = function (n) { return { __inc: n }; };
  var DEL = { __del: true };

  // "a.b.c": v  →  {a:{b:{c:v}}}
  function nest(flat) {
    var out = {};
    Object.keys(flat).forEach(function (k) {
      var parts = k.split("."), o = out;
      for (var i = 0; i < parts.length - 1; i++) { if (typeof o[parts[i]] !== "object" || o[parts[i]] === null || o[parts[i]].__inc !== undefined) o[parts[i]] = {}; o = o[parts[i]]; }
      o[parts[parts.length - 1]] = flat[k];
    });
    return out;
  }
  function clone(v) { return v === undefined ? undefined : JSON.parse(JSON.stringify(v)); }
  function rid() {
    var s = "", c = "abcdefghijkmnpqrstuvwxyz23456789";
    for (var i = 0; i < 16; i++) s += c.charAt(Math.floor(Math.random() * c.length));
    return s;
  }
  function match(doc, where) {
    return (where || []).every(function (w) {
      var v = doc[w[0]];
      if (w[1] === "==") return v === w[2];
      if (w[1] === "<=") return v !== undefined && v !== null && v <= w[2];
      if (w[1] === ">=") return v !== undefined && v !== null && v >= w[2];
      if (w[1] === "in") return w[2].indexOf(v) >= 0;
      return false;
    });
  }

  // ---------------- 체험용 (브라우저 저장) ----------------
  function DemoDB() {
    var KEY = "inv-demo-v1";
    var data = {};
    try { data = JSON.parse(localStorage.getItem(KEY) || "null") || root.INV_SEED || {}; } catch (e) { data = root.INV_SEED || {}; }
    var docL = [], qL = [];
    function save() { try { localStorage.setItem(KEY, JSON.stringify(data)); } catch (e) { } }
    function apply(target, obj) {
      Object.keys(obj).forEach(function (k) {
        var v = obj[k];
        if (v && v.__del) delete target[k];
        else if (v && v.__inc !== undefined) target[k] = (typeof target[k] === "number" ? target[k] : 0) + v.__inc;
        else if (v && typeof v === "object" && !Array.isArray(v)) {
          if (typeof target[k] !== "object" || target[k] === null) target[k] = {};
          apply(target[k], v);
        } else target[k] = v;
      });
    }
    function collDocs(coll) {
      var pre = coll + "/", out = [];
      Object.keys(data).forEach(function (p) { if (p.indexOf(pre) === 0 && p.slice(pre.length).indexOf("/") < 0) out.push({ id: p.slice(pre.length), data: clone(data[p]) }); });
      return out;
    }
    function notify() {
      setTimeout(function () {
        docL.forEach(function (l) { l.cb(data[l.path] ? clone(data[l.path]) : null); });
        qL.forEach(function (l) { l.cb(collDocs(l.coll).filter(function (d) { return match(d.data, l.where); })); });
      }, 0);
    }
    this.demo = true;
    this.canEdit = true;
    this.start = function (onUser) { setTimeout(function () { onUser({ email: "demo", canEdit: true }); }, 0); };
    this.login = function () { return Promise.resolve(); };
    this.logout = function () { return Promise.resolve(); };
    this.newId = function () { return rid(); };
    this.listenDoc = function (path, cb) {
      var l = { path: path, cb: cb }; docL.push(l);
      setTimeout(function () { cb(data[path] ? clone(data[path]) : null); }, 0);
      return function () { docL.splice(docL.indexOf(l), 1); };
    };
    this.listenQuery = function (coll, where, cb) {
      var l = { coll: coll, where: where, cb: cb }; qL.push(l);
      setTimeout(function () { cb(collDocs(coll).filter(function (d) { return match(d.data, where); })); }, 0);
      return function () { qL.splice(qL.indexOf(l), 1); };
    };
    this.getQuery = function (coll, where) {
      return Promise.resolve(collDocs(coll).filter(function (d) { return match(d.data, where); }));
    };
    this.getDoc = function (path) { return Promise.resolve(data[path] ? clone(data[path]) : null); };
    // ops: [{op:'set'|'merge'|'delete', path, data}]  merge 의 data 는 "a.b": 값 형태
    this.commit = function (ops) {
      ops.forEach(function (o) {
        if (o.op === "delete") delete data[o.path];
        else if (o.op === "set") { data[o.path] = {}; apply(data[o.path], clone(o.data)); }
        else { if (!data[o.path]) data[o.path] = {}; apply(data[o.path], nest(o.data)); }
      });
      save(); notify();
      return Promise.resolve();
    };
    this.transact = function (path, fn) {
      var r = fn(data[path] ? clone(data[path]) : null);
      return this.commit(r.ops).then(function () { return r.result; });
    };
    this.reset = function () { data = {}; save(); notify(); };
  }

  // ---------------- 실제 (Firebase) ----------------
  function FireDB() {
    var self = this, auth, db, FV;
    this.demo = false;
    this.canEdit = false;
    function conv(v) {
      if (v && v.__del) return FV.delete();
      if (v && v.__inc !== undefined) return FV.increment(v.__inc);
      if (v && typeof v === "object" && !Array.isArray(v)) { var o = {}; Object.keys(v).forEach(function (k) { o[k] = conv(v[k]); }); return o; }
      return v;
    }
    function ref(path) { return db.doc(path); }
    function q(coll, where) {
      var r = db.collection(coll);
      (where || []).forEach(function (w) { r = r.where(w[0], w[1], w[2]); });
      return r;
    }
    this.start = function (onUser, onError) {
      if (typeof firebase === "undefined") { onError("공유 기능을 불러오지 못했습니다. 인터넷 연결을 확인해 주세요."); return; }
      if (FIREBASE_CONFIG.apiKey.indexOf("여기에") === 0) { onError("아직 재고관리용 저장공간(Firebase)이 설정되지 않았습니다. 주소 끝에 ?demo=1 을 붙이면 체험할 수 있어요."); return; }
      if (!firebase.apps.length) firebase.initializeApp(FIREBASE_CONFIG);
      auth = firebase.auth(); db = firebase.firestore(); FV = firebase.firestore.FieldValue;
      auth.onAuthStateChanged(function (u) {
        if (u) { self.canEdit = u.email === EDIT_EMAIL; onUser({ email: u.email, canEdit: self.canEdit }); }
        else onUser(null);
      });
    };
    this.login = function (pw) {
      var bad = function (err) { var c = err && err.code || ""; return c.indexOf("invalid") >= 0 || c.indexOf("wrong-password") >= 0 || c.indexOf("user-not-found") >= 0; };
      return auth.signInWithEmailAndPassword(EDIT_EMAIL, pw).catch(function (err) { if (bad(err)) return auth.signInWithEmailAndPassword(VIEW_EMAIL, pw); throw err; });
    };
    this.logout = function () { return auth.signOut(); };
    this.newId = function () { return db.collection("inv_tx").doc().id; };
    this.listenDoc = function (path, cb, err) {
      return ref(path).onSnapshot(function (s) { cb(s.exists ? s.data() : null); }, err || function () { });
    };
    this.listenQuery = function (coll, where, cb, err) {
      return q(coll, where).onSnapshot(function (s) { cb(s.docs.map(function (d) { return { id: d.id, data: d.data() }; })); }, err || function () { });
    };
    this.getQuery = function (coll, where) {
      return q(coll, where).get().then(function (s) { return s.docs.map(function (d) { return { id: d.id, data: d.data() }; }); });
    };
    this.getDoc = function (path) { return ref(path).get().then(function (s) { return s.exists ? s.data() : null; }); };
    this.commit = function (ops) {
      var b = db.batch();
      ops.forEach(function (o) {
        if (o.op === "delete") b.delete(ref(o.path));
        else if (o.op === "set") b.set(ref(o.path), conv(o.data));
        else b.set(ref(o.path), conv(nest(o.data)), { merge: true });
      });
      return b.commit();
    };
    // fn(현재문서) → {ops, result}; 동시에 여러 명이 새 코드를 받아도 겹치지 않게 함
    this.transact = function (path, fn) {
      return db.runTransaction(function (t) {
        return t.get(ref(path)).then(function (s) {
          var r = fn(s.exists ? s.data() : null);
          r.ops.forEach(function (o) {
            if (o.op === "delete") t.delete(ref(o.path));
            else if (o.op === "set") t.set(ref(o.path), conv(o.data));
            else t.set(ref(o.path), conv(nest(o.data)), { merge: true });
          });
          return r.result;
        });
      });
    };
  }

  var demo = !!root.INV_DEMO || /[?&]demo=1/.test(location.search);
  root.InvDB = { db: demo ? new DemoDB() : new FireDB(), INC: INC, DEL: DEL, nest: nest };
})(this);
