// ============================================================
// 위험물 보관소 입출고 이력관리 - 앱스 스크립트 백엔드 (Code.gs)
// 구글 시트에 연결된 앱스 스크립트(확장 프로그램 > Apps Script)에 통째로 붙여넣는다.
// 배포: 배포 > 새 배포 > 웹 앱 / 실행 사용자: 나 / 액세스: 모든 사용자
// 코드를 고칠 때마다 "배포 관리 > 수정 > 새 버전"으로 재배포해야 반영된다.
// ============================================================

const TZ = "Asia/Seoul";
const EMPLOYEE_ID_PATTERN = /^\d{7}$/;        // 사번: 숫자 7자리
const LOGIN_MAX_FAILS = 5;                    // 이 횟수만큼 틀리면 잠금
const LOGIN_LOCK_MINUTES = 15;
const SESSION_DAYS = 3;                       // 로그인 유지 기간(기기별 토큰)
const MAX_TOTAL_MULTIPLE = 49.88;             // 허가받은 지정수량 배수 상한
const UNDO_MINUTES = 10;                      // 본인이 방금 입력을 취소할 수 있는 시간
const MAX_QTY_PER_ACTION = 100;               // 한 번에 입출고할 수 있는 최대 EA
const ROLES = ["admin", "operator", "viewer"]; // 책임자 / 취급자 / 열람자
const USER_COLS = 10;                         // Users 열 수(소속·거절사유는 나중에 오른쪽에 추가된 열)

const SHEET_USERS = "Users";
const SHEET_SESSIONS = "Sessions";
const SHEET_ITEMS = "Items";
const SHEET_GROUPS = "Groups";
const SHEET_AUDIT = "Audit";

const HEADERS = {
  Users: ["사번", "비밀번호해시", "이름", "권한", "상태", "가입일", "실패횟수", "잠금시각", "소속", "거절사유"],
  Sessions: ["토큰해시", "사번", "만료"],
  Items: ["id", "품목코드", "품명", "그룹", "1EA당 L", "재고 EA", "사용", "등록자", "등록일"],
  Groups: ["그룹", "유별", "지정수량(L)", "보관허가량(L)"],
  Audit: ["id", "일시", "사번", "이름", "동작", "품목id", "품명", "수량EA", "수량L", "이전재고EA", "이후재고EA", "메모", "참조id"]
};
// 문자열로 고정할 열(1부터). 사번 앞자리 0 보존 + "=…"로 시작하는 입력이 수식으로 실행되는 것을 막는다
const TEXT_COLS = { Users: [1, 3, 4, 5, 9, 10], Sessions: [1, 2], Items: [1, 2, 3, 4, 8], Groups: [1, 2], Audit: [1, 3, 4, 5, 6, 7, 12, 13] };

// ===== 최초 1회 실행: 시트 4개 + 기본 그룹을 만든다(앱스 스크립트 편집기에서 setup 선택 후 실행) =====
function setup() {
  [SHEET_USERS, SHEET_SESSIONS, SHEET_ITEMS, SHEET_GROUPS, SHEET_AUDIT].forEach(function (n) { getSheet(n); });
  getPasswordPepper();
}

// ===== 선택: 품목 11종을 재고 0으로 미리 등록(환산 L는 11월 엑셀 기준이니 확인 후 실행). 아세톤은 직접 추가 =====
function seedItems() {
  const rows = [
    ["1000027", "Ethanol (발효, DUKSAN)", "에탄올류", 18],
    ["1000001", "Ethanol (소독용 76.8~81.4%)", "에탄올류", 18],
    ["1000247", "Ethanol (USP)", "에탄올류", 10],
    ["1000005", "Alcohol (COMMERCIAL ALCOHOLS)", "에탄올류", 4],
    ["1300348", "Alcohol (USP, DUKSAN)", "에탄올류", 18],
    ["1000036", "Isopropanol (DUKSAN)", "IPA류", 18],
    ["1300708", "IPA 70% Gallon(통)", "IPA류", 3.79],
    ["1300709", "IPA 70% (스프레이)", "IPA류", 0.473],
    ["1000271", "Concentrated Glycerin (P&G)", "글리세린", 200],
    ["1000162", "Acetonitrile", "아세토니트릴", 4],
    ["1000347", "Natural Lemon Flavor", "네츄럴 레몬", 11]
  ];
  const sh = getSheet(SHEET_ITEMS);
  const have = {};
  readRows(sh, HEADERS.Items.length).forEach(function (r) { have[String(r[1])] = true; });
  rows.forEach(function (r) {
    if (have[r[0]]) return;
    appendRow(sh, [newId(), r[0], r[1], r[2], r[3], 0, "Y", "seed", nowStr()]);
  });
}

// ===== 공통 도구 =====
function nowStr() { return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd HH:mm:ss"); }
function newId() { return Utilities.getUuid().replace(/-/g, "").slice(0, 12); }
function ok(obj) { obj = obj || {}; obj.status = "success"; return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
function fail(message, code) { return ContentService.createTextOutput(JSON.stringify({ status: "error", message: message, code: code || "" })).setMimeType(ContentService.MimeType.JSON); }
function normId(v) { return String(v == null ? "" : v).trim(); }
function cleanText(v, max) { return String(v == null ? "" : v).replace(/[\u0000-\u001f\u007f]/g, " ").trim().slice(0, max); }
function toNum(v) { const n = Number(v); return isFinite(n) ? n : NaN; }
function round(n, d) { const p = Math.pow(10, d == null ? 3 : d); return Math.round(n * p) / p; }
function sha256Hex(text) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8)
    .map(function (b) { return ("0" + ((b < 0) ? b + 256 : b).toString(16)).slice(-2); }).join("");
}

function getSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (sh) return sh;
  sh = ss.insertSheet(name);
  const hd = HEADERS[name];
  (TEXT_COLS[name] || []).forEach(function (c) { sh.getRange(1, c, sh.getMaxRows(), 1).setNumberFormat("@"); });
  sh.getRange(1, 1, 1, hd.length).setValues([hd]).setFontWeight("bold").setBackground("#3B4998").setFontColor("#FFFFFF");
  sh.setFrozenRows(1);
  if (name === SHEET_GROUPS) {
    // 지정수량은 위험물안전관리법 시행령 별표 1 기준. 실제 허가서와 다르면 시트에서 직접 고친다
    const seed = [
      ["에탄올류", "알코올류", 400, 13000],
      ["IPA류", "알코올류", 400, 4000],
      ["글리세린", "제3석유류(수용성)", 4000, 12000],
      ["아세토니트릴", "제1석유류(수용성)", 400, 1400],
      ["네츄럴 레몬", "제3석유류(비수용성)", 2000, 1500],
      ["아세톤", "제1석유류(수용성)", 400, 50]
    ];
    sh.getRange(2, 1, seed.length, 4).setValues(seed);
  }
  return sh;
}
function readRows(sh, cols) {
  const last = sh.getLastRow();
  return last < 2 ? [] : sh.getRange(2, 1, last - 1, cols).getValues();
}
function appendRow(sh, row) {
  const r = sh.getLastRow() + 1;
  sh.getRange(r, 1, 1, row.length).setValues([row]);
  return r;
}
function withLock(fn) {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(30000); } catch (e) { return fail("다른 요청이 처리 중입니다. 잠시 후 다시 시도해주세요."); }
  try { return fn(); } finally { lock.releaseLock(); }
}

// ===== 비밀번호: 시트에는 v2$솔트$HMAC(서버 비밀키, 솔트+프론트해시)만 저장 =====
// 서버 비밀키(PASSWORD_PEPPER)는 스크립트 속성에만 있어 시트 값만으로는 로그인할 수 없다.
// ⚠️ 스크립트 속성 PASSWORD_PEPPER를 지우거나 바꾸면 모든 계정이 로그인할 수 없게 된다.
function getPasswordPepper() {
  const props = PropertiesService.getScriptProperties();
  let p = props.getProperty("PASSWORD_PEPPER");
  if (p) return p;
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    p = props.getProperty("PASSWORD_PEPPER");
    if (!p) { p = Utilities.getUuid() + Utilities.getUuid(); props.setProperty("PASSWORD_PEPPER", p); }
  } finally { lock.releaseLock(); }
  return p;
}
function pwHmac(salt, clientHash) {
  return Utilities.computeHmacSha256Signature(salt + clientHash, getPasswordPepper(), Utilities.Charset.UTF_8)
    .map(function (b) { return ("0" + ((b < 0) ? b + 256 : b).toString(16)).slice(-2); }).join("");
}
function wrapPassword(clientHash) { const salt = Utilities.getUuid().replace(/-/g, ""); return "v2$" + salt + "$" + pwHmac(salt, clientHash); }
function passwordMatches(stored, clientHash) {
  const parts = String(stored || "").split("$");
  return parts.length === 3 && parts[0] === "v2" && pwHmac(parts[1], clientHash) === parts[2];
}
function validHash(h) { return /^[0-9a-f]{64}$/.test(String(h || "")); }

// ===== 사용자 / 세션 =====
function findRow(sh, col, value, cols) {
  const rows = readRows(sh, cols);
  for (let i = 0; i < rows.length; i++) if (String(rows[i][col]).trim() === value) return { row: i + 2, values: rows[i] };
  return null;
}
// 예전에 만든 Users 시트에는 소속·거절사유 열 머리글이 없으므로, 쓰기 전에 채우고 글자 형식으로 고정한다
function ensureUserExtraCols(sh) {
  const h = sh.getRange(1, 9, 1, 2).getValues()[0];
  if (String(h[0]) === "소속" && String(h[1]) === "거절사유") return;
  sh.getRange(1, 9, sh.getMaxRows(), 2).setNumberFormat("@");
  sh.getRange(1, 9, 1, 2).setValues([["소속", "거절사유"]]).setFontWeight("bold").setBackground("#3B4998").setFontColor("#FFFFFF");
}
function userFromRow(r) { return { employeeId: String(r[0]), name: String(r[2]), role: String(r[3]), status: String(r[4]) }; }

// 모든 요청(로그인·가입 제외)은 사번 + 로그인 토큰을 받아 여기서 확인한다
function authenticate(data) {
  const id = normId(data.employeeId), token = String(data.token || "");
  if (!id || token.length < 32) return { error: fail("로그인이 필요합니다.", "auth") };
  const th = sha256Hex(token), now = Date.now();
  const ses = readRows(getSheet(SHEET_SESSIONS), 3).filter(function (r) { return String(r[0]) === th && String(r[1]) === id && Number(r[2]) > now; });
  if (!ses.length) return { error: fail("로그인이 만료되었습니다. 다시 로그인해주세요.", "auth") };
  const u = findRow(getSheet(SHEET_USERS), 0, id, USER_COLS);
  if (!u || String(u.values[4]) !== "active") return { error: fail("사용할 수 없는 계정입니다.", "auth") };
  return { user: userFromRow(u.values), row: u.row };
}
function needRole(auth, roles) {
  return roles.indexOf(auth.user.role) === -1 ? fail("이 작업을 할 권한이 없습니다.") : null;
}

function handleSignup(data) {
  const id = normId(data.employeeId), name = cleanText(data.name, 20), team = cleanText(data.team, 30);
  if (!EMPLOYEE_ID_PATTERN.test(id)) return fail("사번은 숫자 7자리입니다.");
  if (!name) return fail("이름을 입력해주세요.");
  if (!team) return fail("소속팀을 입력해주세요.");
  if (!validHash(data.passwordHash)) return fail("비밀번호를 입력해주세요.");
  return withLock(function () {
    const sh = getSheet(SHEET_USERS);
    ensureUserExtraCols(sh);
    // 가입은 항상 '열람자 + 승인 대기'. 책임자가 승인하며 권한을 정한다
    const row = [id, wrapPassword(data.passwordHash), name, "viewer", "pending", nowStr(), 0, "", team, ""];
    const u = findRow(sh, 0, id, USER_COLS);
    if (u) {
      // 거절된 사번은 내용을 고쳐 다시 요청할 수 있다(같은 행을 새 요청으로 덮어쓰고 거절 사유는 지운다)
      if (String(u.values[4]) !== "rejected") return fail("이미 가입된 사번입니다.");
      sh.getRange(u.row, 1, 1, row.length).setValues([row]);
      return ok({ reapplied: true });
    }
    appendRow(sh, row);
    return ok({});
  });
}

function handleLogin(data) {
  const id = normId(data.employeeId), genericMsg = "사번 또는 비밀번호가 올바르지 않습니다.";
  if (!EMPLOYEE_ID_PATTERN.test(id) || !validHash(data.passwordHash)) return fail(genericMsg);
  return withLock(function () {
    const sh = getSheet(SHEET_USERS);
    const u = findRow(sh, 0, id, USER_COLS);
    if (!u) return fail(genericMsg);
    const v = u.values, lockedAt = Number(v[7]) || 0;
    if (lockedAt && Date.now() - lockedAt < LOGIN_LOCK_MINUTES * 60000) {
      return fail("로그인 실패가 누적되어 잠겼습니다. " + Math.ceil(LOGIN_LOCK_MINUTES - (Date.now() - lockedAt) / 60000) + "분 뒤 다시 시도하세요.");
    }
    if (!passwordMatches(v[1], data.passwordHash)) {
      const fails = (lockedAt ? 0 : Number(v[6]) || 0) + 1;
      sh.getRange(u.row, 7, 1, 2).setValues([[fails >= LOGIN_MAX_FAILS ? 0 : fails, fails >= LOGIN_MAX_FAILS ? Date.now() : ""]]);
      return fail(genericMsg + (fails >= LOGIN_MAX_FAILS ? " 계정이 " + LOGIN_LOCK_MINUTES + "분간 잠깁니다." : ""));
    }
    if (String(v[4]) === "pending") return fail("책임자의 가입 승인을 기다리는 중입니다.");
    if (String(v[4]) === "rejected") {
      const reason = String(v[9] || "").trim();
      return fail("가입 요청이 거절되었습니다." + (reason ? "\n사유: " + reason : "") + "\n내용을 고쳐 다시 가입 요청할 수 있습니다.");
    }
    if (String(v[4]) !== "active") return fail("사용이 중지된 계정입니다. 책임자에게 문의하세요.");
    sh.getRange(u.row, 7, 1, 2).setValues([[0, ""]]);
    const token = Utilities.getUuid() + Utilities.getUuid();
    const ssh = getSheet(SHEET_SESSIONS);
    purgeExpiredSessions(ssh);
    appendRow(ssh, [sha256Hex(token), id, Date.now() + SESSION_DAYS * 86400000]);
    return ok({ token: token, user: userFromRow(v) });
  });
}
function purgeExpiredSessions(ssh) {
  const rows = readRows(ssh, 3), now = Date.now();
  for (let i = rows.length - 1; i >= 0; i--) if (Number(rows[i][2]) <= now) ssh.deleteRow(i + 2);
}
function deleteSessions(ssh, predicate) {
  const rows = readRows(ssh, 3);
  for (let i = rows.length - 1; i >= 0; i--) if (predicate(rows[i])) ssh.deleteRow(i + 2);
}
function handleLogout(data) {
  const id = normId(data.employeeId), th = sha256Hex(String(data.token || ""));
  return withLock(function () {
    deleteSessions(getSheet(SHEET_SESSIONS), function (r) { return String(r[0]) === th && String(r[1]) === id; });
    return ok({});
  });
}
function handleChangePassword(data) {
  return withLock(function () {
    const a = authenticate(data); if (a.error) return a.error;
    if (!validHash(data.newPasswordHash) || !validHash(data.oldPasswordHash)) return fail("비밀번호를 입력해주세요.");
    const sh = getSheet(SHEET_USERS), u = findRow(sh, 0, a.user.employeeId, USER_COLS);
    if (!passwordMatches(u.values[1], data.oldPasswordHash)) return fail("현재 비밀번호가 올바르지 않습니다.");
    sh.getRange(u.row, 2).setValue(wrapPassword(data.newPasswordHash));
    return ok({});
  });
}

// ===== 재고 계산 =====
function loadGroups() {
  return readRows(getSheet(SHEET_GROUPS), 4).map(function (r) {
    return { name: String(r[0]), kind: String(r[1]), unitL: Number(r[2]) || 0, permitL: Number(r[3]) || 0 };
  });
}
function loadItems() {
  return readRows(getSheet(SHEET_ITEMS), 9).map(function (r, i) {
    return { id: String(r[0]), code: String(r[1]), name: String(r[2]), group: String(r[3]), literPerEA: Number(r[4]) || 0, stockEA: Number(r[5]) || 0, active: String(r[6]) === "Y", _row: i + 2 };
  });
}
// 그룹별 재고(L)·지정배수와 전체 지정배수 합계
function computeTotals(groups, items) {
  let total = 0;
  const gs = groups.map(function (g) {
    const stockL = items.filter(function (it) { return it.group === g.name; }).reduce(function (s, it) { return s + it.stockEA * it.literPerEA; }, 0);
    const mult = g.unitL > 0 ? stockL / g.unitL : 0;
    total += mult;
    return { name: g.name, kind: g.kind, unitL: g.unitL, permitL: g.permitL, stockL: round(stockL), multiple: round(mult, 4), permitMultiple: g.unitL > 0 ? round(g.permitL / g.unitL, 4) : 0 };
  });
  return { groups: gs, totalMultiple: round(total, 4), maxMultiple: MAX_TOTAL_MULTIPLE };
}
function snapshot() {
  const groups = loadGroups(), items = loadItems(), t = computeTotals(groups, items);
  return {
    groups: t.groups,
    totalMultiple: t.totalMultiple,
    maxMultiple: MAX_TOTAL_MULTIPLE,
    items: items.map(function (it) { return { id: it.id, code: it.code, name: it.name, group: it.group, literPerEA: it.literPerEA, stockEA: it.stockEA, active: it.active }; })
  };
}

// ===== 로그인 없이 보는 현황(QR 첫 화면) =====
// 그룹 합계 + 사용 중 품목의 코드·품명·재고만 보낸다. 내부 id·감사 기록·사람 정보는 보내지 않는다.
// 누구나 부를 수 있으므로 20초 캐시로 시트 읽기를 줄이고, 기록이 남을 때마다(writeAudit) 캐시를 비운다
const PUBLIC_CACHE_KEY = "publicStatus";
function handlePublicStatus() {
  const cache = CacheService.getScriptCache(), hit = cache.get(PUBLIC_CACHE_KEY);
  if (hit) return ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON);
  const s = snapshot();
  const out = {
    status: "success", groups: s.groups, totalMultiple: s.totalMultiple, maxMultiple: s.maxMultiple,
    items: s.items.filter(function (it) { return it.active; }).map(function (it) {
      return { code: it.code, name: it.name, group: it.group, literPerEA: it.literPerEA, stockEA: it.stockEA, active: true };
    })
  };
  const json = JSON.stringify(out);
  try { cache.put(PUBLIC_CACHE_KEY, json, 20); } catch (e) { /* 캐시 실패는 무시 */ }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

// ===== 감사 기록: 추가만 하고 수정·삭제하지 않는다 =====
function writeAudit(user, action, item, qtyEA, litersPerEA, before, after, memo, refId) {
  try { CacheService.getScriptCache().remove(PUBLIC_CACHE_KEY); } catch (e) { /* 무시 */ }
  const id = newId();
  appendRow(getSheet(SHEET_AUDIT), [
    id, nowStr(), user.employeeId, user.name, action,
    item ? item.id : "", item ? item.name : "",
    qtyEA == null ? "" : qtyEA, qtyEA == null ? "" : round(qtyEA * (litersPerEA || 0)),
    before == null ? "" : before, after == null ? "" : after,
    cleanText(memo, 200), refId || ""
  ]);
  return id;
}
function handleAuditList(data) {
  const a = authenticate(data); if (a.error) return a.error;
  const sh = getSheet(SHEET_AUDIT), last = sh.getLastRow();
  if (last < 2) return ok({ rows: [] });
  const scan = Math.min(last - 1, 1000), limit = Math.min(Number(data.limit) || 100, 300);
  let rows = sh.getRange(last - scan + 1, 1, scan, 13).getValues();
  const itemId = normId(data.itemId);
  rows = rows.filter(function (r) { return !itemId || String(r[5]) === itemId; }).slice(-limit).reverse();
  return ok({ rows: rows.map(function (r) {
    return { id: String(r[0]), at: String(r[1]), employeeId: String(r[2]), name: String(r[3]), action: String(r[4]), itemId: String(r[5]), itemName: String(r[6]), qtyEA: r[7], qtyL: r[8], before: r[9], after: r[10], memo: String(r[11]), refId: String(r[12]) };
  }) });
}

// 재고를 바꾸는 유일한 통로. 호출 전에 withLock 안이어야 한다
// 입고 계열(delta>0)은 그룹 허가량과 전체 지정배수 상한을 넘으면 거부(enforce=true일 때)
function changeStock(user, item, delta, action, memo, refId, enforce) {
  const before = item.stockEA, after = before + delta;
  if (after < 0) return { error: "재고(" + before + "EA)보다 많이 출고할 수 없습니다." };
  if (delta > 0 && enforce) {
    const groups = loadGroups(), items = loadItems();
    const g = groups.filter(function (x) { return x.name === item.group; })[0];
    const gStock = items.filter(function (x) { return x.group === item.group; }).reduce(function (s, x) { return s + x.stockEA * x.literPerEA; }, 0);
    if (g && g.permitL > 0 && gStock + delta * item.literPerEA > g.permitL + 1e-9) {
      return { error: item.group + " 보관 허가량(" + g.permitL + "L)을 넘습니다. (현재 " + round(gStock) + "L)" };
    }
    const cur = computeTotals(groups, items).totalMultiple;
    const addMult = g && g.unitL > 0 ? delta * item.literPerEA / g.unitL : 0;
    if (cur + addMult > MAX_TOTAL_MULTIPLE + 1e-9) {
      return { error: "전체 지정배수가 허가 상한(" + MAX_TOTAL_MULTIPLE + "배)을 넘습니다. (현재 " + round(cur, 2) + "배)" };
    }
  }
  getSheet(SHEET_ITEMS).getRange(item._row, 6).setValue(after);
  const auditId = writeAudit(user, action, item, Math.abs(delta), item.literPerEA, before, after, memo, refId);
  return { auditId: auditId, after: after };
}
function findItem(id) {
  return loadItems().filter(function (it) { return it.id === normId(id); })[0] || null;
}

// ===== 입고 / 출고 / 취소 =====
function handleMove(data) {
  return withLock(function () {
    const a = authenticate(data); if (a.error) return a.error;
    const denied = needRole(a, ["admin", "operator"]); if (denied) return denied;
    const type = data.type === "in" ? "in" : data.type === "out" ? "out" : "";
    const qty = Math.floor(toNum(data.qty == null ? 1 : data.qty));
    if (!type) return fail("입고 또는 출고를 선택해주세요.");
    if (!(qty >= 1 && qty <= MAX_QTY_PER_ACTION)) return fail("수량은 1~" + MAX_QTY_PER_ACTION + "EA입니다.");
    const item = findItem(data.itemId);
    if (!item || !item.active) return fail("사용 중인 품목이 아닙니다.");
    const r = changeStock(a.user, item, type === "in" ? qty : -qty, type, data.memo, "", type === "in");
    if (r.error) return fail(r.error);
    return ok({ auditId: r.auditId, snapshot: snapshot() });
  });
}
function handleUndo(data) {
  return withLock(function () {
    const a = authenticate(data); if (a.error) return a.error;
    const denied = needRole(a, ["admin", "operator"]); if (denied) return denied;
    const sh = getSheet(SHEET_AUDIT), rows = readRows(sh, 13), refId = normId(data.auditId);
    const orig = rows.filter(function (r) { return String(r[0]) === refId; })[0];
    if (!orig || (orig[4] !== "in" && orig[4] !== "out")) return fail("취소할 수 없는 기록입니다.");
    if (rows.some(function (r) { return String(r[4]) === "undo" && String(r[12]) === refId; })) return fail("이미 취소된 기록입니다.");
    if (a.user.role !== "admin") {
      if (String(orig[2]) !== a.user.employeeId) return fail("본인이 입력한 기록만 취소할 수 있습니다.");
      const t = new Date(String(orig[1]).replace(" ", "T") + "+09:00").getTime();
      if (Date.now() - t > UNDO_MINUTES * 60000) return fail("입력 후 " + UNDO_MINUTES + "분이 지나 취소할 수 없습니다. 책임자에게 재고 조정을 요청하세요.");
    }
    const item = findItem(orig[5]);
    if (!item) return fail("품목을 찾을 수 없습니다.");
    const qty = Number(orig[7]) || 0;
    const r = changeStock(a.user, item, orig[4] === "in" ? -qty : qty, "undo", "취소: " + orig[4] + " " + qty + "EA", refId, orig[4] === "out");
    if (r.error) return fail(r.error);
    return ok({ snapshot: snapshot() });
  });
}

// ===== 책임자 전용: 품목 / 재고 조정 / 그룹 =====
function handleItemAdd(data) {
  return withLock(function () {
    const a = authenticate(data); if (a.error) return a.error;
    const denied = needRole(a, ["admin"]); if (denied) return denied;
    const code = cleanText(data.code, 30), name = cleanText(data.name, 60), group = cleanText(data.group, 30);
    const per = toNum(data.literPerEA), init = Math.floor(toNum(data.initialEA == null ? 0 : data.initialEA));
    if (!code || !name) return fail("품목코드와 품명을 입력해주세요.");
    if (!loadGroups().some(function (g) { return g.name === group; })) return fail("그룹을 선택해주세요.");
    if (!(per > 0 && per <= 1000)) return fail("1EA당 L는 0보다 크고 1000 이하여야 합니다.");
    if (!(init >= 0 && init <= 100000)) return fail("초기 재고는 0 이상의 정수입니다.");
    if (loadItems().some(function (it) { return it.code === code; })) return fail("이미 있는 품목코드입니다.");
    const sh = getSheet(SHEET_ITEMS), id = newId();
    appendRow(sh, [id, code, name, group, per, init, "Y", a.user.employeeId, nowStr()]);
    writeAudit(a.user, "item_add", { id: id, name: name }, init, per, 0, init, "초기 재고 " + init + "EA", "");
    return ok({ snapshot: snapshot() });
  });
}
function handleItemEdit(data) {
  return withLock(function () {
    const a = authenticate(data); if (a.error) return a.error;
    const denied = needRole(a, ["admin"]); if (denied) return denied;
    const item = findItem(data.itemId); if (!item) return fail("품목을 찾을 수 없습니다.");
    const name = cleanText(data.name, 60), per = toNum(data.literPerEA);
    if (!name) return fail("품명을 입력해주세요.");
    if (!(per > 0 && per <= 1000)) return fail("1EA당 L는 0보다 크고 1000 이하여야 합니다.");
    const memo = "품명 " + item.name + "→" + name + " / 1EA " + item.literPerEA + "L→" + per + "L";
    getSheet(SHEET_ITEMS).getRange(item._row, 3).setValue(name);
    getSheet(SHEET_ITEMS).getRange(item._row, 5).setValue(per);
    writeAudit(a.user, "item_edit", { id: item.id, name: name }, null, per, item.stockEA, item.stockEA, memo, "");
    return ok({ snapshot: snapshot() });
  });
}
function handleItemSetActive(data) {
  return withLock(function () {
    const a = authenticate(data); if (a.error) return a.error;
    const denied = needRole(a, ["admin"]); if (denied) return denied;
    const item = findItem(data.itemId); if (!item) return fail("품목을 찾을 수 없습니다.");
    const active = data.active === true;
    if (!active && item.stockEA > 0) return fail("재고가 " + item.stockEA + "EA 남아 있습니다. 재고를 0으로 조정한 뒤 제거하세요.");
    getSheet(SHEET_ITEMS).getRange(item._row, 7).setValue(active ? "Y" : "N");
    writeAudit(a.user, active ? "item_restore" : "item_remove", item, null, item.literPerEA, item.stockEA, item.stockEA, cleanText(data.memo, 200), "");
    return ok({ snapshot: snapshot() });
  });
}
function handleAdjust(data) {
  return withLock(function () {
    const a = authenticate(data); if (a.error) return a.error;
    const denied = needRole(a, ["admin"]); if (denied) return denied;
    const item = findItem(data.itemId); if (!item || !item.active) return fail("사용 중인 품목이 아닙니다.");
    const target = Math.floor(toNum(data.newEA)), reason = cleanText(data.reason, 200);
    if (!(target >= 0 && target <= 100000)) return fail("재고는 0 이상의 정수입니다.");
    if (!reason) return fail("조정 사유를 입력해주세요.");
    if (target === item.stockEA) return fail("현재 재고와 같습니다.");
    const r = changeStock(a.user, item, target - item.stockEA, "adjust", reason, "", false);
    if (r.error) return fail(r.error);
    return ok({ snapshot: snapshot() });
  });
}
function handleGroupEdit(data) {
  return withLock(function () {
    const a = authenticate(data); if (a.error) return a.error;
    const denied = needRole(a, ["admin"]); if (denied) return denied;
    const sh = getSheet(SHEET_GROUPS), g = findRow(sh, 0, cleanText(data.group, 30), 4);
    if (!g) return fail("그룹을 찾을 수 없습니다.");
    const unit = toNum(data.unitL), permit = toNum(data.permitL);
    if (!(unit > 0 && permit >= 0)) return fail("지정수량과 허가량을 확인해주세요.");
    sh.getRange(g.row, 3, 1, 2).setValues([[unit, permit]]);
    writeAudit(a.user, "group_edit", { id: "", name: g.values[0] }, null, 0, null, null, "지정수량 " + g.values[2] + "→" + unit + "L / 허가량 " + g.values[3] + "→" + permit + "L", "");
    return ok({ snapshot: snapshot() });
  });
}

// ===== 책임자 전용: 사용자 관리 =====
function handleAdminUsers(data) {
  const a = authenticate(data); if (a.error) return a.error;
  const denied = needRole(a, ["admin"]); if (denied) return denied;
  return ok({ users: readRows(getSheet(SHEET_USERS), USER_COLS).map(function (r) {
    const u = userFromRow(r); u.joinedAt = String(r[5]); u.team = String(r[8] || ""); u.rejectReason = String(r[9] || ""); return u;
  }) });
}
function handleAdminUserSet(data) {
  return withLock(function () {
    const a = authenticate(data); if (a.error) return a.error;
    const denied = needRole(a, ["admin"]); if (denied) return denied;
    const id = normId(data.targetId), sh = getSheet(SHEET_USERS), u = findRow(sh, 0, id, USER_COLS);
    if (!u) return fail("사용자를 찾을 수 없습니다.");
    if (id === a.user.employeeId && data.op !== "resetPassword") return fail("본인 계정은 직접 바꿀 수 없습니다. 다른 책임자에게 요청하세요.");
    const target = { id: id, name: String(u.values[2]) };
    const role = String(data.role || "");
    if (data.op === "approve") {
      if (String(u.values[4]) !== "pending") return fail("승인 대기 중인 계정이 아닙니다.");
      if (ROLES.indexOf(role) === -1) return fail("권한을 선택해주세요.");
      sh.getRange(u.row, 4, 1, 2).setValues([[role, "active"]]);
      writeAudit(a.user, "user_approve", target, null, 0, null, null, id + " " + target.name + " → " + role, "");
    } else if (data.op === "reject") {
      if (String(u.values[4]) !== "pending") return fail("승인 대기 중인 계정이 아닙니다.");
      const reason = cleanText(data.reason, 200);
      if (!reason) return fail("거절 사유를 입력해주세요.");
      ensureUserExtraCols(sh);
      sh.getRange(u.row, 5).setValue("rejected");
      sh.getRange(u.row, 10).setValue(reason);
      writeAudit(a.user, "user_reject", target, null, 0, null, null, id + " " + target.name + ": " + reason, "");
    } else if (data.op === "setRole") {
      if (ROLES.indexOf(role) === -1) return fail("권한을 선택해주세요.");
      sh.getRange(u.row, 4).setValue(role);
      writeAudit(a.user, "user_role", target, null, 0, null, null, id + " " + target.name + ": " + u.values[3] + " → " + role, "");
    } else if (data.op === "disable" || data.op === "enable") {
      if (data.op === "enable" && String(u.values[4]) !== "disabled") return fail("사용 중지된 계정만 다시 사용하게 할 수 있습니다.");
      if (data.op === "disable" && String(u.values[4]) !== "active") return fail("사용 중인 계정만 사용 중지할 수 있습니다.");
      sh.getRange(u.row, 5).setValue(data.op === "disable" ? "disabled" : "active");
      if (data.op === "disable") deleteSessions(getSheet(SHEET_SESSIONS), function (r) { return String(r[1]) === id; });
      writeAudit(a.user, data.op === "disable" ? "user_disable" : "user_enable", target, null, 0, null, null, id + " " + target.name, "");
    } else if (data.op === "resetPassword") {
      if (!validHash(data.newPasswordHash)) return fail("임시 비밀번호를 입력해주세요.");
      sh.getRange(u.row, 2).setValue(wrapPassword(data.newPasswordHash));
      sh.getRange(u.row, 7, 1, 2).setValues([[0, ""]]);
      deleteSessions(getSheet(SHEET_SESSIONS), function (r) { return String(r[1]) === id; });
      writeAudit(a.user, "pw_reset", target, null, 0, null, null, id + " " + target.name, "");
    } else {
      return fail("알 수 없는 작업입니다.");
    }
    return ok({});
  });
}

// ===== 진입점 =====
// 비밀번호 해시가 주소창·로그에 남지 않도록 모든 요청을 POST로만 받는다. doGet은 동작 확인용
function doGet() { return ok({ message: "위험물 보관소 입출고 이력관리 API" }); }
function doPost(e) {
  try {
    const data = JSON.parse(e.postData && e.postData.contents ? e.postData.contents : "{}");
    switch (data.action) {
      case "signup": return handleSignup(data);
      case "login": return handleLogin(data);
      case "logout": return handleLogout(data);
      case "changePassword": return handleChangePassword(data);
      case "publicStatus": return handlePublicStatus();
      case "load": { const a = authenticate(data); if (a.error) return a.error; const s = snapshot(); s.user = a.user; return ok(s); }
      case "move": return handleMove(data);
      case "undo": return handleUndo(data);
      case "auditList": return handleAuditList(data);
      case "itemAdd": return handleItemAdd(data);
      case "itemEdit": return handleItemEdit(data);
      case "itemSetActive": return handleItemSetActive(data);
      case "adjust": return handleAdjust(data);
      case "groupEdit": return handleGroupEdit(data);
      case "adminUsers": return handleAdminUsers(data);
      case "adminUserSet": return handleAdminUserSet(data);
    }
    return fail("알 수 없는 요청입니다.");
  } catch (err) {
    console.error(err);
    return fail("서버 오류가 발생했습니다.");
  }
}
