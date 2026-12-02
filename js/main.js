'use strict';
// ===== 설정: 앱스 스크립트 웹 앱 URL =====
const API_URL = 'https://script.google.com/macros/s/AKfycbzf3dQMvBYOWdUy3tZJD9Evnd2q24M4JqfRYeNUoVGLB3uC32mu4m4Pb9zQpRbigy2m/exec';

const ROLE_LABEL = { admin: '책임자', operator: '취급자', viewer: '열람자' };
const STATUS_LABEL = { pending: '승인 대기', active: '사용 중', disabled: '사용 중지', rejected: '가입 거절' };
const ACTION_LABEL = {
    in: '입고', out: '출고', adjust: '재고 조정', undo: '입력 취소',
    item_add: '품목 추가', item_edit: '품목 수정', item_remove: '품목 제거', item_restore: '품목 복원',
    group_edit: '허가량 수정', user_approve: '가입 승인', user_role: '권한 변경',
    user_disable: '사용 중지', user_enable: '사용 재개', pw_reset: '비밀번호 초기화', user_reject: '가입 거절'
};
const SESSION_KEY = 'hz_session';

const S = { session: null, user: null, groups: [], items: [], totalMultiple: 0, maxMultiple: 49.88, tab: 'status', auditItem: '', busy: false, openGroups: new Set() };

// ===== 도구 =====
// 화면에 넣는 모든 글자는 textContent로만 넣는다(innerHTML에 데이터를 넣지 않음 → XSS 방지)
function el(tag, attrs, ...kids) {
    const n = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs || {})) {
        if (v == null || v === false) continue;
        if (k === 'class') n.className = v;
        else if (k.startsWith('on')) n.addEventListener(k.slice(2), v);
        else if (k === 'value') n.value = v;
        else n.setAttribute(k, v === true ? '' : v);
    }
    kids.flat().forEach(c => { if (c != null && c !== false) n.append(c.nodeType ? c : document.createTextNode(String(c))); });
    return n;
}
const fmt = n => (Number.isFinite(+n) ? (+n).toLocaleString('ko-KR', { maximumFractionDigits: 3 }) : '-');
const canMove = () => S.user && (S.user.role === 'admin' || S.user.role === 'operator');
const isAdmin = () => S.user && S.user.role === 'admin';

async function sha256Hex(text) {
    const buf = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(text));
    return Array.from(new Uint8Array(buf)).map(b => b.toString(16).padStart(2, '0')).join('');
}
const hashPw = (pw, id) => sha256Hex(pw + ':' + id);

async function api(action, payload) {
    const body = Object.assign({ action }, payload || {});
    if (S.session && action !== 'login' && action !== 'signup') { body.employeeId = S.session.employeeId; body.token = S.session.token; }
    let res;
    try {
        res = await fetch(API_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(body) });
    } catch (e) { throw new Error('서버에 연결하지 못했습니다. 네트워크를 확인해주세요.'); }
    const json = await res.json().catch(() => null);
    if (!json) throw new Error('서버 응답을 읽지 못했습니다.');
    if (json.status !== 'success') {
        if (json.code === 'auth') { clearSession(); render(); }
        throw new Error(json.message || '요청에 실패했습니다.');
    }
    return json;
}
function applySnapshot(j) {
    // load는 그대로, 변경 요청(move·itemAdd 등)은 { snapshot: {...} } 안에 담겨 온다
    const s = j.snapshot || j;
    S.groups = s.groups || []; S.items = s.items || [];
    S.totalMultiple = s.totalMultiple || 0; S.maxMultiple = s.maxMultiple || 49.88;
    if (j.user) S.user = j.user;
}

function toast(msg, opts) {
    opts = opts || {};
    const t = el('div', { class: 'toast' + (opts.error ? ' error' : ''), role: 'status' }, el('span', null, msg));
    if (opts.action) t.append(el('button', { type: 'button', onclick: () => { t.remove(); opts.action.fn(); } }, opts.action.label));
    document.getElementById('toast-host').append(t);
    setTimeout(() => t.remove(), opts.action ? 10000 : 3500);
}
function openDialog(title, bodyNodes, buildActions) {
    const close = () => overlay.remove();
    const dialog = el('div', { class: 'dialog', role: 'dialog', 'aria-modal': 'true', 'aria-label': title }, el('h2', null, title), ...[].concat(bodyNodes));
    // 바깥(어두운 배경)을 누르거나 드래그해도 닫히지 않는다. 닫기·확인 버튼으로만 닫는다
    const overlay = el('div', { class: 'overlay' }, dialog);
    dialog.append(buildActions(close));
    document.body.append(overlay);
    const first = dialog.querySelector('input,select,textarea,button.primary'); if (first) first.focus();
    return close;
}
// 버튼 한 번에 중복 요청이 가지 않게 막고 오류는 토스트로
async function guarded(btn, fn) {
    if (S.busy) return;
    S.busy = true; if (btn) btn.disabled = true;
    try { await fn(); } catch (e) { toast(e.message, { error: true }); } finally { S.busy = false; if (btn) btn.disabled = false; }
}
function field(label, input) { return el('div', { class: 'field' }, el('label', null, label), input); }

// ===== 세션 / 테마 =====
function loadSession() { try { const s = JSON.parse(localStorage.getItem(SESSION_KEY)); return s && s.employeeId && s.token ? s : null; } catch (e) { return null; } }
function clearSession() { S.session = null; S.user = null; S.items = []; S.groups = []; S.publicLoaded = false; S.tab = 'status'; localStorage.removeItem(SESSION_KEY); }
// 버튼 글씨는 눌렀을 때 바뀔 모드를 보여준다
const themeLabel = () => document.documentElement.classList.contains('dark-mode') ? '화이트 모드' : '다크 모드';
function applyTheme(dark) {
    document.documentElement.classList.toggle('dark-mode', dark); localStorage.setItem('hz_theme', dark ? 'dark' : 'light');
    document.querySelectorAll('.theme-toggle').forEach(b => { b.textContent = themeLabel(); });
}
function themeButton() { return el('button', { class: 'btn ghost theme-toggle', type: 'button', onclick: () => applyTheme(!document.documentElement.classList.contains('dark-mode')) }, themeLabel()); }
(function initTheme() {
    const t = localStorage.getItem('hz_theme');
    applyTheme(t ? t === 'dark' : matchMedia('(prefers-color-scheme: dark)').matches);
})();

// ===== 화면 설정: 크기(앱 안 확대)와 폭. 기기별로 localStorage hz_zoom·hz_width에 저장, 없거나 이상한 값이면 보통 =====
const ZOOM_LEVELS = [['0.9', '작게'], ['1', '보통'], ['1.15', '크게'], ['1.3', '아주 크게']];
const WIDTH_LEVELS = [['narrow', '좁게'], ['normal', '보통'], ['wide', '넓게']];
function currentZoom() { const z = localStorage.getItem('hz_zoom'); return ZOOM_LEVELS.some(([v]) => v === z) ? z : '1'; }
function applyZoom(z) { document.documentElement.style.setProperty('--zoom', z); localStorage.setItem('hz_zoom', z); }
function currentWidth() { const w = localStorage.getItem('hz_width'); return WIDTH_LEVELS.some(([v]) => v === w) ? w : 'normal'; }
function applyWidth(w) {
    const root = document.documentElement;
    root.classList.toggle('width-narrow', w === 'narrow'); root.classList.toggle('width-wide', w === 'wide');
    localStorage.setItem('hz_width', w);
}
applyZoom(currentZoom()); applyWidth(currentWidth());
function openViewDialog() {
    const segOf = (label, levels, get, set) => {
        const seg = el('div', { class: 'seg', role: 'group', 'aria-label': label });
        const draw = () => seg.replaceChildren(...levels.map(([v, l]) =>
            el('button', { type: 'button', class: get() === v ? 'selected' : '', 'aria-pressed': get() === v ? 'true' : 'false', onclick: () => { set(v); draw(); } }, l)));
        draw();
        return field(label, seg);
    };
    openDialog('화면 설정', [
        segOf('크기 (글자·버튼)', ZOOM_LEVELS, currentZoom, applyZoom),
        segOf('폭', WIDTH_LEVELS, currentWidth, applyWidth),
        el('div', { class: 'muted' }, '폭은 태블릿·PC처럼 넓은 화면에서 차이가 납니다. 넓게는 화면을 꽉 채우고 카드를 여러 줄로 나란히 보여줍니다. 이 기기에만 저장됩니다.')
    ], close => el('div', { class: 'dialog-actions one' }, el('button', { class: 'btn primary', type: 'button', onclick: close }, '확인')));
}

// ===== 로그인 / 가입 =====
const PW_MIN = 8;   // 새로 정하는 비밀번호 최소 길이(가입·변경·초기화). 예전 6~7자 비밀번호로도 로그인은 된다
// 비밀번호 칸 + 오른쪽 안 [보기] 버튼 + Caps Lock 경고
function passwordField(label, input) {
    const toggle = el('button', { class: 'pw-toggle', type: 'button', 'aria-label': '비밀번호 보기', 'aria-pressed': 'false', onclick: () => {
        const show = input.type === 'password';
        input.type = show ? 'text' : 'password';
        toggle.textContent = show ? '숨기기' : '보기';
        toggle.setAttribute('aria-label', show ? '비밀번호 숨기기' : '비밀번호 보기');
        toggle.setAttribute('aria-pressed', String(show));
    } }, '보기');
    const caps = el('div', { class: 'caps-warning', hidden: true }, 'Caps Lock이 켜져 있습니다');
    const checkCaps = e => { if (typeof e.getModifierState === 'function') caps.hidden = !e.getModifierState('CapsLock'); };
    input.addEventListener('keydown', checkCaps); input.addEventListener('keyup', checkCaps);
    input.addEventListener('blur', () => { caps.hidden = true; });
    return el('div', { class: 'field' }, el('label', null, label), el('div', { class: 'pw-field' }, input, toggle), caps);
}
// opts: { info: 초록 안내 문구, employeeId: 미리 채울 사번 }
function renderAuth(mode, opts) {
    S.view = 'auth';
    opts = opts || {};
    const signup = mode === 'signup';
    const id = el('input', { class: 'input', inputmode: 'numeric', maxlength: '7', autocomplete: 'username', placeholder: '숫자 7자리', enterkeyhint: 'next', value: opts.employeeId || '' });
    const name = el('input', { class: 'input', maxlength: '20', autocomplete: 'name', placeholder: '이름 입력', enterkeyhint: 'next' });
    const team = el('input', { class: 'input', maxlength: '30', autocomplete: 'organization', placeholder: '예: 향남공무팀', enterkeyhint: 'next' });
    const pw = el('input', { class: 'input', type: 'password', autocomplete: signup ? 'new-password' : 'current-password', placeholder: signup ? PW_MIN + '자 이상' : '비밀번호 입력', enterkeyhint: signup ? 'next' : 'go' });
    const pw2 = el('input', { class: 'input', type: 'password', autocomplete: 'new-password', placeholder: '한 번 더 입력', enterkeyhint: 'go' });
    const msg = el('div', { class: 'form-msg', role: 'alert' });
    const showMsg = (text, kind) => { msg.textContent = text || ''; msg.className = 'form-msg' + (text ? ' ' + (kind || 'error') : ''); };
    if (opts.info) showMsg(opts.info, 'info');
    const label = signup ? '가입 요청' : '로그인';
    const submit = el('button', { class: 'btn primary', type: 'submit' }, label);
    // 사번은 숫자만 7자리까지, Enter(휴대폰 '다음')는 다음 칸으로
    id.addEventListener('input', () => { const v = id.value.replace(/[^0-9]/g, '').slice(0, 7); if (v !== id.value) id.value = v; });
    const order = signup ? [id, name, team, pw, pw2] : [id, pw];
    order.slice(0, -1).forEach((inp, i) => inp.addEventListener('keydown', e => { if (e.key === 'Enter' && !e.isComposing) { e.preventDefault(); order[i + 1].focus(); } }));
    const form = el('form', { class: 'auth-card', novalidate: true, onsubmit: async e => {
        e.preventDefault();
        if (S.busy) return;
        showMsg('');
        const eid = id.value.trim();
        if (!/^\d{7}$/.test(eid)) { showMsg('사번은 숫자 7자리입니다.'); id.focus(); return; }
        if (signup) {
            if (!name.value.trim()) { showMsg('이름을 입력해주세요.'); name.focus(); return; }
            if (!team.value.trim()) { showMsg('소속팀을 입력해주세요.'); team.focus(); return; }
            if (pw.value.length < PW_MIN) { showMsg('비밀번호는 ' + PW_MIN + '자 이상으로 해주세요.'); pw.focus(); return; }
            if (pw.value !== pw2.value) { showMsg('비밀번호가 서로 다릅니다.'); pw2.focus(); return; }
        } else if (!pw.value) { showMsg('비밀번호를 입력해주세요.'); pw.focus(); return; }
        S.busy = true; submit.disabled = true; submit.textContent = signup ? '요청 중...' : '확인 중...';
        try {
            if (signup) {
                const j = await api('signup', { employeeId: eid, name: name.value.trim(), team: team.value.trim(), passwordHash: await hashPw(pw.value, eid) });
                S.busy = false;
                renderAuth('login', { employeeId: eid, info: (j.reapplied ? '다시 ' : '') + '가입 요청을 보냈습니다. 책임자가 승인하면 로그인할 수 있습니다.' });
                return;
            }
            const j = await api('login', { employeeId: eid, passwordHash: await hashPw(pw.value, eid) });
            S.session = { employeeId: eid, token: j.token };
            localStorage.setItem(SESSION_KEY, JSON.stringify(S.session));
            S.user = j.user;
            S.busy = false;
            await boot();
        } catch (err) {
            showMsg(err.message);
        } finally {
            S.busy = false; submit.disabled = false; submit.textContent = label;
        }
    } },
        el('h1', null, '위험물 보관소 입출고 이력관리'),
        el('p', { class: 'auth-desc' }, signup ? '가입을 요청하면 책임자가 확인 후 승인합니다.' : '사번과 비밀번호를 입력해주세요. 계정이 없으면 아래에서 가입을 요청하세요.'),
        field('사번', id), signup && field('이름', name), signup && field('소속팀', team),
        passwordField('비밀번호', pw), signup && passwordField('비밀번호 확인', pw2),
        msg, submit,
        el('button', { class: 'btn soft', type: 'button', onclick: () => renderAuth(signup ? 'login' : 'signup', { employeeId: id.value }) }, signup ? '로그인으로 돌아가기' : '처음이신가요? 가입 요청'),
        !signup && el('button', { class: 'link-btn', type: 'button', onclick: () => showMsg('비밀번호를 잊으셨다면 책임자에게 초기화를 요청하세요.\n책임자가 정한 임시 비밀번호로 로그인한 뒤 [내 정보]에서 새 비밀번호로 바꿔주세요.', 'info') }, '비밀번호를 잊으셨나요?'),
        el('button', { class: 'btn ghost', type: 'button', onclick: () => { S.publicLoaded = false; renderPublic(); } }, '로그인 없이 현황 보기')
    );
    document.getElementById('app').replaceChildren(el('div', { class: 'auth-wrap' }, form));
    (id.value ? (signup ? name : pw) : id).focus();
}

// ===== 기본 틀 =====
// 로그인 전: 현황(그룹 합계·품목별 재고)만 보인다. 다른 탭은 이름만 보이고 누르면 로그인 안내만 띄운다
function renderPublic() {
    S.view = 'public';
    const panel = el('main', { class: 'panel' });
    const pending = sessionStorage.getItem('hz_item');
    if (pending) panel.append(el('div', { class: 'card full row wrap' },
        el('div', { class: 'grow secondary' }, 'QR 품목(' + pending + ')을 입출고하려면 로그인하세요.'),
        el('button', { class: 'btn primary sm', type: 'button', onclick: () => renderAuth('login') }, '로그인')));
    if (S.publicLoaded) tabStatus(panel);
    else panel.append(el('div', { class: 'empty full' }, S.publicError || '불러오는 중…'));
    document.getElementById('app').replaceChildren(el('div', { class: 'app-shell' },
        el('header', { class: 'topbar' },
            el('div', null, el('h1', null, '위험물 보관소'), el('div', { class: 'who' }, '로그인 전 · 현황만 볼 수 있습니다')),
            el('div', { class: 'topbar-actions' },
                themeButton(),
                el('button', { class: 'btn ghost', type: 'button', onclick: openViewDialog }, '화면 설정'),
                el('button', { class: 'btn sm primary', type: 'button', onclick: () => renderAuth('login') }, '로그인'))),
        el('nav', { class: 'tabs', role: 'tablist' }, [['status', '현황'], ['move', '입출고'], ['audit', '기록'], ['items', '품목 관리']].map(([k, label]) =>
            el('button', { class: 'tab' + (k === 'status' ? ' active' : ''), type: 'button', role: 'tab', 'aria-selected': k === 'status',
                onclick: k === 'status' ? null : () => toast('로그인이 필요합니다.') }, label))),
        panel));
    if (!S.publicLoaded && !S.publicLoading) loadPublic();
}
async function loadPublic() {
    S.publicLoading = true; S.publicError = '';
    try { applySnapshot(await api('publicStatus')); S.publicLoaded = true; }
    catch (e) { S.publicError = e.message; }
    finally { S.publicLoading = false; }
    if (S.view === 'public') renderPublic();  // 그 사이 로그인 화면으로 갔으면 건드리지 않는다
}
function render() {
    if (!S.session || !S.user) { renderPublic(); return; }
    S.view = 'app';
    const tabs = [['status', '현황'], ['move', '입출고'], ['audit', '기록']];
    if (isAdmin()) tabs.push(['items', '품목 관리'], ['users', '사용자']);
    const tabBar = el('nav', { class: 'tabs', role: 'tablist' }, tabs.map(([k, label]) =>
        el('button', { class: 'tab' + (S.tab === k ? ' active' : ''), role: 'tab', 'aria-selected': S.tab === k, onclick: () => { S.tab = k; render(); } }, label)));
    const panel = el('main', { class: 'panel' });
    ({ status: tabStatus, move: tabMove, audit: tabAudit, items: tabItems, users: tabUsers }[S.tab])(panel);
    document.getElementById('app').replaceChildren(el('div', { class: 'app-shell' },
        el('header', { class: 'topbar' },
            el('div', null, el('h1', null, '위험물 보관소'), el('div', { class: 'who' }, S.user.name + ' · ' + ROLE_LABEL[S.user.role])),
            el('div', { class: 'topbar-actions' },
                themeButton(),
                el('button', { class: 'btn ghost', type: 'button', onclick: openViewDialog }, '화면 설정'),
                el('button', { class: 'btn ghost', type: 'button', onclick: openMyMenu }, '내 정보'))),
        tabBar, panel));
}
function openMyMenu() {
    const oldPw = el('input', { class: 'input', type: 'password', autocomplete: 'current-password' });
    const newPw = el('input', { class: 'input', type: 'password', autocomplete: 'new-password' });
    openDialog('내 정보', [
        el('div', { class: 'secondary' }, S.user.employeeId + ' · ' + S.user.name + ' · ' + ROLE_LABEL[S.user.role]),
        field('현재 비밀번호', oldPw), field('새 비밀번호 (' + PW_MIN + '자 이상)', newPw)
    ], close => {
        const save = el('button', { class: 'btn primary', type: 'button', onclick: () => guarded(save, async () => {
            if (newPw.value.length < PW_MIN) throw new Error('새 비밀번호는 ' + PW_MIN + '자 이상으로 해주세요.');
            await api('changePassword', { oldPasswordHash: await hashPw(oldPw.value, S.user.employeeId), newPasswordHash: await hashPw(newPw.value, S.user.employeeId) });
            toast('비밀번호를 바꿨습니다.'); close();
        }) }, '비밀번호 변경');
        const out = el('button', { class: 'btn danger', type: 'button', onclick: async () => { try { await api('logout'); } catch (e) { /* 이미 만료 */ } clearSession(); close(); render(); } }, '로그아웃');
        return el('div', { class: 'stack' }, el('div', { class: 'dialog-actions' }, save, out), el('button', { class: 'btn', type: 'button', onclick: close }, '닫기'));
    });
}

// ===== 현황 =====
function itemStockList(items) {
    if (!items.length) return null;
    return el('div', { class: 'list status-items' }, items.map(it => el('div', { class: 'list-item' },
        el('div', { class: 'grow' }, el('div', null, it.name), el('div', { class: 'muted num' }, it.code)),
        el('div', { class: 'num right' }, el('div', { class: 'strong' }, fmt(it.stockEA) + 'EA'), el('div', { class: 'muted' }, fmt(it.stockEA * it.literPerEA) + 'L')))));
}
function meterClass(p) { return p > 100 ? 'over' : p >= 90 ? 'warn' : ''; }
function tabStatus(panel) {
    const pct = S.maxMultiple ? S.totalMultiple / S.maxMultiple * 100 : 0;
    const total = el('section', { class: 'card full' },
        el('div', { class: 'card-head' }, el('h2', null, '전체 지정배수'), el('span', { class: 'muted' }, '허가 상한 ' + S.maxMultiple + '배')),
        el('div', { class: 'big-number' }, S.totalMultiple.toFixed(2) + '배'),
        el('div', { class: 'meter ' + meterClass(pct) }, el('span')),
        el('div', { class: 'secondary' }, '상한의 ' + pct.toFixed(1) + '% 사용'));
    total.querySelector('.meter > span').style.width = Math.min(100, pct) + '%';
    // 그룹별 허가 현황: 그룹마다 한 줄 요약, [자세히]를 누르면 그 아래에 품목별 재고가 펼쳐진다
    const rows = S.groups.map(g => {
        const p = g.permitL ? g.stockL / g.permitL * 100 : 0;
        const items = S.items.filter(i => i.active && i.group === g.name);
        const detail = itemStockList(items);
        const row = el('div', { class: 'group-row' },
            el('div', { class: 'group-row-head' },
                el('div', { class: 'grow' }, el('span', { class: 'strong' }, g.name), ' ', el('span', { class: 'muted' }, g.kind)),
                detail && el('button', { class: 'btn sm', type: 'button', 'aria-expanded': 'false', onclick: e => {
                    const open = detail.hidden;
                    detail.hidden = !open;
                    e.currentTarget.textContent = open ? '접기' : '자세히 (' + items.length + ')';
                    e.currentTarget.setAttribute('aria-expanded', String(open));
                    if (open) S.openGroups.add(g.name); else S.openGroups.delete(g.name);
                } }, '자세히 (' + items.length + ')')),
            el('div', { class: 'num secondary' }, el('span', { class: 'strong group-row-amount' }, fmt(g.stockL) + ' / ' + fmt(g.permitL) + 'L'), ' · ' + p.toFixed(1) + '% · 지정배수 ' + g.multiple.toFixed(2) + ' / ' + g.permitMultiple.toFixed(2) + '배'),
            el('div', { class: 'meter ' + meterClass(p) }, el('span')),
            detail);
        row.querySelector('.meter > span').style.width = Math.min(100, p) + '%';
        // 입출고 뒤 다시 그려도 펼쳐 둔 그룹은 그대로 펼쳐 둔다
        if (detail) {
            const btn = row.querySelector('.group-row-head .btn');
            const open = S.openGroups.has(g.name);
            detail.hidden = !open;
            btn.textContent = open ? '접기' : '자세히 (' + items.length + ')';
            btn.setAttribute('aria-expanded', String(open));
        }
        return row;
    });
    panel.append(total, el('section', { class: 'card full' }, el('h2', null, '그룹별 허가 현황'),
        rows.length ? el('div', { class: 'list' }, rows) : el('div', { class: 'empty' }, '등록된 그룹이 없습니다.')));
}

// ===== 입출고 (모바일 핵심 화면) =====
function tabMove(panel) {
    if (!canMove()) panel.append(el('div', { class: 'card full secondary' }, '열람자는 입출고를 입력할 수 없습니다. 입력이 필요하면 책임자에게 권한을 요청하세요.'));
    const active = S.items.filter(i => i.active);
    if (!active.length) panel.append(el('div', { class: 'empty' }, '등록된 품목이 없습니다. 책임자가 "품목 관리"에서 품목을 추가해주세요.'));
    S.groups.forEach(g => {
        const items = active.filter(i => i.group === g.name);
        if (!items.length) return;
        panel.append(el('section', { class: 'card' }, el('h2', null, g.name),
            el('div', { class: 'list' }, items.map(it => el('div', { class: 'list-item' },
                el('div', { class: 'grow' }, el('div', null, it.name), el('div', { class: 'muted num' }, it.code + ' · 1EA = ' + fmt(it.literPerEA) + 'L')),
                el('div', { class: 'num right' }, el('div', { class: 'strong' }, fmt(it.stockEA) + 'EA'), el('div', { class: 'muted' }, fmt(it.stockEA * it.literPerEA) + 'L')),
                canMove() && el('button', { class: 'btn sm primary', type: 'button', onclick: () => openMoveDialog(it) }, '입출고'))))));
    });
}
function openMoveDialog(item, presetType) {
    // 처음엔 입고·출고 둘 다 선택 안 된 상태. 하나를 골라야 [확정]이 눌린다(잘못된 구분으로 기록되는 것 방지)
    let type = presetType === 'in' || presetType === 'out' ? presetType : '';
    let ok = null;
    const qty = el('input', { class: 'input num', type: 'number', inputmode: 'numeric', min: '1', max: '100', value: '1' });
    const memo = el('input', { class: 'input', maxlength: '200', placeholder: '선택 사항' });
    const seg = el('div', { class: 'seg', role: 'group', 'aria-label': '입출고 구분' });
    const summary = el('div', { class: 'secondary num' });
    const refresh = () => {
        seg.replaceChildren(...[['in', '입고'], ['out', '출고']].map(([k, l]) => el('button', { type: 'button', class: type === k ? 'selected' : '', 'aria-pressed': type === k ? 'true' : 'false', onclick: () => { type = k; refresh(); } }, l)));
        const n = Math.max(1, Math.floor(+qty.value) || 1);
        if (!type) {
            summary.textContent = '재고 ' + fmt(item.stockEA) + 'EA · 입고 또는 출고를 골라주세요';
            summary.style.color = '';
        } else {
            const after = item.stockEA + (type === 'in' ? n : -n);
            summary.textContent = '재고 ' + fmt(item.stockEA) + 'EA → ' + fmt(after) + 'EA (' + (type === 'in' ? '+' : '-') + fmt(n * item.literPerEA) + 'L)';
            summary.style.color = after < 0 ? 'var(--color-danger-text)' : '';
        }
        if (ok && !S.busy) ok.disabled = !type;
    };
    qty.addEventListener('input', refresh); refresh();
    openDialog(item.name, [el('div', { class: 'muted' }, item.group + ' · ' + item.code + ' · 1EA = ' + fmt(item.literPerEA) + 'L'), seg, field('수량(EA)', qty), summary, field('메모', memo)], close => {
        ok = el('button', { class: 'btn primary', type: 'button', disabled: !type, onclick: () => guarded(ok, async () => {
            if (!type) throw new Error('입고 또는 출고를 골라주세요.');
            const n = Math.floor(+qty.value);
            if (!(n >= 1 && n <= 100)) throw new Error('수량은 1~100EA입니다.');
            const j = await api('move', { itemId: item.id, type, qty: n, memo: memo.value });
            applySnapshot(j); close(); render();
            toast(item.name + ' ' + (type === 'in' ? '입고' : '출고') + ' ' + n + 'EA 기록됨', { action: { label: '방금 입력 취소', fn: () => undoMove(j.auditId) } });
        }) }, '확정');
        return el('div', { class: 'dialog-actions' }, ok, el('button', { class: 'btn', type: 'button', onclick: close }, '닫기'));
    });
}
function undoMove(auditId) {
    guarded(null, async () => { applySnapshot(await api('undo', { auditId })); render(); toast('입력을 취소했습니다.'); });
}

// ===== 기록(감사 기록) =====
async function tabAudit(panel) {
    const sel = el('select', { class: 'input', 'aria-label': '품목 필터', onchange: () => { S.auditItem = sel.value; render(); } },
        el('option', { value: '' }, '전체 품목'), S.items.map(i => el('option', { value: i.id, selected: S.auditItem === i.id }, i.name)));
    const box = el('div', { class: 'list' }, el('div', { class: 'empty' }, '불러오는 중…'));
    panel.append(el('section', { class: 'card full' }, el('div', { class: 'card-head' }, el('h2', null, '입출고·변경 기록'), el('span', { class: 'muted' }, '최근 100건')), sel, box));
    try {
        const j = await api('auditList', { itemId: S.auditItem, limit: 100 });
        if (!j.rows.length) { box.replaceChildren(el('div', { class: 'empty' }, '기록이 없습니다.')); return; }
        box.replaceChildren(...j.rows.map(r => {
            const isMove = r.action === 'in' || r.action === 'out' || r.action === 'undo';
            const kind = r.action === 'in' ? 'in' : r.action === 'out' ? 'out' : r.action === 'adjust' || r.action === 'undo' ? 'warn' : '';
            return el('div', { class: 'list-item' }, el('div', { class: 'grow stack tight' },
                el('div', { class: 'audit-line' }, el('span', { class: 'badge ' + kind }, ACTION_LABEL[r.action] || r.action), el('strong', null, r.itemName || ''),
                    r.qtyEA !== '' && el('span', { class: 'num' }, fmt(r.qtyEA) + 'EA (' + fmt(r.qtyL) + 'L)')),
                r.before !== '' && el('div', { class: 'num secondary' }, '재고 ' + fmt(r.before) + 'EA ', el('span', { class: 'arrow' }, '→'), ' ' + fmt(r.after) + 'EA'),
                r.memo && el('div', { class: 'secondary' }, r.memo),
                el('div', { class: 'audit-meta num' }, r.at + ' · ' + r.name + '(' + r.employeeId + ')'),
                canMove() && (r.action === 'in' || r.action === 'out') && el('div', null, el('button', { class: 'btn ghost sm', type: 'button', onclick: () => undoMove(r.id) }, '이 입력 취소'))));
        }));
    } catch (e) { box.replaceChildren(el('div', { class: 'empty' }, e.message)); }
}

// ===== 품목 관리 (책임자) =====
function tabItems(panel) {
    panel.append(el('div', { class: 'row' }, el('button', { class: 'btn primary', type: 'button', onclick: openItemDialog }, '품목 추가')));
    S.groups.forEach(g => {
        const items = S.items.filter(i => i.group === g.name && i.active);  // 제거된 품목은 목록에서 숨김(시트·기록에는 남음)
        panel.append(el('section', { class: 'card' },
            el('div', { class: 'card-head' }, el('h2', null, g.name), el('button', { class: 'btn ghost sm', type: 'button', onclick: () => openGroupDialog(g) }, '허가량 수정')),
            el('div', { class: 'muted num' }, '지정수량 ' + fmt(g.unitL) + 'L · 허가 ' + fmt(g.permitL) + 'L · ' + g.kind),
            items.length ? el('div', { class: 'list' }, items.map(it => el('div', { class: 'list-item' },
                el('div', { class: 'grow' }, el('div', null, it.name, ' ', !it.active && el('span', { class: 'badge' }, '제거됨')), el('div', { class: 'muted num' }, it.code + ' · 1EA = ' + fmt(it.literPerEA) + 'L · 재고 ' + fmt(it.stockEA) + 'EA')),
                el('button', { class: 'btn sm', type: 'button', onclick: () => openItemMenu(it) }, '관리')))) : el('div', { class: 'empty' }, '품목 없음')));
    });
}
function openItemDialog() {
    const code = el('input', { class: 'input', maxlength: '30', placeholder: '예: 1000027' });
    const name = el('input', { class: 'input', maxlength: '60' });
    const group = el('select', { class: 'input' }, S.groups.map(g => el('option', { value: g.name }, g.name)));
    const per = el('input', { class: 'input num', type: 'number', inputmode: 'decimal', step: 'any', min: '0' });
    const init = el('input', { class: 'input num', type: 'number', inputmode: 'numeric', min: '0', value: '0' });
    openDialog('품목 추가', [field('품목코드', code), field('품명', name), field('그룹', group), field('1EA당 L', per), field('초기 재고(EA)', init)], close => {
        const ok = el('button', { class: 'btn primary', type: 'button', onclick: () => guarded(ok, async () => {
            applySnapshot(await api('itemAdd', { code: code.value, name: name.value, group: group.value, literPerEA: per.value, initialEA: init.value }));
            close(); render(); toast('품목을 추가했습니다.');
        }) }, '추가');
        return el('div', { class: 'dialog-actions' }, el('button', { class: 'btn', type: 'button', onclick: close }, '닫기'), ok);
    });
}
function openItemMenu(it) {
    openDialog(it.name, [el('div', { class: 'muted num' }, it.code + ' · 재고 ' + fmt(it.stockEA) + 'EA')], close => {
        const act = (label, fn, cls) => el('button', { class: 'btn ' + (cls || ''), type: 'button', onclick: () => { close(); fn(); } }, label);
        return el('div', { class: 'stack' },
            it.active && act('재고 조정', () => openAdjustDialog(it), 'primary'),
            act('이름·환산 수정', () => openItemEditDialog(it)),
            it.active ? act('품목 제거', () => guarded(null, async () => { applySnapshot(await api('itemSetActive', { itemId: it.id, active: false })); render(); toast('품목을 제거했습니다.'); }), 'danger')
                      : act('품목 복원', () => guarded(null, async () => { applySnapshot(await api('itemSetActive', { itemId: it.id, active: true })); render(); toast('품목을 복원했습니다.'); })),
            el('button', { class: 'btn', type: 'button', onclick: close }, '닫기'));
    });
}
function openAdjustDialog(it) {
    const val = el('input', { class: 'input num', type: 'number', inputmode: 'numeric', min: '0', value: String(it.stockEA) });
    const reason = el('textarea', { class: 'input', maxlength: '200', placeholder: '필수: 실사 결과, 파손 등' });
    openDialog('재고 조정 - ' + it.name, [el('div', { class: 'secondary num' }, '현재 재고 ' + fmt(it.stockEA) + 'EA'), field('조정 후 재고(EA)', val), field('사유 (감사 기록에 남습니다)', reason)], close => {
        const ok = el('button', { class: 'btn primary', type: 'button', onclick: () => guarded(ok, async () => {
            applySnapshot(await api('adjust', { itemId: it.id, newEA: val.value, reason: reason.value })); close(); render(); toast('재고를 조정했습니다.');
        }) }, '조정');
        return el('div', { class: 'dialog-actions' }, el('button', { class: 'btn', type: 'button', onclick: close }, '닫기'), ok);
    });
}
function openItemEditDialog(it) {
    const name = el('input', { class: 'input', maxlength: '60', value: it.name });
    const per = el('input', { class: 'input num', type: 'number', inputmode: 'decimal', step: 'any', min: '0', value: String(it.literPerEA) });
    openDialog('품목 수정', [field('품명', name), field('1EA당 L', per), el('div', { class: 'muted' }, '환산 L를 바꾸면 현재 재고(L)와 지정배수가 다시 계산됩니다.')], close => {
        const ok = el('button', { class: 'btn primary', type: 'button', onclick: () => guarded(ok, async () => {
            applySnapshot(await api('itemEdit', { itemId: it.id, name: name.value, literPerEA: per.value })); close(); render(); toast('수정했습니다.');
        }) }, '저장');
        return el('div', { class: 'dialog-actions' }, el('button', { class: 'btn', type: 'button', onclick: close }, '닫기'), ok);
    });
}
function openGroupDialog(g) {
    const unit = el('input', { class: 'input num', type: 'number', step: 'any', min: '0', value: String(g.unitL) });
    const permit = el('input', { class: 'input num', type: 'number', step: 'any', min: '0', value: String(g.permitL) });
    openDialog(g.name + ' 허가량', [field('지정수량(L)', unit), field('보관 허가량(L)', permit)], close => {
        const ok = el('button', { class: 'btn primary', type: 'button', onclick: () => guarded(ok, async () => {
            applySnapshot(await api('groupEdit', { group: g.name, unitL: unit.value, permitL: permit.value })); close(); render(); toast('저장했습니다.');
        }) }, '저장');
        return el('div', { class: 'dialog-actions' }, el('button', { class: 'btn', type: 'button', onclick: close }, '닫기'), ok);
    });
}

// ===== 사용자 관리 (책임자) =====
async function tabUsers(panel) {
    const box = el('div', { class: 'card full' }, el('div', { class: 'empty' }, '불러오는 중…'));
    panel.append(box);
    try {
        const j = await api('adminUsers');
        const order = { pending: 0, active: 1, disabled: 2, rejected: 3 };
        const users = j.users.slice().sort((a, b) => (order[a.status] ?? 9) - (order[b.status] ?? 9));
        const badge = st => 'badge ' + (st === 'pending' ? 'warn' : st === 'disabled' || st === 'rejected' ? 'danger' : '');
        box.replaceChildren(el('h2', null, '사용자'), el('div', { class: 'list' }, users.map(u => el('div', { class: 'list-item' },
            el('div', { class: 'grow' }, el('div', null, u.name, ' ', el('span', { class: badge(u.status) }, STATUS_LABEL[u.status] || u.status)),
                el('div', { class: 'muted num' }, u.employeeId + ' · ' + (u.team || '소속 미입력') + ' · ' + (ROLE_LABEL[u.role] || u.role) + ' · 가입 ' + u.joinedAt),
                u.status === 'rejected' && u.rejectReason && el('div', { class: 'secondary' }, '거절 사유: ' + u.rejectReason)),
            // 거절된 사람은 다시 가입 요청하면 '승인 대기'로 돌아오므로 여기서는 버튼을 두지 않는다
            u.employeeId !== S.user.employeeId && u.status !== 'rejected' && el('button', { class: 'btn sm' + (u.status === 'pending' ? ' primary' : ''), type: 'button', onclick: () => openUserDialog(u) }, u.status === 'pending' ? '승인·거절' : '관리')))));
    } catch (e) { box.replaceChildren(el('div', { class: 'empty' }, e.message)); }
}
function openUserDialog(u) {
    const role = el('select', { class: 'input' }, Object.entries(ROLE_LABEL).map(([k, l]) => el('option', { value: k, selected: k === (u.status === 'pending' ? 'viewer' : u.role) }, l)));
    const call = (btn, body, msg, close) => guarded(btn, async () => { await api('adminUserSet', Object.assign({ targetId: u.employeeId }, body)); close(); toast(msg); render(); });
    const info = el('div', { class: 'muted' }, '소속: ' + (u.team || '미입력') + ' · 가입 ' + u.joinedAt);
    openDialog(u.name + ' (' + u.employeeId + ')', [info, field('권한', role)], close => {
        if (u.status === 'pending') {
            const ok = el('button', { class: 'btn primary', type: 'button', onclick: () => call(ok, { op: 'approve', role: role.value }, '승인했습니다.', close) }, '승인');
            const reason = el('textarea', { class: 'input', maxlength: '200', placeholder: '예: 사번이 확인되지 않습니다. 소속을 정확히 적어 다시 요청해주세요.' });
            const no = el('button', { class: 'btn danger', type: 'button', onclick: () => guarded(no, async () => {
                if (!reason.value.trim()) { reason.focus(); throw new Error('거절 사유를 입력해주세요.'); }
                await api('adminUserSet', { targetId: u.employeeId, op: 'reject', reason: reason.value.trim() });
                close(); toast('가입 요청을 거절했습니다.'); render();
            }) }, '거절');
            return el('div', { class: 'stack' },
                el('div', { class: 'dialog-actions' }, el('button', { class: 'btn', type: 'button', onclick: close }, '닫기'), ok),
                field('거절 사유 (본인이 로그인하면 보입니다)', reason), no);
        }
        const tmp = el('input', { class: 'input', type: 'password', placeholder: '임시 비밀번호 (' + PW_MIN + '자 이상)', autocomplete: 'new-password' });
        const saveRole = el('button', { class: 'btn primary', type: 'button', onclick: () => call(saveRole, { op: 'setRole', role: role.value }, '권한을 바꿨습니다.', close) }, '권한 저장');
        const toggle = el('button', { class: 'btn ' + (u.status === 'active' ? 'danger' : ''), type: 'button', onclick: () => call(toggle, { op: u.status === 'active' ? 'disable' : 'enable' }, '변경했습니다.', close) }, u.status === 'active' ? '사용 중지' : '사용 재개');
        const reset = el('button', { class: 'btn', type: 'button', onclick: () => guarded(reset, async () => {
            if (tmp.value.length < PW_MIN) throw new Error('임시 비밀번호는 ' + PW_MIN + '자 이상으로 해주세요.');
            await api('adminUserSet', { targetId: u.employeeId, op: 'resetPassword', newPasswordHash: await hashPw(tmp.value, u.employeeId) });
            close(); toast('임시 비밀번호로 초기화했습니다. 본인에게 전달 후 변경하도록 안내하세요.');
        }) }, '비밀번호 초기화');
        return el('div', { class: 'stack' }, saveRole, field('비밀번호 초기화', tmp), reset, toggle, el('button', { class: 'btn', type: 'button', onclick: close }, '닫기'));
    });
}

// ===== 시작 =====
// QR 주소: https://…/?item=품목코드 → 로그인 후 그 품목의 입출고 창이 바로 열린다
function consumeQrItem() {
    const p = new URLSearchParams(location.search).get('item');
    if (p) { sessionStorage.setItem('hz_item', p.slice(0, 30)); history.replaceState(null, '', location.pathname); }
    const code = sessionStorage.getItem('hz_item');
    if (!code || !S.user) return;
    sessionStorage.removeItem('hz_item');
    const it = S.items.find(i => i.code === code && i.active);
    if (!it) { toast('QR의 품목을 찾을 수 없습니다.', { error: true }); return; }
    S.tab = 'move'; render();
    if (canMove()) openMoveDialog(it); else toast('열람자는 입출고를 입력할 수 없습니다.', { error: true });
}
async function boot() {
    try { applySnapshot(await api('load')); } catch (e) { toast(e.message, { error: true }); render(); return; }
    render(); consumeQrItem();
}
(function start() {
    consumeQrItem();
    S.session = loadSession();
    if (S.session) { document.getElementById('app').replaceChildren(el('div', { class: 'empty' }, '불러오는 중…')); boot(); }
    else renderPublic();
})();
