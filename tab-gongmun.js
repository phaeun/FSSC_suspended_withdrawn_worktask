// tab-gongmun.js — 공문 만들기 (심사일정 안내 공문: 입력 → 미리보기 → Word / PDF 다운로드)
//
// 보안 메모
// - Word 양식(.docx)은 이 저장소(GitHub, 공개)에 올리지 않는다. 탭에서 한 번 등록하면 Firestore(dashboard 컬렉션,
//   로그인한 사람만 읽기/쓰기)에 저장되어 팀 전체가 같이 쓴다. 코드에는 계좌번호·로고 같은 양식 내용이 들어 있지 않다.
// - 입력한 업체 정보는 브라우저 안에서만 처리되고 어디에도 저장·전송되지 않는다.

import {merged, addLog} from './core.js';
import {parseNotice, fillNotice, noticePageHtml, duotone, cutout} from './gongmun-docx.js';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const XMLNS = 'http://www.w3.org/XML/1998/namespace';

const NAMES = {FSSC: 'FSSC 22000 Ver 6', ISO: 'ISO 22000:2018', SUSP: '정지 통보서', WITH: '철회 통보서'};
const DOCNAME = {FSSC: '심사공문', ISO: '심사공문', SUSP: '정지공문', WITH: '철회공문'};
const ALL = ['FSSC', 'ISO', 'SUSP', 'WITH'];
const isN = k => k === 'SUSP' || k === 'WITH';
const COSTS = {FSSC: [['admin', '행정비'], ['audit', '심사비'], ['travel', '교통비']], ISO: [['audit', '심사비']]};
const KEY = {FSSC: 'gongmunTpl_FSSC', ISO: 'gongmunTpl_ISO', SUSP: 'gongmunTpl_SUSP', WITH: 'gongmunTpl_WITH'};

const TPL = {FSSC: null, ISO: null, SUSP: null, WITH: null}; // 등록된 양식 (파싱 결과)
let root = null, inited = false, tplLoading = null, pdfBusy = false;

// ───────────────────────── 작은 도우미 ─────────────────────────
const $ = id => document.getElementById(id);
const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;'}[c]));
const fmtNum = n => n.toLocaleString('en-US');
const won = n => '\\ ' + fmtNum(n);
const numOf = s => { const d = String(s || '').replace(/[^\d]/g, ''); return d === '' ? null : parseInt(d, 10); };
const scheme = () => document.querySelector('input[name="gm-scheme"]:checked').value;
function say(type, text) { const m = $('gm-msg'); if (m) { m.className = 'gm-msg ' + type; m.textContent = text; } }

function b64ToBuf(b64) { const bin = atob(b64); const u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return u.buffer; }
function bufToB64(buf) { const u = new Uint8Array(buf); let s = ''; const C = 0x8000; for (let i = 0; i < u.length; i += C) s += String.fromCharCode.apply(null, u.subarray(i, i + C)); return btoa(s); }

const kids = (el, name) => Array.prototype.filter.call(el.children, c => c.namespaceURI === W && c.localName === name);
function paraText(p) {
  let s = '';
  const all = p.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    const e = all[i];
    if (e.namespaceURI !== W) continue;
    if (e.localName === 't') s += e.textContent; else if (e.localName === 'br') s += '\n';
  }
  return s;
}
const cellText = (tr, i) => { const tc = kids(tr, 'tc')[i]; return tc ? kids(tc, 'p').map(paraText).join('\n').trim() : ''; };
function costKey(k, label) {
  if (label === 'Subtotal') return 'sub';
  if (label === 'Total') return 'tot';
  if (k === 'FSSC') { if (label === '행정비') return 'admin'; if (label === '심사비') return 'audit'; if (label === '교통비') return 'travel'; }
  else if (/^ISO 22000/.test(label)) return 'audit';
  return null;
}

// ───────────────────────── 양식 저장·불러오기 (Firestore) ─────────────────────────
async function parseTpl(buf, k) {
  const zip = await JSZip.loadAsync(buf);
  const f = zip.file('word/document.xml');
  if (!f) throw new Error('word/document.xml 없음');
  const xml = await f.async('string');
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length) throw new Error('양식 XML 오류');
  const body = doc.getElementsByTagNameNS(W, 'body')[0];
  const ps = kids(body, 'p'), tbls = kids(body, 'tbl');
  if (tbls.length < 3) throw new Error('양식 구조가 예상과 다릅니다 (표 ' + tbls.length + '개)');
  const tx = ps.map(paraText);
  const idx = re => tx.findIndex(t => re.test(t));
  const iPay = idx(/지불\s*및\s*기타/);
  const info = {
    sender: (tx[3] || '').trim(),
    title: (tx[4] || '').trim(),
    greet: (tx[idx(/^귀사의 일익/)] || '').trim(),
    body: (tx[idx(/드리오니/)] || '').trim(),
    arae: (tx[idx(/아\s*래/)] || '- 아 래 -').trim(),
    hOrg: (tx[idx(/조직\s*및\s*인증정보/)] || '조직 및 인증정보').trim(),
    hCost: (tx[idx(/비용\s*정보/)] || '비용 정보').trim().replace(/^\d+\)\s*/, ''),
    hAudit: (tx[idx(/심사\s*정보/)] || '심사 정보').trim().replace(/^\d+\)\s*/, ''),
    hPay: (tx[iPay] || '지불 및 기타 조건').trim().replace(/^\d+\)\s*/, ''),
    pay: iPay >= 0 ? [tx[iPay + 1], tx[iPay + 2]].filter(t => t && t.trim()).map(t => t.trim()) : [],
    hSettle: (tx[idx(/결제\s*정보/)] || '결제 정보').trim().replace(/^\d+\)\s*/, ''),
    account: (tx[idx(/^\s*계좌번호/)] || '').trim(),
    inquiry: (tx[idx(/기타\s*문의사항/)] || '').trim(),
    company: (() => { for (let i = tx.length - 1; i >= 0; i--) if (tx[i].trim()) return tx[i].trim(); return ''; })(),
    orgLabels: kids(tbls[0], 'tr').map(tr => cellText(tr, 0)),
    costRows: kids(tbls[1], 'tr').map(tr => ({label: cellText(tr, 0), c1: cellText(tr, 1), c2: cellText(tr, 2)})),
    auditLabels: kids(tbls[2], 'tr').map(tr => cellText(tr, 0)),
    headerLines: [], logo: null, wm: null, stamp: null,
  };
  // 머리글 문구 / 이미지 (로고, 워터마크) / 도장
  const relMap = async path => {
    const rf = zip.file(path); const m = {};
    if (!rf) return m;
    (await rf.async('string')).replace(/<Relationship [^>]*>/g, r => {
      const id = /Id="([^"]+)"/.exec(r), tg = /Target="([^"]+)"/.exec(r);
      if (id && tg) m[id[1]] = tg[1];
      return r;
    });
    return m;
  };
  const imgData = async target => {
    const zf = zip.file('word/' + target.replace(/^\.?\//, ''));
    if (!zf) return null;
    const ext = (target.split('.').pop() || 'png').toLowerCase();
    const mime = ext === 'jpg' || ext === 'jpeg' ? 'image/jpeg' : ext === 'gif' ? 'image/gif' : 'image/png';
    return 'data:' + mime + ';base64,' + await zf.async('base64');
  };
  const anchors = async (xmlStr, rels) => {
    const d = new DOMParser().parseFromString(xmlStr, 'application/xml');
    const out = [];
    Array.prototype.forEach.call(d.getElementsByTagNameNS(WP, 'anchor'), an => {
      const blip = an.getElementsByTagNameNS(A, 'blip')[0];
      const ext = an.getElementsByTagNameNS(WP, 'extent')[0];
      if (!blip || !ext) return;
      const ph = an.getElementsByTagNameNS(WP, 'positionH')[0], pv = an.getElementsByTagNameNS(WP, 'positionV')[0];
      const off = n => { const o = n && n.getElementsByTagNameNS(WP, 'posOffset')[0]; return o ? parseInt(o.textContent, 10) / 9525 : 0; };
      out.push({target: rels[blip.getAttributeNS(R, 'embed')], w: parseInt(ext.getAttribute('cx'), 10) / 9525, h: parseInt(ext.getAttribute('cy'), 10) / 9525, x: off(ph), y: off(pv)});
    });
    return out;
  };
  try {
    const hf = zip.file('word/header1.xml');
    if (hf) {
      const hxml = await hf.async('string');
      const hrels = await relMap('word/_rels/header1.xml.rels');
      const hd = new DOMParser().parseFromString(hxml, 'application/xml');
      const lines = [];
      Array.prototype.forEach.call(hd.getElementsByTagNameNS(W, 'p'), p => { const t = paraText(p).replace(/\s+/g, ' ').trim(); if (t) lines.push(t); });
      info.headerLines = lines;
      const an = (await anchors(hxml, hrels)).filter(a => a.target);
      an.sort((a, b) => a.w - b.w);
      if (an[0]) info.logo = {src: await imgData(an[0].target), w: an[0].w, h: an[0].h};
      if (an[1]) info.wm = {src: await imgData(an[1].target), w: an[1].w, h: an[1].h};
    }
    const drels = await relMap('word/_rels/document.xml.rels');
    if (info.wm) {
      try {
        const th = zip.file('word/theme/theme1.xml');
        const tm = th ? /<a:accent1>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"/.exec(await th.async('string')) : null;
        info.wm.src = await duotone(info.wm.src, tm ? tm[1] : '4F81BD');
      } catch (e) { console.warn('워터마크 색 보정 실패:', e); }
    }
    const dan = (await anchors(xml, drels)).filter(a => a.target);
    if (dan[0]) {
      info.stamp = {src: await imgData(dan[0].target), w: dan[0].w, h: dan[0].h, x: dan[0].x, y: dan[0].y, target: dan[0].target};
      try { info.stamp.png = await cutout(info.stamp.src); info.stamp.src = info.stamp.png; } catch (e) { console.warn('도장 배경 제거 실패:', e); }
    }
  } catch (e) { console.warn('공문 양식 이미지 읽기 실패(미리보기에서만 빠짐):', e); }
  return {k, buf, info};
}

const parseAny = (buf, k) => isN(k) ? parseNotice(JSZip, buf, k) : parseTpl(buf, k);

async function loadTemplates() {
  if (tplLoading) return tplLoading;
  tplLoading = (async () => {
    if (!window.FS) return;
    for (const k of ALL) {
      try {
        const b64 = await window.FS.load(KEY[k]);
        if (b64 && typeof b64 === 'string') TPL[k] = await parseAny(b64ToBuf(b64), k);
      } catch (e) { console.error('공문 양식 불러오기 실패:', k, e); }
    }
  })();
  await tplLoading;
  tplLoading = null;
  refreshTplUI();
  renderPreview();
}

async function registerTpl(k, file) {
  try {
    const buf = await file.arrayBuffer();
    const t = await parseAny(buf, k);
    const b64 = bufToB64(buf);
    if (b64.length > 800000) throw new Error('양식 파일이 너무 큽니다 (Firestore 문서 1MB 제한). 이미지를 줄여 주세요.');
    if (!window.FS) throw new Error('Firebase에 연결되어 있지 않습니다.');
    await window.FS.save(KEY[k], b64);
    // FS.save는 실패해도 예외를 던지지 않으므로 다시 읽어서 정말 저장됐는지 확인
    const back = await window.FS.load(KEY[k]);
    if (back !== b64) throw new Error('저장 확인에 실패했습니다. Firestore 보안 규칙에서 dashboard 컬렉션 쓰기가 허용되어 있는지 확인이 필요합니다.');
    TPL[k] = t;
    refreshTplUI(); renderPreview();
    say('ok', NAMES[k] + ' 양식을 등록했습니다. (팀 전체가 같이 사용합니다)');
  } catch (e) {
    say('err', '양식을 등록하지 못했습니다: ' + (e && e.message ? e.message : e));
  }
}

function refreshTplUI() {
  ALL.forEach(k => {
    const s = $('gm-st-' + k); if (!s) return;
    s.textContent = TPL[k] ? '등록됨' : '미등록'; s.className = 'gm-st' + (TPL[k] ? ' on' : '');
  });
  const n = ALL.filter(k => TPL[k]).length;
  const sum = $('gm-tpl-sum'); if (sum) sum.textContent = '· ' + n + '/' + ALL.length + ' 등록됨';
  const det = $('gm-tpl-card'); if (det && n < ALL.length && !det.dataset.touched) det.open = true;
  fillNoticeSelects();
}

// ───────────────────────── 입력값 모으기 ─────────────────────────
const pad2 = n => String(n).padStart(2, '0');
const iso = d => d.y + '-' + pad2(d.m) + '-' + pad2(d.d);
const validD = (y, m, d) => { const t = new Date(y, m - 1, d); return t.getFullYear() === y && t.getMonth() === m - 1 && t.getDate() === d; };
// 날짜 칸 해석: 2026-12-07 / 2026.12.07 / 20261207 / 12/7 / 12-07 / 1207 → {y,m,d}. 빈칸 null, 해석 불가 false.
// 연도가 없으면 기준일(ref)의 연도를 쓰되, 기준일보다 tol일 넘게 앞서면 다음 해로 본다 (tol이 null이면 그대로).
function parseD(str, ref, tol) {
  const s = String(str || '').trim(); if (!s) return null;
  let x, y, m, d, full = true;
  if ((x = /^(\d{4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})\s*일?$/.exec(s))) { y = +x[1]; m = +x[2]; d = +x[3]; }
  else if ((x = /^(\d{4})(\d{2})(\d{2})$/.exec(s))) { y = +x[1]; m = +x[2]; d = +x[3]; }
  else if ((x = /^(\d{1,2})\s*[-./월]\s*(\d{1,2})\s*일?$/.exec(s)) || (x = /^(\d{2})(\d{2})$/.exec(s))) { m = +x[1]; d = +x[2]; full = false; }
  else return false;
  if (!full) {
    const r = ref || {y: new Date().getFullYear(), m: 1, d: 1};
    y = r.y;
    if (tol !== null && tol !== undefined && validD(y, m, d) && new Date(y, m - 1, d) < new Date(r.y, r.m - 1, r.d - tol)) y++;
  }
  return validD(y, m, d) ? {y, m, d} : false;
}
const names = s => (s || '').split(/[,，、]/).map(x => x.trim()).filter(Boolean).join(', ');
// 시작일 - 종료일. 종료일이 없거나 시작일과 같으면 시작일만 표기. 항상 2026-11-28 형식.
function range(a, b) { if (!a) return ''; return (b && iso(b) !== iso(a)) ? iso(a) + ' - ' + iso(b) : iso(a); }
const costMode = () => document.querySelector('input[name="gm-cm"]:checked').value;
function hint(id, d, raw) { const e = $(id); if (!e) return; e.textContent = d ? iso(d) : (raw && d === false ? '날짜를 인식하지 못했어요' : ''); e.className = 'gm-dh' + (raw && d === false ? ' bad' : ''); }

function collect() {
  const k = scheme(), mode = costMode(), miss = [], v = {cost: {}, note: {}, mode};
  const val = id => ($(id).value || '').trim();
  const need = (id, label) => { const x = val(id); if (!x) miss.push(label); return x; };
  const now = new Date(), today = {y: now.getFullYear(), m: now.getMonth() + 1, d: now.getDate()};
  // 발행일 (우측 상단 날짜)
  let issue = parseD($('gm-date').value, today, null);
  hint('gm-h-date', issue, $('gm-date').value);
  if (!issue) { miss.push('발행일'); issue = today; } else v.dateText = issue.y + '년 ' + issue.m + '월 ' + issue.d + '일';
  v.company = need('gm-company', '회사명'); v.to = v.company;
  v.docno = need('gm-docno', '문서번호'); v.atype = val('gm-atype');
  v.job = val('gm-job'); v.address = val('gm-addr'); v.scope = need('gm-scope', '인증범위');
  let s = 0;
  if (mode === 'full') {
    COSTS[k].forEach(c => {
      v.note[c[0]] = val('gm-n-' + c[0]);
      const n = numOf($('gm-c-' + c[0]).value);
      if (n === null) miss.push(c[1] + ' 금액 (없으면 0)'); else { v.cost[c[0]] = n; s += n; }
    });
  } else if (mode === 'total') {
    const n = numOf($('gm-c-sub').value);
    if (n === null) miss.push('Subtotal 금액'); else s = n;
  }
  v.sub = s; v.tot = Math.round(s * 1.1);
  const D = {};
  [['s1', '1단계 시작일', issue, 60], ['s2', '2단계 시작일', issue, 60]].forEach(a => {
    D[a[0]] = parseD($('gm-' + a[0]).value, a[2], a[3]); hint('gm-h-' + a[0], D[a[0]], $('gm-' + a[0]).value);
    if (D[a[0]] === false) miss.push(a[1] + ' 형식');
  });
  [['e1', 's1', '1단계 종료일'], ['e2', 's2', '2단계 종료일']].forEach(a => {
    const st = D[a[1]] || issue;
    D[a[0]] = parseD($('gm-' + a[0]).value, st, 0); hint('gm-h-' + a[0], D[a[0]], $('gm-' + a[0]).value);
    if (D[a[0]] === false) miss.push(a[2] + ' 형식');
    else if (D[a[0]] && D[a[1]] && iso(D[a[0]]) < iso(D[a[1]])) miss.push(a[2] + '이 시작일보다 빠릅니다');
  });
  const r1 = names($('gm-r1').value), r2 = names($('gm-r2').value);
  if (!D.s1) { if (D.s1 === null) miss.push('1단계 시작일'); }
  if (!r1) miss.push('1단계 심사원');
  if (!D.s2 !== !r2) miss.push('2단계는 시작일과 심사원을 함께 입력하거나 둘 다 비워 주세요');
  if (D.s2 === null && D.e2) miss.push('2단계 시작일');
  const md = id => { const x = val(id).replace(/\s*m\/?d$/i, ''); if (!x) return null; const n = parseFloat(x); return isFinite(n) && n > 0 ? n.toFixed(1) + 'M/D' : false; };
  const m1 = md('gm-m1'), m2 = md('gm-m2');
  if (m1 === null) miss.push('1단계 심사 공수(M/D)'); else if (m1 === false) miss.push('1단계 심사 공수(M/D) 형식');
  if (D.s2 && r2) { if (m2 === null) miss.push('2단계 심사 공수(M/D)'); else if (m2 === false) miss.push('2단계 심사 공수(M/D) 형식'); }
  const two = !!(D.s2 && r2), lab1 = two ? '1단계 : ' : '';   // 2단계를 입력하면 자동으로 1단계/2단계 표기
  v.dates = [lab1 + range(D.s1 || null, D.e1 || null) + (m1 ? ' (' + m1 + ')' : '')]; v.auditors = [lab1 + r1 + ' 심사원'];
  if (D.s2 && r2) { v.dates.push('2단계 : ' + range(D.s2, D.e2 || null) + (m2 ? ' (' + m2 + ')' : '')); v.auditors.push('2단계 : ' + r2 + ' 심사원'); }
  return {k, v, miss};
}

// ───────────────────────── 정지/철회 통보서 입력값 ─────────────────────────
function collectN() {
  const k = scheme(), miss = [], v = {kind: k === 'SUSP' ? '정지' : '철회'};
  const val = id => ($(id).value || '').trim();
  const need = (id, label) => { const x = val(id); if (!x) miss.push(label); return x; };
  const now = new Date(), today = {y: now.getFullYear(), m: now.getMonth() + 1, d: now.getDate()};
  const dt = (id, label, tol) => {
    const d = parseD($(id).value, today, tol); hint(id.replace('gn-', 'gn-h-'), d, $(id).value);
    if (d === null) { miss.push(label); return ''; }
    if (d === false) { miss.push(label + ' 형식'); return ''; }
    return iso(d);
  };
  v.company = need('gn-company', '조직명'); v.address = need('gn-addr', '주소'); v.phone = need('gn-phone', '연락처');
  v.standard = 'FSSC 22000 V6'; v.certNo = need('gn-certno', '인증 번호');   // 표준은 FSSC 22000 V6 고정
  v.certDate = dt('gn-certdate', '인증서 발행일', null);
  v.actDate = dt('gn-actdate', v.kind + '일', null);
  v.docDate = dt('gn-docdate', '공문 날짜', null);
  v.reason = val('gn-reason'); v.reasonEtc = val('gn-reasonetc'); v.action = val('gn-action'); v.actionEtc = val('gn-actionetc');
  if (!v.reason && !v.reasonEtc) miss.push('사유 (선택 또는 기타)');
  if (!v.action && !v.actionEtc) miss.push('활동 (선택 또는 기타)');
  v.writer = need('gn-writer', '작성자');
  const seq = val('gn-seq').replace(/\D/g, '');
  if (!seq) miss.push('관리번호 일련번호');
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(v.docDate);
  v.mgmtNo = 'GIC-F-' + (k === 'SUSP' ? 'S' : 'W') + '-' + (m ? m[1].slice(2) + m[2] + m[3] : 'yymmdd') + '-' + (seq ? seq.padStart(3, '0') : '');
  $('gn-h-mgmt').textContent = v.mgmtNo;
  return {k, v, miss};
}
function fillNoticeSelects() {
  ['gn-reason', 'gn-action'].forEach(id => {
    const el = $(id); if (!el) return;
    const T = isN(scheme()) ? (TPL[scheme()] || TPL.SUSP || TPL.WITH) : (TPL.SUSP || TPL.WITH);
    const list = T && T.info && T.info.reasons ? (id === 'gn-reason' ? T.info.reasons : T.info.actions) : [];
    const cur = el.value;
    el.innerHTML = '<option value="">선택 안 함</option>' + list.map(x => `<option value="${esc(x)}">${esc(x)}</option>`).join('');
    el.value = list.indexOf(cur) >= 0 ? cur : '';
  });
  const w = $('gn-writer'), T2 = isN(scheme()) ? (TPL[scheme()] || TPL.SUSP || TPL.WITH) : (TPL.SUSP || TPL.WITH);
  if (w && !w.value && T2 && T2.info && T2.info.writer) w.value = T2.info.writer;
}

// ───────────────────────── Word 만들기 ─────────────────────────
function mkRun(doc, rPr, text) {
  const r = doc.createElementNS(W, 'w:r');
  if (rPr) r.appendChild(rPr.cloneNode(true));
  String(text).split('\n').forEach((line, i) => {
    if (i > 0) r.appendChild(doc.createElementNS(W, 'w:br'));
    const t = doc.createElementNS(W, 'w:t'); t.setAttributeNS(XMLNS, 'xml:space', 'preserve'); t.textContent = line; r.appendChild(t);
  });
  return r;
}
const paraRPr = p => { const pPr = kids(p, 'pPr')[0]; return pPr ? kids(pPr, 'rPr')[0] || null : null; };
const runRPr = r => kids(r, 'rPr')[0] || null;
// 앞의 keep개 run은 두고 나머지(및 맞춤법 표시)는 지운 뒤, run[tpl]과 같은 서식으로 새 글자를 넣는다
function setAfter(doc, p, keep, tpl, text) {
  const runs = kids(p, 'r');
  const rPr = runs[tpl] ? runRPr(runs[tpl]) : (runs.length ? runRPr(runs[runs.length - 1]) : paraRPr(p));
  const rm = [];
  Array.prototype.forEach.call(p.children, c => {
    if (c.namespaceURI !== W) return;
    if (c.localName === 'proofErr') rm.push(c);
    else if (c.localName === 'r' && runs.indexOf(c) >= keep) rm.push(c);
  });
  rm.forEach(c => p.removeChild(c));
  p.appendChild(mkRun(doc, rPr, text));
}
const cellP = (tr, i) => kids(kids(tr, 'tc')[i], 'p')[0];
const rowLabel = tr => Array.prototype.map.call(kids(tr, 'tc')[0].getElementsByTagNameNS(W, 't'), t => t.textContent).join('').trim();

// "1) 조직 및 인증정보"는 자동 번호(탭 간격이 넓음)라서, 다른 제목처럼 글자로 바꿔 간격을 맞춘다
function fixHeading1(doc, ps) {
  const p = ps.filter(q => /조직\s*및\s*인증정보/.test(paraText(q)))[0];
  if (!p) return;
  const pPr = kids(p, 'pPr')[0];
  if (pPr) {
    kids(pPr, 'numPr').concat(kids(pPr, 'pStyle'), kids(pPr, 'ind')).forEach(e => pPr.removeChild(e));
    const ind = doc.createElementNS(W, 'w:ind'); ind.setAttributeNS(W, 'w:firstLineChars', '200'); ind.setAttributeNS(W, 'w:firstLine', '360');
    const rp = kids(pPr, 'rPr')[0]; pPr.insertBefore(ind, rp || null);
  }
  const t = p.getElementsByTagNameNS(W, 't')[0];
  if (t) { t.setAttributeNS(XMLNS, 'xml:space', 'preserve'); t.textContent = '   1) ' + t.textContent; }
}
// 연속된 빈 줄은 최대 2줄까지만 남긴다 (비용 표 뒤에 빈 줄이 4개나 있음)
function compactBlanks(body) {
  let run = 0;
  Array.prototype.slice.call(body.children).forEach((e, i) => {
    if (e.namespaceURI !== W) return;
    if (e.localName === 'tbl') { run = 0; return; }
    if (e.localName !== 'p') return;
    const has = n => e.getElementsByTagNameNS(W, n).length;
    if (has('t') || has('drawing') || has('pict') || has('sectPr')) { run = 0; return; }
    if (i < 6) return;
    if (++run > 2) body.removeChild(e);
  });
}
// 줄 격자(18pt 간격)를 끄면 글자 크기대로 줄 간격이 잡혀 한 장에 들어간다
function fixGrid(body) {
  const sect = kids(body, 'sectPr')[0];
  const g = sect && kids(sect, 'docGrid')[0];
  if (g) g.removeAttributeNS(W, 'type');
}
// 맨 아래 회사명: 가운데 정렬 + 바탕체
function fixCompanyName(body) {
  const p = kids(body, 'p').filter(q => paraText(q).trim()).pop();
  if (!p) return;
  const pPr = kids(p, 'pPr')[0];
  if (pPr) kids(pPr, 'ind').forEach(e => pPr.removeChild(e));
  Array.prototype.forEach.call(p.getElementsByTagNameNS(W, 'r'), r => {
    let rPr = kids(r, 'rPr')[0];
    if (!rPr) { rPr = r.ownerDocument.createElementNS(W, 'w:rPr'); r.insertBefore(rPr, r.firstChild); }
    let f = kids(rPr, 'rFonts')[0];
    if (!f) { f = r.ownerDocument.createElementNS(W, 'w:rFonts'); rPr.insertBefore(f, rPr.firstChild); }
    ['ascii', 'eastAsia', 'hAnsi'].forEach(a => f.setAttributeNS(W, 'w:' + a, '바탕체'));
  });
}

function fillDoc(xml, k, v) {
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length) throw new Error('양식 XML을 읽지 못했습니다.');
  const body = doc.getElementsByTagNameNS(W, 'body')[0];
  const ps = kids(body, 'p'), tbls = kids(body, 'tbl');
  if (tbls.length < 3) throw new Error('양식 구조가 예상과 다릅니다. (표 ' + tbls.length + '개)');
  setAfter(doc, ps[0], 1, 1, v.dateText);   // 날짜
  setAfter(doc, ps[1], 2, 2, v.docno);      // 문서: [번호]
  setAfter(doc, ps[2], 2, 1, v.to);         // 수신: [수신]
  const o = kids(tbls[0], 'tr');
  setAfter(doc, cellP(o[0], 1), 0, 0, v.company + (v.job ? ' / ' + v.job : ''));
  if (v.address) setAfter(doc, cellP(o[1], 1), 0, 0, v.address);   // 주소 (비우면 양식대로 빈 칸)
  fixHeading1(doc, ps);
  setAfter(doc, cellP(o[2], 1), 0, 0, v.scope);
  const done = {};
  if (v.mode === 'full' || v.mode === 'total') {
    kids(tbls[1], 'tr').forEach((tr, i) => {
      const key = i === 0 ? null : costKey(k, rowLabel(tr));
      if (v.mode === 'total' && k === 'ISO' && key === 'audit') {   // ISO: "ISO 22000:2018"만 쓰고 금액 칸은 비움
        setAfter(doc, cellP(tr, 0), 0, 0, 'ISO 22000:2018'); setAfter(doc, cellP(tr, 1), 0, 0, ''); done.audit = 1; return;
      }
      if (v.mode === 'total' && i > 0 && key !== 'sub' && key !== 'tot' && !(k === 'FSSC' && i === 1)) { tbls[1].removeChild(tr); return; }  // Subtotal/Total만 남김
      if (!key) return;
      const amt = key === 'sub' ? v.sub : key === 'tot' ? v.tot : v.cost[key];
      setAfter(doc, cellP(tr, 1), 0, 0, won(amt));
      if (v.mode === 'full' && v.note[key]) setAfter(doc, cellP(tr, 2), 0, 0, v.note[key]);
      done[key] = 1;
    });
    const want = v.mode === 'total' ? (k === 'ISO' ? ['audit', 'sub', 'tot'] : ['sub', 'tot']) : k === 'FSSC' ? ['admin', 'audit', 'travel', 'sub', 'tot'] : ['audit', 'sub', 'tot'];
    want.forEach(n => { if (!done[n]) throw new Error("비용 표에서 '" + n + "' 행을 찾지 못했습니다."); });
  } else {
    // 비용 표 없이: "비용 정보" 제목 + 비용 표를 삭제하고, 뒤 번호를 하나씩 앞당김
    const head = ps.filter(p => /비용\s*정보/.test(paraText(p)))[0];
    if (!head) throw new Error("'비용 정보' 제목을 찾지 못했습니다.");
    let nx = tbls[1].nextSibling, kept = 0; const drop = [head, tbls[1]];
    while (nx) {
      if (nx.nodeType === 1 && nx.localName === 'p' && !nx.getElementsByTagNameNS(W, 't').length) { if (kept++ > 0) drop.push(nx); }
      else if (nx.nodeType === 1) break;
      nx = nx.nextSibling;
    }
    drop.forEach(e => e.parentNode.removeChild(e));
    kids(body, 'p').forEach(p => {
      const ts = Array.prototype.slice.call(p.getElementsByTagNameNS(W, 't'));
      const full = ts.map(t => t.textContent).join('');
      if (!/^\s*[3-9]\)\s*\S/.test(full)) return;
      for (let n = 0; n < ts.length; n++) {
        if (/[3-9]/.test(ts[n].textContent)) { ts[n].textContent = ts[n].textContent.replace(/[3-9]/, d => String(parseInt(d, 10) - 1)); break; }
      }
    });
  }
  const a = kids(tbls[2], 'tr');
  [[a[0], v.dates], [a[1], v.auditors]].forEach(pair => {
    const p0 = cellP(pair[0], 1), tc = p0.parentNode, st = pair[1];
    const clone = st.length > 1 ? p0.cloneNode(true) : null;
    setAfter(doc, p0, 0, 0, st[0]);
    if (clone) { setAfter(doc, clone, 0, 0, st[1]); tc.insertBefore(clone, p0.nextSibling); }
  });
  compactBlanks(body);
  fixGrid(body);
  fixCompanyName(body);
  let out = new XMLSerializer().serializeToString(doc);
  if (out.indexOf('<?xml') !== 0) out = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + out;
  return out;
}

// 다운로드 기록 → 대시보드 '기록' 탭 (예: 정심식품 · FSSC 심사공문 → PDF 다운로드)
function logDownload(c, fmt) {
  try {
    const std = isN(c.k) ? 'FSSC' : (c.k === 'FSSC' ? 'FSSC' : 'ISO');
    addLog({nameKo: c.v.company, jobNo: c.v.job || '', fieldLabel: std + ' ' + DOCNAME[c.k], valueLabel: fmt + ' 다운로드'});
  } catch (e) { console.warn('다운로드 기록 실패:', e); }
}
// 파일 이름 (예: GIC 심사일정안내_261118-103_우린바이오텍 FSSC SA / GIC-F-S-261126-004_아르뫼영농조합법인_Rev.3_Kr)
function fileBase(c) {
  const clean = x => String(x || '').replace(/[\\\/:*?"<>|]/g, '_').replace(/\s+/g, ' ').trim();
  const co = clean(c.v.company) || '공문';
  if (isN(c.k)) {
    const ft = TPL[c.k] && TPL[c.k].info.parts && TPL[c.k].info.parts.ftr ? (TPL[c.k].info.parts.ftr.xml.match(/<w:t[ >][^<]*<\/w:t>|<w:t>[^<]*<\/w:t>/g) || []).join('').replace(/<[^>]+>/g, '') : '';
    const rev = (/Rev\.\d+/.exec(ft) || ['Rev.3'])[0];
    return clean(c.v.mgmtNo) + '_' + co + '_' + rev + '_Kr';
  }
  const no = clean(String(c.v.docno || '').replace(/^GIC-/i, ''));
  return 'GIC 심사일정안내_' + no + '_' + co + ' ' + (c.k === 'FSSC' ? 'FSSC' : 'ISO 22000') + (c.v.atype ? ' ' + clean(c.v.atype) : '');
}
function saveBlob(blob, name) {
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
  document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000);
}

async function downloadWord() {
  const c = isN(scheme()) ? collectN() : collect();
  if (c.miss.length) { say('err', '입력이 필요합니다: ' + c.miss.join(', ')); return; }
  if (!TPL[c.k]) { say('err', NAMES[c.k] + ' 양식이 등록되어 있지 않습니다. 아래 "양식 등록"에서 파일을 선택해 주세요.'); $('gm-tpl-card').open = true; return; }
  renderPreview();
  if (overflow) { say('err', '내용이 한 장을 넘어 파일을 만들 수 없습니다. 인증범위·주소의 줄 수를 줄여 주세요.'); return; }
  try {
    const z = await JSZip.loadAsync(TPL[c.k].buf);
    const xml = await z.file('word/document.xml').async('string');
    z.file('word/document.xml', isN(c.k) ? fillNotice(xml, c.k, c.v) : fillDoc(xml, c.k, c.v));
    const sp = isN(c.k) ? null : TPL[c.k].info.stamp;
    if (sp && sp.png && /\.png$/i.test(sp.target) && z.file('word/' + sp.target.replace(/^\.?\//, ''))) z.file('word/' + sp.target.replace(/^\.?\//, ''), sp.png.split(',')[1], {base64: true});
    const blob = await z.generateAsync({type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'});
    saveBlob(blob, fileBase(c) + '.docx');
    logDownload(c, 'Word');
    say('ok', 'Word 파일을 내려받았습니다. (기록 탭에 남겼습니다)');
  } catch (e) { say('err', '만들지 못했습니다: ' + (e && e.message ? e.message : e)); }
}

// ───────────────────────── 미리보기 (A4 용지 모양) ─────────────────────────
const PW = 794, PH = 1123, ML = 68, MR = 75, CTOP = 206, CBOT = 1123 - 76;

function headerHtml(T) {
  let h = '';
  if (T.wm) h += `<img class="gm-wm" src="${T.wm.src}" style="width:${T.wm.w}px;height:${T.wm.h}px;left:${ML + (PW - ML - MR - T.wm.w) / 2}px;top:${CTOP + 150}px">`;
  if (T.logo) h += `<img class="gm-logo" src="${T.logo.src}" style="width:${T.logo.w}px;height:${T.logo.h}px;left:${ML}px;top:62px">`;
  h += `<div class="gm-hdr-txt">${(T.headerLines || []).map(l => `<div>${esc(l)}</div>`).join('')}</div>`;
  h += `<div class="gm-hdr-line"></div>`;
  return h;
}

function buildBlocks(k, v) {
  const T = TPL[k].info, blocks = [];
  const gap = h => `<div style="height:${h}px"></div>`;
  blocks.push(`<div class="gm-r">${esc(v.dateText || '')}</div>
    <div class="gm-b">문서: ${esc(v.docno)}</div>
    <div class="gm-b">수신: ${esc(v.to)}</div>
    <div class="gm-b">${esc(T.sender)}</div>
    <div class="gm-b">${esc(T.title)}</div>`);
  blocks.push(`<div class="gm-s gm-num" style="margin-top:12px"><span>1.</span><span>${esc(T.greet)}</span></div>
    <div class="gm-s gm-num"><span>2.</span><span>${esc(T.body).replace(/\n/g, '<br>')}</span></div>
    <div class="gm-b gm-c" style="margin-top:4px">${esc(T.arae)}</div>`);
  let n = 1;
  const row = (label, val) => `<tr><td class="gm-lb gm-ctr" style="width:95px">${esc(label)}</td><td>${val}</td></tr>`;
  const orgL = T.orgLabels;
  blocks.push(`<div class="gm-h gm-h2"><span>${n++}) ${esc(T.hOrg)}</span></div>
    <table class="gm-t" style="width:586px;margin-left:46px"><tbody>
    ${row(orgL[0] || '회사명/잡넘버', esc(v.company + (v.job ? ' / ' + v.job : '')))}
    ${row(orgL[1] || '주소', v.address ? esc(v.address).replace(/\n/g, '<br>') : '&nbsp;')}
    ${row(orgL[2] || '인증범위', esc(v.scope).replace(/\n/g, '<br>'))}</tbody></table>${v.mode === 'none' ? gap(16) : ''}`);
  if (v.mode !== 'none') {
    const rows = T.costRows.slice(1).map(r => {
      const key = costKey(k, r.label);
      if (v.mode === 'total' && k === 'ISO' && key === 'audit') return `<tr><td class="gm-lb gm-rt gm-bold" style="width:299px">ISO 22000:2018</td><td class="gm-rt gm-bold" style="width:218px"></td><td class="gm-ctr gm-bold"></td></tr>`;
      if (v.mode === 'total' && key !== 'sub' && key !== 'tot' && !(k === 'FSSC' && r === T.costRows[1])) return '';
      const amt = key === 'sub' ? v.sub : key === 'tot' ? v.tot : v.cost[key];
      const isItem = key !== 'sub' && key !== 'tot';
      const note = (key === 'sub' || key === 'tot') ? r.c2 : (v.mode === 'full' && key && v.note[key]) || '';
      return `<tr><td class="gm-lb gm-rt${isItem ? ' gm-bold' : ''}" style="width:299px">${esc(r.label)}</td>
        <td class="gm-rt gm-bold" style="width:218px">${key && amt != null ? esc(won(amt)) : ''}</td>
        <td class="gm-ctr gm-bold">${esc(note)}</td></tr>`;
    }).join('');
    const hd = T.costRows[0] || {label: '내용', c1: '비용', c2: '비고'};
    blocks.push(`<div class="gm-h gm-h2"><span>${n++}) ${esc(T.hCost)}</span></div>
      <table class="gm-t" style="width:587px;margin-left:46px"><tbody>
      <tr class="gm-lb"><td class="gm-ctr">${esc(hd.label)}</td><td class="gm-ctr gm-bold">${esc(hd.c1)}</td><td class="gm-ctr gm-bold">${esc(hd.c2)}</td></tr>${rows}</tbody></table>${gap(32)}`);
  }
  const aL = T.auditLabels;
  blocks.push(`<div class="gm-h gm-h2"><span>${n++}) ${esc(T.hAudit)}</span></div>
    <table class="gm-t gm-t8" style="width:586px;margin-left:46px"><tbody>
    <tr><td class="gm-lb gm-ctr" style="width:189px">${esc(aL[0] || '심사 예정일')}</td><td>${v.dates.map(esc).join('<br>')}</td></tr>
    <tr><td class="gm-lb gm-ctr">${esc(aL[1] || '심사원')}</td><td>${v.auditors.map(esc).join('<br>')}</td></tr></tbody></table>${gap(16)}`);
  blocks.push(`<div class="gm-h gm-h2"><span>${n++}) ${esc(T.hPay)}</span></div>
    ${T.pay.map((t, i) => `<div class="gm-s gm-num gm-num2"><span>(${i + 1})</span><span>${esc(t)}</span></div>`).join('')}${gap(16)}`);
  blocks.push(`<div class="gm-h gm-h2"><span>${n++}) ${esc(T.hSettle)}</span></div>
    <div class="gm-b" style="margin:4px 0 4px 62px;font-size:12px">${esc(T.account)}</div>
    <div class="gm-s gm-num"><span>3.</span><span>${esc(T.inquiry)}</span></div>`);
  const st = T.stamp;
  blocks.push(`<div class="gm-co" style="position:relative;height:48px;margin-top:14px">
    ${st ? `<img src="${st.src}" style="position:absolute;width:${st.w}px;height:${st.h}px;left:${st.x}px;top:${st.y - 22}px">` : ''}
    <div class="gm-coname">${esc(T.company)}</div></div>`);
  return blocks;
}

let overflow = false;
function renderPreview() {
  const stage = $('gm-stage'); if (!stage) return;
  const k = scheme();
  if (isN(k)) return renderNotice(k);
  overflow = false; const warn = $('gm-warn'); if (warn) warn.textContent = '';
  if (!TPL[k]) {
    stage.style.transform = 'none'; $('gm-stagewrap').style.height = 'auto';
    stage.innerHTML = `<div class="gm-empty">${esc(NAMES[k])} Word 양식이 등록되면 여기에 공문 미리보기가 표시됩니다.<br>아래 “양식 등록”에서 파일을 선택해 주세요.</div>`;
    return;
  }
  const c = collect(), v = c.v, T = TPL[k].info;
  stage.innerHTML = '';
  const pg = document.createElement('div'); pg.className = 'gm-page'; pg.innerHTML = headerHtml(T);
  const ct = document.createElement('div'); ct.className = 'gm-pc'; pg.appendChild(ct); stage.appendChild(pg);
  buildBlocks(k, v).forEach(html => { const d = document.createElement('div'); d.innerHTML = html; ct.appendChild(d); });
  const last = ct.lastElementChild, nm = last && last.querySelector('.gm-coname');
  overflow = !!nm && (last.offsetTop + nm.offsetTop + nm.offsetHeight) > ct.clientHeight;
  if (warn && overflow) warn.textContent = '⚠ 내용이 길어 공문이 한 장을 넘습니다. 인증범위·주소의 줄 수를 줄여 주세요. (넘치는 동안은 파일을 만들 수 없습니다)';
  fitPreview();
}

// 정지/철회 통보서: 채워진 Word 내용을 그대로 화면에 그린다
function renderNotice(k) {
  const stage = $('gm-stage'), warn = $('gm-warn');
  overflow = false; warn.textContent = '';
  if (!TPL[k]) {
    stage.style.transform = 'none'; $('gm-stagewrap').style.height = 'auto';
    stage.innerHTML = `<div class="gm-empty">${esc(NAMES[k])} Word 양식이 등록되면 여기에 공문 미리보기가 표시됩니다.<br>위의 “양식 등록”에서 파일을 선택해 주세요.</div>`;
    return;
  }
  const T = TPL[k], pgi = T.info.page, c = collectN();
  let html;
  try { html = noticePageHtml(T, fillNotice(T.info.docXml, k, c.v)); }
  catch (e) { stage.innerHTML = `<div class="gm-empty">미리보기를 만들지 못했습니다: ${esc(e.message || e)}</div>`; return; }
  stage.innerHTML = '';
  const pg = document.createElement('div'); pg.className = 'gm-page gn'; pg.style.width = pgi.w + 'px'; pg.style.height = pgi.h + 'px';
  pg.innerHTML = `<div class="gn-hdr" style="left:${pgi.l}px;top:${pgi.hd}px;width:${pgi.w - pgi.l - pgi.r}px">${html.hdr}</div>
    <div class="gn-body" style="left:${pgi.l}px;top:${pgi.t}px;width:${pgi.w - pgi.l - pgi.r}px">${html.body}</div>
    <div class="gn-ftr" style="left:${pgi.l}px;bottom:${pgi.ft}px;width:${pgi.w - pgi.l - pgi.r}px">${html.ftr}</div>`;
  stage.appendChild(pg);
  const hd = pg.querySelector('.gn-hdr'), bd = pg.querySelector('.gn-body');
  const top = Math.max(pgi.t, pgi.hd + hd.offsetHeight);
  bd.style.top = top + 'px'; bd.style.height = (pgi.h - pgi.b - top) + 'px';
  { const ps = Array.from(bd.querySelectorAll('.gn-p')).filter(p => (p.textContent || '').replace(/[\s\u200b]/g, '')); const lp = ps[ps.length - 1];
    const br = bd.getBoundingClientRect(), sc = br.width ? br.width / bd.offsetWidth : 1;
    overflow = !!lp && ((lp.getBoundingClientRect().bottom - br.top) / sc) > bd.clientHeight + 1; }
  if (overflow) warn.textContent = '⚠ 내용이 길어 공문이 한 장을 넘습니다. 주소·사유(기타)의 길이를 줄여 주세요. (넘치는 동안은 파일을 만들 수 없습니다)';
  fitPreview();
}

function fitPreview() {
  const wrap = $('gm-stagewrap'), stage = $('gm-stage');
  if (!wrap || !stage || !stage.firstChild || !stage.querySelector('.gm-page')) return;
  const avail = wrap.parentNode.clientWidth - 2, pw = stage.querySelector('.gm-page').offsetWidth || PW;
  const s = avail > 0 ? Math.min(1, avail / pw) : 1;
  stage.style.transformOrigin = 'top left'; stage.style.transform = 'scale(' + s + ')';
  wrap.style.height = Math.ceil(stage.offsetHeight * s) + 'px';
}

// ───────────────────────── PDF 만들기 ─────────────────────────
async function downloadPdf() {
  if (pdfBusy) return;
  const c = isN(scheme()) ? collectN() : collect();
  if (c.miss.length) { say('err', '입력이 필요합니다: ' + c.miss.join(', ')); return; }
  if (!TPL[c.k]) { say('err', NAMES[c.k] + ' 양식이 등록되어 있지 않습니다. 아래 "양식 등록"에서 파일을 선택해 주세요.'); $('gm-tpl-card').open = true; return; }
  renderPreview();
  if (overflow) { say('err', '내용이 한 장을 넘어 파일을 만들 수 없습니다. 인증범위·주소의 줄 수를 줄여 주세요.'); return; }
  if (!window.html2canvas || !(window.jspdf && window.jspdf.jsPDF)) { say('err', 'PDF 도구를 불러오지 못했습니다. 인터넷 연결을 확인하고 새로고침(Ctrl+Shift+R) 해 주세요.'); return; }
  pdfBusy = true; say('', 'PDF를 만드는 중입니다…');
  try {
    const pages = Array.prototype.slice.call($('gm-stage').querySelectorAll('.gm-page'));
    const dw = pages[0].offsetWidth, dh = pages[0].offsetHeight;
    const pdf = new window.jspdf.jsPDF({unit: 'pt', format: [dw * 0.75, dh * 0.75], orientation: 'portrait'});
    const pw = pdf.internal.pageSize.getWidth(), ph = pdf.internal.pageSize.getHeight();
    for (let i = 0; i < pages.length; i++) {
      const cv = await window.html2canvas(pages[i], {
        scale: 2, backgroundColor: '#ffffff', useCORS: true, logging: false, width: dw, height: dh, windowWidth: dw + 40,
        onclone: d => { const st = d.getElementById('gm-stage'); if (st) { st.style.transform = 'none'; st.style.width = dw + 'px'; } const wp = d.getElementById('gm-stagewrap'); if (wp) wp.style.height = 'auto'; },
      });
      if (i > 0) pdf.addPage();
      pdf.addImage(cv.toDataURL('image/jpeg', 0.95), 'JPEG', 0, 0, pw, ph);
    }
    pdf.save(fileBase(c) + '.pdf');
    logDownload(c, 'PDF');
    say('ok', 'PDF 파일을 내려받았습니다. (기록 탭에 남겼습니다)');
  } catch (e) { say('err', 'PDF를 만들지 못했습니다: ' + (e && e.message ? e.message : e)); }
  pdfBusy = false;
}

// ───────────────────────── 화면 만들기 ─────────────────────────
const CSS = `
#page-gongmun .gm-wrap{display:grid;grid-template-columns:minmax(380px,440px) 1fr;gap:16px;align-items:start}
#page-gongmun .gm-card{background:var(--panel);border:1px solid var(--border);border-radius:10px;padding:14px;margin-bottom:12px}
#page-gongmun .gm-card h3{font-size:13px;margin:0 0 10px;font-weight:700}
#page-gongmun .gm-g{display:grid;grid-template-columns:1fr 1fr;gap:10px}
#page-gongmun .gm-f{grid-column:1/-1}
#page-gongmun label.gm-l{display:block;font-size:11px;color:var(--muted);margin-bottom:3px}
#page-gongmun input[type=text],#page-gongmun input[type=date],#page-gongmun textarea{width:100%;padding:6px 8px;border-radius:5px;border:1px solid var(--border);background:var(--panel2);color:var(--text);font-size:12px;font-family:inherit}
#page-gongmun textarea{min-height:58px;resize:vertical}
#page-gongmun input:focus,#page-gongmun textarea:focus{outline:2px solid var(--accent);outline-offset:-1px}
#page-gongmun .gm-seg{display:flex;gap:6px;flex-wrap:wrap}
#page-gongmun .gm-seg label{display:flex;align-items:center;gap:6px;padding:6px 12px;border:1px solid var(--border);border-radius:6px;background:var(--panel2);cursor:pointer;font-size:12px}
#page-gongmun .gm-seg label:has(input:checked){border-color:var(--accent);font-weight:700}
#page-gongmun .gm-seg input{accent-color:var(--accent)}
#page-gongmun .gm-chk{display:flex;align-items:center;gap:7px;font-size:12px;margin-bottom:10px;cursor:pointer}
#page-gongmun .gm-chk input{accent-color:var(--accent);width:14px;height:14px}
#page-gongmun .gm-cost{display:grid;grid-template-columns:56px 1fr 1fr;gap:6px;align-items:center;margin-bottom:6px;font-size:12px}
#page-gongmun .gm-cost input.num{text-align:right}
#page-gongmun .gm-off{opacity:.4}
#page-gongmun .gm-sum{display:grid;grid-template-columns:56px 1fr;gap:6px;font-size:12px;padding-top:4px}
#page-gongmun .gm-sum b{text-align:right;font-variant-numeric:tabular-nums}
#page-gongmun .gm-stage-h{font-size:12px;font-weight:700;margin:2px 0 6px}
#page-gongmun select{width:100%;padding:6px 8px;border-radius:5px;border:1px solid var(--border);background:var(--panel2);color:var(--text);font-size:12px;font-family:inherit}
#gm-stage .gm-page.gn{font-family:'Times New Roman','Malgun Gothic','맑은 고딕','Noto Sans KR','Noto Sans CJK KR',sans-serif;font-size:16px;line-height:1.33}
#gm-stage .gn-hdr{position:absolute;z-index:0}
#gm-stage .gn-body{position:absolute;z-index:1}
#gm-stage .gn-ftr{position:absolute;z-index:1}
#gm-stage .gn-p{white-space:pre-wrap;word-break:keep-all;overflow-wrap:anywhere}
#gm-stage .gn-t{border-collapse:collapse;table-layout:fixed}
#gm-stage .gn-cb{display:inline-block;box-sizing:border-box;border:1px solid #000;vertical-align:-1px;margin-right:2px}
#gm-stage .gn-cb.on{background:linear-gradient(to top right,transparent calc(50% - .7px),#000 50%,transparent calc(50% + .7px)),linear-gradient(to bottom right,transparent calc(50% - .7px),#000 50%,transparent calc(50% + .7px))}
#page-gongmun .gm-dh{font-size:11px;color:#4caf8a;min-height:15px;margin-top:2px}#page-gongmun .gm-dh.bad{color:#ff6b6b}
#page-gongmun .gm-warn{font-size:12px;color:#ff6b6b;margin:0 0 6px;min-height:0}
#page-gongmun .gm-hint{font-size:11px;color:var(--muted);margin-top:5px;line-height:1.5}
#page-gongmun .gm-btns{display:flex;gap:8px;margin-bottom:8px}
#page-gongmun .gm-btns .tbtn{flex:1;padding:10px 12px;font-size:13px;text-align:center}
#page-gongmun .gm-msg{font-size:12px;min-height:18px;margin-bottom:10px;line-height:1.5}
#page-gongmun .gm-msg.err{color:#ff6b6b}#page-gongmun .gm-msg.ok{color:#4caf8a}
#page-gongmun .gm-tpls{display:grid;grid-auto-flow:column;grid-auto-columns:1fr;gap:8px}
#page-gongmun .gm-tpl{display:flex;flex-direction:column;align-items:stretch;gap:6px;padding:8px;border:1px solid var(--border);border-radius:6px;font-size:12px;text-align:center}
#page-gongmun .gm-tpl .nm{font-weight:700}
#page-gongmun .gm-st{color:var(--muted)}#page-gongmun .gm-st.on{color:#4caf8a}
#page-gongmun details summary{cursor:pointer;font-weight:700;font-size:13px}
#page-gongmun .gm-right{position:sticky;top:64px}
#page-gongmun .gm-prevh{font-size:12px;color:var(--muted);margin-bottom:6px}
#page-gongmun .gm-scroll{max-height:calc(100vh - 140px);overflow:auto;background:#7c8793;border:1px solid var(--border);border-radius:8px;padding:12px}
body.light #page-gongmun .gm-scroll{background:#c9d0d8}
#page-gongmun #gm-stagewrap{position:relative;overflow:hidden}
#page-gongmun #gm-stage{width:${PW}px}
#page-gongmun .gm-empty{width:${PW}px;max-width:100%;background:var(--panel);color:var(--muted);padding:40px 20px;text-align:center;font-size:13px;line-height:1.8;border-radius:6px}
/* 용지 (미리보기 · PDF 공통 — 다크모드와 상관없이 항상 흰 종이) */
#gm-stage .gm-page{position:relative;width:${PW}px;height:${PH}px;background:#fff;color:#000;margin:0 0 14px;box-shadow:0 2px 10px rgba(0,0,0,.35);overflow:hidden;font-family:'Malgun Gothic','맑은 고딕','Noto Sans KR',sans-serif;font-size:11px;line-height:1.4}
#gm-stage .gm-wm{position:absolute;z-index:0}
#gm-stage .gm-logo{position:absolute;z-index:1}
#gm-stage .gm-hdr-txt{position:absolute;z-index:1;right:${MR}px;top:80px;width:350px;text-align:right;font-family:'Times New Roman',Times,serif;font-size:13px;line-height:1.25}
#gm-stage .gm-hdr-line{position:absolute;z-index:1;left:${ML - 4}px;right:${MR - 4}px;top:183px;border-top:2px solid #1f497d}
#gm-stage .gm-pc{position:absolute;z-index:2;left:${ML}px;right:${MR}px;top:${CTOP}px;height:${CBOT - CTOP}px}
#gm-stage .gm-r{text-align:right;font-weight:700;font-size:12px;line-height:19px}
#gm-stage .gm-b{font-weight:700;font-size:12px;line-height:16px}
#gm-stage .gm-c{text-align:center}
#gm-stage .gm-s{font-size:10.7px;line-height:16px}
#gm-stage .gm-num{display:flex;gap:8px}
#gm-stage .gm-num>span:first-child{width:14px;flex:none;text-align:left}
#gm-stage .gm-num span:last-child{flex:1}
#gm-stage .gm-num2{padding-left:46px}
#gm-stage .gm-num2>span:first-child{width:22px}
#gm-stage .gm-h{font-weight:700;font-size:12px;line-height:16px;margin-top:2px}
#gm-stage .gm-coname{position:relative;text-align:center;font-family:'BatangChe','바탕체','Batang','바탕','AppleMyungjo','Noto Serif KR','Noto Serif CJK KR',serif;font-size:29px;font-weight:700;line-height:44px}
#gm-stage .gm-h2{padding-left:36px}
#gm-stage .gm-bold{font-weight:700}
#gm-stage table.gm-t{border-collapse:collapse;margin-top:4px;table-layout:auto;font-size:12px}
#gm-stage table.gm-t td{border:1px solid #000;padding:1px 6px;min-height:18px;height:19px;vertical-align:middle;line-height:1.3}
#gm-stage table.gm-t8{font-size:10.7px}
#gm-stage td.gm-lb,#gm-stage tr.gm-lb td{background:#d9d9d9}
#gm-stage td.gm-ctr{text-align:center}
#gm-stage td.gm-rt{text-align:right;padding-right:10px}
@media(max-width:1100px){#page-gongmun .gm-wrap{grid-template-columns:1fr}#page-gongmun .gm-right{position:static}}
`;

function costRowsHtml() {
  const k = isN(scheme()) ? 'FSSC' : scheme();
  return COSTS[k].map(c => `<div class="gm-cost"><span>${c[1]}</span><input type="text" inputmode="numeric" class="num" id="gm-c-${c[0]}" placeholder="금액"><input type="text" id="gm-n-${c[0]}" placeholder="비고 (선택)"></div>`).join('');
}
const onNum = e => { const n = numOf(e.target.value); e.target.value = n === null ? '' : fmtNum(n); updateSum(); renderPreview(); };
function buildCostRows() {
  const keep = {}; document.querySelectorAll('#gm-costrows input').forEach(i => { keep[i.id] = i.value; });
  $('gm-costrows').innerHTML = costRowsHtml();
  COSTS[isN(scheme()) ? 'FSSC' : scheme()].forEach(c => {
    $('gm-c-' + c[0]).addEventListener('input', onNum);
    $('gm-n-' + c[0]).addEventListener('input', renderPreview);
    ['gm-c-', 'gm-n-'].forEach(pf => { if (keep[pf + c[0]] !== undefined) $(pf + c[0]).value = keep[pf + c[0]]; });
  });
  updateSum(); applyMode();
}
function updateSum() {
  let s = 0;
  if (costMode() === 'total') s = numOf($('gm-c-sub').value) || 0;
  else COSTS[isN(scheme()) ? 'FSSC' : scheme()].forEach(c => { const n = numOf($('gm-c-' + c[0]).value); if (n) s += n; });
  $('gm-sub').textContent = won(s); $('gm-tot').textContent = won(Math.round(s * 1.1));
}
function applyMode() {
  const m = costMode();
  $('gm-costrows').style.display = m === 'full' ? '' : 'none';
  $('gm-subin').style.display = m === 'total' ? '' : 'none';
  $('gm-sums').style.display = m === 'none' ? 'none' : '';
  $('gm-costhint').style.display = m === 'none' ? 'none' : '';
  updateSum();
}

// 회사명 → 잡넘버 자동 입력 (대시보드에 불러온 업체 목록 기준)
function refreshCompanyList() {
  const dl = $('gm-comp-list'); if (!dl) return;
  const seen = {}, opts = [];
  (merged || []).forEach(r => { if (r.nameKo && !seen[r.nameKo]) { seen[r.nameKo] = 1; opts.push(`<option value="${esc(r.nameKo)}" label="${esc(r.jobNo || '')}"></option>`); } });
  dl.innerHTML = opts.join('');
  const h = $('gm-comp-hint');
  if (h && !h.dataset.msg) h.textContent = opts.length ? '회사명을 입력하면 목록에서 고를 수 있고, 고르면 잡넘버가 자동으로 채워집니다.' : '대시보드에 업체 목록(엑셀)을 불러오면 회사명 검색·잡넘버 자동 입력이 됩니다.';
}
function companyPick() {
  const q = $('gm-company').value.trim(), h = $('gm-comp-hint');
  const list = q ? (merged || []).filter(r => r.nameKo === q || r.nameEn === q) : [];
  if (!list.length) { h.dataset.msg = ''; refreshCompanyList(); return; }
  const jobs = Array.from(new Set(list.map(r => r.jobNo).filter(Boolean)));
  if (jobs.length) $('gm-job').value = jobs[0];
  h.dataset.msg = '1';
  h.textContent = jobs.length > 1 ? `같은 이름이 ${jobs.length}건 있습니다: ${jobs.join(', ')} (첫 번째가 입력됨 — 잡넘버 칸에서 바꾸세요)` : '잡넘버가 자동으로 입력되었습니다. 확인해 주세요.';
  renderPreview();
}

let docTouched = false;
// 조직명 → 인증 번호 자동 입력 (대시보드에 불러온 업체 목록 기준)
let lastAutoNo = '';
function noticePick() {
  const q = $('gn-company').value.trim(), h = $('gn-comp-hint');
  const list = q ? (merged || []).filter(r => r.nameKo === q || r.nameEn === q) : [];
  const nos = Array.from(new Set(list.map(r => r.certNo).filter(Boolean)));
  const clr = () => { if (lastAutoNo && $('gn-certno').value === lastAutoNo) { $('gn-certno').value = ''; lastAutoNo = ''; } };
  if (!list.length) { clr(); h.textContent = '업체를 고르면 인증 번호가 자동으로 채워집니다. 해당 표준은 FSSC 22000 V6로 고정입니다.'; return; }
  if (!nos.length) { clr(); h.textContent = '대시보드에 이 업체의 인증 번호가 없습니다. 직접 입력해 주세요.'; return; }
  $('gn-certno').value = nos[0]; lastAutoNo = nos[0];
  h.textContent = nos.length > 1 ? `인증 번호가 ${nos.length}건 있습니다: ${nos.join(', ')} (첫 번째가 입력됨 — 바꾸려면 인증 번호 칸을 고치세요)` : '인증 번호가 자동으로 입력되었습니다. 확인해 주세요.';
}

function applyType() {
  const n = isN(scheme());
  $('gm-audit').style.display = n ? 'none' : '';
  $('gm-notice').style.display = n ? '' : 'none';
  if (!n) buildCostRows();
  fillNoticeSelects();
}

function buildUI() {
  const st = document.createElement('style'); st.textContent = CSS; document.head.appendChild(st);
  const t = new Date(), todayStr = t.getFullYear() + '-' + pad2(t.getMonth() + 1) + '-' + pad2(t.getDate());
  const dateF = (id, label, ph) => `<div><label class="gm-l" for="gm-${id}">${label}</label><input type="text" id="gm-${id}" placeholder="${ph || '12/7 또는 2026-12-07'}" autocomplete="off"><div class="gm-dh" id="gm-h-${id}"></div></div>`;
  root.innerHTML = `
  <div class="gm-wrap">
    <div class="gm-left">
      <details class="gm-card" id="gm-tpl-card">
        <summary>양식 등록 <span id="gm-tpl-sum" style="font-weight:400;color:var(--muted)"></span></summary>
        <div class="gm-hint" style="margin-bottom:8px">Word 양식(.docx)을 한 번만 등록하면 팀 전체가 같이 씁니다. 양식은 로그인한 사람만 볼 수 있는 Firestore에 저장되고, 공개 저장소(GitHub)에는 올라가지 않습니다. 양식이 바뀌면 다시 선택해 교체하세요.</div>
        <div class="gm-tpls">
        <div class="gm-tpl"><span class="nm">FSSC 심사공문</span><span class="gm-st" id="gm-st-FSSC">미등록</span><input type="file" id="gm-f-FSSC" accept=".docx" hidden><button class="tbtn" type="button" data-gm-pick="FSSC">파일 선택</button></div>
        <div class="gm-tpl"><span class="nm">ISO 심사공문</span><span class="gm-st" id="gm-st-ISO">미등록</span><input type="file" id="gm-f-ISO" accept=".docx" hidden><button class="tbtn" type="button" data-gm-pick="ISO">파일 선택</button></div>
        <div class="gm-tpl"><span class="nm">정지 공문</span><span class="gm-st" id="gm-st-SUSP">미등록</span><input type="file" id="gm-f-SUSP" accept=".docx" hidden><button class="tbtn" type="button" data-gm-pick="SUSP">파일 선택</button></div>
        <div class="gm-tpl"><span class="nm">철회 공문</span><span class="gm-st" id="gm-st-WITH">미등록</span><input type="file" id="gm-f-WITH" accept=".docx" hidden><button class="tbtn" type="button" data-gm-pick="WITH">파일 선택</button></div>
        </div>
      </details>
      <div class="gm-card">
        <h3>공문 종류</h3>
        <div class="gm-seg">
          <label><input type="radio" name="gm-scheme" value="FSSC" checked><span>FSSC 심사공문</span></label>
          <label><input type="radio" name="gm-scheme" value="ISO"><span>ISO 심사공문</span></label>
          <label><input type="radio" name="gm-scheme" value="SUSP"><span>정지 공문</span></label>
          <label><input type="radio" name="gm-scheme" value="WITH"><span>철회 공문</span></label>
        </div>
      </div>
      <div id="gm-audit">
      <div class="gm-card">
        <h3>공문 정보</h3>
        <div class="gm-g">
          <div><label class="gm-l" for="gm-date">발행일 (우측 상단 날짜)</label><input type="text" id="gm-date" value="${todayStr}" autocomplete="off"><div class="gm-dh" id="gm-h-date"></div></div>
          <div><label class="gm-l" for="gm-docno">문서번호</label><input type="text" id="gm-docno" placeholder="GIC-260000-100"></div>
          <div><label class="gm-l" for="gm-atype">심사 구분 (파일 이름용)</label><input type="text" id="gm-atype" placeholder="SA, SA2 …"></div>
          <div class="gm-f"><label class="gm-l" for="gm-company">회사명 (수신에도 같이 들어갑니다)</label><input type="text" id="gm-company" list="gm-comp-list" autocomplete="off"><datalist id="gm-comp-list"></datalist>
            <div class="gm-hint" id="gm-comp-hint"></div></div>
          <div class="gm-f"><label class="gm-l" for="gm-job">잡넘버</label><input type="text" id="gm-job"></div>
          <div class="gm-f"><label class="gm-l" for="gm-addr">주소</label><textarea id="gm-addr" style="min-height:40px"></textarea></div>
          <div class="gm-f"><label class="gm-l" for="gm-scope">인증범위</label><textarea id="gm-scope"></textarea>
            <div class="gm-hint">줄바꿈은 그대로 반영됩니다. 공문은 항상 한 장으로 만들어지므로, 너무 길면 미리보기 위에 경고가 뜹니다.</div></div>
        </div>
      </div>
      <div class="gm-card">
        <h3>비용 (VAT 별도 금액 입력)</h3>
        <div class="gm-seg" style="flex-direction:column;align-items:stretch;margin-bottom:10px">
          <label><input type="radio" name="gm-cm" value="full" checked><span>행정비 / 심사비 / 교통비 모두 표시</span></label>
          <label><input type="radio" name="gm-cm" value="total"><span>Subtotal / Total만 표시</span></label>
          <label><input type="radio" name="gm-cm" value="none"><span>비용 표를 넣지 않음 (번호가 하나씩 당겨집니다)</span></label>
        </div>
        <div id="gm-costrows"></div>
        <div id="gm-subin" class="gm-cost" style="display:none"><span>Subtotal</span><input type="text" inputmode="numeric" class="num" id="gm-c-sub" placeholder="금액"><span></span></div>
        <div id="gm-sums"><div class="gm-sum"><span>Subtotal</span><b id="gm-sub">\\ 0</b></div><div class="gm-sum"><span>Total</span><b id="gm-tot">\\ 0</b></div></div>
        <div class="gm-hint" id="gm-costhint">Total = Subtotal × 1.1 (VAT 포함, 원 단위 반올림). 해당 없는 항목은 0을 입력하세요.</div>
      </div>
      <div class="gm-card">
        <h3>심사 정보</h3>
        <div class="gm-stage-h">심사일 (1단계)</div>
        <div class="gm-g">
          ${dateF('s1', '시작일')}${dateF('e1', '종료일 (하루면 비움)')}
          <div><label class="gm-l" for="gm-m1">심사 공수 (M/D)</label><input type="text" id="gm-m1" placeholder="2.0" autocomplete="off"></div>
          <div class="gm-f"><label class="gm-l" for="gm-r1">심사원 (여러 명은 쉼표로 구분)</label><input type="text" id="gm-r1" placeholder="홍길동"></div>
        </div>
        <div class="gm-stage-h" style="margin-top:12px">2단계 (있을 때만 · 입력하면 공문에 1단계/2단계로 표기)</div>
        <div class="gm-g">
          ${dateF('s2', '시작일')}${dateF('e2', '종료일')}
          <div><label class="gm-l" for="gm-m2">심사 공수 (M/D)</label><input type="text" id="gm-m2" placeholder="1.0" autocomplete="off"></div>
          <div class="gm-f"><label class="gm-l" for="gm-r2">심사원</label><input type="text" id="gm-r2" placeholder="홍길동, 김철수"></div>
        </div>
        <div class="gm-hint">날짜는 12/7 처럼 월/일만 입력해도 됩니다. 공문에는 항상 2026-12-07 (2.0M/D) 형식으로 나오고, 시작일과 종료일이 같거나 종료일이 비어 있으면 시작일만 표기됩니다.</div>
      </div>
      </div>
      <div id="gm-notice" style="display:none">
      <div class="gm-card">
        <h3>인증 정보</h3>
        <div class="gm-g">
          <div class="gm-f"><label class="gm-l" for="gn-company">조직명</label><input type="text" id="gn-company" list="gm-comp-list" autocomplete="off">
            <div class="gm-hint" id="gn-comp-hint">업체를 고르면 인증 번호가 자동으로 채워집니다. 해당 표준은 FSSC 22000 V6로 고정입니다.</div></div>
          <div class="gm-f"><label class="gm-l" for="gn-addr">주소</label><textarea id="gn-addr" style="min-height:40px"></textarea></div>
          <div class="gm-f"><label class="gm-l" for="gn-phone">연락처</label><input type="text" id="gn-phone"></div>
          <div><label class="gm-l" for="gn-certno">인증 번호</label><input type="text" id="gn-certno"></div>
          ${dateF('certdate', '인증서 발행일', '2025-03-04').replace(/gm-certdate/g, 'gn-certdate').replace('gm-h-certdate', 'gn-h-certdate')}
        </div>
      </div>
      <div class="gm-card">
        <h3>처리 내용</h3>
        <div class="gm-g">
          ${dateF('actdate', '정지일 / 철회일', '12/7 또는 2026-12-07').replace(/gm-actdate/g, 'gn-actdate').replace('gm-h-actdate', 'gn-h-actdate')}
          <div></div>
          <div class="gm-f"><label class="gm-l" for="gn-reason">사유 (양식의 선택 목록)</label><select id="gn-reason"></select></div>
          <div class="gm-f"><label class="gm-l" for="gn-reasonetc">사유 · 기타 (직접 입력, 없으면 비움)</label><input type="text" id="gn-reasonetc"></div>
          <div class="gm-f"><label class="gm-l" for="gn-action">활동 (양식의 선택 목록)</label><select id="gn-action"></select></div>
          <div class="gm-f"><label class="gm-l" for="gn-actionetc">활동 · 기타 (직접 입력, 없으면 비움)</label><input type="text" id="gn-actionetc"></div>
        </div>
        <div class="gm-hint">선택하지 않은 줄은 공문에서 삭제됩니다. 처리 구분(정지/철회)과 체크 표시는 공문 종류에 맞게 자동으로 들어갑니다.</div>
      </div>
      <div class="gm-card">
        <h3>문서 정보</h3>
        <div class="gm-g">
          ${dateF('docdate', '공문 날짜 (장소 및 날짜)', '12/7 또는 2026-12-07').replace(/gm-docdate/g, 'gn-docdate').replace('gm-h-docdate', 'gn-h-docdate').replace('id="gn-docdate"', `id="gn-docdate" value="${todayStr}"`)}
          <div><label class="gm-l" for="gn-seq">관리번호 일련번호</label><input type="text" id="gn-seq" value="001"><div class="gm-dh" id="gn-h-mgmt"></div></div>
          <div class="gm-f"><label class="gm-l" for="gn-writer">작성자</label><input type="text" id="gn-writer"></div>
        </div>
      </div>
      </div>
      <div class="gm-btns">
        <button class="tbtn pri" id="gm-pdf" type="button">📄 PDF로 받기</button>
        <button class="tbtn pri" id="gm-word" type="button">📝 Word로 받기</button>
      </div>
      <div class="gm-msg" id="gm-msg" role="status"></div>
    </div>
    <div class="gm-right">
      <div class="gm-prevh">미리보기 · 발행될 공문 모양 (입력하면 바로 바뀝니다)</div>
      <div class="gm-warn" id="gm-warn"></div>
      <div class="gm-scroll"><div id="gm-stagewrap"><div id="gm-stage"></div></div></div>
    </div>
  </div>`;

  buildCostRows();
  const ids = /^gm-(date|docno|company|job|addr|scope|s1|e1|m1|r1|s2|e2|m2|r2)$/;
  root.addEventListener('input', e => {
    if (e.target.id === 'gm-c-sub') { onNum(e); return; }
    if (e.target.id === 'gm-company') companyPick();
    if (e.target.id === 'gn-company') noticePick();
    if (e.target.id === 'gn-docdate') docTouched = true;
    if (e.target.id === 'gn-actdate' && !docTouched) {   // 공문 날짜는 처리일을 따라감 (직접 고치면 멈춤)
      const d = parseD($('gn-actdate').value, null, null); if (d) $('gn-docdate').value = iso(d);
    }
    if (e.target.id && (ids.test(e.target.id) || e.target.id.indexOf('gn-') === 0)) renderPreview();
  });
  root.addEventListener('change', e => { if (e.target.tagName === 'SELECT') renderPreview(); });
  document.querySelectorAll('input[name="gm-scheme"]').forEach(r => r.addEventListener('change', () => { applyType(); renderPreview(); }));
  document.querySelectorAll('input[name="gm-cm"]').forEach(r => r.addEventListener('change', () => { applyMode(); renderPreview(); }));
  $('gm-pdf').addEventListener('click', downloadPdf);
  $('gm-word').addEventListener('click', downloadWord);
  $('gm-tpl-card').addEventListener('toggle', e => { e.target.dataset.touched = '1'; });
  ALL.forEach(k => {
    root.querySelector('[data-gm-pick="' + k + '"]').addEventListener('click', () => $('gm-f-' + k).click());
    $('gm-f-' + k).addEventListener('change', e => { const f = e.target.files[0]; if (f) registerTpl(k, f); e.target.value = ''; });
  });
  window.addEventListener('resize', fitPreview);
  refreshTplUI();
}

export function initGongmunPage() {
  root = $('gm-root');
  if (!root) return;
  if (!inited) {
    inited = true;
    buildUI();
    loadTemplates();
  }
  refreshCompanyList();
  renderPreview(); // 탭이 숨겨져 있다가 보일 때 크기를 다시 맞춤
}
