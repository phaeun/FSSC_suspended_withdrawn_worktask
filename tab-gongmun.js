// tab-gongmun.js — 공문 만들기 (심사일정 안내 공문: 입력 → 미리보기 → Word / PDF 다운로드)
//
// 보안 메모
// - Word 양식(.docx)은 이 저장소(GitHub, 공개)에 올리지 않는다. 탭에서 한 번 등록하면 Firestore(dashboard 컬렉션,
//   로그인한 사람만 읽기/쓰기)에 저장되어 팀 전체가 같이 쓴다. 코드에는 계좌번호·로고 같은 양식 내용이 들어 있지 않다.
// - 입력한 업체 정보는 브라우저 안에서만 처리되고 어디에도 저장·전송되지 않는다.

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const XMLNS = 'http://www.w3.org/XML/1998/namespace';

const NAMES = {FSSC: 'FSSC 22000 Ver 6', ISO: 'ISO 22000:2018'};
const COSTS = {FSSC: [['admin', '행정비'], ['audit', '심사비'], ['travel', '교통비']], ISO: [['audit', '심사비']]};
const KEY = {FSSC: 'gongmunTpl_FSSC', ISO: 'gongmunTpl_ISO'};

const TPL = {FSSC: null, ISO: null}; // 등록된 양식 (파싱 결과)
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
    const dan = (await anchors(xml, drels)).filter(a => a.target);
    if (dan[0]) info.stamp = {src: await imgData(dan[0].target), w: dan[0].w, h: dan[0].h, x: dan[0].x, y: dan[0].y};
  } catch (e) { console.warn('공문 양식 이미지 읽기 실패(미리보기에서만 빠짐):', e); }
  return {k, buf, info};
}

async function loadTemplates() {
  if (tplLoading) return tplLoading;
  tplLoading = (async () => {
    if (!window.FS) return;
    for (const k of ['FSSC', 'ISO']) {
      try {
        const b64 = await window.FS.load(KEY[k]);
        if (b64 && typeof b64 === 'string') TPL[k] = await parseTpl(b64ToBuf(b64), k);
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
    const t = await parseTpl(buf, k);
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
  ['FSSC', 'ISO'].forEach(k => {
    const s = $('gm-st-' + k); if (!s) return;
    s.textContent = TPL[k] ? '등록됨' : '미등록'; s.className = 'gm-st' + (TPL[k] ? ' on' : '');
  });
  const n = (TPL.FSSC ? 1 : 0) + (TPL.ISO ? 1 : 0);
  const sum = $('gm-tpl-sum'); if (sum) sum.textContent = '· ' + n + '/2 등록됨';
  const det = $('gm-tpl-card'); if (det && n < 2 && !det.dataset.touched) det.open = true;
}

// ───────────────────────── 입력값 모으기 ─────────────────────────
const md = s => { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s || ''); return m ? (+m[2]) + '/' + (+m[3]) : ''; };
const names = s => (s || '').split(/[,，、]/).map(x => x.trim()).filter(Boolean).join(', ');
// 시작일 - 종료일. 종료일이 없거나 시작일과 같으면 시작일만 표기
function range(s, e) { const a = md(s), b = md(e); if (!a) return ''; return (b && e !== s) ? a + ' - ' + b : a; }

function collect(strict) {
  const k = scheme(), miss = [], v = {cost: {}, note: {}, noAmt: $('gm-noamt').checked};
  const val = id => ($(id).value || '').trim();
  const need = (id, label) => { const x = val(id); if (!x) miss.push(label); return x; };
  const dt = /^(\d{4})-(\d{2})-(\d{2})$/.exec($('gm-date').value);
  if (!dt) miss.push('작성일'); else v.dateText = dt[1] + '년 ' + (+dt[2]) + '월 ' + (+dt[3]) + '일';
  v.docno = need('gm-docno', '문서번호'); v.to = need('gm-to', '수신'); v.company = need('gm-company', '회사명');
  v.job = val('gm-job'); v.scope = need('gm-scope', '인증범위');
  let s = 0;
  COSTS[k].forEach(c => {
    v.note[c[0]] = val('gm-n-' + c[0]);
    if (v.noAmt) return;
    const n = numOf($('gm-c-' + c[0]).value);
    if (n === null) miss.push(c[1] + ' 금액 (없으면 0)'); else { v.cost[c[0]] = n; s += n; }
  });
  v.sub = s; v.tot = Math.round(s * 1.1);
  const s1 = $('gm-s1').value, e1 = $('gm-e1').value, s2 = $('gm-s2').value, e2 = $('gm-e2').value, r1 = names($('gm-r1').value), r2 = names($('gm-r2').value);
  if (!s1) miss.push('1단계 시작일'); if (!r1) miss.push('1단계 심사원');
  if (s1 && e1 && e1 < s1) miss.push('1단계 종료일이 시작일보다 빠릅니다');
  if (s2 && e2 && e2 < s2) miss.push('2단계 종료일이 시작일보다 빠릅니다');
  if (!!s2 !== !!r2) miss.push('2단계는 시작일과 심사원을 함께 입력하거나 둘 다 비워 주세요');
  if (!s2 && e2) miss.push('2단계 시작일');
  v.dates = ['1단계 : ' + range(s1, e1)]; v.auditors = ['1단계 : ' + r1 + ' 심사원'];
  if (s2 && r2) { v.dates.push('2단계 : ' + range(s2, e2)); v.auditors.push('2단계 : ' + r2 + ' 심사원'); }
  return {k, v, miss};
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
  // 주소 칸(o[1])은 일부러 비워 둔다 (직접 입력)
  setAfter(doc, cellP(o[2], 1), 0, 0, v.scope);
  const done = {};
  if (!v.noAmt) {
    kids(tbls[1], 'tr').forEach(tr => {
      const key = costKey(k, rowLabel(tr));
      if (!key) return;
      const amt = key === 'sub' ? v.sub : key === 'tot' ? v.tot : v.cost[key];
      setAfter(doc, cellP(tr, 1), 0, 0, won(amt));
      if (v.note[key]) setAfter(doc, cellP(tr, 2), 0, 0, v.note[key]);
      done[key] = 1;
    });
    (k === 'FSSC' ? ['admin', 'audit', 'travel', 'sub', 'tot'] : ['audit', 'sub', 'tot']).forEach(n => { if (!done[n]) throw new Error("비용 표에서 '" + n + "' 행을 찾지 못했습니다."); });
  } else {
    // 금액 없이: "비용 정보" 제목 + 비용 표 + 뒤의 빈 줄 삭제, 뒤 번호를 하나씩 앞당김
    const head = ps.filter(p => /비용\s*정보/.test(paraText(p)))[0];
    if (!head) throw new Error("'비용 정보' 제목을 찾지 못했습니다.");
    let nx = tbls[1].nextSibling; const drop = [head, tbls[1]];
    while (nx) {
      if (nx.nodeType === 1 && nx.localName === 'p' && !nx.getElementsByTagNameNS(W, 't').length) drop.push(nx);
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
  let out = new XMLSerializer().serializeToString(doc);
  if (out.indexOf('<?xml') !== 0) out = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + out;
  return out;
}

function fileBase(c) {
  const safe = (c.v.company || '공문').replace(/[\\\/:*?"<>|]/g, '_');
  return safe + '_' + (c.k === 'FSSC' ? 'FSSC22000' : 'ISO22000') + '_심사일정안내';
}
function saveBlob(blob, name) {
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
  document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000);
}

async function downloadWord() {
  const c = collect(true);
  if (c.miss.length) { say('err', '입력이 필요합니다: ' + c.miss.join(', ')); return; }
  if (!TPL[c.k]) { say('err', NAMES[c.k] + ' 양식이 등록되어 있지 않습니다. 아래 "양식 등록"에서 파일을 선택해 주세요.'); $('gm-tpl-card').open = true; return; }
  try {
    const z = await JSZip.loadAsync(TPL[c.k].buf);
    const xml = await z.file('word/document.xml').async('string');
    z.file('word/document.xml', fillDoc(xml, c.k, c.v));
    const blob = await z.generateAsync({type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'});
    saveBlob(blob, fileBase(c) + '.docx');
    say('ok', 'Word 파일을 내려받았습니다. 주소 칸을 채운 뒤 내용을 확인하고 발송하세요.');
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
  blocks.push(`<div class="gm-r">${esc(v.dateText || '')}</div>
    <div class="gm-b">문서: ${esc(v.docno)}</div>
    <div class="gm-b">수신: ${esc(v.to)}</div>
    <div class="gm-b">${esc(T.sender)}</div>
    <div class="gm-b">${esc(T.title)}</div>`);
  blocks.push(`<div class="gm-s gm-num" style="margin-top:22px"><span>1.</span><span>${esc(T.greet)}</span></div>
    <div class="gm-s gm-num"><span>2.</span><span>${esc(T.body).replace(/\n/g, '<br>')}</span></div>
    <div class="gm-b gm-c" style="margin-top:4px">${esc(T.arae)}</div>`);
  let n = 1;
  const row = (label, val) => `<tr><td class="gm-lb gm-ctr" style="width:95px">${esc(label)}</td><td>${val}</td></tr>`;
  const orgL = T.orgLabels;
  blocks.push(`<div class="gm-h gm-h1"><span>${n++})</span><span style="margin-left:42px">${esc(T.hOrg)}</span></div>
    <table class="gm-t" style="width:586px;margin-left:46px"><tbody>
    ${row(orgL[0] || '회사명/잡넘버', esc(v.company + (v.job ? ' / ' + v.job : '')))}
    ${row(orgL[1] || '주소', '&nbsp;')}
    ${row(orgL[2] || '인증범위', esc(v.scope).replace(/\n/g, '<br>'))}</tbody></table>`);
  if (!v.noAmt) {
    const rows = T.costRows.slice(1).map(r => {
      const key = costKey(k, r.label);
      const amt = key === 'sub' ? v.sub : key === 'tot' ? v.tot : v.cost[key];
      const isItem = key !== 'sub' && key !== 'tot';
      const note = (key === 'sub' || key === 'tot') ? r.c2 : (key && v.note[key]) || '';
      return `<tr><td class="gm-lb gm-rt${isItem ? ' gm-bold' : ''}" style="width:299px">${esc(r.label)}</td>
        <td class="gm-rt gm-bold" style="width:218px">${key && amt != null ? esc(won(amt)) : ''}</td>
        <td class="gm-ctr gm-bold">${esc(note)}</td></tr>`;
    }).join('');
    const hd = T.costRows[0] || {label: '내용', c1: '비용', c2: '비고'};
    blocks.push(`<div class="gm-h gm-h2"><span>${n++}) ${esc(T.hCost)}</span></div>
      <table class="gm-t" style="width:587px;margin-left:46px"><tbody>
      <tr class="gm-lb"><td class="gm-ctr">${esc(hd.label)}</td><td class="gm-ctr gm-bold">${esc(hd.c1)}</td><td class="gm-ctr gm-bold">${esc(hd.c2)}</td></tr>${rows}</tbody></table>`);
  }
  const aL = T.auditLabels;
  blocks.push(`<div class="gm-h gm-h2" style="margin-top:34px"><span>${n++}) ${esc(T.hAudit)}</span></div>
    <table class="gm-t gm-t8" style="width:586px;margin-left:46px"><tbody>
    <tr><td class="gm-lb gm-ctr" style="width:189px">${esc(aL[0] || '심사 예정일')}</td><td>${v.dates.map(esc).join('<br>')}</td></tr>
    <tr><td class="gm-lb gm-ctr">${esc(aL[1] || '심사원')}</td><td>${v.auditors.map(esc).join('<br>')}</td></tr></tbody></table>`);
  blocks.push(`<div class="gm-h gm-h2" style="margin-top:18px"><span>${n++}) ${esc(T.hPay)}</span></div>
    ${T.pay.map((t, i) => `<div class="gm-s gm-num gm-num2"><span>(${i + 1})</span><span>${esc(t)}</span></div>`).join('')}`);
  blocks.push(`<div class="gm-h gm-h2" style="margin-top:14px"><span>${n++}) ${esc(T.hSettle)}</span></div>
    <div class="gm-b" style="margin:6px 0 6px 62px;font-size:12px">${esc(T.account)}</div>
    <div class="gm-s gm-num"><span>3.</span><span>${esc(T.inquiry)}</span></div>`);
  const st = T.stamp;
  blocks.push(`<div class="gm-co" style="position:relative;height:${st ? Math.max(st.h + 20, 80) : 60}px;margin-top:26px">
    ${st ? `<img src="${st.src}" style="position:absolute;width:${st.w}px;height:${st.h}px;left:${st.x}px;top:${st.y - 22}px">` : ''}
    <div style="position:relative;text-align:center;padding-left:48px;font-size:29px;font-weight:700;line-height:44px">${esc(T.company)}</div></div>`);
  return blocks;
}

function renderPreview() {
  const stage = $('gm-stage'); if (!stage) return;
  const k = scheme();
  if (!TPL[k]) {
    stage.style.transform = 'none'; $('gm-stagewrap').style.height = 'auto';
    stage.innerHTML = `<div class="gm-empty">${esc(NAMES[k])} Word 양식이 등록되면 여기에 공문 미리보기가 표시됩니다.<br>아래 “양식 등록”에서 파일을 선택해 주세요.</div>`;
    return;
  }
  const c = collect(false), v = c.v, T = TPL[k].info;
  const hdr = headerHtml(T);
  stage.innerHTML = '';
  const newPage = () => {
    const pg = document.createElement('div'); pg.className = 'gm-page'; pg.innerHTML = hdr;
    const ct = document.createElement('div'); ct.className = 'gm-pc'; pg.appendChild(ct); stage.appendChild(pg);
    return ct;
  };
  let ct = newPage();
  buildBlocks(k, v).forEach(html => {
    const d = document.createElement('div'); d.className = 'gm-blk'; d.innerHTML = html; ct.appendChild(d);
    if (ct.scrollHeight > CBOT - CTOP && ct.children.length > 1) { ct.removeChild(d); ct = newPage(); ct.appendChild(d); }
  });
  fitPreview();
}

function fitPreview() {
  const wrap = $('gm-stagewrap'), stage = $('gm-stage');
  if (!wrap || !stage || !stage.firstChild || !stage.querySelector('.gm-page')) return;
  const avail = wrap.parentNode.clientWidth - 2;
  const s = avail > 0 ? Math.min(1, avail / PW) : 1;
  stage.style.transformOrigin = 'top left'; stage.style.transform = 'scale(' + s + ')';
  wrap.style.height = Math.ceil(stage.offsetHeight * s) + 'px';
}

// ───────────────────────── PDF 만들기 ─────────────────────────
async function downloadPdf() {
  if (pdfBusy) return;
  const c = collect(true);
  if (c.miss.length) { say('err', '입력이 필요합니다: ' + c.miss.join(', ')); return; }
  if (!TPL[c.k]) { say('err', NAMES[c.k] + ' 양식이 등록되어 있지 않습니다. 아래 "양식 등록"에서 파일을 선택해 주세요.'); $('gm-tpl-card').open = true; return; }
  if (!window.html2canvas || !(window.jspdf && window.jspdf.jsPDF)) { say('err', 'PDF 도구를 불러오지 못했습니다. 인터넷 연결을 확인하고 새로고침(Ctrl+Shift+R) 해 주세요.'); return; }
  pdfBusy = true; say('', 'PDF를 만드는 중입니다…');
  try {
    renderPreview();
    const pages = Array.prototype.slice.call($('gm-stage').querySelectorAll('.gm-page'));
    const pdf = new window.jspdf.jsPDF({unit: 'pt', format: 'a4', orientation: 'portrait'});
    const pw = pdf.internal.pageSize.getWidth(), ph = pdf.internal.pageSize.getHeight();
    for (let i = 0; i < pages.length; i++) {
      const cv = await window.html2canvas(pages[i], {
        scale: 2, backgroundColor: '#ffffff', useCORS: true, logging: false, width: PW, height: PH, windowWidth: PW + 40,
        onclone: d => { const st = d.getElementById('gm-stage'); if (st) { st.style.transform = 'none'; st.style.width = PW + 'px'; } const wp = d.getElementById('gm-stagewrap'); if (wp) wp.style.height = 'auto'; },
      });
      if (i > 0) pdf.addPage();
      pdf.addImage(cv.toDataURL('image/jpeg', 0.95), 'JPEG', 0, 0, pw, ph);
    }
    pdf.save(fileBase(c) + '.pdf');
    say('ok', 'PDF 파일을 내려받았습니다. (PDF는 미리보기 그대로 만들어지므로 주소 칸은 비어 있습니다. 주소를 넣어야 하면 Word로 받으세요.)');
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
#page-gongmun .gm-hint{font-size:11px;color:var(--muted);margin-top:5px;line-height:1.5}
#page-gongmun .gm-btns{display:flex;gap:8px;margin-bottom:8px}
#page-gongmun .gm-btns .tbtn{flex:1;padding:10px 12px;font-size:13px;text-align:center}
#page-gongmun .gm-msg{font-size:12px;min-height:18px;margin-bottom:10px;line-height:1.5}
#page-gongmun .gm-msg.err{color:#ff6b6b}#page-gongmun .gm-msg.ok{color:#4caf8a}
#page-gongmun .gm-tpl{display:flex;align-items:center;gap:8px;margin:6px 0;font-size:12px}
#page-gongmun .gm-tpl .nm{min-width:120px}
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
#gm-stage .gm-wm{position:absolute;opacity:.55;z-index:0}
#gm-stage .gm-logo{position:absolute;z-index:1}
#gm-stage .gm-hdr-txt{position:absolute;z-index:1;right:${MR}px;top:80px;width:350px;text-align:right;font-family:'Times New Roman',Times,serif;font-size:13px;line-height:1.25}
#gm-stage .gm-hdr-line{position:absolute;z-index:1;left:${ML - 4}px;right:${MR - 4}px;top:183px;border-top:2px solid #1f497d}
#gm-stage .gm-pc{position:absolute;z-index:2;left:${ML}px;right:${MR}px;top:${CTOP}px;height:${CBOT - CTOP}px;overflow:hidden}
#gm-stage .gm-r{text-align:right;font-weight:700;font-size:12px;line-height:24px}
#gm-stage .gm-b{font-weight:700;font-size:12px;line-height:24px}
#gm-stage .gm-c{text-align:center}
#gm-stage .gm-s{font-size:10.7px;line-height:20px}
#gm-stage .gm-num{display:flex;gap:8px}
#gm-stage .gm-num>span:first-child{width:14px;flex:none;text-align:left}
#gm-stage .gm-num span:last-child{flex:1}
#gm-stage .gm-num2{padding-left:46px}
#gm-stage .gm-num2>span:first-child{width:22px}
#gm-stage .gm-h{font-weight:700;font-size:12px;line-height:22px;margin-top:8px}
#gm-stage .gm-h1{padding-left:70px;margin-top:6px}
#gm-stage .gm-h2{padding-left:36px}
#gm-stage .gm-bold{font-weight:700}
#gm-stage table.gm-t{border-collapse:collapse;margin-top:4px;table-layout:auto;font-size:12px}
#gm-stage table.gm-t td{border:1px solid #000;padding:2px 6px;min-height:22px;height:23px;vertical-align:middle;line-height:1.35}
#gm-stage table.gm-t8{font-size:10.7px}
#gm-stage td.gm-lb,#gm-stage tr.gm-lb td{background:#d9d9d9}
#gm-stage td.gm-ctr{text-align:center}
#gm-stage td.gm-rt{text-align:right;padding-right:10px}
@media(max-width:1100px){#page-gongmun .gm-wrap{grid-template-columns:1fr}#page-gongmun .gm-right{position:static}}
`;

function costRowsHtml() {
  const k = scheme();
  return COSTS[k].map(c => `<div class="gm-cost"><span>${c[1]}</span><input type="text" inputmode="numeric" class="num" id="gm-c-${c[0]}" placeholder="금액"><input type="text" id="gm-n-${c[0]}" placeholder="비고 (선택)"></div>`).join('');
}
function buildCostRows() {
  const box = $('gm-costrows'); box.innerHTML = costRowsHtml();
  COSTS[scheme()].forEach(c => {
    $('gm-c-' + c[0]).addEventListener('input', e => { const n = numOf(e.target.value); e.target.value = n === null ? '' : fmtNum(n); updateSum(); renderPreview(); });
    $('gm-n-' + c[0]).addEventListener('input', renderPreview);
  });
  updateSum(); applyNoAmt();
}
function updateSum() {
  let s = 0; COSTS[scheme()].forEach(c => { const n = numOf($('gm-c-' + c[0]).value); if (n) s += n; });
  $('gm-sub').textContent = won(s); $('gm-tot').textContent = won(Math.round(s * 1.1));
}
function applyNoAmt() {
  const off = $('gm-noamt').checked;
  document.querySelectorAll('#gm-costrows input').forEach(i => { i.disabled = off; });
  ['gm-costrows', 'gm-sums'].forEach(id => $(id).classList.toggle('gm-off', off));
}

function buildUI() {
  const st = document.createElement('style'); st.textContent = CSS; document.head.appendChild(st);
  const today = new Date(), pad = n => String(n).padStart(2, '0');
  const todayStr = today.getFullYear() + '-' + pad(today.getMonth() + 1) + '-' + pad(today.getDate());
  root.innerHTML = `
  <div class="gm-wrap">
    <div class="gm-left">
      <div class="gm-card">
        <h3>공문 정보</h3>
        <div class="gm-g">
          <div class="gm-f"><label class="gm-l">스킴</label>
            <div class="gm-seg">
              <label><input type="radio" name="gm-scheme" value="FSSC" checked><span>FSSC 22000 Ver 6</span></label>
              <label><input type="radio" name="gm-scheme" value="ISO"><span>ISO 22000:2018</span></label>
            </div></div>
          <div><label class="gm-l" for="gm-date">작성일</label><input type="date" id="gm-date" value="${todayStr}"></div>
          <div><label class="gm-l" for="gm-docno">문서번호</label><input type="text" id="gm-docno" placeholder="GIC-260000-100"></div>
          <div class="gm-f"><label class="gm-l" for="gm-to">수신</label><input type="text" id="gm-to"></div>
          <div><label class="gm-l" for="gm-company">회사명</label><input type="text" id="gm-company"></div>
          <div><label class="gm-l" for="gm-job">잡넘버</label><input type="text" id="gm-job"></div>
          <div class="gm-f"><label class="gm-l" for="gm-scope">인증범위</label><textarea id="gm-scope"></textarea>
            <div class="gm-hint">줄바꿈은 그대로 반영됩니다. 주소 칸은 비워서 나오므로 Word에서 직접 입력하세요.</div></div>
        </div>
      </div>
      <div class="gm-card">
        <h3>비용 (VAT 별도 금액 입력)</h3>
        <label class="gm-chk"><input type="checkbox" id="gm-noamt"> 금액 없이 발송 (비용 정보 표를 삭제하고 만듭니다)</label>
        <div id="gm-costrows"></div>
        <div id="gm-sums"><div class="gm-sum"><span>Subtotal</span><b id="gm-sub">\\ 0</b></div><div class="gm-sum"><span>Total</span><b id="gm-tot">\\ 0</b></div></div>
        <div class="gm-hint">Total = Subtotal × 1.1 (VAT 포함, 원 단위 반올림). 해당 없는 항목은 0을 입력하세요.</div>
      </div>
      <div class="gm-card">
        <h3>심사 정보</h3>
        <div class="gm-stage-h">1단계</div>
        <div class="gm-g">
          <div><label class="gm-l" for="gm-s1">시작일</label><input type="date" id="gm-s1"></div>
          <div><label class="gm-l" for="gm-e1">종료일 (하루면 비움)</label><input type="date" id="gm-e1"></div>
          <div class="gm-f"><label class="gm-l" for="gm-r1">심사원 (여러 명은 쉼표로 구분)</label><input type="text" id="gm-r1" placeholder="홍길동"></div>
        </div>
        <div class="gm-stage-h" style="margin-top:12px">2단계 (없으면 비움)</div>
        <div class="gm-g">
          <div><label class="gm-l" for="gm-s2">시작일</label><input type="date" id="gm-s2"></div>
          <div><label class="gm-l" for="gm-e2">종료일</label><input type="date" id="gm-e2"></div>
          <div class="gm-f"><label class="gm-l" for="gm-r2">심사원</label><input type="text" id="gm-r2" placeholder="홍길동, 김철수"></div>
        </div>
        <div class="gm-hint">기간은 “시작일 - 종료일”로, 시작일과 종료일이 같거나 종료일이 비어 있으면 시작일만 표기됩니다.</div>
      </div>
      <div class="gm-btns">
        <button class="tbtn pri" id="gm-pdf" type="button">📄 PDF로 받기</button>
        <button class="tbtn pri" id="gm-word" type="button">📝 Word로 받기</button>
      </div>
      <div class="gm-msg" id="gm-msg" role="status"></div>
      <details class="gm-card" id="gm-tpl-card">
        <summary>양식 등록 <span id="gm-tpl-sum" style="font-weight:400;color:var(--muted)"></span></summary>
        <div class="gm-hint" style="margin-bottom:8px">Word 양식(.docx)을 한 번만 등록하면 팀 전체가 같이 씁니다. 양식은 로그인한 사람만 볼 수 있는 Firestore에 저장되고, 공개 저장소(GitHub)에는 올라가지 않습니다. 양식이 바뀌면 다시 선택해 교체하세요.</div>
        <div class="gm-tpl"><span class="nm">FSSC 22000 Ver 6</span><span class="gm-st" id="gm-st-FSSC">미등록</span><input type="file" id="gm-f-FSSC" accept=".docx" hidden><button class="tbtn" type="button" data-gm-pick="FSSC">파일 선택</button></div>
        <div class="gm-tpl"><span class="nm">ISO 22000:2018</span><span class="gm-st" id="gm-st-ISO">미등록</span><input type="file" id="gm-f-ISO" accept=".docx" hidden><button class="tbtn" type="button" data-gm-pick="ISO">파일 선택</button></div>
      </details>
    </div>
    <div class="gm-right">
      <div class="gm-prevh">미리보기 · 발행될 공문 모양 (입력하면 바로 바뀝니다)</div>
      <div class="gm-scroll"><div id="gm-stagewrap"><div id="gm-stage"></div></div></div>
    </div>
  </div>`;

  buildCostRows();
  root.addEventListener('input', e => { if (e.target.id && /^gm-(date|docno|to|company|job|scope|s1|e1|r1|s2|e2|r2)$/.test(e.target.id)) renderPreview(); });
  root.addEventListener('change', e => { if (e.target.type === 'date') renderPreview(); });
  document.querySelectorAll('input[name="gm-scheme"]').forEach(r => r.addEventListener('change', () => { buildCostRows(); renderPreview(); }));
  $('gm-noamt').addEventListener('change', () => { applyNoAmt(); renderPreview(); });
  $('gm-pdf').addEventListener('click', downloadPdf);
  $('gm-word').addEventListener('click', downloadWord);
  $('gm-tpl-card').addEventListener('toggle', e => { e.target.dataset.touched = '1'; });
  ['FSSC', 'ISO'].forEach(k => {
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
  renderPreview(); // 탭이 숨겨져 있다가 보일 때 크기를 다시 맞춤
}
