// gongmun-docx.js — 정지/철회 통보서(Word 양식)용 도구
//  1) 양식 읽기(parseNotice): 머리글/바닥글/이미지/선택 항목 목록 추출
//  2) 양식 채우기(fillNotice): 입력값을 Word 파일(document.xml)에 넣기
//  3) 미리보기(noticePageHtml): 채워진 Word 내용을 화면용 HTML로 그리기 (파일과 미리보기가 항상 같은 내용)
// 양식 파일(.docx)은 이 저장소에 올리지 않고, 탭에서 등록하면 Firestore에 저장된다.

export const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const XMLNS = 'http://www.w3.org/XML/1998/namespace';

const kids = (el, name) => el ? Array.prototype.filter.call(el.children, c => c.namespaceURI === W && c.localName === name) : [];
const val = el => el ? el.getAttributeNS(W, 'val') : null;
const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;'}[c]));
const px = tw => tw / 15;           // twip → px (96dpi)
const ptpx = pt => pt * 4 / 3;

export function paraText(p) {
  let s = '';
  const all = p.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    const e = all[i];
    if (e.namespaceURI !== W) continue;
    if (e.localName === 't') s += e.textContent; else if (e.localName === 'br') s += '\n';
  }
  return s;
}

// ───────────────────────── 이미지 보정 ─────────────────────────
function loadImg(src) { return new Promise((res, rej) => { const im = new Image(); im.onload = () => res(im); im.onerror = rej; im.src = src; }); }
// Word 워터마크는 '이중색조(accent1 어둡게 → 흰색)'로 칠해진다. 같은 색이 나오게 픽셀을 다시 칠한다.
export async function duotone(src, hex) {
  const im = await loadImg(src);
  const c = document.createElement('canvas'); c.width = im.naturalWidth; c.height = im.naturalHeight;
  const x = c.getContext('2d'); x.drawImage(im, 0, 0);
  const d = x.getImageData(0, 0, c.width, c.height), a = d.data;
  const lin = v => { v /= 255; return v <= 0.04045 ? v / 12.92 : Math.pow((v + 0.055) / 1.055, 2.4); };
  const unl = v => Math.round(255 * (v <= 0.0031308 ? v * 12.92 : 1.055 * Math.pow(v, 1 / 2.4) - 0.055));
  let rgb = [0, 2, 4].map(i => parseInt(hex.substr(i, 2), 16)).map(v => unl(lin(v) * 0.45));
  const mx = Math.max.apply(null, rgb), mn = Math.min.apply(null, rgb), mean = (mx + mn) / 2;
  rgb = rgb.map(v => Math.max(0, Math.min(255, Math.round(mean + (v - mean) * 1.35))));
  for (let i = 0; i < a.length; i += 4) {
    const l = (0.299 * a[i] + 0.587 * a[i + 1] + 0.114 * a[i + 2]) / 255;
    a[i] = rgb[0] * (1 - l) + 255 * l; a[i + 1] = rgb[1] * (1 - l) + 255 * l; a[i + 2] = rgb[2] * (1 - l) + 255 * l;
  }
  x.putImageData(d, 0, 0); return c.toDataURL('image/png');
}
// 도장 이미지의 흰 배경을 투명하게 (누끼)
export async function cutout(src) {
  const im = await loadImg(src);
  const c = document.createElement('canvas'); c.width = im.naturalWidth; c.height = im.naturalHeight;
  const x = c.getContext('2d'); x.drawImage(im, 0, 0);
  const d = x.getImageData(0, 0, c.width, c.height), a = d.data;
  for (let i = 0; i < a.length; i += 4) {
    const dist = 255 - Math.min(a[i], a[i + 1], a[i + 2]);
    const al = dist <= 14 ? 0 : dist >= 70 ? 255 : Math.round((dist - 14) / 56 * 255);
    if (al > 0 && al < 255) for (let j = 0; j < 3; j++) a[i + j] = Math.max(0, Math.min(255, Math.round(255 - (255 - a[i + j]) * 255 / al)));
    a[i + 3] = al;
  }
  x.putImageData(d, 0, 0); return c.toDataURL('image/png');
}

// ───────────────────────── 스타일 읽기 ─────────────────────────
function readRPr(rPr) {
  const o = {};
  if (!rPr) return o;
  const rs = kids(rPr, 'rStyle')[0]; if (rs) o.rStyle = val(rs);
  const on = n => { const e = kids(rPr, n)[0]; return e ? !(val(e) === '0' || val(e) === 'false') : undefined; };
  ['b', 'i', 'strike'].forEach(n => { const v = on(n); if (v !== undefined) o[n] = v; });
  const u = kids(rPr, 'u')[0]; if (u) o.u = val(u) !== 'none';
  const sz = kids(rPr, 'sz')[0]; if (sz) o.sz = parseInt(val(sz), 10) / 2;
  const c = kids(rPr, 'color')[0]; if (c && val(c) && val(c) !== 'auto') o.color = '#' + val(c);
  const va = kids(rPr, 'vertAlign')[0]; if (va) o.va = val(va);
  return o;
}
function readPPr(pPr) {
  const o = {};
  if (!pPr) return o;
  const jc = kids(pPr, 'jc')[0]; if (jc) o.jc = val(jc);
  const sp = kids(pPr, 'spacing')[0];
  if (sp) {
    const g = n => { const v = sp.getAttributeNS(W, n); return v === '' || v === null ? undefined : parseInt(v, 10); };
    if (g('before') !== undefined) o.before = g('before');
    if (g('after') !== undefined) o.after = g('after');
    if (g('line') !== undefined) { o.line = g('line'); o.lineRule = sp.getAttributeNS(W, 'lineRule') || 'auto'; }
  }
  const ind = kids(pPr, 'ind')[0];
  if (ind) {
    const g = n => { const v = ind.getAttributeNS(W, n); return v === '' || v === null ? undefined : parseInt(v, 10); };
    ['left', 'right', 'firstLine', 'hanging'].forEach(n => { if (g(n) !== undefined) o[n === 'left' ? 'indL' : n === 'right' ? 'indR' : n] = g(n); });
  }
  const bd = kids(pPr, 'pBdr')[0];
  if (bd) ['top', 'bottom'].forEach(s => { const e = kids(bd, s)[0]; if (e && val(e) !== 'nil' && val(e) !== 'none') { const col = e.getAttributeNS(W, 'color'); o['bd' + s] = (col && col !== 'auto' ? '#' + col : '#000'); } });
  const rp = readRPr(kids(pPr, 'rPr')[0]); if (Object.keys(rp).length) o.markR = rp;
  return o;
}
// 표 테두리: 변마다 {c: 색, w: 두께(px)} 또는 null(없음)
function readBorders(tblPr) {
  const bd = tblPr && kids(tblPr, 'tblBorders')[0];
  if (!bd) return null;
  const o = {};
  ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].forEach(n => {
    const e = kids(bd, n)[0]; if (!e) return;
    const v = e.getAttributeNS(W, 'val');
    if (v === 'nil' || v === 'none') { o[n] = null; return; }
    const c = e.getAttributeNS(W, 'color'), sz = parseInt(e.getAttributeNS(W, 'sz'), 10) || 4;
    o[n] = {c: c && c !== 'auto' ? '#' + c : '#000', w: Math.max(1, Math.round(sz / 8 * 4 / 3))};
  });
  return o;
}
export function parseStyles(xml) {
  const d = new DOMParser().parseFromString(xml, 'application/xml');
  const map = {}; let defP = null;
  const dd = d.getElementsByTagNameNS(W, 'docDefaults')[0];
  const defR = dd ? readRPr(kids(kids(dd, 'rPrDefault')[0], 'rPr')[0]) : {};
  Array.prototype.forEach.call(d.getElementsByTagNameNS(W, 'style'), st => {
    const id = st.getAttributeNS(W, 'styleId');
    const tp = st.getAttributeNS(W, 'type');
    const b = kids(st, 'basedOn')[0];
    const tblPr = kids(st, 'tblPr')[0];
    map[id] = {type: tp, based: b ? val(b) : null, pPr: readPPr(kids(st, 'pPr')[0]), rPr: readRPr(kids(st, 'rPr')[0]), tblBorders: readBorders(tblPr)};
    if (tp === 'paragraph' && st.getAttributeNS(W, 'default') === '1') defP = id;
  });
  return {map, defP, defR};
}
function resolveStyle(S, id) {
  const chain = []; let cur = id, n = 0;
  while (cur && S.map[cur] && n++ < 12) { chain.unshift(S.map[cur]); cur = S.map[cur].based; }
  const o = {pPr: {}, rPr: Object.assign({}, S.defR), tblBorders: null};
  chain.forEach(s => { Object.assign(o.pPr, s.pPr); Object.assign(o.rPr, s.rPr); if (s.tblBorders) o.tblBorders = Object.assign({}, o.tblBorders, s.tblBorders); });
  return o;
}

// ───────────────────────── 미리보기 그리기 ─────────────────────────
// ctx: {S: 스타일, imgs: {rId: dataURL}, ml: 왼쪽 여백 px}
function drawingHtml(dr, ctx, indL) {
  const inl = dr.getElementsByTagNameNS(WP, 'inline')[0], anc = dr.getElementsByTagNameNS(WP, 'anchor')[0];
  const holder = inl || anc; if (!holder) return '';
  const ext = holder.getElementsByTagNameNS(WP, 'extent')[0];
  const blip = holder.getElementsByTagNameNS(A, 'blip')[0];
  if (!ext || !blip) return '';
  const src = ctx.imgs[blip.getAttributeNS(R, 'embed')]; if (!src) return '';
  const w = parseInt(ext.getAttribute('cx'), 10) / 9525, h = parseInt(ext.getAttribute('cy'), 10) / 9525;
  if (inl) return `<img src="${src}" style="width:${w}px;height:${h}px;vertical-align:bottom">`;
  const ph = anc.getElementsByTagNameNS(WP, 'positionH')[0], pv = anc.getElementsByTagNameNS(WP, 'positionV')[0];
  const off = n => { const o = n && n.getElementsByTagNameNS(WP, 'posOffset')[0]; return o ? parseInt(o.textContent, 10) / 9525 : 0; };
  const al = n => { const o = n && n.getElementsByTagNameNS(WP, 'align')[0]; return o ? o.textContent : ''; };
  let left = off(ph);
  const a = al(ph);
  if (a === 'center') left = (ctx.cw - w) / 2; else if (a === 'right') left = ctx.cw - w; else if (a === 'left') left = 0;
  else if (ph && ph.getAttribute('relativeFrom') === 'page') left -= ctx.ml;
  left -= indL;
  const top = off(pv);
  return `<img src="${src}" style="position:absolute;left:${left}px;top:${top}px;width:${w}px;height:${h}px;z-index:${anc.getAttribute('behindDoc') === '1' ? 0 : 2};pointer-events:none">`;
}
function cbHtml(on, szPx) {
  return `<svg class="gn-cb" width="${szPx}" height="${szPx}" viewBox="0 0 10 10" style="vertical-align:-1px;margin-right:2px"><rect x="0.5" y="0.5" width="9" height="9" fill="none" stroke="#000" stroke-width="1"/>${on ? '<path d="M1.5 1.5L8.5 8.5M8.5 1.5L1.5 8.5" stroke="#000" stroke-width="1"/>' : ''}</svg>`;
}

function renderP(p, ctx, base) {
  const pPr = kids(p, 'pPr')[0], ps = kids(pPr, 'pStyle')[0];
  const st = resolveStyle(ctx.S, ps ? val(ps) : ctx.S.defP);
  const pp = Object.assign({}, st.pPr, readPPr(pPr));
  const prBase = Object.assign({}, st.rPr, base || {});
  const segs = [[]]; let field = null;
  let maxSz = 0, hasKo = false;
  const addTxt = (txt, rp) => {
    if (!txt) return;
    const sz = rp.sz || 12;
    if (/\S/.test(txt)) { maxSz = Math.max(maxSz, sz); if (/[\u1100-\u11FF\u3130-\u318F\uAC00-\uD7AF\u4E00-\u9FFF]/.test(txt)) hasKo = true; }
    const css = `font-size:${ptpx(sz)}px;` + (rp.b ? 'font-weight:700;' : '') + (rp.i ? 'font-style:italic;' : '') + (rp.color ? `color:${rp.color};` : '') +
      ((rp.u || rp.strike) ? `text-decoration:${rp.u ? 'underline ' : ''}${rp.strike ? 'line-through' : ''};` : '') + (rp.va === 'superscript' ? 'vertical-align:super;font-size:70%;' : '');
    segs[segs.length - 1].push(`<span style="${css}">${esc(txt)}</span>`);
  };
  const indLpx = px(pp.indL || 0) + (pp.hanging ? -px(pp.hanging) : 0);
  const doRun = r => {
    const rd = readRPr(kids(r, 'rPr')[0]);
    const cs = rd.rStyle && ctx.S.map[rd.rStyle] ? ctx.S.map[rd.rStyle].rPr : {};
    const rp = Object.assign({}, prBase, cs, rd);
    Array.prototype.forEach.call(r.children, c => {
      if (c.namespaceURI === W) {
        const n = c.localName;
        if (n === 'fldChar') {
          const t = c.getAttributeNS(W, 'fldCharType');
          if (t === 'begin') {
            const ff = kids(c, 'ffData')[0], cb = ff && kids(ff, 'checkBox')[0];
            let on = false;
            if (cb) { const ck = kids(cb, 'checked')[0], df = kids(cb, 'default')[0]; on = ck ? val(ck) !== '0' : (df ? val(df) === '1' : false); }
            field = {cb: !!cb, on, phase: 'code', sz: rp.sz || 12};
          } else if (t === 'separate') { if (field) field.phase = 'result'; }
          else if (t === 'end') { if (field && field.cb) segs[segs.length - 1].push(cbHtml(field.on, Math.round(ptpx(field.sz)))); field = null; }
        } else if (field && (field.cb || field.phase === 'code')) { /* 필드 코드 숨김 */ }
        else if (n === 't') addTxt(c.textContent, rp);
        else if (n === 'tab') segs.push([]);
        else if (n === 'br') segs[segs.length - 1].push('<br>');
        else if (n === 'drawing') segs[segs.length - 1].push(drawingHtml(c, ctx, indLpx));
      }
    });
  };
  const walk = el => Array.prototype.forEach.call(el.children, c => {
    if (c.namespaceURI !== W) return;
    if (c.localName === 'r') doRun(c);
    else if (c.localName === 'sdt') { const sc = kids(c, 'sdtContent')[0]; if (sc) walk(sc); }
    else if (['hyperlink', 'smartTag', 'ins', 'fldSimple'].indexOf(c.localName) >= 0) walk(c);
  });
  walk(p);
  const markSz = (pp.markR && pp.markR.sz) || prBase.sz || 12;
  // Word 실측: 한글(맑은 고딕)이 들어간 줄은 글자 크기의 약 1.78배, 영문만 있으면 약 1.15배
  const lhSz = maxSz || markSz;
  const lh = pp.lineRule === 'exact' || pp.lineRule === 'atLeast' ? px(pp.line || 0) + 'px' : (ptpx(lhSz) * (hasKo ? 1.74 : 1.15) * ((pp.line || 240) / 240)).toFixed(2) + 'px';
  let css = `position:relative;font-size:${ptpx(markSz)}px;line-height:${lh};text-align:${pp.jc === 'center' ? 'center' : pp.jc === 'right' ? 'right' : pp.jc === 'both' ? 'justify' : 'left'};` +
    `margin:${px(pp.before || 0)}px 0 ${px(pp.after || 0)}px 0;padding-left:${Math.max(0, indLpx)}px;padding-right:${px(Math.max(0, pp.indR || 0))}px;` +
    (pp.firstLine ? `text-indent:${px(pp.firstLine)}px;` : '') + (pp.bdtop ? `border-top:1px solid ${pp.bdtop};` : '') + (pp.bdbottom ? `border-bottom:1px solid ${pp.bdbottom};` : '');
  let inner;
  if (segs.length > 1) {
    const cells = segs.map((s, i) => `<span style="flex:1;text-align:${segs.length === 3 ? (i === 0 ? 'left' : i === 1 ? 'center' : 'right') : (i === 0 ? 'left' : 'right')}">${s.join('')}</span>`);
    inner = `<div style="display:flex">${cells.join('')}</div>`;
  } else inner = segs[0].join('');
  if (!inner) inner = `<span style="font-size:${ptpx(markSz)}px">&#8203;</span>`;
  return `<div class="gn-p" style="${css}">${inner}</div>`;
}

function renderTbl(tbl, ctx) {
  const tp = kids(tbl, 'tblPr')[0], ts = kids(tp, 'tblStyle')[0];
  const st = resolveStyle(ctx.S, ts ? val(ts) : null);
  const B = Object.assign({}, st.tblBorders, readBorders(tp));
  const nRows = kids(tbl, 'tr').length;
  const side = (b) => b ? `${b.w}px solid ${b.c}` : 'none';
  const ind = kids(tp, 'tblInd')[0], indPx = ind ? px(parseInt(ind.getAttributeNS(W, 'w'), 10) || 0) : 0;
  const grid = kids(kids(tbl, 'tblGrid')[0], 'gridCol').map(g => px(parseInt(g.getAttributeNS(W, 'w'), 10)));
  const total = grid.reduce((a, b) => a + b, 0);
  const rows = kids(tbl, 'tr').map((tr, ri) => {
    const trh = kids(kids(tr, 'trPr')[0], 'trHeight')[0];
    let gi = 0;
    const cells = kids(tr, 'tc').map(tc => {
      const pr = kids(tc, 'tcPr')[0], gs = kids(pr, 'gridSpan')[0], span = gs ? parseInt(val(gs), 10) : 1;
      let w = 0; for (let k = 0; k < span; k++) w += grid[gi + k] || 0;
      const c0 = gi; gi += span;
      const bd = `border-top:${side(ri === 0 ? B.top : B.insideH)};border-bottom:${side(ri === nRows - 1 ? B.bottom : B.insideH)};border-left:${side(c0 === 0 ? B.left : B.insideV)};border-right:${side(gi >= grid.length ? B.right : B.insideV)};`;
      const shd = kids(pr, 'shd')[0], fill = shd ? shd.getAttributeNS(W, 'fill') : '';
      const va = kids(pr, 'vAlign')[0];
      const inner = Array.prototype.map.call(tc.children, c => c.namespaceURI !== W ? '' : c.localName === 'p' ? renderP(c, ctx) : c.localName === 'tbl' ? renderTbl(c, ctx) : c.localName === 'sdt' ? sdtBlock(c, ctx) : '').join('');
      return `<td colspan="${span}" style="box-sizing:border-box;width:${w}px;${bd}padding:0 7.2px;vertical-align:${va && val(va) === 'center' ? 'middle' : 'top'};${fill && fill !== 'auto' ? `background:#${fill};` : ''}">${inner}</td>`;
    });
    return `<tr style="${trh ? `height:${px(parseInt(trh.getAttributeNS(W, 'val'), 10))}px` : ''}">${cells.join('')}</tr>`;
  });
  return `<table class="gn-t" style="width:${total}px;margin-left:${indPx}px"><colgroup>${grid.map(g => `<col style="width:${g}px">`).join('')}</colgroup><tbody>${rows.join('')}</tbody></table>`;
}
function sdtBlock(sdt, ctx) {
  const sc = kids(sdt, 'sdtContent')[0]; if (!sc) return '';
  return Array.prototype.map.call(sc.children, c => c.namespaceURI !== W ? '' : c.localName === 'p' ? renderP(c, ctx) : c.localName === 'tbl' ? renderTbl(c, ctx) : '').join('');
}
function renderChildren(container, ctx) {
  return Array.prototype.map.call(container.children, c => c.namespaceURI !== W ? '' : c.localName === 'p' ? renderP(c, ctx) : c.localName === 'tbl' ? renderTbl(c, ctx) : c.localName === 'sdt' ? sdtBlock(c, ctx) : '').join('');
}

// ───────────────────────── 양식 읽기 ─────────────────────────
async function relMap(zip, path) {
  const f = zip.file(path), m = {};
  if (!f) return m;
  (await f.async('string')).replace(/<Relationship [^>]*>/g, r => {
    const id = /Id="([^"]+)"/.exec(r), tg = /Target="([^"]+)"/.exec(r);
    if (id && tg) m[id[1]] = tg[1];
    return r;
  });
  return m;
}
async function imgMap(zip, rels, partXml, accent) {
  const out = {};
  const duo = {};
  const d = new DOMParser().parseFromString(partXml, 'application/xml');
  Array.prototype.forEach.call(d.getElementsByTagNameNS(A, 'blip'), b => { if (b.getElementsByTagNameNS(A, 'duotone').length) duo[b.getAttributeNS(R, 'embed')] = 1; });
  for (const id of Object.keys(rels)) {
    if (!/media\//.test(rels[id])) continue;
    const zf = zip.file('word/' + rels[id].replace(/^\.?\//, '')); if (!zf) continue;
    const ext = (rels[id].split('.').pop() || 'png').toLowerCase();
    let src = 'data:' + (ext === 'jpg' || ext === 'jpeg' ? 'image/jpeg' : 'image/png') + ';base64,' + await zf.async('base64');
    if (duo[id]) { try { src = await duotone(src, accent); } catch (e) { /* 원본 사용 */ } }
    out[id] = src;
  }
  return out;
}

export async function parseNotice(JSZipLib, buf, k) {
  const zip = await JSZipLib.loadAsync(buf);
  const f = zip.file('word/document.xml');
  if (!f) throw new Error('word/document.xml 없음');
  const xml = await f.async('string');
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length) throw new Error('양식 XML 오류');
  const body = doc.getElementsByTagNameNS(W, 'body')[0];
  const ps = kids(body, 'p'), tbls = kids(body, 'tbl');
  if (tbls.length < 2) throw new Error('양식 구조가 예상과 다릅니다 (표 ' + tbls.length + '개)');
  const txt = ps.map(paraText);
  if (!txt.some(t => /인증\s*정지\s*\(정지일/.test(t)) || !txt.some(t => /인증\s*철회\s*\(철회일/.test(t))) throw new Error('정지/철회 통보서 양식이 아닌 것 같습니다');
  const dd = (re) => {   // 드롭다운 선택 목록
    const i = txt.findIndex(t => re.test(t)); if (i < 0) return [];
    for (let j = i + 1; j < Math.min(i + 4, ps.length); j++) {
      const sdt = kids(ps[j], 'sdt')[0], pr = sdt && kids(sdt, 'sdtPr')[0], dl = pr && kids(pr, 'dropDownList')[0];
      if (dl) return kids(dl, 'listItem').map(li => li.getAttributeNS(W, 'displayText')).filter(Boolean);
    }
    return [];
  };
  const info = {reasons: dd(/^\s*사유는\s*다음/), actions: dd(/^\s*따라서\s*하기의\s*활동/), writer: ''};
  const trB = kids(tbls[tbls.length - 1], 'tr').filter(tr => /작성자/.test(paraText(tr)))[0];
  if (trB) info.writer = kids(trB, 'tc').slice(1).map(tc => paraText(tc).trim()).join('').trim();
  // 화면 그리기에 쓸 자원
  const S = parseStyles(await zip.file('word/styles.xml').async('string'));
  const th = zip.file('word/theme/theme1.xml');
  const tm = th ? /<a:accent1>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"/.exec(await th.async('string')) : null;
  const accent = tm ? tm[1] : '4F81BD';
  const drels = await relMap(zip, 'word/_rels/document.xml.rels');
  const sect = body.getElementsByTagNameNS(W, 'sectPr')[0];
  const refTarget = (kind) => { const e = kids(sect, kind).filter(x => x.getAttributeNS(W, 'type') === 'default')[0]; return e ? drels[e.getAttributeNS(R, 'id')] : null; };
  const pg = kids(sect, 'pgSz')[0], mar = kids(sect, 'pgMar')[0];
  const gi = (e, n, d) => { const v = e && e.getAttributeNS(W, n); return v ? parseInt(v, 10) : d; };
  info.page = {w: px(gi(pg, 'w', 12240)), h: px(gi(pg, 'h', 15840)), l: px(gi(mar, 'left', 1077)), r: px(gi(mar, 'right', 1077)), t: px(gi(mar, 'top', 1440)), b: px(gi(mar, 'bottom', 1440)), hd: px(gi(mar, 'header', 567)), ft: px(gi(mar, 'footer', 283))};
  info.parts = {};
  for (const part of [['hdr', refTarget('headerReference')], ['ftr', refTarget('footerReference')]]) {
    if (!part[1]) continue;
    const pxml = await zip.file('word/' + part[1]).async('string');
    const rels = await relMap(zip, 'word/_rels/' + part[1].split('/').pop() + '.rels');
    info.parts[part[0]] = {xml: pxml, imgs: await imgMap(zip, rels, pxml, accent)};
  }
  info.docImgs = await imgMap(zip, drels, xml, accent);
  info.stylesObj = S; info.docXml = xml;
  return {k, buf, info};
}

// 화면용 한 페이지의 HTML. 반환: {hdr, body, ftr} (각각 HTML 문자열)
export function noticePageHtml(T, filledXml) {
  const I = T.info, ctx0 = {S: I.stylesObj, ml: I.page.l, cw: I.page.w - I.page.l - I.page.r};
  const doc = new DOMParser().parseFromString(filledXml, 'application/xml');
  const out = {};
  out.body = renderChildren(doc.getElementsByTagNameNS(W, 'body')[0], Object.assign({imgs: I.docImgs}, ctx0));
  ['hdr', 'ftr'].forEach(p => {
    const part = I.parts[p]; if (!part) { out[p] = ''; return; }
    const d = new DOMParser().parseFromString(part.xml, 'application/xml');
    out[p] = renderChildren(d.documentElement, Object.assign({imgs: part.imgs}, ctx0));
  });
  return out;
}

// ───────────────────────── 양식 채우기 ─────────────────────────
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
const firstRPr = p => { const r = kids(p, 'r')[0]; return r ? kids(r, 'rPr')[0] || null : null; };
const cellParas = tr => i => { const tc = kids(tr, 'tc')[i]; return tc ? kids(tc, 'p') : []; };
const rowOf = (tbl, re) => kids(tbl, 'tr').filter(tr => re.test(paraText(kids(tr, 'tc')[0] || tr)))[0];
function clearRuns(p) { Array.prototype.slice.call(p.children).forEach(c => { if (c.namespaceURI === W && c.localName !== 'pPr') p.removeChild(c); }); }

// 필드(FORMTEXT/FORMDROPDOWN) 전체를 일반 글자로 바꾼다
function replaceField(doc, p, kind, text) {
  const nodes = Array.prototype.slice.call(p.children);
  for (let i = 0; i < nodes.length; i++) {
    const r = nodes[i];
    if (r.localName !== 'r' || !kids(r, 'fldChar')[0] || kids(r, 'fldChar')[0].getAttributeNS(W, 'fldCharType') !== 'begin') continue;
    const group = [r]; let instr = '', j = i + 1;
    for (; j < nodes.length; j++) {
      const n = nodes[j]; if (n.localName !== 'r') continue;
      group.push(n);
      const it = kids(n, 'instrText')[0]; if (it) instr += it.textContent;
      const fc = kids(n, 'fldChar')[0]; if (fc && fc.getAttributeNS(W, 'fldCharType') === 'end') break;
    }
    if (instr.indexOf(kind) < 0) continue;
    const rPr = kids(r, 'rPr')[0] || null;
    p.insertBefore(mkRun(doc, rPr, text), r);
    group.forEach(g => p.removeChild(g));
    return true;
  }
  return false;
}
function setCheckbox(p, on) {
  Array.prototype.forEach.call(p.getElementsByTagNameNS(W, 'checkBox'), cb => {
    kids(cb, 'checked').forEach(e => cb.removeChild(e));
    const df = kids(cb, 'default')[0]; if (df) df.setAttributeNS(W, 'w:val', on ? '1' : '0');
  });
}
function replaceSdt(doc, p, idx, text) {
  const sdt = kids(p, 'sdt')[idx]; if (!sdt) return false;
  const pr = kids(sdt, 'sdtPr')[0], rPr = pr ? kids(pr, 'rPr')[0] || null : null;
  p.replaceChild(mkRun(doc, rPr, text), sdt);
  return true;
}

// v: {kind:'정지'|'철회', company, address, phone, standard, certNo, certDate, actDate, reason, reasonEtc, action, actionEtc, docDate, mgmtNo, writer}
export function fillNotice(xml, k, v) {
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length) throw new Error('양식 XML을 읽지 못했습니다.');
  const body = doc.getElementsByTagNameNS(W, 'body')[0];
  const ps = kids(body, 'p'), tbls = kids(body, 'tbl');
  if (tbls.length < 2) throw new Error('양식 구조가 예상과 다릅니다. (표 ' + tbls.length + '개)');
  const must = (x, what) => { if (!x) throw new Error('양식에서 ' + what + ' 부분을 찾지 못했습니다.'); return x; };
  const isS = v.kind === '정지';
  // 1) 제목 줄 · 본문 제목의 드롭다운(정지/철회)과 인증번호
  ps.forEach(p => { while (replaceField(doc, p, 'FORMDROPDOWN', v.kind)); });
  must(ps.some(p => replaceField(doc, p, 'FORMTEXT', v.certNo)), '인증번호 입력칸');
  // 2) 조직 정보 표
  [[/^조직명/, v.company], [/^주소/, v.address], [/^연락처/, v.phone], [/^해당\s*표준/, v.standard], [/^인증\s*번호/, v.certNo], [/^발행일/, v.certDate]].forEach(a => {
    const tr = must(rowOf(tbls[0], a[0]), '조직 정보 표의 ' + String(a[0])), p = cellParas(tr)(1)[0];
    clearRuns(p); p.appendChild(mkRun(doc, paraRPr(p), a[1]));
  });
  // 3) 처리 구분(정지/철회/축소) 체크 + 날짜
  [['정지', /인증\s*정지\s*\(정지일/], ['철회', /인증\s*철회\s*\(철회일/], ['축소', /인증\s*축소\s*\(축소일/]].forEach(a => {
    const p = must(ps.filter(q => a[1].test(paraText(q)))[0], '처리 구분 줄(' + a[0] + ')');
    const on = a[0] === v.kind;
    setCheckbox(p, on); if (on) replaceSdt(doc, p, 0, v.actDate);   // 선택하지 않은 줄은 양식 그대로 둔다
  });
  // 4) 사유 / 활동: 고른 줄에 체크하고 내용을 넣는다 (고르지 않은 줄은 양식 그대로)
  const section = (headRe, pick, etc) => {
    const hi = ps.findIndex(q => headRe.test(paraText(q)));
    must(hi >= 0, '사유/활동 제목');
    const pSel = ps[hi + 1], pEtc = ps[hi + 2];
    if (pick) { setCheckbox(pSel, true); replaceSdt(doc, pSel, 0, pick); }
    if (etc) { setCheckbox(pEtc, true); const rp = firstRPr(pEtc); pEtc.appendChild(mkRun(doc, rp, etc)); }
  };
  section(/^\s*사유는\s*다음/, v.reason, v.reasonEtc);
  section(/^\s*따라서\s*하기의\s*활동/, v.action, v.actionEtc);
  // 5) 아래 표: 관리번호 / 작성자 / 장소 및 날짜
  const tB = tbls[tbls.length - 1];
  { const tr = must(rowOf(tB, /^관리번호/), '관리번호'), p = cellParas(tr)(1)[0], rp = firstRPr(p) || firstRPr(cellParas(tr)(0)[0]); clearRuns(p); p.appendChild(mkRun(doc, rp, v.mgmtNo)); }
  { const tr = must(rowOf(tB, /^작성자/), '작성자'), p = cellParas(tr)(1)[0], rp = firstRPr(p); clearRuns(p); p.appendChild(mkRun(doc, rp, v.writer)); }
  { const tr = must(rowOf(tB, /^장소/), '장소 및 날짜'), p = cellParas(tr)(2)[0]; if (!replaceSdt(doc, p, 0, v.docDate)) throw new Error('장소 및 날짜 입력칸을 찾지 못했습니다.'); }
  let out = new XMLSerializer().serializeToString(doc);
  if (out.indexOf('<?xml') !== 0) out = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + out;
  return out;
}
