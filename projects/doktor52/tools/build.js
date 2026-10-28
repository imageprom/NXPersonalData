const fs = require('fs');
const D = require('docx');
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, ImageRun, ExternalHyperlink, InternalHyperlink,
  Bookmark, Header, Footer, PageNumber, AlignmentType, BorderStyle, WidthType, ShadingType, VerticalAlign,
  LevelFormat, TabStopType, TabStopPosition, LeaderType, HeightRule,
} = D;

const SRC = process.argv[2];
const OUT = process.argv[3];
const PAGES = process.argv[4] ? JSON.parse(fs.readFileSync(process.argv[4], 'utf8')) : {};
const SHOTS = '/home/claude/shots/';
const LOGO = '/tmp/claude-0/-home-claude/4b58ea71-eac9-545b-ae99-8b07d2297c19/scratchpad/docx/logo_c.png';

const C = { orange: 'EB6400', dgray: '504E53', black: '000000', gray: '808080', agray: '737078', line: 'CCCCCC',
  lgray: 'E5E5E5', fill: 'F3F3F3', peach: 'FBF1E9', red: 'C0392B', brown: '833C0B', blue: '0563C1' };
const TEXTW = 10040; // DXA

// ---------- inline parser ----------
const MONO = 'Courier New';
function runOpts(fmt) {
  const o = {};
  if (fmt.bold) o.bold = true;
  if (fmt.italics) o.italics = true;
  if (fmt.mono) { o.font = MONO; o.size = fmt.size || 20; }
  if (fmt.color) o.color = fmt.color;
  if (fmt.size && !fmt.mono) o.size = fmt.size;
  if (fmt.sup) o.superScript = true;
  return o;
}
function tr(text, fmt) { return new TextRun({ text, ...runOpts(fmt) }); }

function citeRuns(text, fmt, out) {
  // split text on citations [n] / [n, m]
  const re = /\[(\d+(?:\s*,\s*\d+)*)\]/g;
  let last = 0, m;
  while ((m = re.exec(text))) {
    if (m.index > last) out.push(tr(text.slice(last, m.index), fmt));
    out.push(tr('[', fmt));
    const nums = m[1].split(/\s*,\s*/);
    nums.forEach((n, i) => {
      if (i) out.push(tr(', ', fmt));
      out.push(new InternalHyperlink({ anchor: 'lit_' + n, children: [tr(n, { ...fmt, color: fmt.color || C.blue })] }));
    });
    out.push(tr(']', fmt));
    last = re.lastIndex;
  }
  if (last < text.length) out.push(tr(text.slice(last), fmt));
}

function inline(s, fmt = {}, noCite = false) {
  const out = [];
  let i = 0, buf = '';
  const flush = () => { if (buf) { if (noCite) out.push(tr(buf, fmt)); else citeRuns(buf, fmt, out); buf = ''; } };
  while (i < s.length) {
    const rest = s.slice(i);
    let m;
    if ((m = rest.match(/^<sup>\*<\/sup>/))) { flush(); out.push(tr('*', { ...fmt, sup: true, color: C.red })); i += m[0].length; continue; }
    if (rest.startsWith('`')) {
      const j = s.indexOf('`', i + 1);
      if (j > 0) { flush(); out.push(tr(s.slice(i + 1, j), { ...fmt, mono: true })); i = j + 1; continue; }
    }
    if (rest.startsWith('**')) {
      const j = s.indexOf('**', i + 2);
      if (j > 0) { flush(); out.push(...inline(s.slice(i + 2, j), { ...fmt, bold: true }, noCite)); i = j + 2; continue; }
    }
    if (rest.startsWith('*') && !/^\*\s/.test(rest)) {
      // find closing single * not part of **
      let j = i + 1;
      while (j < s.length) {
        if (s[j] === '*' && s[j + 1] !== '*' && s[j - 1] !== '*' && !/\s/.test(s[j - 1])) break;
        j++;
      }
      if (j < s.length) { flush(); out.push(...inline(s.slice(i + 1, j), { ...fmt, italics: true }, noCite)); i = j + 1; continue; }
    }
    if (rest.startsWith('[')) {
      const mm = rest.match(/^\[([^\]]+)\]\((https?:[^)\s]+|tel:[^)\s]+)\)/);
      if (mm) {
        flush();
        out.push(new ExternalHyperlink({ link: mm[2], children: inline(mm[1], { ...fmt, color: C.blue, underline: true }, true).map(r => r) }));
        i += mm[0].length; continue;
      }
    }
    buf += s[i]; i++;
  }
  flush();
  return out;
}
// TextRun needs underline for hyperlinks: handle by post-process
function link(url, text, fmt = {}) {
  return new ExternalHyperlink({ link: url, children: [new TextRun({ text, style: 'Hyperlink', ...runOpts(fmt) })] });
}

// ---------- block helpers ----------
let bmId = 0;
function p(children, opts = {}) { return new Paragraph({ children, ...opts }); }
const gap = (h = 80) => new Paragraph({ spacing: { before: 0, after: 0, line: h * 20 / 1.0, lineRule: 'exact' }, children: [] });

const noBorder = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
const noBorders = { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder };

function boxTable(paras, { fill, borders, margins }) {
  return new Table({
    width: { size: TEXTW, type: WidthType.DXA }, columnWidths: [TEXTW],
    borders: { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder, insideHorizontal: noBorder, insideVertical: noBorder },
    rows: [new TableRow({ cantSplit: false, children: [new TableCell({
      width: { size: TEXTW, type: WidthType.DXA }, borders, margins,
      shading: fill ? { type: ShadingType.CLEAR, fill, color: 'auto' } : undefined, children: paras })] })],
  });
}
function callout(text) {
  const b = { top: noBorder, bottom: noBorder, right: noBorder, left: { style: BorderStyle.SINGLE, size: 18, color: C.orange } };
  return [boxTable([p(inline(text, { size: 18 }), { style: 'VreZka' })], { fill: C.peach, borders: b, margins: { top: 160, bottom: 160, left: 260, right: 220 } }), gap(8)];
}
function exampleBlock(lines) {
  const bd = { style: BorderStyle.SINGLE, size: 2, color: C.lgray };
  const paras = lines.map(l => p(inline(l, { mono: true, size: 20 }, true), { style: 'PrimerTeksta' }));
  return [boxTable(paras, { fill: C.fill, borders: { top: bd, bottom: bd, left: bd, right: bd }, margins: { top: 160, bottom: 160, left: 220, right: 220 } }), gap(8)];
}

const lineB = { style: BorderStyle.SINGLE, size: 4, color: C.line };
function cellParas(txt, isHead) {
  if (isHead) return [p(inline(txt, { bold: true, color: 'FFFFFF' }, true), { style: 'TekstYacheyki' })];
  // split on bold labels when there are >=2
  let parts = [];
  txt.split(/\s*<br>\s*/).forEach(seg => {
    const labels = seg.match(/\*\*[^*]+:\*\*/g) || [];
    if (labels.length >= 2 || /^\*\*[А-ЯЁ0-9 «»\-,.]+\.\*\*/.test(seg)) parts.push(...seg.split(/\s+(?=\*\*[^*]+\*\*)/));
    else parts.push(seg);
  });
  return parts.map((t, idx) => {
    const m = t.match(/^\*\*([А-ЯЁ0-9 «»\-,.]+)\*\*$/);
    if (m && idx === 0 && parts.length > 1) return p([new TextRun({ text: m[1].replace(/\.$/, ''), bold: true, allCaps: true })], { style: 'ZagolovokYacheyki' });
    return p(inline(t), { style: 'TekstYacheyki' });
  });
}
function mdTable(rows) {
  const head = rows[0], body = rows.slice(2);
  const n = head.length;
  const w = Math.floor(TEXTW / n); const widths = Array(n).fill(w); widths[n - 1] += TEXTW - w * n;
  const brd = { top: lineB, bottom: lineB, left: lineB, right: lineB };
  const mk = (cells, isHead, ri) => new TableRow({ cantSplit: true, tableHeader: isHead, children: cells.map((c, ci) => new TableCell({
    columnSpan: cells.length < n ? n : undefined,
    width: { size: cells.length < n ? TEXTW : widths[ci], type: WidthType.DXA }, borders: brd, verticalAlign: VerticalAlign.CENTER,
    margins: { top: 120, bottom: 120, left: 150, right: 150 },
    shading: isHead ? { type: ShadingType.CLEAR, fill: C.orange, color: 'auto' } : (ri % 2 === 1 ? { type: ShadingType.CLEAR, fill: C.peach, color: 'auto' } : undefined),
    children: cellParas(c, isHead) })) });
  return [new Table({ width: { size: TEXTW, type: WidthType.DXA }, columnWidths: widths,
    borders: { top: lineB, bottom: lineB, left: lineB, right: lineB, insideHorizontal: lineB, insideVertical: lineB },
    rows: [mk(head, true, 0), ...body.map((r, i) => mk(r, false, i))] }), gap(10)];
}

// ---------- numbering ----------
const numbering = [{ reference: 'bul', levels: [
  { level: 0, format: LevelFormat.BULLET, text: '●', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } }, run: { size: 16 } } },
  { level: 1, format: LevelFormat.BULLET, text: '○', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 1260, hanging: 360 } }, run: { size: 16 } } },
  { level: 2, format: LevelFormat.BULLET, text: '–', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 1800, hanging: 360 } } } } ] }];
let numCount = 0;
function numRef(start, skeleton) {
  const ref = 'num' + (++numCount);
  const ind = skeleton ? { left: 720, hanging: 360 } : { left: 720, hanging: 360 };
  if (skeleton) {
    const sk = (lv, text, left, hanging) => ({ level: lv, format: LevelFormat.DECIMAL, text, start: lv === 0 ? start : 1, alignment: AlignmentType.LEFT, style: { run: { bold: true, size: 20 }, paragraph: { indent: { left, hanging } } } });
    numbering.push({ reference: ref, levels: [sk(0, '%1.', 400, 400), sk(1, '%1.%2.', 1000, 600), sk(2, '%1.%2.%3.', 1700, 700)] });
    return ref;
  }
  numbering.push({ reference: ref, levels: [
    { level: 0, format: LevelFormat.DECIMAL, text: '%1.', start, alignment: AlignmentType.LEFT, style: { paragraph: { indent: ind }, run: skeleton ? { bold: true } : {} } },
    { level: 1, format: LevelFormat.BULLET, text: '○', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 1260, hanging: 360 } }, run: { size: 16 } } },
    { level: 2, format: LevelFormat.BULLET, text: '–', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 1800, hanging: 360 } } } } ] });
  return ref;
}


// ---------- step list (table) ----------
function stepTable(items, marker, frame) {
  const NUMW = 700, BODYW = TEXTW - NUMW;
  const dash = { style: BorderStyle.DASHED, size: 6, color: C.line };
  const rows = items.map((it, k) => {
    const last = k === items.length - 1;
    const brd = { top: (k === 0 && !frame) ? noBorder : dash, bottom: frame ? dash : noBorder, left: noBorder, right: noBorder };
    const numRun = marker
      ? new TextRun({ text: '\u27A4', font: 'Segoe UI Symbol', size: 32, color: C.orange })
      : new TextRun({ text: (it.n || (k + 1)) + '.', bold: true, size: 40, color: C.orange });
    const body = [];
    const mt = it.generic ? it.text.match(/^(\*\*.+?\*\*)\s*(.*)$/) : it.text.match(/^(\*\*.+?\*\*\s*\[[\d, ]+\][.:]?)\s+(.*)$/);
    if (mt) {
      if (it.strip) mt[1] = mt[1].replace(/\.\*\*$/, '**');
      body.push(p(inline(mt[1].replace(/\*\*/g, '')), { style: 'Normal', spacing: { after: 40 }, keepNext: true, run: { bold: true } }));
      body.splice(0, 1, p(inline(mt[1], {}), { style: 'ShagNazvanie' }));
      if (mt[2]) body.push(p(inline(mt[2]), { style: 'ShagOpisanie' }));
      else body[0] = p(inline(mt[1], {}), { style: 'ShagNazvanie', keepNext: false });
    } else body.push(p(inline(it.text), { style: 'ShagOpisanie' }));
    (it.children || []).forEach(ch => body.push(p(inline(ch.text), { style: 'ShagOpisanie', numbering: { reference: 'bul', level: 1 }, indent: { left: 540, hanging: 360 }, spacing: { before: 60, after: 0 } })));
    (it.extra || []).forEach(e => body.push(p(inline(e, it.strip ? {} : { size: 18 }), { style: 'ShagOpisanie', spacing: { before: 40, after: 0 } })));
    return new TableRow({ cantSplit: true, children: [
      new TableCell({ width: { size: NUMW, type: WidthType.DXA }, borders: brd, verticalAlign: VerticalAlign.CENTER, margins: { top: 140, bottom: 140, left: 60, right: 60 },
        children: [p([numRun], { style: 'ShagMarker' })] }),
      new TableCell({ width: { size: BODYW, type: WidthType.DXA }, borders: brd, verticalAlign: VerticalAlign.CENTER, margins: { top: 140, bottom: 140, left: 120, right: 60 },
        children: body })] });
  });
  return [new Table({ width: { size: TEXTW, type: WidthType.DXA }, columnWidths: [NUMW, TEXTW - NUMW],
    borders: { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder, insideHorizontal: dash, insideVertical: noBorder }, rows }), gap(8)];
}

// ---------- parse markdown ----------
let lines = fs.readFileSync(SRC, 'utf8').split('\n');
const cut = lines.findIndex(l => l.startsWith('# Заметки к черновику'));
if (cut > 0) lines = lines.slice(0, cut);

const content = []; // body children
const tocEntries = []; // {level, text, bm}
let hcount = 0;
let section = '';
const headingStyle = { 1: 'Heading1', 2: 'Heading2', 3: 'Heading3', 4: 'Heading4', 5: 'Heading5', 6: 'Heading6' };
const HL = { 1: D.HeadingLevel.HEADING_1, 2: D.HeadingLevel.HEADING_2, 3: D.HeadingLevel.HEADING_3, 4: D.HeadingLevel.HEADING_4, 5: D.HeadingLevel.HEADING_5, 6: D.HeadingLevel.HEADING_6 };

function isList(l) { return /^(\s*)([-*]|\d+\.) /.test(l); }
function isCodeLine(l) { return /^`.*`\s*$/.test(l) && !/^`[^`]*`\s+\S/.test(l) && (l.match(/`/g) || []).length === 2; }

let i = 0;
let pendingCode = null;
const flushCode = () => { if (pendingCode) { content.push(...exampleBlock(pendingCode)); pendingCode = null; } };
let lastParaText = '';
let inLit = false;
let introEnd = -1;
let litNums = [];

while (i < lines.length) {
  const line = lines[i];
  if (!line.trim()) { i++; continue; }
  // code lines (may be blank separated)
  if (isCodeLine(line)) {
    const text = line.trim().slice(1, -1);
    if (!pendingCode) pendingCode = [];
    pendingCode.push(text); i++;
    // peek: if next non-blank is also code, keep pending
    let j = i; while (j < lines.length && !lines[j].trim()) j++;
    if (!(j < lines.length && isCodeLine(lines[j]))) flushCode();
    continue;
  }
  flushCode();
  let m;
  if ((m = line.match(/^(#{1,6}) (.*)$/))) {
    const lvl = m[1].length; let text = m[2].trim();
    const bm = 'h' + (++hcount);
    section = text;
    inLit = lvl === 1 && text === 'Список литературы';
    if (inLit) {
      // signature before literature
      content.push(p([new TextRun({ text: 'С уважением, Барсукова-Палагина Марина.', italics: true, size: 28 })], { style: 'PodpisImya' }));
      content.push(p([new TextRun({ text: 'Старший инженер-программист подразделения web-разработок', italics: true, size: 28 })], { style: 'PodpisDolzhnost' }));
      content.push(p([new TextRun({ text: 'и команда проектной документации.', italics: true, size: 28 })], { style: 'PodpisDolzhnost' }));
    }
    if (introEnd < 0) introEnd = content.length - (inLit ? 3 : 0);
    const hp = new Paragraph({ heading: HL[lvl], pageBreakBefore: inLit, children: [new Bookmark({ id: bm, children: [new TextRun({ text })] })] });
    content.push(hp);
    if (lvl <= 2) tocEntries.push({ level: lvl, text, bm });
    i++;
    if (inLit) break;
    continue;
  }
  if (line.startsWith('|')) {
    const rows = [];
    while (i < lines.length && lines[i].startsWith('|')) {
      const cells = lines[i].replace(/^\|/, '').replace(/\|\s*$/, '').split(/(?<!\\)\|/).map(s => s.trim());
      rows.push(cells); i++;
    }
    content.push(...mdTable(rows)); continue;
  }
  if (line.startsWith('>')) {
    const buf = [];
    while (i < lines.length && lines[i].startsWith('>')) { buf.push(lines[i].replace(/^>\s?/, '')); i++; }
    content.push(...callout(buf.join(' '))); continue;
  }
  if ((m = line.match(/^!\[([^\]]*)\]\(shot:([^)]+)\)/))) {
    const f = SHOTS + m[2] + '.jpg';
    const buf = fs.readFileSync(f);
    // jpeg size
    const [w, h] = JSON.parse(fs.readFileSync(__dirname + '/sizes.json', 'utf8'))[m[2]];
    let W = 669, H = Math.round(669 * h / w);
    if (H > 760) { H = 760; W = Math.round(760 * w / h); }
    content.push(p([new ImageRun({ type: 'jpg', data: buf, transformation: { width: W, height: H }, altText: { title: m[1], description: m[1], name: m[2] } })], { alignment: AlignmentType.CENTER, spacing: { after: 60 }, keepNext: true }));
    content.push(p([new TextRun({ text: m[1] })], { style: 'PodpisRisunka' }));
    i++; continue;
  }
  if (/^<sup>\*<\/sup> /.test(line)) {
    content.push(p([new TextRun({ text: '*', superScript: true, color: C.red }), new TextRun({ text: ' ' }), ...inline(line.replace(/^<sup>\*<\/sup> /, ''), {}, true)], { style: 'Primechanie' }));
    i++; continue;
  }
  if (/^\*Точные формулировки определяет юрист клиники\.\*$/.test(line.trim())) {
    content.push(p([new TextRun({ text: 'Точные формулировки определяет юрист клиники.' })], { style: 'Primechanie' })); i++; continue;
  }
  if (isList(line)) {
    // gather list
    const items = [];
    while (i < lines.length) {
      if (!lines[i].trim()) {
        let j = i; while (j < lines.length && !lines[j].trim()) j++;
        if (j < lines.length && (isList(lines[j]) || /^ {4}\S/.test(lines[j])) && items.length) { i = j; continue; }
        break;
      }
      const lm = lines[i].match(/^(\s*)([-*]|\d+\.) (.*)$/);
      if (lm) { items.push({ level: Math.floor(lm[1].length / 4), kind: /\d/.test(lm[2]) ? 'num' : 'bul', n: parseInt(lm[2]) || 0, text: lm[3], extra: [] }); i++; continue; }
      if (/^ {4}\S/.test(lines[i]) && items.length) { items[items.length - 1].extra.push(lines[i].trim()); i++; continue; }
      break;
    }
    const top = items[0];
    if (items.length === 1 && /^Копии всех документов/.test(items[0].text)) { content.push(...stepTable(items, true, true)); continue; }
    if (/^Перед запуском любой новой формы/.test(lastParaText) && top.kind === 'bul') { content.push(...stepTable(items, false)); continue; }
    if (/^Ниже перечислены блоки/.test(lastParaText) && top.kind === 'bul') {
      const grp = [];
      items.forEach(it => { if (it.level === 0) grp.push({ ...it, generic: true, children: [] }); else grp[grp.length - 1].children.push(it); });
      content.push(...stepTable(grp, true)); continue;
    }
    if (/^4\.1\./.test(section) && top.kind === 'num') {
      const grp = [];
      items.forEach(it => { if (it.level === 0) grp.push({ ...it, generic: true, children: [], strip: true }); else { const g = grp[grp.length - 1]; g.children.push(it); if (it.extra.length) { g.extra = (g.extra || []).concat(it.extra); it.extra = []; } } });
      content.push(...stepTable(grp, false)); continue;
    }
    if ((section === '5.2. Сайт и кабинеты' || section === '5.1. Документы') && top.kind === 'num') { content.push(...stepTable(items, false)); continue; }
    if ((section === '4.4. Заключение' || /^Живые примеры/.test(lastParaText.replace(/\*/g,''))) && top.kind === 'bul') { content.push(...stepTable(items, true)); continue; }
    const skeleton = top.kind === 'num' && /(состоит из|типовых разделов)/.test(lastParaText) ;
    const ref = top.kind === 'num' ? numRef(top.n || 1, skeleton) : 'bul';
    const lit = inLit && top.kind === 'num';
    const skelParas = [];
    items.forEach(it => {
      const lvl = Math.min(it.level, 2);
      const isTopNum = top.kind === 'num' && it.level === 0;
      const sty = skeleton ? 'SkeletDokumenta' : (it.kind === 'num' ? 'SpisokNumerovannyj' : 'SpisokMarkirovannyj');
      const o = { numbering: { reference: ref, level: lvl }, style: sty };
      (skeleton ? skelParas : content).push(p(inline(it.text), o));
      it.extra.forEach(e => (skeleton ? skelParas : content).push(p(inline(e), { style: 'Normal', indent: { left: skeleton ? 400 + lvl * 600 : 720 + lvl * 540 } })));
    });
    if (skeleton) {
      const nb = { top: noBorder, bottom: noBorder, right: noBorder, left: { style: BorderStyle.SINGLE, size: 60, color: C.peach } };
      content.push(boxTable(skelParas, { borders: nb, margins: { top: 100, bottom: 0, left: 360, right: 220 } }), gap(8));
    }
    continue;
  }
  if (line.startsWith('Где посмотреть:')) {
    const rest = line.slice('Где посмотреть:'.length);
    content.push(p([new TextRun({ text: 'Где посмотреть:', bold: true, color: C.agray }), ...inline(rest, { size: 20 })], { style: 'GdePosmotret' }));
    i++; continue;
  }
  // plain paragraph
  if (/^Необходимые изменения/.test(line)) { content.push(p(inline(line.trim()), { style: 'NeobhodimyeIzmeneniya' })); i++; continue; }
  content.push(p(inline(line.trim()), { style: 'Normal' }));
  lastParaText = line;
  i++;
}
flushCode();

// ---- literature: re-process entries separately (they are numbered list lines) ----
// handled above by list parser; replace with proper entry paragraphs
// (list parser captured them as numbered list items; rebuild)
function buildLiterature() {
  const start = lines.findIndex(l => l.startsWith('# Список литературы'));
  const out = [];
  for (let k = start + 1; k < lines.length; k++) {
    const l = lines[k]; if (!l.trim()) continue;
    const mm = l.match(/^(\d+)\. (.*)$/);
    if (mm) {
      const n = mm[1];
      const kids = [new Bookmark({ id: 'lit_' + n, children: [new TextRun({ text: n + '.', })] }), new TextRun({ text: '\t' })];
      // text with links
      let s = mm[2], pos = 0, r;
      const re = /\[([^\]]+)\]\(([^)\s]+)\)/g;
      while ((r = re.exec(s))) {
        if (r.index > pos) kids.push(new TextRun({ text: s.slice(pos, r.index) }));
        kids.push(new ExternalHyperlink({ link: r[2], children: [new TextRun({ text: r[1], style: 'Hyperlink' })] }));
        pos = re.lastIndex;
      }
      if (pos < s.length) kids.push(new TextRun({ text: s.slice(pos) }));
      out.push(new Paragraph({ style: 'SpisokLiteratury', children: kids }));
    } else if (/^\*\*[^*]+\*\*$/.test(l.trim())) {
      out.push(new Paragraph({ heading: HL[4], children: [new TextRun({ text: l.trim().replace(/\*\*/g, '') })] }));
    } else if (l.startsWith('Все электронные ресурсы')) {
      out.push(new Paragraph({ style: 'Normal', children: [new TextRun({ text: l.trim() })] }));
    }
  }
  return out;
}

// ---------- assemble ----------
const dashB = { style: BorderStyle.DASHED, size: 6, color: C.line };
function pstyle(id, name, run, para, extra = {}) {
  return { id, name, basedOn: extra.basedOn || 'Normal', next: extra.next || 'Normal', quickFormat: true, run, paragraph: para, ...(extra.raw || {}) };
}
const styles = {
  default: { document: { run: { font: 'Calibri', size: 22, color: '000000' }, paragraph: { spacing: { after: 200, line: 240, lineRule: 'auto' } } } },
  paragraphStyles: [
    { id: 'Title', name: 'Название документа', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 40, bold: true, color: C.dgray }, paragraph: { spacing: { before: 240, after: 60 } } },
    pstyle('DataDokumenta', 'Дата документа', { size: 20, color: C.agray }, { spacing: { after: 300 } }),
    { id: 'Heading1', name: 'Заголовок 1 (раздел)', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 36, bold: true, color: C.dgray }, paragraph: { spacing: { before: 360, after: 220 }, keepNext: true, outlineLevel: 0, border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: C.orange, space: 4 } } } },
    { id: 'Heading2', name: 'Заголовок 2 (подраздел)', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 30, bold: true, color: C.black }, paragraph: { spacing: { before: 280, after: 160 }, keepNext: true, outlineLevel: 1 } },
    { id: 'Heading3', name: 'Заголовок 3', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 26, bold: true, color: C.dgray }, paragraph: { spacing: { before: 220, after: 140 }, keepNext: true, outlineLevel: 2 } },
    { id: 'Heading4', name: 'Заголовок 4 (подзаголовок)', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 22, bold: true, color: C.dgray }, paragraph: { spacing: { before: 160, after: 120 }, keepNext: true, outlineLevel: 3 } },
    { id: 'Heading5', name: 'Заголовок 5', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 22, bold: true, italics: true, color: C.dgray }, paragraph: { spacing: { before: 140, after: 100 }, keepNext: true, outlineLevel: 4 } },
    { id: 'Heading6', name: 'Заголовок 6', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 22, italics: true, color: C.agray }, paragraph: { spacing: { before: 120, after: 90 }, keepNext: true, outlineLevel: 5 } },
    pstyle('ZagolovokSoderzhaniya', 'Заголовок содержания', { size: 36, bold: true, color: C.dgray }, { spacing: { before: 0, after: 220 }, keepNext: true, pageBreakBefore: true, border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: C.orange, space: 9 } } }),
    { id: 'TOC1', name: 'Оглавление 1', basedOn: 'Normal', next: 'Normal', run: { size: 22, bold: true, color: C.dgray }, paragraph: { spacing: { after: 120 }, tabStops: [{ type: TabStopType.RIGHT, position: TEXTW, leader: LeaderType.DOT }] } },
    { id: 'TOC2', name: 'Оглавление 2', basedOn: 'Normal', next: 'Normal', run: { size: 22, color: C.dgray }, paragraph: { spacing: { after: 100 }, indent: { left: 360 }, tabStops: [{ type: TabStopType.RIGHT, position: TEXTW, leader: LeaderType.DOT }] } },
    pstyle('SpisokMarkirovannyj', 'Список маркированный', {}, { spacing: { after: 120 } }),
    pstyle('SpisokNumerovannyj', 'Список нумерованный', {}, { spacing: { after: 120 } }),
    pstyle('SkeletDokumenta', 'Скелет документа', { size: 20 }, { spacing: { after: 120 } }),
    pstyle('SpisokLiteratury', 'Список литературы', { size: 18 }, { spacing: { after: 120, line: 240, lineRule: 'auto' }, indent: { left: 720, hanging: 360 }, tabStops: [{ type: TabStopType.LEFT, position: 720 }] }),
    pstyle('Primechanie', 'Примечание', { size: 18, italics: true, color: C.red }, { spacing: { after: 200 } }),
    pstyle('VreZka', 'Врезка для специалиста', { size: 18 }, { spacing: { after: 0 } }),
    pstyle('PrimerTeksta', 'Пример текста документа', { font: MONO, size: 20 }, { spacing: { after: 60 } }),
    pstyle('GdePosmotret', 'Где посмотреть', { size: 20 }, { spacing: { before: 160, after: 200 } }),
    pstyle('PodpisRisunka', 'Подпись к рисунку', { size: 18, italics: true, color: C.agray }, { alignment: AlignmentType.CENTER, spacing: { after: 240 } }),
    pstyle('PodpisImya', 'Подпись автора — имя', { size: 28, italics: true }, { alignment: AlignmentType.RIGHT, spacing: { before: 360, after: 20 }, keepNext: true }),
    pstyle('PodpisDolzhnost', 'Подпись автора — должность', { size: 28, italics: true }, { alignment: AlignmentType.RIGHT, spacing: { after: 20 } }),
    pstyle('ZagolovokYacheyki', 'Заголовок в ячейке', { bold: true, allCaps: true }, { spacing: { after: 80 }, keepNext: true }),
    pstyle('TekstYacheyki', 'Текст в ячейке', {}, { spacing: { after: 80 } }),
    pstyle('OtbivkaOranzh', 'Отбивка: оранжевая линия', {}, { keepNext: true, spacing: { before: 160, after: 0 }, border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: C.orange, space: 1 } } }, { next: 'OtbivkaRazdelitel' }),
    pstyle('OtbivkaPunktir', 'Отбивка: серый пунктир', {}, { keepNext: true, spacing: { before: 160, after: 0 }, border: { bottom: { style: BorderStyle.DASHED, size: 6, color: 'CCCCCC', space: 1 } } }, { next: 'OtbivkaRazdelitel' }),
    pstyle('OtbivkaRazdelitel', 'Отбивка: разделитель', { size: 4 }, { keepNext: true, spacing: { before: 0, after: 0, line: 160, lineRule: 'exact' } }),
    pstyle('ZagMezhduLiniyamiOr', 'Заголовок между линиями (оранжевый)', { size: 36, bold: true, color: C.dgray }, { keepNext: true, spacing: { before: 0, after: 220 }, border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: C.orange, space: 9 } } }),
    pstyle('ZagMezhduLiniyamiPu', 'Заголовок между линиями (пунктир)', { size: 36, bold: true, color: C.dgray }, { keepNext: true, spacing: { before: 0, after: 220 }, border: { bottom: { style: BorderStyle.DASHED, size: 6, color: 'CCCCCC', space: 9 } } }),
    pstyle('NeobhodimyeIzmeneniya', 'Необходимые изменения', { underline: { type: 'single' } }, { keepNext: true, spacing: { before: 120, after: 120 } }),
    pstyle('ShagMarker', 'Шаг: номер или маркер', { bold: true, size: 40, color: C.orange }, { alignment: AlignmentType.CENTER, spacing: { after: 0 } }),
    pstyle('ShagNazvanie', 'Шаг: название', { bold: true }, { spacing: { after: 40 }, keepNext: true }, { next: 'ShagOpisanie' }),
    pstyle('ShagOpisanie', 'Шаг: описание', {}, { spacing: { after: 0 } }),
    pstyle('Tsitata', 'Цитата', { italics: true, size: 26 }, { spacing: { after: 200 } }),
    pstyle('TsitataRazvernutaya', 'Цитата развёрнутая', { italics: true }, {}),
    pstyle('IstochnikTsitaty', 'Источник цитаты', { italics: false, size: 18, color: C.agray }, {}),
    pstyle('RazryvPrimera', 'Разрыв примера', { italics: true, color: '833C0B' }, { spacing: { after: 120 } }),
  ],
  characterStyles: [
    { id: 'Metka', name: 'Метка', basedOn: 'DefaultParagraphFont', quickFormat: true, run: { bold: true, size: 22 } },
    { id: 'NadpisInterfeysa', name: 'Надпись интерфейса', basedOn: 'DefaultParagraphFont', quickFormat: true, run: { font: MONO, size: 20 } },
    { id: 'NazvanieDokumenta', name: 'Название документа в тексте', basedOn: 'DefaultParagraphFont', quickFormat: true, run: { italics: true } },
    { id: 'TerminChernyj', name: 'Термин (чёрный пунктир)', basedOn: 'DefaultParagraphFont', quickFormat: true, run: { bold: true, color: '000000', underline: { type: 'dotted', color: '000000' } } },
    { id: 'TerminRyzhij', name: 'Термин (рыжий курсив)', basedOn: 'DefaultParagraphFont', quickFormat: true, run: { bold: true, italics: true, color: C.orange } },
    { id: 'Hyperlink', name: 'Hyperlink', basedOn: 'DefaultParagraphFont', run: { color: C.blue, underline: { type: 'single' } } }],
};

const hdrGray = { size: 18, color: C.gray };
function hdrLine(text, href) {
  const kids = href ? [new ExternalHyperlink({ link: href, children: [new TextRun({ text, ...hdrGray })] })] : [new TextRun({ text, ...hdrGray })];
  return new Paragraph({ alignment: AlignmentType.RIGHT, spacing: { after: 40 }, children: kids });
}
const logoBuf = fs.readFileSync(LOGO);
const hb = { style: BorderStyle.SINGLE, size: 4, color: C.line };
const none = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
const headerTable = new Table({
  width: { size: TEXTW, type: WidthType.DXA }, columnWidths: [5000, 5040],
  borders: { top: none, left: none, right: none, bottom: hb, insideHorizontal: none, insideVertical: none },
  rows: [new TableRow({ children: [
    new TableCell({ width: { size: 5000, type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER, borders: { top: none, left: none, right: none, bottom: hb }, margins: { bottom: 230 },
      children: [new Paragraph({ spacing: { after: 0 }, children: [new ImageRun({ type: 'png', data: logoBuf, transformation: { width: 246, height: 56 } })] })] }),
    new TableCell({ width: { size: 5040, type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER, borders: { top: none, left: none, right: none, bottom: hb }, margins: { bottom: 230 },
      children: [hdrLine('Создание и продвижение сайтов'), hdrLine('cybermechanica.ru', 'https://cybermechanica.ru/'), hdrLine('+7 831 413-61-84', 'tel:88314136184')] }),
  ] })],
});

const TITLE = 'Персональные данные на страницах личных кабинетов медицинской организации';
const DATE = '19 октября 2026 г.';
fs.writeFileSync(__dirname + '/toc.json', JSON.stringify(tocEntries));
const intro = content.slice(0, introEnd);
const rest = content.slice(introEnd);

const tocParas = tocEntries.map((e, k) => new Paragraph({ style: e.level === 1 ? 'TOC1' : 'TOC2', children: [
  ...(k === 0 ? [new TextRun({ text: '@@TOCSTART@@' })] : []),
  new InternalHyperlink({ anchor: e.bm, children: [new TextRun({ text: e.text }), new TextRun({ text: '\t' + (PAGES[e.bm] || '0') })] }),
  ...(k === tocEntries.length - 1 ? [new TextRun({ text: '@@TOCEND@@' })] : []),
] }));
// literature heading is the last toc entry candidate: already included (level 1)

const body = [
  headerTable,
  new Paragraph({ style: 'Title', spacing: { before: 240, after: 60 }, children: [new TextRun({ text: TITLE })] }),
  new Paragraph({ style: 'DataDokumenta', children: [new TextRun({ text: DATE })] }),
  ...intro,
  new Paragraph({ style: 'ZagolovokSoderzhaniya', children: [new TextRun({ text: 'Содержание' })] }),
  ...tocParas,
  new Paragraph({ children: [new D.PageBreak()] }),
  ...rest,
  ...buildLiterature(),
];

const doc = new Document({
  creator: 'Барсукова-Палагина Марина', title: TITLE,
  styles, numbering: { config: numbering },
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 998, bottom: 998, left: 1100, right: 1100, footer: 448 } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: [PageNumber.CURRENT], size: 22, color: C.dgray })] })] }) },
    children: body,
  }],
});
Packer.toBuffer(doc).then(b => { fs.writeFileSync(OUT, b); console.log('ok', OUT, b.length); });
