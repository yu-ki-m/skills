#!/usr/bin/env node
// Reads an .xlsx file into a workbook (excel-html-workbook/v1) that the page shows as Excel shows the file, as far as
// the page can hold it. What the page cannot hold is replaced by the nearest thing it can (a number format, a border,
// a fill) or left out (charts, comments, ...), and every such case is reported.
//
//   node scripts/read_xlsx.cjs 見積.xlsx        (scripts/build.py --from-xlsx runs this)
//
// It prints {workbook, warnings, notes} as JSON: warnings are sentences for the user, notes say which cells and fields
// differ from the file on purpose (scripts/verify_xlsx.py --source uses them).
// A formula stays a formula when the page can compute it. That is asked of assets/core.js each time (it must read the
// formula and know every function in it), so a function added to core.js is kept from then on. Other formulas become
// the value Excel saved. Only Node.js built-ins are used; the file is never executed.
'use strict';
const crypto = require('crypto');
const fs = require('fs');
const path = require('path');
const zlib = require('zlib');
const C = require(path.join(__dirname, '..', 'assets', 'core.js'));

const LIMIT = {rows: 500, cols: 100, sheets: 30};
const EMU_PER_PX = 9525;
// Excel's legacy palette by index; styles.xml may replace it (<indexedColors>). 64 and above are system colours.
const PALETTE = ('000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF ' +
  '800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF ' +
  '000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 ' +
  '3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333').split(' ');
// The Office theme's colours (2013-2022) in Excel's theme-index order (lt1, dk1, lt2, dk2, accent1-6, hlink, folHlink),
// for a file without a theme part.
const OFFICE_THEME = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'];
// A theme's system colour shows as the colour Windows has for it (not the lastClr written in the file; measured).
const SYSTEM_COLOR = {windowText: '000000', window: 'FFFFFF'};
// Column widths are counted in the widest digit of the Normal style's font. Its width at 96dpi for 11pt fonts; other
// sizes scale with the size. For Yu Gothic 11pt it is 8px (10px at 120dpi, measured in desktop Excel 16.0). Fonts whose
// width rounds differently at other display scalings (MS PGothic, Meiryo, Calibri ...) give approximate widths there.
const DIGIT_PX_11 = {'游ゴシック': 8, 'yu gothic': 8, '游ゴシック light': 8, 'yu gothic light': 8, '游明朝': 8, 'yu mincho': 8,
  'ｍｓ ｐゴシック': 8, 'ms pgothic': 8, 'ｍｓ ゴシック': 8, 'ms gothic': 8, 'ｍｓ 明朝': 8, 'ms mincho': 8, 'ｍｓ ｐ明朝': 8, 'ms pmincho': 8,
  'メイリオ': 9, 'meiryo': 9, 'meiryo ui': 9, 'calibri': 7, 'aptos narrow': 7, 'aptos': 7, 'arial': 8};
// The height (pt) of a row that fits the Normal style's font of 11pt, at 100% display scaling (other sizes in
// proportion). Excel fits rows to it unless the sheet's default height is marked as set (customHeight). These are the
// commonly known values at 100%; at 125% desktop Excel 16.0 showed 18, 14.4 and 13.2pt, within the checker's 0.8pt.
const ROW_PT_11 = {'yu gothic': 18.75, 'yu mincho': 18.75, 'calibri': 15, 'aptos': 15, 'ms pgothic': 13.5, 'ms gothic': 13.5};
// The height of an empty row in a sheet that gives no default height: Excel's own (Yu Gothic 11pt), whatever the font.
const EXCEL_ROW_PT = 18.75;
const BORDER = {hair: '0.5px solid', thin: '1px solid', medium: '2px solid', thick: '3px solid', dashed: '1px dashed',
  mediumDashed: '2px dashed', dotted: '1px dotted', double: '3px double'};
const NEAR_BORDER = {dashDot: '1px dashed', dashDotDot: '1px dashed', mediumDashDot: '2px dashed', mediumDashDotDot: '2px dashed', slantDashDot: '2px dashed'};
// Share of the foreground colour in Excel's pattern fills (the rest is the background colour).
const PATTERN = {gray0625: 0.0625, gray125: 0.125, lightGray: 0.25, mediumGray: 0.5, darkGray: 0.75, lightHorizontal: 0.25, lightVertical: 0.25,
  lightDown: 0.25, lightUp: 0.25, lightGrid: 0.4, lightTrellis: 0.4, darkHorizontal: 0.5, darkVertical: 0.5, darkDown: 0.5, darkUp: 0.5, darkGrid: 0.6, darkTrellis: 0.6};
// Built-in number formats (Japanese Excel's spelling where the locale decides it).
const BUILTIN_FORMAT = {0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 5: '"¥"#,##0;"¥"\\-#,##0', 6: '"¥"#,##0;[Red]"¥"\\-#,##0',
  7: '"¥"#,##0.00;"¥"\\-#,##0.00', 8: '"¥"#,##0.00;[Red]"¥"\\-#,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??',
  14: 'yyyy/m/d', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'yyyy/m/d h:mm',
  27: '[$-411]ge.m.d', 28: '[$-411]ggge"年"m"月"d"日"', 29: '[$-411]ggge"年"m"月"d"日"', 30: 'm/d/yy', 31: 'yyyy"年"m"月"d"日"', 32: 'h"時"mm"分"',
  33: 'h"時"mm"分"ss"秒"', 34: 'yyyy"年"m"月"', 35: 'm"月"d"日"', 36: '[$-411]ge.m.d', 37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)',
  39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)', 45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mm:ss.0', 48: '##0.0E+0', 49: '@',
  50: '[$-411]ge.m.d', 51: '[$-411]ggge"年"m"月"d"日"', 52: 'yyyy"年"m"月"', 53: 'm"月"d"日"', 54: '[$-411]ggge"年"m"月"d"日"', 55: 'yyyy"年"m"月"',
  56: 'm"月"d"日"', 57: '[$-411]ge.m.d', 58: '[$-411]ggge"年"m"月"d"日"'};

// ---- ZIP and XML ----------------------------------------------------------------------------------------------------

function unzip(buffer) {
  let end = buffer.length - 22;
  while (end >= 0 && buffer.readUInt32LE(end) !== 0x06054b50) end--;
  if (end < 0) throw Error('xlsx（ZIP）として読めません。古い .xls やパスワード付きのファイルなら、Excelで .xlsx として保存し直してください。');
  const count = buffer.readUInt16LE(end + 10), parts = new Map();
  let p = buffer.readUInt32LE(end + 16);
  if (p === 0xffffffff) throw Error('ZIP64 の xlsx には対応していません。');
  for (let i = 0; i < count; i++) {
    if (buffer.readUInt32LE(p) !== 0x02014b50) throw Error('xlsx（ZIP）の目次が壊れています。');
    const flags = buffer.readUInt16LE(p + 8), method = buffer.readUInt16LE(p + 10), size = buffer.readUInt32LE(p + 20);
    const nameLength = buffer.readUInt16LE(p + 28), extra = buffer.readUInt16LE(p + 30), comment = buffer.readUInt16LE(p + 32), local = buffer.readUInt32LE(p + 42);
    const name = buffer.toString('utf8', p + 46, p + 46 + nameLength);
    if (flags & 1) throw Error('暗号化された xlsx は読めません。');
    const start = local + 30 + buffer.readUInt16LE(local + 26) + buffer.readUInt16LE(local + 28), raw = buffer.subarray(start, start + size);
    if (method !== 0 && method !== 8) throw Error('未対応の圧縮方式の xlsx です: ' + method);
    parts.set(name.replace(/\\/g, '/'), method === 8 ? zlib.inflateRawSync(raw) : Buffer.from(raw));
    p += 46 + nameLength + extra + comment;
  }
  return parts;
}

const ENTITY = {lt: '<', gt: '>', amp: '&', quot: '"', apos: "'"};
const decode = s => s.replace(/&(#[xX][0-9a-fA-F]+|#\d+|lt|gt|amp|quot|apos);/g, (_, e) => e[0] === '#' ? String.fromCodePoint(/^#x/i.test(e) ? parseInt(e.slice(2), 16) : +e.slice(1)) : ENTITY[e]);

/**
 * Elements as {name, attrs, children}; text as strings. Entities other than the five XML ones are not expanded.
 * Line ends are made LF first, as an XML reader must (a CR that is meant is written as _x000D_ or &#13;).
 */
function parseXml(source) {
  const text = source.replace(/\r\n?/g, '\n');
  const root = {name: '', attrs: {}, children: []}, stack = [root];
  const re = /<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[([\s\S]*?)\]\]>|<!DOCTYPE[^>]*>|<\/([^\s>]+)\s*>|<([^\s/>!?]+)((?:\s+[^\s=]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)/g;
  let m;
  while ((m = re.exec(text))) {
    const top = stack[stack.length - 1];
    if (m[1] !== undefined) top.children.push(m[1]);
    else if (m[2]) { if (stack.length > 1) stack.pop(); }
    else if (m[3]) {
      const attrs = {};
      for (const a of m[4].matchAll(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) attrs[a[1]] = decode(a[2] ?? a[3]);
      const el = {name: m[3], attrs, children: []};
      top.children.push(el);
      if (!m[5]) stack.push(el);
    } else if (m[6] !== undefined) top.children.push(decode(m[6]));
  }
  return root.children.find(c => typeof c !== 'string') || root;
}
const local = name => name.replace(/^.*:/, '');
const kids = (el, name) => (el?.children || []).filter(c => typeof c !== 'string' && (!name || local(c.name) === name));
const kid = (el, name) => kids(el, name)[0];
const textOf = el => (el?.children || []).map(c => typeof c === 'string' ? c : textOf(c)).join('');
// Excel writes characters XML cannot hold as _xHHHH_ (and a literal "_x" escape with its "_" as _x005F_).
const unescapeX = s => s.replace(/_x([0-9A-Fa-f]{4})_/g, (_, h) => String.fromCharCode(parseInt(h, 16)));

function resolve(base, target) {
  if (target.startsWith('/')) return target.slice(1);
  const parts = base.split('/').slice(0, -1);
  for (const piece of target.split('/')) piece === '..' ? parts.pop() : piece && piece !== '.' && parts.push(piece);
  return parts.join('/');
}
function relationships(parts, partName) {
  const name = partName ? partName.replace(/([^/]+)$/, '_rels/$1.rels') : '_rels/.rels', out = {};
  if (!parts.has(name)) return out;
  for (const r of kids(parseXml(parts.get(name).toString('utf8')), 'Relationship')) {
    const external = r.attrs.TargetMode === 'External';
    out[r.attrs.Id] = {type: (r.attrs.Type || '').replace(/^.*\//, ''), target: external ? r.attrs.Target : resolve(partName, r.attrs.Target), external};
  }
  return out;
}

// ---- Colours ----------------------------------------------------------------------------------------------------------

// Excel's tint: the colour in HLS with HLSMAX 240 (Windows' integer conversion), lightness changed, rounded back.
// Matched every one of 132 theme colour and tint pairs that desktop Excel 16.0 shows.
function tint(hex, t) {
  if (!t) return hex;
  const HLSMAX = 240, RGBMAX = 255, div = (a, b) => Math.floor(a / b);
  const [R, G, B] = [0, 2, 4].map(i => parseInt(hex.slice(i, i + 2), 16));
  const cMax = Math.max(R, G, B), cMin = Math.min(R, G, B);
  let L = div((cMax + cMin) * HLSMAX + RGBMAX, 2 * RGBMAX), H, S;
  if (cMax === cMin) { S = 0; H = div(HLSMAX * 2, 3); } else {
    S = L <= HLSMAX / 2 ? div((cMax - cMin) * HLSMAX + div(cMax + cMin, 2), cMax + cMin)
      : div((cMax - cMin) * HLSMAX + div(2 * RGBMAX - cMax - cMin, 2), 2 * RGBMAX - cMax - cMin);
    const d = c => div((cMax - c) * div(HLSMAX, 6) + div(cMax - cMin, 2), cMax - cMin);
    H = R === cMax ? d(B) - d(G) : G === cMax ? div(HLSMAX, 3) + d(R) - d(B) : div(2 * HLSMAX, 3) + d(G) - d(R);
    if (H < 0) H += HLSMAX;
    if (H > HLSMAX) H -= HLSMAX;
  }
  L = t < 0 ? Math.floor(L * (1 + t)) : Math.floor(L * (1 - t) + (HLSMAX - Math.floor(HLSMAX * (1 - t))));
  const hue = (n1, n2, h) => {
    if (h < 0) h += HLSMAX;
    if (h > HLSMAX) h -= HLSMAX;
    if (h < HLSMAX / 6) return n1 + div((n2 - n1) * h + div(HLSMAX, 12), div(HLSMAX, 6));
    if (h < HLSMAX / 2) return n2;
    if (h < div(HLSMAX * 2, 3)) return n1 + div((n2 - n1) * (div(HLSMAX * 2, 3) - h) + div(HLSMAX, 12), div(HLSMAX, 6));
    return n1;
  };
  let rgb;
  if (S === 0) rgb = [L, L, L];
  else {
    const m2 = L <= HLSMAX / 2 ? div(L * (HLSMAX + S) + div(HLSMAX, 2), HLSMAX) : L + S - div(L * S + div(HLSMAX, 2), HLSMAX), m1 = 2 * L - m2;
    rgb = [hue(m1, m2, H + div(HLSMAX, 3)), hue(m1, m2, H), hue(m1, m2, H - div(HLSMAX, 3))];
  }
  return rgb.map(v => Math.max(0, Math.min(255, div(v * RGBMAX + div(HLSMAX, 2), HLSMAX))).toString(16).padStart(2, '0')).join('').toUpperCase();
}

/** '#rrggbb' for an Excel colour element, or fallback when it is missing or automatic. */
function colorOf(el, book, fallback) {
  if (!el) return fallback;
  const a = el.attrs;
  let hex = null;
  if (a.rgb && /^[0-9A-Fa-f]{6,8}$/.test(a.rgb)) hex = a.rgb.slice(-6).toUpperCase();
  else if (a.theme !== undefined) hex = book.theme[+a.theme] || null;
  else if (a.indexed !== undefined) hex = +a.indexed < book.palette.length ? book.palette[+a.indexed] : +a.indexed === 65 ? 'FFFFFF' : '000000';
  if (!hex) return fallback;
  return '#' + tint(hex, a.tint ? +a.tint : 0).toLowerCase();
}
const mix = (fg, bg, share) => '#' + [1, 3, 5].map(i => Math.round(parseInt(fg.slice(i, i + 2), 16) * share + parseInt(bg.slice(i, i + 2), 16) * (1 - share))
  .toString(16).padStart(2, '0')).join('');

// ---- Number formats ---------------------------------------------------------------------------------------------------

function sections(code) {
  const out = [];
  let cur = '', quote = false, bracket = false;
  for (let i = 0; i < code.length; i++) {
    const ch = code[i];
    if (ch === '\\' && !quote) { cur += ch + (code[i + 1] ?? ''); i++; continue; }
    if (ch === '"') quote = !quote;
    else if (!quote && ch === '[') bracket = true;
    else if (!quote && ch === ']') bracket = false;
    if (ch === ';' && !quote && !bracket) { out.push(cur); cur = ''; } else cur += ch;
  }
  out.push(cur);
  return out;
}
// The shape of a format section without colours, locales, quotes, escapes and padding: "¥"#,##0 and [$¥-411]#,##0 → ¥#,##0.
const plain = s => s.replace(/\[\$([^\]-]*)(?:-[0-9A-Fa-f]+)?\]/g, '$1').replace(/\[[^\]]*\]/g, '').replace(/"([^"]*)"/g, '$1')
  .replace(/\\(.)/g, '$1').replace(/_./g, '').replace(/\*./g, '').trim();

/** The page's format for an Excel format code, and whether it shows numbers the same way (core.js formatOf: the same
    format, or the nearest of the page's formats). */
function mapFormat(code) {
  return C.formatOf(code);
}

// ---- Styles -----------------------------------------------------------------------------------------------------------

// The font of a file without fonts (or without a styles part).
const NO_FONT = {name: 'Yu Gothic', size: 11, bold: false, italic: false, strike: false, underline: null, color: '#000000'};

function readStyles(xml, book) {
  const formats = {...BUILTIN_FORMAT};
  for (const f of kids(kid(xml, 'numFmts'), 'numFmt')) formats[f.attrs.numFmtId] = f.attrs.formatCode;
  const flag = (el, name) => { const e = kid(el, name); return !!e && e.attrs.val !== '0' && e.attrs.val !== 'false'; };
  const fonts = kids(kid(xml, 'fonts'), 'font').map(f => ({
    // The page names fonts in English, as its ribbon lists them: 游ゴシック is Yu Gothic.
    name: (n => C.FONT_ALIAS[n] || n)(kid(f, 'name')?.attrs.val || 'Yu Gothic'), size: +(kid(f, 'sz')?.attrs.val || 11), bold: flag(f, 'b'), italic: flag(f, 'i'), strike: flag(f, 'strike'),
    underline: (u => !u || u.attrs.val === 'none' ? null : u.attrs.val || 'single')(kid(f, 'u')), // <u val="none"/> is no underline
    vertAlign: kid(f, 'vertAlign')?.attrs.val, color: colorOf(kid(f, 'color'), book, '#000000'),
  }));
  const fills = kids(kid(xml, 'fills'), 'fill').map(f => {
    const p = kid(f, 'patternFill'), g = kid(f, 'gradientFill');
    if (g) {
      const stops = kids(g, 'stop').map(s => colorOf(kid(s, 'color'), book, '#ffffff'));
      return {fill: stops.length ? stops.reduce((acc, c, i) => i ? mix(c, acc, 1 / (i + 1)) : c) : 'none', note: 'グラデーションの塗りは、その平均の色1色にした'};
    }
    const type = p?.attrs.patternType || 'none'; // without a pattern type, Excel does not fill (whatever the colours; measured)
    if (type === 'none') return {fill: 'none'};
    const fg = colorOf(kid(p, 'fgColor'), book, '#000000');
    if (type === 'solid') return {fill: fg};
    return {fill: mix(fg, colorOf(kid(p, 'bgColor'), book, '#ffffff'), PATTERN[type] ?? 0.5), note: `網かけ（${type}）の塗りは、混ぜた色1色にした`};
  });
  const borders = kids(kid(xml, 'borders'), 'border').map(b => {
    const out = {notes: []};
    for (const [side, key] of [['top', 'borderTop'], ['right', 'borderRight'], ['bottom', 'borderBottom'], ['left', 'borderLeft']]) {
      const el = kid(b, side) || kid(b, side === 'left' ? 'start' : side === 'right' ? 'end' : side);
      const style = el?.attrs.style;
      if (!style || style === 'none') { out[key] = 'none'; continue; }
      const kind = BORDER[style] || NEAR_BORDER[style] || '1px solid';
      if (!BORDER[style]) out.notes.push({field: {borderTop: 'bTop', borderRight: 'bRight', borderBottom: 'bBottom', borderLeft: 'bLeft'}[key], reason: `罫線（${style}）は「${kind}」にした`});
      out[key] = kind + ' ' + colorOf(kid(el, 'color'), book, '#000000');
    }
    const diagonal = kid(b, 'diagonal');
    if (diagonal?.attrs.style && diagonal.attrs.style !== 'none' && (b.attrs.diagonalUp === '1' || b.attrs.diagonalDown === '1'))
      out.notes.push({field: null, reason: '斜めの罫線は移せない'});
    return out;
  });
  const xfs = kids(kid(xml, 'cellXfs'), 'xf').map(x => ({
    numFmtId: +(x.attrs.numFmtId || 0), fontId: +(x.attrs.fontId || 0), fillId: +(x.attrs.fillId || 0), borderId: +(x.attrs.borderId || 0),
    alignment: kid(x, 'alignment')?.attrs || {},
  }));
  const normalXf = kid(kid(xml, 'cellStyleXfs'), 'xf');
  // Without a Normal style (no styles part), Excel uses its own: Yu Gothic 11pt, vertically centred (Japanese Excel).
  const normal = {font: fonts[+(normalXf?.attrs.fontId || 0)] || fonts[0] || NO_FONT, vertical: kid(normalXf, 'alignment')?.attrs.vertical || (normalXf ? 'bottom' : 'center')};
  return {formats, fonts, fills, borders, xfs, normal};
}

// The Excel spelling of the page's formats that differ from it in writing (as scripts/xlsx.cjs writes them).
const EXCEL_CODE = C.EXCEL_FORMAT; // how Excel writes the page's formats that have no number of their own
// For a border side: the neighbouring cell (rows, columns away) and its side that is the same line in Excel.
const NEIGHBOUR_SIDE = {bTop: [-1, 0, 'bBottom'], bBottom: [1, 0, 'bTop'], bLeft: [0, -1, 'bRight'], bRight: [0, 1, 'bLeft']};
const HORIZONTAL = {general: 'general', left: 'left', center: 'center', right: 'right', fill: 'left', justify: 'left', distributed: 'center', centerContinuous: 'center'};
const VERTICAL = {top: 'top', center: 'middle', bottom: 'bottom', justify: 'middle', distributed: 'middle'};

/** The page's style for cellXfs[index] (a full style), with what had to change: [{field, reason}] (field as verify_xlsx.py names it). */
function styleOf(styles, index) {
  const cache = styles.cache || (styles.cache = new Map());
  if (cache.has(index)) return cache.get(index);
  const xf = styles.xfs[index] || styles.xfs[0] || {numFmtId: 0, fontId: 0, fillId: 0, borderId: 0, alignment: {vertical: styles.normal.vertical}};
  const font = styles.fonts[xf.fontId] || styles.fonts[0] || NO_FONT, fill = styles.fills[xf.fillId] || {fill: 'none'}, border = styles.borders[xf.borderId] || {notes: []};
  const a = xf.alignment, notes = [];
  const st = {...C.DEFAULT};
  st.font = font.name;
  st.size = Math.min(409, Math.max(1, font.size));
  if (st.size !== font.size) notes.push({field: 'size', reason: `文字の大きさ ${font.size}pt は ${st.size}pt にした（HTMLは1〜409pt）`});
  Object.assign(st, {bold: font.bold, italic: font.italic, strike: font.strike, underline: !!font.underline, color: font.color});
  if (font.underline && font.underline !== 'single') notes.push({field: 'underline', reason: `下線（${font.underline}）は一重の下線にした`});
  if (font.vertAlign && font.vertAlign !== 'baseline') notes.push({field: null, reason: '上付き・下付きの文字は、普通の文字にした'});
  st.fill = fill.fill;
  if (fill.note) notes.push({field: 'fill', reason: fill.note});
  for (const key of ['borderTop', 'borderRight', 'borderBottom', 'borderLeft']) st[key] = border[key] || 'none';
  notes.push(...border.notes);
  const horizontal = a.horizontal || 'general';
  st.align = HORIZONTAL[horizontal] || 'general';
  if (!['general', 'left', 'center', 'right'].includes(horizontal)) notes.push({field: 'halign', reason: `横位置（${horizontal}）は「${st.align}」にした`});
  const vertical = a.vertical || 'bottom';
  st.valign = VERTICAL[vertical] || 'bottom';
  if (!['top', 'center', 'bottom'].includes(vertical)) notes.push({field: 'valign', reason: `縦位置（${vertical}）は「${st.valign}」にした`});
  st.wrap = a.wrapText === '1' || a.wrapText === 'true';
  const indent = +(a.indent || 0);
  st.indent = Math.min(15, indent);
  if (indent > 15) notes.push({field: 'indent', reason: `インデント ${indent} は 15 にした`});
  if (st.indent > 0 && st.align === 'general') { st.align = 'left'; notes.push({field: 'halign', reason: '「標準」の横位置のインデントは、左揃えのインデントにした'}); }
  if (+(a.textRotation || 0)) notes.push({field: null, reason: '文字の回転・縦書きは移せない'});
  if (a.shrinkToFit === '1' || a.shrinkToFit === 'true') notes.push({field: null, reason: '「縮小して全体を表示する」は移せない'});
  const code = styles.formats[xf.numFmtId] ?? 'General', mapped = mapFormat(code);
  st.numFmt = mapped.fmt;
  const result = {st, notes, format: {code, ...mapped}, size: font.size};
  cache.set(index, result);
  return result;
}

// ---- Cells and sheets -------------------------------------------------------------------------------------------------

function sharedStrings(parts, path, book) {
  if (!path || !parts.has(path)) return [];
  return kids(parseXml(parts.get(path).toString('utf8')), 'si').map(si => stringItem(si, book));
}
/**
 * What each rich value a cell's vm points to (vm 1 is the first) is, as the file names its structure: _error for an error
 * with more about it, _localImage for a picture in a cell, and so on. The way leads from metadata.xml (the vm's block,
 * its metadata type and the block of that type) to richData (the rich value and its structure).
 */
function richValueKinds(parts, byType) {
  const read = type => { const p = byType(type); return p && parts.has(p) ? parseXml(parts.get(p).toString('utf8')) : null; };
  const meta = read('sheetMetadata');
  if (!meta) return [];
  const values = kids(read('rdRichValue'), 'rv'), structures = kids(read('rdRichValueStructure'), 's');
  const typeNames = kids(kid(meta, 'metadataTypes'), 'metadataType').map(t => t.attrs.name);
  const future = Object.fromEntries(kids(meta, 'futureMetadata').map(f => [f.attrs.name, kids(f, 'bk')]));
  const find = (el, name) => { for (const k of kids(el)) { if (local(k.name) === name) return k; const d = find(k, name); if (d) return d; } return null; };
  return kids(kid(meta, 'valueMetadata'), 'bk').map(bk => {
    const rc = kid(bk, 'rc');
    if (!rc || typeNames[+rc.attrs.t - 1] !== 'XLRICHVALUE') return null;
    const rvb = find((future.XLRICHVALUE || [])[+rc.attrs.v], 'rvb'), rv = rvb && values[+rvb.attrs.i];
    return rv ? structures[+rv.attrs.s]?.attrs.t ?? null : null;
  });
}
// The text of a <t> as Excel reads it: without the spaces, tabs and line ends around it, unless xml:space="preserve".
const tText = t => { const s = textOf(t); return t?.attrs['xml:space'] === 'preserve' ? s : s.replace(/^[ \t\n]+|[ \t\n]+$/g, ''); };
/** The font a run's <rPr> gives its characters; what it leaves out (name, size, colour) is the cell's. */
function runFont(rPr, book) {
  const flag = name => { const e = kid(rPr, name); return !!e && e.attrs.val !== '0' && e.attrs.val !== 'false'; }, u = kid(rPr, 'u'), name = kid(rPr, 'rFont')?.attrs.val;
  const font = {bold: flag('b'), italic: flag('i'), strike: flag('strike'), underline: !!u && u.attrs.val !== 'none'};
  if (name) font.font = C.FONT_ALIAS[name] || name;
  if (kid(rPr, 'sz')) font.size = +kid(rPr, 'sz').attrs.val;
  if (kid(rPr, 'color')) font.color = colorOf(kid(rPr, 'color'), book, '#000000');
  return font;
}
/**
 * The text of <si>/<is>: its <t>, or the <t> of its runs; phonetic readings (<rPh>) are not part of the text. Runs that
 * all have one format (one run is enough) show the text in it: font. Runs in different formats make it rich.
 */
function stringItem(si, book) {
  const runs = kids(si, 'r');
  const text = runs.length ? runs.map(r => tText(kid(r, 't'))).join('') : tText(kid(si, 't'));
  const formats = runs.map(r => kid(r, 'rPr') ? JSON.stringify(runFont(kid(r, 'rPr'), book)) : null);
  const uniform = formats.length > 0 && formats[0] !== null && formats.every(f => f === formats[0]);
  return {text: unescapeX(text), rich: !uniform && formats.some(f => f !== null), ...(uniform ? {font: JSON.parse(formats[0])} : {})};
}

/**
 * A formula of the file as Excel shows it. Excel saves the functions it added in 2010 and later with _xlfn. before their
 * names (_xlfn.CONCAT(, _xlfn.TEXTJOIN(), a few with _xlfn._xlws. (_xlfn._xlws.SORT(); the page names them as Excel shows
 * them, so that core.js computes the ones it knows. Strings are left alone.
 */
const shownFormula = text => text.replace(/"(?:[^"]|"")*"|(?<![A-Za-z0-9_.])_xlfn\.(?:_xlws\.)?/gi, t => t[0] === '"' ? t : '');

/** Whether the page computes this function: core.js answers #NAME? only for a function it does not know. */
const knownFunctions = new Map();
function pageKnows(name) {
  if (!knownFunctions.has(name)) {
    let known = true;
    try { C.evalFormula('=' + name + '()', () => 0); } catch (e) { known = e.message !== '#NAME?'; }
    knownFunctions.set(name, known);
  }
  return knownFunctions.get(name);
}
/** {ok, maxRow, maxCol, functions} for a formula (with "="): ok when the page can read it and knows every function. */
function formulaSupport(f, sheet) {
  let ast;
  try { ast = C.evalFormula(f, null, true, {sheet}); } catch { return {ok: false, why: 'HTMLの数式として読めない（別のシートの参照・名前付きの範囲など）'}; }
  const unknown = new Set();
  let maxRow = -1, maxCol = -1;
  const walk = n => {
    if (!n || typeof n !== 'object') return;
    if (n.op === 'call') { if (!pageKnows(n.name)) unknown.add(n.name); n.args.forEach(walk); }
    else if (n.op === 'ref') for (const a of [n.a, n.b].filter(Boolean)) { const [r, c] = C.coord(a); maxRow = Math.max(maxRow, r); maxCol = Math.max(maxCol, c); }
    else for (const key of ['x', 'l', 'r']) walk(n[key]);
  };
  walk(ast);
  if (unknown.size) return {ok: false, why: `HTMLで計算できない関数（${[...unknown].join('、')}）を使っている`};
  if (maxRow >= LIMIT.rows || maxCol >= LIMIT.cols) return {ok: false, why: 'HTMLの上限（500行・100列）の外を参照している'};
  return {ok: true, maxRow, maxCol};
}

function cellValue(c, book) {
  const t = c.attrs.t || 'n', v = kid(c, 'v'), raw = v ? textOf(v) : null;
  const text = s => ({t: 's', v: s.text, rich: s.rich, ...(s.font ? {font: s.font} : {})});
  if (t === 's') { const s = book.strings[+raw]; return s ? text(s) : null; }
  if (t === 'inlineStr') return text(stringItem(kid(c, 'is') || {children: []}, book));
  if (raw === null) return null;
  if (t === 'str') return {t: 's', v: unescapeX(raw)};
  if (t === 'b') return {t: 'b', v: raw === '1' || raw === 'true'};
  if (t === 'e') return {t: 'e', v: raw};
  if (t === 'd') { const d = Date.parse(raw.length <= 10 ? raw + 'T00:00:00Z' : raw.replace(/Z?$/, 'Z')); return Number.isFinite(d) ? {t: 'n', v: d / 86400000 + 25569} : null; }
  const n = Number(raw);
  return Number.isFinite(n) ? {t: 'n', v: n} : null;
}

const colLetters = c => C.addr(0, c).replace(/\d+$/, '');
const ranges = list => { const shown = list.slice(0, 8).join('、'); return list.length > 8 ? `${shown} ほか${list.length - 8}セル` : shown; };

/** Reads one worksheet into the page's sheet. report collects warnings and notes. */
function readSheet(parts, book, info, index, report) {
  const xml = parseXml(parts.get(info.path).toString('utf8')), rels = relationships(parts, info.path);
  const name = info.name, notes = {cells: {}, sheet: []}, say = (key, text) => report.add(name, key, text);
  const noteCell = (a, fields, reason) => { (notes.cells[a] ||= []).push({fields, reason}); };
  const cells = new Map(); // addr -> {r, c, value, formula, xf}
  const shared = new Map(), inCell = [];
  let nextRow = 0;
  for (const row of kids(kid(xml, 'sheetData'), 'row')) {
    const r = row.attrs.r ? +row.attrs.r - 1 : nextRow;
    nextRow = r + 1;
    let nextCol = 0;
    for (const c of kids(row, 'c')) {
      const [rr, cc] = c.attrs.r ? C.coord(c.attrs.r) : [r, nextCol];
      nextCol = cc + 1;
      const f = kid(c, 'f');
      let formula = null, formulaKind = null;
      if (f) {
        formulaKind = f.attrs.t || 'normal';
        if (formulaKind === 'shared') {
          const text = shownFormula(textOf(f));
          if (text) { shared.set(f.attrs.si, {text, r: rr, c: cc}); formula = text; }
          else { const master = shared.get(f.attrs.si); if (master) formula = C.shiftFormula('=' + master.text, rr - master.r, cc - master.c).slice(1); }
        } else formula = shownFormula(textOf(f)) || null;
      }
      // A picture in a cell or a data type (a rich value, vm) is saved with an error value that Excel does not show. An
      // error that Excel saved with more about it (a rich value _error, as for #VALUE! of VLOOKUP(5,A1:C8,0,FALSE)) is
      // shown as the error it is.
      const richValue = c.attrs.vm !== undefined && book.richKinds[+c.attrs.vm - 1] !== '_error';
      if (richValue) inCell.push(C.addr(rr, cc));
      cells.set(C.addr(rr, cc), {r: rr, c: cc, value: richValue ? null : cellValue(c, book), formula, formulaKind, ref: f?.attrs.ref, xf: +(c.attrs.s || 0)});
    }
  }
  for (const a of inCell) noteCell(a, ['value2', 'text'], 'セルの中の画像やデータ型');
  if (inCell.length) say('vm', `セルの中の画像やデータ型（${ranges(inCell)}）は移せない`);
  const rowInfo = new Map();
  for (const row of kids(kid(xml, 'sheetData'), 'row')) if (row.attrs.r) rowInfo.set(+row.attrs.r - 1, row.attrs);
  const colDefs = kids(kid(xml, 'cols'), 'col'), colDef = c => colDefs.find(d => +d.attrs.min <= c + 1 && c + 1 <= +d.attrs.max);
  // A cell without a <c> has its row's format when the row has one, else its column's (Excel's whole-row and
  // whole-column formats), else the Normal style.
  const rowXf = r => { const a = rowInfo.get(r); return a && (a.customFormat === '1' || a.customFormat === 'true') ? +(a.s || 0) : null; };
  const colXf = c => { const d = colDef(c); return d && d.attrs.style !== undefined ? +d.attrs.style : null; };
  const xfAt = (r, c) => cells.get(C.addr(r, c))?.xf ?? rowXf(r) ?? colXf(c) ?? 0;
  const merges = kids(kid(xml, 'mergeCells'), 'mergeCell').map(m => C.range(m.attrs.ref));
  const links = new Map(), otherLinks = [];
  for (const h of kids(kid(xml, 'hyperlinks'), 'hyperlink')) {
    const q = C.range(h.attrs.ref), target = rels[h.attrs['r:id']]?.target, a = C.addr(q.r1, q.c1);
    if (target && /^(https?:\/\/|mailto:)/i.test(target)) links.set(a, target);
    else { otherLinks.push(`${a}（${target || '#' + (h.attrs.location || '')}）`); noteCell(a, ['hyperlink', 'color', 'underline'], 'http(s)・mailto 以外のリンク'); }
  }
  if (otherLinks.length) say('link', `次のリンクは、http(s) や mailto のリンクでないので移せない: ${ranges(otherLinks)}`);

  // Formulas: kept when the page can compute them, otherwise the value Excel saved.
  let refRow = -1, refCol = -1;
  const valueOnly = [], valueOnlyNote = a => noteCell(a, ['hasFormula', 'formula'], 'HTMLで計算できない数式は値にした');
  for (const [a, cell] of cells) {
    // A data table (what-if analysis) has its <f>, without text, in its first cell only; Excel computes the whole range.
    if (cell.formulaKind === 'dataTable') {
      valueOnly.push(`${a}（データテーブル ${cell.ref || a}）`);
      C.each(C.range(cell.ref || a), (r, c) => valueOnlyNote(C.addr(r, c)));
      cell.formula = null;
      continue;
    }
    if (!cell.formula) continue;
    const support = cell.formulaKind === 'array' ? {ok: false, why: '配列数式'} : formulaSupport('=' + cell.formula, name);
    if (support.ok) { refRow = Math.max(refRow, support.maxRow); refCol = Math.max(refCol, support.maxCol); continue; }
    valueOnly.push(`${a}（=${cell.formula}：${support.why}）`);
    valueOnlyNote(a);
    cell.formula = null;
  }
  if (valueOnly.length) say('formula', `次の数式は、HTMLで計算できないので、Excelが保存していた値にした: ${ranges(valueOnly)}`);

  // The area: what has content decides the limit; cells that only carry a format may be cut at the limit.
  let lastRow = -1, lastCol = -1, styledRow = -1, styledCol = -1;
  const drawings = readDrawings(parts, book, rels, xml, name, report, notes);
  for (const [, cell] of cells) {
    const content = cell.formula || cell.value && !(cell.value.t === 's' && cell.value.v === '');
    if (content) { lastRow = Math.max(lastRow, cell.r); lastCol = Math.max(lastCol, cell.c); }
    else if (cell.xf) { styledRow = Math.max(styledRow, cell.r); styledCol = Math.max(styledCol, cell.c); }
  }
  for (const m of merges) { lastRow = Math.max(lastRow, m.r2); lastCol = Math.max(lastCol, m.c2); }
  for (const {at} of drawings) { lastRow = Math.max(lastRow, at.r); lastCol = Math.max(lastCol, at.c); }
  for (const a of links.keys()) { const [r, c] = C.coord(a); lastRow = Math.max(lastRow, r); lastCol = Math.max(lastCol, c); }
  if (lastRow >= LIMIT.rows || lastCol >= LIMIT.cols) return {tooLarge: {name, rows: lastRow + 1, cols: lastCol + 1}};
  const rows = Math.min(LIMIT.rows, Math.max(30, lastRow + 21, styledRow + 1, refRow + 1));
  const cols = Math.min(LIMIT.cols, Math.max(10, lastCol + 4, styledCol + 1, refCol + 1));
  if (styledRow >= rows || styledCol >= cols) say('cut', `書式だけのセルのうち、HTMLの上限（500行・100列）の外にあるものは読み込まなかった`);

  // The height of a row that fits the Normal font (for a font of unknown height, the file's default height).
  const sheetFormat = kid(xml, 'sheetFormatPr')?.attrs || {};
  const fitted = book.normalRow.pt ?? (+sheetFormat.defaultRowHeight || EXCEL_ROW_PT);

  // Cells. A merged cell takes its format from its top-left cell, and its outline from the cells on each edge.
  const out = {}, base = {...C.DEFAULT, ...book.defaultStyle};
  const mergeOf = (r, c) => merges.find(m => C.within(r, c, m));
  const hiddenBy = (r, c) => { const m = mergeOf(r, c); return m && (r !== m.r1 || c !== m.c1); };
  const edge = (r, c, key) => styleOf(book.styles, xfAt(r, c)).st[key];
  const formatNotes = new Map(), hiddenValues = [];
  // Per row, for the rows Excel fits to their text: the height of the tallest text, and whether it is approximate.
  const rowFit = new Map(), roughRows = new Set();
  const FONT_FIELDS = ['font', 'size', 'bold', 'italic', 'underline', 'strike', 'color'];
  /** Puts the cell at (r, c), with the cell format xfIndex, into out; cell is its <c> as read (none for an empty cell). */
  const put = (a, r, c, xfIndex, cell) => {
    const {st: full, notes: styleNotes, format, size} = styleOf(book.styles, xfIndex);
    const st = {...full}, merge = mergeOf(r, c);
    if (merge) {
      st.borderRight = edge(merge.r1, merge.c2, 'borderRight');
      st.borderBottom = edge(merge.r2, merge.c1, 'borderBottom');
    }
    for (const n of styleNotes) {
      if (n.field) noteCell(a, [n.field], n.reason);
      // In Excel a border is also the neighbour's opposite side (the top of a cell is the bottom of the cell above).
      const side = NEIGHBOUR_SIDE[n.field];
      if (side && r + side[0] >= 0 && c + side[1] >= 0) noteCell(C.addr(r + side[0], c + side[1]), [side[2]], n.reason);
      say('style:' + n.reason, n.reason + '（' + a + ' など）');
    }
    let value = cell?.value;
    const formula = cell?.formula;
    if (book.date1904 && value?.t === 'n' && /d/.test(st.numFmt.replace(/"[^"]*"/g, ''))) value = {...value, v: value.v + 1462}; // a date (not a time alone)
    // A format shows numbers, and only a format with an @ shows text, otherwise than written.
    const shown = formula || value && !(value.t === 's' && value.v === '');
    if (!format.exact && shown && (value?.t === 'n' || formula || format.code.includes('@'))) {
      noteCell(a, ['numfmt', 'text'], `表示形式「${format.code}」は「${format.fmt}」にした`);
      const key = format.code + '→' + format.fmt;
      formatNotes.set(key, [...(formatNotes.get(key) || []), a]);
    } else if (shown && format.code !== (EXCEL_CODE[format.fmt] || format.fmt) && !(format.fmt === 'General' && format.exact)) {
      noteCell(a, ['numfmt'], `表示形式「${format.code}」は、同じ表示の「${format.fmt}」にした`); // shown alike, written otherwise
    }
    if (value?.rich) { noteCell(a, FONT_FIELDS, '文字ごとの書式'); say('rich', `文字ごとに違う書式（一部だけ太字など）は、セル全体の書式にした（${a} など）`); }
    // Runs in one format show the text in it; Excel then gives no single font for the cell (it reads as mixed).
    let fontSize = size;
    if (value?.font) {
      const {size: runSize, ...rest} = value.font;
      Object.assign(st, rest);
      if (runSize !== undefined) { st.size = Math.min(409, Math.max(1, runSize)); fontSize = runSize; }
      noteCell(a, FONT_FIELDS, '文字の書式（run）をセルの書式にした');
    }
    // A row without a height of its own fits its tallest text (merged cells over several rows do not count, as in Excel).
    // Known fonts of 11pt give the height Excel gives; other sizes and fonts, approximated formats and wrapped text make
    // the height approximate.
    if (shown && !(merge && merge.r2 > merge.r1)) {
      const known = ROW_PT_11[String(st.font).toLowerCase()];
      const perPt = known !== undefined ? known / 11 : st.font === book.normalRow.font ? fitted / book.normalRow.size : EXCEL_ROW_PT / 11;
      rowFit.set(r, Math.max(rowFit.get(r) ?? 0, perPt * fontSize));
      if (known === undefined || fontSize !== 11 || styleNotes.length || value?.rich || st.wrap) roughRows.add(r);
    }
    const entry = {};
    if (formula) { entry.t = 'f'; entry.f = '=' + formula; }
    else if (!value || value.t === 's' && value.v === '') { entry.t = 's'; entry.v = ''; }
    else if (value.t === 'e') { entry.t = 's'; entry.v = value.v; noteCell(a, ['value2'], 'エラーの値は、その文字にした'); say('error', `エラーの値（#N/A など）は、その文字の文字列にした（${a} など）`); }
    else { entry.t = value.t; entry.v = value.v; }
    if (links.has(a)) entry.link = links.get(a);
    // Excel's mark of a text typed with ' (quotePrefix) changes nothing in a cell formatted as text: its value is a text
    // either way, so the page keeps no mark there (verify_xlsx.py then finds the mark only in the file).
    if (entry.t === 's' && entry.v !== '' && st.numFmt === '@') noteCell(a, ['prefix'], '表示形式「文字列」のセルは、先頭の \' の印がなくても文字列のままなので、印は読み込まない');
    const diff = Object.fromEntries(Object.entries(st).filter(([k, v]) => base[k] !== v));
    if (Object.keys(diff).length) entry.s = diff;
    if (entry.t === 's' && entry.v === '' && !entry.s && !entry.link) return;
    out[a] = entry;
  };
  for (const [a, cell] of cells) {
    if (cell.r >= rows || cell.c >= cols) continue;
    if (hiddenBy(cell.r, cell.c)) { if (cell.formula || cell.value && cell.value.v !== '') hiddenValues.push(a); continue; }
    put(a, cell.r, cell.c, cell.xf, cell);
  }
  // Cells without a <c> in a formatted row or column take that format.
  const rowXfs = Array.from({length: rows}, (_, r) => rowXf(r)), colXfs = Array.from({length: cols}, (_, c) => colXf(c));
  if (rowXfs.some(x => x !== null) || colXfs.some(x => x !== null)) {
    for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) {
      const xfIndex = rowXfs[r] ?? colXfs[c], a = C.addr(r, c);
      if (xfIndex !== null && !cells.has(a) && !hiddenBy(r, c)) put(a, r, c, xfIndex, null);
    }
  }
  if (hiddenValues.length) say('hidden', `結合で隠れたセル（${ranges(hiddenValues)}）の値は、Excelでも表示されないので読み込まなかった`);
  // A merged cell is shown with the format of its top-left cell (and the outline of its edge cells): the own formats of
  // its other cells are not seen in Excel, and the page keeps none (a file may hold them, as when only A1 of A1:F1 was
  // formatted, while Excel formats the whole merged cell when it is formatted by hand).
  const HIDDEN_FORMAT = ['numfmt', ...FONT_FIELDS, 'fill', 'halign', 'valign', 'wrap', 'indent'];
  for (const m of merges) C.each(m, (r, c) => { if (r < rows && c < cols && (r !== m.r1 || c !== m.c1)) noteCell(C.addr(r, c), HIDDEN_FORMAT, '結合セルの左上以外のセルの書式は、Excelでも表示に使われないので読み込まない'); });
  for (const [key, list] of formatNotes) { const [code, fmt] = key.split('→'); say('format:' + key, `表示形式「${code}」はHTMLにないので「${fmt}」にした: ${ranges(list)}`); }

  // Sizes: px from Excel's column width (characters of the Normal font's widest digit) and row height (pt).
  // A column without a width of its own is Excel's default: baseColWidth digits and the padding, rounded up to a
  // multiple of 8 screen pixels (72px for Yu Gothic 11pt at 96dpi; 88 pixels at 120dpi, which is 70.4px there).
  const digit = book.digitPx;
  const defaultWidth = sheetFormat.defaultColWidth ? +sheetFormat.defaultColWidth * digit
    : Math.ceil(((+(sheetFormat.baseColWidth || 8)) * digit + 2 * Math.ceil(digit / 4) + 1) / 8) * 8;
  const colWidths = [], hiddenCols = [], clampCols = [], defaultCols = [];
  for (let c = 0; c < cols; c++) {
    const def = colDef(c);
    if (!def || def.attrs.width === undefined) defaultCols.push(colLetters(c));
    let px = def && def.attrs.width !== undefined ? +def.attrs.width * digit : defaultWidth;
    if (def && (def.attrs.hidden === '1' || def.attrs.hidden === 'true' || +def.attrs.width === 0)) { hiddenCols.push(colLetters(c)); px = defaultWidth; }
    const clamped = Math.min(C.SIZE_LIMITS.colWidth[1], Math.max(C.SIZE_LIMITS.colWidth[0], Math.round(px)));
    if (clamped !== Math.round(px) && !hiddenCols.includes(colLetters(c))) clampCols.push(colLetters(c));
    colWidths.push(clamped);
  }
  // A row without a height of its own (desktop Excel 16.0, measured): the sheet's default height when it is marked as set
  // (customHeight); otherwise Excel fits the row to the Normal font, whatever height the file gives, and in a sheet
  // without a default height an empty row is Excel's own height.
  const setHeight = (sheetFormat.customHeight === '1' || sheetFormat.customHeight === 'true') && sheetFormat.defaultRowHeight ? +sheetFormat.defaultRowHeight : null;
  const filled = new Set([...cells.values()].map(cell => cell.r));
  const defaultPt = r => setHeight ?? (filled.has(r) || kid(xml, 'sheetFormatPr') ? fitted : EXCEL_ROW_PT);
  if (setHeight === null && !book.normalRow.exact) notes.sheet.push({item: 'rowHeightAll', reason: '標準のフォントに合う行の高さは近い値'});
  const rowHeights = [], hiddenRows = [], clampRows = [], fitRows = [];
  for (let r = 0; r < rows; r++) {
    const attrs = rowInfo.get(r) || {}, hidden = attrs.hidden === '1' || attrs.hidden === 'true' || attrs.ht !== undefined && +attrs.ht === 0;
    const fit = setHeight === null && attrs.ht === undefined && rowFit.has(r); // Excel fits the row to its text
    let px = (attrs.ht !== undefined ? +attrs.ht : fit ? rowFit.get(r) : defaultPt(r)) / 0.75;
    if (fit && roughRows.has(r) && !hidden) fitRows.push(r + 1);
    if (hidden) { hiddenRows.push(r + 1); px = defaultPt(r) / 0.75; }
    const height = Math.min(C.SIZE_LIMITS.rowHeight[1], Math.max(C.SIZE_LIMITS.rowHeight[0], Math.round(px)));
    if (height !== Math.round(px) && !hidden) clampRows.push(r + 1);
    rowHeights.push(height);
  }
  if (hiddenCols.length) { say('hiddenCols', `非表示の列（${hiddenCols.join('、')}）は、HTMLで隠せないので表示した`); notes.sheet.push({item: 'colWidth', cols: hiddenCols, reason: '非表示の列'}); }
  if (defaultCols.length) notes.sheet.push({item: 'colWidth', cols: defaultCols, reason: 'Excelの既定の列幅は、表示の倍率で少し変わる（96dpiで72px、120dpiで70.4px相当）'});
  if (clampCols.length) { say('clampCols', `列（${clampCols.join('、')}）の幅は、HTMLの範囲（24〜2044px）に収めた`); notes.sheet.push({item: 'colWidth', cols: clampCols, reason: '幅の範囲'}); }
  if (hiddenRows.length) { say('hiddenRows', `非表示の行（${ranges(hiddenRows.map(String))} 行目）は、HTMLで隠せないので表示した`); notes.sheet.push({item: 'rowHeight', rows: hiddenRows, reason: '非表示の行'}); }
  if (clampRows.length) { say('clampRows', `行（${ranges(clampRows.map(String))} 行目）の高さは、HTMLの範囲（16〜546px）に収めた`); notes.sheet.push({item: 'rowHeight', rows: clampRows, reason: '高さの範囲'}); }
  if (fitRows.length) notes.sheet.push({item: 'rowHeight', rows: fitRows, reason: 'Excelが中の文字に合わせて決める高さは、近い値'});

  // View: frozen panes, gridlines, zoom, selection.
  const view = kid(kid(xml, 'sheetViews'), 'sheetView'), pane = kid(view, 'pane'), out2 = {zoom: +(view?.attrs.zoomScale || 100)};
  let freeze;
  // Frozen panes: xSplit / ySplit count the frozen columns and rows; panes frozen while scrolled start at the sheet view's
  // topLeftCell (freeze.topRow / leftCol, the rows above and columns left of it not seen while frozen, as in Excel).
  // A merged cell across the line is kept, as Excel keeps it.
  if (pane && /^frozen/.test(pane.attrs.state || '')) {
    let at = [0, 0];
    try { if (view.attrs.topLeftCell) at = C.coord(view.attrs.topLeftCell); } catch (e) { at = [0, 0]; }
    const ySplit = Math.round(+(pane.attrs.ySplit || 0)), xSplit = Math.round(+(pane.attrs.xSplit || 0));
    const top = ySplit > 0 ? Math.min(at[0], rows - 1) : 0, left = xSplit > 0 ? Math.min(at[1], cols - 1) : 0;
    freeze = {rows: ySplit > 0 ? Math.min(rows, top + ySplit) : 0, cols: xSplit > 0 ? Math.min(cols, left + xSplit) : 0};
    if (top && top < freeze.rows) freeze.topRow = top;
    if (left && left < freeze.cols) freeze.leftCol = left;
  } else if (pane) { say('split', 'ウィンドウの分割は移せない'); }
  const selection = kid(view, 'selection');
  if (selection?.attrs.activeCell) {
    const [r, c] = C.coord(selection.attrs.activeCell);
    if (r < rows && c < cols) out2.active = [r, c];
    const first = (selection.attrs.sqref || '').split(' ')[0];
    if (first) { const q = C.range(first); if (q.r2 < rows && q.c2 < cols) out2.selection = q; }
  }
  for (const [tag, label] of [['conditionalFormatting', '条件付き書式'], ['dataValidations', '入力規則'], ['autoFilter', 'フィルター'], ['tableParts', 'テーブル'],
    ['sheetProtection', 'シートの保護'], ['legacyDrawing', 'コメント（メモ）'], ['rowBreaks', '改ページ'], ['colBreaks', '改ページ'], ['controls', 'フォームのコントロール']]) {
    if (kid(xml, tag)) say('drop:' + label, `${label}は移せない`);
  }
  // What Excel 2010 and later keep in the sheet's extensions.
  const EXT = {sparklineGroups: 'スパークライン', conditionalFormattings: '条件付き書式', dataValidations: '入力規則', slicerList: 'スライサー', timelineRefs: 'タイムライン'};
  for (const ext of kids(kid(xml, 'extLst'), 'ext')) for (const el of kids(ext)) { const label = EXT[local(el.name)]; if (label) say('drop:' + label, `${label}は移せない`); }
  if (Object.values(rels).some(r => /comments|threadedComment/.test(r.type))) say('drop:コメント（メモ）', 'コメント（メモ）は移せない');
  if (Object.values(rels).some(r => r.type === 'pivotTable')) say('drop:ピボットテーブル', 'ピボットテーブルは移せない（表示されていた値だけを移した）');
  if (info.hidden) say('hidden-sheet', 'Excelでは非表示のシートだが、HTMLでは表示した');

  const sheet = {id: 's' + (index + 1), name, rows, cols, colWidths, rowHeights, merges: merges.filter(m => m.r2 < rows && m.c2 < cols), cells: out};
  if (freeze && (freeze.rows || freeze.cols)) sheet.freeze = freeze;
  if (view?.attrs.showGridLines === '0' || view?.attrs.showGridLines === 'false') sheet.gridlines = false;
  // The drawing objects at the top are anchored to their cells (those past the sheet as read are left out), with their
  // places in the cells as Excel anchors them. A text link to a cell past the sheet shows the text Excel kept; a
  // connection to an object left out is dropped.
  const keep = p => {
    if (C.drawingKind(p) === 'group') { p.group.forEach(keep); return; }
    if (C.drawingKind(p) !== 'shape') return;
    const {linkedText} = p;
    delete p.linkedText;
    if (p.textLink && C.cellRefProblem({rows, cols}, p.textLink)) { delete p.textLink; if (linkedText) p.text = linkedText; }
  };
  const placed = [];
  for (const {item, at} of drawings) {
    if (at.r >= rows || at.c >= cols) continue;
    keep(item);
    let left = at.x + at.dx, top = at.y + at.dy;
    for (let c = 0; c < at.c; c++) left += C.width(sheet, c);
    for (let r = 0; r < at.r; r++) top += C.height(sheet, r);
    const z = C.drawingSize(item), b = C.boundBox(item, left, top, z.w, z.h);
    left -= Math.min(0, b.l); top -= Math.min(0, b.t);
    let c = 0, r = 0;
    while (c < cols - 1 && left >= C.width(sheet, c)) left -= C.width(sheet, c++);
    while (r < rows - 1 && top >= C.height(sheet, r)) top -= C.height(sheet, r++);
    const whole = v => v < 0 ? Math.ceil(v) : Math.round(Math.min(20000, v)); // below 0 rounds toward the sheet
    Object.assign(item, {r, c, x: whole(left), y: whole(top)});
    placed.push(item);
  }
  C.setDrawings(sheet, placed);
  {let n = 0; C.eachDrawing(sheet, p => { n++; if (p.name === C.defaultDrawingName(p, n) || p.name !== undefined && !(p.name.trim() && p.name.length <= 255)) delete p.name; });}
  C.unlinkMissing(sheet);
  return {sheet, notes, view: out2, tabSelected: view?.attrs.tabSelected === '1'};
}

/** The pictures and the shapes of a sheet's drawing: {pictures, shapes}. */
/**
 * The drawing objects of a sheet's drawing part, in their order (from the back): pictures, shapes and groups, each
 * from an anchor. A group's objects are read with their places in its box, its scale (ext / chExt) made part of them;
 * a connector's connections (stCxn, endCxn) name objects by their ids in the drawing, which become the page's ids.
 * Returns [{item, at}]: the object, and its anchor: the cell (r, c), the offset (x, y) in px, and the move (dx, dy)
 * from the anchor's corner to the object's box.
 */
function readDrawings(parts, book, rels, xml, sheetName, report, notes) {
  const drawing = kid(xml, 'drawing'), out = [];
  if (!drawing) return out;
  const target = rels[drawing.attrs['r:id']]?.target;
  if (!target || !parts.has(target)) return out;
  const dxml = parseXml(parts.get(target).toString('utf8'));
  const ctx = {parts, book, drels: relationships(parts, target), sheetName, report, notes, skipped: {format: 0, small: 0, large: 0}, svgFallback: {count: 0, reason: ''},
    other: 0, ids: new Map(), count: {shape: 0, pic: 0, group: 0}, links: []};
  for (const item of kids(dxml)) {
    // A drawing written for several versions of Office is wrapped in mc:AlternateContent; the first choice is the one shown.
    const anchor = local(item.name) === 'AlternateContent' ? kids(kid(item, 'Choice') || kid(item, 'Fallback'))[0] : item;
    if (!anchor || !/Anchor$/.test(local(anchor.name))) continue;
    const el = kids(anchor).find(e => ['pic', 'sp', 'cxnSp', 'grpSp'].includes(local(e.name)));
    if (!el) { ctx.other++; continue; }
    const obj = readObject(el, ctx, kid(anchor, 'ext'), true);
    if (!obj) continue;
    const from = kid(anchor, 'from'), num = (e, n) => +textOf(kid(e, n)) || 0;
    let r = 0, c = 0, x = 0, y = 0;
    if (from) { c = num(from, 'col'); r = num(from, 'row'); x = num(from, 'colOff') / EMU_PER_PX; y = num(from, 'rowOff') / EMU_PER_PX; }
    else { const pos = kid(anchor, 'pos'); x = +(pos?.attrs.x || 0) / EMU_PER_PX; y = +(pos?.attrs.y || 0) / EMU_PER_PX; }
    // An object turned by about a quarter is anchored by the box it covers when turned (xlsx.cjs drawingXml); its own
    // box has the same centre.
    const {w, h} = obj.box, q = C.isQuarter(obj.item.rot);
    out.push({item: obj.item, at: {r, c, x, y, dx: (q ? (h - w) / 2 : 0) + obj.shift[0], dy: (q ? (w - h) / 2 : 0) + obj.shift[1]}});
  }
  for (const [p, key, id, site] of ctx.links) { const to = ctx.ids.get(id); if (to) p[key] = {id: to, site}; }
  const {skipped, svgFallback} = ctx;
  const lost = {format: n => `画像 ${n} 個は、HTMLで扱えない形式（EMF・BMPなど）なので移せなかった`, small: n => `幅か高さが4px未満の画像 ${n} 個は移せなかった`,
    large: n => `HTMLに入れられる大きさ（15MB）を超える画像 ${n} 個は移せなかった`};
  for (const [kind, n] of Object.entries(skipped)) if (n) report.add(sheetName, 'pictures-' + kind, lost[kind](n));
  if (svgFallback.count) report.add(sheetName, 'pictures-svg', `SVG の画像 ${svgFallback.count} 個は、HTMLで使えないもの（${svgFallback.reason}）を含むので、` +
    'Excelが一緒に保存していた代わりの画像（PNG）を移した。図の中身は同じだが、拡大すると粗くなる');
  if (skipped.format + skipped.small + skipped.large) notes.sheet.push({item: 'pictures', reason: '移せない画像'});
  if (ctx.other) report.add(sheetName, 'shapes', `グラフ・フリーフォーム・インクなど ${ctx.other} 個は移せない`);
  return out;
}
/** w, h (px), rot and flips of an xfrm; ext: the anchor's size, for an object without its own. */
function placeOf(xfrm, ext) {
  const size = kid(xfrm, 'ext') || ext, w = size ? +size.attrs.cx / EMU_PER_PX : 0, h = size ? +size.attrs.cy / EMU_PER_PX : 0;
  const out = {w: Math.round(Math.min(10000, Math.max(0, w)) * 100) / 100, h: Math.round(Math.min(10000, Math.max(0, h)) * 100) / 100};
  const rot = ((Math.round(+(xfrm?.attrs.rot || 0) / 600) / 100 % 360) + 360) % 360;
  if (rot) out.rot = rot;
  if (xfrm?.attrs.flipH === '1') out.flipH = true;
  if (xfrm?.attrs.flipV === '1') out.flipV = true;
  return out;
}
/**
 * One object of the drawing: {item, box: {w, h} of its box, shift: from its box's corner to its item's place (a group
 * whose objects do not fill its box)}, or null for what the page does not have (counted, told by readDrawings).
 */
function readObject(el, ctx, anchorExt, top = false) {
  const kind = local(el.name), nv = kids(el).find(e => /^nv/.test(local(e.name))), cNvPr = kid(nv, 'cNvPr');
  let obj = null;
  if (kind === 'grpSp') obj = readGroup(el, ctx);
  else if (kind === 'pic') obj = readPicture(el, ctx, anchorExt, top);
  else {
    const item = readShape(el, ctx.book, ctx.sheetName, ctx.report);
    if (item) {
      if (!kid(kid(el, 'spPr'), 'xfrm') && anchorExt) Object.assign(item, {w: +anchorExt.attrs.cx / EMU_PER_PX, h: +anchorExt.attrs.cy / EMU_PER_PX});
      // At the top, sizes are whole px, as the page gives them; in a group they keep their parts (its scale is made part of them).
      const box = {w: item.w, h: item.h};
      if (top) { item.w = Math.round(item.w); item.h = Math.round(item.h); }
      obj = {item: {id: 'shape-' + (++ctx.count.shape), ...item}, box, shift: [0, 0]};
      if (kind === 'cxnSp') for (const [tag, key] of [['stCxn', 'from'], ['endCxn', 'to']]) {
        const link = kid(kid(nv, 'cNvCxnSpPr'), tag);
        if (link) ctx.links.push([obj.item, key, link.attrs.id, +link.attrs.idx || 0]);
      }
    } else ctx.other++;
  }
  if (obj && cNvPr?.attrs.id) ctx.ids.set(cNvPr.attrs.id, obj.item.id);
  if (obj && cNvPr?.attrs.name) obj.item.name = cNvPr.attrs.name;
  return obj;
}
// A group: its objects with their places from its child coordinates (chOff), scaled by its size against them (ext /
// chExt). A group with fewer than two objects the page can have is taken apart.
function readGroup(el, ctx) {
  const xfrm = kid(kid(el, 'grpSpPr'), 'xfrm'), off = kid(xfrm, 'off'), ext = kid(xfrm, 'ext'), chOff = kid(xfrm, 'chOff') || off, chExt = kid(xfrm, 'chExt') || ext;
  const E = v => +(v || 0) / EMU_PER_PX, items = [], id = 'group-' + (++ctx.count.group);
  for (const child of kids(el)) {
    if (!['pic', 'sp', 'cxnSp', 'grpSp'].includes(local(child.name))) continue;
    const obj = readObject(child, ctx);
    if (!obj) continue;
    const at = kid(kid(child, local(child.name) === 'grpSp' ? 'grpSpPr' : 'spPr'), 'xfrm'), o = kid(at, 'off');
    obj.item.x = E(o?.attrs.x) - E(chOff?.attrs.x) + obj.shift[0];
    obj.item.y = E(o?.attrs.y) - E(chOff?.attrs.y) + obj.shift[1];
    items.push(obj.item);
  }
  if (!items.length) return null;
  const place = placeOf(xfrm), sx = E(chExt?.attrs.cx) ? E(ext?.attrs.cx) / E(chExt.attrs.cx) : 1, sy = E(chExt?.attrs.cy) ? E(ext?.attrs.cy) / E(chExt.attrs.cy) : 1;
  const g = {id, group: items};
  for (const c of items) { if (sx !== 1 || sy !== 1) C.scaleDrawing(c, sx, sy, 0, 0); else { c.x = Math.round(c.x * 100) / 100; c.y = Math.round(c.y * 100) / 100; } }
  if (items.length < 2) {
    // One object: it takes the group's place, turned and flipped as it is seen.
    const c = items[0], v = C.SHAPES.compose(place, c), z = C.drawingSize(c), [cx, cy] = C.SHAPES.mat.apply(C.SHAPES.mat.box(0, 0, place.w, place.h, place.rot || 0, !!place.flipH, !!place.flipV), c.x + z.w / 2, c.y + z.h / 2);
    for (const k of ['rot', 'flipH', 'flipV']) delete c[k];
    if (v.rot) c.rot = Math.round(v.rot * 100) / 100;
    if (v.flipH) c.flipH = true;
    if (v.flipV) c.flipV = true;
    delete c.x; delete c.y;
    return {item: c, box: {w: z.w, h: z.h}, shift: [cx - z.w / 2, cy - z.h / 2]};
  }
  for (const k of ['rot', 'flipH', 'flipV']) if (place[k]) g[k] = place[k];
  const u = C.drawingSize(g);
  return {item: g, box: {w: place.w, h: place.h}, shift: [u.l, u.t]};
}
// A picture: an SVG (Office 2016 and later) or a PNG, JPEG, GIF or WebP, with its turn and flips.
function readPicture(pic, ctx, anchorExt, top) {
  const {parts, book, drels, skipped, svgFallback} = ctx;
  const blip = kid(kid(pic, 'blipFill'), 'blip'), media = drels[blip?.attrs['r:embed']]?.target;
  const ext = (media || '').replace(/^.*\./, '').toLowerCase(), type = {png: 'png', jpg: 'jpeg', jpeg: 'jpeg', gif: 'gif', webp: 'webp'}[ext];
  // An SVG picture names a PNG in its blip, for programs that cannot show SVG, and the SVG in an extension of the blip.
  // The SVG is taken as its text when the page can show it (core.js svgInfo), else the PNG.
  const svgMedia = drels[kids(kid(blip, 'extLst'), 'ext').map(e => kid(e, 'svgBlip')).find(Boolean)?.attrs['r:embed']]?.target;
  let svg = null;
  if (svgMedia && parts.has(svgMedia)) {
    const textOfSvg = parts.get(svgMedia).toString('utf8').replace(/^﻿/, ''), problem = C.svgInfo(textOfSvg).problem;
    if (!problem) svg = textOfSvg;
    else if (media && parts.has(media) && type) { svgFallback.count++; svgFallback.reason ||= problem; }
  }
  if (!svg && (!media || !parts.has(media) || !type)) { skipped.format++; return null; }
  const spPr = kid(pic, 'spPr'), place = placeOf(kid(spPr, 'xfrm'), anchorExt);
  if (!(place.w >= 4 && place.h >= 4)) { skipped.small++; return null; }
  const source = svg === null ? media : svgMedia;
  let asset = book.mediaAssets.get(source);
  if (!asset) {
    const data = svg ?? 'data:image/' + type + ';base64,' + parts.get(media).toString('base64');
    if (data.length > 15e6) { skipped.large++; return null; }
    asset = 'img-' + (book.mediaAssets.size + 1);
    book.mediaAssets.set(source, asset);
    book.assets[asset] = data;
  }
  const crop = kid(kid(pic, 'blipFill'), 'srcRect');
  if (crop && Object.keys(crop.attrs).length) ctx.report.add(ctx.sheetName, 'crop', '画像の切り抜きは移せないので、元の画像全体を表示した');
  if (kid(spPr, 'effectLst')?.children?.length || kid(spPr, 'ln')) ctx.report.add(ctx.sheetName, 'picture-look', '画像の枠線と効果は移せない');
  const item = {id: 'pic-' + (++ctx.count.pic), asset, w: top ? Math.round(place.w) : place.w, h: top ? Math.round(place.h) : place.h};
  for (const k of ['rot', 'flipH', 'flipV']) if (place[k]) item[k] = place[k];
  return {item, box: {w: place.w, h: place.h}, shift: [0, 0]};
}

// 図形の効果: a shadow (as the nearest of Excel's presets, with what differs from it), a glow, soft edges, a reflection,
// from the shape's effectLst or else the theme's effect style its effectRef names. 3-D (面取り, 3-D 回転) is not read.
function readEffects(spPr, style, book, notes) {
  const ref = kid(style, 'effectRef'), idx = +(ref?.attrs.idx || 0);
  const list = kid(spPr, 'effectLst') || (!kid(spPr, 'effectDag') && idx > 0 ? kid(book.effectStyles?.[idx - 1], 'effectLst') : null), out = {};
  if (kid(spPr, 'scene3d') || kid(spPr, 'sp3d')?.children?.length || kid(book.effectStyles?.[idx - 1], 'sp3d')?.children?.length) notes.add('面取りと3-D 回転は移せない');
  if (!list) return out;
  const pt = v => Math.round(+(v || 0) / 12700 * 100) / 100, deg = v => (((+(v || 0) / 60000) % 360) + 360) % 360, placeholder = drawingColor(kids(ref)[0], book)?.slice(1);
  const color = el => { const c = kids(el).find(x => /Clr$/.test(local(x.name))), hex = drawingColor(c, book, placeholder), alpha = kid(c, 'alpha');
    return hex ? {color: hex.toLowerCase(), transparency: alpha ? Math.round((1 - +alpha.attrs.val / 100000) * 100) / 100 : 0} : null; };
  for (const e of kids(list)) {
    const k = local(e.name), a = e.attrs;
    if (k === 'outerShdw' || k === 'innerShdw') {
      const c = color(e) || {color: '#000000', transparency: 0}, inner = k === 'innerShdw', sx = +(a.sx ?? 100000) / 1000, sy = +(a.sy ?? 100000) / 1000, kx = +(a.kx || 0) / 60000;
      out.shadow = nearestShadow({inner, blur: pt(a.blurRad), distance: pt(a.dist), angle: deg(a.dir), sx, sy, kx, ...c}, notes);
    } else if (k === 'glow') { const c = color(e); if (c && +a.rad > 0) out.glow = {color: c.color, size: Math.min(150, Math.max(0.5, pt(a.rad))), transparency: c.transparency}; }
    else if (k === 'softEdge') { if (+a.rad > 0) out.softEdge = Math.min(100, Math.max(0.5, pt(a.rad))); }
    else if (k === 'reflection') out.reflection = {transparency: Math.round((1 - +(a.stA ?? 100000) / 100000) * 100) / 100, size: Math.min(100, Math.max(1, +(a.endPos ?? 100000) / 1000)), distance: Math.min(100, pt(a.dist)), blur: Math.min(100, pt(a.blurRad))};
    else notes.add('効果「' + k + '」は移せない');
  }
  return out;
}
// The preset of Excel's 影 gallery nearest a shadow read (kind, perspective or not, then direction), with the values
// that differ from the preset's.
function nearestShadow(v, notes) {
  const S = C.SHAPES, perspective = !v.inner && (Math.abs(v.sy - v.sx) > 1 || Math.abs(v.kx) > 0.01), turn = (a, b) => Math.min(Math.abs(a - b), 360 - Math.abs(a - b));
  let best = null, cost = Infinity;
  for (const name of Object.keys(S.SHADOWS)) {
    const p = S.shadowOf(name);
    if ((p.kind === 'inner') !== v.inner || /^perspective/.test(name) !== perspective) continue;
    const c = (p.distance && v.distance ? turn(p.angle, v.angle) / 45 : 0) + (!p.distance !== !v.distance ? 8 : 0) +
      (perspective ? (Math.sign(p.sy) !== Math.sign(v.sy) ? 4 : 0) + (Math.sign(p.kx) !== Math.sign(v.kx) ? 2 : 0) + turn(p.angle, v.angle) / 90 : 0);
    if (c < cost) { cost = c; best = name; }
  }
  const p = S.shadowOf(best), out = {preset: best}, near = (a, b) => Math.abs(a - b) < 0.011;
  if (v.color !== p.color) out.color = v.color;
  if (!near(v.transparency, p.transparency)) out.transparency = Math.min(1, Math.max(0, v.transparency));
  if (!perspective && !near(v.sx, p.sx)) out.size = Math.min(200, Math.max(1, v.sx));
  if (!near(v.blur, p.blur)) out.blur = Math.min(100, v.blur);
  if (v.distance && !near(v.angle, p.angle)) out.angle = Math.round(v.angle * 10) / 10 % 360;
  if (!near(v.distance, p.distance)) out.distance = Math.min(200, v.distance);
  if (perspective && (!near(v.sy, p.sy) || !near(v.kx, p.kx))) notes.add('透視投影の影は、近い形の影にした');
  return Object.keys(out).length > 1 ? out : best;
}

// Shapes. A colour of DrawingML: srgbClr, a theme colour (schemeClr), a system colour, with the changes written in it
// (lumMod and lumOff in HSL, as theme colours' lighter and darker shades are written; shade and tint in linear RGB, as
// Excel draws them: accent1 #4472C4 with shade 15% is the #172C51 of a new shape's line, measured).
const SCHEME = {lt1: 0, bg1: 0, dk1: 1, tx1: 1, lt2: 2, bg2: 2, dk2: 3, tx2: 3, accent1: 4, accent2: 5, accent3: 6, accent4: 7, accent5: 8, accent6: 9, hlink: 10, folHlink: 11};
const PRESET_COLOR = {black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', orange: 'FFA500'};
function drawingColor(el, book, placeholder) {
  if (!el) return null;
  const kind = local(el.name), a = el.attrs;
  let hex = kind === 'srgbClr' ? a.val : kind === 'schemeClr' ? (a.val === 'phClr' ? placeholder : book.theme[SCHEME[a.val]]) : kind === 'sysClr' ? SYSTEM_COLOR[a.val] || a.lastClr
    : kind === 'prstClr' ? PRESET_COLOR[a.val] : kind === 'scrgbClr' ? [a.r, a.g, a.b].map(v => Math.round(255 * Math.min(1, Math.max(0, +v / 100000)) ** (1 / 2.2)).toString(16).padStart(2, '0')).join('') : null;
  if (!hex || !/^[0-9A-Fa-f]{6}$/.test(hex)) return null;
  let [r, g, b] = [0, 2, 4].map(i => parseInt(hex.slice(i, i + 2), 16) / 255);
  const lin = v => v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4, srgb = v => v <= 0.0031308 ? v * 12.92 : 1.055 * v ** (1 / 2.4) - 0.055;
  for (const m of kids(el)) {
    const v = +m.attrs.val / 100000, name = local(m.name);
    if (name === 'shade') [r, g, b] = [r, g, b].map(x => srgb(lin(x) * v));
    else if (name === 'tint') [r, g, b] = [r, g, b].map(x => srgb(lin(x) * v + (1 - v)));
    else if (name === 'lumMod' || name === 'lumOff') {
      const max = Math.max(r, g, b), min = Math.min(r, g, b);
      let l = (max + min) / 2, s = max === min ? 0 : l > 0.5 ? (max - min) / (2 - max - min) : (max - min) / (max + min), h = 0;
      if (max !== min) h = max === r ? (g - b) / (max - min) + (g < b ? 6 : 0) : max === g ? (b - r) / (max - min) + 2 : (r - g) / (max - min) + 4;
      l = Math.min(1, Math.max(0, name === 'lumMod' ? l * v : l + v));
      const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q, hue = t => { t = (t % 6 + 6) % 6; return t < 1 ? p + (q - p) * t : t < 3 ? q : t < 4 ? p + (q - p) * (4 - t) : p; };
      [r, g, b] = s === 0 ? [l, l, l] : [hue(h + 2), hue(h), hue(h - 2)];
    }
  }
  return '#' + [r, g, b].map(x => Math.round(Math.min(1, Math.max(0, x)) * 255).toString(16).padStart(2, '0')).join('');
}
// The fill of spPr (or of the style's fillRef when spPr has none): 'none', a colour, or null when it is none of those.
function shapeFill(spPr, style, book, notes) {
  for (const el of kids(spPr)) {
    const kind = local(el.name);
    if (kind === 'noFill') return 'none';
    if (kind === 'solidFill') return drawingColor(kids(el)[0], book);
    if (kind === 'gradFill') { notes.add('グラデーションの塗りつぶしは、最初の色にした'); return drawingColor(kids(kid(kid(el, 'gsLst'), 'gs'))[0], book); }
    if (kind === 'pattFill') { notes.add('パターンの塗りつぶしは、前景の色にした'); return drawingColor(kids(kid(el, 'fgClr'))[0], book); }
    if (kind === 'blipFill' || kind === 'grpFill') { notes.add('図やグループの塗りつぶしは移せないので、塗りつぶしなしにした'); return 'none'; }
  }
  const ref = kid(style, 'fillRef');
  return !ref || +ref.attrs.idx === 0 ? 'none' : drawingColor(kids(ref)[0], book);
}
const SHAPE_ALIGN = {l: 'left', ctr: 'center', r: 'right', just: 'left', dist: 'center'}, SHAPE_ANCHOR = {t: 'top', ctr: 'middle', b: 'bottom', just: 'top', dist: 'middle'};
/** A shape of the drawing (<xdr:sp> or <xdr:cxnSp>) as a shape of the page (its place set by the caller), or null when it has no preset form. */
function readShape(sp, book, sheetName, report) {
  const S = C.SHAPES, spPr = kid(sp, 'spPr'), geom = kid(spPr, 'prstGeom'), type = geom?.attrs.prst;
  if (!S.has(type)) return null;
  const notes = {add: m => report.add(sheetName, 'shape:' + m, '図形の' + m)};
  const out = {shape: type, ...placeOf(kid(spPr, 'xfrm'))};
  // Only the values that differ from the shape's defaults are kept (Excel writes all of them once one is changed).
  const names = S.adjustNames(type), defaults = S.adjustValues(type, {}), adj = {};
  for (const gd of kids(kid(geom, 'avLst'), 'gd')) { const m = /^val\s+(-?\d+)$/.exec(gd.attrs.fmla || ''); if (m && names.includes(gd.attrs.name) && +m[1] !== defaults[gd.attrs.name]) adj[gd.attrs.name] = +m[1]; }
  if (Object.keys(adj).length) out.adj = adj;
  if (kid(kid(sp, 'nvSpPr'), 'cNvSpPr')?.attrs.txBox === '1') out.textbox = true;
  // The look: the shape's own fill, line and text, else what its style (the theme) gives.
  const style = kid(sp, 'style'), look = {};
  look.fill = shapeFill(spPr, style, book, notes);
  const ln = kid(spPr, 'ln'), lnRef = kid(style, 'lnRef'), lnIdx = +(lnRef?.attrs.idx || 0), lineFill = kids(ln).find(el => /Fill$/.test(local(el.name)));
  look.line = lineFill ? (local(lineFill.name) === 'noFill' ? 'none' : local(lineFill.name) === 'solidFill' ? drawingColor(kids(lineFill)[0], book) : drawingColor(kids(kid(kid(lineFill, 'gsLst'), 'gs'))[0], book))
    : lnIdx ? drawingColor(kids(lnRef)[0], book) : 'none';
  const width = ln?.attrs.w !== undefined ? +ln.attrs.w : lnIdx ? (book.lineWidths[lnIdx - 1] ?? 12700) : 12700;
  look.lineWidth = Math.min(100, Math.max(0.25, Math.round(width / 12700 * 100) / 100));
  Object.assign(look, readEffects(spPr, style, book, notes));
  const dash = kid(ln, 'prstDash')?.attrs.val;
  if (dash && C.SHAPES.DASHES[dash] !== undefined) look.lineDash = dash; else if (dash) notes.add('線の種類「' + dash + '」は移せないので、実線にした');
  for (const k of ['headEnd', 'tailEnd']) { const t = kid(ln, k)?.attrs.type; if (t && S.ENDS.includes(t)) look[k] = t; }
  // The text: its paragraphs, each the text of its runs and fields, in the font of the first run.
  const body = kid(sp, 'txBody');
  if (body && !S.isLine(type)) {
    const lines = kids(body, 'p').map(p => kids(p).map(el => ['r', 'fld'].includes(local(el.name)) ? textOf(kid(el, 't')) : local(el.name) === 'br' ? '\n' : '').join(''));
    while (lines.length && lines[lines.length - 1] === '') lines.pop();
    const text = lines.join('\n');
    if (text) out.text = text.slice(0, 32767);
    const firstP = kids(body, 'p')[0], run = kids(body, 'p').flatMap(p => kids(p).filter(el => ['r', 'fld'].includes(local(el.name))))[0];
    const rPr = kid(run, 'rPr') || kid(firstP, 'endParaRPr'), fontRef = kid(style, 'fontRef');
    const align = SHAPE_ALIGN[kid(firstP, 'pPr')?.attrs.algn], valign = SHAPE_ANCHOR[kid(body, 'bodyPr')?.attrs.anchor];
    if (align) look.align = align;
    look.valign = valign || 'top';
    if (rPr?.attrs.sz) look.size = Math.min(400, Math.max(1, +rPr.attrs.sz / 100));
    if (rPr?.attrs.b !== undefined) look.bold = rPr.attrs.b === '1' || rPr.attrs.b === 'true';
    if (rPr?.attrs.i !== undefined) look.italic = rPr.attrs.i === '1' || rPr.attrs.i === 'true';
    if (rPr?.attrs.u !== undefined) look.underline = rPr.attrs.u !== 'none';
    if (rPr?.attrs.strike !== undefined) look.strike = rPr.attrs.strike !== 'noStrike';
    const color = drawingColor(kids(kid(rPr, 'solidFill'))[0], book) || drawingColor(kids(fontRef)[0], book);
    if (color) look.color = color;
    const face = kid(rPr, 'ea')?.attrs.typeface || kid(rPr, 'latin')?.attrs.typeface;
    if (face && !face.startsWith('+')) look.font = C.FONT_ALIAS[face] || face;
    const link = /^(?:(?:'((?:[^']|'')+)'|([^!]+))!)?\$?([A-Z]{1,3})\$?(\d+)$/i.exec(sp.attrs.textlink || '');
    if (link) {
      const sheetOf = link[1] !== undefined ? link[1].replace(/''/g, "'") : link[2];
      // The text Excel kept is put back if the cell is outside the sheet as read (readSheet).
      if (sheetOf === undefined || sheetOf === sheetName) { out.textLink = (link[3] + link[4]).toUpperCase(); if (out.text) out.linkedText = out.text; delete out.text; }
      else notes.add('文字の、ほかのシートのセルへのリンクは移せないので、その時点の文字にした');
    }
  }
  // Only what differs from the look of a new shape of this kind is kept, as the page writes it.
  const base = S.look(out), s = {};
  for (const [k, v] of Object.entries(look)) if (v !== null && v !== undefined && !C.shapeStyleProblem(k, v) && v !== base[k]) s[k] = v;
  if (Object.keys(s).length) out.s = s;
  return out;
}

/** Collects warnings once per (sheet, key); sheet null for the whole book. */
class Report {
  constructor() { this.items = new Map(); }
  add(sheet, key, text) { const k = sheet + '\u0000' + key; if (!this.items.has(k)) this.items.set(k, sheet === null ? text : `シート「${sheet}」：${text}`); }
  get list() { return [...this.items.values()]; }
}

/** {workbook, warnings, notes} for the .xlsx file in buffer. name: the file's name, for the title and the id. */
function fromXlsx(buffer, {name = 'book.xlsx'} = {}) {
  const parts = unzip(buffer);
  const rootRels = relationships(parts, ''), mainPath = Object.values(rootRels).find(r => r.type === 'officeDocument')?.target;
  if (!mainPath || !parts.has(mainPath)) throw Error('xlsx の中にブックがありません。');
  const wbXml = parseXml(parts.get(mainPath).toString('utf8')), rels = relationships(parts, mainPath);
  const byType = type => Object.values(rels).find(r => r.type === type)?.target;
  // lineWidths: the widths (EMU) of the theme's three line styles, which a shape's lnRef idx 1 to 3 names (Office theme).
  const book = {palette: [...PALETTE], theme: [...OFFICE_THEME], lineWidths: [6350, 12700, 19050], assets: {}, mediaAssets: new Map(), date1904: ['1', 'true'].includes(kid(wbXml, 'workbookPr')?.attrs.date1904)};
  const themePath = byType('theme');
  if (themePath && parts.has(themePath)) {
    const elements = kid(parseXml(parts.get(themePath).toString('utf8')), 'themeElements'), scheme = kid(elements, 'clrScheme');
    const widths = kids(kid(kid(elements, 'fmtScheme'), 'lnStyleLst'), 'ln').map(l => +l.attrs.w);
    if (widths.length && widths.every(v => v >= 0)) book.lineWidths = widths;
    book.effectStyles = kids(kid(kid(elements, 'fmtScheme'), 'effectStyleLst'), 'effectStyle');
    const get = n => { const el = kids(kid(scheme, n))[0]; return el ? (local(el.name) === 'sysClr' ? SYSTEM_COLOR[el.attrs.val] || el.attrs.lastClr : el.attrs.val) : null; };
    const colors = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'].map(get);
    book.theme = colors.map((c, i) => c && /^[0-9A-Fa-f]{6}$/.test(c) ? c.toUpperCase() : OFFICE_THEME[i]);
  }
  const stylesPath = byType('styles');
  const stylesXml = stylesPath && parts.has(stylesPath) ? parseXml(parts.get(stylesPath).toString('utf8')) : {children: []};
  const indexed = kids(kid(kid(stylesXml, 'colors'), 'indexedColors'), 'rgbColor').map(c => (c.attrs.rgb || '').slice(-6).toUpperCase());
  if (indexed.length) book.palette = indexed;
  book.styles = readStyles(stylesXml, book);
  book.strings = sharedStrings(parts, byType('sharedStrings'), book);
  book.richKinds = richValueKinds(parts, byType);
  const normal = book.styles.normal.font;
  const digit11 = DIGIT_PX_11[String(normal.name).toLowerCase()];
  book.digitPx = Math.max(5, Math.round((digit11 ?? 8) * normal.size / 11));
  const row11 = ROW_PT_11[String(normal.name).toLowerCase()];
  book.normalRow = {pt: row11 === undefined ? null : row11 * normal.size / 11, exact: row11 !== undefined && normal.size === 11, font: normal.name, size: normal.size};
  book.defaultStyle = {font: normal.name, size: normal.size, valign: VERTICAL[book.styles.normal.vertical] || 'bottom'};

  // Only worksheets hold cells: chart sheets, dialog sheets and macro sheets are left out, and reported.
  const report = new Report();
  const allSheets = kids(kid(wbXml, 'sheets'), 'sheet').map((s, position) => ({position, name: s.attrs.name, rel: rels[s.attrs['r:id']], hidden: /hidden/i.test(s.attrs.state || '')}));
  const OTHER_SHEET = {chartsheet: 'グラフのシート', dialogsheet: 'ダイアログのシート', xlMacrosheet: 'マクロのシート', xlIntlMacrosheet: 'マクロのシート'};
  for (const s of allSheets) if (s.rel && s.rel.type !== 'worksheet') report.add(s.name, 'not-worksheet', `${OTHER_SHEET[s.rel.type] || 'ワークシートでないシート'}なので移せない`);
  const sheetInfos = allSheets.filter(s => s.rel?.type === 'worksheet' && parts.has(s.rel.target)).map(s => ({...s, path: s.rel.target}));
  if (!sheetInfos.length) throw Error('xlsx にワークシートがありません（グラフだけのシートは移せません）。');
  if (sheetInfos.length > LIMIT.sheets) throw Error(`シートが ${sheetInfos.length} 枚あり、HTMLの上限（30枚）を超えるので読み込めません。必要なシートを伝えてください。`);
  const results = sheetInfos.map((info, i) => readSheet(parts, book, info, i, report));
  const tooLarge = results.filter(r => r.tooLarge).map(r => r.tooLarge);
  if (tooLarge.length) throw Error('HTMLの上限（1シート500行・100列）を超えるので読み込めません: ' +
    tooLarge.map(t => `シート「${t.name}」は ${t.rows} 行・${t.cols} 列`).join('、') + '。読み込む範囲を指定し直してください。');
  // The sheet that was open: its position counts every sheet; one that was left out gives the next worksheet (or the last).
  const tab = +(kid(kid(wbXml, 'bookViews'), 'workbookView')?.attrs.activeTab || 0), next = sheetInfos.findIndex(s => s.position >= tab);
  const active = results[next < 0 ? results.length - 1 : next];
  // Each sheet keeps its own view, as in Excel: its zoom (in the page's 50–200%) and its selection.
  for (const r of results) {
    const zoom = Math.round(r.view.zoom || 100), clamped = Math.min(200, Math.max(50, zoom));
    if (clamped !== zoom) { report.add(r.sheet.name, 'zoom', `倍率 ${zoom}% は ${clamped}% にした（HTMLは50〜200%）`); r.notes.sheet.push({item: 'zoom', reason: 'HTMLの倍率は50〜200%'}); }
    const {id, name: sheetName, rows, cols, ...rest} = r.sheet; // the view after id, name, rows and cols, as the page's state writes it
    r.sheet = {id, name: sheetName, rows, cols, view: {zoom: clamped, ...(r.view.active ? {active: r.view.active} : {}), ...(r.view.selection ? {selection: r.view.selection} : {})}, ...rest};
  }
  const coreXml = parts.has('docProps/core.xml') ? parseXml(parts.get('docProps/core.xml').toString('utf8')) : null;
  const stem = path.basename(name).replace(/\.[^.]+$/, '');
  const slug = stem.normalize('NFKC').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '').slice(0, 40);
  const workbook = {
    schema: C.SCHEMA, id: ['xlsx', slug, crypto.createHash('sha256').update(buffer).digest('hex').slice(0, 8)].filter(Boolean).join('-'), revision: 'draft',
    title: textOf(kid(coreXml, 'title')).trim() || stem || 'Excel', activeSheet: active.sheet.id, defaultStyle: book.defaultStyle,
    sheets: results.map(r => r.sheet),
  };
  if (Object.keys(book.assets).length) workbook.assets = book.assets;
  // Formulas kept as formulas: does the page compute what Excel saved?
  const cache = new Map(), differ = [];
  for (const [i, sheet] of workbook.sheets.entries()) {
    const info = sheetInfos[i], xml = parseXml(parts.get(info.path).toString('utf8'));
    for (const row of kids(kid(xml, 'sheetData'), 'row')) for (const c of kids(row, 'c')) {
      const a = c.attrs.r, cell = a && sheet.cells[a];
      if (!cell || cell.t !== 'f') continue;
      const saved = cellValue(c, book);
      if (!saved) continue;
      const [r, col] = C.coord(a), got = C.calculate(workbook, sheet, r, col, new Set(), cache);
      // A circular reference is no fault of the page's computing; build.py tells of it as one (core.js cautions).
      if (cache.circular?.has(sheet.id + '!' + a)) continue;
      const same = saved.t === 'n' ? typeof got === 'number' && Math.abs(got - saved.v) <= 1e-9 * Math.max(1, Math.abs(saved.v)) : saved.t === 'e' ? got === saved.v : got === saved.v;
      if (!same) differ.push(`${sheet.name}!${a}（HTML ${JSON.stringify(got)}、Excel ${JSON.stringify(saved.v)}）`);
    }
  }
  if (differ.length) report.add(null, 'calc', `HTMLで計算した値が、Excelが保存していた値と違う数式がある: ${ranges(differ)}。HTMLの計算の仕組み（core.js）で直す候補になる`);
  C.validate(workbook);
  const notes = Object.fromEntries(results.map(r => [r.sheet.name, r.notes]));
  // Only Yu Gothic 11pt has the same digit width at every display scaling (8px at 96dpi, 10px at 120dpi).
  if (!['游ゴシック', 'yu gothic'].includes(String(normal.name).toLowerCase()) || normal.size !== 11)
    for (const n of Object.values(notes)) n.sheet.push({item: 'colWidthAll', reason: '標準のフォントが游ゴシック11ptでないので、列幅は近い値'});
  return {workbook, warnings: report.list, notes};
}

module.exports = {fromXlsx, mapFormat, tint};

if (require.main === module) {
  const file = process.argv[2];
  try {
    if (!file) throw Error('使い方: node scripts/read_xlsx.cjs <file.xlsx>');
    process.stdout.write(JSON.stringify(fromXlsx(fs.readFileSync(file), {name: path.basename(file)})));
  } catch (e) {
    process.stderr.write(e.message + '\n');
    process.exitCode = 1;
  }
}
