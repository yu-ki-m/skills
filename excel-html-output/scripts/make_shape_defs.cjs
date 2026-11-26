#!/usr/bin/env node
// Makes assets/shape-defs.js, the shapes of Excel's 図形 gallery, from presetShapeDefinitions.xml of ECMA-376 (Office
// Open XML, Part 1, DrawingML preset shape definitions). Excel draws its shapes from the same definitions, so the
// page's shapes and their yellow handles take the same forms. Only Node.js built-ins.
//
//   node scripts/make_shape_defs.cjs <presetShapeDefinitions.xml>
//
// The file is in the ECMA-376 package (OfficeOpenXML-DrawingMLGeometries.zip) and in LibreOffice's sources
// (oox/source/drawingml/customshapes/presetShapeDefinitions.xml). It is read as data: the parser below takes only the
// elements and attributes it knows, and the values are checked to be names or numbers.
'use strict';
const fs = require('fs');
const path = require('path');

const source = process.argv[2];
if (!source) { console.error('使い方: node scripts/make_shape_defs.cjs <presetShapeDefinitions.xml>'); process.exit(2); }
const xml = fs.readFileSync(source, 'utf8');

// A small reader for this file: elements with attributes, no text content is needed.
function parse(text) {
  const root = {name: '#root', attrs: {}, children: []}, stack = [root];
  const tag = /<(\/?)([A-Za-z_][\w.-]*)((?:\s+[\w:.-]+\s*=\s*"[^"]*")*)\s*(\/?)>|<\?[\s\S]*?\?>|<!--[\s\S]*?-->/g;
  for (const m of text.matchAll(tag)) {
    if (!m[2]) continue;
    if (m[1]) { stack.pop(); continue; }
    const attrs = {};
    for (const a of m[3].matchAll(/([\w:.-]+)\s*=\s*"([^"]*)"/g)) attrs[a[1]] = a[2];
    const el = {name: m[2], attrs, children: []};
    stack[stack.length - 1].children.push(el);
    if (!m[4]) stack.push(el);
  }
  return root;
}
const kids = (el, name) => (el?.children || []).filter(c => !name || c.name === name);
const kid = (el, name) => kids(el, name)[0];
// A guide name (adj1, wd2, also 3cd4: three quarters of a circle) or a whole number.
const TOKEN = /^(?:[A-Za-z_]\w*|\d+[A-Za-z]\w*|-?\d+)$/;
const OPS = new Set(['*/', '+-', '+/', '?:', 'abs', 'at2', 'cat2', 'cos', 'max', 'min', 'mod', 'pin', 'sat2', 'sin', 'sqrt', 'tan', 'val']);
function formula(f) {
  const parts = f.trim().split(/\s+/);
  if (!OPS.has(parts[0]) || !parts.slice(1).every(p => TOKEN.test(p))) throw Error('読めない式: ' + f);
  return parts.join(' ');
}
const ref = v => { if (v === undefined) return undefined; if (!TOKEN.test(v)) throw Error('読めない値: ' + v); return /^-?\d+$/.test(v) ? +v : v; };

const top = kid(parse(xml), 'presetShapeDefinitons') || kid(parse(xml), 'presetShapeDefinitions');
const defs = {};
for (const shape of kids(top)) {
  const d = {};
  const guides = list => kids(list, 'gd').map(g => [g.attrs.name, formula(g.attrs.fmla)]);
  const av = guides(kid(shape, 'avLst')), gd = guides(kid(shape, 'gdLst'));
  if (av.length) d.av = av;
  if (gd.length) d.gd = gd;
  const handles = [];
  for (const h of kids(kid(shape, 'ahLst'))) {
    const pos = kid(h, 'pos'), a = h.attrs, at = {x: ref(pos.attrs.x), y: ref(pos.attrs.y)};
    if (h.name === 'ahXY') handles.push({xy: 1, gx: a.gdRefX, minX: ref(a.minX), maxX: ref(a.maxX), gy: a.gdRefY, minY: ref(a.minY), maxY: ref(a.maxY), ...at});
    else if (h.name === 'ahPolar') handles.push({polar: 1, gr: a.gdRefR, minR: ref(a.minR), maxR: ref(a.maxR), ga: a.gdRefAng, minAng: ref(a.minAng), maxAng: ref(a.maxAng), ...at});
  }
  if (handles.length) d.ah = handles.map(h => Object.fromEntries(Object.entries(h).filter(([, v]) => v !== undefined)));
  // The connection sites (cxnLst), where Excel's connectors attach: [the angle a connector leaves at, x, y], in the
  // order of the list (a connector names its site by its index in it).
  const sites = kids(kid(shape, 'cxnLst'), 'cxn').map(c => { const pos = kid(c, 'pos'); return [ref(c.attrs.ang), ref(pos.attrs.x), ref(pos.attrs.y)]; });
  if (sites.length) d.cx = sites;
  const rect = kid(shape, 'rect');
  if (rect) d.rect = ['l', 't', 'r', 'b'].map(k => ref(rect.attrs[k]));
  const paths = [];
  for (const p of kids(kid(shape, 'pathLst'), 'path')) {
    const out = {}, a = p.attrs;
    if (a.w) out.w = +a.w;
    if (a.h) out.h = +a.h;
    if (a.fill && a.fill !== 'norm') out.fill = a.fill;
    if (a.stroke === 'false') out.stroke = 0;
    const cmds = [];
    for (const c of kids(p)) {
      const pts = kids(c, 'pt').flatMap(pt => [ref(pt.attrs.x), ref(pt.attrs.y)]);
      if (c.name === 'moveTo') cmds.push(['M', ...pts]);
      else if (c.name === 'lnTo') cmds.push(['L', ...pts]);
      else if (c.name === 'quadBezTo') cmds.push(['Q', ...pts]);
      else if (c.name === 'cubicBezTo') cmds.push(['C', ...pts]);
      else if (c.name === 'arcTo') cmds.push(['A', ref(c.attrs.wR), ref(c.attrs.hR), ref(c.attrs.stAng), ref(c.attrs.swAng)]);
      else if (c.name === 'close') cmds.push(['Z']);
      else throw Error('知らない命令: ' + c.name);
    }
    out.d = cmds;
    paths.push(out);
  }
  d.path = paths;
  defs[shape.name] = d;
}

const header = `/* The shapes of Excel's 図形 gallery: preset shape geometries (guides, adjust handles, connection sites, text
 * rectangle, paths).
 * Generated by scripts/make_shape_defs.cjs from presetShapeDefinitions.xml of ECMA-376, Office Open XML File Formats.
 * Copyright (c) Ecma International. This Ecma Standard may be copied, published and distributed to others, and certain
 * derivative works of it may be prepared, copied, published, and distributed, in whole or in part, provided that the
 * copyright notice and the Copyright License and Disclaimer of the Standard are included on all such copies and
 * derivative works (https://ecma-international.org/publications-and-standards/standards/ecma-376/). Do not edit: make
 * it again with the script. */
`;
const body = `(function(root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.ExcelHTMLShapeDefs = factory();
})(typeof globalThis !== 'undefined' ? globalThis : this, function() {
  'use strict';
  return ${JSON.stringify(defs)};
});
`;
const out = path.join(__dirname, '..', 'assets', 'shape-defs.js');
fs.writeFileSync(out, header + body);
console.log(`${out}: ${Object.keys(defs).length} shapes, ${(fs.statSync(out).size / 1024).toFixed(0)} KB`);
