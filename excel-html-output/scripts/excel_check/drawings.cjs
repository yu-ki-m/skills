#!/usr/bin/env node
// The pictures and shapes of a sheet as Excel should show them once scripts/xlsx.cjs has written them, for
// verify_xlsx.py: each one in the order they are drawn, those in groups too (Excel lists a group's objects where they
// are seen, turned with their groups), with what verify_xlsx.py compares. Only Node.js built-ins and assets/core.js.
//
//   node drawings.cjs <workbook.json> <sheet id>
//
// Each object: kind ('picture' | 'shape'), id, root (the anchor of the object at the top it is in: r, c, x, y in px, and
// left, top: where that anchor lies on the page's sheet, px), left, top, w, h (its box before turning, px on the
// page's sheet), rotation (as seen, degrees), flipH, flipV (its own: Excel reports a grouped object's own flips), text
// (its own text, when no cell shows in it), from / to (a connector's connections: the index of the object in this list
// and Excel's 1-based site), name (a name given to it; null for Excel's default, kind and number, which Excel keeps
// under its English name and reports so), and for a shape its fill, line ('#rrggbb' or 'none') and lineWidth (pt).
'use strict';
const fs = require('fs');
const path = require('path');
const C = require(path.join(__dirname, '..', '..', 'assets', 'core.js'));

const [file, sheetId] = process.argv.slice(2);
// The book is routed as xlsx.cjs routes it before writing (a connector written without its route).
const w = C.fitConnectors(JSON.parse(fs.readFileSync(file, 'utf8')));
const s = w.sheets.find(x => x.id === sheetId);
const L = C.drawingLayout(s), leaves = [];
C.eachDrawing(s, p => { if (C.drawingKind(p) !== 'group') leaves.push(p); });
const index = new Map(leaves.map((p, i) => [p.id, i]));
const given = p => {
  const base = C.defaultDrawingName(p, 0).replace(/ 0$/, '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  return p.name && !new RegExp('^' + base + ' \\d+$').test(p.name) ? p.name : null;
};
const out = leaves.map(p => {
  const f = L.get(p.id), root = L.get(f.root.id), link = k => p[k] && index.has(p[k].id) ? {index: index.get(p[k].id), site: p[k].site + 1} : null;
  return {kind: C.drawingKind(p), id: p.id, root: {r: f.root.r, c: f.root.c, x: f.root.x, y: f.root.y, left: root.left, top: root.top},
    left: f.cx - f.w / 2, top: f.cy - f.h / 2, w: f.w, h: f.h, rotation: f.rot, flipH: !!p.flipH, flipV: !!p.flipV,
    text: C.drawingKind(p) === 'shape' && p.textLink === undefined && !p.bind ? p.text || '' : null, from: link('from'), to: link('to'), name: given(p),
    ...(C.drawingKind(p) === 'shape' ? (({fill, line, lineWidth}) => ({fill, line, lineWidth}))(C.SHAPES.look(p)) : {})};
});
process.stdout.write(JSON.stringify(out));
