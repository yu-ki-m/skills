/* Excel HTML Output — Excel's shapes (図形). The forms come from ECMA-376's preset shape definitions (shape-defs.js),
 * which Excel draws its shapes from: guides computed from the size and the adjust values, paths, the text rectangle,
 * the yellow handles and the connection sites. This file computes them, routes connectors between sites as Excel does
 * (measured), draws the effects of Excel's 図形の効果 (shadow, glow, soft edges, reflection), lists the gallery as Excel's
 * 挿入 → 図形 lists it, and writes a shape as an SVG (the picture of it the clipboard gets). No runtime dependencies. */
(function(root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./shape-defs.js'));
  else root.ExcelHTMLShapes = factory(root.ExcelHTMLShapeDefs);
})(typeof globalThis !== 'undefined' ? globalThis : this, function(DEFS) {
  'use strict';
  const RAD = Math.PI / 10800000; // angles of the definitions are in 60000ths of a degree
  const own = (o, k) => Object.prototype.hasOwnProperty.call(o, k);
  const has = type => typeof type === 'string' && own(DEFS, type);

  // The guides every shape has (ECMA-376 20.1.9.11): the size and its parts, and some angles.
  function builtins(w, h) {
    const ss = Math.min(w, h), ls = Math.max(w, h), g = {w, h, l: 0, t: 0, r: w, b: h, hc: w / 2, vc: h / 2, ss, ls,
      cd2: 10800000, cd4: 5400000, cd8: 2700000, '3cd4': 16200000, '3cd8': 8100000, '5cd8': 13500000, '7cd8': 18900000};
    for (const n of [2, 3, 4, 5, 6, 8, 10, 12, 32]) { g['wd' + n] = w / n; g['hd' + n] = h / n; }
    for (const n of [2, 4, 6, 8, 16, 32]) g['ssd' + n] = ss / n;
    return g;
  }
  function formula(f, g) {
    const [op, ...a] = f.split(' '), [x, y, z] = a.map(v => /^-?\d+$/.test(v) ? +v : g[v] ?? 0);
    switch (op) {
      case '*/': return z ? x * y / z : 0;
      case '+-': return x + y - z;
      case '+/': return z ? (x + y) / z : 0;
      case '?:': return x > 0 ? y : z;
      case 'abs': return Math.abs(x);
      case 'at2': return Math.atan2(y, x) / RAD;
      case 'cat2': return x * Math.cos(Math.atan2(z, y));
      case 'cos': return x * Math.cos(y * RAD);
      case 'max': return Math.max(x, y);
      case 'min': return Math.min(x, y);
      case 'mod': return Math.sqrt(x * x + y * y + z * z);
      case 'pin': return y < x ? x : y > z ? z : y;
      case 'sat2': return x * Math.sin(Math.atan2(z, y));
      case 'sin': return x * Math.sin(y * RAD);
      case 'sqrt': return Math.sqrt(Math.max(0, x));
      case 'tan': return x * Math.tan(y * RAD);
      default: return x; // val
    }
  }
  /** The adjust values of a shape (name → value): the definition's defaults with adj over them. */
  function adjustValues(type, adj = {}) {
    const out = {};
    for (const [n, f] of DEFS[type]?.av || []) out[n] = own(adj, n) && Number.isFinite(adj[n]) ? adj[n] : +f.split(' ')[1];
    return out;
  }
  /** Every guide of a shape of type at w × h with the adjust values adj. */
  function guides(type, w, h, adj = {}) {
    const d = DEFS[type], g = builtins(w, h), values = adjustValues(type, adj);
    for (const [n] of d.av || []) g[n] = values[n];
    for (const [n, f] of d.gd || []) g[n] = formula(f, g);
    return g;
  }
  const num = v => Math.round(v * 100) / 100;

  // An arc of the definitions starts at the current point, on an ellipse of radii wR, hR, at the angle stAng, and turns
  // through swAng (clockwise, as y goes down). Its angles are of the point as seen from the centre, which the ellipse's
  // own parameter differs from: atan2(wR sin a, hR cos a). The arc is worked out in the path's own coordinates (a path
  // may have its own w and h, as the cloud's 43200 × 43200) and then scaled by sx, sy: scaling along the axes keeps an
  // ellipse's parameter, but not the angles as seen from its centre. SVG arcs are drawn in pieces of at most a half
  // turn, so that a whole ellipse is drawn too.
  function arc(px, py, wR, hR, stAng, swAng, sx, sy) {
    if (!wR || !hR || !swAng) return {d: '', x: px, y: py};
    const param = a => Math.atan2(wR * Math.sin(a), hR * Math.cos(a)), st = stAng * RAD, sw = swAng * RAD;
    const a1 = param(st);
    let turn = param(st + sw) - a1;
    if (Math.abs(sw) >= 2 * Math.PI - 1e-9) turn = Math.sign(sw) * 2 * Math.PI;
    else if (sw > 0) { while (turn <= 0) turn += 2 * Math.PI; } else { while (turn >= 0) turn -= 2 * Math.PI; }
    const cx = px - wR * Math.cos(a1), cy = py - hR * Math.sin(a1), pieces = Math.max(1, Math.ceil(Math.abs(turn) / Math.PI - 1e-9));
    let d = '', x = px, y = py;
    for (let i = 1; i <= pieces; i++) {
      const a = a1 + turn * i / pieces;
      x = cx + wR * Math.cos(a); y = cy + hR * Math.sin(a);
      d += `A${num(wR * sx)} ${num(hR * sy)} 0 0 ${turn > 0 ? 1 : 0} ${num(x * sx)} ${num(y * sy)}`;
    }
    return {d, x, y};
  }

  /**
   * The geometry of a shape of type at w × h: {paths: [{d, fill, stroke}], text: {l, t, r, b}, handles: [{x, y}]}.
   * fill is 'norm', 'none' or a shading of the fill ('darken', 'darkenLess', 'lighten', 'lightenLess'); stroke is
   * whether the path is outlined. Coordinates are in px from the shape's top left, before rotation and flips.
   */
  function geometry(type, w, h, adj = {}) {
    if (!has(type)) return null;
    const d = DEFS[type], g = guides(type, w, h, adj), val = v => typeof v === 'number' ? v : g[v] ?? 0;
    const paths = d.path.map(p => {
      // x, y: the current point in the path's own coordinates; what is written is scaled to the shape.
      const sx = p.w ? w / p.w : 1, sy = p.h ? h / p.h : 1, pt = (i, j) => num(val(i) * sx) + ' ' + num(val(j) * sy);
      let out = '', x = 0, y = 0, start = [0, 0];
      for (const c of p.d) {
        if (c[0] === 'M' || c[0] === 'L') { x = val(c[1]); y = val(c[2]); out += c[0] + pt(c[1], c[2]); if (c[0] === 'M') start = [x, y]; }
        else if (c[0] === 'Q') { x = val(c[3]); y = val(c[4]); out += `Q${pt(c[1], c[2])} ${pt(c[3], c[4])}`; }
        else if (c[0] === 'C') { x = val(c[5]); y = val(c[6]); out += `C${pt(c[1], c[2])} ${pt(c[3], c[4])} ${pt(c[5], c[6])}`; }
        else if (c[0] === 'A') { const a = arc(x, y, val(c[1]), val(c[2]), val(c[3]), val(c[4]), sx, sy); out += a.d; x = a.x; y = a.y; }
        else { out += 'Z'; [x, y] = start; }
      }
      return {d: out, fill: p.fill || 'norm', stroke: p.stroke !== 0};
    });
    const text = d.rect ? {l: val(d.rect[0]), t: val(d.rect[1]), r: val(d.rect[2]), b: val(d.rect[3])} : {l: 0, t: 0, r: w, b: h};
    const handles = (d.ah || []).map(a => ({x: val(a.x), y: val(a.y)}));
    return {paths, text, handles};
  }
  // The adjust values that put handle i of a shape nearest to the point (x, y) of the shape: the definitions give the
  // handle's place from the values, not the other way, so the values are searched for, between the handle's limits.
  function adjustTo(type, w, h, adj, i, x, y) {
    const a = DEFS[type]?.ah?.[i];
    if (!a) return adj;
    const out = {...adjustValues(type, adj)};
    const place = values => { const g = guides(type, w, h, values), v = n => typeof n === 'number' ? n : g[n] ?? 0; return [v(a.x), v(a.y), v]; };
    const search = (name, lo, hi, cost) => {
      if (!name) return;
      let best = out[name], bestCost = Infinity;
      for (let round = 0; round < 5; round++) {
        const step = (hi - lo) / 48;
        for (let k = 0; k <= 48; k++) { const v = lo + step * k, c = cost({...out, [name]: v}); if (c < bestCost) { bestCost = c; best = v; } }
        lo = Math.max(lo, best - step); hi = Math.min(hi, best + step);
      }
      out[name] = Math.round(best);
    };
    const limit = (n, values) => typeof n === 'number' ? n : n === undefined ? 0 : guides(type, w, h, values)[n] ?? 0;
    if (a.xy) {
      if (a.gx) search(a.gx, limit(a.minX, out), limit(a.maxX, out), values => Math.abs(place(values)[0] - x));
      if (a.gy) search(a.gy, limit(a.minY, out), limit(a.maxY, out), values => Math.abs(place(values)[1] - y));
    } else {
      const cost = values => { const [px, py] = place(values); return Math.hypot(px - x, py - y); };
      for (let k = 0; k < 2; k++) {
        if (a.ga) search(a.ga, limit(a.minAng, out), limit(a.maxAng, out), cost);
        if (a.gr) search(a.gr, limit(a.minR, out), limit(a.maxR, out), cost);
      }
    }
    return out;
  }

  /**
   * The connection sites of a shape of type at w × h (the definition's cxnLst, where Excel's connectors attach), as
   * [{x, y, ang}] in px from the box's top left before rotation and flips; ang is the direction in degrees (0 right, 90
   * down) in which a connector leaves the site. A shape without sites (a connector) gives [].
   */
  function sites(type, w, h, adj = {}) {
    const d = DEFS[type];
    if (!d?.cx) return [];
    const g = guides(type, w, h, adj), val = v => typeof v === 'number' ? v : g[v] ?? 0;
    return d.cx.map(([a, x, y]) => ({x: val(x), y: val(y), ang: ((val(a) / 60000) % 360 + 360) % 360}));
  }

  // Affine matrices [a, b, c, d, e, f]: (x, y) → (a x + c y + e, b x + d y + f), for the boxes of shapes in groups.
  const mat = {
    id: [1, 0, 0, 1, 0, 0],
    mul: (m, n) => [m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1], m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3],
      m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5]],
    apply: (m, x, y) => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]],
    vector: (m, x, y) => [m[0] * x + m[2] * y, m[1] * x + m[3] * y],
    inv(m) { const det = m[0] * m[3] - m[1] * m[2] || 1e-12; return [m[3] / det, -m[1] / det, -m[2] / det, m[0] / det, (m[2] * m[5] - m[3] * m[4]) / det, (m[1] * m[4] - m[0] * m[5]) / det]; },
    /** The matrix of a box at (left, top), w × h, turned by rot degrees about its centre and flipped in it: from the
     * box's own coordinates ((0, 0) its top left before turning) to the coordinates the box is placed in. */
    box(left, top, w, h, rot = 0, flipH = false, flipV = false) {
      const a = rot * Math.PI / 180, c = Math.cos(a), s = Math.sin(a), fx = flipH ? -1 : 1, fy = flipV ? -1 : 1;
      const m = [c * fx, s * fx, -s * fy, c * fy, 0, 0], [ox, oy] = [left + w / 2, top + h / 2], [dx, dy] = [m[0] * -w / 2 + m[2] * -h / 2, m[1] * -w / 2 + m[3] * -h / 2];
      return [m[0], m[1], m[2], m[3], ox + dx, oy + dy];
    },
  };
  /**
   * The turn and flips of a box inside a group, as seen outside it: a group flipped once (left to right, or top to
   * bottom) turns what is in it the other way, as Excel does when it ungroups (measured: an arrow turned 20° in a group
   * flipped left to right is turned 340° and flipped).
   */
  function compose(outer, inner) {
    const once = !!outer.flipH !== !!outer.flipV, rot = ((outer.rot || 0) + (once ? -(inner.rot || 0) : inner.rot || 0)) % 360;
    return {rot: (rot + 360) % 360, flipH: !!outer.flipH !== !!inner.flipH, flipV: !!outer.flipV !== !!inner.flipV};
  }

  // Excel's routing of a connector between connection sites (desktop Excel 2021, measured with COM on two rectangles in
  // 17 placements): an elbow leaves a site in its direction (turned to the nearest of right, down, left, up) and turns
  // in the middle of the gap between the two shapes; where it has to go round a shape, it goes 18pt (24px) past it.
  // It is then the preset with as many segments (bentConnector2 to 5, curvedConnector2 to 5 for a curved one), turned
  // by quarters and flipped so that it starts at the start and ends at the end, with the adjust values of its turns.
  // When a connected shape moves, Excel routes the connector again, and the adjust values set by hand are lost.
  const STUB = 24;
  const quarter = deg => ((Math.round((deg || 0) / 90) % 4) + 4) % 4;
  const turnQ = (k, x, y) => k === 1 ? [-y, x] : k === 2 ? [-x, -y] : k === 3 ? [y, -x] : [x, y];
  /**
   * A connector of kind ('bent' or 'curved') along the points pts (sheet or group coordinates, each segment along an
   * axis, the first from the start), as {shape, left, top, w, h, rot, flipH, flipV, adj}.
   */
  function connectorAlong(kind, pts) {
    let p = pts.filter((q, i) => i === 0 || Math.hypot(q[0] - pts[i - 1][0], q[1] - pts[i - 1][1]) > 1e-6);
    if (p.length < 2) p = [pts[0], pts[pts.length - 1]];
    const [x0, y0] = p[0], [x1, y1] = p[1], k = Math.abs(x1 - x0) >= Math.abs(y1 - y0) ? (x1 >= x0 ? 0 : 2) : (y1 >= y0 ? 1 : 3);
    const local = p.map(([x, y]) => turnQ((4 - k) % 4, x - x0, y - y0));
    if (local.length === 2) local.splice(1, 0, [local[1][0] / 2, 0], [local[1][0] / 2, local[1][1]]);
    const n = local.length - 1, [ex0, ey0] = local[n], min = 4 / 3; // a side of no length is 1pt, as Excel makes it
    const ex = Math.abs(ex0) < min ? (ex0 < 0 ? -min : min) : ex0, ey = Math.abs(ey0) < min ? (ey0 < 0 ? -min : min) : ey0;
    const fx = v => Math.round(v / ex * 100000), fy = v => Math.round(v / ey * 100000), adj = {};
    if (n === 3) adj.adj1 = fx(local[1][0]);
    if (n === 4) { adj.adj1 = fx(local[1][0]); adj.adj2 = fy(local[2][1]); }
    if (n >= 5) { adj.adj1 = fx(local[1][0]); adj.adj2 = fy(local[2][1]); adj.adj3 = fx(local[3][0]); }
    const w = Math.abs(ex), h = Math.abs(ey), [cx, cy] = turnQ(k, ex / 2, ey / 2);
    const out = {shape: (kind === 'curved' ? 'curvedConnector' : 'bentConnector') + Math.min(5, n), left: x0 + cx - w / 2, top: y0 + cy - h / 2, w, h,
      rot: k * 90, flipH: ex < 0, flipV: ey < 0};
    if (Object.keys(adj).length) out.adj = adj;
    return out;
  }
  /**
   * The route of an elbow (or curved) connector from point a, leaving in direction da (degrees), to point b, whose site
   * faces db (null for an end that is not connected), between the boxes A and B ({l, t, r, b}, or null) of the shapes
   * it joins. Returns the points of the route.
   */
  function routePoints(a, da, b, db, A, B) {
    const k = quarter(da), toLocal = ([x, y]) => turnQ((4 - k) % 4, x - a[0], y - a[1]), back = ([x, y]) => { const [u, v] = turnQ(k, x, y); return [u + a[0], v + a[1]]; };
    const boxIn = (box, at) => {
      if (!box) { const [x, y] = toLocal(at); return {l: x, t: y, r: x, b: y}; }
      const c = [[box.l, box.t], [box.r, box.t], [box.l, box.b], [box.r, box.b]].map(toLocal);
      return {l: Math.min(...c.map(q => q[0])), t: Math.min(...c.map(q => q[1])), r: Math.max(...c.map(q => q[0])), b: Math.max(...c.map(q => q[1]))};
    };
    const [ex, ey] = toLocal(b), P = boxIn(A, a), Q = boxIn(B, b), end = db === null ? 2 : ((quarter(db) - k) % 4 + 4) % 4;
    const gapX = () => P.r <= Q.l ? (P.r + Q.l) / 2 : ex / 2, out = Math.max(0, P.r) + STUB;
    let pts;
    if (end === 2) { // the end faces back: the connector comes in going the same way it left, turning half way
      if (ex > 0) pts = [[0, 0], [ex / 2, 0], [ex / 2, ey], [ex, ey]];
      else {
        const y2 = Q.t >= P.b ? (P.b + Q.t) / 2 : P.t >= Q.b ? (Q.b + P.t) / 2 : Math.max(P.b, Q.b) + STUB, x3 = Math.min(ex, Q.l) - STUB;
        pts = [[0, 0], [out, 0], [out, y2], [x3, y2], [x3, ey], [ex, ey]];
      }
    } else if (end === 0) { const x1 = Math.max(0, P.r, Q.r, ex) + STUB; pts = [[0, 0], [x1, 0], [x1, ey], [ex, ey]]; }
    else {
      const s = end === 3 ? 1 : -1; // 3: the end faces up, so the connector comes down into it; 1: it faces down
      if (ex > 0 && ey * s > 0) pts = [[0, 0], [ex, 0], [ex, ey]];
      else if (ex > 0) { const x1 = gapX(), y2 = s > 0 ? Math.min(ey, Q.t) - STUB : Math.max(ey, Q.b) + STUB; pts = [[0, 0], [x1, 0], [x1, y2], [ex, y2], [ex, ey]]; }
      else {
        const y2 = s > 0 ? (Q.t >= P.b ? (P.b + Q.t) / 2 : Math.min(P.t, Q.t) - STUB) : (P.t >= Q.b ? (Q.b + P.t) / 2 : Math.max(P.b, Q.b) + STUB);
        pts = [[0, 0], [out, 0], [out, y2], [ex, y2], [ex, ey]];
      }
    }
    return pts.map(back);
  }
  /**
   * A connector of the shape type (a line, or an elbow or curved connector) from a to b as Excel routes it: start and
   * end {x, y, ang (null for an end that is not connected), box ({l, t, r, b} of its shape, or null)}. Returns {shape,
   * left, top, w, h, rot, flipH, flipV, adj}: the box (before turning), the preset (an elbow or curve gets as many
   * segments as its route has) and the adjust values.
   */
  function route(type, start, end) {
    const kind = /^bentConnector/.test(type) ? 'bent' : /^curvedConnector/.test(type) ? 'curved' : 'straight';
    if (kind === 'straight') {
      return {shape: type, left: Math.min(start.x, end.x), top: Math.min(start.y, end.y), w: Math.abs(end.x - start.x), h: Math.abs(end.y - start.y),
        rot: 0, flipH: end.x < start.x, flipV: end.y < start.y};
    }
    const a = [start.x, start.y], b = [end.x, end.y];
    // An end that is not connected leaves towards the other end, along the axis it is farther along.
    const free = (p, q) => Math.abs(q[0] - p[0]) >= Math.abs(q[1] - p[1]) ? (q[0] >= p[0] ? 0 : 180) : (q[1] >= p[1] ? 90 : 270);
    if (start.ang === null || start.ang === undefined) {
      if (end.ang === null || end.ang === undefined) return connectorAlong(kind, routePoints(a, free(a, b), b, null, null, null));
      return connectorAlong(kind, routePoints(b, end.ang, a, null, end.box, null).reverse());
    }
    return connectorAlong(kind, routePoints(a, start.ang, b, end.ang ?? null, start.box, end.box));
  }

  // Excel's 挿入 → 図形 gallery, in its groups and order, with the names Excel shows. A line of the 線 group is a shape
  // with arrowheads (headEnd, tailEnd); テキスト ボックス is a rectangle in the text box's colours.
  const NAMES = {
    line: '直線コネクタ', straightConnector1: '直線矢印コネクタ', bentConnector3: 'コネクタ: カギ線', curvedConnector3: 'コネクタ: 曲線',
    rect: '正方形/長方形', roundRect: '四角形: 角を丸くする', snip1Rect: '四角形: 1 つの角を切り取る', snip2SameRect: '四角形: 上の 2 つの角を切り取る',
    snip2DiagRect: '四角形: 対角を切り取る', snipRoundRect: '四角形: 1 つの角を切り取り 1 つの角を丸める', round1Rect: '四角形: 1 つの角を丸める',
    round2SameRect: '四角形: 上の 2 つの角を丸める', round2DiagRect: '四角形: 対角を丸める',
    ellipse: '楕円', triangle: '二等辺三角形', rtTriangle: '直角三角形', parallelogram: '平行四辺形', trapezoid: '台形', diamond: 'ひし形',
    pentagon: '正五角形', hexagon: '六角形', heptagon: '七角形', octagon: '八角形', decagon: '十角形', dodecagon: '十二角形', pie: '部分円',
    chord: '弦', teardrop: '涙形', frame: 'フレーム', halfFrame: 'フレーム (半分)', corner: 'L 字', diagStripe: '斜め縞', plus: '十字形',
    plaque: 'ブローチ', can: '円柱', cube: '直方体', bevel: '四角形: 面取り', donut: '円: 塗りつぶしなし', noSmoking: '禁止', blockArc: 'アーチ',
    foldedCorner: '四角形: メモ', smileyFace: 'スマイル', heart: 'ハート', lightningBolt: '稲妻', sun: '太陽', moon: '月', cloud: '雲',
    arc: '円弧', bracketPair: '大かっこ', bracePair: '中かっこ', leftBracket: '左大かっこ', rightBracket: '右大かっこ', leftBrace: '左中かっこ',
    rightBrace: '右中かっこ',
    rightArrow: '矢印: 右', leftArrow: '矢印: 左', upArrow: '矢印: 上', downArrow: '矢印: 下', leftRightArrow: '矢印: 左右', upDownArrow: '矢印: 上下',
    quadArrow: '矢印: 四方向', leftRightUpArrow: '矢印: 三方向', bentArrow: '矢印: 折線', uturnArrow: '矢印: U ターン', leftUpArrow: '矢印: 二方向',
    bentUpArrow: '矢印: 上向き折線', curvedRightArrow: '矢印: 右カーブ', curvedLeftArrow: '矢印: 左カーブ', curvedUpArrow: '矢印: 上カーブ',
    curvedDownArrow: '矢印: 下カーブ', stripedRightArrow: '矢印: ストライプ', notchedRightArrow: '矢印: V 字型', homePlate: '矢印: 五方向',
    chevron: '矢印: 山形', rightArrowCallout: '吹き出し: 右矢印', downArrowCallout: '吹き出し: 下矢印', leftArrowCallout: '吹き出し: 左矢印',
    upArrowCallout: '吹き出し: 上矢印', leftRightArrowCallout: '吹き出し: 左右矢印', upDownArrowCallout: '吹き出し: 上下矢印', quadArrowCallout: '吹き出し: 四方向矢印',
    circularArrow: '矢印: 環状',
    mathPlus: '加算記号', mathMinus: '減算記号', mathMultiply: '乗算記号', mathDivide: '除算記号', mathEqual: '等号', mathNotEqual: '不等号',
    flowChartProcess: 'フローチャート: 処理', flowChartAlternateProcess: 'フローチャート: 代替処理', flowChartDecision: 'フローチャート: 判断',
    flowChartInputOutput: 'フローチャート: データ', flowChartPredefinedProcess: 'フローチャート: 定義済み処理', flowChartInternalStorage: 'フローチャート: 内部記憶',
    flowChartDocument: 'フローチャート: 書類', flowChartMultidocument: 'フローチャート: 複数書類', flowChartTerminator: 'フローチャート: 端子',
    flowChartPreparation: 'フローチャート: 準備', flowChartManualInput: 'フローチャート: 手操作入力', flowChartManualOperation: 'フローチャート: 手作業',
    flowChartConnector: 'フローチャート: 結合子', flowChartOffpageConnector: 'フローチャート: 他ページ結合子', flowChartPunchedCard: 'フローチャート: カード',
    flowChartPunchedTape: 'フローチャート: せん孔テープ', flowChartSummingJunction: 'フローチャート: 和接合', flowChartOr: 'フローチャート: 論理和',
    flowChartCollate: 'フローチャート: 照合', flowChartSort: 'フローチャート: 分類', flowChartExtract: 'フローチャート: 抜き出し', flowChartMerge: 'フローチャート: 組み合わせ',
    flowChartOnlineStorage: 'フローチャート: 記憶データ', flowChartDelay: 'フローチャート: 論理積ゲート', flowChartMagneticTape: 'フローチャート: 順次アクセス記憶',
    flowChartMagneticDisk: 'フローチャート: 磁気ディスク', flowChartMagneticDrum: 'フローチャート: 直接アクセス記憶', flowChartDisplay: 'フローチャート: 表示',
    irregularSeal1: '爆発: 8 pt', irregularSeal2: '爆発: 14 pt', star4: '星: 4 pt', star5: '星: 5 pt', star6: '星: 6 pt', star7: '星: 7 pt', star8: '星: 8 pt',
    star10: '星: 10 pt', star12: '星: 12 pt', star16: '星: 16 pt', star24: '星: 24 pt', star32: '星: 32 pt', ribbon2: 'リボン: 上に曲がる', ribbon: 'リボン: 下に曲がる',
    ellipseRibbon2: 'リボン: 上に曲がる (曲線)', ellipseRibbon: 'リボン: 下に曲がる (曲線)', verticalScroll: '巻物: 縦', horizontalScroll: '巻物: 横', wave: '波線',
    doubleWave: '小波',
    wedgeRectCallout: '吹き出し: 四角形', wedgeRoundRectCallout: '吹き出し: 角を丸めた四角形', wedgeEllipseCallout: '吹き出し: 円形', cloudCallout: '思考の吹き出し: 雲形',
    borderCallout1: '吹き出し: 線', borderCallout2: '吹き出し: 折線', borderCallout3: '吹き出し: 2 つ折線', accentCallout1: '吹き出し: 線 (強調線付き)',
    accentCallout2: '吹き出し: 折線 (強調線付き)', accentCallout3: '吹き出し: 2 つ折線 (強調線付き)', callout1: '吹き出し: 線 (枠付きなし)',
    callout2: '吹き出し: 折線 (枠付きなし)', callout3: '吹き出し: 2 つ折線 (枠付きなし)', accentBorderCallout1: '吹き出し: 線 (枠付き、強調線付き)',
    accentBorderCallout2: '吹き出し: 折線 (枠付き、強調線付き)', accentBorderCallout3: '吹き出し: 2 つ折線 (枠付き、強調線付き)',
    actionButtonBackPrevious: '動作設定ボタン: 戻る/前へ', actionButtonForwardNext: '動作設定ボタン: 進む/次へ', actionButtonBeginning: '動作設定ボタン: 最初',
    actionButtonEnd: '動作設定ボタン: 最後', actionButtonHome: '動作設定ボタン: ホームへ移動', actionButtonInformation: '動作設定ボタン: 情報',
    // The shapes of the definitions that Excel's gallery does not show (その他), named after what they look like.
    lineInv: '直線コネクタ', bentConnector2: 'コネクタ: カギ線', bentConnector4: 'コネクタ: カギ線', bentConnector5: 'コネクタ: カギ線', curvedConnector2: 'コネクタ: 曲線',
    curvedConnector4: 'コネクタ: 曲線', curvedConnector5: 'コネクタ: 曲線', chartPlus: 'グラフ: 十字', chartStar: 'グラフ: 星', chartX: 'グラフ: X', cornerTabs: '角のタブ',
    plaqueTabs: 'ブローチのタブ', squareTabs: '四角形のタブ', flowChartOfflineStorage: 'フローチャート: オフライン記憶', funnel: 'じょうご', gear6: '歯車: 6 枚',
    gear9: '歯車: 9 枚', leftCircularArrow: '矢印: 左向き環状', leftRightCircularArrow: '矢印: 両向き環状', leftRightRibbon: 'リボン: 左右', nonIsoscelesTrapezoid: '台形: 不等辺',
    pieWedge: '扇形', swooshArrow: '矢印: カーブ',
    actionButtonReturn: '動作設定ボタン: 戻る', actionButtonMovie: '動作設定ボタン: ビデオ', actionButtonDocument: '動作設定ボタン: ドキュメント',
    actionButtonSound: '動作設定ボタン: サウンド', actionButtonHelp: '動作設定ボタン: ヘルプ', actionButtonBlank: '動作設定ボタン: 空白',
  };
  const GALLERY = [
    ['線', [{shape: 'line', name: '線'}, {shape: 'straightConnector1', tailEnd: 'triangle', name: '線矢印'}, {shape: 'straightConnector1', headEnd: 'triangle', tailEnd: 'triangle', name: '線矢印: 双方向'},
      {shape: 'bentConnector3'}, {shape: 'bentConnector3', tailEnd: 'triangle', name: 'コネクタ: カギ線矢印'}, {shape: 'bentConnector3', headEnd: 'triangle', tailEnd: 'triangle', name: 'コネクタ: カギ線双方向矢印'},
      {shape: 'curvedConnector3'}, {shape: 'curvedConnector3', tailEnd: 'triangle', name: 'コネクタ: 曲線矢印'}, {shape: 'curvedConnector3', headEnd: 'triangle', tailEnd: 'triangle', name: 'コネクタ: 曲線双方向矢印'}]],
    ['四角形', ['rect', 'roundRect', 'snip1Rect', 'snip2SameRect', 'snip2DiagRect', 'snipRoundRect', 'round1Rect', 'round2SameRect', 'round2DiagRect']],
    ['基本図形', [{shape: 'rect', textbox: true, name: 'テキスト ボックス'}, 'ellipse', 'triangle', 'rtTriangle', 'parallelogram', 'trapezoid', 'diamond', 'pentagon', 'hexagon',
      'heptagon', 'octagon', 'decagon', 'dodecagon', 'pie', 'chord', 'teardrop', 'frame', 'halfFrame', 'corner', 'diagStripe', 'plus', 'plaque', 'can', 'cube', 'bevel',
      'donut', 'noSmoking', 'blockArc', 'foldedCorner', 'smileyFace', 'heart', 'lightningBolt', 'sun', 'moon', 'cloud', 'arc', 'bracketPair', 'bracePair', 'leftBracket',
      'rightBracket', 'leftBrace', 'rightBrace']],
    ['ブロック矢印', ['rightArrow', 'leftArrow', 'upArrow', 'downArrow', 'leftRightArrow', 'upDownArrow', 'quadArrow', 'leftRightUpArrow', 'bentArrow', 'uturnArrow',
      'leftUpArrow', 'bentUpArrow', 'curvedRightArrow', 'curvedLeftArrow', 'curvedUpArrow', 'curvedDownArrow', 'stripedRightArrow', 'notchedRightArrow', 'homePlate',
      'chevron', 'rightArrowCallout', 'downArrowCallout', 'leftArrowCallout', 'upArrowCallout', 'leftRightArrowCallout', 'upDownArrowCallout', 'quadArrowCallout', 'circularArrow']],
    ['数式図形', ['mathPlus', 'mathMinus', 'mathMultiply', 'mathDivide', 'mathEqual', 'mathNotEqual']],
    ['フローチャート', ['flowChartProcess', 'flowChartAlternateProcess', 'flowChartDecision', 'flowChartInputOutput', 'flowChartPredefinedProcess', 'flowChartInternalStorage',
      'flowChartDocument', 'flowChartMultidocument', 'flowChartTerminator', 'flowChartPreparation', 'flowChartManualInput', 'flowChartManualOperation', 'flowChartConnector',
      'flowChartOffpageConnector', 'flowChartPunchedCard', 'flowChartPunchedTape', 'flowChartSummingJunction', 'flowChartOr', 'flowChartCollate', 'flowChartSort',
      'flowChartExtract', 'flowChartMerge', 'flowChartOnlineStorage', 'flowChartDelay', 'flowChartMagneticTape', 'flowChartMagneticDisk', 'flowChartMagneticDrum',
      'flowChartDisplay']],
    ['星とリボン', ['irregularSeal1', 'irregularSeal2', 'star4', 'star5', 'star6', 'star7', 'star8', 'star10', 'star12', 'star16', 'star24', 'star32', 'ribbon2', 'ribbon',
      'ellipseRibbon2', 'ellipseRibbon', 'verticalScroll', 'horizontalScroll', 'wave', 'doubleWave']],
    ['吹き出し', ['wedgeRectCallout', 'wedgeRoundRectCallout', 'wedgeEllipseCallout', 'cloudCallout', 'borderCallout1', 'borderCallout2', 'borderCallout3', 'accentCallout1',
      'accentCallout2', 'accentCallout3', 'callout1', 'callout2', 'callout3', 'accentBorderCallout1', 'accentBorderCallout2', 'accentBorderCallout3']],
    ['動作設定ボタン', ['actionButtonBackPrevious', 'actionButtonForwardNext', 'actionButtonBeginning', 'actionButtonEnd', 'actionButtonHome', 'actionButtonInformation',
      'actionButtonReturn', 'actionButtonMovie', 'actionButtonDocument', 'actionButtonSound', 'actionButtonHelp', 'actionButtonBlank']],
  ].map(([group, items]) => [group, items.map(i => typeof i === 'string' ? {shape: i} : i)]);
  // The other preset shapes of the definitions, which Excel's gallery does not show, are listed too, so that every one
  // can be placed.
  const listed = new Set(GALLERY.flatMap(([, items]) => items.map(i => i.shape)));
  GALLERY.push(['その他', Object.keys(DEFS).filter(n => !listed.has(n)).sort().map(shape => ({shape}))]);
  const nameOf = shape => NAMES[shape] || shape;
  /** A new shape of a gallery item: its preset, with the arrowheads or the text box that the item draws. */
  function fromGallery(item) {
    const out = {shape: item.shape}, s = {};
    if (item.textbox) out.textbox = true;
    for (const k of ['headEnd', 'tailEnd']) if (item[k]) s[k] = item[k];
    if (Object.keys(s).length) out.s = s;
    return out;
  }
  /** The names of the adjust values of a shape (adj, adj1, adj2 ...), [] for a shape without yellow handles. */
  const adjustNames = type => has(type) ? (DEFS[type].av || []).map(([n]) => n) : [];
  // A line: a shape with no inside, drawn from one end to the other (its box gives the two ends, flipped as it goes).
  const isLine = shape => /^(line|lineInv|straightConnector1|bentConnector\d|curvedConnector\d)$/.test(shape);
  // The shapes Excel draws as lines when they are new: the lines, and the arc, brackets and braces, which have an inside
  // that is filled only when a fill is chosen.
  const LINE_LOOK = /^(line|lineInv|straightConnector1|bentConnector\d|curvedConnector\d|arc|leftBracket|rightBracket|leftBrace|rightBrace|bracketPair|bracePair)$/;

  // The look Excel gives a new shape (desktop Excel 2021, measured): blue #4472c4 with a #172c51 line of 1pt and white
  // Yu Gothic 11pt text at the top left; a line, arc, bracket or brace no fill and a #4472c4 line of 0.5pt, with black
  // text; a text box white with a #bcbcbc line of 0.75pt and black text. The text keeps 7.2pt left and right and 3.6pt
  // above and below from the edges of the text rectangle.
  const DEFAULT = {fill: '#4472c4', line: '#172c51', lineWidth: 1, lineDash: 'solid', headEnd: 'none', tailEnd: 'none',
    font: 'Yu Gothic', size: 11, bold: false, italic: false, underline: false, strike: false, color: '#ffffff', align: 'left', valign: 'top'};
  const LINE_DEFAULT = {fill: 'none', line: '#4472c4', lineWidth: 0.5, color: '#000000'};
  const TEXTBOX_DEFAULT = {fill: '#ffffff', line: '#bcbcbc', lineWidth: 0.75, color: '#000000'};
  const MARGIN = {x: 9.6, y: 4.8}; // 7.2pt and 3.6pt in CSS px
  const DASHES = {solid: '', sysDot: '1 1', sysDash: '3 1', dash: '4 3', dashDot: '4 3 1 3', lgDash: '8 3', lgDashDot: '8 3 1 3', lgDashDotDot: '8 3 1 3 1 3'};
  const ENDS = ['none', 'triangle', 'arrow', 'stealth', 'diamond', 'oval'];
  /** The look of a shape: the defaults of its kind with its own s over them. */
  function look(item) {
    const base = LINE_LOOK.test(item.shape) ? {...DEFAULT, ...LINE_DEFAULT} : DEFAULT;
    return {...base, ...(item.textbox ? TEXTBOX_DEFAULT : {}), ...(item.s || {})};
  }
  const esc = v => String(v).replace(/[&<>"']/g, c => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'}[c]));
  const PX_PER_PT = 4 / 3;
  // A colour made darker or lighter for the shaded parts of some shapes (the side of a cube, the top of a can).
  function shade(hex, kind) {
    if (!/^#[\da-f]{6}$/i.test(hex)) return hex;
    const k = {darken: 0.6, darkenLess: 0.8, lighten: 1.4, lightenLess: 1.2}[kind] ?? 1;
    const c = [1, 3, 5].map(i => parseInt(hex.slice(i, i + 2), 16)).map(v => k <= 1 ? v * k : v + (255 - v) * (k - 1));
    return '#' + c.map(v => Math.round(Math.min(255, Math.max(0, v))).toString(16).padStart(2, '0')).join('');
  }
  // The marker of an arrowhead, sized as Excel's medium heads are: three times the line's width, and on a line thinner
  // than 2pt as on a 2pt line (desktop Excel 2021, measured: the heads of 0.25pt to 2pt lines are all as large). scale:
  // how much larger than three line widths the head is.
  function marker(id, kind, color, scale = 1) {
    const paths = {triangle: 'M0 0L10 5L0 10Z', arrow: 'M0 0L10 5L0 10', stealth: 'M0 0L10 5L0 10L3 5Z', diamond: 'M0 5L5 0L10 5L5 10Z', oval: 'M0 5A5 5 0 1 0 10 5A5 5 0 1 0 0 5Z'};
    const open = kind === 'arrow', size = num(3.5 * scale);
    return `<marker id="${id}" viewBox="-1 -1 12 12" refX="${kind === 'diamond' || kind === 'oval' ? 5 : 9}" refY="5" markerWidth="${size}" markerHeight="${size}" orient="auto-start-reverse">` +
      `<path d="${paths[kind]}" fill="${open ? 'none' : color}" stroke="${color}" stroke-width="${open ? 1.5 : 0}"/></marker>`;
  }
  // Excel's 図形の効果 (desktop Excel 2021): the presets of its 影, 反射, 光彩 and ぼかし galleries, with the values Excel
  // writes for each (measured: the effectLst of every preset). Sizes in pt, angles in degrees (0 right, 90 down), size
  // in %, transparency 0–1. A shadow is one of the presets, as a name or as {preset, color, transparency, size, blur,
  // angle, distance} with the values of 影のオプション changed; sx, sy (%), kx (degrees) and align are the preset's.
  const SHADOWS = {
    outerBottomRight: {label: 'オフセット: 右下', kind: 'outer', blur: 4, distance: 3, angle: 45, align: 'tl', transparency: 0.6},
    outerBottom: {label: 'オフセット: 下', kind: 'outer', blur: 4, distance: 3, angle: 90, align: 't', transparency: 0.6},
    outerBottomLeft: {label: 'オフセット: 左下', kind: 'outer', blur: 4, distance: 3, angle: 135, align: 'tr', transparency: 0.6},
    outerRight: {label: 'オフセット: 右', kind: 'outer', blur: 4, distance: 3, angle: 0, align: 'l', transparency: 0.6},
    outerCenter: {label: 'オフセット: 中央', kind: 'outer', blur: 5, distance: 0, angle: 0, size: 102, align: 'ctr', transparency: 0.6},
    outerLeft: {label: 'オフセット: 左', kind: 'outer', blur: 4, distance: 3, angle: 180, align: 'r', transparency: 0.6},
    outerTopRight: {label: 'オフセット: 右上', kind: 'outer', blur: 4, distance: 3, angle: 315, align: 'bl', transparency: 0.6},
    outerTop: {label: 'オフセット: 上', kind: 'outer', blur: 4, distance: 3, angle: 270, align: 'b', transparency: 0.6},
    outerTopLeft: {label: 'オフセット: 左上', kind: 'outer', blur: 4, distance: 3, angle: 225, align: 'br', transparency: 0.6},
    innerTopLeft: {label: '内側: 左上', kind: 'inner', blur: 5, distance: 4, angle: 225, transparency: 0.5},
    innerTop: {label: '内側: 上', kind: 'inner', blur: 5, distance: 4, angle: 270, transparency: 0.5},
    innerTopRight: {label: '内側: 右上', kind: 'inner', blur: 5, distance: 4, angle: 315, transparency: 0.5},
    innerLeft: {label: '内側: 左', kind: 'inner', blur: 5, distance: 4, angle: 180, transparency: 0.5},
    innerCenter: {label: '内側: 中央', kind: 'inner', blur: 9, distance: 0, angle: 0, transparency: 0},
    innerRight: {label: '内側: 右', kind: 'inner', blur: 5, distance: 4, angle: 0, transparency: 0.5},
    innerBottomLeft: {label: '内側: 左下', kind: 'inner', blur: 5, distance: 4, angle: 135, transparency: 0.5},
    innerBottom: {label: '内側: 下', kind: 'inner', blur: 5, distance: 4, angle: 90, transparency: 0.5},
    innerBottomRight: {label: '内側: 右下', kind: 'inner', blur: 5, distance: 4, angle: 45, transparency: 0.5},
    perspectiveUpperLeft: {label: '透視投影: 左上', kind: 'outer', blur: 6, distance: 0, angle: 225, sy: 23, kx: 20, align: 'br', transparency: 0.8},
    perspectiveUpperRight: {label: '透視投影: 右上', kind: 'outer', blur: 6, distance: 0, angle: 315, sy: 23, kx: -20, align: 'bl', transparency: 0.8},
    perspectiveBelow: {label: '透視投影: 下', kind: 'outer', blur: 12, distance: 25, angle: 90, size: 90, sy: -19, align: 'b', transparency: 0.85},
    perspectiveLowerLeft: {label: '透視投影: 左下', kind: 'outer', blur: 6, distance: 1, angle: 135, sy: -23, kx: 13.34, align: 'br', transparency: 0.8},
    perspectiveLowerRight: {label: '透視投影: 右下', kind: 'outer', blur: 6, distance: 1, angle: 45, sy: -23, kx: -13.34, align: 'bl', transparency: 0.8},
  };
  const SHADOW_FIELDS = ['preset', 'color', 'transparency', 'size', 'blur', 'angle', 'distance'];
  /** A shape's shadow with its preset's values filled in, or null. */
  function shadowOf(v) {
    const o = typeof v === 'string' ? {preset: v} : v, base = o && SHADOWS[o.preset];
    if (!base) return null;
    const out = {color: '#000000', size: 100, ...base, ...o}, k = out.size / (base.size || 100);
    out.sx = (base.size || 100) * k; out.sy = (base.sy ?? base.size ?? 100) * k; out.kx = base.kx || 0; out.align = base.align || 'b';
    return out;
  }
  // 反射: transparency (1 − the alpha at the shape's edge), size (how far it reaches, % of the shape's height),
  // distance (its gap from the shape) and blur.
  const REFLECTIONS = [
    {label: '反射 (弱): 接触', transparency: 0.48, size: 35, distance: 0, blur: 0.5},
    {label: '反射 (中): 接触', transparency: 0.5, size: 55, distance: 0, blur: 0.5},
    {label: '反射 (強): 接触', transparency: 0.5, size: 90, distance: 0, blur: 0.5},
    {label: '反射 (弱): 4 pt オフセット', transparency: 0.5, size: 38.5, distance: 4, blur: 0.5},
    {label: '反射 (中): 4 pt オフセット', transparency: 0.5, size: 55.5, distance: 4, blur: 0.5},
    {label: '反射 (強): 4 pt オフセット', transparency: 0.5, size: 90, distance: 4, blur: 0.5},
    {label: '反射 (弱): 8 pt オフセット', transparency: 0.5, size: 40, distance: 8, blur: 0.5},
    {label: '反射 (中): 8 pt オフセット', transparency: 0.5, size: 55.5, distance: 8, blur: 0.5},
    {label: '反射 (強): 8 pt オフセット', transparency: 0.5, size: 92, distance: 8, blur: 0.5},
  ];
  // 光彩: the theme's accent colours (the Office theme) in four sizes, 60% transparent.
  const GLOW_COLORS = [['#4472c4', '青、アクセント カラー 1'], ['#ed7d31', 'オレンジ、アクセント カラー 2'], ['#a5a5a5', '灰色、アクセント カラー 3'],
    ['#ffc000', 'ゴールド、アクセント カラー 4'], ['#5b9bd5', '青、アクセント カラー 5'], ['#70ad47', '緑、アクセント カラー 6']];
  const GLOW_SIZES = [5, 8, 11, 18];
  const SOFT_EDGES = [1, 2.5, 5, 10, 25, 50];
  const ALIGN = {tl: [0, 0], t: [0.5, 0], tr: [1, 0], l: [0, 0.5], ctr: [0.5, 0.5], r: [1, 0.5], bl: [0, 1], b: [0.5, 1], br: [1, 1]};
  const hexRgb = hex => [1, 3, 5].map(i => parseInt(hex.slice(i, i + 2), 16) / 255);
  /**
   * The matrix that makes a shape's outer shadow from the shape, about its alignment point: skewed by kx, then scaled
   * (Excel: 透視投影: 左上 leans left by a third of the shape's height before it is flattened to 23%).
   */
  function shadowMatrix(o, w, h) {
    const [fx, fy] = ALIGN[o.align] || ALIGN.b, ax = fx * w, ay = fy * h, sx = o.sx / 100, sy = o.sy / 100, k = Math.tan(o.kx * Math.PI / 180);
    return [sx, 0, sx * k, sy, ax - sx * ax - sx * k * ay, ay - sy * ay];
  }
  /**
   * The SVG of a shape's effects, for its form drawn as <g id="{id}-art">: {defs, under (drawn before the form), art
   * (attributes of the form's group), pad: how far they reach out of the box (px)}. rot is the turn the shape is seen
   * at: a shadow falls the same way on the page however the shape is turned, as in Excel (rotWithShape="0").
   * Glow and soft edges blur by a quarter of their size, so that a glow fades out at its size and soft edges have
   * faded in completely at their size from the edge (Excel: 50pt soft edges make an 80 × 50pt shape vanish).
   */
  function effectsSvg(item, w, h, id, rot = 0, text = '') {
    const st = look(item), out = {defs: '', under: '', art: '', pad: 0};
    const sh = shadowOf(st.shadow), glow = st.glow, soft = st.softEdge, refl = st.reflection;
    if (!sh && !glow && !soft && !refl) return out;
    const big = Math.max(w, h), region = p => `filterUnits="userSpaceOnUse" x="${num(-p)}" y="${num(-p)}" width="${num(w + 2 * p)}" height="${num(h + 2 * p)}"`;
    const colorMatrix = (hex, alpha) => { const [r, g, b] = hexRgb(hex); return `<feColorMatrix type="matrix" values="0 0 0 0 ${num(r)} 0 0 0 0 ${num(g)} 0 0 0 0 ${num(b)} 0 0 0 ${num(alpha)} 0"/>`; };
    let pad = 0, inner = '';
    if (refl) {
      // The shape as it is seen (with its text) mirrored under the box it covers on the page, fading out at size % of
      // that box's height: a turned shape's reflection is not turned with it (Excel, rotWithShape="0").
      const a = rot * Math.PI / 180, c = Math.cos(a), s = Math.sin(a), hb = (w * Math.abs(s) + h * Math.abs(c)) / 2, d = (refl.distance || 0) * PX_PER_PT;
      const reach = 2 * hb * (refl.size ?? 50) / 100, blur = (refl.blur || 0) * PX_PER_PT / 2, A = [Math.cos(2 * a), -Math.sin(2 * a), -Math.sin(2 * a), -Math.cos(2 * a)];
      const t = [(2 * hb + d) * s, (2 * hb + d) * c], e = w / 2 - (A[0] * w / 2 + A[2] * h / 2) + t[0], f = h / 2 - (A[1] * w / 2 + A[3] * h / 2) + t[1], y0 = h / 2 + hb + d;
      out.defs += `<linearGradient id="${id}-rg" gradientUnits="userSpaceOnUse" x1="${num(w / 2)}" y1="${num(y0)}" x2="${num(w / 2)}" y2="${num(y0 + Math.max(1, reach))}"` +
        (rot ? ` gradientTransform="rotate(${num(-rot)} ${num(w / 2)} ${num(h / 2)})"` : '') + '>' +
        `<stop offset="0" stop-color="#fff" stop-opacity="${num(1 - (refl.transparency ?? 0.5))}"/><stop offset="1" stop-color="#fff" stop-opacity="0"/></linearGradient>` +
        `<mask id="${id}-rm" maskUnits="userSpaceOnUse" x="${num(-3 * big)}" y="${num(-3 * big)}" width="${num(w + 6 * big)}" height="${num(h + 6 * big)}">` +
        `<rect x="${num(-3 * big)}" y="${num(-3 * big)}" width="${num(w + 6 * big)}" height="${num(h + 6 * big)}" fill="url(#${id}-rg)"/></mask>`;
      if (blur) out.defs += `<filter id="${id}-rb" ${region(3 * big + d)}><feGaussianBlur stdDeviation="${num(blur)}"/></filter>`;
      out.under += `<g mask="url(#${id}-rm)"><g${blur ? ` filter="url(#${id}-rb)"` : ''} transform="matrix(${[...A, e, f].map(num).join(' ')})"><use href="#${id}-art"/>${text}</g></g>`;
      pad = Math.max(pad, d + reach + Math.max(w, h));
    }
    if (sh && sh.kind === 'outer') {
      const a = (sh.angle - rot) * Math.PI / 180, dist = sh.distance * PX_PER_PT, dx = dist * Math.cos(a), dy = dist * Math.sin(a), sigma = sh.blur * PX_PER_PT / 2;
      const m = shadowMatrix(sh, w, h), t = `matrix(${m.map(num).join(' ')})`;
      const corners = [[0, 0], [w, 0], [0, h], [w, h]].map(([x, y]) => mat.apply(m, x, y));
      const reach = Math.max(...corners.flatMap(([x, y]) => [-x, -y, x - w, y - h])) + dist + 3 * sigma;
      out.defs += `<filter id="${id}-sh" ${region(reach + big * 0.1)}>${colorMatrix(sh.color, 1 - sh.transparency)}${sigma ? `<feGaussianBlur stdDeviation="${num(sigma)}"/>` : ''}</filter>`;
      out.under += `<g transform="translate(${num(dx)} ${num(dy)}) ${t}"><use href="#${id}-art" filter="url(#${id}-sh)"/></g>`;
      pad = Math.max(pad, reach);
    }
    if (glow && glow.size > 0) {
      const r = glow.size * PX_PER_PT;
      out.defs += `<filter id="${id}-gl" ${region(r * 2 + 4)}><feMorphology in="SourceAlpha" operator="dilate" radius="${num(r * 0.65)}"/>` +
        `<feGaussianBlur stdDeviation="${num(r / 4)}"/>${colorMatrix(glow.color || '#4472c4', 1 - (glow.transparency ?? 0.6))}</filter>`;
      out.under += `<g filter="url(#${id}-gl)"><use href="#${id}-art"/></g>`;
      pad = Math.max(pad, r * 1.5);
    }
    if (sh && sh.kind === 'inner') {
      // The shadow lies along the edge it is turned to (Excel: 内側: 左上 is angle 225°, dark along the top and left).
      const a = (sh.angle - rot) * Math.PI / 180, dist = sh.distance * PX_PER_PT, sigma = sh.blur * PX_PER_PT / 2;
      inner += `<feComponentTransfer in="SourceAlpha" result="outside"><feFuncA type="table" tableValues="1 0"/></feComponentTransfer>` +
        `<feOffset in="outside" dx="${num(-dist * Math.cos(a))}" dy="${num(-dist * Math.sin(a))}"/>${sigma ? `<feGaussianBlur stdDeviation="${num(sigma)}"/>` : ''}` +
        `${colorMatrix(sh.color, 1 - sh.transparency)}<feComposite in2="SourceAlpha" operator="in" result="inner"/>` +
        `<feMerge result="shaded"><feMergeNode in="SourceGraphic"/><feMergeNode in="inner"/></feMerge>`;
    }
    if (soft && soft > 0) {
      const r = soft * PX_PER_PT;
      inner += `<feMorphology in="SourceAlpha" operator="erode" radius="${num(r / 2)}"/><feGaussianBlur stdDeviation="${num(r / 4)}" result="edge"/>` +
        `<feComposite in="${inner ? 'shaded' : 'SourceGraphic'}" in2="edge" operator="in"/>`;
    }
    if (inner) { out.defs += `<filter id="${id}-in" ${region(big)}>${inner}</filter>`; out.art = ` filter="url(#${id}-in)"`; }
    out.pad = Math.ceil(pad);
    return out;
  }
  /**
   * The SVG of a shape's form: its paths in the shape's fill and line, flipped as the shape is (the text is not part of
   * it). w × h is the drawing size; ids keep marker ids apart when several shapes are on one page.
   */
  function shapeSvgBody(item, w, h, id = 'm') {
    const g = geometry(item.shape, w, h, item.adj || {}), st = look(item);
    if (!g) return {defs: '', body: '', text: {l: 0, t: 0, r: w, b: h}};
    const line = st.line === 'none' ? 'none' : st.line, width = Math.max(0.5, (st.lineWidth || 0) * PX_PER_PT), dash = DASHES[st.lineDash] || '';
    let defs = '', ends = '';
    if (line !== 'none') for (const [k, attr] of [['headEnd', 'marker-start'], ['tailEnd', 'marker-end']]) if (st[k] && st[k] !== 'none' && ENDS.includes(st[k])) {
      defs += marker(id + '-' + k, st[k], line, Math.max(2, st.lineWidth || 0) * PX_PER_PT / width); ends += ` ${attr}="url(#${id}-${k})"`; }
    const flip = item.flipH || item.flipV ? ` transform="translate(${item.flipH ? w : 0} ${item.flipV ? h : 0}) scale(${item.flipH ? -1 : 1} ${item.flipV ? -1 : 1})"` : '';
    let body = `<g${flip}>`;
    for (const p of g.paths) {
      const fill = p.fill === 'none' || st.fill === 'none' ? 'none' : p.fill === 'norm' ? st.fill : shade(st.fill, p.fill);
      body += `<path d="${p.d}" fill="${fill}" stroke="${p.stroke ? line : 'none'}" stroke-width="${num(width)}"${dash && p.stroke ? ` stroke-dasharray="${dash.split(' ').map(v => num(v * width)).join(' ')}"` : ''}` +
        ` stroke-linejoin="round"${p.stroke ? ends : ''}/>`;
    }
    body += '</g>';
    return {defs, body, text: g.text};
  }
  /**
   * The rectangle a shape's text is laid out in, {l, t, r, b} in px from the shape's top left: the definition's text
   * rectangle, which goes with the shape when it is flipped (the shaft of a right arrow flipped to point left is on the
   * right), while the text itself is not mirrored.
   */
  function textRect(item, w, h) {
    const g = geometry(item.shape, w, h, item.adj || {});
    let l = 0, t = 0, r = w, b = h;
    if (g) { l = Math.min(g.text.l, g.text.r); r = Math.max(g.text.l, g.text.r); t = Math.min(g.text.t, g.text.b); b = Math.max(g.text.t, g.text.b); }
    if (item.flipH) [l, r] = [w - r, w - l];
    if (item.flipV) [t, b] = [h - b, h - t];
    return {l, t, r, b};
  }
  /** The text rectangle of a shape inside its margins, as {left, top, width, height} in px. */
  function textBox(item, w, h) {
    const r = textRect(item, w, h);
    return {left: r.l + MARGIN.x, top: r.t + MARGIN.y, width: Math.max(0, r.r - r.l - 2 * MARGIN.x), height: Math.max(0, r.b - r.t - 2 * MARGIN.y)};
  }
  // The width of a text in px as an estimate where nothing can measure it (in Node, for xlsx): a full-width character is
  // as wide as the font size, a half-width one about 0.55 of it. In the page, a canvas measures it instead.
  const estimate = (text, size) => [...text].reduce((n, ch) => n + (/[ -~｡-ﾟ]/.test(ch) ? 0.55 : 1), 0) * size * PX_PER_PT;
  /** The lines of a text wrapped to width px at the font size (pt): by words where there are spaces, else by characters. */
  function wrap(text, width, size, measure = estimate) {
    const lines = [];
    for (const para of String(text).split('\n')) {
      let line = '';
      for (const ch of [...para]) {
        if (line && measure(line + ch, size) > width && width > 0) {
          const space = line.lastIndexOf(' ');
          if (/[ -~]/.test(ch) && space > 0 && /^[ -~]+$/.test(line.slice(space + 1))) { lines.push(line.slice(0, space)); line = line.slice(space + 1) + ch; }
          else { lines.push(line); line = ch === ' ' ? '' : ch; }
        } else line += ch;
      }
      lines.push(line);
    }
    return lines;
  }
  // The line height of a shape's text, as a multiple of the font size: Excel's single spacing for Japanese text
  // (desktop Excel 2021, measured with TextRange2.BoundHeight). A Latin font draws Japanese text in Yu Gothic, and its
  // lines are as far apart as Yu Gothic's.
  const LINE_SPACING = {'Meiryo': 1.95, 'Yu Gothic UI': 1.729, 'MS PGothic': 1.3, 'MS Gothic': 1.3};
  const lineSpacing = font => LINE_SPACING[font] ?? 1.674;
  /** The line height of a shape's text in px. */
  const lineHeight = (size, font) => size * PX_PER_PT * lineSpacing(font);
  /**
   * A shape as a picture of itself (its form and its text), as Excel gets it on the clipboard: an SVG of the box that
   * holds the shape as it is turned, with room for its line and arrowheads. text is what the shape shows (its text,
   * or its link's value), measure the width of a text in px. Returns {svg, w, h}.
   */
  /** A shape's text as SVG <text> in its box (wrapped as the page wraps it), or '' for none. */
  function textSvg(item, w, h, text, measure = estimate) {
    if (!text || isLine(item.shape)) return '';
    const st = look(item), box = textBox(item, w, h), size = st.size, lh = lineHeight(size, st.font), lines = wrap(text, box.width, size, measure);
    const total = lines.length * lh, top = st.valign === 'middle' ? box.top + (box.height - total) / 2 : st.valign === 'bottom' ? box.top + box.height - total : box.top;
    const x = st.align === 'center' ? box.left + box.width / 2 : st.align === 'right' ? box.left + box.width : box.left;
    const anchor = st.align === 'center' ? 'middle' : st.align === 'right' ? 'end' : 'start';
    const deco = [st.underline && 'underline', st.strike && 'line-through'].filter(Boolean).join(' ');
    let out = '<text font-family="' + esc(st.font) + ', Meiryo, sans-serif" font-size="' + num(size * PX_PER_PT) + '" fill="' + st.color + '" text-anchor="' + anchor + '"' +
      (st.bold ? ' font-weight="bold"' : '') + (st.italic ? ' font-style="italic"' : '') + (deco ? ' text-decoration="' + deco + '"' : '') + '>';
    lines.forEach((l, i) => { out += '<tspan x="' + num(x) + '" y="' + num(top + lh * i + (lh + size * PX_PER_PT * 0.75) / 2) + '">' + esc(l) + '</tspan>'; });
    out += '</text>';
    // A shape flipped upside down shows its text upside down (Excel turns it 180° in its box).
    return item.flipV ? '<g transform="rotate(180 ' + num(box.left + box.width / 2) + ' ' + num(box.top + box.height / 2) + ')">' + out + '</g>' : out;
  }
  function shapePicture(item, text = '', measure = estimate) {
    const w = Math.max(0, item.w), h = Math.max(0, item.h), st = look(item), rot = ((item.rot || 0) % 360 + 360) % 360, a = rot * Math.PI / 180, words = textSvg(item, w, h, text, measure);
    const {defs, body} = shapeSvgBody(item, w, h, 's'), fx = effectsSvg(item, w, h, 's', rot, words), pad = Math.ceil(4 + 3 * (st.lineWidth || 0) * PX_PER_PT) + fx.pad;
    const bw = Math.abs(w * Math.cos(a)) + Math.abs(h * Math.sin(a)), bh = Math.abs(w * Math.sin(a)) + Math.abs(h * Math.cos(a));
    const W = Math.max(1, Math.ceil(num(bw) + 2 * pad)), H = Math.max(1, Math.ceil(num(bh) + 2 * pad));
    const out = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ' + W + ' ' + H + '" width="' + W + '" height="' + H + '">' + (defs || fx.defs ? '<defs>' + defs + fx.defs + '</defs>' : '') +
      '<g transform="translate(' + num(W / 2) + ' ' + num(H / 2) + ') rotate(' + num(rot) + ') translate(' + num(-w / 2) + ' ' + num(-h / 2) + ')">' + fx.under + '<g id="s-art"' + fx.art + '>' + body + '</g>' + words;
    return {svg: out + '</g></svg>', w: W, h: H};
  }
  return {DEFS, NAMES, GALLERY, DEFAULT, LINE_DEFAULT, TEXTBOX_DEFAULT, MARGIN, DASHES, ENDS, PX_PER_PT, STUB, has, nameOf, fromGallery, adjustNames, isLine,
    guides, adjustValues, geometry, adjustTo, sites, mat, compose, route, connectorAlong, look, shapeSvgBody, textRect, textBox, lineSpacing, lineHeight, wrap,
    estimate, textSvg, shapePicture, shade, SHADOWS, SHADOW_FIELDS, REFLECTIONS, GLOW_COLORS, GLOW_SIZES, SOFT_EDGES, shadowOf, effectsSvg};
});
