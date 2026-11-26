/* Excel HTML Output — Excel's shapes (図形). The forms come from ECMA-376's preset shape definitions (shape-defs.js),
 * which Excel draws its shapes from: guides computed from the size and the adjust values, paths, the text rectangle and
 * the yellow handles. This file computes them, lists the gallery as Excel's 挿入 → 図形 lists it, and writes a shape as
 * an SVG (for Excel, a shape goes as a picture of itself, as a picture does). No runtime dependencies. */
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
  // The marker of an arrowhead, sized as Excel's medium heads are (about three times the line's width).
  function marker(id, kind, color) {
    const paths = {triangle: 'M0 0L10 5L0 10Z', arrow: 'M0 0L10 5L0 10', stealth: 'M0 0L10 5L0 10L3 5Z', diamond: 'M0 5L5 0L10 5L5 10Z', oval: 'M0 5A5 5 0 1 0 10 5A5 5 0 1 0 0 5Z'};
    const open = kind === 'arrow';
    return `<marker id="${id}" viewBox="-1 -1 12 12" refX="${kind === 'diamond' || kind === 'oval' ? 5 : 9}" refY="5" markerWidth="3.5" markerHeight="3.5" orient="auto-start-reverse">` +
      `<path d="${paths[kind]}" fill="${open ? 'none' : color}" stroke="${color}" stroke-width="${open ? 1.5 : 0}"/></marker>`;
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
      defs += marker(id + '-' + k, st[k], line); ends += ` ${attr}="url(#${id}-${k})"`; }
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
  function shapePicture(item, text = '', measure = estimate) {
    const w = Math.max(0, item.w), h = Math.max(0, item.h), st = look(item), {defs, body} = shapeSvgBody(item, w, h, 's');
    const rot = ((item.rot || 0) % 360 + 360) % 360, a = rot * Math.PI / 180, pad = Math.ceil(4 + 3 * (st.lineWidth || 0) * PX_PER_PT);
    const bw = Math.abs(w * Math.cos(a)) + Math.abs(h * Math.sin(a)), bh = Math.abs(w * Math.sin(a)) + Math.abs(h * Math.cos(a));
    const W = Math.max(1, Math.ceil(num(bw) + 2 * pad)), H = Math.max(1, Math.ceil(num(bh) + 2 * pad));
    let out = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ' + W + ' ' + H + '" width="' + W + '" height="' + H + '">' + (defs ? '<defs>' + defs + '</defs>' : '') +
      '<g transform="translate(' + num(W / 2) + ' ' + num(H / 2) + ') rotate(' + num(rot) + ') translate(' + num(-w / 2) + ' ' + num(-h / 2) + ')">' + body;
    if (text && !isLine(item.shape)) {
      const box = textBox(item, w, h), size = st.size, lh = lineHeight(size, st.font), lines = wrap(text, box.width, size, measure);
      const total = lines.length * lh, top = st.valign === 'middle' ? box.top + (box.height - total) / 2 : st.valign === 'bottom' ? box.top + box.height - total : box.top;
      const x = st.align === 'center' ? box.left + box.width / 2 : st.align === 'right' ? box.left + box.width : box.left;
      const anchor = st.align === 'center' ? 'middle' : st.align === 'right' ? 'end' : 'start';
      const deco = [st.underline && 'underline', st.strike && 'line-through'].filter(Boolean).join(' ');
      out += '<text font-family="' + esc(st.font) + ', Meiryo, sans-serif" font-size="' + num(size * PX_PER_PT) + '" fill="' + st.color + '" text-anchor="' + anchor + '"' +
        (st.bold ? ' font-weight="bold"' : '') + (st.italic ? ' font-style="italic"' : '') + (deco ? ' text-decoration="' + deco + '"' : '') + '>';
      lines.forEach((l, i) => { out += '<tspan x="' + num(x) + '" y="' + num(top + lh * i + (lh + size * PX_PER_PT * 0.75) / 2) + '">' + esc(l) + '</tspan>'; });
      out += '</text>';
    }
    return {svg: out + '</g></svg>', w: W, h: H};
  }
  return {DEFS, NAMES, GALLERY, DEFAULT, LINE_DEFAULT, TEXTBOX_DEFAULT, MARGIN, DASHES, ENDS, PX_PER_PT, has, nameOf, fromGallery, adjustNames, isLine,
    guides, adjustValues, geometry, adjustTo, look, shapeSvgBody, textRect, textBox, lineSpacing, lineHeight, wrap, estimate, shapePicture, shade};
});
