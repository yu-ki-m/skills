/* Excel HTML Output — original implementation, no runtime dependencies. Formulas are read and computed by formulas.js,
 * the forms of Excel's shapes by shapes.js. */
(function(root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./toon.js'), require('./formulas.js'), require('./shapes.js'));
  else root.ExcelHTMLCore = factory(root.ExcelHTMLToon, root.ExcelHTMLFormulas, root.ExcelHTMLShapes);
})(typeof globalThis !== 'undefined' ? globalThis : this, function(TOON, F, S) {
  'use strict';
  const SCHEMA = 'excel-html-workbook/v1';
  // Column widths and row heights as [smallest, largest], in CSS pixels. The largest are Excel's: the widest column
  // and the highest row that Excel can set.
  const SIZE_LIMITS = {colWidth: [24, 2044], rowHeight: [16, 546]};
  // The number formats, as the Japanese Excel names them (¥, [赤]). Besides the first ten, the ones Excel gives typed
  // values (2026/1/5 yyyy/m/d, 1/5 m"月"d"日", 1:30 h:mm, ¥1,000 ¥#,##0;[赤]¥-#,##0, 1e3 0.00E+00, 1 1/2 # ?/?, R8.1.5
  // [$-411]ge.m.d ...), its 通貨 style, and those of its ribbon list (短い日付形式, 長い日付形式, 時刻).
  const FORMATS = ['General','@','0','0.00','#,##0','#,##0.00','0%','0.00%','¥#,##0','yyyy/mm/dd',
    '0.0%','¥#,##0.00','#,##0;[赤]-#,##0','#,##0.00;[赤]-#,##0.00','¥#,##0;[赤]¥-#,##0','¥#,##0.00;[赤]¥-#,##0.00','0.00E+00','# ?/?',
    'yyyy/m/d','yyyy"年"m"月"d"日"','m"月"d"日"','[$-411]ggge"年"m"月"d"日"','[$-411]ge.m.d','yyyy/m/d h:mm','h:mm','h:mm:ss','h:mm AM/PM','h:mm:ss AM/PM','[h]:mm:ss'];
  // Excel's own clipboard spelling of each format (measured on Excel 2021 copy output; the newer ones as Excel writes
  // them in the same HTML: characters escaped, " as \0022, [赤] as [Red] and - after it as \\-).
  const MSO_FORMAT = {'General':'General','@':'"\\@"','0':'0','0.00':'Fixed','#,##0':'"\\#\\,\\#\\#0"','#,##0.00':'Standard',
    '0%':'0%','0.00%':'Percent','¥#,##0':'"\\0022¥\\0022\\#\\,\\#\\#0"','yyyy/mm/dd':'"yyyy\\/mm\\/dd"',
    '0.0%':'"0\\.0%"','¥#,##0.00':'"\\0022¥\\0022\\#\\,\\#\\#0\\.00"','#,##0;[赤]-#,##0':'"\\#\\,\\#\\#0\\;\\[Red\\]\\\\-\\#\\,\\#\\#0"',
    '#,##0.00;[赤]-#,##0.00':'"\\#\\,\\#\\#0\\.00\\;\\[Red\\]\\\\-\\#\\,\\#\\#0\\.00"','¥#,##0;[赤]¥-#,##0':'"\\0022¥\\0022\\#\\,\\#\\#0\\;\\[Red\\]\\0022¥\\0022\\\\-\\#\\,\\#\\#0"',
    '¥#,##0.00;[赤]¥-#,##0.00':'"\\0022¥\\0022\\#\\,\\#\\#0\\.00\\;\\[Red\\]\\0022¥\\0022\\\\-\\#\\,\\#\\#0\\.00"','0.00E+00':'Scientific','# ?/?':'"\\#\\ ?\\/?"',
    // 年, 月 and 日 need no quotes in a format: written bare, they keep the escape \0022 away from a d that would join it.
    'yyyy/m/d':'"yyyy\\/m\\/d"','yyyy"年"m"月"d"日"':'"yyyy年m月d日"','m"月"d"日"':'"m月d日"',
    '[$-411]ggge"年"m"月"d"日"':'"\\[$-411\\]ggge年m月d日"','[$-411]ge.m.d':'"\\[$-411\\]ge\\.m\\.d"',
    'yyyy/m/d h:mm':'"yyyy\\/m\\/d\\ h\\:mm"','h:mm':'"h\\:mm"','h:mm:ss':'"h\\:mm\\:ss"','h:mm AM/PM':'"h\\:mm\\ AM\\/PM"','h:mm:ss AM/PM':'"h\\:mm\\:ss\\ AM\\/PM"','[h]:mm:ss':'"\\[h\\]\\:mm\\:ss"'};
  // Japanese Excel defaults: no fill, vertically centred (the Normal style of ja-JP workbooks).
  const DEFAULT = {font:'Yu Gothic',size:11,bold:false,italic:false,underline:false,strike:false,
    color:'#000000',fill:'none',align:'general',valign:'middle',wrap:false,numFmt:'General',
    borderTop:'none',borderRight:'none',borderBottom:'none',borderLeft:'none',indent:0};
  // Border kinds that Excel can represent, with the clipboard CSS Excel itself writes for them.
  const BORDER_XL = {'0.5px solid':'.5pt hairline','1px solid':'.5pt solid','2px solid':'1.0pt solid','3px solid':'1.5pt solid',
    '1px dashed':'.5pt dashed','2px dashed':'1.0pt dashed','1px dotted':'.5pt dotted','3px double':'2.0pt double'};
  // What a book can hold, besides the style keys of DEFAULT and the formats and borders above. validate takes nothing
  // else and the formulas compute only FUNCTIONS, so a new feature has to be added to these lists, and then
  // tests/xlsx-features.test.mjs asks for its samples written to xlsx and read back (SKILL.md, 実装を変えるとき).
  const CHOICES={align:['general','left','center','right'],valign:['top','middle','bottom']};
  const CELL_TYPES=['s','n','b','f'];
  // The functions the formulas compute (formulas.js): a function taken out of this list is #NAME?.
  const FUNCTIONS=F.FUNCTIONS;
  const FIELDS={book:['schema','id','revision','title','activeSheet','defaultStyle','view','assets','sheets'],
    sheet:['id','name','rows','cols','cells','merges','colWidths','rowHeights','freeze','gridlines','images','shapes','defaultStyle','view'],
    cell:['t','v','f','s','link'],view:['zoom','active','selection','scrollTop','scrollLeft'],freeze:['rows','cols','topRow','leftCol'],
    range:['r1','c1','r2','c2'],image:['id','name','asset','r','c','x','y','w','h','rot','flipH','flipV','bind'],
    shape:['id','name','shape','r','c','x','y','w','h','rot','flipH','flipV','adj','textbox','text','textLink','bind','from','to','s'],
    group:['id','name','group','r','c','x','y','rot','flipH','flipV'],connection:['id','site'],
    shapeStyle:['fill','line','lineWidth','lineDash','headEnd','tailEnd','font','size','bold','italic','underline','strike','color','align','valign','shadow','glow','softEdge','reflection']};
  const clone = value => JSON.parse(JSON.stringify(value));
  // A key of the object itself: toString or constructor, which every object has, are not style keys.
  const own = (o,k) => Object.prototype.hasOwnProperty.call(o,k);
  const esc = value => String(value ?? '').replace(/[&<>"']/g, c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const colName = n => { let out=''; for(n++;n>0;n=Math.floor((n-1)/26)) out=String.fromCharCode(65+(n-1)%26)+out; return out; };
  const addr = (r,c) => colName(c)+(r+1);
  function coord(a) { const m=/^\$?([A-Z]{1,3})\$?([1-9]\d*)$/i.exec(a); if(!m) throw Error('セル番地が不正です: '+a); return [+m[2]-1,[...m[1].toUpperCase()].reduce((n,x)=>n*26+x.charCodeAt(0)-64,0)-1]; }
  const rect = (a,b=a) => ({r1:Math.min(a[0],b[0]),c1:Math.min(a[1],b[1]),r2:Math.max(a[0],b[0]),c2:Math.max(a[1],b[1])});
  function range(s) { const parts=s.toUpperCase().split(':'); if(parts.length>2) throw Error('範囲が不正です'); return rect(coord(parts[0]),coord(parts[1]||parts[0])); }
  const within=(r,c,q)=>r>=q.r1&&r<=q.r2&&c>=q.c1&&c<=q.c2;
  const overlap=(a,b)=>a.r1<=b.r2&&a.r2>=b.r1&&a.c1<=b.c2&&a.c2>=b.c1;
  const same=(a,b)=>a.r1===b.r1&&a.r2===b.r2&&a.c1===b.c1&&a.c2===b.c2;
  const each=(q,fn)=>{for(let r=q.r1;r<=q.r2;r++)for(let c=q.c1;c<=q.c2;c++)fn(r,c);};
  const get=(s,r,c)=>s.cells[addr(r,c)] || {t:'s',v:''};
  const style=(w,s,cell)=>({...DEFAULT,...w.defaultStyle,...s.defaultStyle,...cell.s});
  // The style of merged cell m as it is drawn and copied: its top-left cell's, with the lines of its edges. Excel keeps a
  // line on each cell along an edge (the ribbon writes them so, and so does an xlsx file), while a book written by hand
  // gives the merged cell's lines to its top-left cell (SKILL.md). The right edge takes the line of its first cell (the
  // top-right), the bottom edge that of the bottom-left, and the top-left cell's line where that cell has none.
  function mergeStyle(w,s,m){const st=style(w,s,get(s,m.r1,m.c1)),line=(r,c,k)=>{const v=style(w,s,get(s,r,c))[k];return v!=='none'?v:st[k];};
    return {...st,borderRight:line(m.r1,m.c2,'borderRight'),borderBottom:line(m.r2,m.c1,'borderBottom')};}
  // What a cell needs to hold of style st: the properties that differ from the sheet's default style (undefined when none
  // do), so that a formatted or typed cell does not carry every property (a whole sheet of them made the state text MBs).
  function ownStyle(w,s,st){const base=style(w,s,{}),out={};for(const [k,v] of Object.entries(st||{}))if(own(DEFAULT,k)&&v!==base[k])out[k]=v;return Object.keys(out).length?out:undefined;}
  function mergeAt(s,r,c){return s.merges.find(m=>within(r,c,m));}
  function expanded(s,q){q={...q};let changed=true;while(changed){changed=false;for(const m of s.merges) if(overlap(q,m)){const n=rect([Math.min(q.r1,m.r1),Math.min(q.c1,m.c1)],[Math.max(q.r2,m.r2),Math.max(q.c2,m.c2)]);if(!same(n,q)){q=n;changed=true;}}}return q;}
  // The area a selection covers. As in Excel, whole rows or whole columns (chosen with the headers) stay as chosen:
  // clicking column B selects B alone even where A11:C12 is merged. Any other range takes in every merged cell it
  // touches. A selection of whole rows or columns can therefore hold only part of a merged cell (see splitsMerge).
  const selectionArea=(s,q)=>q.r1===0&&q.r2===s.rows-1||q.c1===0&&q.c2===s.cols-1?q:expanded(s,q);
  const inside=(m,q)=>within(m.r1,m.c1,q)&&within(m.r2,m.c2,q);
  // Whether q holds only part of some merged cell. Excel refuses to cut or clear such a range ("この操作は結合した
  // セルには行えません。", desktop Excel 16.0), and copies it as separate cells.
  const splitsMerge=(s,q)=>s.merges.some(m=>overlap(m,q)&&!inside(m,q));
  // The merged cell at (r,c), if it lies wholly inside q; a merged cell only partly inside q is copied as separate cells.
  const mergeIn=(s,r,c,q)=>{const m=mergeAt(s,r,c);return m&&inside(m,q)?m:undefined;};
  const PICTURE_DATA=/^data:image\/(?:png|jpeg|gif|webp);base64,[A-Za-z0-9+/]+={0,2}$/;
  // An SVG picture is held as the text of the SVG file, not as a data URL, so that Claude can write it in a book and
  // read and mend it in a state text. The page shows it through <img>, where a browser runs no script and loads nothing
  // from outside. The text is checked all the same, because it also goes into state texts and xlsx files, which can be
  // opened elsewhere: no script, event attribute, HTML, or reference outside the SVG (an <image> may hold a png / jpeg /
  // gif / webp data URL). Animation is refused too, since Excel shows SVG pictures still. Excel and the browser parse
  // the SVG as XML and show nothing when it is not well formed, so that is checked here, with where it fails.
  const SVG_NS='http://www.w3.org/2000/svg',XHTML_NS='http://www.w3.org/1999/xhtml',XML_NS='http://www.w3.org/XML/1998/namespace';
  const SVG_REFUSED={script:'スクリプト',handler:'スクリプト',listener:'イベント',foreignObject:'HTMLの埋め込み',iframe:'HTMLの埋め込み',
    embed:'外の内容の埋め込み',object:'外の内容の埋め込み',audio:'音声',video:'動画',canvas:'HTMLの描画領域',animate:'アニメーション',
    animateMotion:'アニメーション',animateTransform:'アニメーション',animateColor:'アニメーション',set:'アニメーション',discard:'アニメーション'};
  const SVG_ENTITY={lt:'<',gt:'>',amp:'&',quot:'"',apos:"'"};
  const isSvg=v=>typeof v==='string'&&v!==''&&!v.startsWith('data:');
  // What the src of the picture's <img> is: a raster data URL as it is, an SVG as a data URL of its text.
  const pictureSrc=v=>isSvg(v)?'data:image/svg+xml;charset=utf-8,'+encodeURIComponent(v):v;
  // The XML text with its character references read, or null where an & does not start one (XML refuses that).
  function xmlText(s){let ok=true;const v=s.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[A-Za-z][A-Za-z0-9]*);|&/g,(m,n)=>{
    if(!n){ok=false;return m;}if(n[0]==='#'){const cp=n[1]==='x'?parseInt(n.slice(2),16):parseInt(n.slice(1),10);if(!(cp>0&&cp<=0x10ffff)){ok=false;return m;}return String.fromCodePoint(cp);}
    if(!own(SVG_ENTITY,n)){ok=false;return m;}return SVG_ENTITY[n];});return ok?v:null;}
  // CSS in a style attribute or a <style> element: references only inside the SVG (url(#id)). Escapes are refused, as
  // \75 rl( would be read as url( by a CSS parser.
  function cssProblem(css){
    if(css.includes('\\'))return 'CSS のエスケープ（\\）は使えない';
    if(/@import/i.test(css))return 'CSS の @import は使えない（SVG の外の CSS は読まない）';
    for(const m of css.matchAll(/url\(\s*(['"]?)\s*([^'")]*)/gi))if(!m[2].trim().startsWith('#'))return 'url('+m[2].trim().slice(0,60)+')（参照は url(#id) のように SVG の中だけにする）';
    if(/expression\s*\(/i.test(css))return 'CSS の expression( は使えない';
    return '';
  }
  // {problem, viewBox, width, height} of an SVG text: problem is '' when the page takes it, else what is wrong and where.
  // width and height are the size of the root <svg> in px when given in px (or without a unit). viewBox is
  // [x, y, width, height] of the root <svg>, or [0, 0, width, height] without one: Chrome and Excel stretch such an SVG
  // to its box from width and height (Chrome 158, desktop Excel 16.0). An SVG with neither has no size or shape.
  function svgInfo(text){
    const out={problem:'',viewBox:null,width:null,height:null},fail=m=>{out.problem=m;return out;};
    if(typeof text!=='string'||!text)return fail('SVG の文字がない');
    if(text.length>15e6)return fail('SVG は1500万文字まで');
    if(/^\s*data:image\/svg\+xml/i.test(text))return fail('SVG は data URL にせず、<svg …> で始まる文字のまま書く');
    const NAME=/[A-Za-z_][-A-Za-z0-9_.]*(?::[A-Za-z_][-A-Za-z0-9_.]*)?/y,SPACE=/\s*/y,EQ=/\s*=\s*/y,short=s=>s.length>60?s.slice(0,60)+'…':s;
    const at=(re,i)=>{re.lastIndex=i;return re.exec(text);};
    const stack=[];let i=0,root=false;
    while(i<text.length){
      const lt=text.indexOf('<',i),chunk=text.slice(i,lt<0?text.length:lt),top=stack[stack.length-1];
      if(chunk){
        if(!top){if(/\S/.test(chunk))return fail(root?'</svg> の後に文字がある':'<svg の前に文字がある');}
        else{const t=xmlText(chunk);if(t===null)return fail('<'+top.name+'> の中の文字の & は &amp; と書く');if(top.css!==null)top.css+=t;}
      }
      if(lt<0)break;
      i=lt;
      if(text.startsWith('<!--',i)){const e=text.indexOf('-->',i+4);if(e<0)return fail('閉じていないコメント（<!-- … -->）');if(text.slice(i+4,e).includes('--'))return fail('コメントの中の --（XMLでは使えない）');i=e+3;continue;}
      if(text.startsWith('<![CDATA[',i)){const e=text.indexOf(']]>',i+9);if(!top||e<0)return fail(top?'閉じていない CDATA':'<svg の外の CDATA');if(top.css!==null)top.css+=text.slice(i+9,e);i=e+3;continue;}
      if(text.startsWith('<?',i)){const e=text.indexOf('?>',i+2),target=(/^<\?([^\s?]*)/.exec(text.slice(i,i+40))||[])[1]||'';if(e<0)return fail('閉じていない処理命令（<? … ?>）');
        if(target!=='xml')return fail('処理命令 <?'+target+' … ?> は使えない');if(i!==0)return fail('XML宣言 <?xml … ?> は文字の先頭に置く（前に空白も置かない）');i=e+2;continue;}
      if(text.startsWith('<!',i)){
        if(root||!text.startsWith('<!DOCTYPE',i))return fail(short(text.slice(i,i+20))+' は使えない');
        let j=i+9,q='';for(;j<text.length;j++){const ch=text[j];if(q){if(ch===q)q='';}else if(ch==='"'||ch==="'")q=ch;else if(ch==='[')return fail('DOCTYPE の中の宣言（[ … ]）は使えない');else if(ch==='>')break;}
        if(j>=text.length)return fail('閉じていない DOCTYPE');i=j+1;continue;}
      if(text[i+1]==='/'){
        const m=at(NAME,i+2);if(!m)return fail('「</」の後に要素の名前がない');let j=i+2+m[0].length;j+=at(SPACE,j)[0].length;
        if(text[j]!=='>')return fail('</'+m[0]+' の閉じかっこ > がない');
        if(!top)return fail('</'+m[0]+'> に対応する開きタグがない');if(top.name!==m[0])return fail('<'+top.name+'> が閉じる前に </'+m[0]+'> がある');
        if(top.css!==null){const p=cssProblem(top.css);if(p)return fail('<style> の '+p);}
        stack.pop();i=j+1;continue;}
      const m=at(NAME,i+1);if(!m)return fail('「<」の後に要素の名前がない（文字の < は &lt; と書く）');
      const name=m[0],attrs=new Map();let j=i+1+name.length,close=false;
      for(;;){
        const sp=at(SPACE,j)[0];j+=sp.length;
        if(text[j]==='>'){j++;break;}
        if(text.startsWith('/>',j)){j+=2;close=true;break;}
        const a=at(NAME,j);if(!a||!sp)return fail('<'+name+'> の属性の書き方（名前="値" を空白で区切る）');j+=a[0].length;
        const eq=at(EQ,j);if(!eq)return fail('<'+name+'> の属性 '+a[0]+' に ="値" がない');j+=eq[0].length;
        const quote=text[j];if(quote!=='"'&&quote!=="'")return fail('<'+name+'> の属性 '+a[0]+' の値を引用符で囲む');
        const e=text.indexOf(quote,j+1);if(e<0)return fail('<'+name+'> の属性 '+a[0]+' の引用符が閉じていない');
        const raw=text.slice(j+1,e);if(raw.includes('<'))return fail('<'+name+'> の属性 '+a[0]+' の値の < は &lt; と書く');
        const value=xmlText(raw);if(value===null)return fail('<'+name+'> の属性 '+a[0]+' の値の & は &amp; と書く');
        if(attrs.has(a[0]))return fail('<'+name+'> に同じ属性 '+a[0]+' が2つある');attrs.set(a[0],value);j=e+1;
      }
      // Namespaces: each element sees the declarations of its own and of the elements around it.
      const ns=new Map(top?top.ns:[['xml',XML_NS]]);
      for(const [k,v] of attrs)if(k==='xmlns')ns.set('',v);else if(k.startsWith('xmlns:'))ns.set(k.slice(6),v);
      const split=q=>{const c=q.indexOf(':');return c<0?['',q]:[q.slice(0,c),q.slice(c+1)];},[prefix,local]=split(name);
      if(prefix&&!ns.has(prefix))return fail('<'+name+'> の接頭辞 '+prefix+': に名前空間の宣言（xmlns:'+prefix+'="…"）がない');
      const uri=ns.get(prefix)??'';
      if(!top){
        if(root)return fail('<svg> の外に2つ目の要素 <'+name+'> がある');
        if(local!=='svg')return fail('いちばん外側の要素が <svg> ではない（<'+name+'>）');
        if(uri!==SVG_NS)return fail('<svg> に xmlns="'+SVG_NS+'" がない');
        root=true;
        for(const k of ['width','height']){const v=/^\s*([0-9]*\.?[0-9]+(?:[eE][-+]?[0-9]+)?)\s*(px)?\s*$/.exec(attrs.get(k)||'');if(v&&+v[1]>0)out[k]=+v[1];}
        const box=attrs.has('viewBox')?attrs.get('viewBox').trim().split(/[\s,]+/).map(Number):out.width&&out.height?[0,0,out.width,out.height]:[];
        if(box.length!==4||!box.every(Number.isFinite)||!(box[2]>0&&box[3]>0))
          return fail(attrs.has('viewBox')?'<svg> の viewBox="'+short(attrs.get('viewBox'))+'"（4つの数で、幅と高さは正の数。例 viewBox="0 0 480 240"）':'<svg> に viewBox がない（例 viewBox="0 0 480 240"。書かないときは width と height を px で書く）');
        out.viewBox=box;
      }
      if(uri===XHTML_NS)return fail('HTMLの要素 <'+name+'> は使えない');
      if(own(SVG_REFUSED,local))return fail('<'+name+'>（'+SVG_REFUSED[local]+'）は使えない');
      for(const [k,v] of attrs){
        if(k==='xmlns'||k.startsWith('xmlns:'))continue;
        const [ap,al]=split(k);
        if(ap&&!ns.has(ap))return fail('<'+name+'> の属性 '+k+' の接頭辞 '+ap+': に名前空間の宣言がない');
        if(/^on/i.test(al))return fail('<'+name+'> のイベントの属性 '+k+' は使えない');
        if(al==='href'||al==='src'){const ref=v.trim();
          if(!ref.startsWith('#')&&!(local==='image'&&PICTURE_DATA.test(ref.replace(/\s+/g,''))))
            return fail('<'+name+'> の '+k+'="'+short(ref)+'"（参照は "#id" のように SVG の中だけにする。<image> には png / jpeg / gif / webp の data URL を書ける）');}
        // Attributes without a prefix (fill, stroke, filter, style …) are read as CSS: checked as the <style> element is.
        // Prefixed ones belong to an editor (inkscape:export-filename …) and are not shown.
        const css=al==='style'||!ap&&(/url\(/i.test(v)||v.includes('\\'))?cssProblem(v):'';
        if(css)return fail('<'+name+'> の '+k+' の '+css);
      }
      if(!close)stack.push({name,ns,css:local==='style'?'':null});
      i=j;
    }
    if(stack.length)return fail('<'+stack[stack.length-1].name+'> が閉じていない');
    if(!root)return fail('<svg> がない');
    return out;
  }
  // A text of an SVG with fn applied to each run of text between its tags (not to tags and their attributes, comments,
  // CDATA, processing instructions, or what a <style> holds). A checked SVG (svgInfo) only.
  function mapSvgText(svg,fn){
    let out='',i=0,style=false;
    while(i<svg.length){
      const lt=svg.indexOf('<',i),text=svg.slice(i,lt<0?svg.length:lt);out+=style?text:fn(text);if(lt<0)break;i=lt;
      let end;
      if(svg.startsWith('<!--',i))end=svg.indexOf('-->',i+4)+3;
      else if(svg.startsWith('<![CDATA[',i))end=svg.indexOf(']]>',i+9)+3;
      else if(svg.startsWith('<?',i))end=svg.indexOf('?>',i+2)+2;
      else{let j=i+1,q='';for(;j<svg.length;j++){const ch=svg[j];if(q){if(ch===q)q='';}else if(ch==='"'||ch==="'")q=ch;else if(ch==='>')break;}end=j+1;
        const m=/^<(\/?)(?:[A-Za-z_][-\w.]*:)?style[\s/>]/.exec(svg.slice(i,i+40));if(m)style=!m[1]&&svg[j-1]!=='/';}
      if(end<=i){out+=svg.slice(i);break;}
      out+=svg.slice(i,end);i=end;
    }
    return out;
  }
  // A picture of an SVG can show values of cells: {{name}} in the text of the SVG stands for what the cell bound to name
  // shows (the picture's bind: {"total": "E10"}, a cell of the same sheet), formatted as in the cell. The SVG itself does
  // not change: the values are put in when it is drawn, so that one SVG can serve pictures bound to other cells, undo
  // keeps working, and the state text keeps the {{name}}. A bound cell deleted with its row or column is "#REF!".
  // Only text is filled in, not attributes or styles. Only Claude writes a bind (in the book); the page offers no way to.
  const BIND_NAME=/^[A-Za-z_][A-Za-z0-9_]*$/,BIND=/\{\{\s*([A-Za-z_][A-Za-z0-9_]*)\s*\}\}/g;
  function bindText(w,s,ref,cache=new Map()){if(ref==='#REF!')return '#REF!';const [r,c]=coord(ref);return display(calculate(w,s,r,c,new Set(),cache),style(w,s,get(s,r,c)).numFmt);}
  function boundSvg(w,s,p,svg,cache=new Map()){
    if(!p.bind||!isSvg(svg))return svg;
    return mapSvgText(svg,t=>t.replace(BIND,(m,name)=>own(p.bind,name)?esc(bindText(w,s,p.bind[name],cache)):m));
  }
  // The text shape p of sheet s shows: the display of the cell it is linked to (textLink, Excel's =A1 in the formula bar,
  // #REF! once the cell is deleted), else its text with each {{name}} of its bind filled in (bind as for pictures).
  function shapeText(w,s,p,cache=new Map()){
    if(p.textLink!==undefined)return bindText(w,s,p.textLink,cache);
    const text=p.text??'';return p.bind?text.replace(BIND,(m,name)=>own(p.bind,name)?bindText(w,s,p.bind[name],cache):m):text;
  }
  const textBindNames=text=>[...new Set([...String(text??'').matchAll(BIND)].map(m=>m[1]))];
  // The {{name}} written in the text of an SVG (svgBindNames), to tell names that have no bind and binds no name uses.
  function svgBindNames(svg){const names=new Set();mapSvgText(svg,t=>{for(const m of t.matchAll(BIND))names.add(m[1]);return t;});return [...names];}
  // What is wrong with the data of a picture ('' when nothing): a png / jpeg / gif / webp data URL, or the text of an SVG.
  function pictureProblem(v){
    if(typeof v!=='string'||!v)return 'png / jpeg / gif / webp の data URL か、SVG の文字';
    if(v.startsWith('data:')){
      if(/^data:image\/svg\+xml/i.test(v))return 'SVG は data URL にせず、<svg …> で始まる文字のまま書く';
      if(!PICTURE_DATA.test(v))return 'png / jpeg / gif / webp の base64 の data URL か、SVG の文字';
      return v.length>15e6?'data URL は1500万文字まで':'';
    }
    const p=svgInfo(v).problem;return p?'SVG: '+p:'';
  }
  // What a style value has to be, or '' when it is one. A wrong value is told with where it was written and what is
  // taken, so that a book written by hand can be mended at once.
  function styleProblem(k,v) {
    const hex=x=>typeof x==='string'&&/^#[\da-f]{6}$/i.test(x);
    if(k==='color') return hex(v)?'':'#rrggbb の6桁の色';
    if(k==='fill') return v==='none'||hex(v)?'':'#rrggbb の6桁の色か none';
    if(k==='font') return typeof v==='string'&&v&&v.length<=100&&!/[<>;{}"\\]/.test(v)?'':'フォント名。100文字まで。< > ; { } " \\ を含まない';
    if(k==='size') return Number.isFinite(v)&&v>=1&&v<=409?'':'1〜409 の数（Excelのフォントサイズ）';
    if(k==='indent') return Number.isInteger(v)&&v>=0&&v<=15?'':'0〜15 の整数';
    if(k==='align'||k==='valign') return CHOICES[k].includes(v)?'':CHOICES[k].join(' / ');
    if(k==='numFmt') return FORMATS.includes(v)?'':FORMATS.join(' / ');
    if(k.startsWith('border')) return v==='none'||typeof v==='string'&&/^\S+ \S+ #[\da-f]{6}$/i.test(v)&&own(BORDER_XL,v.split(' ').slice(0,2).join(' '))?'':
      'none か、線と色（例 1px solid #808080）。線は '+Object.keys(BORDER_XL).join(' / ')+'、色は #rrggbb';
    return typeof v==='boolean'?'':'true / false';
  }
  // What a value of a shape's look (its s) has to be, or '' when it is one. lineWidth is in pt, as Excel gives it; size
  // is the text's font size in pt. The arrowheads are those of Excel's 矢印 menu, the dashes those of its 実線/点線.
  const SHAPE_CHOICES={lineDash:Object.keys(S.DASHES),headEnd:S.ENDS,tailEnd:S.ENDS,align:['left','center','right'],valign:['top','middle','bottom']};
  function shapeStyleProblem(k,v){
    const hex=x=>typeof x==='string'&&/^#[\da-f]{6}$/i.test(x);
    if(k==='fill'||k==='line') return v==='none'||hex(v)?'':'#rrggbb の6桁の色か none';
    if(k==='color') return hex(v)?'':'#rrggbb の6桁の色';
    if(k==='lineWidth') return Number.isFinite(v)&&v>=0.25&&v<=100?'':'0.25〜100 の数（pt）';
    if(k==='size') return Number.isFinite(v)&&v>=1&&v<=400?'':'1〜400 の数（pt）';
    if(k==='font') return styleProblem('font',v);
    if(own(SHAPE_CHOICES,k)) return SHAPE_CHOICES[k].includes(v)?'':SHAPE_CHOICES[k].join(' / ');
    // 図形の効果: a shadow preset (or one with its values changed), a glow, soft edges, a reflection.
    const object=x=>x&&typeof x==='object'&&!Array.isArray(x),range=(x,lo,hi)=>Number.isFinite(x)&&x>=lo&&x<=hi;
    if(k==='shadow'){const o=typeof v==='string'?{preset:v}:v;
      if(!object(o)||!own(S.SHADOWS,o.preset)) return '影のプリセットの名前（'+Object.keys(S.SHADOWS).join(' / ')+'）か、{"preset": 名前, "color", "transparency", "size", "blur", "angle", "distance"}';
      for(const f of Object.keys(o))if(!S.SHADOW_FIELDS.includes(f)) return '影の項目は '+S.SHADOW_FIELDS.join(' / ');
      if(o.color!==undefined&&!hex(o.color)) return '影の color は #rrggbb';
      if(o.transparency!==undefined&&!range(o.transparency,0,1)) return '影の transparency は 0〜1';
      if(o.size!==undefined&&!range(o.size,1,200)) return '影の size は 1〜200（%）';
      if(o.blur!==undefined&&!range(o.blur,0,100)) return '影の blur は 0〜100（pt）';
      if(o.angle!==undefined&&!range(o.angle,0,359.9)) return '影の angle は 0〜359.9（度。0 が右、90 が下）';
      if(o.distance!==undefined&&!range(o.distance,0,200)) return '影の distance は 0〜200（pt）';
      return '';}
    if(k==='glow') return object(v)&&Object.keys(v).every(f=>['color','size','transparency'].includes(f))&&hex(v.color)&&range(v.size,0.5,150)&&(v.transparency===undefined||range(v.transparency,0,1))?'':
      '{"color": "#rrggbb", "size": 0.5〜150（pt）, "transparency": 0〜1}';
    if(k==='softEdge') return range(v,0.5,100)?'':'0.5〜100 の数（pt）';
    if(k==='reflection') return object(v)&&Object.keys(v).every(f=>['transparency','size','distance','blur'].includes(f))&&range(v.size,1,100)&&
      (v.transparency===undefined||range(v.transparency,0,1))&&(v.distance===undefined||range(v.distance,0,100))&&(v.blur===undefined||range(v.blur,0,100))?'':
      '{"transparency": 0〜1, "size": 1〜100（%）, "distance": 0〜100（pt）, "blur": 0〜100（pt）}';
    return typeof v==='boolean'?'':'true / false';
  }
  // A reference to a cell of sheet s, as a bind or a text link holds one: an address ("E10", without $) inside the
  // sheet, or #REF! once the cell has been deleted. Returns what is wrong, or ''.
  function cellRefProblem(s,ref){if(ref==='#REF!')return '';let rc=null;try{rc=coord(ref);}catch(e){}
    return typeof ref==='string'&&rc&&ref===addr(...rc)&&rc[0]<s.rows&&rc[1]<s.cols?'':'同じシートのセルの番地。例 "E10"。シートは'+s.rows+'行・'+s.cols+'列';}

  // ---- Drawing objects: pictures, shapes and groups (図・図形・グループ) ----
  // A sheet's drawing objects lie over its cells from the back to the front: its images (pictures, as books written
  // before shapes kept them), then its shapes, which hold shapes, pictures (an asset) and groups (group: the objects in
  // it, from the back). An object at the top is anchored to a cell (r, c) with an offset (x, y) in px; one in a group
  // has x, y from the group's top left. A group's box is the union of its objects' boxes, as Excel's, and it may be
  // turned and flipped as a whole (rot, flipH, flipV); its size comes from its objects. Coordinates of the sheet here
  // are px from the top left of A1.
  const drawingKind=p=>Array.isArray(p&&p.group)?'group':p&&typeof p.asset==='string'?'picture':'shape';
  const drawings=s=>[...(s.images||[]),...(s.shapes||[])];
  /** Puts list (the objects at the top, from the back) back into s: the pictures at the back stay in images. */
  function setDrawings(s,list){let i=0;while(i<list.length&&drawingKind(list[i])==='picture')i++;
    const images=list.slice(0,i),shapes=list.slice(i);if(images.length)s.images=images;else delete s.images;if(shapes.length)s.shapes=shapes;else delete s.shapes;}
  /** fn(item, group or null, depth) for every drawing object of s, those in groups too, from the back to the front. */
  function eachDrawing(s,fn){const walk=(list,parent,depth)=>{for(const p of list){fn(p,parent,depth);if(drawingKind(p)==='group')walk(p.group,p,depth+1);}};walk(drawings(s),null,0);}
  const isQuarter=rot=>{const r=((rot||0)%360+360)%360;return r>=45&&r<135||r>=225&&r<315;};
  // The box an object takes in its group: its own box, or for one turned by about a quarter (45°–135°, 225°–315°) that
  // box turned by 90° about its centre (desktop Excel: a group's box, as a shape's anchor, measured).
  function boundBox(p,left,top,w,h){if(!isQuarter(p.rot))return {l:left,t:top,r:left+w,b:top+h};const cx=left+w/2,cy=top+h/2;return {l:cx-h/2,t:cy-w/2,r:cx+h/2,b:cy+w/2};}
  /** The box of a group's objects in its own coordinates {l, t, w, h}; for another object, {l: 0, t: 0, w, h}. */
  function drawingSize(p){if(drawingKind(p)!=='group')return {l:0,t:0,w:p.w,h:p.h};let l=Infinity,t=Infinity,r=-Infinity,b=-Infinity;
    for(const c of p.group){const z=drawingSize(c),q=boundBox(c,c.x,c.y,z.w,z.h);l=Math.min(l,q.l);t=Math.min(t,q.t);r=Math.max(r,q.r);b=Math.max(b,q.b);}
    return l===Infinity?{l:0,t:0,w:0,h:0}:{l,t,w:r-l,h:b-t};}
  const round2=v=>Math.round(v*100)/100;
  /**
   * Where every drawing object of s is: a Map from id to {item, parent (its group or null), root (the object at the
   * top it is in), depth, left, top, w, h (its box in its group's box, or on the sheet), origin (the corner of a group's
   * own coordinates), m (the matrix from its box to the sheet), rot, flipH, flipV (as seen on the sheet), cx, cy}.
   */
  function drawingLayout(s){
    const xs=[0],ys=[0];for(let c=0;c<s.cols;c++)xs.push(xs[c]+width(s,c));for(let r=0;r<s.rows;r++)ys.push(ys[r]+height(s,r));
    const L=new Map(),plain={rot:0,flipH:false,flipV:false};
    const visit=(p,parent,root,depth,left,top,pm,pv)=>{const z=drawingSize(p),m=S.mat.mul(pm,S.mat.box(left,top,z.w,z.h,p.rot||0,!!p.flipH,!!p.flipV)),v=S.compose(pv,p),[cx,cy]=S.mat.apply(m,z.w/2,z.h/2);
      L.set(p.id,{item:p,parent,root,depth,left,top,w:z.w,h:z.h,origin:[z.l,z.t],m,rot:v.rot,flipH:v.flipH,flipV:v.flipV,cx,cy});
      if(drawingKind(p)==='group')for(const c of p.group)visit(c,p,root,depth+1,c.x-z.l,c.y-z.t,m,v);};
    for(const p of drawings(s))visit(p,null,p,0,(xs[p.c]??0)+p.x,(ys[p.r]??0)+p.y,S.mat.id,plain);
    L.colX=c=>xs[Math.max(0,Math.min(s.cols,c))];L.rowY=r=>ys[Math.max(0,Math.min(s.rows,r))];
    return L;
  }
  /**
   * Anchors p (an object at the top of s) with its box's top left at (left, top) of the sheet. What stays on the sheet
   * is the box Excel places the object with (boundBox: for one turned by about a quarter, its box turned), so the
   * object's own box may go over the top or left edge: x or y below 0 in the first row or column (Excel reports such a
   * shape's Top below 0). A box past the edge is moved onto the sheet.
   */
  function anchorAt(s,p,left,top){const z=drawingSize(p),b=boundBox(p,left,top,z.w,z.h);left-=Math.min(0,b.l);top-=Math.min(0,b.t);let c=0,x=left,r=0,y=top;
    while(c<s.cols-1&&x>=width(s,c)){x-=width(s,c);c++;}while(r<s.rows-1&&y>=height(s,r)){y-=height(s,r);r++;}
    p.c=c;p.r=r;p.x=round2(Math.min(20000,x));p.y=round2(Math.min(20000,y));}
  /** The box of f's object as seen on the sheet, {l, t, r, b} (or in the coordinates of matrix m given). */
  function seenBox(f,m=f.m){const c=[[0,0],[f.w,0],[0,f.h],[f.w,f.h]].map(([x,y])=>S.mat.apply(m,x,y));
    return {l:Math.min(...c.map(q=>q[0])),t:Math.min(...c.map(q=>q[1])),r:Math.max(...c.map(q=>q[0])),b:Math.max(...c.map(q=>q[1]))};}
  /** The matrix from the box of f's group (the sheet for an object at the top) to the sheet. */
  const parentMatrix=(L,f)=>f.parent?L.get(f.parent.id).m:S.mat.id;
  /** The box of f's object in its group's box, as {l, t, r, b}: what it covers there, turned. */
  const boxInParent=(L,f)=>seenBox(f,S.mat.box(f.left,f.top,f.w,f.h,f.item.rot||0,!!f.item.flipH,!!f.item.flipV));
  /** Excel's name for an object without one: its kind and n, its place among the sheet's objects (図 1, 楕円 3). */
  function defaultDrawingName(p,n){const k=drawingKind(p);return (k==='group'?'グループ化':k==='picture'?'図':p.textbox?'テキスト ボックス':S.nameOf(p.shape))+' '+n;}
  /** The name of each object of s: its own, or the default from its place. A Map from id to name. */
  function drawingNames(s){const out=new Map();let n=0;eachDrawing(s,p=>{n++;out.set(p.id,p.name||defaultDrawingName(p,n));});return out;}
  /** The object with id: {item, parent, list (the array it is in)}, or null. */
  function findDrawing(s,id){let out=null;eachDrawing(s,(p,parent)=>{if(!out&&p.id===id)out={item:p,parent,list:parent?parent.group:(s.images||[]).includes(p)?s.images:s.shapes};});return out;}
  function setOwn(p,k,v){if(v)p[k]=v;else delete p[k];}
  // A group's objects scaled by sx, sy about (ox, oy) of its coordinates; an object turned by a quarter takes them
  // the other way round (desktop Excel: a group widened 1.5 times makes a child turned 90° 1.5 times as tall).
  function scaleDrawing(c,sx,sy,ox,oy){const z=drawingSize(c),[ax,ay]=isQuarter(c.rot)?[sy,sx]:[sx,sy],cx=c.x+z.w/2,cy=c.y+z.h/2;
    if(drawingKind(c)==='group')for(const k of c.group)scaleDrawing(k,ax,ay,z.l,z.t);else{c.w=round2(c.w*ax);c.h=round2(c.h*ay);}
    const n=drawingSize(c);c.x=round2(ox+(cx-ox)*sx-n.w/2);c.y=round2(oy+(cy-oy)*sy-n.h/2);}
  /**
   * Puts objects of s where entries say, each {id, left, top} in its group's box (the sheet for one at the top), with
   * w, h (a group's objects are scaled), rot, flipH, flipV when they change. L is where everything was before. A group
   * whose objects moved takes their box again without moving what did not move, as Excel's.
   */
  function placeDrawings(s,L,entries){const touched=new Map();
    for(const e of entries){const f=L.get(e.id);if(!f)continue;const p=f.item;
      if(e.w!==undefined&&e.h!==undefined){if(drawingKind(p)==='group'){if(f.w&&f.h)for(const c of p.group)scaleDrawing(c,e.w/f.w,e.h/f.h,f.origin[0],f.origin[1]);}else{p.w=round2(e.w);p.h=round2(e.h);}}
      if(e.rot!==undefined)setOwn(p,'rot',((Math.round(e.rot*100)/100)%360+360)%360);if(e.flipH!==undefined)setOwn(p,'flipH',!!e.flipH);if(e.flipV!==undefined)setOwn(p,'flipV',!!e.flipV);
      if(!f.parent)anchorAt(s,p,e.left,e.top);else{const o=L.get(f.parent.id).origin;p.x=round2(e.left+o[0]);p.y=round2(e.top+o[1]);touched.set(f.parent.id,L.get(f.parent.id));}}
    refitGroups(s,L,touched);}
  /** The groups (a Map of their frames in L, where everything was before) take the box of their objects again, the
   * deepest first, without moving what did not move. */
  function refitGroups(s,L,touched){
    while(touched.size){const gf=[...touched.values()].sort((a,b)=>b.depth-a.depth)[0];touched.delete(gf.item.id);const g=gf.item,n=drawingSize(g);
      const lin=S.mat.box(0,0,0,0,g.rot||0,!!g.flipH,!!g.flipV),[dx,dy]=S.mat.vector(lin,n.l+n.w/2-(gf.origin[0]+gf.w/2),n.t+n.h/2-(gf.origin[1]+gf.h/2));
      const left=gf.left+gf.w/2+dx-n.w/2,top=gf.top+gf.h/2+dy-n.h/2;
      for(const c of g.group){c.x=round2(c.x-n.l);c.y=round2(c.y-n.t);}
      if(!gf.parent)anchorAt(s,g,left,top);else{const o=L.get(gf.parent.id).origin;g.x=round2(left+o[0]);g.y=round2(top+o[1]);touched.set(gf.parent.id,L.get(gf.parent.id));}}
  }
  /** Groups the objects ids (in one group, or all at the top) into a new group gid, at the place of the frontmost. */
  function groupDrawings(s,ids,gid){const L=drawingLayout(s),fs=ids.map(id=>L.get(id));
    if(fs.length<2||fs.some(f=>!f)||fs.some(f=>f.parent!==fs[0].parent))throw Error('グループ化する図形は、同じグループの中か、すべてグループの外から2つ以上選ぶ');
    const parent=fs[0].parent,list=parent?parent.group:drawings(s),chosen=new Set(fs.map(f=>f.item)),front=list.filter(p=>chosen.has(p)).pop();
    let l=Infinity,t=Infinity;for(const f of fs){const q=boundBox(f.item,f.left,f.top,f.w,f.h);l=Math.min(l,q.l);t=Math.min(t,q.t);}
    const kids=list.filter(p=>chosen.has(p)).map(p=>{const f=L.get(p.id);delete p.r;delete p.c;p.x=round2(f.left-l);p.y=round2(f.top-t);return p;}),g={id:gid,group:kids};
    if(parent){const o=L.get(parent.id).origin;g.x=round2(l+o[0]);g.y=round2(t+o[1]);}else anchorAt(s,g,l,t);
    const next=list.flatMap(p=>p===front?[g]:chosen.has(p)?[]:[p]);if(parent)parent.group=next;else setDrawings(s,next);return g;}
  /** Takes group gid apart: its objects go where it was, turned and flipped as they were seen. Returns their ids. */
  function ungroupDrawing(s,gid){const L=drawingLayout(s),f=L.get(gid);if(!f||drawingKind(f.item)!=='group')return [];
    const g=f.item,parent=f.parent,list=parent?parent.group:drawings(s),inv=S.mat.inv(parentMatrix(L,f)),o=parent?L.get(parent.id).origin:[0,0];
    for(const c of g.group){const cf=L.get(c.id),[cx,cy]=S.mat.apply(S.mat.mul(inv,cf.m),cf.w/2,cf.h/2),v=S.compose(g,c);
      setOwn(c,'rot',v.rot?round2(v.rot)%360:0);setOwn(c,'flipH',v.flipH);setOwn(c,'flipV',v.flipV);
      if(parent){c.x=round2(cx-cf.w/2+o[0]);c.y=round2(cy-cf.h/2+o[1]);}else anchorAt(s,c,cx-cf.w/2,cy-cf.h/2);}
    const next=list.flatMap(p=>p===g?g.group:[p]);if(parent)parent.group=next;else setDrawings(s,next);return g.group.map(c=>c.id);}
  /** Removes the objects ids from s, and their connections; a group left with one object is taken apart, as in Excel. */
  function removeDrawings(s,ids){const gone=new Set(ids),L=drawingLayout(s),touched=new Map();
    const strip=list=>list.filter(p=>{if(gone.has(p.id))return false;if(drawingKind(p)==='group'){const n=p.group.length;p.group=strip(p.group);if(p.group.length!==n&&p.group.length)touched.set(p.id,L.get(p.id));}return true;});
    setDrawings(s,strip(drawings(s)));refitGroups(s,L,touched);
    for(;;){const lone=[];eachDrawing(s,p=>{if(drawingKind(p)==='group'&&p.group.length<2)lone.push(p.id);});if(!lone.length)break;for(const id of lone){const f=findDrawing(s,id);if(!f)continue;
      if(f.item.group.length)ungroupDrawing(s,id);else{const list=f.parent?f.parent.group:drawings(s);const next=list.filter(p=>p!==f.item);if(f.parent)f.parent.group=next;else setDrawings(s,next);}}}
    unlinkMissing(s);}
  /** Drops the connections of connectors to objects that are gone or have no such site. */
  function unlinkMissing(s){const L=drawingLayout(s);eachDrawing(s,p=>{for(const k of ['from','to'])if(p[k]&&!siteOf(L,p[k]))delete p[k];});}
  /**
   * Moves the objects ids (siblings) forward or back among their siblings: 'front', 'back', 'forward' (past the next
   * object), 'backward'. Returns whether anything moved.
   */
  function reorderDrawings(s,ids,kind){const f=findDrawing(s,ids[0]);if(!f)return false;const list=[...(f.parent?f.parent.group:drawings(s))],chosen=new Set(ids);let next;
    if(kind==='front')next=[...list.filter(p=>!chosen.has(p.id)),...list.filter(p=>chosen.has(p.id))];
    else if(kind==='back')next=[...list.filter(p=>chosen.has(p.id)),...list.filter(p=>!chosen.has(p.id))];
    else{next=[...list];const step=kind==='forward'?1:-1;for(let i=step>0?list.length-2:1;step>0?i>=0:i<list.length;i-=step)if(chosen.has(next[i].id)&&!chosen.has(next[i+step].id))[next[i],next[i+step]]=[next[i+step],next[i]];}
    if(next.every((p,i)=>p===list[i]))return false;if(f.parent)f.parent.group=next;else setDrawings(s,next);return true;}
  /**
   * Aligns the objects ids (siblings) by the boxes they are seen in (desktop Excel: a shape turned 45° is aligned by the
   * box it covers): 'left', 'center', 'right', 'top', 'middle', 'bottom'; or spaces three or more evenly, 'horizontal' or
   * 'vertical', with the outermost staying where they are.
   */
  function alignDrawings(s,ids,kind){const L=drawingLayout(s),fs=ids.map(id=>L.get(id)).filter(Boolean),boxes=fs.map(f=>boxInParent(L,f));if(fs.length<2)return false;
    const l=Math.min(...boxes.map(q=>q.l)),t=Math.min(...boxes.map(q=>q.t)),r=Math.max(...boxes.map(q=>q.r)),b=Math.max(...boxes.map(q=>q.b)),move=[];
    if(kind==='horizontal'||kind==='vertical'){if(fs.length<3)return false;const x=kind==='horizontal',lo=x?'l':'t',hi=x?'r':'b',order=fs.map((f,i)=>({f,q:boxes[i]})).sort((a,c)=>(a.q[lo]+a.q[hi])-(c.q[lo]+c.q[hi]));
      const gap=((x?r-l:b-t)-order.reduce((n,o)=>n+o.q[hi]-o.q[lo],0))/(order.length-1);let at=x?l:t;
      for(const o of order){const d=at-o.q[lo];move.push({id:o.f.item.id,left:o.f.left+(x?d:0),top:o.f.top+(x?0:d)});at+=o.q[hi]-o.q[lo]+gap;}}
    else fs.forEach((f,i)=>{const q=boxes[i],dx=kind==='left'?l-q.l:kind==='right'?r-q.r:kind==='center'?(l+r)/2-(q.l+q.r)/2:0,dy=kind==='top'?t-q.t:kind==='bottom'?b-q.b:kind==='middle'?(t+b)/2-(q.t+q.b)/2:0;move.push({id:f.item.id,left:f.left+dx,top:f.top+dy});});
    placeDrawings(s,L,move);return true;}
  // Connection sites: a picture has those of a rectangle. A connector connects at its ends (from: its start, to: its
  // end) to {id, site} of a shape or picture: site is the index in the shape's list of sites.
  const sitesOf=f=>f&&drawingKind(f.item)!=='group'?S.sites(drawingKind(f.item)==='picture'?'rect':f.item.shape,f.w,f.h,f.item.adj||{}):[];
  /** Site link.site of the object link.id on the sheet: {x, y, ang, box ({l, t, r, b} of the object)}, or null. */
  function siteOf(L,link,m=S.mat.id){const f=L.get(link.id),q=sitesOf(f)[link.site];if(!q)return null;const t=S.mat.mul(m,f.m),[x,y]=S.mat.apply(t,q.x,q.y),a=q.ang*Math.PI/180,[vx,vy]=S.mat.vector(t,Math.cos(a),Math.sin(a));
    return {x,y,ang:Math.atan2(vy,vx)*180/Math.PI,box:seenBox(f,t)};}
  const isConnected=p=>drawingKind(p)==='shape'&&(p.from||p.to);
  /** Connector p routed again between what it connects to, as an entry for placeDrawings (in its group's box). */
  function routeEntry(L,p){const f=L.get(p.id),inv=S.mat.inv(parentMatrix(L,f)),own=S.mat.mul(inv,f.m);
    const end=(link,u,v)=>{const at=link&&siteOf(L,link,inv);if(at)return at;const [x,y]=S.mat.apply(own,u,v);return {x,y,ang:null,box:null};};
    const r=S.route(p.shape,end(p.from,0,0),end(p.to,f.w,f.h));return {id:p.id,left:r.left,top:r.top,w:r.w,h:r.h,rot:r.rot,flipH:r.flipH,flipV:r.flipV,shape:r.shape,adj:r.adj};}
  function applyRoutes(s,L,entries){for(const e of entries){const p=L.get(e.id).item;p.shape=e.shape;if(e.adj)p.adj=e.adj;else delete p.adj;}placeDrawings(s,L,entries);}
  const signature=f=>f?[Math.round(f.cx*100),Math.round(f.cy*100),round2(f.w),round2(f.h),f.rot,f.flipH,f.flipV,f.item.shape,JSON.stringify(f.item.adj||{})].join('|'):'';
  /**
   * Routes again the connectors of s whose connections changed since before (the sheet as it was), or whose connected
   * objects moved, turned or changed form: as Excel does, which also drops the adjust values set by hand.
   */
  function rerouteConnectors(s,before){unlinkMissing(s);const La=drawingLayout(s),Lb=before?drawingLayout(before):new Map(),todo=[];
    eachDrawing(s,p=>{if(!isConnected(p))return;const old=Lb.get(p.id)?.item,links=['from','to'].map(k=>p[k]).filter(Boolean);
      if(!old||JSON.stringify([old.from,old.to])!==JSON.stringify([p.from,p.to])||links.some(k=>signature(La.get(k.id))!==signature(Lb.get(k.id))))todo.push(routeEntry(La,p));});
    if(todo.length)applyRoutes(s,La,todo);return todo.length>0;}
  /** Routes the connectors of book w whose ends are not at the sites they connect to (as a book written by hand has them). */
  function fitConnectors(w){for(const s of w.sheets){const L=drawingLayout(s),todo=[];
    eachDrawing(s,p=>{if(!isConnected(p))return;const f=L.get(p.id),ends=[[p.from,0,0],[p.to,f.w,f.h]];
      if(ends.some(([link,u,v])=>{if(!link)return false;const at=siteOf(L,link);if(!at)return false;const [x,y]=S.mat.apply(f.m,u,v);return Math.hypot(x-at.x,y-at.y)>0.5;}))todo.push(routeEntry(L,p));});
    if(todo.length)applyRoutes(s,L,todo);}return w;}
  // Excel's rules for a sheet name (desktop Excel 16, measured): 1 to 31 characters, none of : \ / ? * [ ], and not
  // beginning or ending with ' (a formula writes a sheet name in '', so Excel refuses those too). Spaces alone are a name.
  const sheetNameInvalid=name=>typeof name!=='string'||!name||name.length>31||/[\\/?*\[\]:]/.test(name)||/^'|'$/.test(name);
  // Two sheet names are the same when they differ only in case or width (a and Ａ, ｶﾞ and ガ, ① and 1, ß and ss:
  // measured); hiragana and katakana differ. NFKC folds a little more than Excel (㍻ and 平成), which can only refuse a
  // name Excel would take, never let two names through that Excel holds the same.
  const sheetKey=name=>String(name).normalize('NFKC').toUpperCase();
  // The view a sheet opens with: its own view; for the sheet that opens first in a book without one, the book's view
  // (older books have one view, of the sheet open). A zoom it lacks is the book's (once one zoom for every sheet), or 100%.
  function sheetView(w,s){const own=s.view||(s.id===w.activeSheet&&w.view)||{};return {...own,zoom:own.zoom??w.view?.zoom??100};}
  // assetsDetached: the editor keeps picture bytes outside the book while editing, so references are not checked then.
  function validate(w,{assetsDetached=false}={}) {
    const fail=m=>{throw Error('ブック形式エラー: '+m);};
    const integer=(n,min,max)=>Number.isInteger(n)&&n>=min&&n<=max;
    // A field the page does not have is refused, as an unknown style key is, rather than kept unseen and lost later.
    const fields=(kind,o,where)=>{for(const k of Object.keys(o))if(!FIELDS[kind].includes(k))fail('未対応の項目 '+where+k);};
    if(!w||typeof w!=='object'||Array.isArray(w)) fail('ブックのオブジェクト');
    if(w.schema!==SCHEMA) fail('schema（"'+SCHEMA+'"）');
    if(typeof w.id!=='string'||!w.id) fail('id（空でない文字）');
    if(typeof w.revision!=='string'||!w.revision) fail('revision（空でない文字。"draft" でよい）');
    fields('book',w,'');
    if(typeof w.title!=='string'||!Array.isArray(w.sheets)||!w.sheets.length||w.sheets.length>30) fail('title（文字）と sheets（1〜30枚のシートの配列）');
    if(w.assets!==undefined){
      if(!w.assets||typeof w.assets!=='object'||Array.isArray(w.assets)) fail('assets');
      for(const [k,v] of Object.entries(w.assets)){const problem=k?pictureProblem(v):'IDが空';if(problem) fail('画像データ '+k+'（'+problem+'）');}
    }
    const ids=new Set(), names=new Set();
    const vs = (st,where) => { if(!st) return; if(typeof st!=='object'||Array.isArray(st)) fail(where+'（書式のオブジェクト）');
      for(const [k,v] of Object.entries(st)) {
        if(!own(DEFAULT,k)) fail('未対応の書式 '+where+'.'+k);
        const problem=styleProblem(k,v); if(problem) fail(where+'.'+k+' '+JSON.stringify(v)+'（'+problem+'）');
      }
    };
    vs(w.defaultStyle,'defaultStyle');
    for(const [si,s] of w.sheets.entries()) {
      const at='sheets['+si+'].';
      if(typeof s.id!=='string'||!s.id||ids.has(s.id)) fail(at+'id（シートごとに違う、空でない文字。重複したsheet id は使えない）'); ids.add(s.id);
      fields('sheet',s,at);
      if(sheetNameInvalid(s.name)||names.has(sheetKey(s.name))) fail(at+'name '+JSON.stringify(s.name)+'（シート名は31文字以内で \\ / ? * [ ] : を含まず、先頭と末尾が \' でなく、ほかのシートと大文字・小文字や全角・半角の違いだけで重ならない）'); names.add(sheetKey(s.name));
      if(!integer(s.rows,1,500)||!integer(s.cols,1,100)) fail(at+'rows と cols（上限500行 / 100列の、1以上の整数）');
      if(!s.cells||typeof s.cells!=='object'||Array.isArray(s.cells)||!Array.isArray(s.merges)) fail(at+'cells（セル番地をキーにしたオブジェクト）と merges（配列）');
      for(const [key,cell] of Object.entries(s.cells)) {
        let r,c;try{[r,c]=coord(key);}catch(e){fail(at+'cells.'+key+'（"A1" のようなセル番地）');}
        if(key!==addr(r,c)) fail(at+'cells.'+key+'（"'+addr(r,c)+'" のように、大文字で $ のない番地）');
        if(r>=s.rows||c>=s.cols) fail(at+'cells.'+key+' 範囲外のセル（シートは'+s.rows+'行・'+s.cols+'列）');
        if(!cell||!CELL_TYPES.includes(cell.t)) fail('型 '+key);
        fields('cell',cell,at+'cells.'+key+'.');
        if(cell.t==='s'&&typeof cell.v!=='string'||cell.t==='n'&&!Number.isFinite(cell.v)||cell.t==='b'&&typeof cell.v!=='boolean') fail(at+'cells.'+key+'.v（t が s なら文字、n なら有限の数、b なら true / false）');
        if(cell.t==='f'&&(typeof cell.f!=='string'||!cell.f.startsWith('='))) fail('数式 '+key);
        if(cell.link && (typeof cell.link!=='string'||!/^(https?:\/\/|mailto:)/i.test(cell.link))) fail('リンクは http(s):// か mailto: で始まるアドレスのみ（'+at+'cells.'+key+'.link）');
        vs(cell.s,at+'cells.'+key+'.s');
      }
      vs(s.defaultStyle,at+'defaultStyle');
      for(const [field,maxLen,min,max] of [['colWidths',s.cols,...SIZE_LIMITS.colWidth],['rowHeights',s.rows,...SIZE_LIMITS.rowHeight]]) {
        if(!Array.isArray(s[field])||s[field].length>maxLen||s[field].some(v=>v!==null&&(!Number.isFinite(v)||v<min||v>max))) fail(at+field+'（'+min+'〜'+max+' のピクセルの数か null を、'+(field==='colWidths'?'列':'行')+'の数まで並べる）');
      }
      for(let i=0;i<s.merges.length;i++){
        const m=s.merges[i]; if(!m||typeof m!=='object'||!integer(m.r1,0,s.rows-1)||!integer(m.r2,m.r1,s.rows-1)||!integer(m.c1,0,s.cols-1)||!integer(m.c2,m.c1,s.cols-1))
          fail(at+'merges['+i+']（{"r1":0,"c1":0,"r2":0,"c2":4} のような、0始まりで両端を含む行と列の番号。シートの中に収める）');
        fields('range',m,at+'merges['+i+'].');
        if(s.merges.slice(0,i).some(x=>overlap(x,m))) fail('結合の重複（'+at+'merges['+i+'] '+addr(m.r1,m.c1)+':'+addr(m.r2,m.c2)+'）');
        each(m,(r,c)=>{if(r===m.r1&&c===m.c1)return;const cell=get(s,r,c);if(cell.t==='f'||cell.v!==''&&cell.v!==undefined)fail('結合セル内の隠れた値 '+addr(r,c));});
      }
      // rows / cols: the frozen rows and columns end before row rows and column cols. topRow / leftCol: where the frozen
      // part starts when Excel froze it while scrolled (the rows above and the columns left of it are not seen while
      // frozen, as in Excel); 0 when left out. A merged cell may lie across the line, as Excel allows.
      if(s.freeze&&(typeof s.freeze!=='object'||!integer(s.freeze.rows,0,s.rows)||!integer(s.freeze.cols,0,s.cols)||s.freeze.topRow!==undefined&&!integer(s.freeze.topRow,0,Math.max(0,s.freeze.rows-1))||s.freeze.leftCol!==undefined&&!integer(s.freeze.leftCol,0,Math.max(0,s.freeze.cols-1))))
        fail(at+'freeze（rows と cols の両方を、0 から行の数・列の数までの整数で書く。固定しない方は 0。topRow・leftCol は固定した部分の一番上の行・左の列で、0 から数えて rows・cols より小さい整数。書かなければ 0）');
      if(s.freeze) fields('freeze',s.freeze,at+'freeze.');
      if(s.gridlines!==undefined&&typeof s.gridlines!=='boolean') fail('gridlines（true / false）');
      // Pictures, shapes and groups are chosen by their ids, so no two of a sheet have the same, also in groups.
      const seen=new Set(),count={pictures:0,all:0},links=[];
      const bindCheck=(p,where,inText)=>{if(p.bind===undefined)return;const bw=where+'.bind';
        if(!p.bind||typeof p.bind!=='object'||Array.isArray(p.bind))fail(bw+'（{"名前": "番地"} のオブジェクト）');
        for(const [name,ref] of Object.entries(p.bind)){
          if(!BIND_NAME.test(name))fail(bw+' の名前 '+JSON.stringify(name)+'（英字か _ で始まる英数字と _。'+inText+'の中では {{'+'名前}} と書く）');
          const problem=cellRefProblem(s,ref);if(problem)fail(bw+'.'+name+' '+JSON.stringify(ref)+'（'+problem+'）');}};
      // An object at the top is anchored to a cell (r, c, and x, y from its top left); one in a group has only x, y,
      // from the group's top left.
      const placeCheck=(p,where,top)=>{
        if(top){if(!integer(p.r,0,s.rows-1)||!integer(p.c,0,s.cols-1)) fail(where+' の r・c（左上を置くセルの行と列。0 から数える）');
          const edge=()=>{try{const z=drawingSize(p);return boundBox(p,p.x,p.y,z.w,z.h);}catch(e){return null;}},out=p.x<0||p.y<0?edge():null;
          if(![p.x,p.y].every(v=>Number.isFinite(v)&&v>=-20000&&v<=20000)||p.x<0&&(p.c!==0||!(out?.l>=-0.01))||p.y<0&&(p.r!==0||!(out?.t>=-0.01))) fail(where+' の x・y（そのセルの左上からの位置。0〜20000 px。1行目・A列では、Excelが置く箱（45°〜135°回したものは回した後の箱）がシートの中にあれば、負でもよい）');}
        else{if(p.r!==undefined||p.c!==undefined) fail(where+' の r・c（グループの中の図形には書かない。x・y がグループの左上からの位置）');
          if(![p.x,p.y].every(v=>Number.isFinite(v)&&v>=-20000&&v<=20000)) fail(where+' の x・y（グループの左上からの位置。px）');}
        if(p.rot!==undefined&&!(Number.isFinite(p.rot)&&p.rot>=0&&p.rot<360)) fail(where+'.rot（右回りの角度。0 以上 360 未満）');
        for(const k of ['flipH','flipV'])if(p[k]!==undefined&&typeof p[k]!=='boolean') fail(where+'.'+k+'（true / false）');};
      const drawingCheck=(p,where,top,depth)=>{
        if(!p||typeof p!=='object'||Array.isArray(p)) fail(where+'（図形・画像・グループのオブジェクト）');
        const kind=drawingKind(p);count.all++;
        if(typeof p.id!=='string'||!p.id||seen.has(p.id)) fail(where+'.id（空でない文字。同じシートの画像・図形・グループと重ならない）');
        seen.add(p.id);
        if(p.name!==undefined&&!(typeof p.name==='string'&&p.name.trim()&&p.name.length<=255)) fail(where+'.name（名前。1〜255文字）');
        if(kind==='group'){
          fields('group',p,where+'.');placeCheck(p,where,top);
          if(p.group.length<2) fail(where+'.group（グループには図形や画像を2つ以上入れる）');
          if(depth>=16) fail(where+'（グループの入れ子は16段まで）');
          p.group.forEach((c,i)=>drawingCheck(c,where+'.group['+i+']',false,depth+1));return;}
        if(kind==='picture'){count.pictures++;
          fields('image',p,where+'.');placeCheck(p,'画像 '+where,top);
          if(!p.asset||![p.w,p.h].every(v=>Number.isFinite(v)&&v>=0&&v<=10000)) fail('画像 '+p.id+'（asset と、0〜10000 px の w・h）');
          if(!assetsDetached&&!(w.assets&&Object.prototype.hasOwnProperty.call(w.assets,p.asset))) fail('画像の中身がありません '+p.id);
          bindCheck(p,where,'SVG ');
          if(p.bind!==undefined&&!assetsDetached&&!isSvg(w.assets[p.asset]))fail(where+'.bind（bind は SVG の画像にだけ書ける）');
          return;}
        fields('shape',p,where+'.');
        if(!S.has(p.shape)) fail(where+'.shape '+JSON.stringify(p.shape)+'（Excel の図形の名前。例 "rect" "roundRect" "ellipse" "rightArrow" "wedgeRectCallout"）');
        placeCheck(p,where,top);
        if(![p.w,p.h].every(v=>Number.isFinite(v)&&v>=0&&v<=10000)) fail(where+' の w・h（幅と高さ。0〜10000 px）');
        if(p.textbox!==undefined&&typeof p.textbox!=='boolean') fail(where+'.textbox（true / false）');
        if(p.adj!==undefined){const names=S.adjustNames(p.shape);
          if(!p.adj||typeof p.adj!=='object'||Array.isArray(p.adj)) fail(where+'.adj（{"adj": 25000} のような、調整の名前と値のオブジェクト）');
          for(const [n,v] of Object.entries(p.adj))if(!names.includes(n)||!Number.isFinite(v)||Math.abs(v)>2147483647)
            fail(where+'.adj.'+n+'（'+(names.length?'この図形の調整は '+names.join(' / ')+'。値は数':'この図形には調整がない')+'）');}
        if(p.text!==undefined&&(typeof p.text!=='string'||p.text.length>32767)) fail(where+'.text（図形の文字。32,767文字まで）');
        if(p.textLink!==undefined){const problem=cellRefProblem(s,p.textLink);if(problem)fail(where+'.textLink '+JSON.stringify(p.textLink)+'（'+problem+'）');}
        if((p.text!==undefined||p.textLink!==undefined)&&S.isLine(p.shape)) fail(where+'（線 "'+p.shape+'" には文字を書けない）');
        bindCheck(p,where,'text ');
        for(const k of ['from','to'])if(p[k]!==undefined){
          if(!S.isLine(p.shape)) fail(where+'.'+k+'（つなぐのはコネクタ（線）だけ）');
          if(!p[k]||typeof p[k]!=='object'||Array.isArray(p[k])) fail(where+'.'+k+'（{"id": "つなぐ図形の id", "site": 接続点の番号}）');
          fields('connection',p[k],where+'.'+k+'.');links.push([where+'.'+k,p[k],p.id]);}
        if(p.s!==undefined){
          if(!p.s||typeof p.s!=='object'||Array.isArray(p.s)) fail(where+'.s（図形の見た目のオブジェクト）');
          fields('shapeStyle',p.s,where+'.s.');
          for(const [k,v] of Object.entries(p.s)){const problem=shapeStyleProblem(k,v);if(problem)fail(where+'.s.'+k+' '+JSON.stringify(v)+'（'+problem+'）');}}};
      if(s.images!==undefined){
        if(!Array.isArray(s.images)) fail(at+'images（画像の配列）');
        s.images.forEach((p,i)=>{if(drawingKind(p)!=='picture')fail(at+'images['+i+']（images には画像だけを書く。図形とグループは shapes に書く）');drawingCheck(p,at+'images['+i+']',true,0);});}
      if(s.shapes!==undefined){
        if(!Array.isArray(s.shapes)) fail(at+'shapes（図形・画像・グループの配列）');
        s.shapes.forEach((p,i)=>drawingCheck(p,at+'shapes['+i+']',true,0));}
      if(count.pictures>100) fail(at+'の画像（1シート100枚まで）');
      if(count.all>1000) fail(at+'の図形（1シート1000個まで。グループとその中の図形・画像も数える）');
      // A connection names a shape or picture of the sheet and one of its connection sites.
      if(links.length){const L=drawingLayout(s);for(const [where,link,own] of links){const f=L.get(link.id),kind=f&&drawingKind(f.item),n=f?sitesOf(f).length:0;
        if(typeof link.id!=='string'||!f||kind==='group'||link.id===own) fail(where+'.id '+JSON.stringify(link.id)+'（つなぐ図形か画像の id。同じシートにあり、グループとコネクタ自身は除く）');
        if(!n||!integer(link.site,0,n-1)) fail(where+'.site '+JSON.stringify(link.site)+'（'+(n?'0〜'+(n-1)+' の接続点の番号':'この図形には接続点がない')+'）');}}
    }
    if(!ids.has(w.activeSheet)) fail('activeSheet '+JSON.stringify(w.activeSheet)+'（最初に開くシートの id。'+[...ids].join(' / ')+' のどれか）');
    // The view of the sheet that opens first (book view, as older books have it) and of each sheet (sheet view): the zoom
    // (50–200%), the active cell and the selection inside the sheet, the scroll (px). A sheet's view stands for the
    // book's (sheetView), so its zoom may be left out.
    const viewCheck=(v,s,where,zoomNeeded)=>{
      if(!v||typeof v!=='object'||Array.isArray(v)) fail(where.slice(0,-1)+'（{"zoom": 100} のような表示のオブジェクト）');
      fields('view',v,where);
      if((zoomNeeded||v.zoom!==undefined)&&!(Number.isFinite(v.zoom)&&v.zoom>=50&&v.zoom<=200)) fail(where+'zoom（倍率。50〜200 の数）');
      if(v.active!==undefined&&(!Array.isArray(v.active)||v.active.length!==2||!integer(v.active[0],0,s.rows-1)||!integer(v.active[1],0,s.cols-1))) fail(where+'active（アクティブセルの [行, 列]。0 から数え、シートの中）');
      if(v.selection!==undefined){const q=v.selection;if(!q||!integer(q.r1,0,s.rows-1)||!integer(q.r2,q.r1,s.rows-1)||!integer(q.c1,0,s.cols-1)||!integer(q.c2,q.c1,s.cols-1)) fail(where+'selection（{"r1": 0, "c1": 0, "r2": 0, "c2": 0} のような、シートの中の範囲）');fields('range',q,where+'selection.');}
      for(const key of ['scrollTop','scrollLeft'])if(v[key]!==undefined&&(!Number.isFinite(v[key])||v[key]<0)) fail(where+key+'（スクロールの位置。0 以上の px）');};
    if(w.view) viewCheck(w.view,w.sheets.find(s=>s.id===w.activeSheet),'view.',true);
    w.sheets.forEach((s,i)=>{if(s.view!==undefined) viewCheck(s.view,s,'sheets['+i+'].view.',false);});
    return w;
  }
  // The shorthand of a book written by hand (build.py --input), made into the cells it stands for, as if each had been
  // written in cells. values: rows of values from the cell at. formulas: a formula copied over a range, its relative
  // references moved as Excel moves them. styles: styles laid over ranges in the order written, over the style a cell
  // gives itself; as Excel keeps one line per cell edge, a line laid on one side of an edge is laid on the other side
  // too where that side has another line, and a merged cell is one block. cells, merges, rowHeights and colWidths may be
  // left out, and a merged cell may be written as a range ("A1:E1"). A value written twice, a range outside the sheet or
  // cutting a merged cell, a line laid on a part of the edge of a merged cell that has another line there (its edge is
  // one line), and a wrong entry or style value are refused with where they are; the rest is left for validate.
  // note(text) hears of texts that read as numbers or dates, which SUM leaves out. The book given is not changed.
  function expand(w,note=()=>{}) {
    const fail=m=>{throw Error('ブック形式エラー: '+m);};
    if(!w||typeof w!=='object'||!Array.isArray(w.sheets)) return w;
    const numberLike=[],dateLike=[];
    const out={...w,sheets:w.sheets.map((sheet,si)=>{
      if(!sheet||typeof sheet!=='object'||Array.isArray(sheet)) return sheet;
      const {values,formulas,styles,...s}=sheet,at='sheets['+si+'].',size='（'+s.rows+'行・'+s.cols+'列）';
      if(Array.isArray(s.rows)) fail(at+'rows は行の数（値の行は values の rows に書く）');
      for(const k of ['merges','rowHeights','colWidths']) if(s[k]===undefined) s[k]=[];
      if(s.cells===undefined) s.cells={};
      // A merged cell may be written as a range ("A1:E1"), as the ranges of values, formulas and styles are.
      if(Array.isArray(s.merges)&&s.merges.some(m=>typeof m==='string')) s.merges=s.merges.map((m,i)=>{
        if(typeof m!=='string') return m;
        let q=null;try{q=range(m);}catch(e){}
        if(!q) fail(at+'merges['+i+'] '+JSON.stringify(m)+'（"A1:E1" のような範囲）');
        if(Number.isInteger(s.rows)&&Number.isInteger(s.cols)&&!(q.r2<s.rows&&q.c2<s.cols)) fail(at+'merges['+i+'] '+m+' がシートの外です'+size);
        return q;});
      if(values===undefined&&formulas===undefined&&styles===undefined) return s;
      if(!s.cells||typeof s.cells!=='object'||Array.isArray(s.cells)||!Array.isArray(s.merges)||!Number.isInteger(s.rows)||!Number.isInteger(s.cols)) return s;
      const cells={...s.cells},given=new Map(),texts=[];
      // A cell holding only a style (empty text) can take a value; it keeps its style and link.
      const valueless=cell=>!!cell&&cell.t==='s'&&(cell.v===''||cell.v===undefined)&&cell.f===undefined;
      for(const [a,cell] of Object.entries(cells)) if(!valueless(cell)) given.set(a,'cells');
      const onSheet=(r,c)=>r<s.rows&&c<s.cols;
      const keys=(o,allowed,where)=>{for(const k of Object.keys(o)) if(!allowed.includes(k)) fail('未対応の項目 '+where+'.'+k);};
      const entry=(x,where,shape)=>{if(!x||typeof x!=='object'||Array.isArray(x)) fail(where+'（'+shape+'）');return x;};
      const list=(x,name)=>{if(x===undefined) return [];if(!Array.isArray(x)) fail(at+name+'（配列）');return x;};
      const area=(text,where)=>{let q=null;try{if(typeof text==='string') q=range(text);}catch(e){}
        if(!q) fail(where+'（"A1:C3" のような範囲）');if(!onSheet(q.r2,q.c2)) fail(where+' '+text+' がシートの外です'+size);return q;};
      const put=(a,cell,where)=>{if(given.has(a)) fail('sheets['+si+'] の '+a+' に値を2回書いています（'+given.get(a)+' と '+where+'）');given.set(a,where);
        const old=cells[a];if(!valueless(old)){cells[a]=cell;return;}
        const merged={...cell};if(old.link!==undefined&&merged.link===undefined) merged.link=old.link;
        if(old.s!==undefined) merged.s={...old.s,...cell.s};cells[a]=merged;};
      list(values,'values').forEach((block,i)=>{
        const where=at+'values['+i+']';entry(block,where,'{"at": "A3", "rows": [[…], …]}');keys(block,['at','rows'],where);
        let r0,c0;try{[r0,c0]=coord(String(block.at));}catch(e){fail(where+'.at（"A3" のようなセル番地）');}
        if(!onSheet(r0,c0)) fail(where+'.at '+block.at+' がシートの外です'+size);
        if(!Array.isArray(block.rows)) fail(where+'.rows（行の配列）');
        block.rows.forEach((row,ri)=>{
          if(!Array.isArray(row)) fail(where+'.rows['+ri+']（値の配列）');
          row.forEach((x,ci)=>{
            if(x===null||x==='') return;
            const r=r0+ri,c=c0+ci,a=addr(r,c),here=where+'.rows['+ri+']['+ci+']';
            if(!onSheet(r,c)) fail(here+' '+a+' がシートの外です'+size);
            let cell;
            if(typeof x==='string'){cell=x.startsWith('=')?{t:'f',f:x}:{t:'s',v:x};const kind=cell.t==='s'&&textKind(x);if(kind) texts.push([a,x,kind]);}
            else if(typeof x==='number') cell={t:'n',v:x};
            else if(typeof x==='boolean') cell={t:'b',v:x};
            else if(x&&typeof x==='object'&&!Array.isArray(x)){if(!CELL_TYPES.includes(x.t)) fail(here+'（セルのオブジェクトには t（s / n / b / f）を書く）');cell=clone(x);}
            else fail(here+'（文字・数値・true / false・null・セルのオブジェクト）');
            put(a,cell,'values['+i+']');
          });
        });
      });
      list(formulas,'formulas').forEach((e,i)=>{
        const where=at+'formulas['+i+']';entry(e,where,'{"range": "E4:E20", "f": "=C4*D4"}');keys(e,['range','f'],where);
        const q=area(e.range,where+'.range');
        if(typeof e.f!=='string'||!e.f.startsWith('=')) fail(where+'.f（= で始まる式）');
        each(q,(r,c)=>put(addr(r,c),{t:'f',f:r===q.r1&&c===q.c1?e.f:shiftFormula(e.f,r-q.r1,c-q.c1)},'formulas['+i+']'));
      });
      const entries=list(styles,'styles').map((e,i)=>{
        const where=at+'styles['+i+']';entry(e,where,'{"range": "A3:H20", "s": {…}}');keys(e,['range','s'],where);
        const q=area(e.range,where+'.range');entry(e.s,where+'.s','書式のオブジェクト');
        for(const [k,v] of Object.entries(e.s)){
          if(!own(DEFAULT,k)) fail('未対応の書式 '+where+'.s.'+k);
          const problem=styleProblem(k,v);if(problem) fail(where+'.s.'+k+' '+JSON.stringify(v)+'（'+problem+'）');
        }
        for(const m of s.merges) if(overlap(m,q)&&!inside(m,q))
          fail(where+'.range '+e.range+' は結合セル '+addr(m.r1,m.c1)+':'+addr(m.r2,m.c2)+' の一部だけを含みます。結合セル全体を含む範囲にするか、範囲から外してください');
        return {q,st:e.s,where,text:e.range};
      });
      if(entries.length){
        const blocks=new Map();for(const m of s.merges) each(m,(r,c)=>blocks.set(addr(r,c),m));
        const holder=(r,c)=>{const m=blocks.get(addr(r,c));return m?addr(m.r1,m.c1):addr(r,c);};
        const base={...DEFAULT,...w.defaultStyle,...s.defaultStyle};
        const now=new Map(),styleOf=a=>{if(!now.has(a)) now.set(a,{...(cells[a]&&cells[a].s)});return now.get(a);};
        // Each side, with the side of the neighbouring cell on the same edge, the way to that neighbour, and the names
        // of the two sides.
        const SIDE={borderTop:['borderBottom',-1,0,'上','下'],borderBottom:['borderTop',1,0,'下','上'],borderLeft:['borderRight',0,-1,'左','右'],borderRight:['borderLeft',0,1,'右','左']};
        // The edge of a merged cell is one line. A line laid from a part of it changes it beyond the range, unless the
        // styles lay the same line on the whole edge (in one range or in several) or on the merged cell itself.
        // pending: edges of merged cells changed so, checked once all the styles lie; written: sides the styles give.
        const pending=new Map(),written=new Map();
        for(const {q,st,where,text} of entries){
          const held=[];each(q,(r,c)=>{const m=blocks.get(addr(r,c));if(!m||m.r1===r&&m.c1===c) held.push(m||{r1:r,c1:c,r2:r,c2:c});});
          for(const b of held){
            const a=addr(b.r1,b.c1);Object.assign(styleOf(a),st);
            for(const k of Object.keys(st)) if(own(SIDE,k)){written.set(a+'|'+k,st[k]);pending.delete(a+'|'+k);}
          }
          for(const [k,line] of Object.entries(st)){
            if(!own(SIDE,k)) continue;const [opp,dr,dc,mine,theirs]=SIDE[k];
            for(const b of held){
              const next=[];
              if(dr){const r=dr<0?b.r1-1:b.r2+1;if(r>=0&&r<s.rows) for(let c=b.c1;c<=b.c2;c++) next.push([r,c]);}
              else{const c=dc<0?b.c1-1:b.c2+1;if(c>=0&&c<s.cols) for(let r=b.r1;r<=b.r2;r++) next.push([r,c]);}
              for(const [r,c] of next){
                if(within(r,c,q)&&own(st,opp)) continue; // the entry gives that side itself
                const side=styleOf(holder(r,c)),there=side[opp]??base[opp];
                if(there==='none'||String(there).toLowerCase()===String(line).toLowerCase()) continue;
                const m=blocks.get(addr(r,c));
                if(m){const facing=dr?{r1:dr>0?m.r1-1:m.r2+1,c1:m.c1,r2:dr>0?m.r1-1:m.r2+1,c2:m.c2}:{r1:m.r1,c1:dc>0?m.c1-1:m.c2+1,r2:m.r2,c2:dc>0?m.c1-1:m.c2+1};
                  pending.set(addr(m.r1,m.c1)+'|'+opp,{m,k,opp,facing,where,text,mine,theirs});}
                side[opp]=line;
              }
            }
          }
        }
        for(const {m,k,opp,facing,where,text,mine,theirs} of pending.values()){
          const line=String(styleOf(addr(m.r1,m.c1))[opp]).toLowerCase();let whole=true;
          each(facing,(r,c)=>{if(String(written.get(holder(r,c)+'|'+k)).toLowerCase()!==line)whole=false;});
          if(!whole) fail(where+'.range '+text+' の'+mine+'の線は、結合セル '+addr(m.r1,m.c1)+':'+addr(m.r2,m.c2)+' の'+theirs+
            'の辺の一部にしか接しません。結合セルの辺は1本の線なので、'+addr(facing.r1,facing.c1)+':'+addr(facing.r2,facing.c2)+' のように辺全体に引いてください');
        }
        for(const [a,st] of now){if(!Object.keys(st).length) continue;const cell=cells[a]?{...cells[a]}:{t:'s',v:''};cell.s=st;cells[a]=cell;}
      }
      for(const [a,x,kind] of texts) if(style(w,s,cells[a]).numFmt!=='@') (kind==='date'?dateLike:numberLike).push(s.name+'!'+a+' '+JSON.stringify(x));
      return {...s,cells};
    })};
    const first=list=>list.slice(0,5).join('、')+(list.length>5?'、ほか'+(list.length-5)+'件':'');
    if(numberLike.length) note('数値に見える文字列が、文字のセルになります（SUM などの計算に入りません）: '+first(numberLike)+
      '。計算する値なら引用符を外して数値で書き、番号のように文字のままにするなら numFmt "@" を付けてください。');
    if(dateLike.length) note('日付や時刻に見える文字列が、文字のセルになります: '+first(dateLike)+
      '。日付として計算するなら、シリアル値（2026/1/2 は 46024）に numFmt "yyyy/mm/dd" を付けて書いてください。文字のままにするなら numFmt "@" を付けてください。');
    return out;
  }
  // What a book holds that Excel cannot take, or that the page and Excel show differently, found from the book alone
  // (build.py tells of it, since Excel is not asked each time), each as the cell and what it is:
  //   limits: texts and formulas longer than Excel takes;
  //   unreadable: formulas the page cannot read (a name, another sheet, an unclosed bracket...), #NAME? or #VALUE! on
  //     the screen and a text in an xlsx file;
  //   uncomputable: formulas with a function the page does not have, a reference outside the rows and cols of the
  //     sheet (also where SUMIF or AVERAGEIF stretches its sum range), or a circular reference (0 here, and in Excel
  //     unless it computes iteratively): Excel may compute them, also when IFERROR hides the page's error;
  //   dependent: formulas that are #NAME? or #REF! only because a cell they read is the same error;
  //   errors: the other #NAME? and #REF! formulas (INDEX beyond its range, =#REF!), errors in Excel too;
  //   textFormulas: formulas in cells formatted as text, which become text once edited;
  //   svgShapes: SVG pictures shown in a box of another shape than their viewBox: the browser keeps the shape and leaves
  //     margins (preserveAspectRatio), while Excel stretches the picture to the box (desktop Excel 16.0);
  //   svgBinds: {{name}} in an SVG without a bind of the picture, binds no {{name}} uses, and bound cells deleted;
  //   shapeBinds: the same for the text of shapes, and text links to deleted cells.
  function cautions(w) {
    const limits=[],unreadable=[],uncomputable=[],dependent=[],errors=[],textFormulas=[],svgShapes=[],svgBinds=[],shapeBinds=[],count=n=>n.toLocaleString('en-US');
    for(const s of w.sheets)eachDrawing(s,p=>{if(drawingKind(p)!=='shape')return;const at=s.name+'!'+p.id,names=p.textLink===undefined?textBindNames(p.text):[],bound=Object.keys(p.bind||{});
      for(const n of names)if(!bound.includes(n))shapeBinds.push(at+' の {{'+n+'}}（bind にないので、{{'+n+'}} のまま表示される）');
      for(const n of bound)if(!names.includes(n))shapeBinds.push(at+' の bind の '+n+'（'+(p.textLink===undefined?'text の中に {{'+n+'}} がない':'textLink があるので、text と bind は使われない')+'）');
      for(const [n,ref] of Object.entries(p.bind||{}))if(ref==='#REF!')shapeBinds.push(at+' の bind の '+n+'（結んだセルが削除されたので #REF! と表示される）');
      if(p.textLink==='#REF!')shapeBinds.push(at+' の textLink（結んだセルが削除されたので #REF! と表示される）');});
    for(const s of w.sheets)eachDrawing(s,p=>{if(drawingKind(p)!=='picture')return;const v=w.assets?.[p.asset];if(!isSvg(v))return;const box=svgInfo(v).viewBox;
      if(box&&Math.abs(p.w/p.h-box[2]/box[3])>box[2]/box[3]*0.02)svgShapes.push(s.name+'!'+p.id+'（w×h が '+p.w+'×'+p.h+'、viewBox の幅×高さが '+box[2]+'×'+box[3]+'）');
      const names=svgBindNames(v),bound=Object.keys(p.bind||{});
      for(const n of names)if(!bound.includes(n))svgBinds.push(s.name+'!'+p.id+' の {{'+n+'}}（bind にないので、{{'+n+'}} のまま表示される）');
      for(const n of bound)if(!names.includes(n))svgBinds.push(s.name+'!'+p.id+' の bind の '+n+'（SVG の文字の中に {{'+n+'}} がない）');
      for(const [n,ref] of Object.entries(p.bind||{}))if(ref==='#REF!')svgBinds.push(s.name+'!'+p.id+' の bind の '+n+'（結んだセルが削除されたので #REF! と表示される）');});
    const walk=(node,fn)=>{if(!node||typeof node!=='object')return;fn(node);for(const k of ['x','l','r'])walk(node[k],fn);if(node.args)for(const x of node.args)walk(x,fn);};
    const area=n=>range(n.b?n.a+':'+n.b:n.a);
    for(const s of w.sheets){
      const cache=new Map(),value=(r,c)=>calculate(w,s,r,c,new Set(),cache),read=new Map();
      // Whether a cell that the reference node reads (within the sheet) holds the error v; kept for each range.
      const readsError=(n,v)=>{const key=n.a+':'+(n.b||'')+v;if(read.has(key))return read.get(key);const q=area(n);let found=false;
        for(let r=q.r1;r<=Math.min(q.r2,s.rows-1)&&!found;r++)for(let c=q.c1;c<=Math.min(q.c2,s.cols-1)&&!found;c++)if(value(r,c)===v)found=true;
        read.set(key,found);return found;};
      const outsideOf=(r,c)=>r>=s.rows||c>=s.cols;
      for(const [a,cell] of Object.entries(s.cells)){
        const at=s.name+'!'+a;
        if(cell.t==='s'&&cell.v.length>32767) limits.push(at+' の文字（'+count(cell.v.length)+'文字。Excelのセルは32,767文字まで）');
        if(cell.t!=='f') continue;
        if(cell.f.length>8192) limits.push(at+' の数式（'+count(cell.f.length)+'文字。Excelの数式は8,192文字まで）');
        const literal=Math.max(0,...[...cell.f.matchAll(/"((?:[^"]|"")*)"/g)].map(m=>m[1].replace(/""/g,'"').length));
        if(literal>255) limits.push(at+' の数式の中の文字（'+count(literal)+'文字。Excelの数式の中の文字は255文字まで）');
        if(style(w,s,cell).numFmt==='@') textFormulas.push(at);
        let ast;try{ast=F.evalFormula(cell.f,null,true,{sheet:s.name});}catch(e){unreadable.push(at+' '+cell.f);continue;}
        const unknown=new Set(),outside=new Set(),refs=[];
        walk(ast,n=>{if(n.op==='call'&&!FUNCTIONS.includes(n.name))unknown.add(n.name);
          if(n.op==='ref'){refs.push(n);for(const x of [n.a,n.b])if(x){const [rr,cc]=coord(x);if(outsideOf(rr,cc))outside.add(x.replace(/\$/g,''));}}
          // SUMIF and AVERAGEIF sum a range of the size of their criteria range, from the top-left of the one given.
          if(n.op==='call'&&(n.name==='SUMIF'||n.name==='AVERAGEIF')&&n.args[0]?.op==='ref'&&n.args[2]?.op==='ref'){
            const q=area(n.args[0]),p=area(n.args[2]),rr=p.r1+q.r2-q.r1,cc=p.c1+q.c2-q.c1;if(outsideOf(rr,cc))outside.add(addr(rr,cc));}});
        const [r,c]=coord(a),v=value(r,c),shown=typeof v==='string'&&!isErr(v)?JSON.stringify(v):String(v);
        if(unknown.size) uncomputable.push(at+' '+shown+'（'+[...unknown].join('・')+' はHTMLで計算できない関数）');
        else if(outside.size) uncomputable.push(at+' '+shown+'（'+[...outside].join('・')+' はシートの外。シートは'+s.rows+'行・'+s.cols+'列）');
        else if(cache.circular?.has(s.id+'!'+a)) uncomputable.push(at+' 0（循環参照）');
        else if(v==='#NAME?'||v==='#REF!') (refs.some(n=>readsError(n,v))?dependent:errors).push(at+' '+v);
      }
    }
    return {limits,unreadable,uncomputable,dependent,errors,textFormulas,svgShapes,svgBinds,shapeBinds};
  }
  // Excel's Find (検索), as measured on desktop Excel 2021 with Range.Find and FindNext, which 「次を検索」 uses.
  // The text of a cell it looks in (lookIn): 'formulas' (検索対象「数式」, the default) is the text of Excel's formula
  // bar: the formula, TRUE / FALSE, a text as it is, a date as 2026/1/1, a percentage as 12.5%, another number in 15
  // significant digits (30000 for ¥30,000; "30,000" is not found). 'values' (「値」) is the text the cell shows.
  function findText(w,s,r,c,lookIn='formulas',cache=new Map()){
    const cell=get(s,r,c),fmt=style(w,s,cell).numFmt;
    if(lookIn==='values')return display(calculate(w,s,r,c,new Set(),cache),fmt);
    if(cell.t==='f')return cell.f;
    if(cell.t==='b')return cell.v?'TRUE':'FALSE';
    if(cell.t==='s')return cell.v;
    // A number is found by the text of the formula bar: a date or time of any format as 2026/1/5 13:30:00, 12.5%.
    if(typeof cell.v==='number')return editText(w,s,r,c);
    return F.numberText(cell.v);
  }
  // Full-width and half-width forms that Find takes as the same unless 半角と全角を区別する (measured): letters, digits and
  // signs, katakana and their signs (ｶﾞ is ガ, ･ is ・), the ideographic space, ￥ and the circled digits ① to ⑳.
  // ㈱ and (株), Ⅱ and II stay apart, so this is not NFKC of the whole text.
  const FIND_WIDE=/[！-～｡-ﾟ￠-￦　①-⑳]+/g;
  // The test of a text against what to find, or null when nothing can be found (a ~ at the end, as in Excel). * is any
  // characters and ? one character; ~ makes the next character plain (~*, ~?, ~~; before another character it is left
  // out). Full-width ＊ ？ ～ are plain characters. The text is found when it holds the pattern, or, with wholeCell (セル
  // 内容が完全に同一), when it is all of it. Case does not count unless matchCase. An empty cell is never found.
  function findMatcher(what,{matchCase=false,wholeCell=false,matchByte=false}={}){
    if(typeof what!=='string'||what==='')return null;
    const fold=t=>{if(!matchByte)t=t.replace(FIND_WIDE,m=>m.normalize('NFKC'));return matchCase?t:t.toLowerCase();};
    const escape=t=>t.replace(/[.*+?^${}()|[\]\\/]/g,'\\$&');
    let re='',plain='';const flush=()=>{re+=escape(fold(plain));plain='';};
    for(let i=0;i<what.length;i++){const ch=what[i];
      if(ch==='~'){if(i+1>=what.length)return null;plain+=what[++i];}
      else if(ch==='*'||ch==='?'){flush();re+=ch==='*'?'[\\s\\S]*':'[\\s\\S]';}
      else plain+=ch;}
    flush();
    const pattern=new RegExp(wholeCell?'^(?:'+re+')$':re);
    return text=>text!==''&&pattern.test(fold(text));
  }
  // Replace (置換) on a text: every part that what matches, left to right, becomes replacement, which is plain text (* ?
  // ~ in it are characters). As measured on Excel 2021: a * between other parts takes as few characters as it can ("受*付"
  // makes "受付と受付" "★と★"), a * at the end takes the rest of the text ("受付*" makes "受付窓口" "★"), and an empty part
  // is never replaced. The parts are found as Find finds them (case and width ignored unless told), and the text keeps
  // its own characters elsewhere. {text, count}, or null when nothing matches.
  function replaceText(text,what,replacement,{matchCase=false,wholeCell=false,matchByte=false}={}){
    if(typeof what!=='string'||what===''||text==='')return null;
    // The folded text, with where each of its characters comes from in text (a half-width kana with its voiced mark is one).
    let folded='';const from=[],to=[];
    for(let i=0;i<text.length;){let j=i+1;const ch=text.charCodeAt(i);
      if(ch>=0xd800&&ch<=0xdbff&&j<text.length)j++;
      else if(!matchByte&&ch>=0xff61&&ch<=0xff9d&&/[\uff9e\uff9f]/.test(text[j]||''))j++;
      let f=text.slice(i,j);if(!matchByte)f=f.replace(FIND_WIDE,m=>m.normalize('NFKC'));if(!matchCase)f=f.toLowerCase();
      for(let k=0;k<f.length;k++){from.push(i);to.push(j);}folded+=f;i=j;}
    const fold=t=>{if(!matchByte)t=t.replace(FIND_WIDE,m=>m.normalize('NFKC'));return matchCase?t:t.toLowerCase();};
    const escape=t=>t.replace(/[.*+?^${}()|[\]\\/]/g,'\\$&');
    const parts=[];let plain='';
    for(let i=0;i<what.length;i++){const ch=what[i];
      if(ch==='~'){if(i+1>=what.length)return null;plain+=what[++i];}
      else if(ch==='*'||ch==='?'){if(plain)parts.push(escape(fold(plain)));plain='';parts.push(ch);}
      else plain+=ch;}
    if(plain)parts.push(escape(fold(plain)));
    const re=parts.map((p,i)=>p==='*'?(i===parts.length-1?'[\\s\\S]*':'[\\s\\S]*?'):p==='?'?'[\\s\\S]':p).join('');
    const pattern=new RegExp(wholeCell?'^(?:'+re+')$':re,'g');
    let out='',last=0,count=0;
    for(const m of folded.matchAll(pattern)){if(!m[0])continue;const a=from[m.index],b=to[m.index+m[0].length-1];out+=text.slice(last,a)+replacement;last=b;count++;}
    return count?{text:out+text.slice(last),count}:null;
  }
  // What a cell holds after Replace: the formula bar text with the parts replaced (replaceText), taken as a typed entry, as
  // Excel takes it (measured): a formula stays a formula (one that cannot be read is not replaced: Excel keeps the cell),
  // TRUE and FALSE are logical values, a number, date or percentage is a number (40000 for ¥30,000 with 3 made 4,
  // 2027/1/1, 15% for 12.50% with 12.5 made 15), keeping the cell's format or, in a cell without one, taking the format
  // the text has (yyyy/mm/dd, 0%, #,##0, ¥#,##0). Unlike Excel, a cell formatted as text keeps a text, and so does a
  // text with leading zeros (Excel makes the text 00123 with 1 made 9 the number 923, also in a cell formatted as text):
  // this page keeps such codes as text when typed in too (infer). A number stays a number (123 made 0123 is 123, as in
  // Excel). An empty text empties the cell, which keeps its format.
  // {cell} (null for an emptied cell), {invalid: true} for a formula that cannot be read, or null when nothing matches.
  function replaceCell(w,s,r,c,what,replacement,opts={}){
    const old=get(s,r,c),done=replaceText(findText(w,s,r,c,'formulas'),what,replacement,opts);
    if(!done)return null;
    const text=done.text,fmt=style(w,s,old).numFmt,st=old.s?{s:clone(old.s)}:{};
    if(text==='')return {cell:{t:'s',v:'',...st},count:done.count};
    if(fmt==='@')return {cell:{...st,t:'s',v:text},count:done.count};
    if(text.startsWith('=')){try{F.evalFormula(text,null,true);}catch(e){return {invalid:true};}return {cell:{...st,t:'f',f:text},count:done.count};}
    if(/^(true|false)$/i.test(text))return {cell:{...st,t:'b',v:/^true$/i.test(text)},count:done.count};
    if(text.startsWith("'"))return {cell:{...st,t:'s',v:text.slice(1)},count:done.count};
    // The result is read as typed (2026/1/1 a date in yyyy/m/d, 10:00 a time, 12% 0.12 in 0%), the format given only to
    // a cell 標準; a cell that held a number stays one with leading zeros (30000 with 3 replaced by 0 is 0).
    const t=text.trim();let typed=typedValue(t,'General');
    if(!typed&&old.t==='n'&&/^[+-]?0\d/.test(t)&&t.replace(/\D/g,'').length<=15){const n=F.plainNumber(t);if(n!==null&&Number.isFinite(n))typed={t:'n',v:n,numFmt:null};}
    if(typed&&typed.t==='n'){
      const s2=typed.numFmt&&fmt==='General'?{...(old.s||{}),numFmt:typed.numFmt}:old.s;
      return {cell:{...(s2?{s:clone(s2)}:{}),t:'n',v:typed.v},count:done.count};
    }
    return {cell:{...st,t:'s',v:text},count:done.count};
  }
  // The cells of sheet s that Find finds, in its order: by rows (left to right, then the next row) or, with byColumns
  // (検索方向「列」), by columns. within limits them to a range (Excel looks only in the selection when more than one
  // cell is selected). A merged cell is found as its top-left cell. cache keeps computed values for lookIn 'values'.
  function findCells(w,s,what,{lookIn='formulas',matchCase=false,wholeCell=false,matchByte=false,byColumns=false,within=null,cache=new Map()}={}){
    const test=findMatcher(what,{matchCase,wholeCell,matchByte});if(!test)return [];
    const out=[];
    for(const a of Object.keys(s.cells)){const [r,c]=coord(a);
      if(r>=s.rows||c>=s.cols||within&&!(r>=within.r1&&r<=within.r2&&c>=within.c1&&c<=within.c2))continue;
      const m=mergeAt(s,r,c);if(m&&(m.r1!==r||m.c1!==c))continue;
      if(test(findText(w,s,r,c,lookIn,cache)))out.push([r,c]);}
    const key=([r,c])=>byColumns?c*1e4+r:r*1e4+c;
    return out.sort((p,q)=>key(p)-key(q));
  }
  // The cell 「次を検索」 goes to among found (findCells): the first one after the cell `from` in the same order, going
  // round to the first when none is after it, so that `from` itself comes last. backward (Shift+「次を検索」) goes the other
  // way. Without wrap, null when none is after (or, backward, before) `from`.
  function findNext(found,from,{byColumns=false,backward=false,wrap=true}={}){
    if(!found.length)return null;
    const key=([r,c])=>byColumns?c*1e4+r:r*1e4+c,at=key(from);
    if(backward){for(let i=found.length-1;i>=0;i--)if(key(found[i])<at)return found[i];return wrap?found[found.length-1]:null;}
    for(const p of found)if(key(p)>at)return p;
    return wrap?found[0]:null;
  }
  // Edges where two cells side by side draw different lines: Excel keeps one line per cell edge, so one of the two is
  // lost there (the page draws the line of the upper or left cell). A merged cell is one block with the lines of its
  // edges (mergeStyle). Colours are compared without case. q limits the cells looked at. a and b are the cells on the two
  // sides of the edge; cells names where their lines are written (a merged cell as its range).
  function borderConflicts(w,s,q={r1:0,c1:0,r2:s.rows-1,c2:s.cols-1}) {
    const merged=new Map();for(const m of s.merges) each(m,(r,c)=>merged.set(addr(r,c),m));
    const owner=(r,c)=>{const m=merged.get(addr(r,c));return m?addr(m.r1,m.c1):addr(r,c);};
    const label=a=>{const m=merged.get(a);return m?addr(m.r1,m.c1)+':'+addr(m.r2,m.c2):a;};
    const styles=new Map(),st=a=>{if(!styles.has(a)){const m=merged.get(a);styles.set(a,m?mergeStyle(w,s,m):style(w,s,s.cells[a]||{t:'s',v:''}));}return styles.get(a);};
    const out=[];
    each(q,(r,c)=>{for(const [dr,dc,mine,theirs,edge] of [[0,1,'borderRight','borderLeft','右/左'],[1,0,'borderBottom','borderTop','下/上']]){
      const rr=r+dr,cc=c+dc;if(rr>q.r2||cc>q.c2) continue;
      const a=owner(r,c),b=owner(rr,cc);if(a===b) continue;
      const x=st(a)[mine],y=st(b)[theirs];
      if(x!=='none'&&y!=='none'&&x.toLowerCase()!==y.toLowerCase()) out.push({a:addr(r,c),b:addr(rr,cc),edge,lines:[x,y],cells:[label(a),label(b)]});}});
    return out;
  }
  const width=(s,c)=>s.colWidths[c]??96;
  const height=(s,r)=>s.rowHeights[r]??22;
  function infer(text, old) {
    text=String(text).replace(/\r\n?/g,'\n'); const st=old?.s ? {s:clone(old.s)} : {};
    if(text.startsWith("'")) return {...st,t:'s',v:text.slice(1)};
    if(old?.s?.numFmt==='@') return {...st,t:'s',v:text};
    if(text.startsWith('=')) return {...st,t:'f',f:text};
    const typed=typedValue(text,old?.s?.numFmt||'General');
    if(typed) return {...(typed.numFmt?{s:{...(old?.s||{}),numFmt:typed.numFmt}}:st),t:typed.t,v:typed.v};
    return {...st,t:'s',v:text};
  }
  // A typed text as Excel reads it into a value (measured in desktop Excel 16.0 with Range.FormulaLocal): numbers with
  // , and ¥ (\ is the yen sign in Japanese), %, parentheses, a sign, an exponent, spaces around and full-width digits;
  // 1 1/2; TRUE and FALSE in any case; dates and times. A cell 標準 gets the format Excel gives the entry: 1,000 #,##0,
  // ¥1,000 ¥#,##0;[赤]¥-#,##0, 10% 0%, 12.5% 0.00%, 1e3 0.00E+00, 1 1/2 # ?/?, 2026/1/5 yyyy/m/d, 1/5
  // m"月"d"日", 2026年1月5日 yyyy"年"m"月"d"日", R8.1.5 [$-411]ge.m.d, 令和8年1月5日 [$-411]ggge"年"m"月"d"日",
  // 1:30 h:mm, 13:45:10 h:mm:ss, 12:00 PM h:mm AM/PM, 25:00 [h]:mm:ss, 2026/1/5 13:30 yyyy/m/d h:mm; a cell of
  // another format keeps it, and a number typed into a % cell is taken as a percentage (50 is 50%), as Excel's automatic
  // percent entry does. Numbers with leading zeros (00123), of more than 15 digits, and with $ or € stay text, by this
  // skill's choice. null: a text.
  // A typed number of more than 15 digits: a whole number (a card number, an ID) stays a text, by this skill's choice
  // (Excel would keep its first 15 digits and make the rest 0s); one with a fraction is read as Excel reads it, its first
  // 15 significant digits kept and the rest cut off (0.1234567890123456789 is 0.123456789012345, measured). null: a text.
  function within15(t){
    if(t.replace(/\D/g,'').length<=15)return t;
    const m=/(\d[\d,]*)?\.(\d+)/.exec(t);if(!m||/\de/i.test(t))return null;
    const whole=(m[1]||'').replace(/,/g,'').replace(/^0+/,''),frac=m[2];if(whole.length>15)return null;
    const keep=whole.length?15-whole.length:frac.match(/^0*/)[0].length+15;
    return t.slice(0,m.index)+(m[1]||'')+'.'+frac.slice(0,keep)+t.slice(m.index+m[0].length);
  }
  function typedValue(text,fmt){
    const t=F.halfWidth(String(text)).replace(/\\/g,'¥').replace(/[￥]/g,'¥').trim();if(!t)return null;
    if(/^(true|false)$/i.test(t))return {t:'b',v:/^true$/i.test(t)};
    if(/[$€]/.test(t))return null;
    const t15=within15(t);if(t15===null)return null;
    const n=F.plainNumber(t15),general=fmt==='General',decimals=/\.\d/.test(t);
    if(n!==null&&Number.isFinite(n)){if(/^[+-]?\(?[+-]?¥?\s*0\d/.test(t))return null;
      const own=general?(/%/.test(t)?(decimals?'0.00%':'0%'):/¥/.test(t)?(decimals?'¥#,##0.00;[赤]¥-#,##0.00':'¥#,##0;[赤]¥-#,##0'):/,/.test(t)?(decimals?'#,##0.00':'#,##0'):/e/i.test(t)?'0.00E+00':null):null;
      return {t:'n',v:F.flush(fmt.includes('%')&&!/%/.test(t)&&Math.abs(n)>=1?n/100:n),numFmt:own};}
    const frac=/^([+-]?)(\d+)\s+(\d+)\/(\d+)$/.exec(t);
    if(frac&&+frac[4]>0)return {t:'n',v:(frac[1]==='-'?-1:1)*(+frac[2]+frac[3]/frac[4]),numFmt:general?'# ?/?':null};
    const dt=F.dateTimeOf(t);
    if(!dt)return null;
    const v=(dt.day??0)+(dt.time??0);if(!Number.isFinite(v)||v<0||v>=F.LAST_DAY+1)return null;
    let own=null;
    if(general&&dt.day!==null&&dt.time!==null)own='yyyy/m/d h:mm';
    else if(general&&dt.day!==null)own=/^(明治|大正|昭和|平成|令和)/.test(t)?'[$-411]ggge"年"m"月"d"日"':/^[MTSHR]\d/i.test(t)?'[$-411]ge.m.d':/^\d+年\d+月\d+日$/.test(t)?'yyyy"年"m"月"d"日"':
      /^\d+月\d+日$|^\d{1,2}\s*[/-]\s*\d{1,2}$/.test(t)?'m"月"d"日"':'yyyy/m/d';
    // A time: 1:60 is 2:00 as a number in 標準 (measured); hours past 23 are elapsed time.
    else if(general){const m=/^(\d+):(\d+)/.exec(t);if(m&&+m[2]>59)own=null;else own=/[ap]m?$/i.test(t)?(/:\d+:\d+/.test(t)?'h:mm:ss AM/PM':'h:mm AM/PM'):m&&+m[1]>23?'[h]:mm:ss':/:\d+:\d+/.test(t)?'h:mm:ss':'h:mm';}
    return {t:'n',v,numFmt:own};
  }
  // The text Excel shows for a cell in the formula bar and the cell editor: a formula; a date as 2026/1/5 (with its time,
  // 13:30:00, or 1:30:00 PM in a format of AM/PM); a percentage as 12.5%; a number to 15 digits; a text that would be
  // read as something else when entered (123, =A1) with Excel's ' before it, so that editing it keeps it a text.
  const isDateFormat=f=>/[ymdhs]/.test(f)&&!/[#0]/.test(f.replace(/"[^"]*"/g,'').replace(/\[\$[^\]]*\]/g,''));
  function editText(w,s,r,c){const cell=get(s,r,c);if(cell.t==='f')return cell.f;if(cell.t==='b')return cell.v?'TRUE':'FALSE';const fmt=style(w,s,cell).numFmt;
    if(cell.t==='n'&&typeof cell.v==='number'){const v=cell.v;if(isDateFormat(fmt)&&v>=0){const d=Math.floor(v+1e-9),t=v-d;let out='';try{out=(d?F.formatValue(d,'yyyy/m/d'):'')+(t>1e-7||!d?(d?' ':'')+F.formatValue(t,/AM\/PM/.test(fmt)?'h:mm:ss AM/PM':'h:mm:ss'):'');}catch(e){out=String(v);}return out;}
      if(/%/.test(fmt))return String(Number((v*100).toPrecision(15)))+'%';return String(Number(v.toPrecision(15)));}
    const text=String(cell.v??'');if(fmt!=='@'&&text!==''&&(text.startsWith("'")||infer(text,{s:{numFmt:fmt}}).t!=='s'))return "'"+text;return text;}
  const raw=cell=>cell.t==='f'?cell.f:cell.t==='b'?(cell.v?'TRUE':'FALSE'):String(cell.v??'');
  const isErr=F.isErr,BLANK=F.BLANK;
  // The value of the cell at (r, c): a formula computed (each cell once per cache), or the value written in the cell. An
  // empty cell is "" here; a formula reads it as F.BLANK (0, "" or FALSE, by what it is used for). An error is its text
  // ('#N/A') here; the cache and the formulas hold it as F.errorValue, so that a text cell holding "#N/A" stays a text.
  // A cell that reads itself, directly or through other cells, is 0, as Excel shows a circular reference without
  // iteration (=C1+1 in C1 is 0; D1 =E1 with E1 =D1*2 are 0 and 0); circularCells names them. A chain of formulas deeper
  // than DEPTH cells is computed in parts from its far end: Excel computes A1=A2+1 ... A1000 without trouble, and the
  // browser's stack would not hold so many cells computing one another at once.
  const DEPTH=100;
  class Deep{constructor(sheet,r,c,key){Object.assign(this,{sheet,r,c,key});}}
  const circularOf=cache=>cache.circular||(cache.circular=new Set());
  function computed(w,sheet,r,c,stack,cache){
    const key=sheet.id+'!'+addr(r,c);if(cache.has(key))return cache.get(key);
    if(stack.has(key)){let on=false;const circ=circularOf(cache);for(const k of stack){if(k===key)on=true;if(on)circ.add(k);}return 0;}
    const cell=get(sheet,r,c);if(cell.t!=='f')return cell.v??'';
    if(stack.size>=DEPTH)throw new Deep(sheet,r,c,key);
    stack.add(key);let value;
    // What a formula reads from a cell: BLANK for an empty cell, which ISBLANK and COUNTA tell from a formula that gives "".
    const read=(rr,cc)=>{const x=get(sheet,rr,cc);return x.t!=='f'&&(x.v===''||x.v===undefined)?BLANK:computed(w,sheet,rr,cc,stack,cache);};
    // A range gives the values of its cells row by row, with the range itself (for the implicit intersection).
    const ref=(a,b)=>{const [rr,cc]=coord(a);if(rr>=sheet.rows||cc>=sheet.cols)return F.errorValue('#REF!');if(!b)return read(rr,cc);const q=range(a+':'+b),v=[];if(q.r2>=sheet.rows||q.c2>=sheet.cols)return F.errorValue('#REF!');each(q,(r1,c1)=>v.push(read(r1,c1)));v.range=q;return v;};
    const formulaAt=(rr,cc)=>{const x=get(sheet,rr,cc);return x.t==='f'?x.f:null;};
    try {value=F.compute(cell.f,ref,{row:r,col:c,formulaAt,sheet:sheet.name});}
    catch(e){if(e instanceof Deep)throw e;value=F.errorValue(F.ERROR.test(e.message)?e.message:'#VALUE!');}
    stack.delete(key);if(circularOf(cache).has(key))value=0;cache.set(key,value);return value;
  }
  function calculate(w, sheet, r, c, stack=new Set(), cache=new Map()) {
    const todo=[[sheet,r,c]];let value;
    while(todo.length){
      const [s,rr,cc]=todo[todo.length-1];
      try{value=computed(w,s,rr,cc,new Set(),cache);todo.pop();}
      catch(e){if(!(e instanceof Deep))throw e;
        // A circle of more than DEPTH cells comes back to a cell that waits for the rest: that cell is circular.
        if(todo.some(([t,tr,tc])=>t===e.sheet&&tr===e.r&&tc===e.c)){circularOf(cache).add(e.key);cache.set(e.key,0);}
        else todo.push([e.sheet,e.r,e.c]);}
    }
    return F.outside(value);
  }
  /** The cells of sheet s whose formulas are part of a circular reference, as addresses (computing the sheet's formulas
      into cache, which may hold some already). */
  function circularCells(w,s,cache=new Map()){
    for(const a of Object.keys(s.cells))if(s.cells[a].t==='f'){const [r,c]=coord(a);calculate(w,s,r,c,new Set(),cache);}
    const own=s.id+'!';return [...circularOf(cache)].filter(k=>k.startsWith(own)).map(k=>k.slice(own.length)).sort((a,b)=>{const [r1,c1]=coord(a),[r2,c2]=coord(b);return r1-r2||c1-c2;});
  }
  const evalFormula=F.evalFormula;
  // What a cell shows of a value in its number format, as Excel shows it: General (and a number in a cell formatted @)
  // by Excel's rule of 11 characters (=1/3 is 0.333333333, 123456789012 is 1.23457E+11, 1E-07 is 0.0000001); another
  // format as TEXT writes it (formulas.js), rounded on the 15 significant digits Excel keeps (0.145 in 0% is 15%, 1.005
  // 101%), never a negative zero (-0.4 in 0 is 0, in ¥#,##0 ¥0); a date or time Excel cannot show (below 0, after
  // 9999/12/31) is # across the cell (the screen fits the number of # to the column, app.js).
  const HASHES='########';
  function display(value,fmt='General') {
    if(isErr(value)||typeof value==='string')return value;if(typeof value==='boolean')return value?'TRUE':'FALSE';
    if(value==null)return ''; if(value===0)value=0; // Excel has no negative zero (=A1*-1 for an A1 of 0 shows 0)
    if(fmt==='General'||fmt==='@')return F.generalText(value);
    try{return F.formatValue(value,fmt);}catch(e){return HASHES;}
  }
  // The colour a format gives a number ([赤] in the section the number takes: a negative number of #,##0;[赤]-#,##0 is
  // red), or null.
  const FORMAT_COLORS={'黒':'#000000','青':'#0000FF','水':'#00FFFF','緑':'#00FF00','紫':'#FF00FF','赤':'#FF0000','白':'#FFFFFF','黄':'#FFFF00'};
  function formatColor(fmt,value){if(typeof value!=='number'||!fmt.includes('['))return null;const parts=fmt.split(';'),part=value<0&&parts.length>1?parts[1]:value===0&&parts.length>2?parts[2]:parts[0];
    const m=/\[(黒|青|水|緑|紫|赤|白|黄)\]/.exec(part);return m?FORMAT_COLORS[m[1]]:null;}
  // Horizontal alignment Excel shows for "general": numbers right, errors and booleans centre, text left.
  const generalAlign=value=>typeof value==='number'?'right':isErr(value)||typeof value==='boolean'?'center':'left';
  // The side a cell is drawn on. Excel aligns a cell aligned "general" left once it is indented, whatever its value
  // (xlCss writes it so too), and a number in a cell formatted @ left as a text; the screen and the Markdown table both
  // follow this.
  const shownAlign=(st,value)=>st.align==='general'?(st.indent>0||st.numFmt==='@'&&typeof value==='number'?'left':generalAlign(value)):st.align;
  // Screen CSS. Indent is 1 character (about 9px at 11pt) per level on the aligned side, as in Excel.
  function css(st,value) {
    const align=shownAlign(st,value),indent=st.indent*9;
    const out={ 'font-family':'"'+st.font.replace(/["\\]/g,'')+'", sans-serif','font-size':st.size+'pt','font-weight':st.bold?'700':'400','font-style':st.italic?'italic':'normal','text-decoration':[(st.underline?'underline':''),(st.strike?'line-through':'')].filter(Boolean).join(' ')||'none','color':st.color,'background-color':st.fill==='none'?'transparent':st.fill,'text-align':align,'vertical-align':st.valign,'white-space':st.wrap?'pre-wrap':'pre','padding-left':(3+(align==='right'?0:indent))+'px','padding-right':(3+(align==='right'?indent:0))+'px' };
    for(const side of ['Top','Right','Bottom','Left']) {const v=st['border'+side];if(v!=='none')out['border-'+side.toLowerCase()]=v;}
    const shown=formatColor(st.numFmt,value);if(shown)out.color=shown;
    return Object.entries(out).map(([k,v])=>k+':'+v).join(';');
  }
  const JP_FONT=/^(?:yu |ms |biz ud|ud digi|meiryo|hg|noto (?:sans|serif) (?:jp|cjk)|hiragino|source han|ipa|takao)/i;
  const fontCharset=name=>/[^\x00-\x7f]/.test(name)||JP_FONT.test(name)?128:0;
  // Clipboard CSS in the dialect Excel writes and reads (pt borders, mso-* properties, explicit nowrap).
  function xlCss(st,value) {
    const align=st.indent>0&&st.align==='general'?'left':st.align,out=[
      'font-family:"'+st.font.replace(/["\\]/g,'')+'"','mso-font-charset:'+fontCharset(st.font),'font-size:'+st.size+'pt',
      'font-weight:'+(st.bold?700:400),'font-style:'+(st.italic?'italic':'normal'),
      'text-decoration:'+([(st.underline?'underline':''),(st.strike?'line-through':'')].filter(Boolean).join(' ')||'none'),
      'color:'+st.color.toUpperCase(),'text-align:'+align,'vertical-align:'+st.valign,'white-space:'+(st.wrap?'normal':'nowrap'),
      'mso-number-format:'+MSO_FORMAT[st.numFmt]];
    if(st.underline)out.push('text-underline-style:single');
    if(st.fill!=='none')out.push('background:'+st.fill.toUpperCase(),'mso-pattern:black none');
    if(st.indent>0)out.push('mso-char-indent-count:'+st.indent,(align==='right'?'padding-right:':'padding-left:')+(st.indent*15)+'px');
    for(const side of ['Top','Right','Bottom','Left']){const v=st['border'+side];out.push('border-'+side.toLowerCase()+':'+(v==='none'?'none':BORDER_XL[v.split(' ').slice(0,2).join(' ')]+' '+v.split(' ')[2].toUpperCase()));}
    return out.join(';');
  }
  // What Excel reads a text as when it is typed or pasted without a text format: 'number' (with a sign, ¥, %, thousands
  // separators or an exponent), 'date' (a date or a time), or null.
  function textKind(text) {
    const s=String(text).trim();
    if(/^[(]?[-+]?[¥$€£]?\s*(?:\d[\d,]*(?:\.\d*)?|\.\d+)(?:e[-+]?\d+)?\s*%?[)]?$/i.test(s))return 'number';
    if(/^\d{1,4}[/\-.]\d{1,2}(?:[/\-.]\d{1,4})?(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?$/.test(s))return 'date';
    if(/^\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?(?:\s*[AP]M?)?$/i.test(s))return 'date';
    if(/^(?:\d{1,4}年)?\d{1,2}月(?:\d{1,2}日)?$|^\d{1,2}日$|^(?:明治|大正|昭和|平成|令和|[MTSHR])\s*\d{1,2}[年./-]/.test(s))return 'date';
    if(/^\d{1,2}[\s-](?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*(?:[\s-]\d{2,4})?$/i.test(s)||/^(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[\s-]\d{1,4}$/i.test(s))return 'date';
    return null;
  }
  // Strings Excel would turn into a number, date, time, boolean, error or formula when it reads the text. A text that
  // starts with + - or @ and is not a number stays a text (-abc, +abc, @abc, - item, -1a; measured in desktop Excel 16
  // with Range.FormulaLocal); one that starts with = is a formula.
  function excelWouldConvert(text) {
    const s=String(text).trim();if(s!==String(text)&&s==='')return false;
    if(/^=/.test(s)&&s.length>1||/^'/.test(String(text)))return true;
    if(/^(?:TRUE|FALSE)$/i.test(s)||/^#(?:N\/A|NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|GETTING_DATA)$/i.test(s))return true;
    return textKind(s)!==null;
  }
  // x:fmla is read relative to the pasted block (even $-references), so rewrite references against the
  // copied range's top-left. Returns null when any reference points outside the copied range.
  function blockFormula(f,q) {
    let outside=false;
    const out=mapRefs(F.englishNames(f),(m,c$,col,r$)=>{const [r,c]=coord(m);if(!within(r,c,q)){outside=true;return m;}return c$+colName(c-q.c1)+r$+(r-q.r1+1);});
    return outside?null:out;
  }
  const attr=v=>esc(v).replace(/\n/g,'&#10;').replace(/\r/g,'&#13;').replace(/\t/g,'&#9;');

  /* ---- Reading HTML that Excel (desktop or web) put on the clipboard. Pure functions; the DOM walk is in app.js. ---- */
  const cssUnescape=v=>String(v).replace(/\\([0-9a-f]{1,6})\s?/gi,(_,h)=>String.fromCodePoint(parseInt(h,16))).replace(/\\(.)/g,'$1');
  function parseDecls(text) {
    const out={};let buf='',quote='';
    const flush=()=>{const i=buf.indexOf(':');if(i>0)out[buf.slice(0,i).trim().toLowerCase()]=buf.slice(i+1).trim();buf='';};
    for(let i=0;i<String(text||'').length;i++){const ch=text[i];if(quote){buf+=ch;if(ch==='\\'){buf+=text[++i]||'';}else if(ch===quote)quote='';}else if(ch==='"'||ch==="'"){quote=ch;buf+=ch;}else if(ch===';')flush();else buf+=ch;}
    flush();return out;
  }
  // Rules of <style> blocks as [selector, declarations]; Excel writes "td{...}" and ".xl65{...}".
  function parseRules(text) {
    const rules=[],src=String(text||'').replace(/<!--|-->/g,'').replace(/\/\*[\s\S]*?\*\//g,'');
    for(const m of src.matchAll(/([^{}]+)\{([^{}]*)\}/g))for(const sel of m[1].split(','))rules.push([sel.trim().toLowerCase(),parseDecls(m[2])]);
    return rules;
  }
  const NAMED={black:'#000000',windowtext:'#000000',white:'#ffffff',window:'#ffffff',red:'#ff0000',green:'#008000',blue:'#0000ff',yellow:'#ffff00',gray:'#808080',grey:'#808080',silver:'#c0c0c0',maroon:'#800000',navy:'#000080',purple:'#800080',teal:'#008080',olive:'#808000',lime:'#00ff00',aqua:'#00ffff',fuchsia:'#ff00ff',orange:'#ffa500'};
  function cssHex(v) {
    v=String(v||'').trim().toLowerCase();if(NAMED[v])return NAMED[v];
    let m=/^#([\da-f]{6})$/.exec(v);if(m)return '#'+m[1];m=/^#([\da-f])([\da-f])([\da-f])$/.exec(v);if(m)return '#'+m[1]+m[1]+m[2]+m[2]+m[3]+m[3];
    m=/^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/.exec(v);if(m)return '#'+m.slice(1,4).map(n=>(+n).toString(16).padStart(2,'0')).join('');
    return null;
  }
  // The format codes Excel writes in a file for the formats it has no number of its own for (xlsx.cjs writes them, and
  // read_xlsx.cjs takes them as these formats again).
  const EXCEL_FORMAT={'¥#,##0':'"¥"#,##0','yyyy/mm/dd':'yyyy/mm/dd','0.0%':'0.0%','¥#,##0.00':'"¥"#,##0.00','#,##0;[赤]-#,##0':'#,##0;[Red]\\-#,##0',
    '#,##0.00;[赤]-#,##0.00':'#,##0.00;[Red]\\-#,##0.00','¥#,##0;[赤]¥-#,##0':'"¥"#,##0;[Red]"¥"\\-#,##0','¥#,##0.00;[赤]¥-#,##0.00':'"¥"#,##0.00;[Red]"¥"\\-#,##0.00',
    'yyyy/m/d':'yyyy/m/d','yyyy"年"m"月"d"日"':'yyyy"年"m"月"d"日"','m"月"d"日"':'m"月"d"日"','[$-411]ggge"年"m"月"d"日"':'[$-411]ggge"年"m"月"d"日"',
    '[$-411]ge.m.d':'[$-411]ge.m.d','yyyy/m/d h:mm':'yyyy/m/d h:mm'};
  // An Excel format code, as a file or the clipboard writes it ([Red], "¥"#,##0 or "\"#,##0, \-, [$¥-411], a text
  // section ;@ after a date), and the one of FORMATS that shows it: {fmt, exact}, exact when it shows numbers the same
  // way, else the nearest kind (a date as yyyy/m/d, 0.000% as 0.00%, a currency as ¥, h:mm:ss.0 as h:mm:ss), so that a
  // number in it stays a number of that kind (DF-02).
  const FORMAT_COLOR_NAMES={red:'赤',black:'黒',blue:'青',cyan:'水',green:'緑',magenta:'紫',white:'白',yellow:'黄'};
  function formatOf(code){
    code=String(code??'');
    if(/^(General|G\/標準)$/i.test(code.trim()))return {fmt:'General',exact:true};
    let f=code.replace(/"[¥￥\\]"|\[\$[¥￥\\]-[0-9a-f]+\]|\[([a-z]+)\]|\\(.)/gi,(t,colour,ch)=>colour!==undefined?(FORMAT_COLOR_NAMES[colour.toLowerCase()]?'['+FORMAT_COLOR_NAMES[colour.toLowerCase()]+']':t):ch!==undefined?(ch==='\\'?'¥':ch):'¥');
    // A text section ;@ (Excel adds it to dates and times) and padding (_x, *x) change no digits.
    f=f.replace(/;@$/,'').replace(/_.|\*./g,'').trim();
    if(FORMATS.includes(f))return {fmt:f,exact:true};
    // A second section that is the first with - before it shows negative numbers as the page does.
    const sections=f.split(';');if(sections.length===2&&sections[1]==='-'+sections[0]&&FORMATS.includes(sections[0]))return {fmt:sections[0],exact:true};
    const parts=f.split(';'),first=parts[0].replace(/"[^"]*"/g,m=>m.slice(1,-1)).replace(/_.|\*./g,'').replace(/\[[^\]]*\]/g,''),lower=first.toLowerCase();
    const decimals=(/\.(0+)/.exec(first)||[,''])[1].length,red=parts.length>1&&/\[赤\]/.test(parts[1]);
    let fmt;
    if(/[hs]/.test(lower)&&!/[yd]/.test(lower))fmt=/am\/pm|a\/p/.test(lower)?(/s/.test(lower)?'h:mm:ss AM/PM':'h:mm AM/PM'):/\[h\]/i.test(parts[0])?'[h]:mm:ss':/s/.test(lower)?'h:mm:ss':'h:mm';
    else if(/[yd]|m.*d|ge/.test(lower))fmt=/h/.test(lower)?'yyyy/m/d h:mm':/g/.test(lower)?(/年/.test(first)?'[$-411]ggge"年"m"月"d"日"':'[$-411]ge.m.d'):/年/.test(first)?'yyyy"年"m"月"d"日"':/月/.test(first)?'m"月"d"日"':/mm.*dd/.test(lower)?'yyyy/mm/dd':'yyyy/m/d';
    else if(first.includes('%'))fmt=decimals>1?'0.00%':decimals?'0.0%':'0%';
    else if(/e[+-]/i.test(first))fmt='0.00E+00';
    else if(first.includes('?'))fmt=first.includes('/')?'# ?/?':'General';
    else if(/[¥￥]/.test(first))fmt=(decimals?'¥#,##0.00':'¥#,##0')+(red?(decimals?';[赤]¥-#,##0.00':';[赤]¥-#,##0'):'');
    else if(first.includes(','))fmt=(decimals?'#,##0.00':'#,##0')+(red?(decimals?';[赤]-#,##0.00':';[赤]-#,##0'):'');
    else if(first.includes('0')||first.includes('#'))fmt=decimals?'0.00':'0';
    else if(first.trim()==='@')fmt='@';
    else fmt='General';
    return {fmt,exact:false};
  }
  // Excel's clipboard spelling of a format ("Standard", "\0022¥\0022\#\,\#\#0", "yyyy\/m\/d", "Short Time" ...) -> one
  // of FORMATS (the same format, or the nearest: formatOf).
  function formatFromMso(v) {
    // The Japanese Excel writes the ¥ of "¥" (a \ in its code page) as it is: \0022\\0022 is "¥".
    const f=cssUnescape(String(v||'').trim().replace(/^(['"])([\s\S]*)\1$/,'$2').replace(/\\\\(?=0022)/g,'¥\\'));
    const named={general:'General',standard:'#,##0.00',fixed:'0.00',percent:'0.00%',scientific:'0.00E+00','short date':'yyyy/m/d','long date':'yyyy"年"m"月"d"日"',
      'general date':'yyyy/m/d h:mm','short time':'h:mm','medium time':'h:mm AM/PM','long time':'h:mm:ss','\\@':'@'};
    if(named[f.toLowerCase()])return named[f.toLowerCase()];
    return formatOf(f).fmt;
  }
  function borderFromCss(v) {
    v=String(v||'').trim().toLowerCase();if(!v||/^none\b|^0(?:pt|px)?\b|hidden/.test(v))return 'none';
    const width=/([\d.]+)(pt|px)/.exec(v),pts=width?(+width[1])*(width[2]==='px'?.75:1):.5,color=cssHex((v.match(/#[\da-f]{3,6}\b|rgba?\([^)]*\)|\b[a-z]+\b(?=\s*$)/g)||[]).pop())||'#000000';
    if(v.includes('hairline'))return '0.5px solid '+color;
    if(v.includes('double'))return '3px double '+color;
    if(/dot-dash|dash|dot-dot/.test(v)&&!/\bdotted\b/.test(v))return (pts>=1?'2px':'1px')+' dashed '+color;
    if(v.includes('dotted'))return '1px dotted '+color;
    return (pts>=1.5?'3px':pts>=1?'2px':'1px')+' solid '+color;
  }
  // Japanese display names Excel writes for fonts this workbook names in English.
  const FONT_ALIAS={'游ゴシック':'Yu Gothic','游明朝':'Yu Mincho','メイリオ':'Meiryo','ＭＳ ゴシック':'MS Gothic','ＭＳ Ｐゴシック':'MS PGothic','ＭＳ 明朝':'MS Mincho','ＭＳ Ｐ明朝':'MS PMincho'};
  // Excel-dialect declarations -> this workbook's style keys (only those the source states).
  function styleFromDecls(d) {
    const st={};
    if(d['font-family']){let f=cssUnescape(d['font-family'].split(',')[0]).replace(/["']/g,'').trim();f=FONT_ALIAS[f]||f;if(f&&f.length<=100&&!/[<>;{}"\\]/.test(f))st.font=f;}
    if(d['font-size']){const m=/([\d.]+)\s*(pt|px)?/.exec(d['font-size']);if(m){const p=+m[1]*(m[2]==='px'?.75:1);if(p>=1&&p<=409)st.size=Math.round(p*2)/2;}}
    if(d['font-weight'])st.bold=/bold|[6-9]00/.test(d['font-weight']);
    if(d['font-style'])st.italic=/italic|oblique/.test(d['font-style']);
    if(d['text-decoration']!==undefined||d['text-underline-style']!==undefined){const t=(d['text-decoration']||'')+' '+(d['text-underline-style']||'');st.underline=/underline|single|double/.test(t)&&!/none\s*$/.test(d['text-underline-style']||'');st.strike=/line-through/.test(t);}
    if(d.color){const c=cssHex(d.color);if(c)st.color=c;}
    const bg=d['background-color']??d.background;if(bg!==undefined)st.fill=cssHex(bg.split(/\s+/)[0])||'none';
    if(d['text-align']){const a=d['text-align'].toLowerCase();st.align=['left','center','right'].includes(a)?a:a==='justify'||a==='fill'?'left':'general';}
    if(d['vertical-align']){const a=d['vertical-align'].toLowerCase();st.valign=a==='top'?'top':a==='bottom'?'bottom':'middle';}
    if(d['white-space'])st.wrap=/normal|pre-wrap|pre-line/.test(d['white-space']);
    if(d['mso-char-indent-count']){const n=parseInt(d['mso-char-indent-count'],10);if(n>=0&&n<=15)st.indent=n;}
    if(d['mso-number-format']){const f=formatFromMso(d['mso-number-format']);st.numFmt=f||'General';}
    const all=d.border!==undefined?borderFromCss(d.border):undefined;
    for(const side of ['Top','Right','Bottom','Left']){const v=d['border-'+side.toLowerCase()];if(v!==undefined)st['border'+side]=borderFromCss(v);else if(all!==undefined)st['border'+side]=all;}
    return st;
  }
  // Number shown with a format ("¥1,200", "12.35%", "2025/12/09") back to its value; null when it is not a number.
  // fmt is the cell's format in this workbook (the nearest one when Excel's own was not in FORMATS), so what Excel showed
  // with a format of its own is read as Excel reads typed text (2026年1月15日, 9:30, ¥-3,400.00, 1 1/2) when that
  // gives a date for a date format or a number for another, or as the number between the format's own words (350日 of
  // 0"日", 第3期), unless a word could be the sign (△1,000 of #,##0;"△"#,##0 is -1000: it stays text).
  function valueFromDisplay(text,fmt) {
    const s=String(text).trim();if(!s)return null;
    let m=/^(\d{4})[/-](\d{1,2})[/-](\d{1,2})$/.exec(s);
    if(m){const t=Date.UTC(+m[1],+m[2]-1,+m[3]);return Math.round((t-Date.UTC(1899,11,30))/86400000);}
    if(fmt==='@')return null;
    m=/^([(-])?\s*[¥￥$]?\s*([\d,]*\.?\d+(?:e[-+]?\d+)?)\s*(%)?\)?$/i.exec(s);
    if(m){const n=+m[2].replace(/,/g,'');if(!Number.isFinite(n))return null;return (m[1]?-1:1)*n/(m[3]?100:1);}
    m=/\?\/\?/.test(String(fmt))&&/^(-)?\s*(?:(\d+)\s+)?(\d+)\/(\d+)$/.exec(s); // 1/2 of # ?/? is 0.5
    if(m&&+m[4])return (m[1]?-1:1)*((+m[2]||0)+m[3]/m[4]);
    const date=isDateFormat(String(fmt||'')),typed=typedValue(s,'General');
    if(typed?.t==='n'&&date===isDateFormat(typed.numFmt||'General'))return typed.v;
    m=/^([^\d+\-−‐－△▲()（）.,]*)([\d,]*\.?\d+)([^\d+\-−‐－△▲()（）%％]*)$/.exec(s);
    if(m&&!date&&(m[1]||m[3])){const n=+m[2].replace(/,/g,'');if(Number.isFinite(n))return n;}
    return null;
  }
  // The cell references of a formula, outside its texts and sheet names, as formulas.js reads them: a reference stands
  // alone, not inside a name (LOG10( is a function, 1E5 a number, ABCD1 or Sheet2 a name, 'Q1 data' a sheet).
  // fn(m,$col,col,$row,row,sheet) gives what takes the place of the reference m; sheet is the name before it
  // (Sheet2!A1, 'Q1 data'!A1, with its quotes), which stays, and the end of a range has the sheet of its start
  // (Sheet2!A1:B2). Copying (shiftFormula), copying to Excel (blockFormula) and moving rows and columns (app.js) all
  // find references so. A name may hold letters other than ASCII (売上A1 is a name), as a sheet name may.
  const REFERENCE=/"(?:[^"]|"")*"|((?:'(?:[^']|'')+'|(?<![A-Z0-9_.$\u0080-￿])[A-Z_\u0080-￿][A-Z0-9_.\u0080-￿]*)!)?(?<![A-Z0-9_.$\u0080-￿])(\$?)([A-Z]{1,3})(\$?)([1-9]\d*)(?![A-Z0-9_.(!\u0080-￿])|'(?:[^']|'')*'/gi;
  function mapRefs(f,fn){
    let end=-1,last;
    return f.replace(REFERENCE,(m,sheet,c$,col,r$,row,at)=>{
      if(col===undefined) return m;
      const name=sheet?sheet.slice(0,-1):at===end+1&&f[end]===':'?last:undefined;
      end=at+m.length;last=name;
      return (sheet||'')+fn(c$+col+r$+row,c$,col,r$,row,name);
    });
  }
  // The references of a formula as areas: one reference, or two joined by : (A1:B5). fn(refs, sheet) gets the area's
  // references [{c$,col,r$,row}] (one or two) and the sheet written before the area (undefined on its own sheet), and
  // gives the area's new text; the sheet name before it stays.
  function mapAreas(f,fn){
    const found=[];let end=-1,last;
    f.replace(REFERENCE,(m,sheet,c$,col,r$,row,at)=>{if(col===undefined)return m;const joined=!sheet&&at===end+1&&f[end]===':',name=sheet?sheet.slice(0,-1):joined?last:undefined;found.push({at,len:m.length,pre:(sheet||'').length,ref:{c$,col,r$,row},name,joined});end=at+m.length;last=name;return m;});
    let out='',pos=0;
    for(let i=0;i<found.length;i++){const a=found[i],b=found[i+1],pair=!!b&&b.joined&&b.at===a.at+a.len+1;out+=f.slice(pos,a.at+a.pre)+fn(pair?[a.ref,b.ref]:[a.ref],a.name);pos=pair?b.at+b.len:a.at+a.len;if(pair)i++;}
    return out+f.slice(pos);
  }
  // The name of a sheet as a formula writes it before a reference: 'Q1 data' in quotes ('' for '), or Sheet2.
  const sheetName=t=>t.startsWith("'")?t.slice(1,-1).replace(/''/g,"'"):t;
  // A formula with its references to sheet `from` written to sheet `to`, as Excel rewrites them when a sheet is renamed
  // (=Sheet2!A1 → =集計!A1). A name that is not one word, starts with a digit or reads as a cell is put in quotes, as
  // Excel writes it ('Q1 data'!A1, 'A1'!B2); text in quotes in the formula stays as it is.
  function renameSheetRefs(f,from,to){const key=sheetKey(from),bare=/^[A-Z_\u0080-￿][A-Z0-9_.\u0080-￿]*$/i.test(to)&&!/^([A-Z]{1,3}\d+|R\d*C\d*)$/i.test(to),written=bare?to:"'"+to.replace(/'/g,"''")+"'";
    return f.replace(REFERENCE,(m,sheet)=>sheet&&sheetKey(sheetName(sheet.slice(0,-1)))===key?written+'!'+m.slice(sheet.length):m);}
  // A formula copied dr rows down and dc columns right, as Excel copies it: a reference that does not move stays as it
  // is written, and one moved above row 1, left of column A or beyond Excel's last row and column is #REF!. A reference
  // moved outside the rows and cols of the sheet stays a reference (the page computes it to #REF!, and build.py tells).
  function shiftFormula(f,dr,dc){return mapRefs(f,(m,c$,col,r$,row)=>{
    const moveRow=!r$&&dr!==0,moveCol=!c$&&dc!==0;if(!moveRow&&!moveCol) return c$+col.toUpperCase()+r$+row;
    const [r,c]=coord(m),nr=r+(moveRow?dr:0),nc=c+(moveCol?dc:0);
    return nr<0||nc<0||nr>=1048576||nc>=16384?'#REF!':c$+colName(nc)+r$+(nr+1);});}
  // The references of formula f each as a whole, as moving cells needs them: a cell (A1) or a range (A1:B2), found as
  // mapRefs finds them. fn({sheet,r1,c1,r2,c2,parts}) gives the text that takes the place of the reference (after the
  // sheet name written before it, which stays), or undefined to keep it; sheet is that name (without its quotes) or
  // undefined, parts the cells as written ([$col, col, $row, row] each).
  function mapRanges(f,fn){
    const refs=[];for(const m of f.matchAll(REFERENCE))if(m[3]!==undefined)refs.push({at:m.index,end:m.index+m[0].length,sheet:m[1],part:[m[2],m[3],m[4],m[5]]});
    let out='',pos=0;
    for(let i=0;i<refs.length;i++){const a=refs[i],b=refs[i+1],pair=!!b&&!b.sheet&&b.at===a.end+1&&f[a.end]===':',start=a.at+(a.sheet?a.sheet.length:0),stop=pair?b.end:a.end;
      const parts=pair?[a.part,b.part]:[a.part],ends=parts.map(p=>coord(p[1]+p[3])),text=fn({sheet:a.sheet?sheetName(a.sheet.slice(0,-1)):undefined,...rect(ends[0],ends[ends.length-1]),parts});
      out+=f.slice(pos,start)+(text===undefined?f.slice(start,stop):text);pos=stop;if(pair)i++;}
    return out+f.slice(pos);
  }
  // Formula f (on the sheet named own) after the cells of q on sheet `from` were moved dr rows down and dc columns right
  // onto sheet `to`, as Excel's cut and paste adjusts it (measured in desktop Excel 16 with Range.Cut): a cell or a range
  // wholly inside q goes with the cells ($ or not: =$A$1 becomes =$D$5); a range only partly inside q stays as it is; a
  // reference wholly inside the cells written over (outside q) becomes #REF!, as their cells are gone. The page's
  // formulas cannot refer to another sheet, so after a move to another sheet only the moved formulas (moving) follow
  // their own block; the others keep their references.
  function movedFormula(f,own,{from,to,q,dr,dc},moving=false){
    const is=(a,b)=>String(a).toLowerCase()===String(b).toLowerCase(),d={r1:q.r1+dr,c1:q.c1+dc,r2:q.r2+dr,c2:q.c2+dc},across=!is(from,to);
    return mapRanges(f,ref=>{const at=ref.sheet??own;
      if(is(at,from)&&inside(ref,q)){if(across&&!moving)return undefined;return ref.parts.map(([c$,col,r$,row])=>{const [r,c]=coord(col+row);return c$+colName(c+dc)+r$+(r+dr+1);}).join(':');}
      if(is(at,to)&&inside(ref,d))return '#REF!';
      return undefined;});
  }
  // rangeData, clipboard and markdown copy exactly the range q, as Excel does: a merged cell wholly inside q stays
  // merged, and one only partly inside q is copied as separate cells (its value goes with its top-left cell).
  // A selection of cells always takes in whole merged cells (selectionArea), so only whole rows or columns differ.
  function rangeData(w,s,q) {
    const cells={},merges=s.merges.filter(m=>inside(m,q)).map(m=>({r1:m.r1-q.r1,r2:m.r2-q.r1,c1:m.c1-q.c1,c2:m.c2-q.c1}));
    each(q,(r,c)=>{const cell=clone(get(s,r,c));cell.s=style(w,s,cell);cells[addr(r-q.r1,c-q.c1)]=cell;});
    return {version:1,source:{book:w.id,sheet:s.id,r:q.r1,c:q.c1},rows:q.r2-q.r1+1,cols:q.c2-q.c1+1,cells,merges,colWidths:Array.from({length:q.c2-q.c1+1},(_,i)=>width(s,q.c1+i)),rowHeights:Array.from({length:q.r2-q.r1+1},(_,i)=>height(s,q.r1+i))};
  }
  // ---- AutoFill (the fill handle), as Excel's xlFillDefault: measured in desktop Excel 16 with Range.AutoFill (the
  // values are in tests/core-clip.test.cjs). Each column of the source (each row, for a fill to the right or left) is a series.
  // In a series, cells next to each other that continue one another form a run: numbers; dates (or times); texts that end
  // in a number with the same text around it (項目1, 項目3; the last number counts: a1b2 → a1b3); words of one built-in list
  // (月, 水; 1月; Jan). Every other cell (a text, TRUE, a formula, a blank) is copied. A run goes on with its own step
  // each time the source repeats: two or more numbers by their least-squares line (1, 2, 4 → 5.33, 6.83), dates by days, or
  // by months when they fall on the same day; texts and list words by their step when it is the same between all of them
  // (else they are copied); one date by a day, one time by an hour, one text or word by one. One number alone is copied
  // when every cell of the source is a number, and goes up by one otherwise (1 and a blank → 1, , 2, , 3). The number in
  // a text keeps its leading zeros (項目09 → 項目10) and goes no lower than 0 (項目1 upwards: 項目0, 項目1, 項目2); 1st goes
  // on as 2nd, 3rd. Lists wrap round (12月 → 1月) and give their own spelling (SUN → Mon). Ctrl while dropping (flip) makes a
  // series of what would be copied (one number alone: 5, 6, 7) and copies the rest (1, 2 → 1, 2, 1, 2).
  const FILL_LISTS=[['日','月','火','水','木','金','土'],['日曜日','月曜日','火曜日','水曜日','木曜日','金曜日','土曜日'],Array.from({length:12},(_,i)=>(i+1)+'月'),
    ['第1四半期','第2四半期','第3四半期','第4四半期'],['睦月','如月','弥生','卯月','皐月','水無月','文月','葉月','長月','神無月','霜月','師走'],
    ['子','丑','寅','卯','辰','巳','午','未','申','酉','戌','亥'],['甲','乙','丙','丁','戊','己','庚','辛','壬','癸'],
    ['Sun','Mon','Tue','Wed','Thu','Fri','Sat'],['Sunday','Monday','Tuesday','Wednesday','Thursday','Friday','Saturday'],
    ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'],['January','February','March','April','May','June','July','August','September','October','November','December'],
    ['Q1','Q2','Q3','Q4'],['Qtr1','Qtr2','Qtr3','Qtr4'],['Quarter1','Quarter2','Quarter3','Quarter4']];
  const DAY_MS=86400000,EPOCH=Date.UTC(1899,11,30);
  // What a source cell is for a series: its kind and what continues it.
  function fillKind(w,s,cell){
    if(cell.t==='f'||cell.v===''||cell.v==null)return {kind:'copy'};
    if(cell.t==='n'&&typeof cell.v==='number'){const f=style(w,s,cell).numFmt,date=/[ymdhs]/.test(f)&&!/[#0]/.test(f.replace(/"[^"]*"|\[[^\]]*\]/g,''));return date?{kind:'date',time:!/[yd]/i.test(f.replace(/"[^"]*"/g,'')),v:cell.v}:{kind:'num',v:cell.v};}
    if(cell.t!=='s')return {kind:'copy'};
    const text=String(cell.v),low=text.toLowerCase(),list=FILL_LISTS.findIndex(l=>l.some(x=>x.toLowerCase()===low));
    if(list>=0)return {kind:'list',key:'L'+list,list:FILL_LISTS[list],i:FILL_LISTS[list].findIndex(x=>x.toLowerCase()===low)};
    const m=/^([\s\S]*\D)?(\d+)(\D*)$/.exec(text);if(!m||m[2].length>15)return {kind:'copy'};
    const ord=/^(st|nd|rd|th)(?![A-Za-z])/i.exec(m[3]),pre=m[1]||'',suf=ord?m[3].slice(2):m[3];
    return {kind:'text',key:pre+'\u0001'+(ord?'#'+suf:suf),pre,suf,ord:ord?ord[1]:null,n:+m[2],width:m[2].length>1&&m[2][0]==='0'?m[2].length:1};
  }
  const sameRun=(a,b)=>a.kind===b.kind&&(a.kind==='num'||a.kind==='date'&&a.time===b.time||(a.kind==='text'||a.kind==='list')&&a.key===b.key);
  const constantStep=xs=>xs.slice(1).every((x,i)=>x-xs[i]===xs[1]-xs[0])?xs[1]-xs[0]:null;
  const ordinal=(n,like)=>{const t=n%100>=11&&n%100<=13?'th':['th','st','nd','rd'][n%10]||'th';return like===like.toUpperCase()?t.toUpperCase():t;};
  const round15=v=>Number(v.toPrecision(15));
  // The value of a run at index x (0 is its first cell), as a function; null when the run is copied.
  function runValue(kinds,lone,flip){const k=kinds.length,a=kinds[0];
    if(a.kind==='copy')return null;
    if(flip&&!lone)return null;
    if(a.kind==='num'){if(k===1)return lone&&!flip?null:x=>round15(a.v+x);const xs=kinds.map((_,i)=>i),mx=(k-1)/2,ys=kinds.map(c=>c.v),my=ys.reduce((p,q)=>p+q,0)/k,b=xs.reduce((p,x,i)=>p+(x-mx)*(ys[i]-my),0)/xs.reduce((p,x)=>p+(x-mx)**2,0);return x=>round15(my+b*(x-mx));}
    if(a.kind==='date'){if(k===1)return x=>round15(a.v+x*(a.time?1/24:1));
      const ds=kinds.map(c=>new Date(EPOCH+Math.floor(c.v+1e-9)*DAY_MS)),months=ds.map(d=>d.getUTCFullYear()*12+d.getUTCMonth()),step=constantStep(months),day=ds[0].getUTCDate();
      if(step&&ds.every(d=>d.getUTCDate()===day)&&kinds.every(c=>Math.abs(c.v-Math.floor(c.v+1e-9))<1e-9)){return x=>{const m=months[0]+step*x,y=Math.floor(m/12),mo=m-y*12,last=new Date(Date.UTC(y,mo+1,0)).getUTCDate();return Math.round((Date.UTC(y,mo,Math.min(day,last))-EPOCH)/DAY_MS);};}
      const mx=(k-1)/2,my=kinds.reduce((p,c)=>p+c.v,0)/k,b=kinds.reduce((p,c,i)=>p+(i-mx)*(c.v-my),0)/kinds.reduce((p,c,i)=>p+(i-mx)**2,0);return x=>round15(my+b*(x-mx));}
    if(a.kind==='text'){const step=k===1?1:constantStep(kinds.map(c=>c.n));if(step===null)return null;return x=>{const n=Math.abs(a.n+step*x);return a.pre+String(n).padStart(a.width,'0')+(a.ord?ordinal(n,a.ord):'')+a.suf;};}
    const L=a.list.length,step=k===1?1:constantStep(kinds.map(c=>c.i));if(step===null)return null;return x=>a.list[((a.i+step*x)%L+L)%L];
  }
  // The cells that filling src out to dst writes: [[r, c, cell or null for an empty cell], ...] for the cells of dst
  // outside src, and the merged cells of src repeated over them. copy: copy the source as it is (Ctrl+D, Ctrl+R).
  function autoFill(w,s,src,dst,{flip=false,copy=false}={}){
    const down=dst.r2>src.r2,up=dst.r1<src.r1,right=dst.c2>src.c2,left=dst.c1<src.c1,vertical=down||up||!(right||left);
    const n=vertical?src.r2-src.r1+1:src.c2-src.c1+1,lanes=vertical?src.c2-src.c1+1:src.r2-src.r1+1;
    const at=(lane,i)=>vertical?[src.r1+i,src.c1+lane]:[src.r1+lane,src.c1+i];
    const hidden=(r,c)=>{const m=mergeAt(s,r,c);return !!m&&inside(m,src)&&(m.r1!==r||m.c1!==c);};
    const cellAt=(r,c)=>hidden(r,c)?{t:'s',v:'',...(get(s,r,c).s?{s:get(s,r,c).s}:{})}:get(s,r,c);
    const kindsOf=lane=>Array.from({length:n},(_,i)=>copy?{kind:'copy'}:fillKind(w,s,cellAt(...at(lane,i))));
    const all=Array.from({length:lanes},(_,lane)=>kindsOf(lane)),lone=all.every(l=>l.every(k=>k.kind==='num'||k.kind==='date'))&&n===1;
    const out=[],first=vertical?(up?dst.r1:src.r2+1):(left?dst.c1:src.c2+1),last=vertical?(up?src.r1-1:dst.r2):(left?src.c1-1:dst.c2),start=vertical?src.r1:src.c1;
    for(let lane=0;lane<lanes;lane++){const kinds=all[lane],runs=[];
      for(let i=0;i<n;i++){const prev=runs[runs.length-1];if(prev&&kinds[i].kind!=='copy'&&sameRun(prev.kinds[0],kinds[i]))prev.kinds.push(kinds[i]);else runs.push({at:i,kinds:[kinds[i]]});}
      for(const run of runs)run.value=runValue(run.kinds,lone,flip);
      for(let pos=first;pos<=last;pos++){const o=pos-start,p=((o%n)+n)%n,t=Math.floor(o/n),run=runs.findLast(x=>x.at<=p),x=t*run.kinds.length+(p-run.at);
        const [sr,sc]=at(lane,p),[r,c]=vertical?[pos,src.c1+lane]:[src.r1+lane,pos],from=cellAt(sr,sc);
        let cell=from.t==='s'&&from.v===''&&!from.s?null:clone(from);if(cell&&!hidden(sr,sc)){if(cell.t==='f')cell.f=shiftFormula(cell.f,r-sr,c-sc);else if(run.value){const v=run.value(x);cell.v=v;cell.t=typeof v==='number'?'n':'s';}}
        out.push([r,c,cell]);}}
    const merges=[];for(const m of s.merges)if(inside(m,src))for(let t=up||left?-1:1;;t+=up||left?-1:1){const d=t*n,q=vertical?{r1:m.r1+d,c1:m.c1,r2:m.r2+d,c2:m.c2}:{r1:m.r1,c1:m.c1+d,r2:m.r2,c2:m.c2+d};if(!overlap(q,dst))break;if(inside(q,dst))merges.push(q);}
    return {cells:out,merges};
  }
  const tsvQuote=v=>/[\t\r\n"]/.test(v)?'"'+v.replace(/"/g,'""')+'"':v;
  // Clipboard HTML in Excel's own dialect. Measured against desktop Excel 2021 (see references/excel-compatibility.md):
  // x:str carries exact text (leading zeros, spaces, line breaks), x:num full-precision numbers, x:fmla formulas
  // whose references stay inside the copied range. Strings Excel would convert are also marked "\@" so that a
  // reader which ignores x:str (possibly Excel for the web) still keeps the text.
  function clipboard(w,s,q) {
    const data=rangeData(w,s,q),cache=new Map(),plain=[];
    const pt=px=>+(px*.75).toFixed(2),totalW=Array.from({length:q.c2-q.c1+1},(_,i)=>width(s,q.c1+i)).reduce((a,b)=>a+b,0);
    let html='<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns="http://www.w3.org/TR/REC-html40">'+
      '<head><meta http-equiv="Content-Type" content="text/html; charset=utf-8"><meta name="ProgId" content="Excel.Sheet"></head><body>'+
      '<table border="0" cellpadding="0" cellspacing="0" width="'+totalW+'" style="border-collapse:collapse;table-layout:fixed;width:'+pt(totalW)+'pt" data-excel-html="'+esc(JSON.stringify(data))+'">';
    for(let c=q.c1;c<=q.c2;c++)html+='<col width="'+width(s,c)+'" style="mso-width-source:userset;width:'+pt(width(s,c))+'pt">';
    for(let r=q.r1;r<=q.r2;r++){
      html+='<tr height="'+height(s,r)+'" style="mso-height-source:userset;height:'+pt(height(s,r))+'pt">';const row=[];
      for(let c=q.c1;c<=q.c2;c++) {
        const merge=mergeIn(s,r,c,q),hidden=merge&&(r!==merge.r1||c!==merge.c1),cell=get(s,r,c),value=calculate(w,s,r,c,new Set(),cache),st=merge?mergeStyle(w,s,merge):style(w,s,cell),label=display(value,st.numFmt);row.push(tsvQuote(hidden?'':label));if(hidden)continue;
        const colspan=merge?merge.c2-merge.c1+1:1,rowspan=merge?merge.r2-merge.r1+1:1,cw=Array.from({length:colspan},(_,i)=>width(s,c+i)).reduce((a,b)=>a+b,0);
        let attrs='',cst=st;
        if(cell.t==='f'){const f=blockFormula(cell.f,q);if(f)attrs+=' x:fmla="'+attr(f)+'"';}
        if(typeof value==='number')attrs+=' x:num="'+value+'"';
        else if(typeof value==='boolean')attrs+=' x:bool="'+(value?'TRUE':'FALSE')+'"';
        else if(isErr(value))attrs+=' x:err="'+esc(value)+'"';
        else if(value!==''){attrs+=' x:str="'+attr(value.startsWith("'")?"'"+value:value)+'"';if(st.numFmt!=='@'&&excelWouldConvert(value)&&cell.t!=='f')cst={...st,numFmt:'@'};}
        html+='<td'+(colspan>1?' colspan="'+colspan+'"':'')+(rowspan>1?' rowspan="'+rowspan+'"':'')+' width="'+cw+'" height="'+height(s,r)+'"'+attrs+' style="'+esc(xlCss(cst,value)+';width:'+pt(cw)+'pt;height:'+pt(height(s,r))+'pt')+'">';
        const content=esc(label).replace(/\n/g,'<br style="mso-data-placement:same-cell">');
        html+=(cell.link?'<a href="'+esc(cell.link)+'">'+content+'</a>':content)+'</td>';
      }
      plain.push(row.join('\t'));html+='</tr>';
    }
    html+='</table></body></html>';return {html,text:plain.join('\r\n'),data};
  }
  // Markdown (GFM) table of what the sheet shows: formatted values, the first row as the header.
  // What a Markdown viewer would draw as something else is escaped with \, so that it shows the text as the sheet does
  // (\ * _ ` ~ [ ] < > | and an entity such as &amp;); in-cell line breaks become <br>; a merged area keeps its value in its
  // top-left cell; trailing rows and columns without any value are left out; cells are padded
  // (East Asian wide characters count as two) so that the text also lines up in plain editors.
  function markdown(w,s,q) {
    const cache=new Map(),grid=[];
    for(let r=q.r1;r<=q.r2;r++){
      const row=[];
      for(let c=q.c1;c<=q.c2;c++){
        const merge=mergeIn(s,r,c,q);if(merge&&(r!==merge.r1||c!==merge.c1)){row.push({text:'',align:''});continue;}
        const cell=get(s,r,c),value=calculate(w,s,r,c,new Set(),cache),st=style(w,s,cell),label=String(display(value,st.numFmt));
        let text=label.replace(/\r\n?/g,'\n').replace(/[\\`*_~[\]<>|]/g,'\\$&').replace(/&(?=#?\w+;)/g,'\\&').replace(/\n/g,'<br>');
        if(cell.link&&text)text='['+text+']('+cell.link.replace(/[ ()|]/g,ch=>'%'+ch.charCodeAt(0).toString(16).toUpperCase())+')';
        row.push({text,align:label===''?'':shownAlign(st,value)});
      }
      grid.push(row);
    }
    while(grid.length>1&&grid[grid.length-1].every(x=>!x.text))grid.pop();
    let cols=grid[0].length;while(cols>1&&grid.every(row=>!row[cols-1].text))cols--;for(const row of grid)row.length=cols;
    const wide=ch=>ch.codePointAt(0)>0xffff||/[\u1100-\u115f\u2e80-\u303e\u3041-\u33ff\u3400-\u4dbf\u4e00-\u9fff\ua000-\ua4cf\uac00-\ud7a3\uf900-\ufaff\ufe30-\ufe4f\uff00-\uff60\uffe0-\uffe6]/.test(ch);
    const len=t=>[...t].reduce((n,ch)=>n+(wide(ch)?2:1),0),body=grid.length>1?grid.slice(1):grid;
    const aligns=Array.from({length:cols},(_,c)=>{const seen=new Set(body.map(row=>row[c].align).filter(Boolean));return seen.size===1?[...seen][0]:'left';});
    const widths=Array.from({length:cols},(_,c)=>Math.max(3,...grid.map(row=>len(row[c].text))));
    const pad=(t,c)=>{const gap=widths[c]-len(t);return aligns[c]==='right'?' '.repeat(gap)+t:aligns[c]==='center'?' '.repeat(gap>>1)+t+' '.repeat(gap-(gap>>1)):t+' '.repeat(gap);};
    const line=cells=>'| '+cells.join(' | ')+' |';
    const rule=aligns.map((a,c)=>a==='right'?'-'.repeat(widths[c]-1)+':':a==='center'?':'+'-'.repeat(widths[c]-2)+':':'-'.repeat(widths[c]));
    const text=[line(grid[0].map((x,c)=>pad(x.text,c))),line(rule),...grid.slice(1).map(row=>line(row.map((x,c)=>pad(x.text,c))))].join('\n');
    return {text,rows:grid.length,cols,empty:grid.every(row=>row.every(x=>!x.text))};
  }
  // Tab-separated text as Excel reads it: a field that starts with " runs to its closing " (holding tabs, line breaks
  // and "" for "). A " that never closes (text copied from a sentence, "Hello) is an ordinary character, as Excel
  // pastes such text as it is.
  function parseTSV(text,literal=new Set()) {
    const rows=[];let row=[],cell='',quoted=false,opened=-1;
    const src=text.replace(/\r\n/g,'\n').replace(/\r/g,'\n');
    for(let i=0;i<src.length;i++){const ch=src[i];if(ch==='"'&&quoted&&src[i+1]==='"'){cell+='"';i++;}else if(ch==='"'&&(quoted||cell===''&&!literal.has(i))){quoted=!quoted;if(quoted)opened=i;}else if(ch==='\t'&&!quoted){row.push(cell);cell='';}else if(ch==='\n'&&!quoted){row.push(cell);rows.push(row);row=[];cell='';}else cell+=ch;}
    if(quoted)return parseTSV(text,new Set([...literal,opened]));if(cell!==''||row.length||!rows.length){row.push(cell);rows.push(row);}return rows;
  }
  function paste(s,data,r,c,{valuesOnly=false,dimensions=false,relocate=true}={}) {
    if(r+data.rows>s.rows||c+data.cols>s.cols)throw Error('貼り付け先がシート範囲を超えます');
    const q={r1:r,c1:c,r2:r+data.rows-1,c2:c+data.cols-1};
    // Excel's message for a paste over part of a merged cell (desktop Excel 16, measured).
    if(s.merges.some(m=>overlap(q,m)&&!within(m.r1,m.c1,q)||overlap(q,m)&&!within(m.r2,m.c2,q)))throw Error('この操作は結合したセルには行えません。');
    if(valuesOnly&&s.merges.some(m=>overlap(q,m)))throw Error('結合範囲への値のみ貼り付けは、先に結合を解除してください');
    if(!valuesOnly)s.merges=s.merges.filter(m=>!overlap(m,q));
    each({r1:0,c1:0,r2:data.rows-1,c2:data.cols-1},(rr,cc)=>{
      const cell=clone(data.cells[addr(rr,cc)]||{t:'s',v:''});if(cell.t==='f'&&relocate&&data.source)cell.f=shiftFormula(cell.f,r-data.source.r,c-data.source.c);
      if(valuesOnly)cell.s=clone(get(s,r+rr,c+cc).s||{});s.cells[addr(r+rr,c+cc)]=cell;
    });
    if(!valuesOnly)for(const m of data.merges||[])s.merges.push({r1:m.r1+r,r2:m.r2+r,c1:m.c1+c,c2:m.c2+c});
    if(dimensions){data.colWidths?.forEach((v,i)=>{s.colWidths[c+i]=v;});data.rowHeights?.forEach((v,i)=>{s.rowHeights[r+i]=v;});}
    return q;
  }
  // The text that 「AIに渡す」 hands to Claude Code. By default the state is written as TOON (toon.js, specification 4.4),
  // which says the same as the JSON in fewer characters, between the first line and an end line. The end line is what
  // shows that a TOON text was not cut short: TOON has no closing braces, so a text cut between two lines could
  // otherwise still read as a whole. The JSON form stays exactly as it always was, and is read as before.
  const STATE_FIRST = 'EXCEL_HTML_STATE_V1', STATE_TOON = STATE_FIRST + ' TOON', STATE_END = 'EXCEL_HTML_STATE_END';
  function stateText(state, format = 'toon') {
    if (format === 'json') return STATE_FIRST + '\n' + JSON.stringify(state, null, 2);
    return STATE_TOON + '\n' + TOON.encode(state) + '\n' + STATE_END;
  }
  function readStateText(text) {
    const raw = String(text).replace(/^﻿/, '').trim(), nl = raw.indexOf('\n');
    const first = (nl < 0 ? raw : raw.slice(0, nl)).replace(/[ \t\r]+$/, '');
    if (first === STATE_FIRST) {
      try { return JSON.parse(raw.slice(nl + 1)); }
      catch (e) { throw Error('状態テキストのJSONを読み取れません（途中で切れているか、書き換えられています）: ' + e.message); }
    }
    if (first !== STATE_TOON) throw Error('編集状態はEXCEL_HTML_STATE_V1で始まる完全なテキストを渡してください。');
    const end = raw.lastIndexOf('\n');
    if (nl < 0 || raw.slice(end + 1).replace(/[ \t\r]+$/, '') !== STATE_END)
      throw Error('状態テキストの最後の行が ' + STATE_END + ' ではありません。途中で切れているので、コピーし直したテキストか、エクスポートしたファイルを渡してください。');
    return TOON.decode(end > nl ? raw.slice(nl + 1, end) : '', {firstLine: 2});
  }
  // ---- A typed formula as Excel writes it back, and the format Excel gives its cell (measured on Excel 16.0) ----
  // normalizeFormula: full-width letters, digits and signs outside texts become half width (＝ＳＵＭ（Ａ１） is =SUM(A1),
  // ＂ｘ＂ is "ｘ"; a full-width # is not read, so =＃Ｎ／Ａ is no formula), a full-width space a space; white space at the
  // end goes, a tab outside a text makes it no formula; one parenthesis left open after a function is closed
  // (=SUM(A1:A3 is =SUM(A1:A3), =SUM(A1, is =SUM(A1,); two, or one not after a function, make it no formula); the
  // functions the page computes, references, TRUE, FALSE and errors are written in capitals, names and other functions
  // as typed (=foo(1), and =sum (a1), where the space makes sum a name); a number is written with Excel's 15 digits, in
  // full up to 21 characters (=1E20 is =100000000000000000000, =1E21 is =1E+21, =1.5E-19 stays, =0.30000000000000004 is
  // =0.3); a + right before a number goes (=1++1 is =1+1, =+1 is =1, =+ 1 and =+A1 stay), and a - right before 0
  // (=-0 is =0, =--0 is =-0); a sheet is named as the book names it, in quotes when it needs them ('my data', '2026',
  // 'A1', 'RC', 'TRUE'). Null when Excel does not take the text as a formula: =1+, =SUM((A1, =1,000, =1E308,
  // =ROUND(1.5) (too few arguments), =ABS (-1), and = alone (Excel keeps that as the text "=").
  const SHEET_PLAIN=/^[A-Za-z_\u0080-￿][A-Za-z0-9_.\u0080-￿]*$/;
  const sheetInFormula=n=>!SHEET_PLAIN.test(n)||/^[A-Za-z]{1,3}\d+$/.test(n)||/^(R\d*C?\d*|C\d*)$/i.test(n)||/^(TRUE|FALSE)$/i.test(n)?"'"+n.replace(/'/g,"''")+"'":n;
  function numberInFormula(raw){
    const m=/^(\d*)\.?(\d*)(?:e([+-]?\d+))?$/i.exec(raw);let digits=m[1]+m[2],point=m[1].length+(m[3]?+m[3]:0);
    const lead=digits.match(/^0*/)[0].length;digits=digits.slice(lead,lead+15).replace(/0+$/,'');point-=lead;
    if(!digits)return '0';
    const fixed=point<=0?'0.'+'0'.repeat(-point)+digits:point>=digits.length?digits+'0'.repeat(point-digits.length):digits.slice(0,point)+'.'+digits.slice(point);
    if(fixed.length<=21)return fixed;
    const e=point-1;return digits[0]+(digits.length>1?'.'+digits.slice(1):'')+'E'+(e<0?'-':'+')+String(Math.abs(e)).padStart(2,'0');
  }
  const PREFIX_OPS=new Set(['(',',','+','-','*','/','^','&','=','<>','<','>','<=','>=']);
  function normalizeFormula(text,sheets){
    const names=(Array.isArray(sheets)?sheets:sheets?.sheets?.map(x=>x.name)||[]).map(String);
    const src=String(text??'');let h='',quote='';
    for(let i=0;i<src.length;i++){let ch=src[i];const code=ch.charCodeAt(0);
      if(!quote||quote==='"'&&ch==='＂'||quote==="'"&&ch==='＇'){if(code>=0xff01&&code<=0xff5e&&code!==0xff03)ch=String.fromCharCode(code-0xfee0);else if(ch==='　')ch=' ';}
      if(quote){if(ch===quote){const next=src[i+1]===quote||quote==='"'&&src[i+1]==='＂'||quote==="'"&&src[i+1]==='＇';if(next){h+=ch+quote;i++;continue;}quote='';}}
      else if(ch==='"'||ch==="'")quote=ch;else if(ch==='\t'||ch==='＃')return null;
      h+=ch;}
    h=h.replace(/\s+$/,'');if(h[0]!=='='||quote)return null;
    let tok;try{tok=F.tokens(h);}catch(e){return null;}
    const open=[];for(let i=0;i<tok.length;i++){if(tok[i].k==='(')open.push(i);else if(tok[i].k===')'){if(!open.length)return null;open.pop();}}
    if(open.length>1)return null;
    if(open.length===1){const i=open[0];if(!(i>0&&tok[i-1].k==='id'&&!tok[i].sp)||i===tok.length-1)return null;h+=')';tok=F.tokens(h);}
    let ast;try{ast=F.parse(h);}catch(e){return null;}
    let ok=true;const walk=n=>{if(!ok||!n||typeof n!=='object')return;
      if(n.op==='call'){const a=F.arity(n.name);if(a&&(n.args.length<a[0]||n.args.length>a[1]))ok=false;n.args.forEach(walk);}
      if(n.op==='literal'&&typeof n.v==='number'&&!(Math.abs(n.v)<1e308))ok=false; // Excel's largest is 9.99999999999999E+307
      for(const k of ['x','l','r'])walk(n[k]);};
    walk(ast);if(!ok)return null;
    let out='=',at=1;
    for(let j=0;j<tok.length;j++){const t=tok[j],raw=h.slice(t.at,t.end);let piece=raw;out+=h.slice(at,t.at);at=t.end;
      if((t.k==='+'||t.k==='-')&&(j===0||PREFIX_OPS.has(tok[j-1].k))&&tok[j+1]?.k==='num'&&!tok[j+1].sp&&(t.k==='+'||tok[j+1].v===0))piece='';
      else if(t.k==='num')piece=numberInFormula(raw);
      else if(t.k==='err')piece=raw.toUpperCase();
      else if(t.k==='ref'){const bang=raw[0]==="'"?raw.lastIndexOf("'!")+1:raw.indexOf('!');let sh=bang>0?raw.slice(0,bang):'';
        if(sh){const name=sheetName(sh),found=names.find(n=>F.sameText(n,name));sh=found!==undefined?sheetInFormula(found):sh;}
        piece=(sh?sh+'!':'')+raw.slice(bang+1).toUpperCase();}
      else if(t.k==='id'){const up=raw.toUpperCase(),call=tok[j+1]?.k==='('&&!tok[j+1].sp;if(call?F.arity(up):up==='TRUE'||up==='FALSE')piece=up;}
      out+=piece;}
    return out;
  }
  // formulaFormat: the format Excel gives a cell of format 標準 when a formula is entered into it (round 2 and 6 of the
  // probes): the format of the first operand that has one, through + and -, SUM, AVERAGE, MIN, MAX and MEDIAN (=1+E1,
  // =SUM(1,E2)), and through ROUND, ROUNDUP, ROUNDDOWN, INT, TRUNC and MOD of it; a range gives its top-left cell's;
  // DATE and TODAY give yyyy/m/d, NOW yyyy/m/d h:mm, TIME h:mm AM/PM; SUM makes h:mm:ss [h]:mm:ss. None (null) when two
  // dates meet (=E1-E1, =MAX(E1,E1), =TODAY()-E1: a number of days), after *, /, ^, %, & or a comparison (=E2*1,
  // =E2+E2*0), or from any other function (=ABS(E2), =IF(1,E2), =EDATE(E1,1)); a cell of another sheet gives none.
  function formulaFormat(w,s,formula){
    let ast;try{ast=F.parse(String(formula??''));}catch(e){return null;}
    const POISON={},isDay=f=>/[ydg]/.test(String(f).replace(/"[^"]*"/g,'').replace(/\[[^\]]*\]/g,''));
    const fmtOf=n=>{if(n.sheet!==undefined&&!F.sameText(n.sheet,s.name))return null;const [r1,c1]=coord(n.a),[r2,c2]=coord(n.b||n.a),f=style(w,s,get(s,Math.min(r1,r2),Math.min(c1,c2))).numFmt;return f&&f!=='General'?f:null;};
    const fold=list=>{let out=null,dates=0;for(const x of list){if(x===POISON)return POISON;if(x===null)continue;if(isDay(x)&&++dates>1)return POISON;if(out===null)out=x;}return out;};
    const of=n=>{
      if(n.op==='ref')return fmtOf(n);
      if(n.op==='unary')return of(n.x);
      if(n.op==='binary')return n.sign==='+'||n.sign==='-'?fold([of(n.l),of(n.r)]):POISON;
      if(n.op==='percent')return POISON;
      if(n.op!=='call')return null;
      const name=n.name,a=n.args;
      if(['SUM','AVERAGE','MIN','MAX','MEDIAN'].includes(name)){const f=fold(a.map(of));return name==='SUM'&&f==='h:mm:ss'?'[h]:mm:ss':f;}
      if(['ROUND','ROUNDUP','ROUNDDOWN','INT','TRUNC','MOD'].includes(name))return a.length?of(a[0]):null;
      return name==='DATE'||name==='TODAY'?'yyyy/m/d':name==='NOW'?'yyyy/m/d h:mm':name==='TIME'?'h:mm AM/PM':null;
    };
    const f=of(ast);return typeof f==='string'?f:null;
  }
  return {mapAreas,editText,typedValue,SCHEMA,SIZE_LIMITS,FORMATS,MSO_FORMAT,BORDER_XL,DEFAULT,FONT_ALIAS,CHOICES,CELL_TYPES,FUNCTIONS,FIELDS,stateText,readStateText,selectionArea,splitsMerge,xlCss,excelWouldConvert,blockFormula,generalAlign,
    fontCharset,cssUnescape,parseDecls,parseRules,cssHex,formatFromMso,borderFromCss,styleFromDecls,valueFromDisplay,clone,esc,colName,addr,coord,rect,range,within,overlap,same,each,get,style,mergeAt,expanded,validate,expand,cautions,borderConflicts,width,height,infer,raw,isErr,calculate,evalFormula,display,css,mapRefs,mapRanges,movedFormula,sheetName,shiftFormula,autoFill,rangeData,clipboard,markdown,parseTSV,paste,mergeStyle,ownStyle,normalizeFormula,formulaFormat,formatOf,EXCEL_FORMAT,formatColor,circularCells,
    isSvg,pictureSrc,svgInfo,pictureProblem,findText,findMatcher,findCells,findNext,replaceText,replaceCell,mapSvgText,bindText,boundSvg,svgBindNames,
    SHAPES:S,shapeStyleProblem,cellRefProblem,shapeText,textBindNames,
    sheetView,sheetKey,sheetNameInvalid,renameSheetRefs,
    drawingKind,drawings,setDrawings,eachDrawing,defaultDrawingName,drawingNames,isQuarter,boundBox,drawingSize,drawingLayout,anchorAt,seenBox,boxInParent,findDrawing,placeDrawings,groupDrawings,ungroupDrawing,
    removeDrawings,unlinkMissing,reorderDrawings,scaleDrawing,alignDrawings,sitesOf,siteOf,rerouteConnectors,fitConnectors,isQuarter};
});
