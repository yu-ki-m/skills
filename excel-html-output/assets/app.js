(function(){
 'use strict';
 const C=window.ExcelHTMLCore,$=id=>document.getElementById(id);
 // Connectors written without their route (a book written by hand) are routed to what they connect.
 let book=C.fitConnectors(C.validate(JSON.parse($('workbook-data').textContent)));
 // Picture bytes are kept out of `book`, so undo snapshots and change checks stay small; stateText() puts them back.
 const assets=new Map(Object.entries(book.assets||{}));delete book.assets;
 let baseline=C.clone(book),savedState=JSON.stringify(book);
 let selected={r1:0,c1:0,r2:0,c2:0},anchor=[0,0],active=[0,0],extent=[0,0],editing=false,composing=false,formulaEditing=false,lineBreakTyped=false;
 // Where the cursor is inside the merged cell it is on: Excel goes on from the row (column) it came in by, so ↑ into a
 // merged title from B2 and ↓ again is B2 (measured). null: the merged cell was chosen otherwise (its top left).
 let lane=null;
 // editMode: Excel's 入力 (typing started the entry: the arrow keys end it and move) or 編集 (F2, a double-click, the
 // formula bar: the arrow keys move the insertion point); F2 switches between them. point: the reference that the arrow
 // keys or a click put into a formula being entered (Excel's 参照 mode). tabStart: the column where a run of Tab began.
 let editMode='enter',point=null,tabStart=null,keepTab=false,dragTimer=null,dragEvent=null;
 let history=[],future=[],drag=null,resize=null,fill=null,clipboardLocal=null,renderCache=new Map();
 const grid=$('grid'),viewport=$('viewport'),editor=$('cell-editor');
 const sheet=()=>book.sheets.find(s=>s.id===book.activeSheet);
 const stAt=(r,c)=>C.style(book,sheet(),C.get(sheet(),r,c));
 const valueAt=(r,c)=>C.calculate(book,sheet(),r,c,new Set(),renderCache);
 const labelAt=(r,c)=>C.display(valueAt(r,c),stAt(r,c).numFmt);
 // Excel draws the line breaks in a cell only while its text wraps. Without wrapping it draws the text as one line, with
 // the breaks left out, so the text spills into empty cells like any other (measured in desktop Excel 16.0). The value
 // keeps its line breaks.
 const shownText=(label,st)=>st.wrap?label:label.replace(/[\r\n]/g,'');
 const say=text=>{$('status').textContent=text;};
 // The page's controls (ribbon, menus) do not change, so each list of them is looked up once: a search of the page goes
 // through every cell of the grid as well.
 const controlLists=new Map(),controls=sel=>{let list=controlLists.get(sel);if(!list)controlLists.set(sel,list=[...document.querySelectorAll(sel)]);return list;};
 // Each sheet's view (zoom, active cell, selection, scroll) is kept in views, apart from the book, as Excel keeps one per
 // sheet: looking at another sheet, zooming, selecting or scrolling is no edit (Excel's Saved stays True: measured), and
 // undo leaves it. book.view holds only the zoom of the sheet in view, which the drawing reads; the state text carries
 // the views of all sheets (handoffState). A book of older pages has one view (book.view), the open sheet's.
 const views=new Map(book.sheets.map(s=>[s.id,C.sheetView(book,s)]));for(const s of book.sheets)delete s.view;book.view={zoom:views.get(book.activeSheet).zoom};
 const content=()=>JSON.stringify({...book,activeSheet:undefined,view:undefined}),dirty=()=>content()!==savedState;savedState=content();
 // closed(dlg) resolves as soon as the dialog has closed (a MutationObserver of its open attribute, run before any later
 // event), and every dialog that closes gives the focus back to the sheet then: its close event comes in a later task,
 // after what the person did next (a click in the name box right after Esc would lose its focus to the sheet).
 const closing=new Map();new MutationObserver(list=>{for(const {target:d,oldValue} of list){if(d.tagName!=='DIALOG'||d.open||oldValue===null)continue;
   const fns=closing.get(d)||[];closing.delete(d);for(const fn of fns)fn();focusGrid();}}).observe(document.body,{subtree:true,attributes:true,attributeFilter:['open'],attributeOldValue:true});
 function closed(dlg){return new Promise(resolve=>{if(!closing.has(dlg))closing.set(dlg,[]);closing.get(dlg).push(resolve);});}
 function message(title,body,{input,confirm=false}={}){const dlg=$('message-dialog');dlg.returnValue='';$('message-title').textContent=title;$('message-body').textContent=body;$('message-input').hidden=input===undefined;$('message-input').value=input??'';dlg.showModal();if(input!==undefined){$('message-input').focus();$('message-input').select();}return closed(dlg).then(()=>dlg.returnValue==='ok'?(input===undefined?true:$('message-input').value):null);}
 const error=e=>{say(e.message||String(e));void message('操作を完了できません',e.message||String(e));};
 // key: the book as bookKey wrote it, when the caller has it (the copy is then read from it, with the book's view).
 function checkpoint(key){const b=key?JSON.parse(key):C.clone(book);if(key)b.view=C.clone(book.view);return {book:b,selected:{...selected},active:[...active],anchor:[...anchor],extent:[...extent]};}
 // Keeps the view of the sheet in view; its scroll only when leaving it (scroll), since a change made in a transaction
 // may already show another sheet (an added one) whose scroll is yet to be set.
 function syncView(scroll=false){const v=views.get(book.activeSheet)||{};views.set(book.activeSheet,{zoom:book.view.zoom,active:[...active],selection:{...selected},scrollTop:scroll?viewport.scrollTop:v.scrollTop??0,scrollLeft:scroll?viewport.scrollLeft:v.scrollLeft??0});}
 // Shows the view kept for the active sheet (Excel: each sheet opens with its own selection, active cell, scroll and
 // zoom; a new sheet at A1, 100%); render, then restoreScroll, show it. enterSheet goes to sheet id keeping the view of
 // the sheet left.
 function loadView(){const v=views.get(book.activeSheet)||{};book.view={zoom:v.zoom??100};active=v.active?[...v.active]:v.selection?[v.selection.r1,v.selection.c1]:[0,0];selected=v.selection?{...v.selection}:C.rect(active);anchor=[...active];extent=[selected.r1===active[0]?selected.r2:selected.r1,selected.c1===active[1]?selected.c2:selected.c1];}
 function restoreScroll(){const v=views.get(book.activeSheet)||{};viewport.scrollTop=v.scrollTop??0;viewport.scrollLeft=v.scrollLeft??0;}
 function enterSheet(id){syncView(true);book.activeSheet=id;loadView();}
 function fitAnchors(s,old){if(!old||old.rows!==s.rows||old.cols!==s.cols)return;for(const p of C.drawings(s)){const h=C.height(s,p.r),w=C.width(s,p.c);if(h<C.height(old,p.r)&&p.y>h)p.y=h;if(w<C.width(old,p.c)&&p.x>w)p.x=w;}}
 // A step to undo is kept only when the book changed: the view (selection, scroll, zoom) that syncView writes into it
 // changes with every click, so it is left out of the comparison (a 「すべて置換」 that finds nothing is no step). A
 // command ends Excel's copy mode (the moving border of a copied range), except a paste of what was copied.
 const bookKey=b=>JSON.stringify(b,(k,v)=>k==='view'?undefined:v);
 function transaction(fn,{keepMarquee=false}={}){if(commit()===false)return false;const key0=bookKey(book),before=checkpoint(key0),names=C.drawingNames(sheet()),at=book.activeSheet;try{fn();if(book.activeSheet===at)keepNames(sheet(),names);const s=sheet();fitAnchors(s,before.book.sheets.find(x=>x.id===s.id));C.rerouteConnectors(s,before.book.sheets.find(x=>x.id===s.id));active=[Math.min(s.rows-1,active[0]),Math.min(s.cols-1,active[1])];selected=C.rect([Math.min(s.rows-1,selected.r1),Math.min(s.cols-1,selected.c1)],[Math.min(s.rows-1,selected.r2),Math.min(s.cols-1,selected.c2)]);syncView();C.validate(book,{assetsDetached:true});if(key0!==bookKey(book)){before.after=selectionOf({selected,active,anchor,extent});history.push(before);if(history.length>100)history.shift();future=[];}if(!keepMarquee)endMarquee();
     const old=book.activeSheet===at&&before.book.sheets.find(x=>x.id===s.id),follow=old?followRows(old,s):null;render();if(follow?.()){C.rerouteConnectors(s,old);render();}return true;}catch(e){book=before.book;selected=before.selected;active=before.active;anchor=before.anchor;extent=before.extent;render();error(e);return false;}}
 // Undo and redo can change the sheet in view (a sheet added or deleted); the sheet then shown opens with its active cell
 // in view, not where the other sheet was scrolled to. As Excel's, undo selects where the step was made and redo what
 // the step left selected (the cell an entry went into, the cells moved or pasted): a step keeps the selection it left
 // (after, from transaction), and the step kept for the other way takes the two the other way round.
 const selectionOf=v=>({selected:{...v.selected},active:[...v.active],anchor:[...v.anchor],extent:[...v.extent]});
 // The zoom is a view, which Excel's undo leaves as it is: the sheet keeps its zoom, another sheet shows its own.
 function undo(redo=false){commit();endMarquee();const from=redo?future:history,to=redo?history:future;if(!from.length)return;const state=from.pop(),other=state.book.activeSheet!==book.activeSheet,was=[...chosen],had=new Set();to.push(other?checkpoint():{...checkpoint(),...selectionOf(state.after||state),after:selectionOf(state)});C.eachDrawing(sheet(),p=>had.add(p.id));if(other)syncView(true);state.book.view={zoom:other?views.get(state.book.activeSheet)?.zoom??100:book.view.zoom};
   chosen=[];book=state.book;selected=state.selected;active=state.active;anchor=state.anchor;extent=state.extent;
   if(!other){const back=C.drawings(sheet()).map(p=>p.id).filter(id=>!had.has(id));chosen=back.length?back:was.filter(id=>C.findDrawing(sheet(),id));}render();if(other){viewport.scrollTo(0,0);reveal(...active);}focusGrid();say(redo?'やり直しました':'元に戻しました');}
 // The height of a cell's content: the row's height less its bottom border as the browser draws it. A border of bw css
 // px is drawn floor(bw x zoom x screen scale) screen pixels wide, and at least one, so under 100% (zoom or screen scale)
 // a 1px line is drawn wider than 1px; taking that from the content keeps the row at its height, under the drawings.
 function cellInner(h,bw){const k=zoomFactor()*(window.devicePixelRatio||1),drawn=bw>0?(bw*k>=1?Math.floor(bw*k+1e-6):1)/k:0;return Math.max(0,h-Math.max(bw,drawn));}
 // The last cell (Ctrl+End): of the cells holding a value, a link or a format of their own, and of the merged cells. A cell
 // holding only the default format (as older pages wrote formatting whole rows or columns back) does not count.
 function used(s=sheet()){let r2=0,c2=0;for(const [a,cell] of Object.entries(s.cells)){if(cell.t==='s'&&(cell.v===''||cell.v==null)&&!cell.link&&!C.ownStyle(book,s,C.style(book,s,cell)))continue;const [r,c]=C.coord(a);r2=Math.max(r2,r);c2=Math.max(c2,c);}for(const m of s.merges){r2=Math.max(r2,m.r2);c2=Math.max(c2,m.c2);}return {r1:0,c1:0,r2,c2};}
 // Excel's in-cell layout: text that does not fit spills into empty neighbours (gridlines under it vanish);
 // General numbers drop decimals, then go exponential; other numbers that do not fit show ####.
 const measureCtx=document.createElement('canvas').getContext('2d'),measureCache=new Map();
 function textWidth(text,st){const font=(st.italic?'italic ':'')+(st.bold?'700 ':'400 ')+st.size+'pt "'+st.font+'", sans-serif',key=font+'\u0000'+text;let w=measureCache.get(key);if(w===undefined){measureCtx.font=font;w=Math.max(0,...String(text).split('\n').map(l=>measureCtx.measureText(l).width));if(measureCache.size>20000)measureCache.clear();measureCache.set(key,w);}return w;}
 // What a value shows when it does not fit its column, as Excel 16.0 shows it (measured at every width from 13px to
 // 124px). A General number, and a number in a cell formatted @, becomes the text nearest the value that fits, with
 // fewer decimals or as 1.2E-06 (0.123 in a narrow column is 0, -0.5 is -1, -0.0000123 is -0, 0.00005 is 5E-05). A
 // number in another format, TRUE and FALSE, and an error show # across the cell, as many as the column holds of Excel's
 // 8px digits (4 in 40px), as does a date out of Excel's days (display gives ########). Excel lays a General number
 // out in 8px slots (a leading minus 6px) and its glyphs must fit too (E and + are wider than a digit); TRUE, FALSE and
 // the errors fit by their own widths (XL_TEXT). All are for Excel's default 11pt font, scaled by the cell's size.
 const XL_TEXT={TRUE:38,FALSE:45,'#N/A':35,'#DIV/0!':52,'#VALUE!':60,'#REF!':40,'#NAME?':58,'#NUM!':47,'#NULL!':51};
 const xlFits=(t,avail,k)=>{let slot=0,real=0;[...t].forEach((ch,i)=>{slot+=ch==='-'&&!i?6:8;real+=ch==='-'?6.4:ch==='E'?10.5:ch==='+'?10:ch==='.'?3.8:7.4;});return Math.max(slot,real)*k<=avail;};
 const hashes=(width,st)=>'#'.repeat(Math.max(1,Math.floor((width-5)/(8*st.size/11))));
 function fitNumber(value,st,width){
   const label=C.display(value,st.numFmt),k=st.size/11;
   if(st.numFmt==='General'||st.numFmt==='@'){if(xlFits(label,width-5,k))return label;
     const sign=value<0?'-':'',a=Math.abs(value),list=[];
     for(let d=12;d>=0;d--)list.push(sign+C.display(a,d?'0.'+'0'.repeat(d):'0').replace(/(\.\d*?)0+$/,'$1').replace(/\.$/,''));
     for(let p=10;p>=1;p--)list.push(sign+C.display(a,(p>1?'0.'+'0'.repeat(p-1):'0')+'E+00').replace(/\.?0+E/,'E'));
     const fit=list.filter(t=>t.length<=label.length&&xlFits(t,width-5,k)).sort((x,y)=>Math.abs(Number(x)-value)-Math.abs(Number(y)-value));
     return fit.length?fit[0]:hashes(width,st);}
   return !/^#+$/.test(label)&&textWidth(label,st)<=width-6?label:hashes(width,st);
 }
 function layoutRow(s,info){
   for(let c=0;c<info.length;c++){const x=info[c];if(!x||x.merged||!x.label)continue;
     const avail=C.width(s,c)-6-x.st.indent*9,width=avail+6;
     if(typeof x.value==='number'){const t=fitNumber(x.value,x.st,width);if(t!==x.label)x.span.textContent=t;continue;}
     // TRUE and FALSE, and errors, do not spill into the next cell: what does not fit is # across the cell, as in Excel.
     if(typeof x.value==='boolean'||C.isErr(x.value)){const w=XL_TEXT[x.label];if(w!==undefined?w*x.st.size/11>width-5:textWidth(x.label,x.st)>avail)x.span.textContent=hashes(width,x.st);continue;}
     if(x.st.wrap||typeof x.value!=='string'||C.isErr(x.value))continue;
     let extra=textWidth(x.label,x.st)-avail;if(extra<=0)continue;
     const free=cc=>cc>=0&&cc<info.length&&info[cc]&&!info[cc].merged&&info[cc].empty&&info[cc].frozen===x.frozen;
     const align=x.st.align==='general'?'left':x.st.align;let left=0,right=0;
     let cont=null;
     if(align==='left'){let cc=c+1;for(;extra>0&&free(cc);cc++){right+=C.width(s,cc);extra-=C.width(s,cc);info[cc-1].td.classList.add('ov-r');}
       // Like Excel, text in a frozen column goes on across the frozen line. The part right of the line is drawn by the first
       // unfrozen empty cell, shifted back to where the text starts, so that it scrolls with the unfrozen cells.
       const open=k=>k<info.length&&info[k]&&!info[k].merged&&info[k].empty&&!info[k].frozen;
       if(extra>0&&x.frozen&&open(cc)){let more=0;for(let k=cc;extra>0&&open(k);k++){more+=C.width(s,k);extra-=C.width(s,k);if(k>cc)info[k-1].td.classList.add('ov-r');}cont={cell:info[cc],at:cc,more};right+=3;}}
     else if(align==='right')for(let cc=c-1;extra>0&&free(cc);cc--){left+=C.width(s,cc);extra-=C.width(s,cc);info[cc].td.classList.add('ov-r');}
     else for(let k=1;extra>0&&free(c-k)&&free(c+k);k++){left+=C.width(s,c-k);right+=C.width(s,c+k);extra-=C.width(s,c-k)+C.width(s,c+k);info[c-k].td.classList.add('ov-r');info[c+k-1].td.classList.add('ov-r');}
     if(left||right){x.td.classList.add('ov');if(x.td.style.position==='sticky')x.td.style.zIndex=String(+x.td.style.zIndex+1);x.span.style.width=(avail+left+right)+'px';x.span.style.marginLeft=(-left)+'px';}
     if(cont){const y=cont.cell,f=x.td.style,pad=st=>3+((st.align==='general'?'left':st.align)==='right'?0:st.indent*9);let shift=pad(y.st)-pad(x.st);for(let k=c;k<cont.at;k++)shift+=C.width(s,k);
       Object.assign(y.span.style,{fontFamily:f.fontFamily,fontSize:f.fontSize,fontWeight:f.fontWeight,fontStyle:f.fontStyle,textDecoration:f.textDecoration,color:f.color,whiteSpace:'pre',textAlign:'left',width:(avail+right-3+cont.more)+'px',marginLeft:(-shift)+'px'});
       y.span.textContent=x.label;y.span.parentElement.style.justifyContent=x.span.parentElement.style.justifyContent;y.td.classList.add('ov');if(y.td.style.position==='sticky')y.td.style.zIndex=String(+y.td.style.zIndex+1);}
   }
 }
 // Excel keeps one line per cell edge, but each cell here draws its own borders. A left or top border is therefore handed to the
 // neighbour's right or bottom side (unless the neighbour has its own), so that the edge is drawn once and not twice.
 function joinBorders(td,st,q,edges){td._own={right:st.borderRight!=='none',bottom:st.borderBottom!=='none'};
   if(st.borderLeft!=='none'&&q.c1>0&&handBorder(st,'borderLeft',Array.from({length:q.r2-q.r1+1},(_,i)=>C.addr(q.r1+i,q.c1-1)),'right','borderRight',edges))td.style.borderLeft='';
   if(st.borderTop!=='none'&&q.r1>0&&handBorder(st,'borderTop',Array.from({length:q.c2-q.c1+1},(_,i)=>C.addr(q.r1-1,q.c1+i)),'bottom','borderBottom',edges))td.style.borderTop='';}
 function handBorder(st,side,list,key,prop,edges){let all=true;for(const a of list){const n=edges.get(a);if(!n){all=false;continue;}const o=n._own;if(!o[key]){n.style[prop]=st[side];o[key]=true;}}return all;}
 // The grid is built once; after that only the rows whose cells changed are built again, with the row above each (the
 // rows hand each other their borders) and all the rows of a merged cell among them. A sheet of 500 x 100 cells took
 // seconds to build after each entry. A change of the sheet's size, rows' heights, columns' widths, merges, frozen
 // panes, gridlines, default format, the zoom or the screen scale builds the whole grid.
 let drawn=null;
 function gridKey(s){return JSON.stringify([s.id,s.rows,s.cols,s.merges,s.colWidths,s.rowHeights,s.freeze,s.gridlines,s.defaultStyle,book.defaultStyle,zoomFactor(),window.devicePixelRatio||1]);}
 function rowKeys(s){const keys=new Array(s.rows).fill('');for(const a in s.cells){const cell=s.cells[a],[r,c]=C.coord(a);if(r<s.rows&&c<s.cols)keys[r]+=c+JSON.stringify(cell)+(cell.t==='f'?'\u0001'+String(valueAt(r,c)):'')+'\u0002';}return keys;}
 function gridContext(s,fresh,whole){const mergeMap=new Map(),tops=[24],lefts=[42];for(const m of s.merges)C.each(m,(r,c)=>mergeMap.set(C.addr(r,c),m));for(let r=0;r<s.rows;r++)tops.push(tops[r]+C.height(s,r));for(let c=0;c<s.cols;c++)lefts.push(lefts[c]+C.width(s,c));
   const fz=freezeOf(s),split=new Map(),partsOf=m=>{if(!split.has(m))split.set(m,mergeParts(m,fz));return split.get(m);};
   // Cells of rows not built again are the ones in the page (a merged cell drawn in parts: the part holding the cell).
   const live=a=>{const m=mergeMap.get(a);if(!m)return $('cell-'+a)||undefined;const parts=partsOf(m),[r,c]=C.coord(a),p=parts&&parts.find(q=>C.within(r,c,q));return (p&&p!==parts[0]?$('part-'+C.addr(p.r1,p.c1)):$('cell-'+C.addr(m.r1,m.c1)))||undefined;};
   return {mergeMap,tops,lefts,fz,partsOf,edges:{get:a=>fresh.get(a)||(whole?undefined:live(a)),set:(a,td)=>fresh.set(a,td)}};}
 // The frozen panes of sheet s: rows top..rows-1 and columns left..cols-1 stay in view. offY / offX: the height of the rows
 // above the frozen part and the width of the columns left of it, which are not seen while frozen (panes Excel froze
 // while scrolled: its top pane cannot be scrolled).
 function freezeOf(s){const f=s.freeze||{},rows=f.rows||0,cols=f.cols||0,top=rows?f.topRow||0:0,left=cols?f.leftCol||0:0;let offY=0,offX=0;for(let r=0;r<top;r++)offY+=C.height(s,r);for(let c=0;c<left;c++)offX+=C.width(s,c);return {rows,cols,top,left,offY,offX};}
 // A merged cell across the line of frozen panes (Excel allows it) is drawn in parts, one in each pane, each showing its
 // share of the whole merged cell, so that the part in the frozen pane stays while the rest moves with its rows or
 // columns, as Excel draws it. null when the merged cell lies in one pane.
 function mergeParts(m,z){const cut=(a,b,at)=>{const out=[];let from=a;for(const p of at)if(p>a&&p<=b){out.push([from,p-1]);from=p;}out.push([from,b]);return out;};
   const rs=cut(m.r1,m.r2,z.rows?[z.top,z.rows]:[]),cs=cut(m.c1,m.c2,z.cols?[z.left,z.cols]:[]);if(rs.length===1&&cs.length===1)return null;return rs.flatMap(([r1,r2])=>cs.map(([c1,c2])=>({r1,c1,r2,c2})));}
 // Excel draws a thin dark line along the edges of frozen panes, also over lines of cells and text running across.
 const FREEZE_LINE='#8c8c8c';
 function buildRow(s,r,ctx){const z=ctx.fz,top=ctx.tops[r]-z.offY,fr=r>=z.top&&r<z.rows,tr=document.createElement('tr');tr.style.height=C.height(s,r)+'px';const rh=document.createElement('th');rh.className='row-head';rh.dataset.row=r;rh.scope='row';rh.setAttribute('aria-label',(r+1)+'行');rh.innerHTML=(r+1)+'<span class="row-resize" data-resize-row="'+r+'"></span>';if(fr){rh.style.top=top+'px';rh.style.zIndex='18';}tr.append(rh);
   const rowInfo=[];
   for(let c=0;c<s.cols;c++){const a=C.addr(r,c),m=ctx.mergeMap.get(a),left=ctx.lefts[c]-z.offX,parts=m&&ctx.partsOf(m),p=parts&&parts.find(q=>q.r1===r&&q.c1===c);if(m&&!(parts?p:m.r1===r&&m.c1===c)){rowInfo[c]={merged:true};continue;}
     const main=!parts||p===parts[0],q=p||m||{r1:r,c1:c,r2:r,c2:c},[vr,vc]=m?[m.r1,m.c1]:[r,c],cell=C.get(s,vr,vc),ms=m?C.mergeStyle(book,s,m):stAt(r,c),value=valueAt(vr,vc),td=document.createElement('td');
     const st=p?{...ms,borderTop:p.r1===m.r1?ms.borderTop:'none',borderBottom:p.r2===m.r2?ms.borderBottom:'none',borderLeft:p.c1===m.c1?ms.borderLeft:'none',borderRight:p.c2===m.c2?ms.borderRight:'none'}:ms,label=C.display(value,st.numFmt);td.dataset.r=r;td.dataset.c=c;
     if(main){td.id='cell-'+C.addr(vr,vc);td.setAttribute('role','gridcell');td.setAttribute('aria-label',C.addr(vr,vc)+(label?' '+label:''));}else{td.id='part-'+a;td.setAttribute('aria-hidden','true');const head=ctx.edges.get(C.addr(m.r1,m.c1));if(head)head._parts=[...(head._parts||[]),td];}td.title=cell.link?cell.link+' - クリックするとリンク先に移動します。クリックしたままにすると、セルを選択できます。':cell.t==='f'?cell.f:label;
     td.style.cssText=C.css(st,value);if(cell.link)linkLook(td,cell,st);C.each(q,(rr,cc)=>ctx.edges.set(C.addr(rr,cc),td));joinBorders(td,st,q,ctx.edges);let hh=0;for(let rr=q.r1;rr<=q.r2;rr++)hh+=C.height(s,rr);if(m){td.rowSpan=q.r2-r+1;td.colSpan=q.c2-c+1;}
     const div=document.createElement('div');let box=div;div.style.justifyContent=st.valign==='top'?'flex-start':st.valign==='middle'?'center':'flex-end';
     // Each part of a merged cell drawn in parts holds the whole merged cell, moved to the part's place in it.
     if(parts){let fh=0,fw=0;for(let rr=m.r1;rr<=m.r2;rr++)fh+=C.height(s,rr);for(let cc=m.c1;cc<=m.c2;cc++)fw+=C.width(s,cc);div.style.height=cellInner(hh,1)+'px';box=document.createElement('div');
       Object.assign(box.style,{display:'flex',flexDirection:'column',flex:'none',justifyContent:div.style.justifyContent,height:cellInner(fh,1)+'px',width:Math.max(0,fw-(parseFloat(td.style.paddingLeft)||0)-(parseFloat(td.style.paddingRight)||0))+'px',marginTop:-(ctx.tops[r]-ctx.tops[m.r1])+'px',marginLeft:-(ctx.lefts[c]-ctx.lefts[m.c1])+'px'});div.style.justifyContent='flex-start';div.append(box);td._split=true;}
     else{div.style.height=cellInner(hh,1)+'px';td._height=hh;}
     const text=document.createElement('span');text.className='cell-text';text.textContent=shownText(label,st);if(st.wrap){text.style.whiteSpace='pre-wrap';text.style.overflowWrap='anywhere';}else text.style.whiteSpace='pre';box.append(text);td.append(div);rowInfo[c]={td,span:text,label:text.textContent,value,st,merged:!!m,frozen:c>=z.left&&c<z.cols,empty:cell.t!=='f'&&(cell.v===''||cell.v==null)};
     const fc=c>=z.left&&c<z.cols;if(fr||fc){td.style.position='sticky';td.style.zIndex=fr&&fc?'6':'4';if(st.fill==='none')td.style.backgroundColor='#fff';if(fr)td.style.top=top+'px';if(fc)td.style.left=left+'px';}if(cell.link)td.dataset.link=cell.link;
     if(z.rows>z.top&&q.r2===z.rows-1&&st.borderBottom==='none')td.style.borderBottomColor=FREEZE_LINE;else if(p&&q.r2<m.r2)td.style.borderBottomColor='transparent';
     if(z.cols>z.left&&q.c2===z.cols-1&&st.borderRight==='none')td.style.borderRightColor=FREEZE_LINE;else if(p&&q.c2<m.c2)td.style.borderRightColor='transparent';tr.append(td);
   }layoutRow(s,rowInfo);return tr;}
 // A row is as tall as its height, as in Excel, also where a cell has a bottom border wider than the 1px gridline (its
 // own, or one handed to it by the cell below): the cell's content is that much lower.
 function fitBottom(td){const bw=parseFloat(td.style.borderBottomWidth);if(Number.isFinite(bw)&&bw!==1&&td._height)td.firstChild.style.height=cellInner(td._height,bw)+'px';}
 function buildGrid(s,key,keys){
   const frag=document.createDocumentFragment(),cols=document.createElement('colgroup');let cg='<col style="width:42px">';for(let c=0;c<s.cols;c++)cg+='<col style="width:'+C.width(s,c)+'px">';cols.innerHTML=cg;frag.append(cols);
   const thead=document.createElement('thead'),header=document.createElement('tr');header.innerHTML='<th class="corner" data-corner="true" aria-label="すべて選択">◢</th>';
   const fz=freezeOf(s);let left=42;for(let c=0;c<s.cols;c++){const th=document.createElement('th');th.scope='col';th.dataset.col=c;th.setAttribute('aria-label',C.colName(c)+'列');th.innerHTML=C.colName(c)+'<span class="col-resize" data-resize-col="'+c+'"></span>';if(c>=fz.left&&c<fz.cols){th.style.left=(left-fz.offX)+'px';th.style.zIndex='18';}left+=C.width(s,c);header.append(th);}thead.append(header);frag.append(thead);
   const body=document.createElement('tbody'),ctx=gridContext(s,new Map(),true);for(let r=0;r<s.rows;r++)body.append(buildRow(s,r,ctx));
   for(const td of body.querySelectorAll('td'))fitBottom(td);
   frag.append(body);grid.replaceChildren(frag);grid.style.width=(42+Array.from({length:s.cols},(_,c)=>C.width(s,c)).reduce((a,b)=>a+b,0))+'px';drawn={key,keys};}
 function patchRows(s,keys,body){const old=drawn.keys,again=new Set();
   for(let r=0;r<s.rows;r++)if(keys[r]!==old[r]){again.add(r);if(r>0)again.add(r-1);}
   drawn.keys=keys;if(!again.size)return;
   for(let grew=true;grew;){grew=false;for(const m of s.merges){let hit=false;for(let r=m.r1;r<=m.r2&&!hit;r++)hit=again.has(r);if(hit)for(let r=m.r1;r<=m.r2;r++)if(!again.has(r)){again.add(r);grew=true;}}}
   const rows=[...again].sort((a,b)=>a-b),ctx=gridContext(s,new Map(),false),built=rows.map(r=>[r,buildRow(s,r,ctx)]);
   // The row under a row built again hands it its top borders, as when the whole grid is built.
   for(const r of rows){const below=r+1;if(below>=s.rows||again.has(below))continue;for(let c=0;c<s.cols;c++){const a=C.addr(below,c),m=ctx.mergeMap.get(a);if(m&&(m.r1!==below||m.c1!==c))continue;const st=stAt(below,c),q=m||{r1:below,c1:c,r2:below,c2:c};if(st.borderTop!=='none')handBorder(st,'borderTop',Array.from({length:q.c2-q.c1+1},(_,i)=>C.addr(q.r1-1,q.c1+i)),'bottom','borderBottom',ctx.edges);}}
   for(const [r,tr] of built){for(const td of tr.querySelectorAll('td'))fitBottom(td);body.replaceChild(tr,body.rows[r]);}}
 function render(){
   renderCache=new Map();const s=sheet();document.title=book.title;$('book-title').value=book.title;
   const key=gridKey(s),keys=rowKeys(s),body=grid.tBodies[0];if(drawn&&drawn.key===key&&body&&body.rows.length===s.rows)patchRows(s,keys,body);else buildGrid(s,key,keys);
   {const circ=C.circularCells(book,s,renderCache);$('circular').hidden=!circ.length;$('circular').textContent=circ.length?'循環参照があります（セル '+circ.slice(0,5).join('、')+(circ.length>5?' など':'')+'）。計算結果は 0 になります。':'';} // F-16
   clampScroll();grid.classList.toggle('no-grid',s.gridlines===false);renderPictures();
   drawTabs();
   $('sheet-surface').style.zoom=(book.view?.zoom??100)/100;$('sheet-surface').style.setProperty('--hz',String(100/(book.view?.zoom??100)));$('zoom').value=book.view?.zoom??100;$('zoom-label').textContent=(book.view?.zoom??100)+'%';
   const clamp=p=>[Math.max(0,Math.min(s.rows-1,p[0])),Math.max(0,Math.min(s.cols-1,p[1]))];active=clamp(active);anchor=clamp(anchor);selected=C.selectionArea(s,C.rect(clamp([selected.r1,selected.c1]),clamp([selected.r2,selected.c2])));paintSelection();
   controls('[data-action="undo"]').forEach(b=>b.disabled=!history.length);controls('[data-action="redo"]').forEach(b=>b.disabled=!future.length);
   $('dirty-state').textContent=dirty()?'編集あり · AIへ書き出し':'書き出し済み / 元の状態';
 }
 function cellElement(r,c){const m=C.mergeAt(sheet(),r,c);return $('cell-'+C.addr(m?m.r1:r,m?m.c1:c));}
 // Places el over the rows and columns of q, measured on their headers (which stay with frozen cells): a corner cell
 // hidden in a merged cell would put the edge at that merged cell's edge, outside q when q holds only part of it.
 function positionRect(el,q){const head=sel=>grid.querySelector(sel)?.getBoundingClientRect(),l=head('th[data-col="'+q.c1+'"]'),r=head('th[data-col="'+q.c2+'"]'),t=head('th[data-row="'+q.r1+'"]'),b=head('th[data-row="'+q.r2+'"]');if(!l||!r||!t||!b)return;const sr=$('sheet-surface').getBoundingClientRect(),z=(book.view?.zoom??100)/100;Object.assign(el.style,{left:(l.left-sr.left)/z+'px',top:(t.top-sr.top)/z+'px',width:(r.right-l.left)/z+'px',height:(b.bottom-t.top)/z+'px'});}
 // The cells and headers painted as selected are kept, so that painting another selection takes the paint off them
 // alone (searching the grid for them took a tenth of a second on a sheet of 500 x 100 cells, at each arrow key).
 let painted=[];
 function paintSelection(){
   for(const el of painted)el.classList.remove('selected-cell','active-cell','selected-head');painted=[];const mark=(el,k)=>{if(el)for(const x of [el,...(el._parts||[])]){x.classList.add(k);painted.push(x);}};
   C.each(selected,(r,c)=>mark(cellElement(r,c),'selected-cell'));mark(cellElement(...active),'active-cell');
   const heads=grid.tHead?.rows[0]?.cells,body=grid.tBodies[0];for(let c=selected.c1;c<=selected.c2;c++)mark(heads?.[c+1],'selected-head');for(let r=selected.r1;r<=selected.r2;r++)mark(body?.rows[r]?.cells[0],'selected-head');
   // The name box shows the active cell (a merged cell's top left), as Excel's does; the selection's range is kept on the
   // selection frame.
   $('name-box').value=C.addr(...active);$('selection').dataset.range=C.addr(selected.r1,selected.c1)+(selected.r1===selected.r2&&selected.c1===selected.c2?'':':'+C.addr(selected.r2,selected.c2));$('formula').value=editTextAt(...active);
   // A cell aligned 標準 with an indent is drawn, copied and saved aligned left, and Excel makes such a cell 左揃え; the
   // ribbon shows it so too, which makes choosing 標準 there a change that takes the indent away.
   for(const el of controls(CELL_ONLY+','+TEXT_FORMATS))el.disabled=false;const st=stAt(...active);show('font',st.font);show('font-size',st.size);show('align',st.align==='general'&&st.indent>0?'left':st.align);show('valign',st.valign);show('number-format',st.numFmt);show('column-width',C.width(sheet(),active[1]));show('row-height',C.height(sheet(),active[0]));
   controls('[data-style]').forEach(b=>b.setAttribute('aria-pressed',String(!!st[b.dataset.style])));
   // セルを結合して中央揃え shows pressed on a merged cell, where it takes the merge away (as Excel's).
   {const one=String(sheet().merges.some(m=>C.same(m,selected)));controls('[data-action="merge"]').forEach(b=>b.setAttribute('aria-pressed',one));}
   // Excel's statistics: none for a single cell; the count of cells that hold something (a formula giving "" too), and
   // with numbers their average and sum in the active cell's number format; with an error among them, the count alone.
   {const s=sheet(),one=C.same(selected,C.expanded(s,C.rect(active)));let count=0,sum=0,n=0,bad=false;if(!one)C.each(selected,(r,c)=>{const m=C.mergeAt(s,r,c);if(m&&(m.r1!==r||m.c1!==c))return;const cell=C.get(s,r,c);if(cell.t!=='f'&&(cell.v===''||cell.v==null))return;count++;const v=valueAt(r,c);if(C.isErr(v))bad=true;else if(typeof v==='number'){sum+=v;n++;}});const f=stAt(...active).numFmt,fmt=f==='@'?'General':f;$('stats').textContent=one||!count?'':n&&!bad?'平均: '+C.display(sum/n,fmt)+'　データの個数: '+count+'　合計: '+C.display(sum,fmt):'データの個数: '+count;}
   $('selection-size').textContent=(selected.r2-selected.r1+1)+'行 × '+(selected.c2-selected.c1+1)+'列';positionRect($('selection'),selected);$('selection').style.zIndex=frameZ(selected);if(!editing){editor.hidden=false;editor.value='';editor.style.opacity='0';editor.style.pointerEvents='none';positionRect(editor,C.expanded(sheet(),C.rect(active)));}
    if(chosen.length)paintPicked();paintMarquee();
 }
 // A dialog that holds the page until it is closed. The find dialog is not one: as Excel's, it stays open while cells are
 // chosen, edited, copied and pasted.
 function modalOpen(){return !!document.querySelector('dialog[open]:not(#find-dialog)');}
 function focusGrid(){if(!modalOpen()&&!editing){if(chosen.length)$('shape-editor').focus({preventScroll:true});else editor.focus({preventScroll:true});}}
 function select(a,b=a,{focus=true,scroll=false}={}){if(commit()===false)return;if(!keepTab)tabStart=null;lane=null;
   // A message about the last action goes as another cell is chosen (copy mode keeps its guidance), as Excel's status bar.
   if(!marquee)say('準備完了');if(chosen.length){if(shapeTyping)finishTyping();chosen=[];renderPictures();}const s=sheet();a=[Math.min(s.rows-1,Math.max(0,a[0])),Math.min(s.cols-1,Math.max(0,a[1]))];b=[Math.min(s.rows-1,Math.max(0,b[0])),Math.min(s.cols-1,Math.max(0,b[1]))];anchor=a;extent=b;const m=C.mergeAt(s,...a);active=m?[m.r1,m.c1]:a;selected=C.selectionArea(s,C.rect(a,b));paintSelection();if(scroll)reveal(...extent);if(focus)focusGrid();}
 // The column headers, the row numbers and the frozen rows and columns stay over the sheet's top and left edges, so the
 // cell at r,c is seen only below and right of them: where that part of the view starts, or null in a direction the cell
 // is frozen in (a frozen cell is always in view).
 function clearOf(r,c){const s=sheet(),m=C.mergeAt(s,r,c),fr=s.freeze?.rows||0,fc=s.freeze?.cols||0,corner=grid.tHead.rows[0].cells[0].getBoundingClientRect(),edge=sel=>grid.querySelector(sel).getBoundingClientRect();return {top:(m?m.r1:r)<fr?null:fr?edge('th[data-row="'+(fr-1)+'"]').bottom:corner.bottom,left:(m?m.c1:c)<fc?null:fc?edge('th[data-col="'+(fc-1)+'"]').right:corner.right};}
 // Scrolls the cell at r,c into view clear of them: scrollIntoView alone leaves a cell coming in from above or the left
 // under them. A frozen cell is not scrolled to in the direction it is frozen in.
 function reveal(r,c){const td=cellElement(r,c);if(!td)return;td.scrollIntoView({block:'nearest',inline:'nearest'});const box=td.getBoundingClientRect(),{top,left}=clearOf(r,c);if(top!==null&&box.top<top)viewport.scrollTop-=top-box.top;if(left!==null&&box.left<left)viewport.scrollLeft-=left-box.left;}
 // Excel brings the active cell into view when editing starts in it: a cell scrolled under the column headers or the row
 // numbers comes out from under them, so the cell being edited (drawn behind the headers, as the cells are) is seen.
 function placeEditor(){reveal(...active);positionRect(editor,C.expanded(sheet(),C.rect(active)));}
 // The editor takes the cell's look: its font and colours, and its alignment (a number being edited stays right, as
 // Excel draws it; a value being typed into a cell aligned 標準 starts at the left).
 function styleEditor(edit){const st=stAt(...active),v=valueAt(...active);Object.assign(editor.style,{fontFamily:st.font,fontSize:st.size+'pt',fontWeight:st.bold?'700':'400',fontStyle:st.italic?'italic':'normal',textDecoration:[st.underline?'underline':'',st.strike?'line-through':''].filter(Boolean).join(' ')||'none',color:st.color,textAlign:st.align==='general'?(edit?C.generalAlign(v):'left'):st.align,backgroundColor:st.fill==='none'?'#ffffff':st.fill,whiteSpace:st.wrap?'pre-wrap':'pre'});}
 function begin(value,selectAll=false,mode='edit',caret){if(editing)return;endMarquee();editing=true;editMode=mode;point=null;formulaEditing=false;editor.hidden=false;editor.style.opacity='1';editor.style.pointerEvents='auto';editor.value=value===undefined?C.editText(book,sheet(),...active):value;placeEditor();styleEditor(mode==='edit'&&value===undefined);editor.focus({preventScroll:true});if(selectAll)editor.select();else{const at=Math.min(editor.value.length,caret??editor.value.length);editor.setSelectionRange(at,at);}fitEditor();say(mode==='edit'?'編集':'入力');}
 // Typing into a selected cell starts Excel's 入力 mode with what is typed.
 function startEntry(clear){endMarquee();editing=true;editMode='enter';point=null;formulaEditing=false;if(clear)editor.value='';placeEditor();editor.style.opacity='1';editor.style.pointerEvents='auto';styleEditor(false);say('入力');}
 // The editor covers the cell; text that does not wrap widens it to the right as far as the view goes, and lines that do
 // not fit make it taller, as Excel's does. Text shorter than the cell sits where the cell aligns it vertically.
 function fitEditor(){const st=stAt(...active),z=zoomFactor();positionRect(editor,C.expanded(sheet(),C.rect(active)));editor.style.paddingTop='';editor.style.minHeight='0';
   const w=parseFloat(editor.style.width)||0,h=parseFloat(editor.style.height)||0,k=h/(editor.offsetHeight||h||1);
   if(!st.wrap){const need=Math.max(...editor.value.split('\n').map(line=>textWidth(line,st)))+12+st.indent*9,vr=viewport.getBoundingClientRect(),er=editor.getBoundingClientRect(),room=(vr.left+viewport.clientLeft+viewport.clientWidth-er.left)/z-2;if(need>w)editor.style.width=Math.max(w,Math.min(need,room))+'px';editor.style.whiteSpace=need>room?'pre-wrap':'pre';}
   const cs=getComputedStyle(editor),frame=(parseFloat(cs.borderTopWidth)+parseFloat(cs.borderBottomWidth))/k;editor.style.height='0px';const need=(editor.scrollHeight+frame)*k;editor.style.height=h+'px';
   if(need>h+0.5)editor.style.height=Math.ceil(need+1)+'px';else if(st.valign!=='top'&&need<h){const room=h-need;editor.style.paddingTop=(1+(st.valign==='middle'?room/2:room))+'px';}}
 // A formula Excel would not take (=1+, =)) is not entered: the editing goes on after the message, as in Excel. A formula
 // short of closing parentheses gets them, as Excel adds them. Returns the text to enter, or null.
 function checkEntry(input){if(input==='='||input==='＝')return "'"+input;if(!/^[=＝]/.test(input))return signedFormula(input)??input;const n=C.normalizeFormula(input,book);if(n)return n;
   // Whole columns and rows (A:A, 3:3), which Excel takes and this page does not compute, are entered as they are.
   const bare=input.replace(/"[^"]*"/g,'""');if(bare.split('"').length%2===1&&!/[-+*/^&=<>,:(]\s*$/.test(input)&&/\$?\b[A-Za-z]{1,3}\s*:\s*\$?[A-Za-z]{1,3}\b|\$?\b\d+\s*:\s*\$?\d+\b|\[/.test(bare))return input;return null;}
 // An entry starting with + or - that is no number or date is a formula, as Excel reads what is typed (measured by typing
 // in desktop Excel 16.0: +C4*2 is =+C4*2, -C4 =-C4, +1+2 =1+2; Range.Formula takes them as text). Excel makes "- item"
 // =- item (#NAME?) and a phone number a sum; by this skill's choice, what holds a word that is no reference or function,
 // or a number with a leading 0 and no reference, stays text. null: not a formula.
 function signedFormula(input){if(!/^[+\-＋－]/.test(input)||input.includes('\n'))return null;const fmt=stAt(...active).numFmt;if(fmt==='@'||C.typedValue(input,fmt))return null;
   const n=C.normalizeFormula('='+input,book);if(!n)return null;const bare=n.replace(/"[^"]*"/g,'""');let refs=0;
   const rest=bare.replace(/(?<![A-Za-z0-9_.])[A-Z][A-Z0-9.]*(?=\()/g,w=>{if(!C.FUNCTIONS.includes(w))return w;refs++;return '';}).replace(/(?<![A-Za-z0-9_.])\$?[A-Z]{1,3}\$?\d+(?![A-Za-z0-9_(])/g,()=>{refs++;return '';}).replace(/TRUE|FALSE|#[A-Z0-9\/]+[!?]?|\d(?:\.\d+)?E[+-]?\d+/g,'0');
   // (The leading 0s are looked for in what was typed: the formula's text no longer has them.)
   if(/[^\d\s.+\-*/^&=<>(),:%"]/.test(rest)||!refs&&(!/\d/.test(rest)||/(?<![\d.０-９])[0０][\d０-９]/.test(input)))return null;
   return /^=\+[\d.]/.test(n)?'='+n.slice(2):n;}
 function badEntry(){if(!modalOpen())void message('数式の入力','この数式には問題があります。数式を入力しない場合は、最初の文字を等号（=）にしないでください。');}
 // The cell's text in the editor and the formula bar, as Excel shows it there.
 const editTextAt=(r,c)=>C.editText(book,sheet(),r,c).replace(/\r\n?/g,'\n');
 // An entry of nothing empties the cell: one without a format of its own is removed from the sheet.
 function enterValue(s,r,c,input,grow){const a=C.addr(r,c),old=C.get(s,r,c);if(input===''){if(old.s||old.link)s.cells[a]={t:'s',v:'',...(old.s?{s:C.clone(old.s)}:{}),...(old.link?{link:old.link}:{})};else delete s.cells[a];return;}const cell=C.infer(input,{...old,s:grow?{...stAt(r,c),wrap:true}:stAt(r,c)});
   // As Excel, a formula entered into a cell 標準 gets the format its result implies (=TODAY() a date, a sum of ¥ cells ¥).
   if(cell.t==='f'&&(cell.s?.numFmt??'General')==='General'){const fmt=C.formulaFormat(book,s,cell.f);if(fmt&&fmt!=='General')cell.s={...cell.s,numFmt:fmt};}
   // The cell keeps only what differs from the sheet's default format (not the whole format of every typed cell).
   const own=C.ownStyle(book,s,cell.s);if(own)cell.s=own;else delete cell.s;if(old.link)cell.link=old.link;s.cells[a]=cell;}
 // Returns false when the entry stays open (a formula Excel would not take).
 function commit(cancel=false){if(shapeTyping)finishTyping();if(formulaEditing==='shape'){formulaEditing=false;if(cancel)paintSelection();else linkShape($('formula').value);return true;}if(!editing&&!formulaEditing)return true;let input=(formulaEditing?$('formula').value:editor.value).replace(/\r\n?/g,'\n');
   if(!cancel){const fixed=checkEntry(input);if(fixed===null){badEntry();return false;}input=fixed;}
   const broke=lineBreakTyped;lineBreakTyped=false;editing=false;formulaEditing=false;point=null;hidePoint();editor.style.opacity='0';editor.style.pointerEvents='none';if(!cancel&&input!==editTextAt(...active)){const before=checkpoint(),s=sheet(),[r,c]=active,grow=broke&&input.includes('\n');enterValue(s,r,c,input,grow);history.push(before);future=[];const old=before.book.sheets.find(x=>x.id===s.id),follow=followRows(old,s);render();const grew=grow&&!C.mergeAt(s,r,c)&&growRow(r,c);if(grew)render();if(follow()||grew){C.rerouteConnectors(s,old);render();}}else paintSelection();say(cancel?'編集を取り消しました':'準備完了');return true;}
 // Ctrl+Enter enters the same into every cell of the selection (a formula's relative references move with each cell,
 // as Excel's do) and keeps the selection.
 function fillEntry(){let input=(formulaEditing===true?$('formula').value:editor.value).replace(/\r\n?/g,'\n');const fixed=checkEntry(input);if(fixed===null){badEntry();return;}input=fixed;const q={...selected},[ar,ac]=active;
   lineBreakTyped=false;editing=false;formulaEditing=false;point=null;hidePoint();editor.style.opacity='0';editor.style.pointerEvents='none';
   transaction(()=>{const s=sheet();C.each(q,(r,c)=>{const m=C.mergeAt(s,r,c);if(m&&(m.r1!==r||m.c1!==c))return;enterValue(s,r,c,input,false);const cell=s.cells[C.addr(r,c)];if(cell?.t==='f'&&(r!==ar||c!==ac))cell.f=C.shiftFormula(cell.f,r-ar,c-ac);});});
   selected=q;active=[ar,ac];paintSelection();focusGrid();say('準備完了');}
 // Excel's point mode: in a formula, right after =, an operator, ( or , (or the reference just pointed at), a click on a
 // cell or an arrow key (in 入力 mode) puts that cell's address at the insertion point; Shift or a drag makes it a range.
 const pointFrame=document.createElement('div');pointFrame.id='point-frame';pointFrame.hidden=true;$('sheet-surface').append(pointFrame);
 function hidePoint(){pointFrame.hidden=true;}
 function pointing(input){return !!point&&point.input===input&&input.selectionStart===point.end&&input.selectionEnd===point.end;}
 // A formula starts with =, and in Excel with + or - too, in half or full width.
 function canPoint(input){const v=input.value,at=input.selectionStart;if(!/^[=＝+＋\-－]/.test(v)||at!==input.selectionEnd)return false;return pointing(input)||/[=+\-*/^&(,<>:;＝＋－＊／＾＆（，＜＞：；]\s*$/.test(v.slice(0,at));}
 function pointAt(input,from,to){const s=sheet(),q=C.selectionArea(s,C.rect(from,to)),m=C.mergeAt(s,...to),one=C.same(q,m?{r1:m.r1,c1:m.c1,r2:m.r2,c2:m.c2}:C.rect(to)),ref=one?C.addr(q.r1,q.c1):C.addr(q.r1,q.c1)+':'+C.addr(q.r2,q.c2);
   putRef(input,ref,q,from,to);}
 // Pointing at column (row) headers puts their whole columns (rows) as a range to the sheet's last row (column): the
 // page computes no C:C, which Excel puts there.
 function pointHeads(input,axis,from,to){const s=sheet(),a=Math.min(from,to),b=Math.max(from,to),col=axis==='col',q=col?{r1:0,c1:a,r2:s.rows-1,c2:b}:{r1:a,c1:0,r2:b,c2:s.cols-1};
   putRef(input,C.addr(q.r1,q.c1)+':'+C.addr(q.r2,q.c2),q,col?[0,from]:[from,0],col?[0,to]:[to,0]);}
 function putRef(input,ref,q,from,to){const start=pointing(input)?point.start:input.selectionStart;
   input.setRangeText(ref,start,input.selectionEnd,'end');point={input,start,end:start+ref.length,anchor:from,cur:to};if(input===editor)$('formula').value=editor.value;else if(editing)editor.value=input.value;if(editing)fitEditor();positionRect(pointFrame,q);pointFrame.hidden=false;say('参照');}
 function pointKey(input,e,[dr,dc]){if(!(editMode==='enter'||pointing(input))||!canPoint(input))return false;const s=sheet(),on=pointing(input),from=on?point.cur:active;let to=e.ctrlKey||e.metaKey?edgeFrom(from,dr,dc):[from[0]+dr,from[1]+dc];to=[Math.max(0,Math.min(s.rows-1,to[0])),Math.max(0,Math.min(s.cols-1,to[1]))];pointAt(input,e.shiftKey?(on?point.anchor:from):to,to);reveal(...to);return true;}
 function pointCell(e){const td=e.target.closest('td'),head=!td&&!e.target.closest('[data-resize-row],[data-resize-col]')&&e.target.closest('th[data-row],th[data-col]'),input=formulaEditing===true?$('formula'):editing?editor:null;if(!input||e.button!==0||!td&&!head||!canPoint(input))return false;e.preventDefault();
   if(head){const axis=head.dataset.col!==undefined?'col':'row',i=+head.dataset[axis],from=e.shiftKey&&pointing(input)?point.anchor[axis==='col'?1:0]:i;pointHeads(input,axis,from,i);drag={kind:'point',input,axis,from};}
   else{const p=[+td.dataset.r,+td.dataset.c];pointAt(input,e.shiftKey&&pointing(input)?point.anchor:p,p);drag={kind:'point',input};}input.focus({preventScroll:true});return true;}
 // F4 in a formula turns the reference at the insertion point through $A$1, A$1, $A1 and A1, as in Excel.
 function cycleRef(input){const v=input.value;if(!v.startsWith('='))return;const at=input.selectionStart,re=/(?<![A-Za-z0-9_.$])(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?::(\$?)([A-Za-z]{1,3})(\$?)(\d+))?(?![A-Za-z0-9_(])/g;let m,hit=null;while((m=re.exec(v))){if((v.slice(0,m.index).split('"').length-1)%2)continue;if(m.index<=at&&at<=m.index+m[0].length){hit=m;break;}}if(!hit)return;
   const state=(hit[1]?2:0)+(hit[3]?1:0),[c$,r$]={0:['$','$'],3:['','$'],1:['$',''],2:['','']}[state],part=(col,row)=>c$+col.toUpperCase()+r$+row,text=part(hit[2],hit[4])+(hit[6]?':'+part(hit[6],hit[8]):'');
   input.setRangeText(text,hit.index,hit.index+hit[0].length,'end');if(point&&point.input===input&&point.start===hit.index)point.end=hit.index+text.length;if(input===editor){$('formula').value=editor.value;fitEditor();}else if(editing){editor.value=input.value;fitEditor();}}
 // Ctrl+; enters today's date and Ctrl+: the time, as Excel's do.
 function nowText(time){const d=new Date();return time?d.getHours()+':'+String(d.getMinutes()).padStart(2,'0'):d.getFullYear()+'/'+(d.getMonth()+1)+'/'+d.getDate();}
 // Ctrl+arrow's end: across filled cells to the last before an empty one, from an empty cell to the next filled one,
 // else to the sheet's edge.
 function edgeFrom([r,c],dr,dc){const s=sheet(),nonempty=(rr,cc)=>C.raw(C.get(s,rr,cc))!=='',nr=r+dr,nc=c+dc,filled=nr>=0&&nc>=0&&nr<s.rows&&nc<s.cols&&nonempty(r,c)&&nonempty(nr,nc);while(r+dr>=0&&c+dc>=0&&r+dr<s.rows&&c+dc<s.cols){if(filled&&!nonempty(r+dr,c+dc))break;r+=dr;c+=dc;if(!filled&&nonempty(r,c))break;}return [r,c];}
 // Excel's current region (Ctrl+A): the block around the active cell bounded by empty rows and columns.
 function currentRegion(s,[r,c]){const has=(r1,c1,r2,c2)=>{for(let rr=Math.max(0,r1);rr<=Math.min(s.rows-1,r2);rr++)for(let cc=Math.max(0,c1);cc<=Math.min(s.cols-1,c2);cc++)if(C.raw(C.get(s,rr,cc))!=='')return true;return false;};let q=C.expanded(s,C.rect([r,c]));
   for(let grew=true;grew;){grew=false;if(q.r1>0&&has(q.r1-1,q.c1-1,q.r1-1,q.c2+1)){q.r1--;grew=true;}if(q.r2<s.rows-1&&has(q.r2+1,q.c1-1,q.r2+1,q.c2+1)){q.r2++;grew=true;}if(q.c1>0&&has(q.r1-1,q.c1-1,q.r2+1,q.c1-1)){q.c1--;grew=true;}if(q.c2<s.cols-1&&has(q.r1-1,q.c2+1,q.r2+1,q.c2+1)){q.c2++;grew=true;}if(grew)q=C.selectionArea(s,q);}
   return has(q.r1,q.c1,q.r2,q.c2)&&!(q.r1===q.r2&&q.c1===q.c2&&!C.mergeAt(s,r,c))?q:null;}
 // Selects q keeping the active cell where it is (Ctrl+A, Ctrl+Space, Shift+Space).
 function selectAround(q){const keep=[...active];select([q.r1,q.c1],[q.r2,q.c2]);active=keep;paintSelection();}
 // PageDown / PageUp move by the rows in view and scroll as far, so the active cell stays where it is on the screen;
 // with Alt, by the columns in view, sideways.
 function page(dir,across,extend){const s=sheet(),z=zoomFactor(),from=extend?extent:active,i0=across?from[1]:from[0],size=i=>across?C.width(s,i):C.height(s,i),limit=across?s.cols:s.rows,frozen=across?(s.freeze?.cols||0):(s.freeze?.rows||0);
   let fixed=0;for(let i=across?freezeOf(s).left:freezeOf(s).top;i<frozen;i++)fixed+=size(i);const room=Math.max(1,(across?viewport.clientWidth:viewport.clientHeight)/z-(across?42:24)-fixed);let n=0,sum=0;for(let i=dir>0?i0:i0-1;i>=0&&i<limit;i+=dir){if(n&&sum+size(i)>room)break;sum+=size(i);n++;}
   if(across)viewport.scrollLeft+=dir*sum*z;else viewport.scrollTop+=dir*sum*z;move(across?0:dir*Math.max(1,n),across?dir*Math.max(1,n):0,extend);}
 function growRow(r,c){const span=cellElement(r,c)?.querySelector('.cell-text'),box=span?.parentElement;if(!span||!box.clientHeight)return false;const s=sheet(),h=C.height(s,r),need=Math.min(C.SIZE_LIMITS.rowHeight[1],Math.ceil(span.scrollHeight*(h-1)/box.clientHeight)+3);if(need<=h)return false;setSize(s,'rowHeights',r,need);return true;}
 // Sets the width of column i (key colWidths) or the height of row i (rowHeights). The sizes before it that the sheet has
 // none for become null (the default size), so that the list never has holes: a hole was taken for the size of a column
 // inserted after it, which the book's check then refused.
 function setSize(s,key,i,v){const list=s[key];for(let k=0;k<i;k++)if(list[k]===undefined)list[k]=null;list[i]=v;}
 // A box or list of the ribbon or the pane acts on what was chosen when the person went to it: Chrome sends a number
 // box's change when it loses focus, after the click that took the person elsewhere has chosen another cell or shape.
 // While the person types in a box, painting the ribbon for a new choice leaves what was typed.
 // The commands of the ribbon for cells only, and the formats of text (with the colours of ホーム).
 const CELL_ONLY='[data-action="clear"],[data-action="clear-menu"],[data-action="insert-cells"],[data-action="delete-cells"],[data-action="row-height"],[data-action="col-width"],[data-action="merge"],[data-action="sum"],[data-action="copy-markdown"],[data-style="wrap"],#number-format,#border,#border-line,#border-color,[data-action="insert-row"],[data-action="delete-row"],[data-action="insert-col"],[data-action="delete-col"],#column-width,#row-height,[data-action="autofit-col"],[data-action="autofit-row"],[data-action="link"]';
 const TEXT_FORMATS='#font,#font-size,#align,#valign,[data-style]:not([data-style="wrap"]),#font-color,#font-color-menu,#fill-color,#fill-color-menu';
 let held=null,forceShow=false;
 function targetNow(){return {sheet:book.activeSheet,chosen:[...chosen],selected:{...selected},active:[...active]};}
 function targetOf(el){return held&&held.el===el&&held.target.sheet===book.activeSheet?held.target:targetNow();}
 function show(id,v){const el=$(id);if(forceShow||el!==document.activeElement){if(CHOICE_LISTS.has(id))showChoice(el,id,v);else el.value=v;}}
 // The lists of the ribbon show the value of the active cell (or shape) in a hidden option of their own, put just before the
 // option of that value: choosing any option is then a change, the one shown too, and Excel applies a choice to every
 // selected cell also when the box already shows it. A font or a format not in the list shows its name there (a format:
 // ユーザー定義, as Excel's box).
 const CHOICE_LISTS=new Set(['font','align','valign','number-format']);
 function showChoice(el,id,v){let cur=el._current;if(!cur){cur=el._current=document.createElement('option');cur.hidden=true;}const twin=[...el.options].find(o=>o!==cur&&o.value===String(v));cur.value=String(v);cur.textContent=twin?twin.textContent:id==='number-format'?'ユーザー定義':String(v);if(cur.parentNode!==el||cur.nextSibling!==(twin||el.firstChild))el.insertBefore(cur,twin||el.firstChild);el.selectedIndex=cur.index;}
 document.addEventListener('focusin',e=>{if(e.target.matches?.('.ribbon input,.ribbon select,#shape-pane input,#shape-pane select'))held={el:e.target,target:targetNow(),value:e.target.value};},true);
 // Enter in a box of the ribbon gives the keys back to the sheet once its change is in; Esc puts back what was in the
 // box and does the same, so that what was typed is not applied (Excel). A box left shows the value as it now is.
 const BOXES='.ribbon input,#shape-pane input';
 window.addEventListener('focusin',e=>{if(e.target.matches?.(BOXES))e.target._applied=e.target.value;},true);
 window.addEventListener('keydown',e=>{const el=e.target;if(!el.matches?.(BOXES))return;if(e.key==='Enter'&&el.id==='font-size'&&el.value===el._applied)applySize(el);
   if(e.key==='Escape'){e.preventDefault();e.stopImmediatePropagation();if(el._applied!==undefined)el.value=el._applied;focusGrid();}else if(e.key==='Enter'&&el.closest('.ribbon'))requestAnimationFrame(()=>{if(document.activeElement===el)focusGrid();});},true);
 document.addEventListener('focusout',e=>{if(e.target.matches?.('.ribbon input,#shape-pane input'))requestAnimationFrame(()=>paintSelection());});
 // What Esc goes back to is the value last applied (a step of ↑ ↓ or an Enter), not the one the box had when entered.
 window.addEventListener('change',e=>{if(e.target.matches?.(BOXES))e.target._applied=e.target.value;});
 function format(patch,t=targetNow(),{focus=true}={}){if(t.sheet!==book.activeSheet)return;if(t.chosen.length){shapeFormat(patch,t.chosen,{focus});return;}
   transaction(()=>C.each(t.selected,(r,c)=>restyle(sheet(),r,c,patch)));if(focus)focusGrid();}
 // A cell's own style changed by patch (null takes a property away). The cell keeps only what differs from the sheet's
 // default style (C.ownStyle), and one left without a value, a link or a style is taken out of the sheet, so that
 // formatting whole rows, columns or the sheet back to the default leaves no cells behind (nor a used range).
 function restyle(s,r,c,patch){const a=C.addr(r,c),cell=C.clone(C.get(s,r,c)),st={...C.style(book,s,cell),...patch};for(const [k,v] of Object.entries(patch))if(v===null)delete st[k];const own=C.ownStyle(book,s,st);if(own)cell.s=own;else delete cell.s;if(cell.t==='s'&&cell.v===''&&!cell.s&&!cell.link)delete s.cells[a];else s.cells[a]=cell;}
 // 罫線: Excel keeps one line per cell edge, so a line set on a side of the selection replaces the line the cell across
 // that edge has there (罫線なし on A11 takes A10's bottom line away; a grid on C11:D12 makes C10's red bottom the grid's
 // line; measured in desktop Excel 16.0); a neighbour without a line there is left as it is. The edge of a merged cell is
 // one line here: it goes on every cell along the edge, as Excel keeps it, and the line a book written by hand gives the
 // merged cell's top-left cell for that edge (C.mergeStyle reads it when the edge's cells have none) is taken away. A side
 // inside a merged cell is not drawn by Excel and is left alone.
 function setBorders(s,q,mode,line){const v=mode==='none'?'none':line,done=new Set(),OPP={Top:'Bottom',Bottom:'Top',Left:'Right',Right:'Left'},STEP={Top:[-1,0],Bottom:[1,0],Left:[0,-1],Right:[0,1]};
   const put=(r,c,k)=>{const m=C.mergeAt(s,r,c);if(!m){restyle(s,r,c,{['border'+k]:v});return;}if(k==='Top'&&r!==m.r1||k==='Bottom'&&r!==m.r2||k==='Left'&&c!==m.c1||k==='Right'&&c!==m.c2)return;const key=m.r1+','+m.c1+k;if(done.has(key))return;done.add(key);
     const along=k==='Top'||k==='Bottom'?Array.from({length:m.c2-m.c1+1},(_,i)=>[k==='Top'?m.r1:m.r2,m.c1+i]):Array.from({length:m.r2-m.r1+1},(_,i)=>[m.r1+i,k==='Left'?m.c1:m.c2]);
     if(!along.some(([rr,cc])=>rr===m.r1&&cc===m.c1))restyle(s,m.r1,m.c1,{['border'+k]:'none'});for(const [rr,cc] of along)restyle(s,rr,cc,{['border'+k]:v});};
   const across=(r,c,k)=>{const m=C.mergeAt(s,r,c),now=(m?C.mergeStyle(book,s,m):stAt(r,c))['border'+k];if(now!=='none'&&now!==v)put(r,c,k);};
   C.each(q,(r,c)=>{const outline={Top:r===q.r1,Bottom:r===q.r2,Left:c===q.c1,Right:c===q.c2};for(const k of ['Top','Right','Bottom','Left']){if(!(mode==='all'||mode==='none'||mode==='outer'&&outline[k]||mode==='bottom'&&k==='Bottom'&&outline.Bottom))continue;put(r,c,k);const [dr,dc]=STEP[k],nr=r+dr,nc=c+dc;if(outline[k]&&nr>=0&&nc>=0&&nr<s.rows&&nc<s.cols)across(nr,nc,OPP[k]);}});}
 // Like Excel, the values of a selection that holds only part of a merged cell are not cleared (nor cut).
 const MERGE_PART='この操作は結合したセルには行えません。';
 function clear(){if(C.splitsMerge(sheet(),selected)){error(Error(MERGE_PART));return false;}transaction(()=>C.each(selected,(r,c)=>{const cell=C.get(sheet(),r,c),a=C.addr(r,c);if(cell.s)sheet().cells[a]={t:'s',v:'',s:C.clone(cell.s)};else delete sheet().cells[a];}));focusGrid();return true;}
 // Excel's セルを結合して中央揃え. On a merged cell (the selection is that merged cell) it takes the merge away; any other
 // selection of more than one cell becomes one merged cell, also over the merged cells inside it (Excel merges C1:E2
 // holding the merged D1:E1), aligned centre. The value kept is the first one along the rows (of A1:B2 holding B1 and
 // A2, B1's); Excel asks first only when more than one cell holds a value. The merged cell takes the format of the cell
 // whose value it keeps (the top-left's when none holds one), with the line of each edge along which every cell had the
 // same line, and no other lines (measured in desktop Excel 16.0).
 async function merge(){commit();const s=sheet(),q={...selected},one=s.merges.find(m=>C.same(m,q));if(one){transaction(()=>unmerge(s,one));focusGrid();return;}if(q.r1===q.r2&&q.c1===q.c2)return;
   if(C.splitsMerge(s,q)){error(Error(MERGE_PART));return;}
   const filled=[];C.each(q,(r,c)=>{const cell=C.get(s,r,c);if(cell.t==='f'||cell.v!==''&&cell.v!=null)filled.push([r,c]);});
   if(filled.length>1&&!await message('セルを結合','セルを結合すると、左上の端にある値だけが残り、ほかの値は消えます。結合しますか？',{confirm:true}))return;
   transaction(()=>{const [kr,kc]=filled[0]||[q.r1,q.c1],kept=C.clone(C.get(s,kr,kc)),look=kept.s||{},lineOf=(r,c,k)=>{const m=C.mergeAt(s,r,c);return (m?C.mergeStyle(book,s,m):stAt(r,c))[k];};
     const edge=(k,cells)=>{const lines=cells.map(([r,c])=>lineOf(r,c,k));return lines.every(x=>x===lines[0])?lines[0]:'none';},cols=Array.from({length:q.c2-q.c1+1},(_,i)=>[q.c1+i]),rows=Array.from({length:q.r2-q.r1+1},(_,i)=>[q.r1+i]);
     const outline={borderTop:edge('borderTop',cols.map(([c])=>[q.r1,c])),borderBottom:edge('borderBottom',cols.map(([c])=>[q.r2,c])),borderLeft:edge('borderLeft',rows.map(([r])=>[r,q.c1])),borderRight:edge('borderRight',rows.map(([r])=>[r,q.c2]))};
     s.merges=s.merges.filter(m=>!C.overlap(m,q));
     C.each(q,(r,c)=>{const a=C.addr(r,c),cell=r===q.r1&&c===q.c1?{t:kept.t,...(kept.t==='f'?{f:kept.f}:{v:kept.v}),...(kept.link?{link:kept.link}:{})}:{t:'s',v:''};
       const own=C.ownStyle(book,s,{...C.style(book,s,{s:look}),align:'center',indent:0,borderTop:r===q.r1?outline.borderTop:'none',borderBottom:r===q.r2?outline.borderBottom:'none',borderLeft:c===q.c1?outline.borderLeft:'none',borderRight:c===q.c2?outline.borderRight:'none'});
       if(own)cell.s=own;if(cell.t==='s'&&cell.v===''&&!cell.s&&!cell.link)delete s.cells[a];else s.cells[a]=cell;});
     s.merges.push(q);active=[q.r1,q.c1];});focusGrid();
 }
 // Taking a merge away leaves every cell with the merged cell's format and its own sides of the outline, as Excel keeps
 // them (measured: after UnMerge, an outline set on the merged cell stays around the cells, and each cell keeps the fill).
 function unmerge(s,m){const ms=C.mergeStyle(book,s,m),look=C.get(s,m.r1,m.c1).s||{};s.merges=s.merges.filter(x=>x!==m);
   C.each(m,(r,c)=>{const a=C.addr(r,c),cell=C.clone(C.get(s,r,c)),own=C.ownStyle(book,s,{...C.style(book,s,{s:look}),borderTop:r===m.r1?ms.borderTop:'none',borderBottom:r===m.r2?ms.borderBottom:'none',borderLeft:c===m.c1?ms.borderLeft:'none',borderRight:c===m.c2?ms.borderRight:'none'});
     if(own)cell.s=own;else delete cell.s;if(cell.t==='s'&&cell.v===''&&!cell.s&&!cell.link)delete s.cells[a];else s.cells[a]=cell;});}
 // 選択セルで枠を固定, as Excel's 「ウィンドウ枠の固定」 (measured in desktop Excel 16.0): the rows from the top row in view down
 // to the active cell's row and the columns from the left column in view to the active cell's column stay; the rows and
 // columns scrolled out above and left of them are not seen while frozen (Excel's top pane cannot be scrolled), and the
 // scrolling part starts at the active cell. An active cell above (left of) the view freezes from row 1 (column A), as
 // Excel does. Frozen panes too high (wide) to leave the active cell in view start lower (further right). With no row
 // above and no column left of the active cell in view Excel splits the window in its middle; a browser window's middle
 // is no line of the table, so nothing is frozen and the status bar says what to choose. A merged cell may lie across
 // the line (Excel allows it).
 function freezePanes(){if(commit()===false)return;const s=sheet(),k=zoomFactor(),[ar,ac]=active,old=freezeOf(s);
   const first=(y,size,n)=>{let i=0;for(;i<n-1&&y>=size(i)/2;i++)y-=size(i);return i;},hRow=r=>C.height(s,r),wCol=c=>C.width(s,c);
   let T=old.rows?old.top:first(viewport.scrollTop/k,hRow,s.rows),L=old.cols?old.left:first(viewport.scrollLeft/k,wCol,s.cols);if(ar<T)T=0;if(ac<L)L=0;
   const roomY=viewport.clientHeight/k-24,roomX=viewport.clientWidth/k-42;let h=0,w=0;for(let r=T;r<=ar;r++)h+=hRow(r);while(T<ar&&h>roomY){h-=hRow(T);T++;}for(let c=L;c<=ac;c++)w+=wCol(c);while(L<ac&&w>roomX){w-=wCol(L);L++;}
   if(ar===T&&ac===L){say('固定する行も列もありません。固定したい行の下、列の右のセルを選んでから「選択セルで枠を固定」を押してください');focusGrid();return;}
   if(!transaction(()=>{const f={rows:ar>T?ar:0,cols:ac>L?ac:0};if(f.rows&&T)f.topRow=T;if(f.cols&&L)f.leftCol=L;sheet().freeze=f;}))return;
   const z=freezeOf(sheet());if(z.rows)viewport.scrollTop=z.offY*k;if(z.cols)viewport.scrollLeft=z.offX*k;say('準備完了');focusGrid();}
 // リンク, as Excel's ハイパーリンクの挿入 (Ctrl+K): every cell of the selection gets the link (a merged cell once), and the
 // active cell, when empty, shows the address (measured: Hyperlinks.Add on F1:F3 links the three and writes the address
 // in F1). An empty answer takes the links away and leaves the text.
 async function linkCells(){if(commit()===false)return;if(chosen.length){say('図形や画像を選んでいる間は、セルの操作はできません');return;}const s=sheet(),q={...selected},[ar,ac]=active;
   const v=await message('リンクの挿入','リンク先のアドレスを入力してください（https://…、example.com、mailto:…）。空欄にすると、選んだセルのリンクを外します。',{input:C.get(s,ar,ac).link||''});if(v===null)return;
   const url=v.trim()===''?'':linkAddress(v.trim());if(url===null){error(Error('リンク先のアドレスとして使えません。https:// や http:// で始まるアドレス、example.com のようなアドレス、mailto: で始まるメールアドレスを入力してください。'));return;}
   transaction(()=>C.each(q,(r,c)=>{const m=C.mergeAt(s,r,c);if(m&&(m.r1!==r||m.c1!==c))return;const a=C.addr(r,c),cell=C.clone(C.get(s,r,c));if(url){cell.link=url;if(r===ar&&c===ac&&cell.t==='s'&&cell.v==='')cell.v=url;}else delete cell.link;if(cell.t==='s'&&cell.v===''&&!cell.s&&!cell.link)delete s.cells[a];else s.cells[a]=cell;}));focusGrid();}
 // An address typed for a link, taken as Excel's dialog takes it: http(s):// and mailto: as typed, a mail address with
 // mailto:, and a web address without its scheme with http:// (example.com is http://example.com/). null: an address a
 // link may not have here (javascript:, file: ...).
 function linkAddress(v){if(/^(https?:\/\/|mailto:)\S+$/i.test(v))return v;if(/^[^\s@:/]+@[^\s@:/]+\.[^\s@:/]+$/.test(v))return 'mailto:'+v;if(/^[^\s:/?#@]+\.[^\s:/?#@]+(?:[/?#]\S*)?$/.test(v))return 'http://'+v+(/[/?#]/.test(v)?'':'/');return null;}
 // A cell with a link is drawn in Excel's Hyperlink style, blue (unless the cell has a colour of its own) and underlined;
 // the stored format is not changed.
 function linkLook(td,cell,st){if(cell.s?.color===undefined)td.style.color='#0563c1';td.style.textDecoration=st.strike?'underline line-through':'underline';}
 // Whether the pointer of e is over the letters of the cell's text (not the empty part of the cell).
 function overLinkText(td,e){const span=td.querySelector('.cell-text');if(!span?.textContent)return false;const range=document.createRange();range.selectNodeContents(span);return [...range.getClientRects()].some(r=>e.clientX>=r.left&&e.clientX<=r.right&&e.clientY>=r.top&&e.clientY<=r.bottom);}
 // Excel follows a link on a click on its text and selects the cell when the button is held down: after LINK_HOLD ms, or
 // once the pointer moves away (a drag then selects as usual). Over the text the pointer is a hand.
 const LINK_HOLD=1000;let linkPress=null,linkHover=null;const linkCursor=document.createElement('style');document.head.append(linkCursor);
 function pressLink(open){const lp=linkPress;if(!lp)return;clearTimeout(lp.timer);linkPress=null;if(open){window.open(lp.url,'_blank','noopener,noreferrer');say('リンク先を開きました: '+lp.url);return;}select(lp.p,lp.p);drag={anchor:[...anchor],kind:'cells'};}
 grid.addEventListener('pointermove',e=>{const td=e.buttons?null:e.target.closest('td[data-link]'),over=td&&overLinkText(td,e)?td.id:null;if(over!==linkHover){linkHover=over;linkCursor.textContent=over?'#grid #'+CSS.escape(over)+'{cursor:pointer}':'';}});
 // Ctrl++ / Ctrl+- and the cells' 挿入... / 削除...: whole rows selected insert or delete rows, whole columns columns; for a
 // range of cells Excel asks which, as here (rows or columns: the page does not shift cells).
 async function insertOrDelete(remove){if(commit()===false)return;const s=sheet(),q=selected,axis=q.c1===0&&q.c2===s.cols-1?'row':q.r1===0&&q.r2===s.rows-1?'col':await askChoice(remove?'削除':'挿入',[['row','行全体'],['col','列全体']]);if(axis)await structural(axis,remove);}
 // A dialog with choices, as Excel's 挿入 / 削除 of cells. Resolves to the value chosen, or null.
 function askChoice(title,options){let dlg=$('choice-dialog');if(!dlg){dlg=document.createElement('dialog');dlg.id='choice-dialog';dlg.innerHTML='<form method="dialog"><h2></h2><fieldset style="border:0;margin:8px 0 12px;padding:0;display:flex;flex-direction:column;gap:6px"></fieldset><div class="dialog-actions"><button value="cancel">キャンセル</button><button value="ok" class="primary">OK</button></div></form>';document.body.append(dlg);}
   dlg.querySelector('h2').textContent=title;const set=dlg.querySelector('fieldset');set.replaceChildren(...options.map(([v,label],i)=>{const l=document.createElement('label'),input=document.createElement('input');input.type='radio';input.name='choice';input.value=v;input.checked=i===0;l.append(input,' '+label);return l;}));
   dlg.returnValue='';dlg.showModal();set.querySelector('input:checked')?.focus();return closed(dlg).then(()=>dlg.returnValue==='ok'?set.querySelector('input:checked')?.value??null:null);}
 // クリア of Excel (measured in desktop Excel 16.0): すべてクリア takes the values, the formats and the links away, 書式のクリア the
 // formats (values and links stay); both take the merged cells in the selection apart, as Excel's Clear and ClearFormats
 // do. 数式と値のクリア is Delete (clear).
 function clearKind(kind){if(commit()===false)return false;if(C.splitsMerge(sheet(),selected)){error(Error(MERGE_PART));return false;}const q={...selected};
   transaction(()=>{const s=sheet();s.merges=s.merges.filter(m=>!C.overlap(m,q));C.each(q,(r,c)=>{const a=C.addr(r,c),cell=s.cells[a];if(!cell)return;if(kind==='all'||cell.t==='s'&&cell.v===''&&!cell.link)delete s.cells[a];else{const keep={...cell};delete keep.s;s.cells[a]=keep;}});});focusGrid();return true;}
 function payload(){commit();return C.clipboard(book,sheet(),selected);}
 async function writeClipboard(p){
   try{await navigator.clipboard.write([new ClipboardItem({'text/html':new Blob([p.html],{type:'text/html'}),'text/plain':new Blob([p.text],{type:'text/plain'})})]);return true;}catch(_){
     let done=false;const handler=e=>{if(e.clipboardData){e.clipboardData.setData('text/html',p.html);e.clipboardData.setData('text/plain',p.text);e.preventDefault();done=true;}};
     document.addEventListener('copy',handler,{capture:true,once:true});const ok=document.execCommand('copy');document.removeEventListener('copy',handler,true);if(ok&&done)return true;throw Error('ブラウザーが書式付きコピーを許可しませんでした。シートをクリックしてCtrl+Cを使ってください。');
   }
 }
 // Excel's copy mode: the range copied (or cut) keeps a moving dashed border, while the selection keeps its own, until
 // Esc, an edit, another command or a new copy ends it. A cut takes nothing away until it is pasted, and that paste
 // moves the cells (moveCells); Enter pastes into the selection once and ends the mode. Once a cut has been pasted or
 // given up, the same block on the clipboard pastes nothing (spent), as Excel's clipboard is then empty.
 let marquee=null,spent=null;const copyFrame=document.createElement('div');copyFrame.id='copy-frame';copyFrame.hidden=true;$('pictures').before(copyFrame);
 const COPIED='選択範囲をコピーしました。Excelで左上のセルを選んでCtrl+V。',CUT='切り取りました。移動先を選んで Enter か Ctrl+V を押すと移動します（Esc で取り消し）。';
 function paintMarquee(){const on=!!marquee&&marquee.sheet===book.activeSheet;copyFrame.hidden=!on;if(on){positionRect(copyFrame,marquee.q);copyFrame.style.zIndex=frameZ(marquee.q);}}
 // Excel draws pictures and shapes over the selection's frame and its fill handle (the cell editor stays over them). The
 // frames are therefore just over the cells they lie on and under the drawings there: over the cells that scroll (and so
 // under the frozen ones), over the cells of frozen rows or columns, or over those frozen both ways, as q reaches. At the
 // same z-index the drawings come later in the page, and so on top.
 function frameZ(q){const f=sheet().freeze||{},r=q.r1<(f.rows||0),c=q.c1<(f.cols||0);return String(r&&c?7:r||c?5:3);}
 function startMarquee(kind,p){marquee={kind,sheet:book.activeSheet,q:{...selected},p};spent=null;paintMarquee();say(kind==='cut'?CUT:COPIED);}
 function endMarquee(){if(!marquee)return;if(marquee.kind==='cut')spent=marquee;marquee=null;paintMarquee();if([COPIED,CUT].includes($('status').textContent))say('準備完了');}
 // Whether pasted data is the block of copy mode m (the clipboard HTML says where it was copied from).
 const fromBlock=(data,m)=>!!m&&!!data.source&&data.source.book===book.id&&data.source.sheet===m.sheet&&data.source.r===m.q.r1&&data.source.c===m.q.c1&&data.rows===m.q.r2-m.q.r1+1&&data.cols===m.q.c2-m.q.c1+1;
 async function copy(){const p=payload();try{await writeClipboard(p);startMarquee('copy',p);}catch(e){error(e);}focusGrid();}
 // 切り取り (Ctrl+X): a range that holds only part of a merged cell cannot be cut (Excel's message).
 async function cut(){if(commit()===false)return;if(C.splitsMerge(sheet(),selected)){error(Error(MERGE_PART));return;}const p=payload();try{await writeClipboard(p);startMarquee('cut',p);}catch(e){error(e);}focusGrid();}
 async function copyMarkdown(){commit();const md=C.markdown(book,sheet(),selected);if(md.empty){say('選択範囲に値がありません');focusGrid();return;}try{await writeText(md.text);endMarquee();say('選択範囲を Markdown の表としてコピーしました（'+md.rows+'行 × '+md.cols+'列、1行目が見出し）');}catch(e){error(e);}focusGrid();}
 async function writeText(text){try{await navigator.clipboard.writeText(text);}catch(_){let done=false;const handler=e=>{if(e.clipboardData){e.clipboardData.setData('text/plain',text);e.preventDefault();done=true;}};document.addEventListener('copy',handler,{capture:true,once:true});const ok=document.execCommand('copy');document.removeEventListener('copy',handler,true);if(!ok||!done)throw Error('ブラウザーがコピーを許可しませんでした。もう一度お試しください。');}}
 // Reads HTML from Excel (class-based <style> rules and inline Excel-dialect CSS), web pages and this template.
 // The imported document is never attached to the live page: only text, x:* attributes, links and styles are read.
 function importHTML(html){
   const doc=new DOMParser().parseFromString(html,'text/html'),table=doc.querySelector('table');if(!table)return null;
   if(table.dataset.excelHtml){try{const data=JSON.parse(table.dataset.excelHtml);if(data.version!==1||!Number.isInteger(data.rows)||!Number.isInteger(data.cols)||data.rows<1||data.cols<1)throw Error('コピー形式');const test={schema:C.SCHEMA,id:'test',revision:'test',title:'test',activeSheet:'s',sheets:[{id:'s',name:'test',rows:data.rows,cols:data.cols,cells:data.cells,merges:data.merges,colWidths:data.colWidths||[],rowHeights:data.rowHeights||[]}]};C.validate(test);return data;}catch(e){throw Error('コピー元の編集データが不正です: '+e.message);}}
   const rules=[];doc.querySelectorAll('style').forEach(s=>rules.push(...C.parseRules(s.textContent)));
   const rule=sel=>Object.assign({},...rules.filter(([s])=>s===sel).map(([,d])=>d)),tdRule=rule('td');
   const declsOf=td=>{const d={...tdRule};for(const cls of td.classList){Object.assign(d,rule('.'+cls.toLowerCase()),rule('td.'+cls.toLowerCase()));}return Object.assign(d,C.parseDecls(td.getAttribute('style')||''));};
   const wraps=(td,sel)=>{const el=td.querySelector(sel);return !!el&&el.textContent.trim()===td.textContent.trim()&&td.textContent.trim()!=='';};
   const textOf=td=>{let out='';const walk=n=>{for(const ch of n.childNodes){if(ch.nodeType===3)out+=ch.data.replace(/[\t\r\n ]+/g,' ');else if(ch.nodeType===1){const tag=ch.tagName.toLowerCase();if(tag==='br')out+='\n';else if(['script','style','iframe','object','template','noscript'].includes(tag))continue;else if(tag==='span'&&/mso-spacerun\s*:\s*yes/i.test(ch.getAttribute('style')||''))out+=ch.textContent.replace(/[\t\r\n]/g,'').replace(/ /g,'\u0001');else walk(ch);}}};walk(td);return out.split('\n').map(l=>l.replace(/^ +| +$/g,'')).join('\n').replace(/\u0001/g,' ').replace(/\u00a0/g,' ');};
   const data={version:1,rows:0,cols:0,cells:{},merges:[]},occupied=new Set();let r=0,formulas=false;
   for(const row of table.rows){let c=0;for(const td of row.cells){while(occupied.has(C.addr(r,c)))c++;const decls=declsOf(td),overflow=/colspan/i.test(decls['mso-ignore']||''),rs=Math.max(1,td.rowSpan),cs=Math.max(1,td.colSpan);if(r+rs>500||c+cs>100)throw Error('貼り付けは500行 / 100列までです');
       // A header cell of a web table (<th>) is bold, as the browser draws it and Excel pastes it, unless its style says otherwise.
       const st=C.styleFromDecls(decls);if(td.tagName==='TH'&&st.bold===undefined)st.bold=true;if(wraps(td,'b,strong'))st.bold=true;if(wraps(td,'i,em'))st.italic=true;if(wraps(td,'u'))st.underline=true;if(wraps(td,'s,strike,del'))st.strike=true;
       const raw=textOf(td),text=raw==='　'&&td.getAttribute('x:str')===null?'':raw,xnum=td.getAttribute('x:num'),xstr=td.getAttribute('x:str'),xbool=td.getAttribute('x:bool'),xfmla=td.getAttribute('x:fmla');let cell;
       if(xnum!==null&&xnum.trim()!==''&&Number.isFinite(+xnum))cell={t:'n',v:+xnum};
       else if(xbool!==null&&/^(true|false)$/i.test(xbool))cell={t:'b',v:/^true$/i.test(xbool)};
       else if(xstr!==null)cell={t:'s',v:xstr!==''?xstr.replace(/^'/,''):text};
       else if(st.numFmt==='@')cell={t:'s',v:text};
       else{const n=st.numFmt&&st.numFmt!=='General'?C.valueFromDisplay(text,st.numFmt):null;cell=n!==null?{t:'n',v:n}:C.infer(text);if(cell.t==='f'||text.startsWith("'"))cell={t:'s',v:text};}
       if(xfmla&&xfmla.startsWith('=')){cell={t:'f',f:xfmla};formulas=true;}
       // The format a typed value brings (12% 0%, 1,200 #,##0, a date) stays unless the source states one.
       cell.s={...cell.s,...st};const link=td.querySelector('a[href]')?.getAttribute('href');if(/^(https?:\/\/|mailto:)/i.test(link||''))cell.link=link;data.cells[C.addr(r,c)]=cell;
       if((rs>1||cs>1)&&!overflow){const m={r1:r,c1:c,r2:r+rs-1,c2:c+cs-1};data.merges.push(m);C.each(m,(rr,cc)=>occupied.add(C.addr(rr,cc)));}
       data.rows=Math.max(data.rows,r+rs);c+=cs;data.cols=Math.max(data.cols,c);
     }r++;}
   if(formulas)data.source={book:'clipboard',sheet:'',r:0,c:0};
   return data;
 }
 // Pastes data at the selection as Excel does (measured with Range.Copy): a block whose rows (columns) go a whole number
 // of times into the selection's is repeated over it, merges too (a merged cell selected alone counts as one cell); one
 // cell fills the whole selection, and a merged cell keeps its merge, with the value in its top left. The pasted cells
 // are then selected. The block of a cut is moved there instead (moveCells). Returns whether it pasted.
 function pastePayload(html,text){commit();let data;try{data=html?importHTML(html):null;if(!data){const rows=C.parseTSV(text),cols=Math.max(...rows.map(r=>r.length));data={version:1,rows:rows.length,cols,cells:{},merges:[]};rows.forEach((row,r)=>row.forEach((v,c)=>{data.cells[C.addr(r,c)]=C.infer(v);}));}}catch(e){error(e);return false;}
   const s=sheet(),q={...selected};
   if(marquee?.kind==='cut'&&fromBlock(data,marquee)){const m=marquee,from=book.sheets.find(x=>x.id===m.sheet),note=from&&from!==s&&refersInto(from,m.q)?'。別のシートへの移動なので、シートをまたぐ数式の参照は書き換えていません（このページの数式は、ほかのシートを参照できません）':'';
     const ok=!!from&&transaction(()=>{const d=moveCells(from,m.q,s,q.r1,q.c1);selected=d;active=[d.r1,d.c1];anchor=[...active];extent=[d.r2,d.c2];});if(ok)say('移動しました'+note);focusGrid();return ok;}
   if(!marquee&&fromBlock(data,spent)){say('切り取りは終わっています。貼り付けるには、もう一度切り取るかコピーしてください。');focusGrid();return false;}
   const keepMarquee=fromBlock(data,marquee),single=C.same(q,C.expanded(s,C.rect([q.r1,q.c1])));let ok;
   if(data.rows===1&&data.cols===1){const one=data.cells.A1||{t:'s',v:''};ok=transaction(()=>{if(C.splitsMerge(s,q))throw Error(MERGE_PART);C.each(q,(r,c)=>{const m=C.mergeAt(s,r,c),a=C.addr(r,c);if(m&&(m.r1!==r||m.c1!==c)){if(one.s)s.cells[a]={t:'s',v:'',s:C.clone(one.s)};else delete s.cells[a];return;}const cell=C.clone(one);if(cell.t==='f'&&data.source)cell.f=C.shiftFormula(cell.f,r-data.source.r,c-data.source.c);s.cells[a]=cell;});},{keepMarquee});}
   else{const h=q.r2-q.r1+1,w=q.c2-q.c1+1,nr=single||h%data.rows?1:h/data.rows,nc=single||w%data.cols?1:w/data.cols,area={r1:q.r1,c1:q.c1,r2:q.r1+nr*data.rows-1,c2:q.c1+nc*data.cols-1};
     ok=transaction(()=>{room(s,area);if(C.splitsMerge(s,area))throw Error(MERGE_PART);s.merges=s.merges.filter(m=>!C.overlap(m,area));for(let i=0;i<nr;i++)for(let j=0;j<nc;j++)C.paste(s,data,area.r1+i*data.rows,area.c1+j*data.cols);selected=area;active=[area.r1,area.c1];anchor=[...active];extent=[area.r2,area.c2];},{keepMarquee});}
   if(ok)say(data.source?'貼り付けました':'貼り付けました。Excelなど外部からの値は、コピー元に表示されていた値になります。');focusGrid();return ok;
 }
 // A paste or a move that runs past the sheet's last row or column makes the sheet larger (Excel's sheet has far more
 // rows and columns than any table), as far as this page's sheets go.
 function room(s,q){if(q.r2>=500||q.c2>=100)throw Error('貼り付け先がシートの上限（500行 × 100列）を超えます');s.rows=Math.max(s.rows,q.r2+1);s.cols=Math.max(s.cols,q.c2+1);}
 // Excel's move of cells (a cut and its paste, or a drag of the selection's border): the cells of q on sheet `from` go,
 // with their values, formats and merges, to the block at r,c of sheet `to`, and q is left empty, without formats too
 // (measured). Formulas that refer to the moved cells follow them, the moved formulas keep their references, and those
 // to the cells written over become #REF! (core.js movedFormula); shapes and pictures bound to cells follow the same
 // way. A block that would split a merged cell is refused. Returns the block written.
 function moveCells(from,q,to,r,c){const d={r1:r,c1:c,r2:r+q.r2-q.r1,c2:c+q.c2-q.c1},move={from:from.name,to:to.name,q,dr:r-q.r1,dc:c-q.c1},whole=(m,a)=>C.within(m.r1,m.c1,a)&&C.within(m.r2,m.c2,a);
   if(from===to&&C.same(d,q))return d;room(to,d);
   const moving=from.merges.filter(m=>whole(m,q));if((from===to?to.merges.filter(m=>!whole(m,q)):to.merges).some(m=>C.overlap(m,d)&&!whole(m,d)))throw Error(MERGE_PART);
   const cells=[];C.each(q,(rr,cc)=>{const cell=from.cells[C.addr(rr,cc)];if(cell)cells.push([rr+move.dr,cc+move.dc,C.clone(cell)]);});
   for(const [,,cell] of cells)if(cell.t==='f')cell.f=C.movedFormula(cell.f,from.name,move,true);
   for(const x of book.sheets){for(const cell of Object.values(x.cells))if(cell.t==='f')cell.f=C.movedFormula(cell.f,x.name,move);
     const at=ref=>ref==='#REF!'?ref:C.movedFormula('='+ref,x.name,move).slice(1);C.eachDrawing(x,p=>{if(p.textLink!==undefined)p.textLink=at(p.textLink);for(const k of Object.keys(p.bind||{}))p.bind[k]=at(p.bind[k]);});}
   C.each(q,(rr,cc)=>{delete from.cells[C.addr(rr,cc)];});from.merges=from.merges.filter(m=>!whole(m,q));
   to.merges=to.merges.filter(m=>!C.overlap(m,d));C.each(d,(rr,cc)=>{delete to.cells[C.addr(rr,cc)];});
   for(const [rr,cc,cell] of cells)to.cells[C.addr(rr,cc)]=cell;for(const m of moving)to.merges.push({r1:m.r1+move.dr,c1:m.c1+move.dc,r2:m.r2+move.dr,c2:m.c2+move.dc});
   return d;}
 // Whether a formula on sheet s, or a moved one, would need a reference to another sheet after the cells of q moved away.
 function refersInto(s,q){return Object.entries(s.cells).some(([a,cell])=>{if(cell.t!=='f')return false;if(C.within(...C.coord(a),q))return true;let hit=false;C.mapRanges(cell.f,ref=>{if((ref.sheet===undefined||ref.sheet.toLowerCase()===s.name.toLowerCase())&&C.within(ref.r1,ref.c1,q)&&C.within(ref.r2,ref.c2,q))hit=true;});return hit;});}
 async function pasteButton(){let html='',text='',image=null;try{const items=await navigator.clipboard.read();for(const item of items){if(item.types.includes('text/html'))html=await(await item.getType('text/html')).text();if(item.types.includes('text/plain'))text=await(await item.getType('text/plain')).text();const t=item.types.find(t=>PICTURE_TYPE.test(t));if(t&&!image)image=await item.getType(t);}if(!html&&!text&&!image)throw Error('貼り付ける内容がありません');}catch(_){say('貼り付け先を選んでCtrl+Vを押してください。ブラウザーの読み取り許可が必要です。');focusGrid();return;}if(image&&isPictureOnly(html,text)){pasteImage(image);return;}if(chosen.length)unpick();pastePayload(html,text);}
 // Shift+arrow (extend) moves the edge of the selection by one cell, as in Excel. While the moving end is in the rows or
 // columns a merged cell has widened the selection to, one step leaves the selection as it is; the end then goes on until
 // the selection changes or it reaches the sheet's edge (a step past the edge, as PageDown or PageUp near it takes, stops
 // at the edge), so a press never stops at the hidden cells of a merged cell.
 function move(dr,dc,extend=false){if(commit()===false)return;const s=sheet(),start=extend?extent:active,m=C.mergeAt(s,...start),at=!extend&&m&&lane&&C.within(...lane,m)?lane:start;let dest=[at[0]+dr,at[1]+dc];if(m&&!extend){if(dr>0)dest[0]=m.r2+1;if(dr<0)dest[0]=m.r1-1;if(dc>0)dest[1]=m.c2+1;if(dc<0)dest[1]=m.c1-1;}if(extend){const edge=([r,c])=>[Math.max(0,Math.min(s.rows-1,r)),Math.max(0,Math.min(s.cols-1,c))];dest=edge(dest);for(let next=edge([dest[0]+dr,dest[1]+dc]);(next[0]!==dest[0]||next[1]!==dest[1])&&C.same(C.selectionArea(s,C.rect(anchor,dest)),selected);next=edge([dest[0]+dr,dest[1]+dc]))dest=next;}select(extend?anchor:dest,dest,{scroll:true});if(!extend)lane=[Math.max(0,Math.min(s.rows-1,dest[0])),Math.max(0,Math.min(s.cols-1,dest[1]))];}
 // Tab moves along a row; the Enter that ends the run of Tabs goes to the next row below the cell where it began, as in
 // Excel (entering a table row by row).
 function advance(key,reverse=false){if(commit()===false)return;const q=selected,m=C.mergeAt(sheet(),...active);if((q.r1!==q.r2||q.c1!==q.c2)&&!(m&&C.same(m,q))){let [r,c]=active;const step=reverse?-1:1;for(let i=0;i<(q.r2-q.r1+1)*(q.c2-q.c1+1);i++){if(key==='Enter'){r+=step;if(r>q.r2){r=q.r1;c++;}if(r<q.r1){r=q.r2;c--;}if(c>q.c2)c=q.c1;if(c<q.c1)c=q.c2;}else{c+=step;if(c>q.c2){c=q.c1;r++;}if(c<q.c1){c=q.c2;r--;}if(r>q.r2)r=q.r1;if(r<q.r1)r=q.r2;}const merge=C.mergeAt(sheet(),r,c);if(!merge||merge.r1===r&&merge.c1===c)break;}active=[r,c];paintSelection();reveal(r,c);focusGrid();return;}if(key==='Tab'){if(tabStart===null)tabStart=active[1];keepTab=true;try{move(0,reverse?-1:1);}finally{keepTab=false;}return;}
   if(key==='Enter'&&!reverse&&tabStart!==null){const c=tabStart,mm=C.mergeAt(sheet(),...active),r=Math.min(sheet().rows-1,(mm?mm.r2:active[0])+1);tabStart=null;select([r,c],[r,c],{scroll:true});return;}
   move(key==='Enter'?(reverse?-1:1):0,0);}
 const ARROWS={ArrowUp:[-1,0],ArrowDown:[1,0],ArrowLeft:[0,-1],ArrowRight:[0,1]};
 function keydown(e){if(composing||e.isComposing)return;const cmd=e.ctrlKey||e.metaKey;if(e.altKey&&!cmd&&(e.key==='ArrowLeft'||e.key==='ArrowRight')){e.preventDefault();return;}
   if(cmd&&e.altKey&&e.key==='5'&&!editing){e.preventDefault();const first=C.drawings(sheet())[0];if(first)choose([first.id]);return;}
    if(chosen.length){shapeKeydown(e);return;}if(drawingItem&&e.key==='Escape'){e.preventDefault();endDrawing();say('図形の挿入を取り消しました');return;}
   if(editing){if(e.key==='Escape'){e.preventDefault();commit(true);focusGrid();}else if(e.key==='Enter'&&e.altKey){e.preventDefault();editor.setRangeText('\n',editor.selectionStart,editor.selectionEnd,'end');lineBreakTyped=true;point=null;hidePoint();$('formula').value=editor.value;fitEditor();}else if(e.key==='Enter'&&cmd){e.preventDefault();fillEntry();}else if(e.key==='Enter'||e.key==='Tab'){e.preventDefault();advance(e.key,e.shiftKey);}
     else if(e.key==='F2'&&!cmd&&!e.altKey){e.preventDefault();editMode=editMode==='edit'?'enter':'edit';point=null;hidePoint();say(editMode==='edit'?'編集':'入力');}else if(e.key==='F4'&&!cmd&&!e.altKey&&!e.shiftKey){e.preventDefault();cycleRef(editor);}
     else if(ARROWS[e.key]&&!e.altKey){if(pointKey(editor,e,ARROWS[e.key]))e.preventDefault();else if(editMode==='enter'){e.preventDefault();if(commit()!==false)keydown(e);}}
     // In 入力 mode Home, End, PageUp and PageDown too end the entry, as Excel's do (End only ends it here).
     else if(['Home','End','PageUp','PageDown'].includes(e.key)&&editMode==='enter'&&!/^[=＝+＋\-－]/.test(editor.value)){e.preventDefault();if(commit()!==false&&e.key!=='End')keydown(e);}
     else if(cmd&&!e.altKey&&(e.key===';'||e.key===':')){e.preventDefault();editor.setRangeText(nowText(e.key===':'),editor.selectionStart,editor.selectionEnd,'end');$('formula').value=editor.value;fitEditor();}return;}
   if(cmd&&['c','v','x'].includes(e.key.toLowerCase()))return;
   // Excel's Ctrl+2 / 3 / 4 / 5 (太字・斜体・下線・取り消し線), and Ctrl++ / Ctrl+- (挿入 / 削除).
   if(cmd&&!e.altKey&&!e.shiftKey&&e.key.length===1&&'2345'.includes(e.key)){e.preventDefault();const k={'2':'bold','3':'italic','4':'underline','5':'strike'}[e.key];format({[k]:!stAt(...active)[k]});return;}
   if(cmd&&!e.altKey&&(e.key==='+'||e.key==='-'||e.code==='NumpadAdd'||e.code==='NumpadSubtract')){e.preventDefault();insertOrDelete(e.key==='-'||e.code==='NumpadSubtract');return;}
   if(cmd){const k=e.key.toLowerCase();if(['z','y','b','i','u','a','s','f','h','d','r','k'].includes(k))e.preventDefault();switch(k){case 'k':linkCells();return;case 'z':undo(e.shiftKey);return;case 'y':undo(true);return;case 'b':format({bold:!stAt(...active).bold});return;case 'i':format({italic:!stAt(...active).italic});return;case 'u':format({underline:!stAt(...active).underline});return;case 'a':{const s=sheet(),all=C.rect([0,0],[s.rows-1,s.cols-1]),region=currentRegion(s,active);selectAround(region&&!C.same(selected,region)?region:all);return;}case 's':openHandoff();return;case 'f':find(false);return;case 'h':find(true);return;case 'd':fillSelection('down');return;case 'r':fillSelection('right');return;}
   }
   // Ctrl+Shift+arrow moves the selection's far edge (not the active cell) to the next edge of the data, on that axis
   // only, as in Excel: B2:B6 and Ctrl+Shift+→ give the table's B2:E6.
   if(ARROWS[e.key]){e.preventDefault();const [dr,dc]=ARROWS[e.key];if(cmd){if(e.shiftKey){const [r,c]=edgeFrom([dr?extent[0]:active[0],dc?extent[1]:active[1]],dr,dc),to=[dr?r:extent[0],dc?c:extent[1]],keep=[...active];select(anchor,to,{scroll:true});active=keep;paintSelection();}else{const p=edgeFrom(active,dr,dc);select(p,p,{scroll:true});}}else move(dr,dc,e.shiftKey);return;}
   // Ctrl+Space selects the selection's columns, Shift+Space its rows, Ctrl+Shift+Space the whole sheet.
   if(e.key===' '&&(cmd||e.shiftKey)&&!e.altKey){e.preventDefault();const s=sheet(),q=selected;selectAround(cmd&&e.shiftKey?C.rect([0,0],[s.rows-1,s.cols-1]):cmd?{r1:0,c1:q.c1,r2:s.rows-1,c2:q.c2}:{r1:q.r1,c1:0,r2:q.r2,c2:s.cols-1});return;}
   if(e.altKey&&!cmd&&e.key==='='){e.preventDefault();sum();return;}
   if(cmd&&!e.altKey&&(e.key===';'||e.key===':')){e.preventDefault();begin(nowText(e.key===':'),false,'enter');return;}
   if(e.key==='Enter'&&e.altKey){e.preventDefault();say('セル内の改行は、F2 かダブルクリックで編集を始めてから Alt+Enter');return;}
   // In copy mode Enter pastes into the selection, once: the mode ends and the active cell stays (Excel).
   if(e.key==='Enter'&&marquee&&!e.shiftKey&&!cmd){e.preventDefault();const m=marquee;if(pastePayload(m.p.html,m.p.text))endMarquee();return;}
   if(e.key==='Enter'||e.key==='Tab'){e.preventDefault();advance(e.key,e.shiftKey);return;}
   // Shift+F4 is Excel's 「次を検索」 with the find dialog closed: the next cell for the text last looked for.
   if(e.key==='F4'&&e.shiftKey&&!cmd&&!e.altKey){e.preventDefault();findNextCell(false);return;}
   if(e.key==='F2'){e.preventDefault();begin();return;}
   if(e.key==='F9'){e.preventDefault();render();return;} // F9 computes again, as in Excel: NOW, TODAY and RAND change
   // Delete empties the selection; Backspace starts an entry of nothing in the active cell alone (Esc leaves it as it was).
   if(e.key==='Delete'){e.preventDefault();clear();return;}if(e.key==='Backspace'){e.preventDefault();begin('',false,'enter');return;}
   // Ctrl+Home goes to A1, or, with frozen panes, to the first cell below and right of them as in Excel (the scrolled
   // part then shows its start). With every row (column) frozen nothing scrolls that way, and it goes to the first row
   // (column) as without frozen panes. Ctrl+Shift+Home still extends to A1.
   if(e.key==='Home'){e.preventDefault();const s=sheet(),fr=s.freeze?.rows||0,fc=s.freeze?.cols||0,p=cmd?(e.shiftKey?[0,0]:[fr<s.rows?fr:0,fc<s.cols?fc:0]):[active[0],0];select(e.shiftKey?anchor:p,p,{scroll:true});return;}if(e.key==='End'&&cmd){e.preventDefault();const u=used(),p=[u.r2,u.c2];select(e.shiftKey?anchor:p,p,{scroll:true});return;}
   // Ctrl+PageDown / PageUp go to the next / previous sheet as in Excel; Chrome keeps those keys for its own tabs, so
   // Excel for the web's Ctrl+Alt+PageDown / PageUp do it too. Alt alone pages sideways.
   if(e.key==='PageDown'||e.key==='PageUp'){e.preventDefault();if(cmd){if(!e.shiftKey)stepSheet(e.key==='PageDown'?1:-1);return;}page(e.key==='PageDown'?1:-1,e.altKey,e.shiftKey);return;}
   if(e.key==='ContextMenu'||e.key==='F10'&&e.shiftKey&&!cmd&&!e.altKey){e.preventDefault();openSelectionMenu();return;}
   if(e.key==='Escape'){endMarquee();$('context-menu').hidden=true;return;}
 }
 editor.addEventListener('keydown',keydown);viewport.addEventListener('keydown',e=>{if(e.target===viewport)keydown(e);});
 editor.addEventListener('beforeinput',e=>{if(!editing&&e.inputType.startsWith('insert'))startEntry(true);});
 editor.addEventListener('compositionstart',()=>{composing=true;if(!editing)startEntry(false);});editor.addEventListener('compositionend',()=>{composing=false;});editor.addEventListener('input',()=>{point=null;hidePoint();$('formula').value=editor.value;if(editing)fitEditor();});editor.addEventListener('pointerdown',()=>{point=null;hidePoint();});
 document.addEventListener('copy',e=>{if(e.defaultPrevented||editing||formulaEditing||modalOpen()||!['cell-editor','viewport'].includes(document.activeElement?.id))return;const p=payload();e.clipboardData.setData('text/html',p.html);e.clipboardData.setData('text/plain',p.text);e.preventDefault();startMarquee('copy',p);});
 document.addEventListener('cut',e=>{if(editing||formulaEditing||modalOpen()||!['cell-editor','viewport'].includes(document.activeElement?.id))return;if(C.splitsMerge(sheet(),selected)){e.preventDefault();error(Error(MERGE_PART));return;}const p=payload();e.clipboardData.setData('text/html',p.html);e.clipboardData.setData('text/plain',p.text);e.preventDefault();startMarquee('cut',p);});
 document.addEventListener('paste',e=>{if(editing||formulaEditing||modalOpen()||!['cell-editor','viewport'].includes(document.activeElement?.id))return;e.preventDefault();const html=e.clipboardData.getData('text/html'),text=e.clipboardData.getData('text/plain'),image=[...e.clipboardData.files].find(f=>PICTURE_TYPE.test(f.type));if(image&&isPictureOnly(html,text)){pasteImage(image);return;}if(!html&&!text){say(NOTHING_TO_PASTE);return;}pastePayload(html,text);});
 // A clipboard with no table, text or picture (a file copied in the file manager) pastes nothing: it must not empty cells.
 const NOTHING_TO_PASTE='貼り付けられる内容がありません';
 // A shape's text link typed in the formula bar (Excel's way: = and then a click on the cell): a click on a cell right
 // after the = puts the cell's address there ($H$10) and keeps the shape chosen; any other click first ends the typing,
 // for the shape still chosen.
 function pointLink(e){const td=e.target.closest('td');if(formulaEditing!=='shape'||e.button!==0||!td)return false;const f=$('formula'),at=f.selectionStart,head=f.value.slice(0,at),m=/=\s*(\$?[A-Za-z]{1,3}\$?\d+)?$/.exec(head);
   if(!m)return false;const r=+td.dataset.r,c=+td.dataset.c,ref='$'+C.colName(c)+'$'+(r+1),start=at-(m[1]?.length||0);f.setRangeText(ref,start,at,'end');e.preventDefault();return true;}
 grid.addEventListener('pointerdown',e=>{
   if(drawingItem){if(e.button===0&&e.target.closest('td')){startDraw(e);return;}endDrawing();}
   if(pointLink(e)||pointCell(e))return;if(formulaEditing==='shape')commit();
   if(chosen.length){if(shapeTyping)finishTyping();chosen=[];renderPictures();say('準備完了');}
   if(objectSelect&&e.button===0&&e.target.closest('td')){e.preventDefault();commit();const pp=panePoint(e);shapeDrag={kind:'marquee',start:pp,now:pp,pane:pp.pane,moved:false};return;}
   if(e.button!==0)return;const rs=e.target.closest('[data-resize-row],[data-resize-col]');if(rs){commit();e.preventDefault();const axis=rs.dataset.resizeCol!==undefined?'col':'row',index=+(rs.dataset.resizeCol??rs.dataset.resizeRow),[first,last]=boundarySpan(axis,index);resize={axis,index,first,last,start:axis==='col'?e.clientX:e.clientY,value:axis==='col'?C.width(sheet(),index):C.height(sheet(),index),before:checkpoint()};if(axis==='col')resize.follow=followRows(sheet(),sheet(),wrappedRows(sheet(),c=>c>=first&&c<=last));showSizeTip(e,axis==='col',resize.value);return;}
   const cell=e.target.closest('td'),rh=e.target.closest('[data-row]'),ch=e.target.closest('[data-col]');e.preventDefault();
   if(cell){const p=[+cell.dataset.r,+cell.dataset.c];if(e.ctrlKey&&cell.dataset.link){window.open(cell.dataset.link,'_blank','noopener,noreferrer');return;}if(cell.dataset.link&&!e.shiftKey&&!e.altKey&&!e.metaKey&&overLinkText(cell,e)){linkPress={url:cell.dataset.link,p,x:e.clientX,y:e.clientY,timer:setTimeout(()=>pressLink(false),LINK_HOLD)};return;}select(e.shiftKey?anchor:p,p);drag={anchor:[...anchor],kind:'cells'};}
   else if(rh){const r=+rh.dataset.row;select(e.shiftKey?[anchor[0],0]:[r,0],[r,sheet().cols-1]);drag={anchor:[...anchor],kind:'rows'};}
   else if(ch){const c=+ch.dataset.col;select(e.shiftKey?[0,anchor[1]]:[0,c],[sheet().rows-1,c]);drag={anchor:[...anchor],kind:'cols'};}
   else if(e.target.closest('[data-corner]'))select([0,0],[sheet().rows-1,sheet().cols-1]);
 });
 grid.addEventListener('dblclick',e=>{const col=e.target.closest('[data-resize-col]'),row=e.target.closest('[data-resize-row]');if(col){autofit('col',+col.dataset.resizeCol);return;}if(row){autofit('row',+row.dataset.resizeRow);return;}if(e.target.closest('td'))begin(undefined,false,'edit',caretAt(e));});
 // A double-click puts the insertion point where it was made, in a cell whose text is shown as it is edited.
 function caretAt(e){const span=e.target.closest('td')?.querySelector('.cell-text'),cell=C.get(sheet(),...active);if(!span||cell.t!=='s'||span.textContent!==editTextAt(...active))return undefined;const p=document.caretPositionFromPoint?.(e.clientX,e.clientY);if(p&&span.contains(p.offsetNode))return p.offset;const r=document.caretRangeFromPoint?.(e.clientX,e.clientY);return r&&span.contains(r.startContainer)?r.startOffset:undefined;}
 // While an edge is dragged, the columns' widths or the rows' heights are set on the grid as it is; text that runs into
 // the next cells and numbers that no longer fit are drawn again when the button is released. Frozen rows and columns
 // are placed by the sizes before them, so dragging one of their edges builds the grid.
 function resizePreview(){const s=sheet(),col=resize.axis==='col',body=grid.tBodies[0];if(resize.first<((col?s.freeze?.cols:s.freeze?.rows)||0)||!body){render();return;}
   if(col){const cols=grid.querySelector('colgroup')?.children;for(let i=resize.first;i<=resize.last;i++)if(cols?.[i+1])cols[i+1].style.width=C.width(s,i)+'px';grid.style.width=(42+Array.from({length:s.cols},(_,c)=>C.width(s,c)).reduce((a,b)=>a+b,0))+'px';}
   else for(let i=resize.first;i<=resize.last;i++){const tr=body.rows[i];if(!tr)continue;const h=C.height(s,i);tr.style.height=h+'px';for(const td of tr.querySelectorAll('td'))if(td.rowSpan===1&&!td._split){td._height=h;td.firstChild.style.height=cellInner(h,1)+'px';fitBottom(td);}}
   renderPictures();paintSelection();}
 // While a boundary is dragged, the size is shown by the pointer as Excel shows it: 幅: 12.63 (106 ピクセル), the width in
 // digits of the standard font (8px each for Yu Gothic 11pt, after 5px of padding), or 高さ: 18.75 (25 ピクセル), in pt.
 const sizeTip=document.createElement('div');sizeTip.id='size-tip';sizeTip.hidden=true;Object.assign(sizeTip.style,{position:'fixed',zIndex:'70',pointerEvents:'none',background:'#fff',border:'1px solid #767676',boxShadow:'0 1px 3px #0003',padding:'2px 6px',fontSize:'12px',color:'#242424',whiteSpace:'nowrap'});document.body.append(sizeTip);
 function showSizeTip(e,col,px){sizeTip.textContent=col?'幅: '+((px-5)/8).toFixed(2)+' ('+px+' ピクセル)':'高さ: '+(px*.75).toFixed(2)+' ('+px+' ピクセル)';sizeTip.style.left=(e.clientX+14)+'px';sizeTip.style.top=Math.max(0,e.clientY-30)+'px';sizeTip.hidden=false;}
 document.addEventListener('pointermove',e=>{
   if(linkPress&&Math.hypot(e.clientX-linkPress.x,e.clientY-linkPress.y)>4)pressLink(false);
   if(resize){const z=(book.view?.zoom??100)/100,v=resize.value+((resize.axis==='col'?e.clientX:e.clientY)-resize.start)/z;const s=sheet(),col=resize.axis==='col',sizes=col?s.colWidths:s.rowHeights,[min,max]=col?C.SIZE_LIMITS.colWidth:C.SIZE_LIMITS.rowHeight,size=Math.round(Math.max(min,Math.min(max,v)));showSizeTip(e,col,size);let same=true;for(let i=resize.first;i<=resize.last;i++)if(sizes[i]!==size){setSize(s,col?'colWidths':'rowHeights',i,size);same=false;}if(same)return;C.rerouteConnectors(s,resize.before.book.sheets.find(x=>x.id===s.id));resizePreview();return;}
   // The sheet scrolls up (left) while the pointer is past the top (left) edge of the cells: over the column headers (row
   // numbers), whose size follows the zoom, or beyond them. A drag over the column headers selects whole columns and so
   // scrolls only sideways, and one over the row numbers only up and down, as in Excel.
   dragMove(e);
 });
 // While a drag is past an edge of the view, the sheet scrolls on (and the selection grows) without the pointer moving,
 // as in Excel.
 function dragMove(e){
   if(!drag&&!fill){clearInterval(dragTimer);dragTimer=null;return;}dragEvent=e;const vp=viewport.getBoundingClientRect(),corner=grid.tHead.rows[0].cells[0].getBoundingClientRect(),down=drag?.kind!=='cols',across=drag?.kind!=='rows';const past=down&&(e.clientY>vp.bottom-20||e.clientY<corner.bottom)||across&&(e.clientX>vp.right-20||e.clientX<corner.right);if(down&&e.clientY>vp.bottom-20)viewport.scrollTop+=25;if(down&&e.clientY<corner.bottom)viewport.scrollTop-=25;if(across&&e.clientX>vp.right-20)viewport.scrollLeft+=25;if(across&&e.clientX<corner.right)viewport.scrollLeft-=25;
   if(past&&!dragTimer)dragTimer=setInterval(()=>dragMove(dragEvent),60);else if(!past&&dragTimer){clearInterval(dragTimer);dragTimer=null;}
   // The selection runs to the row and column under the pointer, read from the row numbers and the column headers. Past
   // the edges of the cells in view (over the headers, the formula bar, the corner or the status bar, or past the end of
   // a table that ends inside the view) it runs to the row (column) in view at that edge, so, as in Excel, it reaches the
   // rows and columns the scroll above brings in, and neither stops nor shrinks to the anchor's row (column).
   // The fill handle lies partly over the cells right of and below the selection's corner; while the pointer is still on
   // it, the fill stays as it is, so a press on the handle that moves a pixel or two fills nothing.
   if(fill&&document.elementFromPoint(e.clientX,e.clientY)?.closest('#fill-handle'))return;
   const g=grid.getBoundingClientRect(),x=Math.max(corner.right+1,Math.min(e.clientX,Math.min(vp.left+viewport.clientLeft+viewport.clientWidth,g.right)-1)),y=Math.max(corner.bottom+1,Math.min(e.clientY,Math.min(vp.top+viewport.clientTop+viewport.clientHeight,g.bottom)-1)),rh=document.elementFromPoint(corner.left+1,y)?.closest('[data-row]'),ch=document.elementFromPoint(x,corner.top+1)?.closest('[data-col]');if(!rh||!ch)return;let r=+rh.dataset.row,c=+ch.dataset.col;if(fill){fillTo(r,c);return;}
   if(drag.kind==='move'){moveTo(e,r,c);return;}
   if(drag.kind==='point'){if(point){if(drag.axis)pointHeads(drag.input,drag.axis,drag.from,drag.axis==='col'?c:r);else pointAt(drag.input,point.anchor,[r,c]);}return;}
   if(drag.kind==='rows')c=sheet().cols-1;if(drag.kind==='cols')r=sheet().rows-1;extent=[r,c];active=[...drag.anchor];selected=C.selectionArea(sheet(),C.rect(drag.anchor,[r,c]));paintSelection();
   // While selecting, the name box shows the size (3R x 2C), as Excel's does.
   if(selected.r1!==selected.r2||selected.c1!==selected.c2)$('name-box').value=(selected.r2-selected.r1+1)+'R x '+(selected.c2-selected.c1+1)+'C';
 }
 // A click on a boundary that changed no size must not redraw the table: the redraw replaces the header under the
 // pointer, and the double-click (autofit) would then never arrive.
 document.addEventListener('pointerup',e=>{if(linkPress)pressLink(true);clearInterval(dragTimer);dragTimer=null;if(drag?.kind==='move'){endMove(e);return;}if(drag&&drag.kind!=='point'&&!chosen.length)paintSelection();drag=null;sizeTip.hidden=true;if(resize){fitAnchors(sheet(),resize.before.book.sheets.find(x=>x.id===book.activeSheet));const changed=JSON.stringify(resize.before.book)!==JSON.stringify(book);const follow=resize.follow;if(changed){history.push(resize.before);future=[];}resize=null;if(changed){render();if(follow?.()){C.rerouteConnectors(sheet(),history.at(-1).book.sheets.find(x=>x.id===book.activeSheet));render();}}focusGrid();}if(fill)endFill(e);});
 $('fill-handle').addEventListener('pointerdown',e=>{if(drawingItem&&e.button===0){startDraw(e);return;}if(objectSelect&&e.button===0){e.preventDefault();e.stopPropagation();commit();const pp=panePoint(e);shapeDrag={kind:'marquee',start:pp,now:pp,pane:pp.pane,moved:false};return;}e.preventDefault();e.stopPropagation();commit();fill={q:{...selected},dst:null,clear:null};});
 // The fill handle, as Excel's: the fill runs one way, along the side the pointer is furthest past (down, up, right or
 // left), in whole repeats of a source that holds merged cells. Dragged back inside the selection, it shades the cells
 // it will clear. Released with Ctrl, it makes a series of what it would copy and copies the rest (core.js autoFill).
 const fillShade=document.createElement('div');fillShade.id='fill-shade';fillShade.hidden=true;$('pictures').before(fillShade);
 function fillTo(r,c){const q=fill.q,s=sheet(),past={down:r-q.r2,up:q.r1-r,right:c-q.c2,left:q.c1-c},way=Object.keys(past).reduce((a,b)=>past[b]>past[a]?b:a);fill.dst=fill.clear=null;
   if(past[way]>0){const across=way==='left'||way==='right',n=across?q.c2-q.c1+1:q.r2-q.r1+1,size=across?s.cols:s.rows,step=s.merges.some(m=>C.overlap(m,q))?n:1,reach=Math.ceil(past[way]/step)*step,d={...q};
     if(way==='down')d.r2=Math.min(q.r2+reach,size-1-(size-1-q.r2)%step);else if(way==='up')d.r1=Math.max(q.r1-reach,q.r1%step);else if(way==='right')d.c2=Math.min(q.c2+reach,size-1-(size-1-q.c2)%step);else d.c1=Math.max(q.c1-reach,q.c1%step);
     if(!C.same(d,q))fill.dst=d;}
   else{const rows=q.r2-Math.max(q.r1,r),cols=q.c2-Math.max(q.c1,c);if(rows>0&&rows>=cols)fill.clear={r1:Math.max(q.r1,r)+1,c1:q.c1,r2:q.r2,c2:q.c2};else if(cols>0)fill.clear={r1:q.r1,c1:Math.max(q.c1,c)+1,r2:q.r2,c2:q.c2};}
   selected=fill.dst||{...q};paintSelection();fillShade.hidden=!fill.clear;if(fill.clear){positionRect(fillShade,fill.clear);fillShade.style.zIndex=frameZ(fill.clear);}}
 function endFill(e){const f=fill;fill=null;fillShade.hidden=true;selected=f.q;
   if(f.clear){const keep=f.clear.r1>f.q.r1?{...f.q,r2:f.clear.r1-1}:{...f.q,c2:f.clear.c1-1};if(C.splitsMerge(sheet(),f.clear)){render();error(Error(MERGE_PART));return;}
     transaction(()=>{const s=sheet();C.each(f.clear,(r,c)=>{const cell=C.get(s,r,c),a=C.addr(r,c);if(cell.s)s.cells[a]={t:'s',v:'',s:C.clone(cell.s)};else delete s.cells[a];});selected=keep;});}
   else if(f.dst)applyFill(f.q,f.dst,{flip:e.ctrlKey||e.metaKey});else render();focusGrid();}
 // Fills dst from src (core.js autoFill) as one step, and selects dst. The merged cells of the source are repeated; the
 // cells filled lose their own merges, and one that reaches out of them stops the fill with Excel's message.
 const FILL_MERGE='この操作を行うには、すべての結合セルを同じサイズにする必要があります。';
 function applyFill(src,dst,{flip=false,copy=false,select=dst}={}){if(C.same(src,dst))return;const s=sheet(),area=dst.r2>src.r2?{...src,r1:src.r2+1,r2:dst.r2}:dst.r1<src.r1?{...src,r1:dst.r1,r2:src.r1-1}:dst.c2>src.c2?{...src,c1:src.c2+1,c2:dst.c2}:{...src,c1:dst.c1,c2:src.c1-1};
   if(C.splitsMerge(s,area)){render();error(Error(FILL_MERGE));return;}
   transaction(()=>{const f=C.autoFill(book,s,src,dst,{flip,copy});s.merges=s.merges.filter(m=>!C.overlap(m,area));for(const [r,c,cell] of f.cells){const a=C.addr(r,c);if(cell)s.cells[a]=cell;else delete s.cells[a];}s.merges.push(...f.merges);selected={...select};});}
 // Ctrl+D (Ctrl+R) copies the top row (left column) of the selection over it, as Excel's FillDown (FillRight); with one
 // row (column) selected, the row above (the column left of it) is copied into it (measured).
 function fillSelection(dir){const q={...selected},src={...q},dst={...q};if(dir==='down'){if(q.r1===q.r2){if(!q.r1){focusGrid();return;}src.r1=src.r2=dst.r1=q.r1-1;}else src.r2=q.r1;}else{if(q.c1===q.c2){if(!q.c1){focusGrid();return;}src.c1=src.c2=dst.c1=q.c1-1;}else src.c2=q.c1;}
   applyFill(src,dst,{copy:true,select:q});focusGrid();}
 // A double-click on the fill handle fills down as far as the column beside the selection holds data (the one on the
 // left, else the one on the right), as Excel's does.
 $('fill-handle').addEventListener('dblclick',e=>{e.preventDefault();e.stopPropagation();const s=sheet(),q={...selected},has=(r,c)=>r<s.rows&&c>=0&&c<s.cols&&C.raw(C.get(s,r,c))!=='';let end=q.r2;
   for(const c of [q.c1-1,q.c2+1])if(has(q.r2+1,c)){end=q.r2+1;while(has(end+1,c))end++;break;}if(end>q.r2)applyFill(q,{...q,r2:end});focusGrid();});
 // Dragging the selection's border moves its cells, as Excel's drag and drop (a move as a cut and its paste: moveCells);
 // Ctrl held when dropping copies them instead. A grey frame shows where they go, and cells written over that hold
 // something are asked about first, as Excel asks. The border is grabbed within 3 screen pixels of the frame's edge
 // (the pointer then shows the move cursor); nothing lies over the cells for it, and a press there that does not move is
 // a click on the cell under it. While a cell is being entered (pointing at cells for a formula) the border is not grabbed.
 const moveFrame=document.createElement('div');moveFrame.id='move-frame';moveFrame.hidden=true;$('sheet-surface').append(moveFrame);
 function onBorder(e){if(editing||formulaEditing||chosen.length||drawingItem||objectSelect||fill||drag||!e.target.closest?.('td'))return false;const b=$('selection').getBoundingClientRect(),x=e.clientX,y=e.clientY,k=3;
   return x>=b.left-k&&x<=b.right+k&&y>=b.top-k&&y<=b.bottom+k&&(Math.abs(x-b.left)<=k||Math.abs(x-b.right)<=k||Math.abs(y-b.top)<=k||Math.abs(y-b.bottom)<=k);}
 grid.addEventListener('pointermove',e=>{if(!e.buttons)grid.classList.toggle('grab-border',onBorder(e));});grid.addEventListener('pointerleave',()=>grid.classList.remove('grab-border'));
 // Before the grid's own handler (which would start selecting): a press on the border starts the move.
 grid.addEventListener('pointerdown',e=>{if(e.button!==0||e.shiftKey||!onBorder(e))return;e.preventDefault();e.stopImmediatePropagation();if(commit()===false)return;
   const td=e.target.closest('td'),q={...selected},r=+td.dataset.r,c=+td.dataset.c;drag={kind:'move',q,grab:[Math.min(q.r2,Math.max(q.r1,r))-q.r1,Math.min(q.c2,Math.max(q.c1,c))-q.c1],x:e.clientX,y:e.clientY,at:[r,c],to:null,moved:false};},true);
 function moveTo(e,r,c){const d=drag,s=sheet();if(!d.moved&&Math.hypot(e.clientX-d.x,e.clientY-d.y)<4)return;d.moved=true;const h=d.q.r2-d.q.r1,w=d.q.c2-d.q.c1,r1=Math.max(0,Math.min(s.rows-1-h,r-d.grab[0])),c1=Math.max(0,Math.min(s.cols-1-w,c-d.grab[1]));
   d.to={r1,c1,r2:r1+h,c2:c1+w};moveFrame.hidden=false;positionRect(moveFrame,d.to);say((e.ctrlKey||e.metaKey?'コピー先: ':'移動先: ')+C.addr(r1,c1)+(h||w?':'+C.addr(d.to.r2,d.to.c2):'')+'（Ctrl を押したまま離すとコピー）');}
 async function endMove(e){const d=drag,s=sheet(),copy=e.ctrlKey||e.metaKey;drag=null;moveFrame.hidden=true;
   if(!d.moved){const [r,c]=d.at;select(e.shiftKey?anchor:[r,c],[r,c]);return;}
   if(!d.to||C.same(d.to,d.q)){say('準備完了');focusGrid();return;}
   let filled=false;C.each(d.to,(r,c)=>{if((copy||!C.within(r,c,d.q))&&C.raw(C.get(s,r,c))!=='')filled=true;});
   if(filled&&!await message('セルの移動','ここには既にデータがあります。置き換えますか?',{confirm:true})){say('準備完了');return;}
   if(copy){const data=C.rangeData(book,s,d.q);transaction(()=>{if(C.splitsMerge(s,d.to))throw Error(MERGE_PART);s.merges=s.merges.filter(m=>!C.overlap(m,d.to));C.paste(s,data,d.to.r1,d.to.c1);selected={...d.to};active=[d.to.r1,d.to.c1];anchor=[...active];extent=[d.to.r2,d.to.c2];});say('コピーしました');}
   else if(transaction(()=>{const to=moveCells(s,d.q,s,d.to.r1,d.to.c1);selected=to;active=[to.r1,to.c1];anchor=[...active];extent=[to.r2,to.c2];}))say('移動しました');focusGrid();}
 // The rows (columns) that dragging or double-clicking the boundary of header `index` acts on: as in Excel, every
 // selected one when whole rows (columns) are selected and `index` is among them; otherwise `index` alone.
 function boundarySpan(axis,index){const s=sheet(),q=selected,whole=axis==='col'?q.r1===0&&q.r2===s.rows-1:q.c1===0&&q.c2===s.cols-1,first=axis==='col'?q.c1:q.r1,last=axis==='col'?q.c2:q.r2;return whole&&first<=index&&index<=last?[first,last]:[index,index];}
 // index: the header whose boundary was double-clicked; without it, the selected columns (rows).
 // Excel's AutoFit (measured in desktop Excel 16.0): a column fits its widest shown value, and a column without values, or
 // with values only in merged cells, keeps its width. A row fits its tallest cell as drawn: wrapped text and large letters
 // take the height they take on the screen (measured in the page, as growRow does), an empty cell counts with its font,
 // and a merged cell over more than one row does not count; a row is never lower than the default height.
 function autofit(axis,index){const s=sheet(),q={...selected};if(index!==undefined){const [first,last]=boundarySpan(axis,index);if(axis==='col'){q.c1=first;q.c2=last;}else{q.r1=first;q.r2=last;}}const canvas=document.createElement('canvas'),ctx=canvas.getContext('2d');
   const heights=axis==='row'?Array.from({length:q.r2-q.r1+1},(_,i)=>rowFit(s,q.r1+i)):null;
   transaction(()=>{if(axis==='col')for(let c=q.c1;c<=q.c2;c++){let size=24,any=false;for(let r=0;r<s.rows;r++){if(C.mergeAt(s,r,c))continue;const st=stAt(r,c),label=shownText(labelAt(r,c),st);if(label==='')continue;any=true;ctx.font=(st.bold?'bold ':'')+(st.italic?'italic ':'')+st.size+'pt "'+st.font+'"';for(const line of label.split('\n'))size=Math.max(size,ctx.measureText(line).width+10+st.indent*10);}if(any)setSize(s,'colWidths',c,Math.min(C.SIZE_LIMITS.colWidth[1],Math.ceil(size)));}else heights.forEach((h,i)=>setSize(s,'rowHeights',q.r1+i,h));});focusGrid();}
 // The height row r needs: down to the foot of the letters of the tallest text of its cells as the screen draws it (the
 // last line's letters, not its whole line box: a row of the default height already shows 11pt letters in a line box a
 // little taller than the row), with the cell's bottom line; an empty cell with a format of its own is measured with a
 // letter in its font. At least the default height.
 function rowFit(s,r,tr=grid.tBodies[0]?.rows[r]){let need=0;if(!tr)return C.height(s,r);
   for(const td of tr.querySelectorAll('td')){const m=C.mergeAt(s,+td.dataset.r,+td.dataset.c);if(m&&m.r1!==m.r2)continue;const span=td.querySelector('.cell-text'),box=span?.parentElement,inner=parseFloat(box?.style.height),seen=box?.getBoundingClientRect().height;if(!span||!seen||!inner)continue;
     const empty=!span.textContent;if(empty&&!C.get(s,+td.dataset.r,+td.dataset.c).s)continue;if(empty)span.textContent='あ';const range=document.createRange();range.selectNodeContents(span);need=Math.max(need,(range.getBoundingClientRect().bottom-span.getBoundingClientRect().top)*inner/seen);if(empty)span.textContent='';}
   return Math.min(C.SIZE_LIMITS.rowHeight[1],Math.max(22,Math.ceil(need)+1));}
 // A row whose height was not set by hand follows its letters, as Excel's does (measured in desktop Excel 16.0): a larger
 // font or wrapped text makes it higher, and taking that away brings it back. The page keeps no mark of a height set by
 // hand, so a row counts as one that follows when it has no height, or about the height its content needed before the
 // change (within AUTO_SLACK px: the 25px of a row of an imported book).
 const AUTO_SLACK=4;
 // What of a cell can change the height of its row ('' : nothing beyond the default height).
 function heightSign(s,cell){if(!cell)return '';const st=C.style(book,s,cell);return st.wrap?JSON.stringify([st.font,st.size,st.bold,st.italic,st.indent,st.numFmt,cell.t==='f'?cell.f:cell.v]):st.size>C.DEFAULT.size||cell.s?.font!==undefined?st.font+' '+st.size:'';}
 // The rows of sheet s whose cells changed from old in what their height depends on (not after rows or columns came or went).
 function rowsToFit(old,s){if(!old||old.rows!==s.rows||old.cols!==s.cols)return [];const rows=new Set(wrappedRows(s,c=>C.width(old,c)!==C.width(s,c)));for(const a of new Set([...Object.keys(old.cells),...Object.keys(s.cells)])){const was=old.cells[a],now=s.cells[a];if(JSON.stringify(was)!==JSON.stringify(now)&&heightSign(old,was)!==heightSign(s,now)){const r=C.coord(a)[0];if(r<s.rows)rows.add(r);}}return [...rows];}
 // The rows with wrapped text in a column that `changed` (its width): their lines break elsewhere.
 function wrappedRows(s,changed){const cols=new Set(Array.from({length:s.cols},(_,c)=>c).filter(changed));if(!cols.size)return [];return [...new Set(Object.entries(s.cells).filter(([a,cell])=>{const [r,c]=C.coord(a);return r<s.rows&&cols.has(c)&&C.style(book,s,cell).wrap;}).map(([a])=>C.coord(a)[0]))];}
 // Called with the grid drawn as sheet old: returns a function that, the grid drawn anew from sheet s, sets the heights
 // of those of `rows` that follow their content, and tells whether any height changed.
 function followRows(old,s,rows=rowsToFit(old,s)){const before=rows.map(r=>[r,rowFit(old,r),C.height(old,r),old.rowHeights[r]]);return ()=>{let changed=false;for(const [r,need,h,set] of before){if(s.rowHeights[r]!==set||set!=null&&Math.abs(h-need)>AUTO_SLACK)continue;const now=rowFit(s,r);if(now!==need&&now!==h){setSize(s,'rowHeights',r,now);changed=true;}}return changed;};}
 // A book may give no height to a row with large letters or wrapped text (Excel fits such a row to them as it opens): the
 // rows are made as high as the screen needs before anything is shown. This is how the book opens, not an edit of it.
 function fitUnsetRows(){const shown=book.activeSheet;for(const s of book.sheets){const rows=[...new Set(Object.entries(s.cells).filter(([,cell])=>{const st=C.style(book,s,cell);return st.size>C.DEFAULT.size||st.wrap&&(cell.t==='f'||cell.v!=='');}).map(([a])=>C.coord(a)[0]))].filter(r=>r<s.rows&&s.rowHeights[r]==null);
     if(!rows.length)continue;
     // Only the rows to measure are drawn: drawing a large sheet whole once more takes seconds.
     book.activeSheet=s.id;renderCache=new Map();const cols=document.createElement('colgroup');cols.innerHTML='<col style="width:42px">'+Array.from({length:s.cols},(_,c)=>'<col style="width:'+C.width(s,c)+'px">').join('');
     const body=document.createElement('tbody'),ctx=gridContext(s,new Map(),true),built=rows.map(r=>[r,body.appendChild(buildRow(s,r,ctx))]);grid.replaceChildren(cols,body);grid.style.width=(42+Array.from({length:s.cols},(_,c)=>C.width(s,c)).reduce((a,b)=>a+b,0))+'px';
     for(const [r,tr] of built){const h=rowFit(s,r,tr);if(h>C.height(s,r))setSize(s,'rowHeights',r,h);}grid.replaceChildren();}
   book.activeSheet=shown;renderCache=new Map();savedState=content();}
 // The format Excel gives the cells of an inserted column (row), measured in desktop Excel 16.0: everything but the
 // borders comes from the cell on the left (above); a top and bottom (left and right) border only where the cells on
 // both sides of the insertion have the same one, so that lines running through the table go on; nothing at column A
 // (row 1). A cell of a merged area has the merged cell's format, with the borders of the edges that it lies on.
 const EDGES=['borderTop','borderRight','borderBottom','borderLeft'];
 function cellStyle(s,r,c){const m=C.mergeAt(s,r,c),st={...(C.get(s,m?m.r1:r,m?m.c1:c).s||{})};if(m){const ms=C.mergeStyle(book,s,m);for(const k of ['borderRight','borderBottom'])if(ms[k]!=='none')st[k]=ms[k];if(r!==m.r1)delete st.borderTop;if(r!==m.r2)delete st.borderBottom;if(c!==m.c1)delete st.borderLeft;if(c!==m.c2)delete st.borderRight;}return st;}
 function insertedStyle(s,axis,at,i){if(!at)return null;const before=axis==='row'?cellStyle(s,at-1,i):cellStyle(s,i,at-1),after=axis==='row'?cellStyle(s,at,i):cellStyle(s,i,at),st={};for(const [k,v] of Object.entries(before))if(!EDGES.includes(k))st[k]=v;for(const k of axis==='row'?['borderLeft','borderRight']:['borderTop','borderBottom'])if(before[k]&&before[k]!=='none'&&before[k]===after[k])st[k]=before[k];return Object.keys(st).length?C.clone(st):null;}
 async function structural(axis,remove){commit();const s=sheet(),at=axis==='row'?selected.r1:selected.c1,count=(axis==='row'?selected.r2-selected.r1:selected.c2-selected.c1)+1,limit=axis==='row'?s.rows:s.cols;
   if(remove&&count>=limit){error(Error('すべての行または列は削除できません'));return;}if(!remove&&limit+count>(axis==='row'?500:100)){error(Error('シートの上限を超えます'));return;}
   const change=index=>remove?(index>=at&&index<at+count?null:index>=at+count?index-count:index):index>=at?index+count:index;
   transaction(()=>{const styles=remove?[]:Array.from({length:axis==='row'?s.cols:s.rows},(_,i)=>insertedStyle(s,axis,at,i)),cells={};for(const [a,cell] of Object.entries(s.cells)){let [r,c]=C.coord(a);const ix=change(axis==='row'?r:c);if(ix===null)continue;if(axis==='row')r=ix;else c=ix;const copy=C.clone(cell);if(copy.t==='f')copy.f=C.mapAreas(copy.f,(refs,other)=>{const text=p=>p.map((x,i)=>refs[i].c$+C.colName(x[1])+refs[i].r$+(x[0]+1)).join(':'),pos=refs.map(x=>C.coord(x.col+x.row));if(other!==undefined&&C.sheetName(other).toLowerCase()!==s.name.toLowerCase())return text(pos);const k=axis==='row'?0:1;
       // A deleted end of a range moves to the nearest row (column) left of the range; a range deleted whole is #REF!.
       if(remove&&refs.length===2){const lo=Math.min(pos[0][k],pos[1][k]),hi=Math.max(pos[0][k],pos[1][k]),last=at+count-1;if(lo>=at&&hi<=last)return '#REF!';const nlo=lo<at?lo:lo>last?lo-count:at,nhi=hi<at?hi:hi>last?hi-count:at-1;for(const p of pos)p[k]=p[k]===lo?nlo:nhi;return text(pos);}
       for(const p of pos){const n=change(p[k]);if(n===null)return '#REF!';p[k]=n;}return text(pos);});cells[C.addr(r,c)]=copy;}s.cells=cells;
     const merges=[];for(const m of s.merges){const n={...m},a=axis==='row'?'r1':'c1',b=axis==='row'?'r2':'c2';if(!remove){if(at<=n[a]){n[a]+=count;n[b]+=count;}else if(at<=n[b])n[b]+=count;}else{const surviving=[];for(let i=n[a];i<=n[b];i++){const v=change(i);if(v!==null)surviving.push(v);}if(!surviving.length)continue;n[a]=Math.min(...surviving);n[b]=Math.max(...surviving);}if(n.r1!==n.r2||n.c1!==n.c2)merges.push(n);}s.merges=merges;
     const moved=ref=>{if(ref==='#REF!')return ref;let [rr,cc]=C.coord(ref);const m=change(axis==='row'?rr:cc);if(m===null)return '#REF!';if(axis==='row')rr=m;else cc=m;return C.addr(rr,cc);};
     for(const p of C.drawings(s)){const k=axis==='row'?'r':'c',n=change(p[k]);if(n===null){p[k]=at;p[axis==='row'?'y':'x']=0;}else p[k]=n;}
     C.eachDrawing(s,p=>{if(p.textLink!==undefined)p.textLink=moved(p.textLink);for(const name of Object.keys(p.bind||{}))p.bind[name]=moved(p.bind[name]);});
     const dims=axis==='row'?'rowHeights':'colWidths';while(s[dims].length<limit)s[dims].push(null);s[dims].splice(at,remove?count:0,...(remove?[]:Array(count).fill(at>0?s[dims][at-1]??null:null)));s[axis==='row'?'rows':'cols']+=remove?-count:count;for(const [i,st] of styles.entries())if(st)for(let k=0;k<count;k++){const [r,c]=axis==='row'?[at+k,i]:[i,at+k];if(!C.mergeAt(s,r,c))s.cells[C.addr(r,c)]={t:'s',v:'',s:C.clone(st)};}for(const p of C.drawings(s)){p.r=Math.min(p.r,s.rows-1);p.c=Math.min(p.c,s.cols-1);}if(s.freeze){const k=axis==='row'?'rows':'cols';s.freeze[k]=Math.max(0,Math.min(s[axis==='row'?'rows':'cols'],s.freeze[k]+(at<s.freeze[k]?(remove?-Math.min(count,s.freeze[k]-at):count):0)));const t=axis==='row'?'topRow':'leftCol',v=s.freeze[t];if(v!==undefined){const n=Math.min(s.freeze[k]-1,v+(at<v?(remove?-Math.min(count,v-at):count):0));if(n>0)s.freeze[t]=n;else delete s.freeze[t];}}});focusGrid();
 }
 // 検索 (Ctrl+F): Excel's Find, measured on desktop Excel 2021 (core.js findCells / findNext). As Excel's dialog it stays
 // open while cells are chosen and edited, and 「次を検索」 (Enter) goes on from the active cell to the next cell found, round
 // and round; Shift goes back. 「すべて検索」 lists them all. More than one cell selected: only those are looked in, and the
 // selection stays while the active cell goes through them. Shift+F4 finds the next one again with the dialog closed.
 const finder={results:[],current:-1,replacing:false,look:'formulas'};
 // Replace looks in formulas only, as Excel's 置換 tab does (its 検索対象 offers 数式 alone).
 function findSettings(){return {what:$('find-text').value,book:$('find-within').value==='book'&&book.sheets.length>1,
   opts:{lookIn:finder.replacing?'formulas':$('find-look').value,matchCase:$('find-case').checked,wholeCell:$('find-whole').checked,matchByte:$('find-byte').checked,byColumns:$('find-order').value==='columns'}};}
 // The tab of the dialog: 検索 (Ctrl+F) or 置換 (Ctrl+H), which adds what to put instead and the buttons to replace.
 function findMode(replacing){if(finder.replacing!==replacing){if(replacing)finder.look=$('find-look').value;$('find-look').value=replacing?'formulas':finder.look;}
   finder.replacing=replacing;$('find-look').disabled=replacing;$('find-tab-find').setAttribute('aria-selected',String(!replacing));$('find-tab-replace').setAttribute('aria-selected',String(replacing));
   for(const id of ['replace-row','replace-all','replace-one'])$(id).hidden=!replacing;}
 function find(replacing=false){const d=$('find-dialog');findMode(replacing);if(!d.open)d.show();$('find-text').focus();$('find-text').select();}
 function clearFindResults(){finder.results=[];finder.current=-1;findRows().replaceChildren();$('find-results').hidden=true;}
 // 「置換」: when the active cell is one Find finds, its parts are replaced (one step to undo); then, either way, on to the
 // next cell found, as Excel's button does. A formula that the replacement would break is left as it is, and told.
 function replaceOne(){const f=findSettings();if(f.what===''){findStatus('検索する文字列を入力してください');find(true);return;}
   const s=sheet(),[r,c]=active,test=C.findMatcher(f.what,f.opts);
   if(test&&test(C.findText(book,s,r,c,'formulas'))){const res=C.replaceCell(book,s,r,c,f.what,$('replace-text').value,f.opts);
     if(res?.invalid){findStatus(C.addr(r,c)+' は、置換すると数式として読めない式になるので、置換しませんでした');say(C.addr(r,c)+' は置換しませんでした（数式として読めない式になるため）');return;}
     if(res){if(!transaction(()=>{s.cells[C.addr(r,c)]=res.cell;}))return;clearFindResults();}}
   findNextCell(false);}
 // 「すべて置換」: every cell Find finds in the same place (the selection, the sheet or the book) at once, as one step to
 // undo, and how many cells were replaced. Formulas the replacement would break are left as they are, and named.
 function replaceAll(){const f=findSettings();if(f.what===''){findStatus('検索する文字列を入力してください');find(true);return;}
   const repl=$('replace-text').value,targets=f.book?book.sheets.map(x=>({x,within:null})):[{x:sheet(),within:findWithin()}],broken=[];let count=0;
   const ok=transaction(()=>{for(const {x,within} of targets)for(const [r,c] of C.findCells(book,x,f.what,{...f.opts,within})){
     const res=C.replaceCell(book,x,r,c,f.what,repl,f.opts);if(!res)continue;if(res.invalid){broken.push((f.book?x.name+'!':'')+C.addr(r,c));continue;}x.cells[C.addr(r,c)]=res.cell;count++;}});
   if(!ok)return;clearFindResults();
   const note=broken.length?'（'+broken.join('・')+' は、置換すると数式として読めない式になるので、置換しませんでした）':'';
   const text=count?'すべて完了しました。'+count+' 件を置換しました。'+note:broken.length?note.slice(1,-1):'「'+f.what+'」に一致するセルはありません';
   findStatus(text);say(text);}
 function closeFind(){$('find-dialog').close();focusGrid();}
 function findStatus(text){$('find-status').textContent=text;}
 const sheetById=id=>book.sheets.find(x=>x.id===id);
 // The range looked in on the active sheet: the selection when it is more than one cell (a merged cell is one cell).
 const findWithin=()=>C.same(selected,C.expanded(sheet(),C.rect(active)))?null:{...selected};
 // The found cells of sheet x in the order of the search, each as {id, cell, within}.
 function foundIn(x,f,within=null){return C.findCells(book,x,f.what,{...f.opts,within,cache:renderCache}).map(cell=>({id:x.id,cell,within}));}
 // Where 「次を検索」 goes from the active cell, or null. Through the whole book: on to the next sheets that have one,
 // and round to this sheet again.
 function nextFound(f,backward){const s=sheet(),key={byColumns:f.opts.byColumns,backward};
   if(!f.book){const within=findWithin(),cells=C.findCells(book,s,f.what,{...f.opts,within,cache:renderCache}),cell=C.findNext(cells,active,key);return cell&&{id:s.id,cell,within};}
   const ids=book.sheets.map(x=>x.id),n=ids.length,here=ids.indexOf(s.id),own=foundIn(s,f),after=C.findNext(own.map(x=>x.cell),active,{...key,wrap:false});
   if(after)return {id:s.id,cell:after,within:null};
   for(let k=1;k<n;k++){const list=foundIn(sheetById(ids[((here+(backward?-k:k))%n+n)%n]),f);if(list.length)return backward?list[list.length-1]:list[0];}
   return own.length?(backward?own[own.length-1]:own[0]):null;}
 // Goes to a found cell: to its sheet, then the cell, keeping a selection that was looked in (only the active cell moves).
 function goToFound(found){if(found.id!==book.activeSheet){commit();chosen=[];enterSheet(found.id);render();restoreScroll();}
   if(chosen.length){if(shapeTyping)finishTyping();chosen=[];renderPictures();}
   const [r,c]=found.cell;if(found.within&&C.same(found.within,selected)){commit();active=[r,c];paintSelection();reveal(r,c);}else select([r,c],[r,c],{scroll:true,focus:false});
   finder.current=finder.results.findIndex(x=>x.id===found.id&&x.cell[0]===r&&x.cell[1]===c);paintFindResults();}
 function findNextCell(backward=false){const f=findSettings();
   if(f.what===''){findStatus('検索する文字列を入力してください');find(finder.replacing);return;}
   const found=nextFound(f,backward);
   if(!found){findStatus('「'+f.what+'」に一致するセルはありません');say('「'+f.what+'」に一致するセルはありません');return;}
   goToFound(found);findStatus(finder.results.length?finder.results.length+' 件のセルが見つかりました':'');say('「'+f.what+'」を '+(f.book?sheet().name+'!':'')+C.addr(...found.cell)+' に見つけました');}
 // 「すべて検索」: every cell found, from the one 「次を検索」 would go to on, as the list of Excel's dialog. The first is chosen.
 function findAll(){const f=findSettings();if(f.what===''){findStatus('検索する文字列を入力してください');return;}
   let list=f.book?book.sheets.flatMap(x=>foundIn(x,f)):foundIn(sheet(),f,findWithin());
   const first=nextFound(f,false),at=first?list.findIndex(x=>x.id===first.id&&x.cell[0]===first.cell[0]&&x.cell[1]===first.cell[1]):-1;
   if(at>0)list=list.slice(at).concat(list.slice(0,at));
   finder.results=list;finder.current=-1;$('find-results').hidden=!list.length;
   const body=findRows();body.replaceChildren();
   for(const [i,x] of list.entries()){const s=sheetById(x.id),[r,c]=x.cell,cell=C.get(s,r,c),tr=document.createElement('tr');tr.dataset.index=i;
     const value=C.display(C.calculate(book,s,r,c,new Set(),renderCache),C.style(book,s,cell).numFmt);
     for(const t of [s.name,'$'+C.colName(c)+'$'+(r+1),value,cell.t==='f'?cell.f:'']){const td=document.createElement('td');td.textContent=t;td.title=t;tr.append(td);}body.append(tr);}
   if(!list.length){findStatus('「'+f.what+'」に一致するセルはありません');say('「'+f.what+'」に一致するセルはありません');return;}
   findStatus(list.length+' 件のセルが見つかりました');goToFound(list[0]);}
 const findRows=()=>$('find-results').querySelector('tbody');
 function paintFindResults(){for(const tr of findRows().rows)tr.classList.toggle('current',+tr.dataset.index===finder.current);
   const tr=findRows().rows[finder.current];if(tr)tr.scrollIntoView({block:'nearest'});}
 $('find-next').addEventListener('click',e=>findNextCell(e.shiftKey));
 $('replace-one').addEventListener('click',replaceOne);
 $('replace-all').addEventListener('click',replaceAll);
 $('find-tab-find').addEventListener('click',()=>find(false));
 $('find-tab-replace').addEventListener('click',()=>find(true));
 $('find-all').addEventListener('click',findAll);
 $('find-close').addEventListener('click',closeFind);
 $('find-toggle').addEventListener('click',()=>{const open=$('find-options').hidden;$('find-options').hidden=!open;$('find-toggle').setAttribute('aria-expanded',String(open));$('find-toggle').textContent=open?'オプション <<':'オプション >>';});
 // Changing what or how to find makes a new search: the old list no longer answers it.
 for(const id of ['find-text','find-within','find-order','find-look','find-case','find-whole','find-byte'])$(id).addEventListener(id==='find-text'?'input':'change',()=>{clearFindResults();findStatus('');});
 $('find-dialog').addEventListener('keydown',e=>{
   if(e.isComposing)return;
   if(e.key==='Escape'){e.preventDefault();closeFind();return;}
   if((e.ctrlKey||e.metaKey)&&['f','h'].includes(e.key.toLowerCase())){e.preventDefault();find(e.key.toLowerCase()==='h');return;}
   if(e.key==='Enter'&&!e.target.closest('button')){e.preventDefault();findNextCell(e.shiftKey);}});
 $('find-results').addEventListener('click',e=>{const tr=e.target.closest('tr[data-index]');if(tr)goToFound(finder.results[+tr.dataset.index]);});
 $('find-results').addEventListener('keydown',e=>{const step=e.key==='ArrowDown'?1:e.key==='ArrowUp'?-1:0;if(!step||!finder.results.length)return;e.preventDefault();
   goToFound(finder.results[Math.min(finder.results.length-1,Math.max(0,finder.current+step))]);});
 // The dialog moves by its title, as Excel's does, so that it can be put away from the cells being looked at.
 $('find-title').addEventListener('pointerdown',e=>{if(e.button!==0)return;const d=$('find-dialog'),box=d.getBoundingClientRect(),dx=e.clientX-box.left,dy=e.clientY-box.top;e.preventDefault();
   const move=ev=>{d.style.left=Math.max(0,Math.min(innerWidth-40,ev.clientX-dx))+'px';d.style.top=Math.max(0,Math.min(innerHeight-30,ev.clientY-dy))+'px';d.style.right='auto';};
   const up=()=>{removeEventListener('pointermove',move);removeEventListener('pointerup',up);};addEventListener('pointermove',move);addEventListener('pointerup',up);});
 // Σ (AutoSum, Alt+=) as Excel's. One cell selected: the numbers above the active cell (past the empty cells right above
 // it), else those on its left, go into =SUM() in the cell being entered, the range pointed at (the arrow keys move it,
 // Enter enters it); with nothing to sum, =SUM() waits with the insertion point inside. A range selected: the totals are
 // written at once under each column that holds numbers, in the selection's empty last row or else the row below it
 // (right of a selected row), and an empty last column of the selection gets the totals of the rows.
 function sum(){if(commit()===false)return;const s=sheet(),q={...selected},num=(r,c)=>r>=0&&c>=0&&typeof valueAt(r,c)==='number',empty=(r,c)=>C.raw(C.get(s,r,c))==='';
   if(C.same(q,C.expanded(s,C.rect(active)))){const [r,c]=active,scan=(dr,dc)=>{let rr=r+dr,cc=c+dc;while(rr>=0&&cc>=0&&empty(rr,cc)){rr+=dr;cc+=dc;}if(!num(rr,cc))return null;while(num(rr+dr,cc+dc)){rr+=dr;cc+=dc;}return [[rr,cc],[r+dr,c+dc]];},found=scan(-1,0)||scan(0,-1);
     if(!found){begin('=SUM()',false,'enter',5);return;}begin('=SUM(',false,'enter');pointAt(editor,...found);editor.setRangeText(')',point.end,point.end,'preserve');$('formula').value=editor.value;fitEditor();return;}
   const rows=q.r2-q.r1+1,cols=q.c2-q.c1+1,lastRow=rows>1&&Array.from({length:cols},(_,i)=>empty(q.r2,q.c1+i)).every(Boolean),lastCol=cols>1&&Array.from({length:rows},(_,i)=>empty(q.r1+i,q.c2)).every(Boolean);
   const d={r1:q.r1,c1:q.c1,r2:lastRow?q.r2-1:q.r2,c2:lastCol?q.c2-1:q.c2},sums=[];
   if(lastRow||lastCol){if(lastRow)for(let c=d.c1;c<=d.c2;c++)sums.push([q.r2,c,{...d,c1:c,c2:c}]);if(lastCol)for(let r=d.r1;r<=d.r2;r++)sums.push([r,q.c2,{...d,r1:r,r2:r}]);if(lastRow&&lastCol)sums.push([q.r2,q.c2,{...d,c1:q.c2,c2:q.c2}]);}
   else if(rows===1)sums.push([q.r1,q.c2+1,d]);else for(let c=d.c1;c<=d.c2;c++)sums.push([q.r2+1,c,{...d,c1:c,c2:c}]);
   const totals=sums.filter(([r,c,a])=>r===q.r2&&c===q.c2&&lastRow&&lastCol||(()=>{let any=false;C.each(a,(rr,cc)=>{if(num(rr,cc))any=true;});return any;})());
   if(!totals.length){say('合計する数値がありません');focusGrid();return;}
   transaction(()=>{for(const [r,c,a] of totals){room(s,C.rect([r,c]));s.cells[C.addr(r,c)]={t:'f',f:'=SUM('+(C.same(a,C.rect([a.r1,a.c1]))?C.addr(a.r1,a.c1):C.addr(a.r1,a.c1)+':'+C.addr(a.r2,a.c2))+')',...(C.get(s,r,c).s?{s:C.clone(C.get(s,r,c).s)}:{})};}});focusGrid();}
 const actions={undo:()=>undo(),redo:()=>undo(true),copy,cut,'copy-markdown':copyMarkdown,paste:pasteButton,clear,merge,sum,find:()=>find(false),replace:()=>find(true),'insert-row':()=>structural('row',false),'delete-row':()=>structural('row',true),'insert-col':()=>structural('col',false),'delete-col':()=>structural('col',true),'autofit-col':()=>autofit('col'),'autofit-row':()=>autofit('row'),freeze:()=>freezePanes(),unfreeze:()=>{const z=freezeOf(sheet()),k=zoomFactor();if(transaction(()=>{sheet().freeze={rows:0,cols:0};})){if(z.rows)viewport.scrollTop=z.offY*k;if(z.cols)viewport.scrollLeft=z.offX*k;}},gridlines:()=>transaction(()=>{sheet().gridlines=sheet().gridlines===false;}),link:()=>linkCells()};
 Object.assign(actions,{'clear-menu':()=>popupBelow(document.querySelector('#ribbon-home [data-action="clear-menu"]'),[{label:'すべてクリア',run:()=>clearKind('all')},{label:'書式のクリア',run:()=>clearKind('formats')},{label:'数式と値のクリア',key:'Delete',run:()=>clear()}]),
   'insert-cells':()=>insertOrDelete(false),'delete-cells':()=>insertOrDelete(true),
   'row-height':async()=>{const t=targetNow(),v=await message('行の高さ','行の高さ（ピクセル、16〜546）:',{input:String(C.height(sheet(),t.selected.r1))});if(v!==null)setSizes('rowHeights',v.trim()===''?NaN:+v,t);},
   'col-width':async()=>{const t=targetNow(),v=await message('列の幅','列の幅（ピクセル、24〜2044）:',{input:String(C.width(sheet(),t.selected.c1))});if(v!==null)setSizes('colWidths',v.trim()===''?NaN:+v,t);}});
 document.querySelectorAll('[data-action]').forEach(b=>b.addEventListener('click',()=>{$('context-menu').hidden=true;if(chosen.length&&b.matches(CELL_ONLY)){say('図形や画像を選んでいる間は、セルの操作はできません');return;}Promise.resolve(actions[b.dataset.action]()).catch(error);}));
 document.querySelectorAll('[data-style]').forEach(b=>b.addEventListener('click',()=>{const k=b.dataset.style,p=chosen.length?chosenShapes()[0]:null;format({[k]:!(p?S.look(p):stAt(...active))[k]});}));
 // Like Excel, the alignment 標準 or 中央揃え takes the indent away; 左揃え and 右揃え keep it.
 const patchOf=(k,v)=>k==='align'&&(v==='general'||v==='center')?{align:v,indent:0}:{[k]:v};
 for(const [id,k,convert] of [['font','font',String],['align','align',String],['valign','valign',String],['number-format','numFmt',String]])$(id).addEventListener('change',e=>format(patchOf(k,convert(e.target.value)),targetOf(e.target)));
 // フォントサイズ: Excel takes 1 to 409 pt in steps of 0.5; another value is refused with what is taken.
 function applySize(el){const t=targetOf(el),v=Math.round(+el.value*2)/2;if(el.value===''||!(v>=1&&v<=409)){forceShow=true;try{if(chosen.length)paintPicked();else paintSelection();}finally{forceShow=false;}error(Error('フォントサイズは 1〜409 の数で指定してください。'));return;}el.value=String(v);el._applied=el.value;format({size:v},t,{focus:false});}
 $('font-size').addEventListener('change',e=>applySize(e.target));
 // FMT-46: the 罫線 list draws at once when chosen, so the arrow keys on the closed list open it (as Alt+↓ does) rather
 // than going through its items and drawing each (the first ↓ drew 格子 and gave the keys back to the sheet).
 $('border').addEventListener('keydown',e=>{if(['ArrowDown','ArrowUp','PageDown','PageUp','Home','End'].includes(e.key)&&!e.altKey){e.preventDefault();try{e.target.showPicker();}catch(_){}}});
 $('border').addEventListener('change',e=>{const mode=e.target.value;if(!mode)return;if(chosen.length){e.target.value='';say('罫線は図形には使えません');focusGrid();return;}const border=$('border-line').value+' '+($('border-color').dataset.color||'#808080');transaction(()=>setBorders(sheet(),selected,mode,border));e.target.value='';focusGrid();});
 // The 列幅 and 行高 boxes (and the 列の幅 / 行の高さ dialogs) take Excel's largest sizes and the page's smallest; another
 // value is refused with what the box takes, not with the wording of the book's own check.
 const SIZE_TEXT={colWidths:['colWidth','列の幅'],rowHeights:['rowHeight','行の高さ']};
 function setSizes(key,v,t=targetNow()){if(t.sheet!==book.activeSheet)return false;const [kind,name]=SIZE_TEXT[key],[lo,hi]=C.SIZE_LIMITS[kind];
   if(!(Number.isFinite(v)&&v>=lo&&v<=hi)){forceShow=true;try{paintSelection();}finally{forceShow=false;}error(Error(name+'は '+lo+'〜'+hi+' ピクセルの数で指定してください。'));return false;}
   const [a,b]=key==='colWidths'?[t.selected.c1,t.selected.c2]:[t.selected.r1,t.selected.r2];return transaction(()=>{for(let i=a;i<=b;i++)setSize(sheet(),key,i,v);});}
 $('column-width').addEventListener('change',e=>{if(e.target.value!=='')setSizes('colWidths',+e.target.value,targetOf(e.target));});$('row-height').addEventListener('change',e=>{if(e.target.value!=='')setSizes('rowHeights',+e.target.value,targetOf(e.target));});
 // As in Excel, a range chosen in the name box shows its active cell (the top left), and the whole range when it fits:
 // its bottom right is brought into view, then its first cell in the scrolled part (frozen rows and columns are always
 // in view), then the active cell.
 $('name-box').addEventListener('keydown',e=>{if(e.isComposing)return;if(e.key==='Escape'){e.preventDefault();if(chosen.length)paintPicked();else paintSelection();focusGrid();return;}if(e.key==='Enter'){e.preventDefault();let v=e.target.value.trim();
     // Sheet2!B2 or '集計 表'!A1:B3 goes to that sheet, as Excel's name box does.
     const other=/^(?:'((?:[^']|'')+)'|([^'!]+))!(.*)$/.exec(v);if(other){const name=(other[1]?.replace(/''/g,"'")??other[2]).trim().toLowerCase(),hit=book.sheets.find(x=>x.name.toLowerCase()===name);if(!hit){paintSelection();error(Error('シートがありません: '+v));return;}showSheet(hit.id);if(book.activeSheet!==hit.id)return;v=other[3].trim();}
     const s0=sheet();
     // B:B and 3:3 (and B:D, 2:5) select whole columns and rows.
     const cols=/^\$?([A-Za-z]{1,3})\s*:\s*\$?([A-Za-z]{1,3})$/.exec(v),rows=/^\$?(\d+)\s*:\s*\$?(\d+)$/.exec(v);if(cols||rows){try{const s=sheet();let q;if(cols){const a=C.coord(cols[1]+'1')[1],b=C.coord(cols[2]+'1')[1];q={r1:0,r2:s.rows-1,c1:Math.min(a,b),c2:Math.max(a,b)};}else{const a=+rows[1]-1,b=+rows[2]-1;if(a<0||b<0)throw Error('セル番地が不正です: '+v);q={r1:Math.min(a,b),r2:Math.max(a,b),c1:0,c2:s.cols-1};}if(q.r2>=s.rows||q.c2>=s.cols)throw Error('シート範囲外です');select([q.r1,q.c1],[q.r2,q.c2],{scroll:true});}catch(err){paintSelection();error(err);}return;}
   if(v){const hit=[...C.drawingNames(s0)].find(([,nm])=>nm.toLowerCase()===v.toLowerCase());if(hit){choose([hit[0]]);return;}
     let ref=null;try{ref=C.range(v);}catch(_){}if(!ref&&chosen.length===1){const id=chosen[0];if(v.length>255){error(Error('名前は255文字までです'));return;}transaction(()=>{C.findDrawing(sheet(),id).item.name=v;});focusGrid();say('名前を「'+v+'」にしました');return;}}
   try{const q=C.range(v),s=sheet();if(q.r2>=s.rows||q.c2>=s.cols)throw Error('シート範囲外です');select([q.r1,q.c1],[q.r2,q.c2],{scroll:true});reveal(Math.min(q.r2,Math.max(q.r1,s.freeze?.rows||0)),Math.min(q.c2,Math.max(q.c1,s.freeze?.cols||0)));reveal(...active);}catch(err){if(chosen.length)paintPicked();else paintSelection();error(err);}}});
 // A click in the formula bar while typing in the cell goes on with the same entry there (Esc still restores the cell).
 $('formula').addEventListener('focus',()=>{if(shapeTyping)commit();if(!chosen.length)endMarquee();if(editing){formulaEditing=true;editMode='edit';say('編集');return;}formulaEditing=chosen.length?'shape':true;editMode='edit';});
 $('formula').addEventListener('input',()=>{point=null;hidePoint();if(editing&&formulaEditing===true){editor.value=$('formula').value;fitEditor();}});
 $('formula').addEventListener('keydown',e=>{if(e.isComposing)return;const shape=formulaEditing==='shape',cmd=e.ctrlKey||e.metaKey;if(e.key==='Enter'&&e.altKey){e.preventDefault();e.target.setRangeText('\n',e.target.selectionStart,e.target.selectionEnd,'end');lineBreakTyped=true;if(editing){editor.value=e.target.value;fitEditor();}return;}
   if(e.key==='Enter'&&cmd&&!shape){e.preventDefault();fillEntry();return;}if((e.key==='Enter'||e.key==='Tab')&&!shape){e.preventDefault();advance(e.key,e.shiftKey);return;}if(e.key==='Enter'){e.preventDefault();commit();return;}if(e.key==='Escape'){e.preventDefault();commit(true);focusGrid();return;}
   if(e.key==='F4'&&!shape&&!cmd&&!e.altKey&&!e.shiftKey){e.preventDefault();cycleRef(e.target);return;}if(cmd&&!shape&&!e.altKey&&(e.key===';'||e.key===':')){e.preventDefault();e.target.setRangeText(nowText(e.key===':'),e.target.selectionStart,e.target.selectionEnd,'end');if(editing){editor.value=e.target.value;fitEditor();}}});
 $('cancel-edit').addEventListener('pointerdown',e=>e.preventDefault());$('commit-edit').addEventListener('pointerdown',e=>e.preventDefault());$('cancel-edit').onclick=()=>{commit(true);focusGrid();};$('commit-edit').onclick=()=>{commit();focusGrid();};
 $('book-title').addEventListener('change',e=>transaction(()=>{book.title=e.target.value||'Book';}));
 function showTab(name){document.querySelectorAll('[data-tab]').forEach(x=>x.classList.toggle('selected',x.dataset.tab===name));for(const id of ['home','insert','cells','help','shape'])$('ribbon-'+id).hidden=id!==name;}
 document.querySelectorAll('[data-tab]').forEach(b=>b.onclick=()=>{showTab(b.dataset.tab);if(formulaEditing)$('formula').focus({preventScroll:true});else if(editing)editor.focus({preventScroll:true});else if(shapeTyping)shapeEditor.focus({preventScroll:true});else focusGrid();});
 // シートのタブ, as Excel's: a click shows the sheet with the view it had, a double-click renames it, the right-click menu
 // inserts, deletes, renames, moves or copies it, and dragging a tab moves the sheet (Ctrl held at the drop copies it)
 // with a black triangle where it goes. Each of those changes is one undo step; showing a sheet is none.
 // Ctrl(+Alt)+PageDown / PageUp step through the sheets (keydown).
 function showSheet(id){if(!book.sheets.some(x=>x.id===id))return;if(id!==book.activeSheet){if(commit()===false)return;chosen=[];enterSheet(id);render();restoreScroll();if(!marquee)say('準備完了');}focusGrid();}
 function stepSheet(dir){const i=book.sheets.findIndex(x=>x.id===book.activeSheet),next=book.sheets[i+dir];if(next)showSheet(next.id);}
 // The tabs are built again only when a name, the order or the sheet in view has changed. The tab of a sheet coming into
 // view is scrolled into the strip; editing leaves the strip as it was scrolled. ‹ › scroll the tabs by one (with Ctrl, to
 // the first or the last), as Excel's buttons left of the tabs, and are off when there is nothing more that way; ☰ lists
 // every sheet to choose one (Excel for the web's list of all sheets). The strip has no scroll bar over the tabs.
 let tabsKey='',tabsShown='',tabDrag=null;
 function drawTabs(){const bar=$('sheet-tabs'),key=JSON.stringify([book.activeSheet,book.sheets.map(x=>[x.id,x.name])]);let changed=false;
   if(key!==tabsKey){tabsKey=key;changed=true;bar.replaceChildren(...book.sheets.map(sh=>{const b=document.createElement('button');b.type='button';b.textContent=sh.name;b.dataset.sheet=sh.id;b.setAttribute('role','tab');b.setAttribute('aria-selected',String(sh.id===book.activeSheet));b.classList.toggle('active',sh.id===book.activeSheet);return b;}));}
   if(tabsShown!==book.activeSheet){tabsShown=book.activeSheet;changed=true;const b=bar.querySelector('[data-sheet="'+CSS.escape(book.activeSheet)+'"]');if(b){const r=b.getBoundingClientRect(),q=bar.getBoundingClientRect();if(r.left<q.left)bar.scrollLeft-=q.left-r.left;else if(r.right>q.right)bar.scrollLeft+=r.right-q.right;}}
   controls('[data-action="delete-sheet"]').forEach(b=>b.disabled=book.sheets.length<2);if(changed)tabNav();}
 function tabNav(){const bar=$('sheet-tabs');$('sheet-prev').disabled=bar.scrollLeft<=0;$('sheet-next').disabled=bar.scrollLeft+bar.clientWidth>=bar.scrollWidth-1;}
 function scrollTabs(dir,end){const bar=$('sheet-tabs'),q=bar.getBoundingClientRect(),tabs=[...bar.children];if(end)bar.scrollLeft=dir<0?0:bar.scrollWidth;
   else{const to=dir<0?tabs.filter(b=>b.getBoundingClientRect().left<q.left-0.5).at(-1):tabs.find(b=>b.getBoundingClientRect().left>q.left+0.5);if(to)bar.scrollLeft+=to.getBoundingClientRect().left-q.left;}tabNav();}
 $('sheet-prev').onclick=e=>{scrollTabs(-1,e.ctrlKey);focusGrid();};$('sheet-next').onclick=e=>{scrollTabs(1,e.ctrlKey);focusGrid();};$('sheet-tabs').addEventListener('scroll',tabNav);window.addEventListener('resize',tabNav);new ResizeObserver(()=>tabNav()).observe($('sheet-tabs'));
 $('sheet-list').onclick=e=>{const r=e.currentTarget.getBoundingClientRect();openPopup(r.left,r.top,book.sheets.map(x=>({label:x.name,checked:x.id===book.activeSheet,run:()=>showSheet(x.id)})));const m=$('popup-menu');m.style.top=Math.max(4,r.top-m.offsetHeight-2)+'px';};
 // Excel's messages for a sheet name it refuses (desktop Excel 16, measured). Excel gives the first one for a name that
 // begins or ends with ' as well, so that rule is added to its list. 履歴 is the name Japanese Excel keeps for itself.
 const SHEET_NAME_INVALID='入力されたシートまたはグラフの名前が正しくありません。次の点を確認して修正してください。\n\n• 入力文字が 31 文字以内であること\n• 次の使用できない文字が含まれていないこと: コロン (:)、円記号 (\\)、スラッシュ (/)、疑問符 (?)、アスタリスク (*)、左角かっこ ([)、右角かっこ (])\n• 名前が空白でないこと\n• 名前の先頭と末尾がアポストロフィ (\') でないこと';
 const SHEET_LIMIT='このページのシートは30枚までです。シートを追加するには、使わないシートを削除してください。';
 function sheetNameProblem(name,id){if(C.sheetNameInvalid(name))return SHEET_NAME_INVALID;if(name==='履歴')return '「履歴」 は予約語のため、シート名に使用できません。';
   if(book.sheets.some(x=>x.id!==id&&C.sheetKey(x.name)===C.sheetKey(name)))return 'この名前は既に使用されています。別の名前を入力してください。';return '';}
 // A name refused is told, and the box opens again with it to be mended, as Excel keeps the tab's name being edited.
 // Formulas that name the sheet are rewritten to the new name, as Excel does.
 async function renameSheet(id,text){const s=book.sheets.find(x=>x.id===id);if(!s||commit()===false)return;const name=await message('シート名の変更','31文字以内の名前を入力してください。',{input:text??s.name});if(name===null||name===s.name)return;
   const problem=sheetNameProblem(name,id);if(problem){await message('シート名の変更',problem);return renameSheet(id,name);}
   transaction(()=>{const own=book.sheets.find(x=>x.id===id);for(const sh of book.sheets)for(const cell of Object.values(sh.cells))if(cell.t==='f')cell.f=C.renameSheetRefs(cell.f,own.name,name);own.name=name;});}
 // A new sheet is named Sheet and a number as in Excel: the smallest one not in use when the book opens, then the next
 // ones (a number is not given twice, also after its sheet is deleted: measured). It opens at A1, 100%. ＋ puts it right
 // of the sheet in view (Excel 365's 新しいシート), 挿入 in a tab's menu before (left of) that tab's sheet (Excel's 挿入).
 let sheetNumber=1;
 function insertSheet(at){if(commit()===false)return;if(book.sheets.length>=30){void message('シートの挿入',SHEET_LIMIT);return;}while(book.sheets.some(x=>C.sheetKey(x.name)===C.sheetKey('Sheet'+sheetNumber)))sheetNumber++;
   const id=uid('sheet-'),name='Sheet'+sheetNumber;if(transaction(()=>{book.sheets.splice(at,0,{id,name,rows:100,cols:26,cells:{},merges:[],rowHeights:[],colWidths:[]});enterSheet(id);})){sheetNumber++;restoreScroll();}focusGrid();}
 // Excel asks before deleting a sheet that holds anything (a value or a format, a merged cell, a picture or a shape),
 // and then shows the sheet to its right (to its left for the last one). A book keeps one sheet at least.
 async function deleteSheet(id){if(commit()===false)return;const s=book.sheets.find(x=>x.id===id);if(!s||book.sheets.length<2)return;
   if((Object.keys(s.cells).length||s.merges.length||C.drawings(s).length)&&await message('シートの削除','このシートは完全に削除されます。続けますか?')===null)return;
   if(transaction(()=>{syncView(true);const i=book.sheets.findIndex(x=>x.id===id);book.sheets.splice(i,1);if(book.activeSheet===id)enterSheet(book.sheets[Math.min(i,book.sheets.length-1)].id);}))restoreScroll();focusGrid();}
 // Moves sheet id before the sheet at `before` (the number of sheets: to the end), or puts a copy there, which Excel
 // names "名前 (2)" (the next number not in use, the name cut to keep 31 characters) and shows with the sheet's view.
 function copyName(name){const base=name.replace(/ \(\d+\)$/,'');for(let n=2;;n++){const tail=' ('+n+')',t=base.slice(0,31-tail.length)+tail;if(!book.sheets.some(x=>C.sheetKey(x.name)===C.sheetKey(t)))return t;}}
 function moveSheet(id,before,copy){if(commit()===false)return;const i=book.sheets.findIndex(x=>x.id===id);if(i<0)return;if(!copy&&(before===i||before===i+1)){showSheet(id);return;}
   if(copy&&book.sheets.length>=30){void message('シートのコピー',SHEET_LIMIT);return;}const cid=uid('sheet-');
   // The copy is shown once made, so that it stays as the sheet was (a transaction routes again the connectors of the
   // sheet in view that are new to it).
   if(transaction(()=>{syncView(true);const s=book.sheets[i];if(copy){book.sheets.splice(before,0,{...C.clone(s),id:cid,name:copyName(s.name)});views.set(cid,C.clone(views.get(id)||{}));}
     else{book.sheets.splice(i,1);book.sheets.splice(before>i?before-1:before,0,s);if(book.activeSheet!==id)enterSheet(id);}})){if(copy)showSheet(cid);else restoreScroll();}focusGrid();}
 // 移動またはコピー: Excel's dialog, with the sheets to put it before, (末尾へ移動) and コピーを作成する.
 async function moveDialog(id){const d=$('move-dialog'),list=$('move-before');list.replaceChildren(...book.sheets.map((x,i)=>new Option(x.name,String(i))),new Option('(末尾へ移動)',String(book.sheets.length)));
   list.value=String(book.sheets.findIndex(x=>x.id===id));$('move-copy').checked=false;d.returnValue='';d.showModal();list.focus();
   if(await closed(d).then(()=>d.returnValue==='ok'))moveSheet(id,+list.value,$('move-copy').checked);}
 // A tab right-clicked shows its sheet first, as in Excel, so that the menu acts on it. The menu opens above the pointer.
 $('sheet-tabs').addEventListener('contextmenu',e=>{const b=e.target.closest('[data-sheet]');if(!b)return;e.preventDefault();const id=b.dataset.sheet;showSheet(id);if(book.activeSheet!==id)return;const i=book.sheets.findIndex(x=>x.id===id);
   openPopup(e.clientX,e.clientY,[{label:'挿入',run:()=>insertSheet(i)},{label:'削除',disabled:book.sheets.length<2,run:()=>deleteSheet(id)},{label:'名前の変更',run:()=>renameSheet(id)},{label:'移動またはコピー...',run:()=>moveDialog(id)}]);const m=$('popup-menu');m.style.top=Math.max(4,e.clientY-m.offsetHeight)+'px';});
 $('sheet-tabs').addEventListener('click',e=>{const b=e.target.closest('[data-sheet]');if(b&&!(tabDrag?.dropped>Date.now()-400))showSheet(b.dataset.sheet);});
 $('sheet-tabs').addEventListener('dblclick',e=>{const b=e.target.closest('[data-sheet]');if(b)void renameSheet(b.dataset.sheet);});
 $('add-sheet').onclick=()=>insertSheet(book.sheets.findIndex(x=>x.id===book.activeSheet)+1);
 // The ribbon's シートの挿入 and シートの削除 are Excel's (ホーム → 挿入 / 削除): before the sheet in view, and that sheet.
 Object.assign(actions,{'insert-sheet':()=>insertSheet(book.sheets.findIndex(x=>x.id===book.activeSheet)),'delete-sheet':()=>deleteSheet(book.activeSheet)});
 // Dragging a tab: the triangle shows the gap between the tabs where the sheet goes, the tab dragged becomes the sheet in
 // view, and Esc (or letting go where it was) leaves the order as it is.
 function tabGap(x){const tabs=[...$('sheet-tabs').children],i=tabs.findIndex(b=>{const r=b.getBoundingClientRect();return x<r.left+r.width/2;});return i<0?tabs.length:i;}
 function endTabDrag(){$('tab-marker').hidden=true;document.body.classList.remove('moving-sheet','copying-sheet');}
 $('sheet-tabs').addEventListener('pointerdown',e=>{const b=e.target.closest('[data-sheet]');if(b&&e.button===0)tabDrag={id:b.dataset.sheet,x:e.clientX,moved:false};});
 window.addEventListener('pointermove',e=>{const d=tabDrag;if(!d||d.dropped||!d.moved&&Math.abs(e.clientX-d.x)<6)return;d.moved=true;const tabs=[...$('sheet-tabs').children],at=tabGap(e.clientX),bar=$('sheet-tabs').getBoundingClientRect(),
   edge=at<tabs.length?tabs[at].getBoundingClientRect().left:tabs[tabs.length-1].getBoundingClientRect().right,mark=$('tab-marker');mark.hidden=false;mark.style.left=Math.max(bar.left,Math.min(bar.right,edge))-5+'px';mark.style.top=bar.top-1+'px';
   document.body.classList.add('moving-sheet');document.body.classList.toggle('copying-sheet',e.ctrlKey);});
 window.addEventListener('pointerup',e=>{const d=tabDrag;if(!d||d.dropped)return;endTabDrag();if(!d.moved){tabDrag=null;return;}d.dropped=Date.now();moveSheet(d.id,tabGap(e.clientX),e.ctrlKey);});
 window.addEventListener('pointercancel',()=>{if(tabDrag&&!tabDrag.dropped){tabDrag=null;endTabDrag();}});
 window.addEventListener('keydown',e=>{if(e.key==='Escape'&&tabDrag?.moved&&!tabDrag.dropped){e.preventDefault();e.stopPropagation();tabDrag=null;endTabDrag();}},true);
 // The scroll offsets are screen pixels and the sheet grows and shrinks with the zoom, so they are scaled with it, which
 // keeps the cells at the top left (below 100% the view starts a few rows higher: a row's 1px border stays 1px). Like
 // Excel, which keeps the selection in view when zooming, an active cell that was seen (on screen, and not under the
 // headers or the frozen rows and columns) is then kept in view.
 function onScreen(r,c){const a=cellElement(r,c)?.getBoundingClientRect();if(!a)return false;const b=viewport.getBoundingClientRect(),top=b.top+viewport.clientTop,left=b.left+viewport.clientLeft,clear=clearOf(r,c);return a.bottom>(clear.top??top)&&a.top<top+viewport.clientHeight&&a.right>(clear.left??left)&&a.left<left+viewport.clientWidth;}
 // The zoom is the sheet's own (Excel keeps one per sheet: measured) and no edit. ＋ and － go to the next 10% (75% →
 // 80% / 70%) as Excel's; the slider takes any whole percent and, once let go, leaves the keys to the cells (Excel's
 // slider never keeps them); Ctrl+wheel zooms the sheet, 15% a notch as Excel, not the whole page.
 function zoom(v){commit();const z0=book.view.zoom,z1=Math.round(Math.max(50,Math.min(200,v))),top=viewport.scrollTop,left=viewport.scrollLeft,seen=onScreen(...active);if(z1!==z0){book.view={zoom:z1};render();viewport.scrollTop=top*z1/z0;viewport.scrollLeft=left*z1/z0;if(seen)reveal(...active);}focusGrid();}
 $('zoom').oninput=e=>zoom(+e.target.value);$('zoom').addEventListener('change',()=>focusGrid());$('zoom').addEventListener('pointerup',()=>setTimeout(focusGrid));
 $('zoom-out').onclick=()=>zoom(Math.ceil(book.view.zoom/10)*10-10);$('zoom-in').onclick=()=>zoom(Math.floor(book.view.zoom/10)*10+10);
 let wheelZoom=0;viewport.addEventListener('wheel',e=>{if(!e.ctrlKey&&!e.metaKey)return;e.preventDefault();wheelZoom-=e.deltaY*(e.deltaMode===1?33:e.deltaMode===2?100:1);const steps=Math.trunc(wheelZoom/100);if(steps){wheelZoom-=steps*100;zoom(book.view.zoom+steps*15);}},{passive:false});
 function clampScroll(){const z=freezeOf(sheet()),k=zoomFactor();if(z.rows&&viewport.scrollTop<z.offY*k-0.5)viewport.scrollTop=z.offY*k;if(z.cols&&viewport.scrollLeft<z.offX*k-0.5)viewport.scrollLeft=z.offX*k;}
 viewport.addEventListener('scroll',()=>{clampScroll();positionRect($('selection'),selected);if(editing)fitEditor();else positionRect(editor,C.expanded(sheet(),C.rect(active)));paintMarquee();stickPictures();});window.addEventListener('resize',()=>paintSelection());
 // As in Excel, right-clicking a cell or a header selects it unless it is already selected (a header: its whole column or
 // row), so that the menu acts on what was right-clicked.
 grid.addEventListener('contextmenu',e=>{e.preventDefault();const td=e.target.closest('td'),ch=e.target.closest('th[data-col]'),rh=e.target.closest('th[data-row]'),s=sheet(),q=selected;if(td&&!C.within(+td.dataset.r,+td.dataset.c,q))select([+td.dataset.r,+td.dataset.c]);else if(ch&&!(q.r1===0&&q.r2===s.rows-1&&q.c1<=+ch.dataset.col&&+ch.dataset.col<=q.c2))select([0,+ch.dataset.col],[s.rows-1,+ch.dataset.col]);else if(rh&&!(q.c1===0&&q.c2===s.cols-1&&q.r1<=+rh.dataset.row&&+rh.dataset.row<=q.r2))select([+rh.dataset.row,0],[+rh.dataset.row,s.cols-1]);openContextMenu(td?'cell':ch?'col':rh?'row':'cell',e.clientX,e.clientY);});document.addEventListener('pointerdown',e=>{if(!e.target.closest('#context-menu'))$('context-menu').hidden=true;});
 // The right-click menus of Excel: a cell's (切り取り … 挿入... 削除... 数式と値のクリア リンク), a row header's (… 挿入 削除
 // 数式と値のクリア 行の高さ...) and a column header's (… 列の幅...); 挿入 on a header inserts rows (columns) only. It opens
 // with Shift+F10 and the menu key too, for the selection; ↑ ↓ move in it, Enter chooses, Esc closes.
 function openContextMenu(kind,x,y){const menu=$('context-menu');for(const b of menu.querySelectorAll('[data-menu]'))b.hidden=!b.dataset.menu.split(' ').includes(kind);menu.hidden=false;
   menu.style.left=Math.max(4,Math.min(x,innerWidth-menu.offsetWidth-4))+'px';menu.style.top=Math.max(4,Math.min(y,innerHeight-menu.offsetHeight-4))+'px';menu.querySelector('button:not([hidden])')?.focus({preventScroll:true});}
 function openSelectionMenu(){const s=sheet(),q=selected,kind=q.c1===0&&q.c2===s.cols-1?'row':q.r1===0&&q.r2===s.rows-1?'col':'cell',box=cellElement(...active)?.getBoundingClientRect();openContextMenu(kind,box?box.left+box.width/2:100,box?box.top+box.height/2:100);}
 $('context-menu').addEventListener('keydown',e=>{const items=[...$('context-menu').querySelectorAll('button:not([hidden])')],i=items.indexOf(document.activeElement);
   if(e.key==='ArrowDown'||e.key==='ArrowUp'){e.preventDefault();items[(i+(e.key==='ArrowDown'?1:-1)+items.length)%items.length]?.focus();}else if(e.key==='Home'||e.key==='End'){e.preventDefault();items[e.key==='Home'?0:items.length-1]?.focus();}
   else if(e.key==='Escape'||e.key==='Tab'){e.preventDefault();$('context-menu').hidden=true;focusGrid();}});
 // The menu key on the cell (its editor holds the focus) opens the sheet's menu, not the browser's.
 editor.addEventListener('contextmenu',e=>{if(editing)return;e.preventDefault();openSelectionMenu();});
 // 図・図形・グループ: pictures, Excel's shapes (shapes.js) and groups float over the cells like Excel's (core.js
 // drawingLayout). An object at the top is anchored to a cell with an offset, so it moves with inserted rows and resized
 // columns; one anchored in frozen rows or columns stays with them, others pass under the frozen cells (3 < 4). Each
 // picture and shape is an element of its own, placed, turned and flipped as it is seen (with its groups); a chosen
 // group is drawn as its frame. As in Excel, a click chooses the object at the top (a group as a whole), a second click
 // the object in the chosen group; Shift or Ctrl adds to or takes from the objects chosen; dragging moves them all
 // (Ctrl+drag copies), a handle sizes, turns or adjusts them; a connector's ends attach to the connection sites of
 // shapes and pictures, and it is routed again when what it connects moves.
 // While objects are chosen, the keys go to #shape-editor, which lies over a chosen shape's text: typing (also with an
 // IME) starts in it at once, and it then shows the text being typed.
 const PICTURE_TYPE=/^image\/(png|jpeg|gif|webp|svg\+xml)$/;
 // An image goes in as a picture only when no cells come with it: Excel and web tables also put an image of the range on the clipboard.
 const isPictureOnly=(html,text)=>!text.trim()&&!/<table[\s>]/i.test(html);
 const uid=prefix=>prefix+Date.now().toString(36)+Math.random().toString(36).slice(2,8);
 const S=C.SHAPES,shapeEditor=$('shape-editor'),ORIGIN=42,HEAD=24;
 let chosen=[],drawingItem=null,shapeDrag=null,shapeTyping=false,typingFrom='',typingUndone=false,shapeClip=null,galleryMode='insert',shapeComposing=false,blockedComposition=false,lastPress={t:0,x:0,y:0},snapGrid=false,snapShapes=false,objectSelect=false;
 const regroups=new Map(); // an object of a group taken apart → {id, ids}, for 再グループ化
 const zoomFactor=()=>(book.view?.zoom??100)/100;
 const lay=()=>C.drawingLayout(sheet());
 const kindOf=p=>C.drawingKind(p);
 const parentMatrix=(L,f)=>f.parent?L.get(f.parent.id).m:S.mat.id;
 function surfacePoint(e){const sr=$('sheet-surface').getBoundingClientRect(),z=zoomFactor();return {x:(e.clientX-sr.left)/z,y:(e.clientY-sr.top)/z};}
 /** The point of the sheet under the pointer (px from the top left of A1), for objects outside frozen panes. */
 function sheetPoint(e){const p=surfacePoint(e);return {x:p.x-ORIGIN,y:p.y-HEAD};}
 /** The point of the sheet under the pointer in the pane it is over: over frozen rows (columns) without the scroll. */
 function panePoint(e){const p=sheetPoint(e),s=sheet(),fz=freezeOf(s),fr=fz.rows,fc=fz.cols;if(!fr&&!fc)return {...p,pane:''};const z=zoomFactor(),vr=viewport.getBoundingClientRect(),L=lay(),
   ty=(e.clientY-vr.top)/z-HEAD,tx=(e.clientX-vr.left)/z-ORIGIN,inRows=fr>0&&ty<L.rowY(fr)-fz.offY,inCols=fc>0&&tx<L.colX(fc)-fz.offX;return {x:inCols?tx+fz.offX:p.x,y:inRows?ty+fz.offY:p.y,pane:(inRows?'r':'')+(inCols?'c':'')};}
 // How far an object anchored in frozen rows or columns is moved with the scroll (stickPictures).
 function frozenShift(s,root){const f=freezeOf(s),z=zoomFactor();return {x:root.c>=f.left&&root.c<f.cols?viewport.scrollLeft/z-f.offX:0,y:root.r>=f.top&&root.r<f.rows?viewport.scrollTop/z-f.offY:0};}
 const turn=(x,y,deg)=>{const a=deg*Math.PI/180,c=Math.cos(a),n=Math.sin(a);return [x*c-y*n,x*n+y*c];};
 const flipAttr=p=>p.flipH||p.flipV?' transform="translate('+(p.flipH?p.w:0)+' '+(p.flipV?p.h:0)+') scale('+(p.flipH?-1:1)+' '+(p.flipV?-1:1)+')"':'';
 const HANDLES={nw:[0,0],n:[.5,0],ne:[1,0],e:[1,.5],se:[1,1],s:[.5,1],sw:[0,1],w:[0,.5]};
 const textCss=st=>({fontFamily:'"'+st.font+'", "Yu Gothic", Meiryo, sans-serif',fontSize:st.size+'pt',color:st.color,fontWeight:st.bold?'700':'400',fontStyle:st.italic?'italic':'normal',
   textDecoration:[st.underline&&'underline',st.strike&&'line-through'].filter(Boolean).join(' ')||'none',textAlign:st.align,lineHeight:String(S.lineSpacing(st.font))});
 const chosenFrames=(L=lay(),ids=chosen)=>ids.map(id=>L.get(id)).filter(Boolean);
 /** The shape chosen alone (its text, its link, typing), or null. */
 function pickedShape(){if(chosen.length!==1)return null;const f=lay().get(chosen[0]);return f&&kindOf(f.item)==='shape'?f.item:null;}
 /** The shapes the formats act on: those chosen and those in chosen groups. */
 function chosenShapes(L=lay(),ids=chosen){const out=[],walk=p=>{if(kindOf(p)==='shape')out.push(p);else if(kindOf(p)==='group')p.group.forEach(walk);};chosenFrames(L,ids).forEach(f=>walk(f.item));return out;}
 // Excel's names: the kind and a number (図 for a picture, グループ化 for a group), here the object's place among all.
 function drawingName(s,id){return C.drawingNames(s).get(id)||'';}
 // Excel's names stay as given (図 1, 楕円 3): a change that would give an object another default name (taking one away,
 // the order, a group) leaves it the name it had, and a new object takes the next number.
 function keepNames(s,before){const now=new Map(),num=nm=>{const m=/ (\d+)$/.exec(nm||'');return m?+m[1]:0;};let n=0,next=0;C.eachDrawing(s,p=>{n++;now.set(p.id,n);});
   for(const nm of before.values())next=Math.max(next,num(nm));C.eachDrawing(s,p=>{if(p.name)next=Math.max(next,num(p.name));});
   C.eachDrawing(s,p=>{if(p.name)return;const was=before.get(p.id);if(was!==undefined){if(was!==C.defaultDrawingName(p,now.get(p.id)))p.name=was;}else if(now.get(p.id)<=next)p.name=C.defaultDrawingName(p,++next);});}
 const seenOf=f=>({...f.item,flipH:f.flipH,flipV:f.flipV});
 // Only what changed is set, so that an object drawn again where it was is not laid out again.
 function placeElement(el,s,f){const fz=freezeOf(s),root=f.root,inR=root.r>=fz.top&&root.r<fz.rows,inC=root.c>=fz.left&&root.c<fz.cols,fr=(inR?'r':'')+(inC?'c':'');if(el.dataset.freeze!==fr)el.dataset.freeze=fr;
   setStyles(el,{left:f.cx-f.w/2+ORIGIN+'px',top:f.cy-f.h/2+HEAD+'px',width:f.w+'px',height:f.h+'px',rotate:Math.round(f.rot*100)/100+'deg',zIndex:inR&&inC?'7':inR||inC?'5':'3'});}
 function setStyles(el,o){for(const k in o)if(el.style[k]!==o[k])el.style[k]=o[k];}
 // The handles of a chosen object, in its box before turning: white circles to size it, the circle above to turn it,
 // yellow ones to adjust its form, and a line's two ends (green when connected).
 function handlesHtml(w,h,{line=null,adjusts=[],picture=false}={}){let html='';const dot=(cls,data,x,y,title)=>{html+='<span class="'+cls+'" '+data+' style="left:'+x+'px;top:'+y+'px" title="'+title+'"></span>';};
   if(line){dot('shape-handle end'+(line.from?' connected':''),'data-handle="start"',line.start[0],line.start[1],'ドラッグで始点を移動（図形の接続点に重ねるとつながる）');dot('shape-handle end'+(line.to?' connected':''),'data-handle="end"',line.end[0],line.end[1],'ドラッグで終点を移動（図形の接続点に重ねるとつながる）');}
   else{html+='<div class="shape-frame"></div>';for(const [k,[fx,fy]] of Object.entries(HANDLES))dot('shape-handle '+k+(picture&&k==='se'?' picture-handle':''),'data-handle="'+k+'"',fx*w,fy*h,picture&&fx!==.5&&fy!==.5?'ドラッグで大きさを変更（縦横比を保つ）':'ドラッグで大きさを変更（Shiftで縦横比を保つ、Ctrlで中心から）');
     dot('shape-rotate','data-handle="rot"',w/2,-22/zoomFactor(),'ドラッグで回転（Shiftで15°ずつ）');}
   adjusts.forEach((q,i)=>dot('shape-adjust','data-adj="'+i+'"',q.x,q.y,'ドラッグで形を調整'));return html;}
 // The element of a shape: its form (shapes.js) with its effects, under it the same paths with a wide line that cannot
 // be seen, so that a thin line or the edge of a shape without a fill can be clicked, its text, and while it is chosen
 // its handles.
 function shapeElement(s,f,key){
   const p=f.item,seen=seenOf(f),st=S.look(p),w=f.w,h=f.h,el=document.createElement('div'),on=chosen.includes(p.id);
   el.className='shape'+(on?' picked':'');el.dataset.shape=p.id;placeElement(el,s,f);
   const text=S.isLine(p.shape)?'':C.shapeText(book,s,p,renderCache),id='shape-'+key,art=S.shapeSvgBody(seen,w,h,id),g=S.geometry(p.shape,w,h,p.adj||{}),hollow=st.fill==='none';
   // A reflection shows the text too, drawn as SVG (the text itself is HTML over the form).
   const fx=S.effectsSvg(seen,w,h,id,f.rot,st.reflection&&text?S.textSvg(seen,w,h,text,measureText(st)):'');
   const hit=g.paths.map(q=>'<path d="'+q.d+'" fill="'+(hollow||q.fill==='none'?'none':'transparent')+'" stroke="transparent" stroke-width="8"/>').join('');
   el.innerHTML='<svg class="shape-art" width="'+Math.max(1,w)+'" height="'+Math.max(1,h)+'" aria-hidden="true">'+(art.defs||fx.defs?'<defs>'+art.defs+fx.defs+'</defs>':'')+fx.under+'<g id="'+id+'-art"'+fx.art+'>'+art.body+'</g>'+
     (key==='drawing'?'':'<g class="shape-hit"'+flipAttr(seen)+'>'+hit+'</g>')+'</svg>';
   if(text&&!(shapeTyping&&on)){const r=S.textRect(seen,w,h),div=document.createElement('div'),span=document.createElement('span');div.className='shape-text';
     Object.assign(div.style,{left:r.l+'px',top:r.t+'px',width:r.r-r.l+'px',height:r.b-r.t+'px',padding:S.MARGIN.y+'px '+S.MARGIN.x+'px',justifyContent:{top:'flex-start',middle:'center',bottom:'flex-end'}[st.valign]},textCss(st));
     if(hollow&&st.line==='none'){const ts=textEffects(st);if(ts)div.style.textShadow=ts;}if(seen.flipV)div.style.transform='rotate(180deg)';span.textContent=text;div.append(span);el.append(div);}
   if(on&&key!=='drawing'){const line=S.isLine(p.shape)?{start:[seen.flipH?w:0,seen.flipV?h:0],end:[seen.flipH?0:w,seen.flipV?0:h],from:!!p.from,to:!!p.to}:null;
     el._handles=handlesHtml(w,h,{line,adjusts:g.handles.map(q=>({x:seen.flipH?w-q.x:q.x,y:seen.flipV?h-q.y:q.y}))});}
   return el;
 }
 // The elements of the shapes of the sheet drawn last, by id, with what each shows (sig): a shape whose form, look, text
 // and state (chosen, typed in) are as they were keeps its element, and is only placed again. Making every element again
 // took a drag over 193 shapes 0.3-0.4 s of script a step (2026-11-28).
 let drawnShapes={sheet:null,els:new Map()};
 function shapeSig(s,f,key){const p=f.item,{r,c,x,y,...form}=p,on=chosen.includes(p.id);
   return JSON.stringify([form,f.w,f.h,f.rot,f.flipH,f.flipV,key,on,!!(shapeTyping&&on),zoomFactor(),S.isLine(p.shape)?'':C.shapeText(book,s,p,renderCache),document.fonts?.status]);}
 // Makes the children of a layer the given elements in their order, moving and taking away only what differs.
 function syncChildren(layer,want){const keep=new Set(want);for(const n of [...layer.childNodes])if(!keep.has(n))n.remove();
   let at=layer.firstChild;for(const el of want){if(el===at)at=at.nextSibling;else layer.insertBefore(el,at);}}
 function textEffects(st){const px=v=>v*4/3,rgba=(h,a)=>'rgba('+[1,3,5].map(i=>parseInt(h.slice(i,i+2),16)).join(',')+','+Math.max(0,Math.min(1,a)).toFixed(2)+')',out=[],sh=st.shadow?S.shadowOf(st.shadow):null;
   if(sh&&!/^inner/.test(shadowName(st.shadow))){const a=sh.angle*Math.PI/180,d=px(sh.distance);out.push((d*Math.cos(a)).toFixed(1)+'px '+(d*Math.sin(a)).toFixed(1)+'px '+px(sh.blur).toFixed(1)+'px '+rgba(sh.color,1-sh.transparency));}
   if(st.glow)out.push('0 0 '+px(st.glow.size).toFixed(1)+'px '+rgba(st.glow.color,1-(st.glow.transparency??0.6)));return out.join(',');}
 function pictureElement(s,f){const p=f.item,el=document.createElement('div'),img=document.createElement('img'),on=chosen.includes(p.id);
   el.className='picture'+(on?' picked':'');el.dataset.picture=p.id;placeElement(el,s,f);
   img.src=pictureUrl(p);img.alt='';img.draggable=false;if(f.flipH||f.flipV)img.style.transform='scale('+(f.flipH?-1:1)+','+(f.flipV?-1:1)+')';el.append(img);
   if(on)el._handles=handlesHtml(f.w,f.h,{picture:true});return el;}
 // A chosen group is its frame with handles; the group whose objects are chosen shows its frame dashed.
 function groupFrame(s,f,on){const el=document.createElement('div');el.className='group-frame'+(on?' picked':' outer');el.dataset.group=f.item.id;placeElement(el,s,f);if(on)el.innerHTML=handlesHtml(f.w,f.h);return el;}
 function renderPictures(){const s=sheet(),layer=$('pictures'),L=C.drawingLayout(s),want=[],before=drawnShapes.sheet===s.id?drawnShapes.els:new Map(),kept=new Map();chosen=chosen.filter(id=>L.has(id));
   let k=0;C.eachDrawing(s,p=>{const f=L.get(p.id),kind=kindOf(p);if(kind==='picture'){if(assets.has(p.asset))want.push(pictureElement(s,f));}
     else if(kind==='shape'){const key='k'+(k++),sig=shapeSig(s,f,key),old=before.get(p.id);let el;if(old&&old.sig===sig){el=old.el;placeElement(el,s,f);}else el=shapeElement(s,f,key);kept.set(p.id,{sig,el});want.push(el);}});
   drawnShapes={sheet:s.id,els:kept};
   const parent=chosen.length?L.get(chosen[0]).parent:null;if(parent)want.push(groupFrame(s,L.get(parent.id),false));
   for(const id of chosen){const f=L.get(id);if(kindOf(f.item)==='group')want.push(groupFrame(s,f,true));}
   for(const el of [...want])if(el._handles){const fr=document.createElement('div');fr.className='handle-frame';if(el.dataset.shape)fr.dataset.shape=el.dataset.shape;else fr.dataset.picture=el.dataset.picture;
     fr.dataset.freeze=el.dataset.freeze;Object.assign(fr.style,{left:el.style.left,top:el.style.top,width:el.style.width,height:el.style.height,rotate:el.style.rotate,zIndex:'9'});fr.innerHTML=el._handles;want.push(fr);}
   syncChildren(layer,want);$('selection').style.visibility=chosen.length?'hidden':'';stickPictures();updateShapeTab();if(chosen.length)paintPicked();}
 function stickPictures(){const z=(book.view?.zoom??100)/100,fz=freezeOf(sheet());for(const el of $('pictures').children){const f=el.dataset.freeze,t=f?(f.includes('c')?viewport.scrollLeft/z-fz.offX:0)+'px '+(f.includes('r')?viewport.scrollTop/z-fz.offY:0)+'px':'';if(el.style.translate!==t)el.style.translate=t;}placeShapeEditor();}
 // The src of a picture's <img>. An SVG (kept as its text) is made a data URL once, not each time the pictures are drawn;
 // the data of an asset never changes, since a new picture gets a new asset. An SVG with a bind (core.js boundSvg) shows
 // the values of its cells as they are now, so it is made anew each time: the pictures are drawn again with the sheet.
 const pictureSrcs=new Map();
 function pictureUrl(p){const data=assets.get(p.asset);if(p.bind&&C.isSvg(data))return C.pictureSrc(C.boundSvg(book,sheet(),p,data,renderCache));
   if(!pictureSrcs.has(p.asset))pictureSrcs.set(p.asset,C.pictureSrc(data));return pictureSrcs.get(p.asset);}
 // Stored as a data URL. Longer sides above 2000px are scaled down (WebP keeps transparency and stays small).
 // Shown at the size it had on screen (device pixels / devicePixelRatio), fitted into 1000 x 1000.
 // An SVG is kept as its text, checked as in a book (core.js svgInfo), at the size its <svg> gives: the width in px,
 // else the height, else the viewBox, with the shape of the viewBox, fitted into 1000 x 1000. It is drawn once first,
 // so that an SVG the browser cannot show is refused instead of placed as an empty picture.
 async function readSvg(blob){const text=(await blob.text()).replace(/^﻿/,''),info=C.svgInfo(text);if(info.problem)throw Error('このSVGは貼り付けられません: '+info.problem);
   await new Promise((ok,ng)=>{const i=new Image();i.onload=ok;i.onerror=()=>ng(Error('このSVGは表示できないため、貼り付けられません'));i.src=C.pictureSrc(text);});
   const [,,vw,vh]=info.viewBox,w=info.width??(info.height?info.height*vw/vh:vw),h=w*vh/vw,fit=Math.min(1,1000/w,1000/h);
   return {src:text,w:Math.max(8,Math.round(w*fit)),h:Math.max(8,Math.round(h*fit))};}
 async function readPicture(blob){if(blob.type==='image/svg+xml')return readSvg(blob);const url=URL.createObjectURL(blob);try{
   const img=await new Promise((ok,ng)=>{const i=new Image();i.onload=()=>ok(i);i.onerror=()=>ng(Error('画像を読み込めません'));i.src=url;});
   const nw=img.naturalWidth,nh=img.naturalHeight;if(!nw||!nh)throw Error('画像を読み込めません');const scale=Math.min(1,2000/Math.max(nw,nh));let src;
   if(scale===1&&blob.size<=1.5e6&&PICTURE_TYPE.test(blob.type))src=await new Promise((ok,ng)=>{const fr=new FileReader();fr.onload=()=>ok(fr.result);fr.onerror=()=>ng(fr.error);fr.readAsDataURL(blob);});
   else{const cv=document.createElement('canvas');cv.width=Math.max(1,Math.round(nw*scale));cv.height=Math.max(1,Math.round(nh*scale));cv.getContext('2d').drawImage(img,0,0,cv.width,cv.height);src=cv.toDataURL('image/webp',.9);if(!src.startsWith('data:image/webp'))src=cv.toDataURL('image/png');}
   const dpr=window.devicePixelRatio||1,fit=Math.min(1,1000*dpr/nw,1000*dpr/nh);return {src,w:Math.max(8,Math.round(nw/dpr*fit)),h:Math.max(8,Math.round(nh/dpr*fit))};
 }finally{URL.revokeObjectURL(url);}}
 // A pasted picture goes in front of the other objects, at the active cell, as in Excel.
 async function insertPicture(blob){commit();const s=sheet();let n=0;C.eachDrawing(s,p=>{if(kindOf(p)==='picture')n++;});if(n>=100)throw Error('1シートに置ける画像は100枚までです');
   const pic=await readPicture(blob),id=uid('pic-'),asset=uid('img-');assets.set(asset,pic.src);
   if(!transaction(()=>{C.setDrawings(s,[...C.drawings(s),{id,asset,r:active[0],c:active[1],x:0,y:0,w:pic.w,h:pic.h}]);}))return;
   choose([id]);focusGrid();say('画像を貼り付けました。ドラッグで移動、白い丸で大きさの変更、Deleteで削除');}
 // A PNG of the picture: of its own pixels, or of w x h pixels (an SVG, drawn at that size).
 function pngBlob(src,w,h){return new Promise((ok,ng)=>{const img=new Image();img.onload=()=>{const cv=document.createElement('canvas');cv.width=w||img.naturalWidth;cv.height=h||img.naturalHeight;cv.getContext('2d').drawImage(img,0,0,cv.width,cv.height);cv.toBlob(b=>b?ok(b):ng(Error('画像を変換できません')),'image/png');};img.onerror=()=>ng(Error('画像を読み込めません'));img.src=src;});}
 // #shape-editor over the text rectangle of the chosen shape, turned with it: as tall as its text and placed in the
 // rectangle as the text is (top, middle, bottom), so that the text does not move when typing starts.
 function placeShapeEditor(){const s=sheet(),p=pickedShape();if(!chosen.length){shapeEditor.classList.remove('typing');shapeEditor.style.display='none';return;}
   shapeEditor.style.display='block';if(!p){Object.assign(shapeEditor.style,{left:'0px',top:'0px',width:'1px',height:'1px',rotate:''});return;}
   const f=lay().get(p.id),st=S.look(p),shift=frozenShift(s,f.root),r=S.textRect(seenOf(f),f.w,f.h),bx=f.cx-f.w/2+ORIGIN+shift.x,by=f.cy-f.h/2+HEAD+shift.y,left=bx+r.l,width=Math.max(12,r.r-r.l),room=r.b-r.t;
   Object.assign(shapeEditor.style,textCss(st),{left:left+'px',width:width+'px',padding:S.MARGIN.y+'px '+S.MARGIN.x+'px',height:'0px',whiteSpace:typingFit?'pre':''});
   const need=shapeEditor.scrollHeight,top=by+r.t+(st.valign==='middle'?(room-need)/2:st.valign==='bottom'?room-need:0);
   Object.assign(shapeEditor.style,{top:top+'px',height:need+'px',rotate:Math.round(f.rot*100)/100+'deg',transformOrigin:(bx+f.w/2-left)+'px '+(by+f.h/2-top)+'px',transform:''});
   // Upside down with the text of a flipped shape: turned 180° about the text's box, inside the shape's own turn.
   if(f.flipV){const dx=(r.l+r.r)/2-f.w/2,dy=(r.t+r.b)/2-f.h/2;Object.assign(shapeEditor.style,{rotate:'',transform:'rotate('+Math.round(f.rot*100)/100+'deg) translate('+dx+'px,'+dy+'px) rotate(180deg) translate('+(-dx)+'px,'+(-dy)+'px)'});}}
 function choose(ids,{focus=true}={}){if(shapeTyping)finishTyping();chosen=[...new Set(ids)];renderPictures();const s=sheet(),p=pickedShape();
   if(p){shapeEditor.value=p.text??'';shapeEditor.setSelectionRange(shapeEditor.value.length,shapeEditor.value.length);}placeShapeEditor();
   if(chosen.length===1){const k=kindOf(lay().get(chosen[0]).item);say(drawingName(s,chosen[0])+' を選択しました。'+(k==='picture'?'ドラッグで移動、白い丸で大きさ・回転、Deleteで削除、Ctrl+Cでコピー':k==='group'?'ドラッグで移動、ハンドルで大きさ・回転、もう一度クリックで中の図形を選択':'ドラッグで移動、ハンドルで大きさ・回転・形の調整、文字を打つと図形に入力、Deleteで削除'));}
   else if(chosen.length)say(chosen.length+' 個の図形を選択しました。Shift か Ctrl を押しながらのクリックで、選択に加える・外す');
   else{paintSelection();say('準備完了');}
   if(focus)focusGrid();}
 function pick(id,options){choose([id],options);}
 function unpick(){if(!chosen.length)return;if(shapeTyping)finishTyping();chosen=[];renderPictures();paintSelection();focusGrid();say('準備完了');}
 function startTyping(){const p=pickedShape();if(!p)return false;if(shapeTyping)return true;
   if(S.isLine(p.shape)){say('線には文字を入力できません');return false;}
   if(p.textLink!==undefined){say('この図形の文字はセル '+p.textLink+' に結び付いています。結び付きを外すには、数式バーを空にして Enter を押します');return false;}
   shapeTyping=true;typingFrom=shapeEditor.value;typingUndone=false;typingFit=fitsText(p)?{w:p.w,h:p.h}:null;shapeEditor.classList.add('typing');renderPictures();say('図形の文字を入力しています。Escで終了');return true;}
 function finishTyping(){if(!shapeTyping)return;shapeTyping=false;shapeEditor.classList.remove('typing');say('準備完了');const p=pickedShape(),v=shapeEditor.value.replace(/\r\n?/g,'\n'),fit=!!typingFit;leaveFit();
   if(p&&v!==(p.text??''))transaction(()=>{if(v)p.text=v;else delete p.text;if(fit)Object.assign(p,fittedBox(p,v));});else renderPictures();}
 // The character of the chosen shape's shown text nearest to a click (its index in the text), or null.
 function textOffsetAt(e){const p=pickedShape(),span=p&&[...document.querySelectorAll('#pictures [data-shape] .shape-text span')].find(x=>x.closest('[data-shape]').dataset.shape===p.id),node=span?.firstChild;if(!node||node.nodeType!==3||span.textContent!==(p.text??''))return null;
   const range=document.createRange();let best=null,dist=Infinity;for(let i=0;i<=node.length;i++){range.setStart(node,Math.max(0,i-1));range.setEnd(node,i||1);const rect=range.getBoundingClientRect();if(!rect.width&&!rect.height)continue;const x=i?rect.right:rect.left,d=Math.hypot(e.clientX-x,(e.clientY-(rect.top+rect.bottom)/2)*3);if(d<dist){dist=d;best=i;}}return best;}
 function caretEnd(){shapeEditor.setSelectionRange(shapeEditor.value.length,shapeEditor.value.length);}
 function addShape(p,note){const s=sheet();let n=0;C.eachDrawing(s,()=>n++);if(n>=1000){error(Error('1シートに置ける図形は1000個までです'));return false;}
   if(!transaction(()=>{C.setDrawings(s,[...C.drawings(s),p]);}))return false;choose([p.id]);showTab('shape');if(note)say(note);return true;}
 // Deleting removes what is chosen; a group left with one object is taken apart, and connectors lose the connections
 // to what is gone (they stay where they are), as in Excel.
 function removeChosen(note){const ids=[...chosen];if(!ids.length)return;const pics=chosenFrames().every(f=>kindOf(f.item)==='picture');leaveFit();shapeTyping=false;shapeEditor.classList.remove('typing');chosen=[];
   transaction(()=>{C.removeDrawings(sheet(),ids);});focusGrid();say(note||(pics?'画像を削除しました':'図形を削除しました'));}
 function shapeFormat(patch,ids=chosen,{focus=true}={}){const shapes=chosenShapes(lay(),ids),out={};for(const [k,v] of Object.entries(patch)){if(k==='align')out.align=v==='general'?'left':v;else if(C.FIELDS.shapeStyle.includes(k))out[k]=v;}
   if(!Object.keys(out).length||!shapes.length){say(shapes.length?'この書式は図形には使えません':'この書式は画像には使えません');if(focus)focusGrid();return;}const typing=shapeTyping,a=shapeEditor.selectionStart,z=shapeEditor.selectionEnd;if(typing)finishTyping();
   transaction(()=>{for(const p of shapes){const fit=fitsText(p),st={...(p.s||{}),...out};for(const [k,v] of Object.entries(out))if(v===null||v===undefined||k==='fill'&&S.isLine(p.shape))delete st[k];if(Object.keys(st).length)p.s=st;else delete p.s;if(fit&&unframed(p))Object.assign(p,fittedBox(p,p.text??''));}});
   // The text being typed goes on being typed, as in Excel: the next key is not taken for the shape (Backspace deleted it).
   if(typing&&startTyping()){shapeEditor.focus({preventScroll:true});shapeEditor.setSelectionRange(a,z);return;}if(focus)focusGrid();}
 // Excel's 図形の書式: the order of the objects (前面へ・背面へ), turning and flipping (each about its own centre). A flip
 // mirrors the object where it is seen, so a turned one turns the other way (Excel: turned 30° and flipped is 330°).
 function reorder(kind){if(!chosen.length)return;const s=sheet(),before=JSON.stringify(C.drawings(s));let moved=false;transaction(()=>{moved=C.reorderDrawings(s,chosen,kind);});
   if(!moved&&JSON.stringify(C.drawings(s))===before)say(kind==='front'||kind==='forward'?'いちばん前面にあります':'いちばん背面にあります');focusGrid();}
 function eachChosen(fn,ids=chosen){const s=sheet(),L=C.drawingLayout(s),entries=chosenFrames(L,ids).map(f=>fn(f,{id:f.item.id,left:f.left,top:f.top})).filter(Boolean);
   if(entries.length)transaction(()=>{C.placeDrawings(s,L,entries);for(const e of entries){const p=C.findDrawing(s,e.id)?.item;if(p&&(p.from||p.to)){delete p.from;delete p.to;}}});}
 function rotateBy(deg){const L=lay();eachChosen((f,e)=>{const pf=f.parent?L.get(f.parent.id):null,once=!!pf&&pf.flipH!==pf.flipV;return {...e,rot:((f.item.rot||0)+(once?-deg:deg)+360)%360};});focusGrid();}
 function flip(axis){eachChosen((f,e)=>({...e,[axis==='h'?'flipH':'flipV']:!f.item[axis==='h'?'flipH':'flipV'],rot:(360-(f.item.rot||0))%360}));focusGrid();}
 const CM=96/2.54;
 function sizeTo(k,cm,ids=chosen,{focus=true}={}){const v=Math.round(+cm*CM*100)/100;if(!Number.isFinite(v))return;const fit=x=>Math.max(0,Math.min(10000,Math.round(x*100)/100));
   eachChosen((f,e)=>{let w=k==='w'?fit(v):f.w,h=k==='h'?fit(v):f.h;if(kindOf(f.item)==='picture'&&f.w>0&&f.h>0){if(k==='w')h=fit(f.h*w/f.w);else w=fit(f.w*h/f.h);}
     if(kindOf(f.item)==='group'&&(!w||!h))return null;const turned=Math.abs(((f.rot||0)%360+360)%360)>0.01;
     return {...e,left:turned?f.left+f.w/2-w/2:f.left,top:turned?f.top+f.h/2-h/2:f.top,w,h};},ids);if(focus)focusGrid();}
 function nudge(dx,dy){const s=sheet(),L=C.drawingLayout(s),entries=chosenFrames(L).map(f=>{const [vx,vy]=S.mat.vector(S.mat.inv(parentMatrix(L,f)),dx,dy);return {id:f.item.id,left:f.left+vx,top:f.top+vy};});
   transaction(()=>{C.placeDrawings(s,L,entries);detachMoving(s,chosen);});focusGrid();}
 // Tab goes to the next object among those beside the chosen one (in its group, or at the top), Shift+Tab to the one
 // before, as in Excel.
 function cycle(step){const s=sheet(),L=C.drawingLayout(s),f=L.get(chosen[0]),list=f?.parent?f.parent.group:C.drawings(s);if(!list.length)return;const i=list.findIndex(p=>p.id===chosen[0]);
   choose([list[((i<0?0:i+step)%list.length+list.length)%list.length].id]);}
 // A copy of objects with new ids (also those in groups), and the connections among them; the others are dropped.
 function freshCopies(items){const ids=new Map(),walk=q=>{const n=uid(kindOf(q)==='group'?'group-':kindOf(q)==='picture'?'pic-':'shape-');ids.set(q.id,n);q.id=n;if(kindOf(q)==='group')q.group.forEach(walk);};
   const out=items.map(p=>{const c=C.clone(p);walk(c);return c;});C.eachDrawing({shapes:out},p=>{for(const k of ['from','to'])if(p[k]){const n=ids.get(p[k].id);if(n)p[k]={...p[k],id:n};else delete p[k];}});return out;}
 // Copies of the chosen objects in front of them, moved by (dx, dy) of the sheet (Ctrl+D, Ctrl+drag).
 function duplicateChosen(dx,dy,note){const s=sheet();let ids=[];transaction(()=>{const L=C.drawingLayout(s),fs=chosenFrames(L),copies=freshCopies(fs.map(f=>f.item)),parent=fs[0]?.parent;
   const list=parent?parent.group:C.drawings(s);list.push(...copies);if(!parent)C.setDrawings(s,list);ids=copies.map(c=>c.id);
   const L2=C.drawingLayout(s),entries=copies.map(c=>{const f=L2.get(c.id),[vx,vy]=S.mat.vector(S.mat.inv(parentMatrix(L2,f)),dx,dy);return {id:c.id,left:f.left+vx,top:f.top+vy};});
   C.placeDrawings(s,L2,entries);});if(ids.length){chosen=ids;renderPictures();if(note)say(note);}focusGrid();}
 // A text link set from the formula bar (=A1, =$A$1): Excel links the shape's text to one cell, here of the same sheet,
 // and gives the text the cell's font (measured: the run of the linked text takes the cell's font, size and colour).
 // An empty formula bar takes the link away.
 function linkShape(input){const p=pickedShape(),s=sheet();if(!p){if(chosen.length&&input.trim()){paintSelection();error(Error('セルに結び付けられるのは、図形1つの文字だけです（画像やグループ、いくつも選んだ図形は結び付けられません）'));}return;}const v=input.trim();
   if(!v){if(p.textLink!==undefined)transaction(()=>{delete p.textLink;});else paintSelection();focusGrid();return;}
   const m=/^=\s*(?:('(?:[^']|'')+'|[^!'\s]+)!)?\$?([A-Za-z]{1,3})\$?([1-9]\d*)\s*$/.exec(v);
   const other=m&&m[1]&&C.sheetName(m[1]).toLowerCase()!==s.name.toLowerCase();
   let rc=null;if(m&&!other){try{rc=C.coord(m[2]+m[3]);}catch(_){}}
   if(!rc||rc[0]>=s.rows||rc[1]>=s.cols){paintSelection();error(Error(other?'図形の文字は、同じシートのセルにだけ結び付けられます':'図形の文字をセルに結び付けるには、=A1 のように同じシートのセルを1つ入力してください'));return;}
   if(S.isLine(p.shape)){paintSelection();error(Error('線には文字を結び付けられません'));return;}
   const cst=stAt(...rc);transaction(()=>{p.textLink=C.addr(...rc);p.s={...(p.s||{}),font:cst.font,size:cst.size,bold:cst.bold,italic:cst.italic,underline:cst.underline,strike:cst.strike,color:cst.color};});
   focusGrid();say('図形の文字をセル '+p.textLink+' に結び付けました');}
 // The name box, the formula bar and the ribbon show what is chosen: its name, its text link (=$A$1) and its look.
 function paintPicked(){if(!chosen.length)return;const s=sheet(),L=lay(),fs=chosenFrames(L),shapes=chosenShapes(L),p=shapes[0]||null,st=p?S.look(p):S.look({shape:'rect'}),one=pickedShape(),boxes=shapes.some(q=>!S.isLine(q.shape));
   $('name-box').value=fs.length===1?drawingName(s,fs[0].item.id):'';
   if(formulaEditing!=='shape')$('formula').value=!one||one.textLink===undefined?'':one.textLink==='#REF!'?'=#REF!':one.textLink.replace(/^([A-Z]+)(\d+)$/,'=$$$1$$$2');
   show('font',st.font);show('font-size',st.size);show('align',st.align);show('valign',st.valign);for(const el of controls(CELL_ONLY))el.disabled=true;for(const el of controls(TEXT_FORMATS))el.disabled=!boxes;
   controls('[data-style]').forEach(b=>b.setAttribute('aria-pressed',String(!!st[b.dataset.style])));
   show('shape-line-width',String(st.lineWidth));show('shape-line-dash',st.lineDash);
   const ends=shapes.length>0&&shapes.every(q=>S.isLine(q.shape)||q.shape==='arc');show('shape-head',st.headEnd);show('shape-tail',st.tailEnd);$('shape-head').disabled=!ends;$('shape-tail').disabled=!ends;
   for(const id of ['shape-line','shape-line-menu','shape-line-width','shape-line-dash','shape-effects'])$(id).disabled=!shapes.length;for(const id of ['shape-fill','shape-fill-menu','shape-change'])$(id).disabled=!boxes;
   const f=fs[0];show('shape-width',(f.w/CM).toFixed(2));show('shape-height',(f.h/CM).toFixed(2));$('selection-size').textContent='';$('stats').textContent='';
   document.querySelector('[data-tab="shape"]').textContent=shapes.length?'図形の書式':'図の形式';paintPane();}
 function updateShapeTab(){const on=chosen.length>0;document.querySelector('[data-tab="shape"]').hidden=!on;if(!on&&!$('ribbon-shape').hidden)showTab('home');if(!on)$('shape-pane').hidden=true;}
 // The gallery of 挿入 → 図形: Excel's groups, each shape drawn as an outline. 図形の変更 shows it too, to change the
 // form of the chosen shapes (not into a line).
 function galleryIcon(item){const base=S.fromGallery(item),line=S.isLine(item.shape),it={...base,s:{...(base.s||{}),fill:'none',line:'#404040',lineWidth:0.75},flipV:line,w:20,h:line?20:18};
   const art=S.shapeSvgBody(it,it.w,it.h,'gallery-'+Math.random().toString(36).slice(2,8));
   return '<svg width="22" height="22" viewBox="-1 -2 22 22" aria-hidden="true">'+(art.defs?'<defs>'+art.defs+'</defs>':'')+art.body+(item.textbox?'<text x="10" y="13" font-size="9" text-anchor="middle" fill="#404040">A</text>':'')+'</svg>';}
 function openGallery(button,mode){const g=$('shape-gallery');galleryMode=mode;if(!g.dataset.built){g.innerHTML=S.GALLERY.map(([group,items],gi)=>'<h3>'+C.esc(group)+'</h3><div class="gallery-items">'+
     items.map((item,i)=>'<button type="button" data-gallery="'+gi+':'+i+'" title="'+C.esc(item.name||(item.textbox?'テキスト ボックス':S.nameOf(item.shape)))+'">'+galleryIcon(item)+'</button>').join('')+'</div>').join('');g.dataset.built='1';}
   for(const b of g.querySelectorAll('[data-gallery]')){const [gi,i]=b.dataset.gallery.split(':').map(Number);b.disabled=mode==='change'&&S.isLine(S.GALLERY[gi][1][i].shape);}
   g.hidden=false;const r=button.getBoundingClientRect();g.style.left=Math.max(4,Math.min(r.left,innerWidth-g.offsetWidth-4))+'px';g.style.top=r.bottom+2+'px';g.querySelector('button:not([disabled])')?.focus({preventScroll:true});}
 function closeGallery(){$('shape-gallery').hidden=true;}
 function beginDrawing(item){commit();closePopup();drawingItem=item;viewport.classList.add('drawing');say('シートの上をドラッグして図形を描きます（Shiftで縦横比を保つ・線は45°ずつ）。'+(S.isLine(item.shape)?'図形の接続点（灰色の点）から引くとつながります。':'クリックだけでも置けます。')+'Escで取り消し');focusGrid();}
 function endDrawing(){drawingItem=null;viewport.classList.remove('drawing');showSites(null);}
 function changeShape(item){const shapes=chosenShapes().filter(p=>!S.isLine(p.shape));if(!shapes.length||S.isLine(item.shape))return;
   transaction(()=>{for(const p of shapes){const before=S.look(p);p.shape=item.shape;delete p.adj;if(item.textbox)p.textbox=true;const after=S.look(p),st={...(p.s||{})};
     for(const k of C.FIELDS.shapeStyle)if(st[k]===undefined&&before[k]!=null&&JSON.stringify(before[k])!==JSON.stringify(after[k]))st[k]=before[k];if(Object.keys(st).length)p.s=st;}C.unlinkMissing(sheet());});choose(chosen);}
 // Connection sites: while a connector is drawn, or its end dragged, the sites of the shape under the pointer are shown
 // as grey dots, and an end dropped near one (10 screen px) connects to it.
 function siteUnder(e,exclude){const L=lay(),z=zoomFactor();for(const el of document.elementsFromPoint(e.clientX,e.clientY)){const host=el.closest?.('[data-shape],[data-picture]');if(!host)continue;const id=host.dataset.shape??host.dataset.picture;if(id===exclude)continue;
     const f=L.get(id);if(!f)continue;const sites=C.sitesOf(f);if(!sites.length)continue;const shift=frozenShift(sheet(),f.root),pt=sheetPoint(e),list=sites.map((q,i)=>{const [x,y]=S.mat.apply(f.m,q.x,q.y);return {id,site:i,x:x+shift.x,y:y+shift.y};});
     let best=null;for(const q of list){const d=Math.hypot(q.x-pt.x,q.y-pt.y)*z;if(d<=10&&(!best||d<best.d))best={...q,d};}return {list,best};}return null;}
 function showSites(hit){let el=$('site-marks');if(!hit){el?.remove();return;}if(!el){el=document.createElement('div');el.id='site-marks';$('pictures').append(el);}
   el.innerHTML=hit.list.map(q=>'<span class="site'+(hit.best&&hit.best.site===q.site?' near':'')+'" style="left:'+(q.x+ORIGIN)+'px;top:'+(q.y+HEAD)+'px"></span>').join('');}
 // The box a drag from the start point draws: with Shift a square (a circle), or a line at a multiple of 45°. A line
 // keeps its direction in its flips; other shapes are drawn the same whichever way the drag goes.
 function gridLines(s){const L=lay();return {xs:Array.from({length:s.cols+1},(_,c)=>L.colX(c)),ys:Array.from({length:s.rows+1},(_,r)=>L.rowY(r))};}
 function drawnBox(d,pt,shiftKey,e){const line=S.isLine(d.item.shape),snap=!line&&!!e&&snapGrid!==e.altKey,g=snap?gridLines(sheet()):null,st=snap?{x:nearest(d.start.x,g.xs),y:nearest(d.start.y,g.ys)}:d.start;
   if(snap)pt={x:nearest(pt.x,g.xs),y:nearest(pt.y,g.ys)};let dx=pt.x-st.x,dy=pt.y-st.y;const centre=!!e?.ctrlKey;
   if(shiftKey){if(line){const len=Math.hypot(dx,dy),a=Math.round(Math.atan2(dy,dx)/(Math.PI/4))*Math.PI/4;dx=len*Math.cos(a);dy=len*Math.sin(a);}else{const m=Math.max(Math.abs(dx),Math.abs(dy));dx=(dx<0?-1:1)*m;dy=(dy<0?-1:1)*m;}}
   let left=centre?st.x-Math.abs(dx):Math.min(st.x,st.x+dx),top=centre?st.y-Math.abs(dy):Math.min(st.y,st.y+dy),w=Math.round(Math.abs(dx)*(centre?2:1)),h=Math.round(Math.abs(dy)*(centre?2:1));if(left<0){w=Math.max(0,w+Math.round(left));left=0;}if(top<0){h=Math.max(0,h+Math.round(top));top=0;}
   return {left,top,w,h,flipH:line&&dx<0,flipV:line&&dy<0};}
 // A text box with no fill and no line that is as large as its text, as one placed with a click is, grows and shrinks
 // with the text and does not wrap it (measured in desktop Excel 16.0). The page keeps no mark of it: a text box whose
 // size is about what its text needs is one. TEXT_SLACK: room for the screen and Excel to measure a line a little wider.
 const TEXT_SLACK=4;
 function fittedBox(p,text){const st=S.look(p),measure=measureText(st),lines=String(text).split('\n');return {w:Math.min(10000,Math.ceil(Math.max(0,...lines.map(line=>measure(line,st.size)))+2*S.MARGIN.x+TEXT_SLACK)),h:Math.min(10000,Math.ceil(lines.length*S.lineHeight(st.size,st.font)+2*S.MARGIN.y))};}
 function fitsText(p){const st=S.look(p);if(!p.textbox||p.r===undefined||st.fill!=='none'||st.line!=='none'||(p.rot||0)%360||p.flipH||p.flipV||p.textLink!==undefined||p.bind)return false;const f=fittedBox(p,p.text??'');return Math.abs(p.w-f.w)<=3&&Math.abs(p.h-f.h)<=3;}
 // A text box given a fill or a line keeps its size from then on, as one drawn by dragging.
 const unframed=p=>{const st=S.look(p);return st.fill==='none'&&st.line==='none';};
 // The size such a box being typed in had before the typing (null: another shape is typed in): the box follows the
 // typing, and gets its new size with its text, in one step to undo.
 let typingFit=null;
 function leaveFit(){const p=typingFit&&pickedShape();if(p)Object.assign(p,typingFit);typingFit=null;}
 function drawnShape(d,box){const s=sheet(),p={id:uid('shape-'),...S.fromGallery(d.item),r:0,c:0,x:0,y:0,w:Math.min(10000,box.w),h:Math.min(10000,box.h)};if(box.flipH)p.flipH=true;if(box.flipV)p.flipV=true;C.anchorAt(s,p,box.left,box.top);return p;}
 function startDraw(e){e.preventDefault();e.stopPropagation();commit();if(chosen.length){if(shapeTyping)finishTyping();chosen=[];renderPictures();}
   const line=S.isLine(drawingItem.shape),hit=line?siteUnder(e,null):null,start=hit?.best?{x:hit.best.x,y:hit.best.y}:panePoint(e);
   shapeDrag={kind:'draw',item:drawingItem,start,from:hit?.best?{id:hit.best.id,site:hit.best.site}:null,moved:false};}
 // Excel's size for a shape placed with a click: 2.54cm square (a line 2.54cm across, a text box wide enough for a few words).
 function finishDraw(d,e){$('pictures').querySelector('.drawing-preview')?.remove();const item=d.item,line=S.isLine(item.shape),hit=line&&d.moved?siteUnder(e,null):null,pt=hit?.best?{x:hit.best.x,y:hit.best.y}:panePoint(e);endDrawing();
   const box=d.moved?drawnBox(d,pt,e.shiftKey&&!hit?.best,e):{left:d.start.x,top:d.start.y,w:item.textbox?160:96,h:line?0:item.textbox?40:96,flipH:false,flipV:false};
   const p=drawnShape(d,box);if(!d.moved&&item.textbox){p.s={...p.s,fill:'none',line:'none'};Object.assign(p,fittedBox(p,''));}if(d.from)p.from=d.from;if(hit?.best&&!(d.from&&d.from.id===hit.best.id&&d.from.site===hit.best.site))p.to={id:hit.best.id,site:hit.best.site};
   if(addShape(p,p.from||p.to?'コネクタでつなぎました。つないだ図形を動かすと、コネクタもついていきます':'図形を挿入しました。文字を打つと図形に入ります。')&&item.textbox&&startTyping())caretEnd();}
 // What a click on an object chooses (Excel): the object at the top; in a chosen group, a second click chooses the object
 // in it (on release, so that the group can still be dragged); with objects of a group chosen, the others of that group.
 function clickTarget(L,id){const chain=[];for(let f=L.get(id);f;f=f.parent?L.get(f.parent.id):null)chain.unshift(f.item.id);
   if(!chosen.length)return {target:chain[0],drill:null};const i=chain.findIndex(c=>chosen.includes(c));
   if(i>=0)return {target:chain[i],drill:i<chain.length-1&&chosen.length===1?chain[i+1]:null};
   const level=L.get(chosen[0])?.parent,j=level?chain.indexOf(level.id):-1;return {target:j>=0?chain[j+1]:chain[0],drill:null};}
 // The state a drag starts from: the objects as they were (each move starts again from them), and the sheet with them
 // (to tell which connectors to route again).
 function dragState(s){const draw0=C.clone({images:s.images,shapes:s.shapes});return {draw0,sheet0:{...s,cells:{},images:C.clone(s.images??null)??undefined,shapes:C.clone(s.shapes??null)??undefined}};}
 function restore(s,d){const a=C.clone(d.draw0);if(a.images)s.images=a.images;else delete s.images;if(a.shapes)s.shapes=a.shapes;else delete s.shapes;}
 // A connector moved without what it connects comes off it, as in Excel.
 function detachMoving(s,ids){const L=C.drawingLayout(s),moving=new Set(ids),inMoving=id=>{for(let f=L.get(id);f;f=f.parent?L.get(f.parent.id):null)if(moving.has(f.item.id))return true;return false;};
   for(const id of ids){const f=L.get(id);if(!f)continue;C.eachDrawing({shapes:[f.item]},p=>{for(const k of ['from','to'])if(p[k]&&!inMoving(p[k].id))delete p[k];});}}
 $('pictures').addEventListener('pointerdown',e=>{if(e.button!==0&&e.button!==2)return;if(drawingItem){if(e.button===0)startDraw(e);return;}
   const host=e.target.closest('[data-shape],[data-picture],[data-group]');if(!host)return;
   if(shapeTyping&&e.button===0&&host.dataset.shape===pickedShape()?.id&&!e.target.dataset.handle&&e.target.dataset.adj===undefined){e.preventDefault();e.stopPropagation();shapeEditor.focus({preventScroll:true});caretEnd();return;}
   e.preventDefault();e.stopPropagation();commit();closePopup();const s=sheet(),L=C.drawingLayout(s),hostId=host.dataset.shape??host.dataset.picture??host.dataset.group,handle=e.target.dataset.handle,adj=e.target.dataset.adj;
   if((handle||adj!==undefined)&&chosen.includes(hostId)&&e.button===0){const f=L.get(hostId),kind=adj!==undefined?'adj':handle==='rot'?'rot':handle==='start'||handle==='end'?'end':'size';
     const hr=e.target.getBoundingClientRect(),start=sheetPoint(e),hc=sheetPoint({clientX:hr.left+hr.width/2,clientY:hr.top+hr.height/2});
     shapeDrag={kind,handle,adj:+adj,id:hostId,ids:kind==='size'||kind==='rot'?[...chosen]:[hostId],start,grab:{x:hc.x-start.x,y:hc.y-start.y},shift:frozenShift(s,f.root),before:checkpoint(),moved:false,...dragState(s)};focusGrid();return;}
   if(host.dataset.group)return;
   const {target,drill}=clickTarget(L,hostId),now=Date.now(),twice=e.button===0&&chosen.length===1&&chosen[0]===target&&now-lastPress.t<500&&Math.hypot(e.clientX-lastPress.x,e.clientY-lastPress.y)<6,again=twice&&kindOf(L.get(target).item)==='shape';lastPress={t:now,x:e.clientX,y:e.clientY};
   const sameLevel=chosen.length&&L.get(target).parent===L.get(chosen[0])?.parent;let toggleOff=null,alone=null;
   if((e.shiftKey||e.ctrlKey)&&e.button===0&&sameLevel){if(chosen.includes(target))toggleOff=target;else choose([...chosen,target],{focus:false});}
   else if(!chosen.includes(target))choose([target],{focus:false});
   else if(chosen.length>1&&!e.shiftKey&&!e.ctrlKey)alone=target;
   if(e.button!==0){focusGrid();return;}
   shapeDrag={kind:'move',id:target,ids:[...chosen],start:sheetPoint(e),before:checkpoint(),moved:false,copy:e.ctrlKey,again,picture:twice&&kindOf(L.get(target).item)==='picture',drill,toggleOff,alone,...dragState(s)};focusGrid();});
 // The right-click menu of objects (Excel's): what it acts on is chosen first (pointerdown above).
 $('pictures').addEventListener('contextmenu',e=>{if(!e.target.closest('[data-shape],[data-picture],[data-group]'))return;e.preventDefault();if(chosen.length)openShapeMenu(e.clientX,e.clientY);});
 const nearest=(v,list)=>list.reduce((b,x)=>Math.abs(x-v)<Math.abs(b-v)?x:b,list[0]);
 // 枠線に合わせる (Alt turns it the other way while dragging): the moved objects' box goes to the nearest lines of the
 // cells. 図形に合わせる: their edges and centres go to those of other objects within 6px.
 function snapMove(s,L,ids,dx,dy,e){const fs=ids.map(id=>L.get(id)).filter(f=>f&&!f.parent);if(!fs.length)return [dx,dy];const b=fs.map(f=>C.seenBox(f)),l=Math.min(...b.map(q=>q.l))+dx,t=Math.min(...b.map(q=>q.t))+dy,r=Math.max(...b.map(q=>q.r))+dx,bt=Math.max(...b.map(q=>q.b))+dy;
   if(snapGrid!==e.altKey){const xs=Array.from({length:s.cols+1},(_,c)=>L.colX(c)),ys=Array.from({length:s.rows+1},(_,r2)=>L.rowY(r2));return [dx+nearest(l,xs)-l,dy+nearest(t,ys)-t];}
   if(snapShapes){const others=[...L.values()].filter(f=>!f.parent&&!ids.includes(f.item.id)).map(f=>C.seenBox(f));let bx=null,by=null;
     for(const o of others){for(const [a,v] of [[l,o.l],[l,o.r],[r,o.l],[r,o.r],[(l+r)/2,(o.l+o.r)/2]])if(Math.abs(v-a)<=6&&(bx===null||Math.abs(v-a)<Math.abs(bx)))bx=v-a;
       for(const [a,v] of [[t,o.t],[t,o.b],[bt,o.t],[bt,o.b],[(t+bt)/2,(o.t+o.b)/2]])if(Math.abs(v-a)<=6&&(by===null||Math.abs(v-a)<Math.abs(by)))by=v-a;}
     return [dx+(bx||0),dy+(by||0)];}
   return [dx,dy];}
 // A box sized by its handle h (Excel's): the point held is the opposite side, or with Ctrl the centre; the side dragged
 // goes to the pointer, and past the point held it turns the box over. keep: Shift (or a picture's corner) keeps the
 // proportions. F and the result are boxes in the object's group: {left, top, w, h, rot, flipH, flipV}.
 function sizeBox(F,h,pt,e,keep){const [hx,hy]=HANDLES[h],centre=e.ctrlKey,cx=F.left+F.w/2,cy=F.top+F.h/2,[lx,ly]=turn(pt.x-cx,pt.y-cy,-F.rot),Lx=lx+F.w/2,Ly=ly+F.h/2;
   const fx=centre?F.w/2:hx===0?F.w:0,fy=centre?F.h/2:hy===0?F.h:0;let dx=hx===.5?null:Lx-fx,dy=hy===.5?null:Ly-fy;
   if(keep&&dx!==null&&dy!==null&&F.w&&F.h){const bw=centre?F.w/2:F.w,bh=centre?F.h/2:F.h,k=Math.max(Math.abs(dx)/bw,Math.abs(dy)/bh);dx=(dx<0?-1:1)*bw*k;dy=(dy<0?-1:1)*bh*k;}
   return spanBox(F,hx,hy,fx,fy,dx,dy,centre);}
 function spanBox(F,hx,hy,fx,fy,dx,dy,centre){const span=(hh,f,dv,size)=>dv===null?[0,size,false]:centre?[f-Math.abs(dv),f+Math.abs(dv),hh===0?dv>0:dv<0]:[Math.min(f,f+dv),Math.max(f,f+dv),hh===0?dv>0:dv<0];
   const [x1,x2,flipX]=span(hx,fx,dx,F.w),[y1,y2,flipY]=span(hy,fy,dy,F.h),w=Math.round(Math.min(10000,x2-x1)),h=Math.round(Math.min(10000,y2-y1));
   // The size is rounded at the side that moves: a side that stays must not move by a fraction, which put the top left of
   // a picture into the column left of its cell.
   const mid=(a,b,size,dv)=>centre?(a+b)/2:dv!==null&&dv<0?b-size/2:a+size/2,[ox,oy]=turn(mid(x1,x2,w,dx)-F.w/2,mid(y1,y2,h,dy)-F.h/2,F.rot);
   return {left:F.left+F.w/2+ox-w/2,top:F.top+F.h/2+oy-h/2,w,h,flipH:flipX!==!!F.flipH,flipV:flipY!==!!F.flipV,sx:F.w?(flipX?-1:1)*(x2-x1)/F.w:1,sy:F.h?(flipY?-1:1)*(y2-y1)/F.h:1};}
 const boxOf=f=>({left:f.left,top:f.top,w:f.w,h:f.h,rot:f.item.rot||0,flipH:!!f.item.flipH,flipV:!!f.item.flipV});
 const inParent=(L,f,pt)=>{const [x,y]=S.mat.apply(S.mat.inv(parentMatrix(L,f)),pt.x,pt.y);return {x,y};};
 // One step of a drag: the objects are put back as they were when it started and then moved, sized, turned or adjusted
 // as far as the pointer is now; connectors whose shapes moved are routed again.
 function dragTo(d,e){const s=sheet(),pt=sheetPoint(e);restore(s,d);const L=C.drawingLayout(s),f=L.get(d.id);if(!f)return;const at={x:pt.x+(d.grab?.x||0)-(d.shift?.x||0),y:pt.y+(d.grab?.y||0)-(d.shift?.y||0)};
   if(d.kind==='move'){let dx=pt.x-d.start.x,dy=pt.y-d.start.y;if(e.shiftKey){if(Math.abs(dx)>Math.abs(dy))dy=0;else dx=0;}[dx,dy]=snapMove(s,L,d.ids,dx,dy,e);
     for(const id of d.ids){const g=L.get(id);if(!g)continue;const b=C.seenBox(g);dx=Math.max(dx,-b.l);dy=Math.max(dy,-b.t);}
     const fz=freezeOf(s),fr=fz.rows,fc=fz.cols,z=zoomFactor(),sy=viewport.scrollTop/z-fz.offY,sx=viewport.scrollLeft/z-fz.offX,fy=L.rowY(fr),fx=L.colX(fc);
     C.placeDrawings(s,L,d.ids.map(id=>{const g=L.get(id),[vx,vy]=S.mat.vector(S.mat.inv(parentMatrix(L,g)),dx,dy);let left=g.left+vx,top=g.top+vy;
       if(!g.parent){if(fr&&sy){const v=top+(g.item.r>=fz.top&&g.item.r<fr?sy:0);top=v<sy+fy?v-sy:v;}if(fc&&sx){const v=left+(g.item.c>=fz.left&&g.item.c<fc?sx:0);left=v<sx+fx?v-sx:v;}}return {id,left,top};}));detachMoving(s,d.ids);}
   else if(d.kind==='rot'){let a=Math.atan2(at.y-f.cy,at.x-f.cx)*180/Math.PI+90;a=e.shiftKey?Math.round(a/15)*15:Math.round(a);const delta=a-f.rot,once=f.parent?L.get(f.parent.id).flipH!==L.get(f.parent.id).flipV:false;
     C.placeDrawings(s,L,d.ids.map(id=>{const g=L.get(id);return {id,left:g.left,top:g.top,rot:((g.item.rot||0)+(once?-delta:delta)+3600)%360};}));}
   else if(d.kind==='adj'){const p=f.item,[x,y]=S.mat.apply(S.mat.inv(f.m),at.x,at.y),all=S.adjustTo(p.shape,f.w,f.h,p.adj||{},d.adj,x,y),base=S.adjustValues(p.shape,{}),adj={};
     for(const [k,v] of Object.entries(all))if(v!==base[k])adj[k]=v;if(Object.keys(adj).length)p.adj=adj;else delete p.adj;}
   else if(d.kind==='end'){const p=f.item,F=boxOf(f),q=inParent(L,f,at),cx=F.left+F.w/2,cy=F.top+F.h/2,[lx,ly]=turn(q.x-cx,q.y-cy,-F.rot),a=[F.flipH?F.w:0,F.flipV?F.h:0],z=[F.flipH?0:F.w,F.flipV?0:F.h],fixed=d.handle==='start'?z:a;
     let mx=lx+F.w/2,my=ly+F.h/2;const hit=siteUnder(e,p.id);showSites(hit);d.link=hit?.best?{id:hit.best.id,site:hit.best.site}:null;
     if(d.link){const t=inParent(L,f,{x:hit.best.x-(d.shift?.x||0),y:hit.best.y-(d.shift?.y||0)}),[ux,uy]=turn(t.x-cx,t.y-cy,-F.rot);mx=ux+F.w/2;my=uy+F.h/2;}
     else if(e.shiftKey){const len=Math.hypot(mx-fixed[0],my-fixed[1]),ang=Math.round(Math.atan2(my-fixed[1],mx-fixed[0])/(Math.PI/4))*Math.PI/4;mx=fixed[0]+len*Math.cos(ang);my=fixed[1]+len*Math.sin(ang);}
     const start=d.handle==='start'?[mx,my]:fixed,end=d.handle==='start'?fixed:[mx,my],x1=Math.min(start[0],end[0]),x2=Math.max(start[0],end[0]),y1=Math.min(start[1],end[1]),y2=Math.max(start[1],end[1]),[ox,oy]=turn((x1+x2)/2-F.w/2,(y1+y2)/2-F.h/2,F.rot);
     const w=Math.min(10000,x2-x1),h=Math.min(10000,y2-y1);C.placeDrawings(s,L,[{id:p.id,left:cx+ox-w/2,top:cy+oy-h/2,w,h,flipH:start[0]>end[0],flipV:start[1]>end[1]}]);
     const k=d.handle==='start'?'from':'to';if(d.link)p[k]=d.link;else delete p[k];}
   else{const picture=kindOf(f.item)==='picture',pf=f.parent?L.get(f.parent.id):null,[sx0,sy0]=HANDLES[d.handle],hx=pf?.flipH?1-sx0:sx0,hy=pf?.flipV?1-sy0:sy0,handle=Object.keys(HANDLES).find(k=>HANDLES[k][0]===hx&&HANDLES[k][1]===hy),corner=hx!==.5&&hy!==.5,b=sizeBox(boxOf(f),handle,inParent(L,f,at),e,e.shiftKey||picture&&corner);
     if(!f.parent&&!((f.item.rot||0)%360)){if(b.left<0){b.w=Math.max(0,b.w+b.left);b.left=0;}if(b.top<0){b.h=Math.max(0,b.h+b.top);b.top=0;}
       if(snapGrid!==e.altKey&&!e.ctrlKey){const {xs,ys}=gridLines(s),q=inParent(L,f,at);if(hx!==.5){const r=b.left+b.w;if(Math.abs(b.left-q.x)<Math.abs(r-q.x)){const to=nearest(b.left,xs);b.w=Math.max(0,r-to);b.left=to;}else b.w=Math.max(0,nearest(r,xs)-b.left);}
         if(hy!==.5){const bt=b.top+b.h;if(Math.abs(b.top-q.y)<Math.abs(bt-q.y)){const to=nearest(b.top,ys);b.h=Math.max(0,bt-to);b.top=to;}else b.h=Math.max(0,nearest(bt,ys)-b.top);}}
       const F0=boxOf(f);if(F0.w)b.sx=(b.sx<0?-1:1)*b.w/F0.w;if(F0.h)b.sy=(b.sy<0?-1:1)*b.h/F0.h;}
     C.placeDrawings(s,L,d.ids.map(id=>{if(id===d.id)return {id,left:b.left,top:b.top,w:b.w,h:b.h,flipH:b.flipH,flipV:b.flipV};
       const g=L.get(id),G=boxOf(g),centre=e.ctrlKey,fx=centre?G.w/2:hx===0?G.w:0,fy=centre?G.h/2:hy===0?G.h:0,hxv=hx*G.w,hyv=hy*G.h,o=spanBox(G,hx,hy,fx,fy,hx===.5?null:(hxv-fx)*b.sx,hy===.5?null:(hyv-fy)*b.sy,centre);
       return {id,left:o.left,top:o.top,w:o.w,h:o.h,flipH:o.flipH,flipV:o.flipV};}));}
   C.rerouteConnectors(s,d.sheet0);}
 function moveShapeDrag(e){const d=shapeDrag;if(!d)return;
   const s=sheet(),pt=d.kind==='draw'||d.kind==='marquee'?panePoint(e):sheetPoint(e);if(!d.moved&&Math.hypot(pt.x-d.start.x,pt.y-d.start.y)*zoomFactor()<3)return;d.moved=true;
   if(d.kind==='draw'){const line=S.isLine(d.item.shape),hit=line?siteUnder(e,null):null;if(line)showSites(hit);const at=hit?.best?{x:hit.best.x,y:hit.best.y}:pt;
     const box=drawnBox(d,at,e.shiftKey&&!hit?.best,e),p=drawnShape(d,box),L=C.drawingLayout({...s,images:undefined,shapes:[p]}),el=shapeElement(s,L.get(p.id),'drawing');el.classList.add('drawing-preview');
     const old=$('pictures').querySelector('.drawing-preview');if(old)old.replaceWith(el);else $('pictures').append(el);stickPictures();return;}
   if(d.kind==='marquee'){d.now=pt;const r=marqueeRect(d);let el=$('marquee');if(!el){el=document.createElement('div');el.id='marquee';el.dataset.freeze=d.pane||'';$('pictures').append(el);}Object.assign(el.style,{left:r.l+ORIGIN+'px',top:r.t+HEAD+'px',width:r.r-r.l+'px',height:r.b-r.t+'px'});stickPictures();return;}
   dragTo(d,e);renderPictures();}
 let edgeTimer=0,edgeEvent=null;
 function edgeScroll(e){const vp=viewport.getBoundingClientRect(),corner=grid.tHead.rows[0].cells[0].getBoundingClientRect(),dy=e.clientY>vp.bottom-20?25:e.clientY<corner.bottom?-25:0,dx=e.clientX>vp.right-20?25:e.clientX<corner.right?-25:0;
   edgeEvent=e;if(!dx&&!dy){clearInterval(edgeTimer);edgeTimer=0;return;}if(!edgeTimer)edgeTimer=setInterval(()=>{const q=edgeEvent,v=viewport.getBoundingClientRect(),k=grid.tHead.rows[0].cells[0].getBoundingClientRect();
     if(!shapeDrag||!q){clearInterval(edgeTimer);edgeTimer=0;return;}viewport.scrollTop+=q.clientY>v.bottom-20?25:q.clientY<k.bottom?-25:0;viewport.scrollLeft+=q.clientX>v.right-20?25:q.clientX<k.right?-25:0;moveShapeDrag(q);},60);}
 document.addEventListener('pointermove',e=>{if(!shapeDrag){if(drawingItem&&S.isLine(drawingItem.shape)&&e.target.closest?.('#viewport'))showSites(siteUnder(e,null));return;}edgeScroll(e);moveShapeDrag(e);});
 // Esc during a drag puts back what was dragged, and draws nothing (Excel).
 document.addEventListener('keydown',e=>{if(e.key!=='Escape'||!shapeDrag)return;e.preventDefault();e.stopImmediatePropagation();const d=shapeDrag;shapeDrag=null;clearInterval(edgeTimer);edgeTimer=0;showSites(null);
   $('pictures').querySelector('.drawing-preview')?.remove();$('marquee')?.remove();if(d.kind==='draw'){endDrawing();say('図形の挿入を取り消しました');focusGrid();return;}if(d.draw0){restore(sheet(),d);renderPictures();}say('操作を取り消しました');focusGrid();},true);
 const marqueeRect=d=>({l:Math.min(d.start.x,d.now.x),t:Math.min(d.start.y,d.now.y),r:Math.max(d.start.x,d.now.x),b:Math.max(d.start.y,d.now.y)});
 document.addEventListener('pointerup',e=>{const d=shapeDrag;if(!d)return;shapeDrag=null;clearInterval(edgeTimer);edgeTimer=0;showSites(null);
   if(d.kind==='draw'){finishDraw(d,e);return;}
   if(d.kind==='marquee'){$('marquee')?.remove();if(!d.moved){objectSelect=false;$('object-select')?.setAttribute('aria-pressed','false');return;}const r=marqueeRect(d),L=lay();
     choose([...L.values()].filter(f=>!f.parent).filter(f=>{const b=C.seenBox(f);return b.l>=r.l&&b.r<=r.r&&b.t>=r.t&&b.b<=r.b;}).map(f=>f.item.id));return;}
   if(!d.moved){if(d.toggleOff){choose(chosen.filter(id=>id!==d.toggleOff));return;}if(d.drill){choose([d.drill]);return;}if(d.alone){choose([d.alone]);return;}if(d.picture)showTab('shape');if(d.again){const at=textOffsetAt(e);if(startTyping()){if(at===null)caretEnd();else shapeEditor.setSelectionRange(at,at);}}focusGrid();return;}
   const s=sheet();
   // Ctrl+drag leaves the objects where they were and puts copies where they were dragged, as in Excel.
   if(d.kind==='move'&&e.ctrlKey){const moved=C.clone({images:s.images,shapes:s.shapes});restore(s,d);const L0=C.drawingLayout(s),f0=L0.get(d.ids[0]),L1=C.drawingLayout({...s,images:moved.images,shapes:moved.shapes}),f1=L1.get(d.ids[0]);
     chosen=[...d.ids];duplicateChosen(f1.cx-f0.cx,f1.cy-f0.cy);return;}
   if(JSON.stringify(d.before.book)!==JSON.stringify(book)){history.push(d.before);if(history.length>100)history.shift();future=[];}render();focusGrid();});
 // Keys while objects are chosen (#shape-editor has the focus).
 function shapeKeydown(e){if(e.isComposing||shapeComposing)return;const cmd=e.ctrlKey||e.metaKey;if(!chosen.length)return;
   // Alt+← / Alt+→ turn the chosen objects 15° (Excel for the web); never the browser's Back, which left the page.
   if(e.altKey&&!cmd&&(e.key==='ArrowLeft'||e.key==='ArrowRight')){e.preventDefault();if(!shapeTyping)rotateBy(e.key==='ArrowRight'?15:-15);return;}
   if(shapeTyping){if(cmd&&!e.altKey&&e.key.toLowerCase()==='z'&&!e.shiftKey){if(shapeEditor.value===typingFrom){e.preventDefault();return;}typingUndone=true;}
     if(cmd&&!e.altKey&&(e.key.toLowerCase()==='y'||e.key.toLowerCase()==='z'&&e.shiftKey)&&!typingUndone){e.preventDefault();return;}const style=cmd&&!e.altKey?{b:'bold',i:'italic',u:'underline'}[e.key.toLowerCase()]:null;
     if(style){e.preventDefault();const a=shapeEditor.selectionStart,z=shapeEditor.selectionEnd;finishTyping();const p=pickedShape();if(p)shapeFormat({[style]:!S.look(p)[style]},chosen,{focus:false});if(startTyping()){shapeEditor.focus({preventScroll:true});shapeEditor.setSelectionRange(a,z);}return;}
     if(e.key==='Escape'){e.preventDefault();finishTyping();focusGrid();}else if(e.key==='Tab'){e.preventDefault();shapeEditor.setRangeText('\t',shapeEditor.selectionStart,shapeEditor.selectionEnd,'end');placeShapeEditor();}return;}
   if(drawingItem&&e.key==='Escape'){e.preventDefault();endDrawing();say('図形の挿入を取り消しました');return;}
   if(e.key==='Delete'||e.key==='Backspace'){e.preventDefault();removeChosen();return;}
   if(e.key==='Escape'){e.preventDefault();closePopup();unpick();return;}
   // Ctrl+Shift+Space chooses every object on the sheet (Excel's shortcut).
   if(cmd&&e.shiftKey&&e.key===' '){e.preventDefault();choose(C.drawings(sheet()).map(p=>p.id));return;}
   if((e.key==='Enter'||e.key==='F2')&&!cmd){e.preventDefault();if(startTyping())caretEnd();return;}
   const arrows={ArrowUp:[0,-1],ArrowDown:[0,1],ArrowLeft:[-1,0],ArrowRight:[1,0]};if(arrows[e.key]&&!cmd&&!e.altKey){e.preventDefault();nudge(...arrows[e.key]);return;}
   if(e.key==='Tab'){e.preventDefault();cycle(e.shiftKey?-1:1);return;}
   if(e.key==='ContextMenu'||e.key==='F10'&&e.shiftKey){e.preventDefault();const f=chosenFrames()[0];if(f){const r=document.querySelector('[data-shape="'+CSS.escape(f.item.id)+'"],[data-picture="'+CSS.escape(f.item.id)+'"],[data-group="'+CSS.escape(f.item.id)+'"]')?.getBoundingClientRect();if(r)openShapeMenu(r.left+r.width/2,r.top+r.height/2);}return;}
   if(cmd){const k=e.key.toLowerCase(),styles={b:'bold',i:'italic',u:'underline'},p=chosenShapes()[0];
     if(k==='z'){e.preventDefault();undo(e.shiftKey);}else if(k==='y'){e.preventDefault();undo(true);}else if(styles[k]){e.preventDefault();if(p)shapeFormat({[styles[k]]:!S.look(p)[styles[k]]});}
     else if(k==='d'){e.preventDefault();duplicateChosen(16,16,'図形を複製しました');}else if(k==='s'){e.preventDefault();openHandoff();}
     else if(k==='a'){e.preventDefault();const L=lay(),f=L.get(chosen[0]),list=f?.parent?f.parent.group:C.drawings(sheet());choose(list.map(q=>q.id));}
     else if(k==='f'||k==='h'){e.preventDefault();unpick();find(k==='h');}}}
 shapeEditor.addEventListener('keydown',shapeKeydown);
 shapeEditor.addEventListener('beforeinput',e=>{if(!shapeTyping){if(startTyping())caretEnd();else e.preventDefault();}});
 shapeEditor.addEventListener('compositionstart',()=>{shapeComposing=true;if(!shapeTyping){if(startTyping())caretEnd();else blockedComposition=true;}});
 shapeEditor.addEventListener('compositionend',()=>{shapeComposing=false;if(blockedComposition){blockedComposition=false;shapeEditor.value=pickedShape()?.text??'';}else placeShapeEditor();});
 shapeEditor.addEventListener('input',()=>{if(!shapeTyping)return;const p=typingFit&&pickedShape();if(p){Object.assign(p,fittedBox(p,shapeEditor.value));renderPictures();}placeShapeEditor();});
 // Copy, cut and paste of chosen objects. Excel takes them from the browser only as a picture (PNG): drawn with their
 // text and effects, turned as they are. The page keeps the objects themselves too, and a paste of that same picture (the
 // same size) puts them back as objects. A single picture goes as its own pixels (an SVG at its size on the sheet), as
 // a picture pasted into Excel is placed at its pixel size (1px = 0.75pt).
 // The width of a text in px in a shape's font, measured on a canvas (shapes.js wrap).
 const measureText=st=>(t,size)=>{measureCtx.font=(st.italic?'italic ':'')+(st.bold?'700 ':'400 ')+size+'pt "'+st.font+'", sans-serif';return measureCtx.measureText(t).width;};
 function shapePng(p){return S.shapePicture(p,S.isLine(p.shape)?'':C.shapeText(book,sheet(),p,renderCache),measureText(S.look(p)));}
 // The picture of several objects: each picture and shape where it is seen, in the box that holds them all.
 function drawingsPng(L,fs){const leaves=[];for(const f of fs)C.eachDrawing({shapes:[f.item]},p=>{if(kindOf(p)!=='group')leaves.push(L.get(p.id));});
   const parts=leaves.map(f=>{if(kindOf(f.item)==='picture'){const pad=1,bw=Math.abs(f.w*Math.cos(f.rot*Math.PI/180))+Math.abs(f.h*Math.sin(f.rot*Math.PI/180)),bh=Math.abs(f.w*Math.sin(f.rot*Math.PI/180))+Math.abs(f.h*Math.cos(f.rot*Math.PI/180));
       return {cx:f.cx,cy:f.cy,w:Math.ceil(bw+2*pad),h:Math.ceil(bh+2*pad),svg:'<svg xmlns="http://www.w3.org/2000/svg" width="'+Math.ceil(bw+2*pad)+'" height="'+Math.ceil(bh+2*pad)+'"><g transform="translate('+(bw/2+pad)+' '+(bh/2+pad)+') rotate('+f.rot+') scale('+(f.flipH?-1:1)+' '+(f.flipV?-1:1)+')"><image href="'+C.esc(pictureUrl(f.item))+'" x="'+(-f.w/2)+'" y="'+(-f.h/2)+'" width="'+f.w+'" height="'+f.h+'" preserveAspectRatio="none"/></g></svg>'};}
     const pic=shapePng({...f.item,rot:f.rot,flipH:f.flipH,flipV:f.flipV});return {cx:f.cx,cy:f.cy,w:pic.w,h:pic.h,svg:pic.svg};});
   const l=Math.min(...parts.map(q=>q.cx-q.w/2)),t=Math.min(...parts.map(q=>q.cy-q.h/2)),W=Math.ceil(Math.max(...parts.map(q=>q.cx+q.w/2))-l),H=Math.ceil(Math.max(...parts.map(q=>q.cy+q.h/2))-t);
   return {w:W,h:H,svg:'<svg xmlns="http://www.w3.org/2000/svg" width="'+W+'" height="'+H+'" viewBox="0 0 '+W+' '+H+'">'+parts.map(q=>'<svg x="'+(q.cx-q.w/2-l)+'" y="'+(q.cy-q.h/2-t)+'"'+q.svg.slice(4)).join('')+'</svg>'};}
 async function copyDrawings(cut=false){const s=sheet(),L=C.drawingLayout(s),fs=chosenFrames(L);if(!fs.length)return;endMarquee();const pictureOnly=fs.length===1&&kindOf(fs[0].item)==='picture'&&!fs[0].rot&&!fs[0].flipH&&!fs[0].flipV;
   shapeClip={items:fs.map(f=>{const c=C.clone(f.item);delete c.r;delete c.c;return {item:c,left:f.cx-f.w/2,top:f.cy-f.h/2,rot:f.rot,flipH:f.flipH,flipV:f.flipV};}),w:0,h:0,local:false,sheet:s.id};
   let blob;if(pictureOnly){const p=fs[0].item,data=assets.get(p.asset);blob=C.isSvg(data)?pngBlob(pictureUrl(p),p.w,p.h):pngBlob(data);const clip=shapeClip;clip.ready=Promise.resolve(blob).then(imageSize).then(z=>{if(z){clip.w=z.w;clip.h=z.h;}});}
   else{const pic=fs.length===1&&kindOf(fs[0].item)==='shape'?shapePng({...fs[0].item,rot:fs[0].rot,flipH:fs[0].flipH,flipV:fs[0].flipV}):drawingsPng(L,fs);shapeClip.w=pic.w;shapeClip.h=pic.h;blob=pngBlob(C.pictureSrc(pic.svg),pic.w,pic.h);}
   try{await navigator.clipboard.write([new ClipboardItem({'image/png':blob})]);}catch(e){shapeClip.local=true;if(pictureOnly){say('画像をこのページの中だけにコピーしました（クリップボードには書けませんでした）');focusGrid();return;}}
   if(cut)removeChosen(pictureOnly?'画像を切り取りました':'図形を切り取りました');else say(pictureOnly?'画像をコピーしました':'図形をコピーしました。このシートやほかのシートで貼り付けられます（Excelには図として貼り付けられます）');focusGrid();}
 // Pasted objects go at the top of the sheet, in front, as they were seen: 10px right and down of the chosen object, else
 // at the active cell. Links to cells outside this sheet become #REF!, connections to what was not copied are dropped.
 function pasteDrawings(){const s=sheet(),L=C.drawingLayout(s),copies=freshCopies(shapeClip.items.map(e=>e.item)),at=chosenFrames(L)[0],boxes=shapeClip.items.map(e=>{const z=C.drawingSize(e.item);return C.boundBox({rot:e.rot},e.left,e.top,z.w,z.h);}),l0=Math.min(...boxes.map(b=>b.l)),t0=Math.min(...boxes.map(b=>b.t));
   const src=shapeClip.sheet&&shapeClip.sheet!==s.id?book.sheets.find(x=>x.id===shapeClip.sheet):null;let baked=false;
   if(src)C.eachDrawing({shapes:copies},p=>{if(kindOf(p)==='shape'&&(p.textLink!==undefined||p.bind)){const t=C.shapeText(book,src,p,renderCache);delete p.textLink;delete p.bind;if(t)p.text=t;else delete p.text;baked=true;}
     else if(kindOf(p)==='picture'&&p.bind){const data=assets.get(p.asset);if(C.isSvg(data)){const id=uid('asset-');assets.set(id,C.boundSvg(book,src,p,data,renderCache));p.asset=id;}delete p.bind;baked=true;}});
   const dx=at?at.cx-at.w/2+10-shapeClip.items[0].left:L.colX(active[1])-l0,dy=at?at.cy-at.h/2+10-shapeClip.items[0].top:L.rowY(active[0])-t0;
   C.eachDrawing({shapes:copies},p=>{if(p.textLink!==undefined&&C.cellRefProblem(s,p.textLink))delete p.textLink;for(const [n,ref] of Object.entries(p.bind||{}))if(C.cellRefProblem(s,ref))p.bind[n]='#REF!';});
   let n=0;C.eachDrawing(s,()=>n++);C.eachDrawing({shapes:copies},()=>n++);if(n>1000){error(Error('1シートに置ける図形は1000個までです'));return;}
   if(!transaction(()=>{const list=C.drawings(s);copies.forEach((p,i)=>{const e=shapeClip.items[i];for(const k of ['rot','flipH','flipV'])delete p[k];if(e.rot)p.rot=Math.round(e.rot*100)/100%360;if(e.flipH)p.flipH=true;if(e.flipV)p.flipV=true;C.anchorAt(s,p,e.left+dx,e.top+dy);list.push(p);});
     C.setDrawings(s,list);C.unlinkMissing(s);}))return;choose(copies.map(p=>p.id));showTab('shape');say(baked?'図形を貼り付けました。別のシートに貼ったので、セルと結んだ文字は、今の文字のまま結び付きを外しました':'図形を貼り付けました');}
 function imageSize(blob){return new Promise(ok=>{const url=URL.createObjectURL(blob),i=new Image();i.onload=()=>{URL.revokeObjectURL(url);ok({w:i.naturalWidth,h:i.naturalHeight});};i.onerror=()=>{URL.revokeObjectURL(url);ok(null);};i.src=url;});}
 // A picture on the clipboard is the copied objects when it has the size of their picture.
 async function pasteImage(image){if(shapeClip){await shapeClip.ready;const size=await imageSize(image);if(size&&size.w===shapeClip.w&&size.h===shapeClip.h){pasteDrawings();return;}}insertPicture(image).catch(error);}
 document.addEventListener('copy',e=>{if(document.activeElement!==shapeEditor||shapeTyping||!chosen.length)return;e.preventDefault();copyDrawings(false);});
 document.addEventListener('cut',e=>{if(document.activeElement!==shapeEditor||shapeTyping||!chosen.length)return;e.preventDefault();copyDrawings(true);});
 document.addEventListener('paste',e=>{if(document.activeElement!==shapeEditor||shapeTyping||modalOpen())return;e.preventDefault();
   const html=e.clipboardData.getData('text/html'),text=e.clipboardData.getData('text/plain'),image=[...e.clipboardData.files].find(f=>PICTURE_TYPE.test(f.type));
   if(image&&isPictureOnly(html,text)){pasteImage(image);return;}if(shapeClip?.local&&!html&&!text.trim()&&!image){pasteDrawings();return;}if(!html&&!text){say(NOTHING_TO_PASTE);return;}unpick();pastePayload(html,text);});
 // グループ化 (Excel's 配置 → グループ化): a group of the chosen objects, taking them apart again, and 再グループ化 of what
 // was taken apart.
 function groupChosen(){if(chosen.length<2){say('グループ化するには、図形を2つ以上選んでください');return;}if(chosenFrames().some(f=>f.parent)){error(Error('選択した図形はグループ化できません。'));return;}const gid=uid('group-');if(transaction(()=>{C.groupDrawings(sheet(),chosen,gid);chosen=[gid];}))choose([gid]);}
 function ungroupChosen(){const L=lay(),own=chosenFrames(L).filter(f=>kindOf(f.item)==='group'),groups=own.length?own:[...new Map(chosenFrames(L).filter(f=>f.parent).map(f=>[f.parent.id,L.get(f.parent.id)])).values()];if(!groups.length){say('グループが選ばれていません');return;}let ids=[];
   if(transaction(()=>{for(const f of groups){const kids=C.ungroupDrawing(sheet(),f.item.id);for(const k of kids)regroups.set(k,{id:f.item.id,ids:kids});ids.push(...kids);}chosen=[...ids];}))choose(ids);}
 function regroupChosen(){const info=chosen.map(id=>regroups.get(id)).find(Boolean);if(!regroupable()){say('再グループ化できる図形がありません');return;}
   if(transaction(()=>{C.groupDrawings(sheet(),info.ids,info.id);chosen=[info.id];}))choose([info.id]);}
 function alignChosen(kind){const need=kind==='horizontal'||kind==='vertical'?3:2;if(chosen.length<need){say((need===3?'整列':'配置')+'するには、図形を'+need+'つ以上選んでください');return;}
   const s=sheet();transaction(()=>{C.alignDrawings(s,chosen,kind);});focusGrid();}
 // コネクタの再接続 (Excel's): each end goes to the site of its shape nearest to the other end.
 function rerouteChosen(){const s=sheet(),L=C.drawingLayout(s),items=chosenShapes(L).filter(p=>p.from||p.to);if(!items.length)return;
   transaction(()=>{for(const p of items){const f=L.get(p.id),endAt=k=>{const at=p[k]&&C.siteOf(L,p[k]);if(at)return at;const [x,y]=S.mat.apply(f.m,k==='from'?0:f.w,k==='from'?0:f.h);return {x,y};};
     for(const [k,o] of [['from','to'],['to','from']])if(p[k]){const other=endAt(o),t=L.get(p[k].id),n=C.sitesOf(t).length;let best=p[k].site,d=Infinity;for(let i=0;i<n;i++){const q=C.siteOf(L,{id:p[k].id,site:i}),dd=Math.hypot(q.x-other.x,q.y-other.y);if(dd<d){d=dd;best=i;}}p[k]={id:p[k].id,site:best};}}});focusGrid();}
 // Menus that open from the ribbon (図形の効果, 配置, グループ化) and the right-click menu of objects: a list of items; an
 // item with a list opens it beside itself (also with →), a gallery shows its pictures. ↑ ↓ move, Esc closes.
 function closePopup(){const m=$('popup-menu');if(m.hidden)return;m.hidden=true;m.replaceChildren();}
 function refocus(){if(!moreSession&&(!document.activeElement||document.activeElement===document.body))focusGrid();}
 function openPopup(x,y,items){const m=$('popup-menu');m.replaceChildren(menuList(items));m.hidden=false;
   m.style.left=Math.max(4,Math.min(x,innerWidth-m.offsetWidth-4))+'px';m.style.top=Math.max(4,Math.min(y,innerHeight-m.offsetHeight-4))+'px';m.querySelector('button:not([disabled])')?.focus({preventScroll:true});}
 function popupBelow(button,items){const r=button.getBoundingClientRect();openPopup(r.left,r.bottom+2,items);}
 function menuList(items){const list=document.createElement('div');list.className='menu-list';list.setAttribute('role','menu');
   const subs=()=>list.querySelectorAll(':scope>.menu-sub>.menu-list');
   for(const it of items){if(it==='-'){list.append(document.createElement('hr'));continue;}
     if(it.gallery){const g=document.createElement('div');g.className='menu-gallery'+(it.className?' '+it.className:'');if(it.title){const h=document.createElement('h4');h.textContent=it.title;g.append(h);}
       for(const c of it.gallery){const b=document.createElement('button');b.type='button';b.title=c.label;b.setAttribute('aria-label',c.label);b.innerHTML=c.icon;b.classList.toggle('checked',!!c.checked);b.onclick=()=>{closePopup();Promise.resolve(c.run()).then(refocus,error);};g.append(b);}
       list.append(g);continue;}
     const b=document.createElement('button');b.type='button';b.setAttribute('role',it.checked===undefined?'menuitem':'menuitemcheckbox');if(it.checked!==undefined)b.setAttribute('aria-checked',String(!!it.checked));
     b.innerHTML='<span class="tick">'+(it.checked?'✓':'')+'</span><span class="label">'+C.esc(it.label)+'</span>'+(it.key?'<kbd>'+C.esc(it.key)+'</kbd>':'')+(it.items?'<span class="more">›</span>':'');b.disabled=!!it.disabled;
     if(it.items){const sub=menuList(it.items),wrap=document.createElement('div');sub.hidden=true;wrap.className='menu-sub';wrap.append(b,sub);
       const open=()=>{for(const o of subs())o.hidden=o!==sub;sub.hidden=false;const br=b.getBoundingClientRect(),w=sub.offsetWidth,h=sub.offsetHeight;let left=br.right,top=br.top-5;
         if(left+w>innerWidth-4)left=Math.max(4,br.left-w);if(top+h>innerHeight-4)top=Math.max(4,innerHeight-4-h);sub.style.left=left+'px';sub.style.top=top+'px';};wrap.addEventListener('pointerenter',()=>{if(!b.disabled)open();});
       b.onclick=it.run?()=>{closePopup();Promise.resolve(it.run()).then(refocus,error);}:()=>{open();sub.querySelector('button:not([disabled])')?.focus({preventScroll:true});};b.addEventListener('keydown',e=>{if(e.key==='ArrowRight'){e.preventDefault();e.stopPropagation();open();sub.querySelector('button:not([disabled])')?.focus({preventScroll:true});}});
       sub.addEventListener('keydown',e=>{if(e.key==='ArrowLeft'){e.preventDefault();e.stopPropagation();sub.hidden=true;b.focus({preventScroll:true});}});list.append(wrap);continue;}
     b.addEventListener('pointerenter',()=>{for(const o of subs())o.hidden=true;});b.onclick=()=>{closePopup();Promise.resolve(it.run()).then(refocus,error);};list.append(b);}
   list.addEventListener('keydown',e=>{const bs=[...list.querySelectorAll(':scope>button:not([disabled]),:scope>.menu-sub>button:not([disabled]),:scope>.menu-gallery>button')],i=bs.indexOf(document.activeElement);
     if(e.key==='ArrowDown'||e.key==='ArrowUp'){e.preventDefault();e.stopPropagation();bs[((i<0?0:i+(e.key==='ArrowDown'?1:-1))%bs.length+bs.length)%bs.length]?.focus({preventScroll:true});}
     else if(e.key==='Escape'){e.preventDefault();e.stopPropagation();closePopup();focusGrid();}});
   return list;}
 document.addEventListener('pointerdown',e=>{if(!$('popup-menu').hidden&&!e.target.closest('#popup-menu'))closePopup();},true);
 // The pictures of the effect galleries: a small rectangle with the effect (shapes.js effectsSvg).
 function effectIcon(s){const item={shape:'rect',w:26,h:18,s:{fill:'#4472c4',line:'none',...s}},id='fx'+Math.random().toString(36).slice(2,9),art=S.shapeSvgBody(item,26,18,id),fx=S.effectsSvg(item,26,18,id);
   return '<svg width="44" height="36" viewBox="-9 -9 44 36" aria-hidden="true"><defs>'+art.defs+fx.defs+'</defs>'+fx.under+'<g id="'+id+'-art"'+fx.art+'>'+art.body+'</g></svg>';}
 const shadowName=v=>v&&(typeof v==='string'?v:v.preset);
 // 図形の効果 (Excel's): 影, 反射, 光彩 and ぼかし, each a gallery of Excel's presets and its options in the pane.
 function effectsMenu(){const st=S.look(chosenShapes()[0]||{shape:'rect'}),set=patch=>()=>shapeFormat(patch),keys=Object.keys(S.SHADOWS);
   const shadows=(title,list)=>({title,gallery:list.map(k=>({label:S.SHADOWS[k].label,icon:effectIcon({shadow:k}),checked:shadowName(st.shadow)===k,run:set({shadow:k})}))});
   const same=(a,b)=>!!a&&!!b&&JSON.stringify(a)===JSON.stringify(b);
   return [{label:'影',items:[{label:'影なし',checked:!st.shadow,run:set({shadow:null})},shadows('外側',keys.slice(0,9)),shadows('内側',keys.slice(9,18)),shadows('透視投影',keys.slice(18)),'-',{label:'影のオプション...',run:()=>openPane('shadow')}]},
     {label:'反射',items:[{label:'反射なし',checked:!st.reflection,run:set({reflection:null})},{title:'反射の種類',gallery:S.REFLECTIONS.map(({label,...r})=>({label,icon:effectIcon({reflection:r}),checked:same(st.reflection,r),run:set({reflection:r})}))},'-',{label:'反射のオプション...',run:()=>openPane('reflection')}]},
     {label:'光彩',items:[{label:'光彩なし',checked:!st.glow,run:set({glow:null})},{title:'光彩の種類',gallery:S.GLOW_SIZES.flatMap(size=>S.GLOW_COLORS.map(([color,name])=>{const g={color,size,transparency:0.6};return {label:'光彩: '+size+' pt; '+name,icon:effectIcon({glow:g}),checked:same(st.glow,g),run:set({glow:g})};}))},'-',{label:'光彩のオプション...',run:()=>openPane('glow')}]},
     {label:'ぼかし',items:[{label:'ぼかしなし',checked:!st.softEdge,run:set({softEdge:null})},{title:'ぼかしのバリエーション',gallery:S.SOFT_EDGES.map(v=>({label:v+' pt',icon:effectIcon({softEdge:v}),checked:st.softEdge===v,run:set({softEdge:v})}))},'-',{label:'ぼかしのオプション...',run:()=>openPane('softEdge')}]}];}
 // Excel's colour palettes (ホーム → フォントの色 / 塗りつぶしの色, 図形の書式 → 図形の塗りつぶし / 図形の枠線, the
 // right-click menu and the format pane): テーマの色 (the Office theme, and the five lighter and darker steps Excel gives
 // each), 標準の色, なし and その他の色 (the browser's picker). The values are Excel's (Microsoft 365, measured): a cell
 // takes the cell value of a theme step, a shape its DrawingML one (lumMod / lumOff), a unit or two apart.
 const THEME_COLORS=[['白、背景 1','dark5',['FFFFFF','F2F2F2','D9D9D9','BFBFBF','A6A6A6','808080'],['FFFFFF','F2F2F2','D9D9D9','BFBFBF','A6A6A6','7F7F7F']],
   ['黒、テキスト 1','light5',['000000','808080','595959','404040','262626','0D0D0D'],['000000','7F7F7F','595959','404040','262626','0D0D0D']],
   ['灰色、背景 2','dark10',['E7E6E6','D0CECE','AEAAAA','757171','3A3838','161616'],['E7E6E6','D0CECE','AFABAB','767171','3B3838','181717']],
   ['ブルーグレー、テキスト 2','mid',['44546A','D6DCE4','ACB9CA','8497B0','333F4F','222B35'],['44546A','D6DCE5','ADB9CA','8497B0','333F50','222A35']],
   ['青、アクセント 1','mid',['4472C4','D9E1F2','B4C6E7','8EA9DB','305496','203764'],['4472C4','DAE3F3','B4C7E7','8FAADC','2F5597','203864']],
   ['オレンジ、アクセント 2','mid',['ED7D31','FCE4D6','F8CBAD','F4B084','C65911','833C0C'],['ED7D31','FBE5D6','F8CBAD','F4B183','C55A11','843C0C']],
   ['灰色、アクセント 3','mid',['A5A5A5','EDEDED','DBDBDB','C9C9C9','7B7B7B','525252'],['A5A5A5','EDEDED','DBDBDB','C9C9C9','7C7C7C','525252']],
   ['ゴールド、アクセント 4','mid',['FFC000','FFF2CC','FFE699','FFD966','BF8F00','806000'],['FFC000','FFF2CC','FFE699','FFD966','BF9000','7F6000']],
   ['青、アクセント 5','mid',['5B9BD5','DDEBF7','BDD7EE','9BC2E6','2F75B5','1F4E78'],['5B9BD5','DEEBF7','BDD7EE','9DC3E6','2E75B6','1F4E79']],
   ['緑、アクセント 6','mid',['70AD47','E2EFDA','C6E0B4','A9D08E','548235','375623'],['70AD47','E2F0D9','C5E0B4','A9D18E','548235','385723']]];
 const THEME_STEPS={dark5:['黒 + 基本色 5%','黒 + 基本色 15%','黒 + 基本色 25%','黒 + 基本色 35%','黒 + 基本色 50%'],light5:['白 + 基本色 50%','白 + 基本色 35%','白 + 基本色 25%','白 + 基本色 15%','白 + 基本色 5%'],
   dark10:['黒 + 基本色 10%','黒 + 基本色 25%','黒 + 基本色 50%','黒 + 基本色 75%','黒 + 基本色 90%'],mid:['白 + 基本色 80%','白 + 基本色 60%','白 + 基本色 40%','黒 + 基本色 25%','黒 + 基本色 50%']};
 const STANDARD_COLORS=[['C00000','濃い赤'],['FF0000','赤'],['FFC000','オレンジ'],['FFFF00','黄'],['92D050','薄い緑'],['00B050','緑'],['00B0F0','薄い青'],['0070C0','青'],['002060','濃い青'],['7030A0','紫']];
 // The colour each split button applies by itself: the last one chosen from its palette (as in Excel; なし is not one).
 const lastColor={font:'#ff0000',fill:'#ffff00',shapeFill:'#4472c4',shapeLine:'#4472c4'};
 function paintBars(){for(const [id,k] of [['font-color','font'],['fill-color','fill'],['shape-fill','shapeFill'],['shape-line','shapeLine']])$(id).querySelector('.bar').style.background=lastColor[k];}
 function remember(key,v){if(v&&v!=='none'){lastColor[key]=v;paintBars();}}
 function paintSwatch(id,color){const el=$(id);el.dataset.color=color||'';el.querySelector('.swatch').style.background=color&&color!=='none'?color:'transparent';}
 // A palette's items. kind 'cell' or 'shape' picks which value of a theme step is applied; apply(colour, options) gets
 // '#rrggbb', 'none' (なし) or null (自動); anchor is where the browser's picker opens for その他の色.
 function paletteItems({kind,apply,none,auto,current,anchor,blank='#000000'}){const col=kind==='shape'?3:2,sw=(hex,label)=>({label,icon:'<span class="swatch" style="background:#'+hex+'"></span>',run:()=>apply('#'+hex.toLowerCase())});
   return [...(auto?[{label:auto,run:()=>apply(null)}]:[]),{title:'テーマの色',className:'swatches',gallery:THEME_COLORS.map(t=>sw(t[col][0],t[0]))},
     {className:'swatches steps',gallery:[1,2,3,4,5].flatMap(i=>THEME_COLORS.map(t=>sw(t[col][i],t[0]+'、'+THEME_STEPS[t[1]][i-1])))},
     {title:'標準の色',className:'swatches',gallery:STANDARD_COLORS.map(([hex,label])=>sw(hex,label))},'-',
     ...(none?[{label:none,run:()=>apply('none')}]:[]),{label:'その他の色...',run:()=>moreColors(/^#[0-9a-f]{6}$/i.test(current||'')?current:blank,apply,anchor)}];}
 // その他の色: the browser's picker. Chrome sends input as the colour is moved in it, and change when it closes, after
 // the click that closed it (which may already have chosen another cell or shape). So each input applies the colour at
 // once, to what the palette was opened for, and all of them are one step to undo.
 let moreSession=null,moreFrame=0;
 function moreColors(current,apply,anchor){const el=$('color-more');el.style.left=Math.round(anchor?.left??innerWidth/2)+'px';el.style.top=Math.round(anchor?.bottom??innerHeight/3)+'px';
   el.value=/^#[0-9a-f]{6}$/i.test(current||'')?current:'#000000';moreSession={apply,started:false,value:el.value};try{el.showPicker();}catch(_){el.click();}}
 function moreApply(final){cancelAnimationFrame(moreFrame);moreFrame=0;const m=moreSession;if(!m)return;const v=$('color-more').value;
   if(v!==m.value){m.value=v;const top=history.at(-1);m.apply(v,{focus:false});const pushed=history.at(-1)!==top;if(m.started){if(pushed)history.pop();}else if(pushed)m.started=true;}
   if(final){if(m.started&&history.length&&JSON.stringify(history.at(-1).book)===JSON.stringify(book))history.pop();moreSession=null;focusGrid();}}
 $('color-more').addEventListener('input',()=>{if(moreSession&&!moreFrame)moreFrame=requestAnimationFrame(()=>moreApply(false));});
 $('color-more').addEventListener('change',()=>moreApply(true));
 const droppedFiles=e=>[...(e.dataTransfer?.items||[])].some(i=>i.kind==='file');
 window.addEventListener('dragover',e=>{if(!droppedFiles(e))return;e.preventDefault();e.dataTransfer.dropEffect=e.target.closest?.('#viewport')?'copy':'none';});
 window.addEventListener('drop',e=>{if(!droppedFiles(e))return;e.preventDefault();const file=[...e.dataTransfer.files].find(f=>/^image\//.test(f.type));if(!file||!e.target.closest?.('#viewport'))return;
   const td=document.elementsFromPoint(e.clientX,e.clientY).find(el=>el.matches?.('#grid td'));if(td){unpick();select([+td.dataset.r,+td.dataset.c],[+td.dataset.r,+td.dataset.c]);}insertPicture(file).catch(error);});
 // A palette below a button, for what is chosen now (a click elsewhere closes it without a change).
 function openPalette(button,options){const r=button.getBoundingClientRect();popupBelow(button,[...paletteItems({...options,anchor:{left:r.left,bottom:r.bottom}}),...(options.extra||[])]);}
 const firstLook=ids=>S.look(chosenShapes(lay(),ids).find(q=>!S.isLine(q.shape))||chosenShapes(lay(),ids)[0]||{shape:'rect'});
 // 図形の枠線 also sets the weight and the dash (Excel's 太さ and 実線/点線).
 function lineItems(ids){const st=firstLook(ids);
   return ['-',{label:'太さ',items:[...$('shape-line-width').options].map(o=>({label:o.textContent,checked:st.lineWidth===+o.value,run:()=>shapeEach(ids,lined({lineWidth:+o.value}))}))},
     {label:'実線/点線',items:[...$('shape-line-dash').options].map(o=>({label:o.textContent,checked:st.lineDash===o.value,run:()=>shapeEach(ids,lined({lineDash:o.value}))}))}];}
 function fillPalette(ids,anchor){return paletteItems({kind:'shape',none:'塗りつぶしなし',blank:'#ffffff',anchor,current:firstLook(ids).fill,apply:(v,opts)=>{remember('shapeFill',v);shapeFormat({fill:v},ids,opts);}});}
 function linePalette(ids,anchor){return [...paletteItems({kind:'shape',none:'枠線なし',anchor,current:firstLook(ids).line,apply:(v,opts)=>{remember('shapeLine',v);shapeFormat({line:v},ids,opts);}}),...lineItems(ids)];}
 // 配置 (Excel's): aligning by the boxes the objects are seen in, spacing three or more evenly, and the snapping of a drag.
 function alignMenu(){const n=chosen.length,a=(label,kind,min)=>({label,run:()=>alignChosen(kind),disabled:n<min});
   return [a('左揃え','left',2),a('左右中央揃え','center',2),a('右揃え','right',2),a('上揃え','top',2),a('上下中央揃え','middle',2),a('下揃え','bottom',2),'-',a('左右に整列','horizontal',3),a('上下に整列','vertical',3),'-',
     {label:'枠線に合わせる',checked:snapGrid,run:()=>{snapGrid=!snapGrid;if(snapGrid)snapShapes=false;say(snapGrid?'図形を動かすと、セルの枠線に合わせます（Alt を押しながらで合わせない）':'枠線に合わせるのをやめました');focusGrid();}},
     {label:'図形に合わせる',checked:snapShapes,run:()=>{snapShapes=!snapShapes;if(snapShapes)snapGrid=false;say(snapShapes?'図形を動かすと、近くの図形の端と中央に合わせます':'図形に合わせるのをやめました');focusGrid();}}];}
 function groupMenu(){const fs=chosenFrames();return [{label:'グループ化',run:groupChosen,disabled:fs.length<2||fs.some(f=>f.parent)},{label:'グループ解除',run:ungroupChosen,disabled:!fs.some(f=>kindOf(f.item)==='group'||f.parent)},{label:'再グループ化',run:regroupChosen,disabled:!regroupable()}];}
 function regroupable(){const L=lay(),info=chosen.map(id=>regroups.get(id)).find(Boolean);return !!info&&!L.has(info.id)&&info.ids.every(id=>L.has(id))&&new Set(info.ids.map(id=>L.get(id).parent)).size===1;}
 // The right-click menu of objects (Excel's, without what the page does not have).
 function openShapeMenu(x,y){const L=lay(),one=pickedShape(),connected=chosenShapes(L).some(p=>p.from||p.to),shapes=chosenShapes(L).length>0,ids=[...chosen],anchor={left:x,bottom:y},boxes=chosenShapes(L).some(p=>!S.isLine(p.shape));
   openPopup(x,y,[...(shapes?[{label:'塗りつぶし',disabled:!boxes,items:fillPalette(ids,anchor)},{label:'枠線',items:linePalette(ids,anchor)},'-']:[]),{label:'切り取り',key:'Ctrl+X',run:()=>copyDrawings(true)},{label:'コピー',key:'Ctrl+C',run:()=>copyDrawings(false)},{label:'貼り付け',key:'Ctrl+V',run:pasteButton},'-',
     // A picture holds no text, so Excel's menu of pictures alone has no テキストの編集.
     ...(shapes?[{label:'テキストの編集',disabled:!one||S.isLine(one.shape)||one.textLink!==undefined,run:()=>{if(startTyping()){shapeEditor.focus({preventScroll:true});caretEnd();}}}]:[]),...(connected?[{label:'コネクタの再接続',run:rerouteChosen}]:[]),
     {label:'グループ化',items:groupMenu()},{label:'最前面へ移動',run:()=>reorder('front'),items:[{label:'最前面へ移動',run:()=>reorder('front')},{label:'前面へ移動',run:()=>reorder('forward')}]},
     {label:'最背面へ移動',run:()=>reorder('back'),items:[{label:'最背面へ移動',run:()=>reorder('back')},{label:'背面へ移動',run:()=>reorder('backward')}]},{label:'配置',items:alignMenu()},'-',
     {label:shapes?'図形の書式設定...':'図の書式設定...',run:()=>openPane(shapes?'fill':'size')}]);}
 // 図形の書式設定 (Excel's pane): the options of the effects and the size of what is chosen, changed as they are typed.
 function openPane(section){const pane=$('shape-pane'),shapes=chosenShapes().length>0;pane.querySelector('h2').textContent=shapes?'図形の書式設定':'図の書式設定';pane.setAttribute('aria-label',shapes?'図形の書式設定':'図の書式設定');if(!shapes)section='size';pane.hidden=false;paintPane();const el=pane.querySelector('[data-section="'+section+'"]');el?.scrollIntoView({block:'nearest'});el?.querySelector('select,input')?.focus({preventScroll:true});}
 function paintPane(){const pane=$('shape-pane');if(pane.hidden||!chosen.length)return;const L=lay(),f=chosenFrames(L)[0],shapes=chosenShapes(L),p=shapes[0],st=S.look(p||{shape:'rect'}),sh=S.shadowOf(st.shadow),r=st.reflection,g=st.glow,pct=v=>Math.round(v*100),
     boxes=shapes.some(q=>!S.isLine(q.shape)),fst=boxes?S.look(shapes.find(q=>!S.isLine(q.shape))):st,ends=shapes.length>0&&shapes.every(q=>S.isLine(q.shape)||q.shape==='arc');
   for(const sec of pane.querySelectorAll('[data-section]'))sec.querySelectorAll('input,select,button').forEach(i=>{i.disabled=sec.dataset.section!=='size'&&!p||sec.dataset.section==='fill'&&!boxes;});
   $('pane-head').disabled=$('pane-tail').disabled=!ends;
   show('pane-fill-kind',fst.fill==='none'?'none':'solid');paintSwatch('pane-fill-color',fst.fill==='none'?null:fst.fill);
   show('pane-line-kind',st.line==='none'?'none':'solid');paintSwatch('pane-line-color',st.line==='none'?null:st.line);show('pane-line-width',st.lineWidth);show('pane-line-dash',st.lineDash);show('pane-head',st.headEnd);show('pane-tail',st.tailEnd);
   show('pane-shadow',shadowName(st.shadow)||'');paintSwatch('pane-shadow-color',sh?.color||'#000000');show('pane-shadow-transparency',sh?pct(sh.transparency):'');show('pane-shadow-size',sh?sh.size:'');
   show('pane-shadow-blur',sh?sh.blur:'');show('pane-shadow-angle',sh?sh.angle:'');show('pane-shadow-distance',sh?sh.distance:'');
   show('pane-reflection',r?String(S.REFLECTIONS.findIndex(q=>q.size===r.size&&q.distance===(r.distance??0)&&q.transparency===(r.transparency??0.5))):'');show('pane-reflection-transparency',r?pct(r.transparency??0.5):'');
   show('pane-reflection-size',r?r.size:'');show('pane-reflection-distance',r?r.distance??0:'');show('pane-reflection-blur',r?r.blur??0:'');
   paintSwatch('pane-glow-color',g?.color||'#4472c4');show('pane-glow-size',g?g.size:'');show('pane-glow-transparency',g?pct(g.transparency??0.6):'');show('pane-soft',st.softEdge||'');
   show('pane-height',(f.h/CM).toFixed(2));show('pane-width',(f.w/CM).toFixed(2));show('pane-rot',Math.round((f.item.rot||0)*100)/100);
   if(chosen.length>1){const fs=chosenFrames(L),looks=shapes.map(q=>S.look(q)),differ=list=>list.some(v=>JSON.stringify(v)!==JSON.stringify(list[0]));
     for(const [id,get] of [['pane-height',q=>(q.h/CM).toFixed(2)],['pane-width',q=>(q.w/CM).toFixed(2)],['pane-rot',q=>Math.round((q.item.rot||0)*100)/100]])if(differ(fs.map(get)))$(id).value='';
     for(const [id,get] of [['pane-line-width',x=>x.lineWidth],['pane-line-dash',x=>x.lineDash],['pane-shadow',x=>x.shadow],['pane-soft',x=>x.softEdge],['pane-glow-size',x=>x.glow?.size],['pane-reflection-size',x=>x.reflection?.size]])if(looks.length>1&&differ(looks.map(get)))$(id).value='';}}
 const num=(id,fallback)=>{const v=parseFloat($(id).value);return Number.isFinite(v)?v:fallback;};
 // Each box of the pane's effects, the effect and its value it sets, kept to what Excel takes (a value past a limit
 // goes to the limit, as in Excel's boxes).
 const clampTo=(v,lo,hi)=>Math.min(hi,Math.max(lo,v));
 const PANE_FIELDS={'pane-shadow-transparency':['shadow','transparency',v=>clampTo(v,0,100)/100],'pane-shadow-size':['shadow','size',v=>clampTo(v,1,200)],'pane-shadow-blur':['shadow','blur',v=>clampTo(v,0,100)],
   'pane-shadow-angle':['shadow','angle',v=>clampTo(Math.round(((v%360)+360)%360*10)/10,0,359.9)],'pane-shadow-distance':['shadow','distance',v=>clampTo(v,0,200)],
   'pane-reflection-transparency':['reflection','transparency',v=>clampTo(v,0,100)/100],'pane-reflection-size':['reflection','size',v=>clampTo(v,1,100)],
   'pane-reflection-distance':['reflection','distance',v=>clampTo(v,0,100)],'pane-reflection-blur':['reflection','blur',v=>clampTo(v,0,100)],
   'pane-glow-size':['glow','size',v=>v>0?clampTo(v,0.5,150):0],'pane-glow-transparency':['glow','transparency',v=>clampTo(v,0,100)/100]};
 // A shape's effect with one value changed (Excel changes only that value of each chosen shape). A shape without the
 // effect gets the one the pane shows, with that value. A shadow keeps the name of its preset and what differs from it.
 function effectWith(p,kind,field,value){const st=S.look(p);
   if(kind==='shadow'){const cur=st.shadow,name=shadowName(cur)||$('pane-shadow').value||'outerBottomRight',base=S.shadowOf(name),o={...(cur&&typeof cur==='object'?cur:{}),preset:name,[field]:value},out={preset:name};
     for(const k of S.SHADOW_FIELDS)if(k!=='preset'&&o[k]!==undefined&&o[k]!==base[k])out[k]=o[k];return {shadow:Object.keys(out).length>1?out:name};}
   if(kind==='reflection'){const r=st.reflection||S.REFLECTIONS[+$('pane-reflection').value||1];return {reflection:{transparency:r.transparency??0.5,size:r.size,distance:r.distance??0,blur:r.blur??0,[field]:value}};}
   if(field==='size'&&!(value>0))return {glow:null};const g=st.glow||{color:$('pane-glow-color').dataset.color||'#4472c4',size:5,transparency:0.6};
   return {glow:{color:g.color,size:g.size,transparency:g.transparency??0.6,[field]:value}};}
 // A format that differs by shape (patchOf gives each its own), as one step to undo.
 function shapeEach(ids,patchOf,{focus=true}={}){const shapes=chosenShapes(lay(),ids);if(!shapes.length)return;if(shapeTyping)finishTyping();
   transaction(()=>{for(const p of shapes){const patch=patchOf(p);if(!patch)continue;const st={...(p.s||{}),...patch};for(const [k,v] of Object.entries(patch))if(v===null||v===undefined)delete st[k];if(Object.keys(st).length)p.s=st;else delete p.s;}});if(focus)focusGrid();}
 // A weight or a dash chosen for a shape without a line gives it a line (Office does), in the colour last chosen.
 const lined=patch=>p=>({...patch,...(S.look(p).line==='none'?{line:lastColor.shapeLine}:{})});
 function paneChange(e){const id=e.target.id,ids=targetOf(e.target).chosen,o={focus:false};if(!ids.length)return;const set=patch=>shapeFormat(patch,ids,o);
   if(id==='pane-height'||id==='pane-width'){sizeTo(id==='pane-height'?'h':'w',e.target.value,ids,o);return;}
   if(id==='pane-rot'){const v=num('pane-rot',0);eachChosen((f,x)=>({...x,rot:((v%360)+360)%360}),ids);return;}
   if(id==='pane-fill-kind'){set({fill:e.target.value==='none'?'none':lastColor.shapeFill});return;}
   if(id==='pane-line-kind'){set({line:e.target.value==='none'?'none':lastColor.shapeLine});return;}
   if(id==='pane-line-width'){const v=num(id,NaN);if(Number.isFinite(v))shapeEach(ids,lined({lineWidth:clampTo(v,0,1584)}),o);return;}
   if(id==='pane-line-dash'){shapeEach(ids,lined({lineDash:e.target.value}),o);return;}
   if(id==='pane-head'||id==='pane-tail'){set({[id==='pane-head'?'headEnd':'tailEnd']:e.target.value});return;}
   if(id==='pane-shadow'){set({shadow:e.target.value||null});return;}
   if(id==='pane-reflection'){const r=e.target.value===''?null:S.REFLECTIONS[+e.target.value];set({reflection:r?{transparency:r.transparency,size:r.size,distance:r.distance,blur:r.blur}:null});return;}
   if(id==='pane-soft'){const v=num('pane-soft',0);set({softEdge:v>0?clampTo(v,0.5,100):null});return;}
   const fld=PANE_FIELDS[id],raw=num(id,NaN);if(fld&&Number.isFinite(raw))shapeEach(ids,p=>effectWith(p,fld[0],fld[1],fld[2](raw)),o);}
 $('shape-pane').addEventListener('change',()=>requestAnimationFrame(()=>{forceShow=true;try{paintPane();}finally{forceShow=false;}}));
 // The colour buttons of the pane open a palette for the chosen shapes; a shadow or glow colour changes only that
 // colour of each (a glow that is not on yet is put on at its smallest size).
 for(const [id,run] of [['pane-fill-color',(ids,a)=>fillPalette(ids,a)],['pane-line-color',(ids,a)=>linePalette(ids,a).filter(it=>it!=='-'&&!it.items)],
     ['pane-shadow-color',(ids,a)=>paletteItems({kind:'shape',anchor:a,current:$('pane-shadow-color').dataset.color,apply:(v,opts)=>{paintSwatch('pane-shadow-color',v);shapeEach(ids,p=>effectWith(p,'shadow','color',v),{focus:false,...opts});}})],
     ['pane-glow-color',(ids,a)=>paletteItems({kind:'shape',anchor:a,current:$('pane-glow-color').dataset.color,apply:(v,opts)=>{paintSwatch('pane-glow-color',v);shapeEach(ids,p=>effectWith(p,'glow','color',v),{focus:false,...opts});}})]])
   $(id).addEventListener('click',e=>{const b=e.currentTarget,r=b.getBoundingClientRect();popupBelow(b,run([...chosen],{left:r.left,bottom:r.bottom}));});
 for(const [pane,ribbon] of [['pane-line-dash','shape-line-dash'],['pane-head','shape-head'],['pane-tail','shape-tail']])$(pane).innerHTML=$(ribbon).innerHTML;
 {const sel=$('pane-shadow');sel.innerHTML='<option value="">なし</option>'+Object.entries(S.SHADOWS).map(([k,v])=>'<option value="'+k+'">'+C.esc(v.label)+'</option>').join('');
  $('pane-reflection').innerHTML='<option value="">なし</option>'+S.REFLECTIONS.map((r,i)=>'<option value="'+i+'">'+C.esc(r.label)+'</option>').join('');}
 $('shape-pane').addEventListener('change',paneChange);$('shape-pane-close').addEventListener('click',()=>{$('shape-pane').hidden=true;focusGrid();});
 $('insert-shape').addEventListener('click',e=>openGallery(e.currentTarget,'insert'));
 $('shape-insert').addEventListener('click',e=>openGallery(e.currentTarget,'insert'));
 $('shape-change').addEventListener('click',e=>openGallery(e.currentTarget,'change'));
 $('shape-effects').addEventListener('click',e=>popupBelow(e.currentTarget,effectsMenu()));
 $('shape-align').addEventListener('click',e=>popupBelow(e.currentTarget,alignMenu()));
 $('shape-group').addEventListener('click',e=>popupBelow(e.currentTarget,groupMenu()));
 $('shape-pane-open').addEventListener('click',()=>openPane(chosenShapes().length?'fill':'size'));
 $('shape-gallery').addEventListener('click',e=>{const b=e.target.closest('[data-gallery]');if(!b||b.disabled)return;const [gi,i]=b.dataset.gallery.split(':').map(Number),item=S.GALLERY[gi][1][i];closeGallery();
   if(galleryMode==='change')changeShape(item);else beginDrawing(item);});
 $('shape-gallery').addEventListener('keydown',e=>{if(e.key==='Escape'){e.preventDefault();closeGallery();focusGrid();}});
 document.addEventListener('pointerdown',e=>{if(!$('shape-gallery').hidden&&!e.target.closest('#shape-gallery,#insert-shape,#shape-insert,#shape-change'))closeGallery();},true);
 const homeKind=t=>t.chosen.length?'shape':'cell',homeLook=t=>t.chosen.length?firstLook(t.chosen):stAt(...t.active);
 $('border-color').addEventListener('click',e=>openPalette(e.currentTarget,{kind:'cell',auto:'自動',current:$('border-color').dataset.color,apply:(v,opts)=>{paintSwatch('border-color',v||'#000000');if(opts?.focus!==false)focusGrid();}}));
 $('font-color').addEventListener('click',()=>format({color:lastColor.font}));$('fill-color').addEventListener('click',()=>format({fill:lastColor.fill}));
 $('font-color-menu').addEventListener('click',e=>{const t=targetNow();openPalette(e.currentTarget,{kind:homeKind(t),auto:'自動',current:homeLook(t).color,apply:(v,opts)=>{remember('font',v);format({color:v},t,opts);}});});
 $('fill-color-menu').addEventListener('click',e=>{const t=targetNow();openPalette(e.currentTarget,{kind:homeKind(t),none:'塗りつぶしなし',blank:'#ffffff',current:homeLook(t).fill,apply:(v,opts)=>{remember('fill',v);format({fill:v},t,opts);}});});
 $('shape-fill').addEventListener('click',()=>shapeFormat({fill:lastColor.shapeFill}));$('shape-line').addEventListener('click',()=>shapeFormat({line:lastColor.shapeLine}));
 $('shape-fill-menu').addEventListener('click',e=>{const b=e.currentTarget,r=b.getBoundingClientRect();popupBelow(b,fillPalette([...chosen],{left:r.left,bottom:r.bottom}));});
 $('shape-line-menu').addEventListener('click',e=>{const b=e.currentTarget,r=b.getBoundingClientRect();popupBelow(b,linePalette([...chosen],{left:r.left,bottom:r.bottom}));});
 paintBars();
 const toTarget=(id,patchOf)=>$(id).addEventListener('change',e=>shapeFormat(patchOf(e.target.value),targetOf(e.target).chosen));
 for(const [id,k] of [['shape-line-width','lineWidth'],['shape-line-dash','lineDash']])$(id).addEventListener('change',e=>shapeEach(targetOf(e.target).chosen,lined({[k]:k==='lineWidth'?+e.target.value:e.target.value})));toTarget('shape-head',v=>({headEnd:v}));toTarget('shape-tail',v=>({tailEnd:v}));
 $('shape-width').addEventListener('change',e=>sizeTo('w',e.target.value,targetOf(e.target).chosen,{focus:false}));$('shape-height').addEventListener('change',e=>sizeTo('h',e.target.value,targetOf(e.target).chosen,{focus:false}));
 // 配置 of Excel: 前面へ移動 ▾ and 背面へ移動 ▾ (the button moves one step), 回転 ▾.
 $('shape-front-menu').addEventListener('click',e=>popupBelow(e.currentTarget,[{label:'前面へ移動',run:()=>reorder('forward')},{label:'最前面へ移動',run:()=>reorder('front')}]));
 $('shape-back-menu').addEventListener('click',e=>popupBelow(e.currentTarget,[{label:'背面へ移動',run:()=>reorder('backward')},{label:'最背面へ移動',run:()=>reorder('back')}]));
 $('shape-rotate').addEventListener('click',e=>popupBelow(e.currentTarget,[{label:'右へ 90 度回転',run:()=>rotateBy(90)},{label:'左へ 90 度回転',run:()=>rotateBy(-90)},{label:'上下反転',run:()=>flip('v')},{label:'左右反転',run:()=>flip('h')},'-',{label:'その他の回転オプション...',run:()=>openPane('size')}]));
 // オブジェクトの選択 (Excel's ホーム → 検索と選択): while it is on, a drag over the sheet chooses the objects inside it.
 document.addEventListener('keydown',e=>{if(e.key==='Escape'&&objectSelect&&!shapeDrag&&!modalOpen()){objectSelect=false;$('object-select').setAttribute('aria-pressed','false');say('準備完了');}});
 $('object-select').addEventListener('click',()=>{objectSelect=!objectSelect;$('object-select').setAttribute('aria-pressed',String(objectSelect));say(objectSelect?'シートの上をドラッグして囲んだ図形を選びます。もう一度押すか、図形のない所をクリックすると終わります':'準備完了');focusGrid();});
 Object.assign(actions,{textbox:()=>beginDrawing(S.GALLERY.flatMap(([,items])=>items).find(i=>i.textbox)),'shape-front':()=>reorder('front'),'shape-back':()=>reorder('back'),
   'shape-forward':()=>reorder('forward'),'shape-backward':()=>reorder('backward'),'shape-rot-right':()=>rotateBy(90),'shape-rot-left':()=>rotateBy(-90),'shape-flip-v':()=>flip('v'),'shape-flip-h':()=>flip('h')});
 {const cellCopy=actions.copy,cellCut=actions.cut;actions.copy=()=>chosen.length?copyDrawings():cellCopy();actions.cut=()=>chosen.length?copyDrawings(true):cellCut();}
 // The state handed to the AI: the whole book with each sheet's view and the pictures in use. It is taken once each time
 // the dialog opens, so that switching between TOON and JSON shows the same state. A view is written inside its sheet
 // (after id, name, rows and cols, to be found), its cells and selection within the sheet as it is now.
 function sheetViewState(s){const v=views.get(s.id)||{},at=p=>[Math.max(0,Math.min(s.rows-1,p[0])),Math.max(0,Math.min(s.cols-1,p[1]))],a=at(v.active||(v.selection?[v.selection.r1,v.selection.c1]:[0,0])),q=v.selection||C.rect(a);
   return {zoom:v.zoom??100,active:a,selection:C.rect(at([q.r1,q.c1]),at([q.r2,q.c2])),scrollTop:Math.max(0,v.scrollTop||0),scrollLeft:Math.max(0,v.scrollLeft||0)};}
 function handoffState(){commit();syncView(true);const state=C.clone(book);delete state.view;state.sheets=state.sheets.map(s=>{const {id,name,rows,cols,...rest}=s;return {id,name,rows,cols,view:sheetViewState(s),...rest};});const used={};for(const s of state.sheets)C.eachDrawing(s,p=>{if(p.asset&&assets.has(p.asset))used[p.asset]=assets.get(p.asset);});if(Object.keys(used).length)state.assets=used;return {schema:'excel-html-state/v1',workbookId:baseline.id,baseRevision:baseline.revision,exportedAt:new Date().toISOString(),workbook:state};}
 let handoff=null;
 // The text in the chosen format (TOON unless JSON is chosen). If it cannot be written, the reason is shown instead.
 function showHandoff(){const format=document.querySelector('input[name="handoff-format"]:checked')?.value??'toon';let text;try{text=C.stateText(handoff,format);}catch(e){$('handoff-text').value='';$('handoff-result').textContent=e.message;return;}$('handoff-text').value=text;$('handoff-result').textContent=text.length>500000?'テキストが大きい（約'+(text.length/1048576).toFixed(1)+'MB）ため、チャットに貼ると途中で切れることがあります。Claude Codeをこのパソコンで動かしているときは、「テキストをコピー」を押してから伝えれば、貼り付けずに渡せます。そうでなければ、「テキストをエクスポート」で保存したファイルを渡してください。':'';}
 function openHandoff(){handoff=handoffState();showHandoff();$('handoff-dialog').showModal();}
 for(const radio of document.querySelectorAll('input[name="handoff-format"]'))radio.onchange=showHandoff;
 $('handoff').onclick=openHandoff;
 $('copy-state').onclick=async()=>{const text=$('handoff-text').value;if(!text)return;try{await navigator.clipboard.writeText(text);}catch(_){$('handoff-text').select();if(!document.execCommand('copy')){$('handoff-result').textContent='コピーできませんでした。テキストを選択してCtrl+Cを押してください。';return;}}savedState=content();$('dirty-state').textContent='編集状態をコピー済み';$('handoff-result').textContent='編集状態をコピーしました';};
 $('download-state').onclick=()=>{const text=$('handoff-text').value;if(!text)return;const blob=new Blob([text],{type:'text/plain;charset=utf-8'}),url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download=book.title.replace(/[\\/:*?"<>|]/g,'_')+'-edits.txt';a.click();setTimeout(()=>URL.revokeObjectURL(url),3000);savedState=content();$('dirty-state').textContent='編集状態を書き出し済み';$('handoff-result').textContent='テキストのダウンロードを開始しました';};
 // The help opens at its beginning (its only button, 閉じる, is at its end and takes the focus).
 $('help-open').onclick=()=>{const d=$('help-dialog');d.showModal();d.scrollTop=0;};window.addEventListener('beforeunload',e=>{if(dirty()||editing||shapeTyping){e.preventDefault();e.returnValue='';}});
 document.addEventListener('keydown',e=>{if((e.ctrlKey||e.metaKey)&&e.key.toLowerCase()==='s'&&!modalOpen()){e.preventDefault();openHandoff();}});
 // A new screen scale (another monitor, the browser's zoom) changes how wide borders are drawn: the rows are laid out again.
 (function watchScale(){const q=matchMedia('(resolution: '+(window.devicePixelRatio||1)+'dppx)');q.addEventListener('change',()=>{render();watchScale();},{once:true});})();
 fitUnsetRows();loadView();render();restoreScroll();focusGrid();
})();
