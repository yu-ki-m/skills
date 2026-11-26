(function(){
 'use strict';
 const C=window.ExcelHTMLCore,$=id=>document.getElementById(id);
 let book=C.validate(JSON.parse($('workbook-data').textContent));
 // Picture bytes are kept out of `book`, so undo snapshots and change checks stay small; stateText() puts them back.
 const assets=new Map(Object.entries(book.assets||{}));delete book.assets;
 let baseline=C.clone(book),savedState=JSON.stringify(book);
 let selected={r1:0,c1:0,r2:0,c2:0},anchor=[0,0],active=[0,0],extent=[0,0],editing=false,composing=false,formulaEditing=false,lineBreakTyped=false;
 let history=[],future=[],drag=null,resize=null,fill=null,clipboardLocal=null,renderCache=new Map(),picked=null,picDrag=null;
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
 const dirty=()=>JSON.stringify(book)!==savedState;
 function message(title,body,{input,confirm=false}={}){const dlg=$('message-dialog');$('message-title').textContent=title;$('message-body').textContent=body;$('message-input').hidden=input===undefined;$('message-input').value=input??'';dlg.showModal();if(input!==undefined){$('message-input').focus();$('message-input').select();}return new Promise(resolve=>{dlg.addEventListener('close',()=>{resolve(dlg.returnValue==='ok'?(input===undefined?true:$('message-input').value):null);focusGrid();},{once:true});});}
 const error=e=>{say(e.message||String(e));void message('操作を完了できません',e.message||String(e));};
 function checkpoint(){return {book:C.clone(book),selected:{...selected},active:[...active],anchor:[...anchor],extent:[...extent]};}
 function syncView(){book.view={...book.view,zoom:book.view?.zoom??100,selection:{...selected},active:[...active],scrollTop:viewport.scrollTop,scrollLeft:viewport.scrollLeft};}
 function transaction(fn){commit();const before=checkpoint();try{fn();const s=sheet();active=[Math.min(s.rows-1,active[0]),Math.min(s.cols-1,active[1])];selected=C.rect([Math.min(s.rows-1,selected.r1),Math.min(s.cols-1,selected.c1)],[Math.min(s.rows-1,selected.r2),Math.min(s.cols-1,selected.c2)]);syncView();C.validate(book,{assetsDetached:true});if(JSON.stringify(before.book)!==JSON.stringify(book)){history.push(before);if(history.length>100)history.shift();future=[];}render();return true;}catch(e){book=before.book;selected=before.selected;active=before.active;anchor=before.anchor;extent=before.extent;render();error(e);return false;}}
 // Undo and redo can change the sheet in view (a sheet added or deleted); the sheet then shown opens with its active cell
 // in view, not where the other sheet was scrolled to.
 function undo(redo=false){commit();const from=redo?future:history,to=redo?history:future;if(!from.length)return;to.push(checkpoint());const state=from.pop(),other=state.book.activeSheet!==book.activeSheet;picked=null;book=state.book;selected=state.selected;active=state.active;anchor=state.anchor;extent=state.extent;render();if(other){viewport.scrollTo(0,0);reveal(...active);}focusGrid();say(redo?'やり直しました':'元に戻しました');}
 function used(s=sheet()){let r2=0,c2=0;for(const a of Object.keys(s.cells)){const [r,c]=C.coord(a);r2=Math.max(r2,r);c2=Math.max(c2,c);}for(const m of s.merges){r2=Math.max(r2,m.r2);c2=Math.max(c2,m.c2);}return {r1:0,c1:0,r2,c2};}
 // Excel's in-cell layout: text that does not fit spills into empty neighbours (gridlines under it vanish);
 // General numbers drop decimals, then go exponential; other numbers that do not fit show ####.
 const measureCtx=document.createElement('canvas').getContext('2d'),measureCache=new Map();
 function textWidth(text,st){const font=(st.italic?'italic ':'')+(st.bold?'700 ':'400 ')+st.size+'pt "'+st.font+'", sans-serif',key=font+'\u0000'+text;let w=measureCache.get(key);if(w===undefined){measureCtx.font=font;w=Math.max(0,...String(text).split('\n').map(l=>measureCtx.measureText(l).width));if(measureCache.size>20000)measureCache.clear();measureCache.set(key,w);}return w;}
 function fitNumber(value,st,avail){
   const label=C.display(value,st.numFmt);if(textWidth(label,st)<=avail)return label;
   if(st.numFmt==='General'){for(let p=10;p>=1;p--){const t=String(Number(value.toPrecision(p)));if(!/e/i.test(t)&&textWidth(t,st)<=avail)return t;}for(let p=6;p>=1;p--){const t=value.toExponential(p-1).toUpperCase().replace(/E([+-])(\d)$/,'E$10$2').replace(/\.?0+E/,'E');if(textWidth(t,st)<=avail)return t;}}
   return '#'.repeat(Math.max(1,Math.floor(avail/Math.max(1,textWidth('#',st)))));
 }
 function layoutRow(s,info){
   for(let c=0;c<info.length;c++){const x=info[c];if(!x||x.merged||!x.label)continue;
     const avail=C.width(s,c)-6-x.st.indent*9;
     if(typeof x.value==='number'){const t=fitNumber(x.value,x.st,avail);if(t!==x.label)x.span.textContent=t;continue;}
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
 function joinBorders(td,st,q,edges,own){own.set(td,{right:st.borderRight!=='none',bottom:st.borderBottom!=='none'});
   const hand=(side,list,key,prop)=>{let all=true;for(const a of list){const n=edges.get(a);if(!n){all=false;continue;}const o=own.get(n);if(!o[key]){n.style[prop]=st[side];o[key]=true;}}return all;};
   if(st.borderLeft!=='none'&&q.c1>0&&hand('borderLeft',Array.from({length:q.r2-q.r1+1},(_,i)=>C.addr(q.r1+i,q.c1-1)),'right','borderRight'))td.style.borderLeft='';
   if(st.borderTop!=='none'&&q.r1>0&&hand('borderTop',Array.from({length:q.c2-q.c1+1},(_,i)=>C.addr(q.r1-1,q.c1+i)),'bottom','borderBottom'))td.style.borderTop='';}
 function render(){
   renderCache=new Map();const s=sheet();document.title=book.title;$('book-title').value=book.title;
   const frag=document.createDocumentFragment(),cols=document.createElement('colgroup');let cg='<col style="width:42px">';for(let c=0;c<s.cols;c++)cg+='<col style="width:'+C.width(s,c)+'px">';cols.innerHTML=cg;frag.append(cols);
   const thead=document.createElement('thead'),header=document.createElement('tr');header.innerHTML='<th class="corner" data-corner="true" aria-label="すべて選択">◢</th>';
   let left=42;for(let c=0;c<s.cols;c++){const th=document.createElement('th');th.scope='col';th.dataset.col=c;th.setAttribute('aria-label',C.colName(c)+'列');th.innerHTML=C.colName(c)+'<span class="col-resize" data-resize-col="'+c+'"></span>';if(c<(s.freeze?.cols||0)){th.style.left=left+'px';th.style.zIndex='18';}left+=C.width(s,c);header.append(th);}thead.append(header);frag.append(thead);
   const body=document.createElement('tbody');let top=24;const mergeMap=new Map(),edges=new Map(),own=new Map();for(const m of s.merges)C.each(m,(r,c)=>mergeMap.set(C.addr(r,c),m));
   for(let r=0;r<s.rows;r++){const tr=document.createElement('tr');tr.style.height=C.height(s,r)+'px';const rh=document.createElement('th');rh.className='row-head';rh.dataset.row=r;rh.scope='row';rh.setAttribute('aria-label',(r+1)+'行');rh.innerHTML=(r+1)+'<span class="row-resize" data-resize-row="'+r+'"></span>';if(r<(s.freeze?.rows||0)){rh.style.top=top+'px';rh.style.zIndex='18';}tr.append(rh);left=42;
     const rowInfo=[];
     for(let c=0;c<s.cols;c++){const a=C.addr(r,c),m=mergeMap.get(a),cw=C.width(s,c);if(m&&(m.r1!==r||m.c1!==c)){rowInfo[c]={merged:true};left+=cw;continue;}
       const cell=C.get(s,r,c),st=stAt(r,c),value=valueAt(r,c),label=C.display(value,st.numFmt),td=document.createElement('td');td.dataset.r=r;td.dataset.c=c;td.id='cell-'+a;td.setAttribute('role','gridcell');td.setAttribute('aria-label',a+(label?' '+label:''));td.title=cell.t==='f'?cell.f:label;
       td.style.cssText=C.css(st,value);const q=m||{r1:r,c1:c,r2:r,c2:c};C.each(q,(rr,cc)=>edges.set(C.addr(rr,cc),td));joinBorders(td,st,q,edges,own);let hh=C.height(s,r);if(m){td.rowSpan=m.r2-r+1;td.colSpan=m.c2-c+1;hh=0;for(let rr=r;rr<=m.r2;rr++)hh+=C.height(s,rr);}
       const div=document.createElement('div');div.style.height=(hh-1)+'px';div.style.justifyContent=st.valign==='top'?'flex-start':st.valign==='middle'?'center':'flex-end';const text=document.createElement('span');text.className='cell-text';text.textContent=shownText(label,st);if(st.wrap){text.style.whiteSpace='pre-wrap';text.style.overflowWrap='anywhere';}else text.style.whiteSpace='pre';div.append(text);td.append(div);rowInfo[c]={td,span:text,label:text.textContent,value,st,merged:!!m,frozen:c<(s.freeze?.cols||0),empty:cell.t!=='f'&&(cell.v===''||cell.v==null)};
       const fr=r<(s.freeze?.rows||0),fc=c<(s.freeze?.cols||0);if(fr||fc){td.style.position='sticky';td.style.zIndex=fr&&fc?'6':'4';if(st.fill==='none')td.style.backgroundColor='#fff';if(fr)td.style.top=top+'px';if(fc)td.style.left=left+'px';}if(cell.link)td.dataset.link=cell.link;tr.append(td);left+=cw;
     }layoutRow(s,rowInfo);body.append(tr);top+=C.height(s,r);
   }frag.append(body);grid.replaceChildren(frag);grid.style.width=(42+s.colWidths.reduce((_,v)=>_,0)+Array.from({length:s.cols},(_,c)=>C.width(s,c)).reduce((a,b)=>a+b,0))+'px';grid.classList.toggle('no-grid',s.gridlines===false);renderPictures();
   $('sheet-tabs').replaceChildren();for(const sh of book.sheets){const b=document.createElement('button');b.textContent=sh.name;b.dataset.sheet=sh.id;b.setAttribute('role','tab');b.setAttribute('aria-selected',String(sh.id===s.id));b.classList.toggle('active',sh.id===s.id);$('sheet-tabs').append(b);}
   $('sheet-surface').style.zoom=(book.view?.zoom??100)/100;$('zoom').value=book.view?.zoom??100;$('zoom-label').textContent=(book.view?.zoom??100)+'%';
   const clamp=p=>[Math.max(0,Math.min(s.rows-1,p[0])),Math.max(0,Math.min(s.cols-1,p[1]))];active=clamp(active);anchor=clamp(anchor);selected=C.selectionArea(s,C.rect(clamp([selected.r1,selected.c1]),clamp([selected.r2,selected.c2])));paintSelection();
   document.querySelectorAll('[data-action="undo"]').forEach(b=>b.disabled=!history.length);document.querySelectorAll('[data-action="redo"]').forEach(b=>b.disabled=!future.length);
   $('dirty-state').textContent=dirty()?'編集あり · AIへ書き出し':'書き出し済み / 元の状態';
 }
 function cellElement(r,c){const m=C.mergeAt(sheet(),r,c);return $('cell-'+C.addr(m?m.r1:r,m?m.c1:c));}
 // Places el over the rows and columns of q, measured on their headers (which stay with frozen cells): a corner cell
 // hidden in a merged cell would put the edge at that merged cell's edge, outside q when q holds only part of it.
 function positionRect(el,q){const head=sel=>grid.querySelector(sel)?.getBoundingClientRect(),l=head('th[data-col="'+q.c1+'"]'),r=head('th[data-col="'+q.c2+'"]'),t=head('th[data-row="'+q.r1+'"]'),b=head('th[data-row="'+q.r2+'"]');if(!l||!r||!t||!b)return;const sr=$('sheet-surface').getBoundingClientRect(),z=(book.view?.zoom??100)/100;Object.assign(el.style,{left:(l.left-sr.left)/z+'px',top:(t.top-sr.top)/z+'px',width:(r.right-l.left)/z+'px',height:(b.bottom-t.top)/z+'px'});}
 function paintSelection(){
   grid.querySelectorAll('.selected-cell,.active-cell,.selected-head').forEach(el=>el.classList.remove('selected-cell','active-cell','selected-head'));
   C.each(selected,(r,c)=>{const el=cellElement(r,c);if(el)el.classList.add('selected-cell');});cellElement(...active)?.classList.add('active-cell');
   grid.querySelectorAll('[data-col]').forEach(el=>el.classList.toggle('selected-head',+el.dataset.col>=selected.c1&&+el.dataset.col<=selected.c2));grid.querySelectorAll('[data-row]').forEach(el=>el.classList.toggle('selected-head',+el.dataset.row>=selected.r1&&+el.dataset.row<=selected.r2));
   $('name-box').value=C.same(selected,C.rect(active))?C.addr(...active):C.addr(selected.r1,selected.c1)+':'+C.addr(selected.r2,selected.c2);$('formula').value=C.raw(C.get(sheet(),...active));
   // A cell aligned 標準 with an indent is drawn, copied and saved aligned left, and Excel makes such a cell 左揃え; the
   // ribbon shows it so too, which makes choosing 標準 there a change that takes the indent away.
   const st=stAt(...active);$('font').value=st.font;$('font-size').value=st.size;$('font-color').value=st.color;$('fill-color').value=st.fill==='none'?'#ffffff':st.fill;$('align').value=st.align==='general'&&st.indent>0?'left':st.align;$('valign').value=st.valign;$('number-format').value=st.numFmt;$('column-width').value=C.width(sheet(),active[1]);$('row-height').value=C.height(sheet(),active[0]);
   document.querySelectorAll('[data-style]').forEach(b=>b.setAttribute('aria-pressed',String(!!st[b.dataset.style])));
   const nums=[];let count=0;C.each(selected,(r,c)=>{const v=valueAt(r,c);if(v!=='')count++;if(typeof v==='number')nums.push(v);});$('stats').textContent=nums.length?'平均: '+C.display(nums.reduce((a,b)=>a+b,0)/nums.length)+'　データの個数: '+count+'　合計: '+C.display(nums.reduce((a,b)=>a+b,0)):count?'データの個数: '+count:'';
   $('selection-size').textContent=(selected.r2-selected.r1+1)+'行 × '+(selected.c2-selected.c1+1)+'列';positionRect($('selection'),selected);if(!editing){editor.hidden=false;editor.value='';editor.style.opacity='0';editor.style.pointerEvents='none';positionRect(editor,C.expanded(sheet(),C.rect(active)));}
    if(pickedShape())paintPicked();
 }
 // A dialog that holds the page until it is closed. The find dialog is not one: as Excel's, it stays open while cells are
 // chosen, edited, copied and pasted.
 function modalOpen(){return !!document.querySelector('dialog[open]:not(#find-dialog)');}
 function focusGrid(){if(!modalOpen()&&!editing){if(pickedShape())$('shape-editor').focus({preventScroll:true});else editor.focus({preventScroll:true});}}
 function select(a,b=a,{focus=true,scroll=false}={}){commit();if(picked){picked=null;renderPictures();}const s=sheet();a=[Math.min(s.rows-1,Math.max(0,a[0])),Math.min(s.cols-1,Math.max(0,a[1]))];b=[Math.min(s.rows-1,Math.max(0,b[0])),Math.min(s.cols-1,Math.max(0,b[1]))];anchor=a;extent=b;const m=C.mergeAt(s,...a);active=m?[m.r1,m.c1]:a;selected=C.selectionArea(s,C.rect(a,b));paintSelection();if(scroll)reveal(...extent);if(focus)focusGrid();}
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
 function begin(value,selectAll=false){if(editing)return;editing=true;formulaEditing=false;editor.hidden=false;editor.style.opacity='1';editor.style.pointerEvents='auto';placeEditor();const st=stAt(...active);Object.assign(editor.style,{fontFamily:st.font,fontSize:st.size+'pt',fontWeight:st.bold?'700':'400',fontStyle:st.italic?'italic':'normal',color:st.color,textAlign:st.align==='general'?'left':st.align,backgroundColor:st.fill==='none'?'#ffffff':st.fill});editor.value=value===undefined?C.raw(C.get(sheet(),...active)):value;editor.focus({preventScroll:true});if(selectAll)editor.select();else editor.setSelectionRange(editor.value.length,editor.value.length);fitEditor();say('編集　Enterで確定 / Escで取消');}
 function fitEditor(){positionRect(editor,C.expanded(sheet(),C.rect(active)));if(!editor.value.includes('\n'))return;const h=parseFloat(editor.style.height)||0,k=h/(editor.offsetHeight||h||1),need=(editor.scrollHeight+editor.offsetHeight-editor.clientHeight+2)*k;if(need>h)editor.style.height=Math.ceil(need)+'px';}
 function commit(cancel=false){if(shapeTyping)finishTyping();if(formulaEditing==='shape'){formulaEditing=false;if(cancel)paintSelection();else linkShape($('formula').value);return;}if(!editing&&!formulaEditing)return;const input=formulaEditing?$('formula').value:editor.value,broke=lineBreakTyped;lineBreakTyped=false;editing=false;formulaEditing=false;editor.style.opacity='0';editor.style.pointerEvents='none';if(!cancel&&input!==C.raw(C.get(sheet(),...active)).replace(/\r\n?/g,'\n')){const before=checkpoint(),s=sheet(),[r,c]=active,grow=broke&&input.includes('\n');s.cells[C.addr(r,c)]=C.infer(input,{...C.get(s,r,c),s:grow?{...stAt(r,c),wrap:true}:stAt(r,c)});history.push(before);future=[];render();if(grow&&!C.mergeAt(s,r,c)&&growRow(r,c))render();}else paintSelection();say(cancel?'編集を取り消しました':'準備完了');}
 function growRow(r,c){const span=cellElement(r,c)?.querySelector('.cell-text'),box=span?.parentElement;if(!span||!box.clientHeight)return false;const s=sheet(),h=C.height(s,r),need=Math.min(C.SIZE_LIMITS.rowHeight[1],Math.ceil(span.scrollHeight*(h-1)/box.clientHeight)+3);if(need<=h)return false;s.rowHeights[r]=need;return true;}
 function format(patch){if(pickedShape()){shapeFormat(patch);return;}transaction(()=>C.each(selected,(r,c)=>{const cell=C.clone(C.get(sheet(),r,c));cell.s={...cell.s,...patch};sheet().cells[C.addr(r,c)]=cell;}));focusGrid();}
 // Like Excel, the values of a selection that holds only part of a merged cell are not cleared (nor cut).
 const MERGE_PART='この操作は結合したセルには行えません。';
 function clear(){if(C.splitsMerge(sheet(),selected)){error(Error(MERGE_PART));return false;}transaction(()=>C.each(selected,(r,c)=>{const cell=C.get(sheet(),r,c);sheet().cells[C.addr(r,c)]={t:'s',v:'',...(cell.s?{s:C.clone(cell.s)}:{})};}));focusGrid();return true;}
 async function merge(){commit();const s=sheet(),q={...selected};if(s.merges.some(m=>C.overlap(m,q))){transaction(()=>{s.merges=s.merges.filter(m=>!C.overlap(m,q));});return;}if(q.r1===q.r2&&q.c1===q.c2)return;
   let other=false;C.each(q,(r,c)=>{if(r===q.r1&&c===q.c1)return;const v=C.get(s,r,c);if(v.t==='f'||v.v!=='')other=true;});if(other&&!await message('セルを結合','左上以外のセルの内容は削除されます。結合しますか？',{confirm:true}))return;
   transaction(()=>{C.each(q,(r,c)=>{if(r!==q.r1||c!==q.c1){const old=C.get(s,r,c);s.cells[C.addr(r,c)]={t:'s',v:'',s:old.s||{}};}});s.merges.push(q);active=[q.r1,q.c1];});focusGrid();
 }
 function payload(){commit();return C.clipboard(book,sheet(),selected);}
 async function writeClipboard(p){
   try{await navigator.clipboard.write([new ClipboardItem({'text/html':new Blob([p.html],{type:'text/html'}),'text/plain':new Blob([p.text],{type:'text/plain'})})]);return true;}catch(_){
     let done=false;const handler=e=>{if(e.clipboardData){e.clipboardData.setData('text/html',p.html);e.clipboardData.setData('text/plain',p.text);e.preventDefault();done=true;}};
     document.addEventListener('copy',handler,{capture:true,once:true});const ok=document.execCommand('copy');document.removeEventListener('copy',handler,true);if(ok&&done)return true;throw Error('ブラウザーが書式付きコピーを許可しませんでした。シートをクリックしてCtrl+Cを使ってください。');
   }
 }
 async function copy(){const p=payload();try{await writeClipboard(p);clipboardLocal=p;$('selection').classList.add('copying');say('選択範囲をコピーしました。Excelで左上のセルを選んでCtrl+V。');}catch(e){error(e);}focusGrid();}
 async function copyMarkdown(){commit();const md=C.markdown(book,sheet(),selected);if(md.empty){say('選択範囲に値がありません');focusGrid();return;}try{await writeText(md.text);$('selection').classList.remove('copying');say('選択範囲を Markdown の表としてコピーしました（'+md.rows+'行 × '+md.cols+'列、1行目が見出し）');}catch(e){error(e);}focusGrid();}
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
       const st=C.styleFromDecls(decls);if(wraps(td,'b,strong'))st.bold=true;if(wraps(td,'i,em'))st.italic=true;if(wraps(td,'u'))st.underline=true;if(wraps(td,'s,strike,del'))st.strike=true;
       const raw=textOf(td),text=raw==='　'&&td.getAttribute('x:str')===null?'':raw,xnum=td.getAttribute('x:num'),xstr=td.getAttribute('x:str'),xbool=td.getAttribute('x:bool'),xfmla=td.getAttribute('x:fmla');let cell;
       if(xnum!==null&&xnum.trim()!==''&&Number.isFinite(+xnum))cell={t:'n',v:+xnum};
       else if(xbool!==null&&/^(true|false)$/i.test(xbool))cell={t:'b',v:/^true$/i.test(xbool)};
       else if(xstr!==null)cell={t:'s',v:xstr!==''?xstr.replace(/^'/,''):text};
       else if(st.numFmt==='@')cell={t:'s',v:text};
       else{const n=st.numFmt&&st.numFmt!=='General'?C.valueFromDisplay(text,st.numFmt):null;cell=n!==null?{t:'n',v:n}:C.infer(text);if(cell.t==='f'||text.startsWith("'"))cell={t:'s',v:text};}
       if(xfmla&&xfmla.startsWith('=')){cell={t:'f',f:xfmla};formulas=true;}
       cell.s=st;const link=td.querySelector('a[href]')?.getAttribute('href');if(/^https?:\/\//i.test(link||''))cell.link=link;data.cells[C.addr(r,c)]=cell;
       if((rs>1||cs>1)&&!overflow){const m={r1:r,c1:c,r2:r+rs-1,c2:c+cs-1};data.merges.push(m);C.each(m,(rr,cc)=>occupied.add(C.addr(rr,cc)));}
       data.rows=Math.max(data.rows,r+rs);c+=cs;data.cols=Math.max(data.cols,c);
     }r++;}
   if(formulas)data.source={book:'clipboard',sheet:'',r:0,c:0};
   return data;
 }
 function pastePayload(html,text){commit();let data;try{data=html?importHTML(html):null;if(!data){const rows=C.parseTSV(text),cols=Math.max(...rows.map(r=>r.length));data={version:1,rows:rows.length,cols,cells:{},merges:[]};rows.forEach((row,r)=>row.forEach((v,c)=>{data.cells[C.addr(r,c)]=C.infer(v);}));}
     if(data.rows===1&&data.cols===1&&(selected.r1!==selected.r2||selected.c1!==selected.c2)&&!sheet().merges.some(m=>C.overlap(m,selected))){const one=data.cells.A1;transaction(()=>C.each(selected,(r,c)=>{const cell=C.clone(one);if(cell.t==='f'&&data.source)cell.f=C.shiftFormula(cell.f,r-data.source.r,c-data.source.c);sheet().cells[C.addr(r,c)]=cell;}));}
     else transaction(()=>{selected=C.paste(sheet(),data,selected.r1,selected.c1);active=[selected.r1,selected.c1];anchor=[...active];});
     say(data.source?'貼り付けました':'貼り付けました。Excelなど外部からの値は、コピー元に表示されていた値になります。');focusGrid();
   }catch(e){error(e);}
 }
 async function pasteButton(){let html='',text='',image=null;try{const items=await navigator.clipboard.read();for(const item of items){if(item.types.includes('text/html'))html=await(await item.getType('text/html')).text();if(item.types.includes('text/plain'))text=await(await item.getType('text/plain')).text();const t=item.types.find(t=>PICTURE_TYPE.test(t));if(t&&!image)image=await item.getType(t);}if(!html&&!text&&!image)throw Error('貼り付ける内容がありません');}catch(_){say('貼り付け先を選んでCtrl+Vを押してください。ブラウザーの読み取り許可が必要です。');focusGrid();return;}if(image&&isPictureOnly(html,text)){pasteImage(image);return;}if(pickedShape())unpick();pastePayload(html,text);}
 // Shift+arrow (extend) moves the edge of the selection by one cell, as in Excel. While the moving end is in the rows or
 // columns a merged cell has widened the selection to, one step leaves the selection as it is; the end then goes on until
 // the selection changes or it reaches the sheet's edge (a step past the edge, as PageDown or PageUp near it takes, stops
 // at the edge), so a press never stops at the hidden cells of a merged cell.
 function move(dr,dc,extend=false){commit();const s=sheet(),start=extend?extent:active,m=C.mergeAt(s,...start);let dest=[start[0]+dr,start[1]+dc];if(m&&!extend){if(dr>0)dest[0]=m.r2+1;if(dc>0)dest[1]=m.c2+1;}if(extend){const edge=([r,c])=>[Math.max(0,Math.min(s.rows-1,r)),Math.max(0,Math.min(s.cols-1,c))];dest=edge(dest);for(let next=edge([dest[0]+dr,dest[1]+dc]);(next[0]!==dest[0]||next[1]!==dest[1])&&C.same(C.selectionArea(s,C.rect(anchor,dest)),selected);next=edge([dest[0]+dr,dest[1]+dc]))dest=next;}select(extend?anchor:dest,dest,{scroll:true});}
 function advance(key,reverse=false){commit();const q=selected,m=C.mergeAt(sheet(),...active);if((q.r1!==q.r2||q.c1!==q.c2)&&!(m&&C.same(m,q))){let [r,c]=active;const step=reverse?-1:1;for(let i=0;i<(q.r2-q.r1+1)*(q.c2-q.c1+1);i++){if(key==='Enter'){r+=step;if(r>q.r2){r=q.r1;c++;}if(r<q.r1){r=q.r2;c--;}if(c>q.c2)c=q.c1;if(c<q.c1)c=q.c2;}else{c+=step;if(c>q.c2){c=q.c1;r++;}if(c<q.c1){c=q.c2;r--;}if(r>q.r2)r=q.r1;if(r<q.r1)r=q.r2;}const merge=C.mergeAt(sheet(),r,c);if(!merge||merge.r1===r&&merge.c1===c)break;}active=[r,c];paintSelection();reveal(r,c);focusGrid();return;}move(key==='Enter'?(reverse?-1:1):0,key==='Tab'?(reverse?-1:1):0);}
 function keydown(e){if(composing||e.isComposing)return;const cmd=e.ctrlKey||e.metaKey;
    if(pickedShape()){shapeKeydown(e);return;}if(drawingItem&&e.key==='Escape'){e.preventDefault();endDrawing();say('図形の挿入を取り消しました');return;}
   if(editing){if(e.key==='Escape'){e.preventDefault();commit(true);focusGrid();}else if(e.key==='Enter'&&e.altKey){e.preventDefault();editor.setRangeText('\n',editor.selectionStart,editor.selectionEnd,'end');lineBreakTyped=true;$('formula').value=editor.value;fitEditor();}else if(e.key==='Enter'||e.key==='Tab'){e.preventDefault();advance(e.key,e.shiftKey);}return;}
   if(picked){if(e.key==='Delete'||e.key==='Backspace'){e.preventDefault();removePicture(picked);return;}if(e.key==='Escape'){picked=null;renderPictures();return;}if(!cmd&&!['Shift','Control','Alt','Meta'].includes(e.key)){picked=null;renderPictures();}}
   if(cmd&&['c','v','x'].includes(e.key.toLowerCase()))return;
   if(cmd){const k=e.key.toLowerCase();if(['z','y','b','i','u','a','s','f','h','d','r'].includes(k))e.preventDefault();switch(k){case 'z':undo(e.shiftKey);return;case 'y':undo(true);return;case 'b':format({bold:!stAt(...active).bold});return;case 'i':format({italic:!stAt(...active).italic});return;case 'u':format({underline:!stAt(...active).underline});return;case 'a':{const u=used();select([0,0],C.same(selected,u)?[sheet().rows-1,sheet().cols-1]:[u.r2,u.c2]);return;}case 's':openHandoff();return;case 'f':find(false);return;case 'h':find(true);return;case 'd':fillSelection('down');return;case 'r':fillSelection('right');return;}
   }
   const arrows={ArrowUp:[-1,0],ArrowDown:[1,0],ArrowLeft:[0,-1],ArrowRight:[0,1]};if(arrows[e.key]){e.preventDefault();const [dr,dc]=arrows[e.key];if(cmd){const s=sheet();let [r,c]=active;const nonempty=(rr,cc)=>C.raw(C.get(s,rr,cc))!=='';const nr=r+dr,nc=c+dc,filled=nr>=0&&nc>=0&&nr<s.rows&&nc<s.cols&&nonempty(r,c)&&nonempty(nr,nc);while(r+dr>=0&&c+dc>=0&&r+dr<s.rows&&c+dc<s.cols){if(filled&&!nonempty(r+dr,c+dc))break;r+=dr;c+=dc;if(!filled&&nonempty(r,c))break;}select(e.shiftKey?anchor:[r,c],[r,c],{scroll:true});}else move(dr,dc,e.shiftKey);return;}
   if(e.key==='Enter'&&e.altKey){e.preventDefault();say('セル内の改行は、F2 かダブルクリックで編集を始めてから Alt+Enter');return;}
   if(e.key==='Enter'||e.key==='Tab'){e.preventDefault();advance(e.key,e.shiftKey);return;}
   // Shift+F4 is Excel's 「次を検索」 with the find dialog closed: the next cell for the text last looked for.
   if(e.key==='F4'&&e.shiftKey&&!cmd&&!e.altKey){e.preventDefault();findNextCell(false);return;}
   if(e.key==='F2'){e.preventDefault();begin();return;}if(e.key==='Delete'||e.key==='Backspace'){e.preventDefault();if(clear()&&e.key==='Backspace')begin('');return;}
   // Ctrl+Home goes to A1, or, with frozen panes, to the first cell below and right of them as in Excel (the scrolled
   // part then shows its start). With every row (column) frozen nothing scrolls that way, and it goes to the first row
   // (column) as without frozen panes. Ctrl+Shift+Home still extends to A1.
   if(e.key==='Home'){e.preventDefault();const s=sheet(),fr=s.freeze?.rows||0,fc=s.freeze?.cols||0,p=cmd?(e.shiftKey?[0,0]:[fr<s.rows?fr:0,fc<s.cols?fc:0]):[active[0],0];select(e.shiftKey?anchor:p,p,{scroll:true});return;}if(e.key==='End'&&cmd){e.preventDefault();const u=used(),p=[u.r2,u.c2];select(e.shiftKey?anchor:p,p,{scroll:true});return;}
   if(e.key==='PageDown'||e.key==='PageUp'){e.preventDefault();move((e.key==='PageDown'?1:-1)*Math.max(1,Math.floor(viewport.clientHeight/(22*(book.view?.zoom??100)/100))-2),0,e.shiftKey);return;}
   if(e.key==='Escape'){$('selection').classList.remove('copying');$('context-menu').hidden=true;return;}
 }
 editor.addEventListener('keydown',keydown);viewport.addEventListener('keydown',e=>{if(e.target===viewport)keydown(e);});
 editor.addEventListener('beforeinput',e=>{if(!editing&&e.inputType.startsWith('insert')){editing=true;placeEditor();editor.style.opacity='1';editor.style.pointerEvents='auto';editor.value='';const st=stAt(...active);editor.style.fontFamily=st.font;editor.style.fontSize=st.size+'pt';}});
 editor.addEventListener('compositionstart',()=>{composing=true;if(!editing){editing=true;placeEditor();editor.style.opacity='1';editor.style.pointerEvents='auto';}});editor.addEventListener('compositionend',()=>{composing=false;});editor.addEventListener('input',()=>{$('formula').value=editor.value;if(editing)fitEditor();});
 document.addEventListener('copy',e=>{if(e.defaultPrevented||editing||formulaEditing||modalOpen()||!['cell-editor','viewport'].includes(document.activeElement?.id))return;if(picked){e.preventDefault();copyPicture();return;}const p=payload();e.clipboardData.setData('text/html',p.html);e.clipboardData.setData('text/plain',p.text);e.preventDefault();clipboardLocal=p;$('selection').classList.add('copying');say('選択範囲をコピーしました。Excelで左上のセルを選んでCtrl+V。');});
 document.addEventListener('cut',e=>{if(editing||formulaEditing||modalOpen()||!['cell-editor','viewport'].includes(document.activeElement?.id))return;if(picked){e.preventDefault();copyPicture(true);return;}if(C.splitsMerge(sheet(),selected)){e.preventDefault();error(Error(MERGE_PART));return;}const p=payload();e.clipboardData.setData('text/html',p.html);e.clipboardData.setData('text/plain',p.text);e.preventDefault();clear();say('切り取りました。参照元の数式は自動追従しません。');});
 document.addEventListener('paste',e=>{if(editing||formulaEditing||modalOpen()||!['cell-editor','viewport'].includes(document.activeElement?.id))return;e.preventDefault();const html=e.clipboardData.getData('text/html'),text=e.clipboardData.getData('text/plain'),image=[...e.clipboardData.files].find(f=>PICTURE_TYPE.test(f.type));if(image&&isPictureOnly(html,text)){pasteImage(image);return;}pastePayload(html,text);});
 grid.addEventListener('pointerdown',e=>{
   if(drawingItem){if(e.button===0&&e.target.closest('td')){startDraw(e);return;}endDrawing();}
   if(picked){if(shapeTyping)finishTyping();picked=null;renderPictures();}
   if(e.button!==0)return;const rs=e.target.closest('[data-resize-row],[data-resize-col]');if(rs){commit();e.preventDefault();const axis=rs.dataset.resizeCol!==undefined?'col':'row',index=+(rs.dataset.resizeCol??rs.dataset.resizeRow),[first,last]=boundarySpan(axis,index);resize={axis,index,first,last,start:axis==='col'?e.clientX:e.clientY,value:axis==='col'?C.width(sheet(),index):C.height(sheet(),index),before:checkpoint()};return;}
   const cell=e.target.closest('td'),rh=e.target.closest('[data-row]'),ch=e.target.closest('[data-col]');e.preventDefault();
   if(cell){const p=[+cell.dataset.r,+cell.dataset.c];if(e.ctrlKey&&cell.dataset.link){window.open(cell.dataset.link,'_blank','noopener,noreferrer');return;}select(e.shiftKey?anchor:p,p);drag={anchor:[...anchor],kind:'cells'};}
   else if(rh){const r=+rh.dataset.row;select(e.shiftKey?[anchor[0],0]:[r,0],[r,sheet().cols-1]);drag={anchor:[...anchor],kind:'rows'};}
   else if(ch){const c=+ch.dataset.col;select(e.shiftKey?[0,anchor[1]]:[0,c],[sheet().rows-1,c]);drag={anchor:[...anchor],kind:'cols'};}
   else if(e.target.closest('[data-corner]'))select([0,0],[sheet().rows-1,sheet().cols-1]);
 });
 grid.addEventListener('dblclick',e=>{const col=e.target.closest('[data-resize-col]'),row=e.target.closest('[data-resize-row]');if(col){autofit('col',+col.dataset.resizeCol);return;}if(row){autofit('row',+row.dataset.resizeRow);return;}if(e.target.closest('td'))begin();});
 document.addEventListener('pointermove',e=>{
   if(resize){const z=(book.view?.zoom??100)/100,v=resize.value+((resize.axis==='col'?e.clientX:e.clientY)-resize.start)/z;const s=sheet(),col=resize.axis==='col',sizes=col?s.colWidths:s.rowHeights,[min,max]=col?C.SIZE_LIMITS.colWidth:C.SIZE_LIMITS.rowHeight,size=Math.round(Math.max(min,Math.min(max,v)));for(let i=resize.first;i<=resize.last;i++)sizes[i]=size;render();return;}
   // The sheet scrolls up (left) while the pointer is past the top (left) edge of the cells: over the column headers (row
   // numbers), whose size follows the zoom, or beyond them. A drag over the column headers selects whole columns and so
   // scrolls only sideways, and one over the row numbers only up and down, as in Excel.
   if(!drag&&!fill)return;const vp=viewport.getBoundingClientRect(),corner=grid.tHead.rows[0].cells[0].getBoundingClientRect(),down=drag?.kind!=='cols',across=drag?.kind!=='rows';if(down&&e.clientY>vp.bottom-20)viewport.scrollTop+=25;if(down&&e.clientY<corner.bottom)viewport.scrollTop-=25;if(across&&e.clientX>vp.right-20)viewport.scrollLeft+=25;if(across&&e.clientX<corner.right)viewport.scrollLeft-=25;
   // The selection runs to the row and column under the pointer, read from the row numbers and the column headers. Past
   // the edges of the cells in view (over the headers, the formula bar, the corner or the status bar, or past the end of
   // a table that ends inside the view) it runs to the row (column) in view at that edge, so, as in Excel, it reaches the
   // rows and columns the scroll above brings in, and neither stops nor shrinks to the anchor's row (column).
   // The fill handle lies partly over the cells right of and below the selection's corner; while the pointer is still on
   // it, the fill stays as it is, so a press on the handle that moves a pixel or two fills nothing.
   if(fill&&document.elementFromPoint(e.clientX,e.clientY)?.closest('#fill-handle'))return;
   const g=grid.getBoundingClientRect(),x=Math.max(corner.right+1,Math.min(e.clientX,Math.min(vp.left+viewport.clientLeft+viewport.clientWidth,g.right)-1)),y=Math.max(corner.bottom+1,Math.min(e.clientY,Math.min(vp.top+viewport.clientTop+viewport.clientHeight,g.bottom)-1)),rh=document.elementFromPoint(corner.left+1,y)?.closest('[data-row]'),ch=document.elementFromPoint(x,corner.top+1)?.closest('[data-col]');if(!rh||!ch)return;let r=+rh.dataset.row,c=+ch.dataset.col;if(fill){fill.end=[r,c];selected=C.selectionArea(sheet(),C.rect([Math.min(fill.q.r1,r),Math.min(fill.q.c1,c)],[Math.max(fill.q.r2,r),Math.max(fill.q.c2,c)]));paintSelection();return;}
   if(drag.kind==='rows')c=sheet().cols-1;if(drag.kind==='cols')r=sheet().rows-1;extent=[r,c];active=[...drag.anchor];selected=C.selectionArea(sheet(),C.rect(drag.anchor,[r,c]));paintSelection();
 });
 // A click on a boundary that changed no size must not redraw the table: the redraw replaces the header under the
 // pointer, and the double-click (autofit) would then never arrive.
 document.addEventListener('pointerup',()=>{drag=null;if(resize){const changed=JSON.stringify(resize.before.book)!==JSON.stringify(book);if(changed){history.push(resize.before);future=[];}resize=null;if(changed)render();focusGrid();}if(fill){const src=fill.q,end=fill.end;fill=null;if(end)applyFill(src,selected);else selected=src;render();focusGrid();}});
 $('fill-handle').addEventListener('pointerdown',e=>{e.preventDefault();e.stopPropagation();commit();fill={q:{...selected},end:null};});
 $('pictures').addEventListener('pointerdown',e=>{if(e.button!==0||drawingItem)return;const el=e.target.closest('[data-picture]');if(!el)return;e.preventDefault();e.stopPropagation();commit();const s=sheet(),p=(s.images||[]).find(x=>x.id===el.dataset.picture);if(!p)return;
   if(picked!==p.id){picked=p.id;renderPictures();}const box=pictureElement(p.id);picDrag={id:p.id,kind:e.target.classList.contains('picture-handle')?'size':'move',x:e.clientX,y:e.clientY,left:parseFloat(box.style.left),top:parseFloat(box.style.top),w:p.w,h:p.h,before:checkpoint(),moved:false};
   focusGrid();say(picDrag.kind==='size'?'ドラッグで大きさを変更（縦横比を保つ）':'画像を選択しました。ドラッグで移動、Deleteで削除、Ctrl+Cでコピー');});
 document.addEventListener('pointermove',e=>{if(!picDrag)return;const z=(book.view?.zoom??100)/100,dx=(e.clientX-picDrag.x)/z,dy=(e.clientY-picDrag.y)/z,el=pictureElement(picDrag.id);if(!el)return;picDrag.moved=true;
   if(picDrag.kind==='move'){el.style.left=Math.max(42,picDrag.left+dx)+'px';el.style.top=Math.max(24,picDrag.top+dy)+'px';}else{const w=Math.max(8,Math.min(4000,picDrag.w+dx));el.style.width=w+'px';el.style.height=Math.max(8,Math.min(10000,w*picDrag.h/picDrag.w))+'px';}});
 document.addEventListener('pointerup',()=>{if(!picDrag)return;const d=picDrag;picDrag=null;if(!d.moved)return;const s=sheet(),p=(s.images||[]).find(x=>x.id===d.id),el=pictureElement(d.id);if(!p||!el)return;
   if(d.kind==='move')placePicture(s,p,parseFloat(el.style.left),parseFloat(el.style.top));else{p.w=Math.round(parseFloat(el.style.width));p.h=Math.round(parseFloat(el.style.height));}
   if(JSON.stringify(d.before.book)!==JSON.stringify(book)){history.push(d.before);if(history.length>100)history.shift();future=[];}render();focusGrid();});
 function applyFill(src,dst){if(C.same(src,dst))return;if(sheet().merges.some(m=>C.overlap(m,dst))){selected=src;error(Error('結合セルを含むオートフィルは、先に結合を解除してください'));return;}const data=C.rangeData(book,sheet(),src);transaction(()=>{C.each(dst,(r,c)=>{if(C.within(r,c,src))return;const rr=((r-src.r1)%data.rows+data.rows)%data.rows,cc=((c-src.c1)%data.cols+data.cols)%data.cols,cell=C.clone(data.cells[C.addr(rr,cc)]);if(cell.t==='f')cell.f=C.shiftFormula(cell.f,r-(src.r1+rr),c-(src.c1+cc));if(src.c1===src.c2&&data.rows===2&&data.cells.A1.t==='n'&&data.cells.A2.t==='n')cell.v=data.cells.A1.v+(data.cells.A2.v-data.cells.A1.v)*(r-src.r1);sheet().cells[C.addr(r,c)]=cell;});});}
 function fillSelection(dir){const dst={...selected},src={...dst};if(dir==='down')src.r2=src.r1;else src.c2=src.c1;applyFill(src,dst);focusGrid();}
 // The rows (columns) that dragging or double-clicking the boundary of header `index` acts on: as in Excel, every
 // selected one when whole rows (columns) are selected and `index` is among them; otherwise `index` alone.
 function boundarySpan(axis,index){const s=sheet(),q=selected,whole=axis==='col'?q.r1===0&&q.r2===s.rows-1:q.c1===0&&q.c2===s.cols-1,first=axis==='col'?q.c1:q.r1,last=axis==='col'?q.c2:q.r2;return whole&&first<=index&&index<=last?[first,last]:[index,index];}
 // index: the header whose boundary was double-clicked; without it, the selected columns (rows).
 function autofit(axis,index){const s=sheet(),q={...selected};if(index!==undefined){const [first,last]=boundarySpan(axis,index);if(axis==='col'){q.c1=first;q.c2=last;}else{q.r1=first;q.r2=last;}}const canvas=document.createElement('canvas'),ctx=canvas.getContext('2d');transaction(()=>{if(axis==='col')for(let c=q.c1;c<=q.c2;c++){let size=24;for(let r=0;r<s.rows;r++){if(C.mergeAt(s,r,c))continue;const st=stAt(r,c);ctx.font=(st.bold?'bold ':'')+(st.italic?'italic ':'')+st.size+'pt "'+st.font+'"';for(const line of shownText(labelAt(r,c),st).split('\n'))size=Math.max(size,ctx.measureText(line).width+10+st.indent*10);}s.colWidths[c]=Math.min(C.SIZE_LIMITS.colWidth[1],Math.ceil(size));}else for(let r=q.r1;r<=q.r2;r++){let size=22;for(let c=0;c<s.cols;c++){if(C.mergeAt(s,r,c))continue;const st=stAt(r,c);ctx.font=(st.bold?'bold ':'')+st.size+'pt "'+st.font+'"';const lines=shownText(labelAt(r,c),st).split('\n').reduce((n,line)=>n+(st.wrap?Math.max(1,Math.ceil(ctx.measureText(line).width/Math.max(10,C.width(s,c)-8))):1),0);size=Math.max(size,lines*st.size*1.34*1.2+4);}s.rowHeights[r]=Math.min(C.SIZE_LIMITS.rowHeight[1],Math.ceil(size));}});focusGrid();}
 // The format Excel gives the cells of an inserted column (row), measured in desktop Excel 16.0: everything but the
 // borders comes from the cell on the left (above); a top and bottom (left and right) border only where the cells on
 // both sides of the insertion have the same one, so that lines running through the table go on; nothing at column A
 // (row 1). A cell of a merged area has the merged cell's format, with the borders of the edges that it lies on.
 const EDGES=['borderTop','borderRight','borderBottom','borderLeft'];
 function cellStyle(s,r,c){const m=C.mergeAt(s,r,c),st={...(C.get(s,m?m.r1:r,m?m.c1:c).s||{})};if(m){if(r!==m.r1)delete st.borderTop;if(r!==m.r2)delete st.borderBottom;if(c!==m.c1)delete st.borderLeft;if(c!==m.c2)delete st.borderRight;}return st;}
 function insertedStyle(s,axis,at,i){if(!at)return null;const before=axis==='row'?cellStyle(s,at-1,i):cellStyle(s,i,at-1),after=axis==='row'?cellStyle(s,at,i):cellStyle(s,i,at),st={};for(const [k,v] of Object.entries(before))if(!EDGES.includes(k))st[k]=v;for(const k of axis==='row'?['borderLeft','borderRight']:['borderTop','borderBottom'])if(before[k]&&before[k]!=='none'&&before[k]===after[k])st[k]=before[k];return Object.keys(st).length?C.clone(st):null;}
 async function structural(axis,remove){commit();const s=sheet(),at=axis==='row'?selected.r1:selected.c1,count=(axis==='row'?selected.r2-selected.r1:selected.c2-selected.c1)+1,limit=axis==='row'?s.rows:s.cols;
   if(remove&&count>=limit){error(Error('すべての行または列は削除できません'));return;}if(!remove&&limit+count>(axis==='row'?500:100)){error(Error('シートの上限を超えます'));return;}
   if(remove&&!await message('選択した'+(axis==='row'?'行':'列')+'を削除','値と書式も削除されます。続行しますか？',{confirm:true}))return;
   const change=index=>remove?(index>=at&&index<at+count?null:index>=at+count?index-count:index):index>=at?index+count:index;
   transaction(()=>{const styles=remove?[]:Array.from({length:axis==='row'?s.cols:s.rows},(_,i)=>insertedStyle(s,axis,at,i)),cells={};for(const [a,cell] of Object.entries(s.cells)){let [r,c]=C.coord(a);const ix=change(axis==='row'?r:c);if(ix===null)continue;if(axis==='row')r=ix;else c=ix;const copy=C.clone(cell);if(copy.t==='f')copy.f=C.mapRefs(copy.f,(m,c$,col,r$,row,other)=>{if(other!==undefined&&C.sheetName(other).toLowerCase()!==s.name.toLowerCase())return m;let [rr,cc]=C.coord(m);const n=change(axis==='row'?rr:cc);if(n===null)return '#REF!';if(axis==='row')rr=n;else cc=n;return c$+C.colName(cc)+r$+(rr+1);});cells[C.addr(r,c)]=copy;}s.cells=cells;
     const merges=[];for(const m of s.merges){const n={...m},a=axis==='row'?'r1':'c1',b=axis==='row'?'r2':'c2';if(!remove){if(at<=n[a]){n[a]+=count;n[b]+=count;}else if(at<=n[b])n[b]+=count;}else{const surviving=[];for(let i=n[a];i<=n[b];i++){const v=change(i);if(v!==null)surviving.push(v);}if(!surviving.length)continue;n[a]=Math.min(...surviving);n[b]=Math.max(...surviving);}if(n.r1!==n.r2||n.c1!==n.c2)merges.push(n);}s.merges=merges;for(const p of s.images||[]){const k=axis==='row'?'r':'c',n=change(p[k]);p[k]=n===null?at:n;
       for(const [name,ref] of Object.entries(p.bind||{})){if(ref==='#REF!')continue;let [rr,cc]=C.coord(ref);const m=change(axis==='row'?rr:cc);if(m===null){p.bind[name]='#REF!';continue;}if(axis==='row')rr=m;else cc=m;p.bind[name]=C.addr(rr,cc);}}
     const moved=ref=>{if(ref==='#REF!')return ref;let [rr,cc]=C.coord(ref);const m=change(axis==='row'?rr:cc);if(m===null)return '#REF!';if(axis==='row')rr=m;else cc=m;return C.addr(rr,cc);};
     for(const p of s.shapes||[]){const k=axis==='row'?'r':'c',n=change(p[k]);p[k]=n===null?at:n;if(p.textLink!==undefined)p.textLink=moved(p.textLink);for(const name of Object.keys(p.bind||{}))p.bind[name]=moved(p.bind[name]);}
     const dims=axis==='row'?'rowHeights':'colWidths';while(s[dims].length<limit)s[dims].push(null);s[dims].splice(at,remove?count:0,...(remove?[]:Array(count).fill(at>0?s[dims][at-1]:null)));s[axis==='row'?'rows':'cols']+=remove?-count:count;for(const [i,st] of styles.entries())if(st)for(let k=0;k<count;k++){const [r,c]=axis==='row'?[at+k,i]:[i,at+k];if(!C.mergeAt(s,r,c))s.cells[C.addr(r,c)]={t:'s',v:'',s:C.clone(st)};}for(const p of [...(s.images||[]),...(s.shapes||[])]){p.r=Math.min(p.r,s.rows-1);p.c=Math.min(p.c,s.cols-1);}if(s.freeze){const k=axis==='row'?'rows':'cols';s.freeze[k]=Math.max(0,Math.min(s[axis==='row'?'rows':'cols'],s.freeze[k]+(at<s.freeze[k]?(remove?-Math.min(count,s.freeze[k]-at):count):0)));}});focusGrid();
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
 function goToFound(found){if(found.id!==book.activeSheet){commit();picked=null;book.activeSheet=found.id;active=[0,0];anchor=[0,0];selected=C.rect(active);viewport.scrollTo(0,0);render();}
   if(picked){picked=null;renderPictures();}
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
 function sum(){const s=sheet(),[r,c]=active;let start=r-1;while(start>=0&&typeof valueAt(start,c)==='number')start--;if(start===r-1){say('上に連続した数値がありません');return;}transaction(()=>{s.cells[C.addr(r,c)]={t:'f',f:'=SUM('+C.addr(start+1,c)+':'+C.addr(r-1,c)+')',s:C.get(s,r,c).s||{}};});focusGrid();}
 const actions={undo:()=>undo(),redo:()=>undo(true),copy,'copy-markdown':copyMarkdown,paste:pasteButton,clear,merge,sum,find:()=>find(false),replace:()=>find(true),'insert-row':()=>structural('row',false),'delete-row':()=>structural('row',true),'insert-col':()=>structural('col',false),'delete-col':()=>structural('col',true),'autofit-col':()=>autofit('col'),'autofit-row':()=>autofit('row'),freeze:()=>transaction(()=>{sheet().freeze={rows:active[0],cols:active[1]};}),unfreeze:()=>transaction(()=>{sheet().freeze={rows:0,cols:0};}),gridlines:()=>transaction(()=>{sheet().gridlines=sheet().gridlines===false;}),link:async()=>{const v=await message('リンク','https:// または http:// のURLを入力してください。空欄で解除します。',{input:C.get(sheet(),...active).link||''});if(v===null)return;transaction(()=>{const a=C.addr(...active),cell=C.clone(C.get(sheet(),...active));if(v)cell.link=v;else delete cell.link;sheet().cells[a]=cell;});}};
 document.querySelectorAll('[data-action]').forEach(b=>b.addEventListener('click',()=>{$('context-menu').hidden=true;Promise.resolve(actions[b.dataset.action]()).catch(error);}));
 document.querySelectorAll('[data-style]').forEach(b=>b.addEventListener('click',()=>{const k=b.dataset.style,p=pickedShape();format({[k]:!(p?S.look(p):stAt(...active))[k]});}));
 $('fill-none').addEventListener('click',()=>format({fill:'none'}));
 // Like Excel, the alignment 標準 or 中央揃え takes the indent away; 左揃え and 右揃え keep it.
 const patchOf=(k,v)=>k==='align'&&(v==='general'||v==='center')?{align:v,indent:0}:{[k]:v};
 for(const [id,k,convert] of [['font','font',String],['font-size','size',Number],['font-color','color',String],['fill-color','fill',String],['align','align',String],['valign','valign',String],['number-format','numFmt',String]])$(id).addEventListener('change',e=>format(patchOf(k,convert(e.target.value))));
 $('border').addEventListener('change',e=>{const mode=e.target.value;if(!mode)return;if(pickedShape()){e.target.value='';say('罫線は図形には使えません');focusGrid();return;}const border=$('border-line').value+' '+$('border-color').value;transaction(()=>C.each(selected,(r,c)=>{const cell=C.clone(C.get(sheet(),r,c));cell.s={...cell.s};for(const side of ['Top','Right','Bottom','Left'])if(mode==='all'||mode==='none'||mode==='bottom'&&side==='Bottom'&&r===selected.r2||mode==='outer'&&({Top:r===selected.r1,Bottom:r===selected.r2,Left:c===selected.c1,Right:c===selected.c2}[side]))cell.s['border'+side]=mode==='none'?'none':border;sheet().cells[C.addr(r,c)]=cell;}));e.target.value='';focusGrid();});
 $('column-width').addEventListener('change',e=>{const v=+e.target.value;transaction(()=>{for(let c=selected.c1;c<=selected.c2;c++)sheet().colWidths[c]=v;});});$('row-height').addEventListener('change',e=>{const v=+e.target.value;transaction(()=>{for(let r=selected.r1;r<=selected.r2;r++)sheet().rowHeights[r]=v;});});
 // As in Excel, a range chosen in the name box shows its active cell (the top left), and the whole range when it fits:
 // its bottom right is brought into view, then its first cell in the scrolled part (frozen rows and columns are always
 // in view), then the active cell.
 $('name-box').addEventListener('keydown',e=>{if(e.key==='Enter'){e.preventDefault();try{const q=C.range(e.target.value),s=sheet();if(q.r2>=s.rows||q.c2>=s.cols)throw Error('シート範囲外です');select([q.r1,q.c1],[q.r2,q.c2],{scroll:true});reveal(Math.min(q.r2,Math.max(q.r1,s.freeze?.rows||0)),Math.min(q.c2,Math.max(q.c1,s.freeze?.cols||0)));reveal(...active);}catch(err){error(err);}}});
 $('formula').addEventListener('focus',()=>{if(editing||shapeTyping)commit();formulaEditing=pickedShape()?'shape':true;});$('formula').addEventListener('keydown',e=>{if(e.isComposing)return;if(e.key==='Enter'&&e.altKey){e.preventDefault();e.target.setRangeText('\n',e.target.selectionStart,e.target.selectionEnd,'end');lineBreakTyped=true;return;}if(e.key==='Enter'){e.preventDefault();const shape=formulaEditing==='shape';commit();if(!shape)move(1,0);}if(e.key==='Escape'){e.preventDefault();commit(true);focusGrid();}});
 $('cancel-edit').addEventListener('pointerdown',e=>e.preventDefault());$('commit-edit').addEventListener('pointerdown',e=>e.preventDefault());$('cancel-edit').onclick=()=>{commit(true);focusGrid();};$('commit-edit').onclick=()=>{commit();focusGrid();};
 $('book-title').addEventListener('change',e=>transaction(()=>{book.title=e.target.value||'Book';}));
 function showTab(name){document.querySelectorAll('[data-tab]').forEach(x=>x.classList.toggle('selected',x.dataset.tab===name));for(const id of ['home','insert','cells','help','shape'])$('ribbon-'+id).hidden=id!==name;}
 document.querySelectorAll('[data-tab]').forEach(b=>b.onclick=()=>{commit();showTab(b.dataset.tab);});
 $('sheet-tabs').addEventListener('click',e=>{const id=e.target.dataset.sheet;if(!id||id===book.activeSheet)return;commit();picked=null;book.activeSheet=id;active=[0,0];anchor=[0,0];selected=C.rect(active);viewport.scrollTo(0,0);render();focusGrid();});
 $('sheet-tabs').addEventListener('dblclick',async e=>{const id=e.target.dataset.sheet;if(!id)return;const s=book.sheets.find(s=>s.id===id),name=await message('シート名の変更','31文字以内の名前を入力してください。',{input:s.name});if(name!==null)transaction(()=>{s.name=name;});});
 // Like Excel, a new sheet opens at its start (A1 at the top left), not where the sheet before it was scrolled to; only
 // once it has been added, so that the sheet in view stays as it was when no sheet can be added (a 31st one).
 $('add-sheet').onclick=()=>{if(transaction(()=>{let i=1;while(book.sheets.some(s=>s.name==='Sheet'+i))i++;const id='sheet-'+Date.now();book.sheets.push({id,name:'Sheet'+i,rows:100,cols:26,cells:{},merges:[],rowHeights:[],colWidths:[]});book.activeSheet=id;active=[0,0];anchor=[0,0];selected=C.rect(active);}))viewport.scrollTo(0,0);focusGrid();};
 // The scroll offsets are screen pixels and the sheet grows and shrinks with the zoom, so they are scaled with it, which
 // keeps the cells at the top left (below 100% the view starts a few rows higher: a row's 1px border stays 1px). Like
 // Excel, which keeps the selection in view when zooming, an active cell that was seen (on screen, and not under the
 // headers or the frozen rows and columns) is then kept in view.
 function onScreen(r,c){const a=cellElement(r,c)?.getBoundingClientRect();if(!a)return false;const b=viewport.getBoundingClientRect(),top=b.top+viewport.clientTop,left=b.left+viewport.clientLeft,clear=clearOf(r,c);return a.bottom>(clear.top??top)&&a.top<top+viewport.clientHeight&&a.right>(clear.left??left)&&a.left<left+viewport.clientWidth;}
 function zoom(v){commit();const z0=book.view?.zoom??100,z1=Math.max(50,Math.min(200,v)),top=viewport.scrollTop,left=viewport.scrollLeft,seen=onScreen(...active);book.view={...book.view,zoom:z1};render();viewport.scrollTop=top*z1/z0;viewport.scrollLeft=left*z1/z0;if(seen)reveal(...active);focusGrid();}$('zoom').oninput=e=>zoom(+e.target.value);$('zoom-out').onclick=()=>zoom((book.view?.zoom??100)-10);$('zoom-in').onclick=()=>zoom((book.view?.zoom??100)+10);
 viewport.addEventListener('scroll',()=>{positionRect($('selection'),selected);positionRect(editor,C.expanded(sheet(),C.rect(active)));stickPictures();});window.addEventListener('resize',()=>paintSelection());
 // As in Excel, right-clicking a cell or a header selects it unless it is already selected (a header: its whole column or
 // row), so that the menu acts on what was right-clicked.
 grid.addEventListener('contextmenu',e=>{e.preventDefault();const td=e.target.closest('td'),ch=e.target.closest('th[data-col]'),rh=e.target.closest('th[data-row]'),s=sheet(),q=selected;if(td&&!C.within(+td.dataset.r,+td.dataset.c,q))select([+td.dataset.r,+td.dataset.c]);else if(ch&&!(q.r1===0&&q.r2===s.rows-1&&q.c1<=+ch.dataset.col&&+ch.dataset.col<=q.c2))select([0,+ch.dataset.col],[s.rows-1,+ch.dataset.col]);else if(rh&&!(q.c1===0&&q.c2===s.cols-1&&q.r1<=+rh.dataset.row&&+rh.dataset.row<=q.r2))select([+rh.dataset.row,0],[+rh.dataset.row,s.cols-1]);const menu=$('context-menu');menu.hidden=false;menu.style.left=Math.min(e.clientX,window.innerWidth-210)+'px';menu.style.top=Math.min(e.clientY,window.innerHeight-300)+'px';});document.addEventListener('pointerdown',e=>{if(!e.target.closest('#context-menu'))$('context-menu').hidden=true;});
 // Pictures float over the cells like Excel's. Each is anchored to a cell with an offset, so it moves with inserted rows and
 // resized columns. A picture anchored in frozen rows or columns stays with them; others pass under the frozen cells (3 < 4).
 const PICTURE_TYPE=/^image\/(png|jpeg|gif|webp|svg\+xml)$/;
 // An image goes in as a picture only when no cells come with it: Excel and web tables also put an image of the range on the clipboard.
 const isPictureOnly=(html,text)=>!text.trim()&&!/<table[\s>]/i.test(html);
 const uid=prefix=>prefix+Date.now().toString(36)+Math.random().toString(36).slice(2,8);
 function colLeft(s,c){let x=42;for(let k=0;k<c;k++)x+=C.width(s,k);return x;}
 function rowTop(r){return grid.tBodies[0]?.rows[r]?.offsetTop??24;}
 function renderPictures(){const s=sheet(),layer=$('pictures'),fr=s.freeze?.rows||0,fc=s.freeze?.cols||0;layer.replaceChildren();
   for(const p of s.images||[]){const src=assets.get(p.asset);if(!src)continue;const el=document.createElement('div'),img=document.createElement('img');el.className='picture'+(p.id===picked?' picked':'');el.dataset.picture=p.id;el.dataset.freeze=(p.r<fr?'r':'')+(p.c<fc?'c':'');
     Object.assign(el.style,{left:colLeft(s,p.c)+p.x+'px',top:rowTop(p.r)+p.y+'px',width:p.w+'px',height:p.h+'px',zIndex:p.r<fr&&p.c<fc?'7':p.r<fr||p.c<fc?'5':'3'});
     img.src=pictureUrl(p);img.alt='';img.draggable=false;el.append(img);if(p.id===picked){const h=document.createElement('span');h.className='picture-handle';h.title='ドラッグで大きさを変更（縦横比を保つ）';el.append(h);}layer.append(el);}
   renderShapes(s,layer);if(picked&&![...(s.images||[]),...(s.shapes||[])].some(p=>p.id===picked))picked=null;
   $('selection').style.visibility=picked?'hidden':'';stickPictures();updateShapeTab();if(pickedShape())paintPicked();}
 function stickPictures(){const z=(book.view?.zoom??100)/100;for(const el of $('pictures').children){const f=el.dataset.freeze;el.style.translate=f?(f.includes('c')?viewport.scrollLeft/z:0)+'px '+(f.includes('r')?viewport.scrollTop/z:0)+'px':'';}placeShapeEditor();}
 function pictureElement(id){return [...$('pictures').children].find(el=>el.dataset.picture===id);}
 // The src of a picture's <img>. An SVG (kept as its text) is made a data URL once, not each time the pictures are drawn;
 // the data of an asset never changes, since a new picture gets a new asset. An SVG with a bind (core.js boundSvg) shows
 // the values of its cells as they are now, so it is made anew each time: the pictures are drawn again with the sheet.
 const pictureSrcs=new Map();
 function pictureUrl(p){const data=assets.get(p.asset);if(p.bind&&C.isSvg(data))return C.pictureSrc(C.boundSvg(book,sheet(),p,data,renderCache));
   if(!pictureSrcs.has(p.asset))pictureSrcs.set(p.asset,C.pictureSrc(data));return pictureSrcs.get(p.asset);}
 function placePicture(s,p,left,top){let c=0;while(c<s.cols-1&&colLeft(s,c+1)<=left)c++;let r=0;while(r<s.rows-1&&rowTop(r+1)<=top)r++;p.c=c;p.r=r;p.x=Math.round(Math.min(20000,Math.max(0,left-colLeft(s,c))));p.y=Math.round(Math.min(20000,Math.max(0,top-rowTop(r))));}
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
 async function insertPicture(blob){commit();const s=sheet();if((s.images||[]).length>=100)throw Error('1シートに置ける画像は100枚までです');const pic=await readPicture(blob),id=uid('pic-'),asset=uid('img-');assets.set(asset,pic.src);
   if(!transaction(()=>{s.images=[...(s.images||[]),{id,asset,r:active[0],c:active[1],x:0,y:0,w:pic.w,h:pic.h}];}))return;
   picked=id;renderPictures();focusGrid();say('画像を貼り付けました。ドラッグで移動、右下の丸で大きさの変更、Deleteで削除');}
 function removePicture(id,note='画像を削除しました'){const s=sheet();picked=null;transaction(()=>{s.images=(s.images||[]).filter(p=>p.id!==id);if(!s.images.length)delete s.images;});focusGrid();say(note);}
 // A PNG of the picture: of its own pixels, or of w x h pixels (an SVG, drawn at that size).
 function pngBlob(src,w,h){return new Promise((ok,ng)=>{const img=new Image();img.onload=()=>{const cv=document.createElement('canvas');cv.width=w||img.naturalWidth;cv.height=h||img.naturalHeight;cv.getContext('2d').drawImage(img,0,0,cv.width,cv.height);cv.toBlob(b=>b?ok(b):ng(Error('画像を変換できません')),'image/png');};img.onerror=()=>ng(Error('画像を読み込めません'));img.src=src;});}
 // Excel places a pasted PNG at its pixel size (1px = 0.75pt). A raster picture goes as its own pixels, as it came; an
 // SVG has no pixels of its own and goes at the size it has on the sheet, so that it is as large in Excel as here.
 async function copyPicture(cut=false){const p=sheet().images?.find(x=>x.id===picked);if(!p)return;const data=assets.get(p.asset);try{await navigator.clipboard.write([new ClipboardItem({'image/png':C.isSvg(data)?pngBlob(pictureUrl(p),p.w,p.h):pngBlob(data)})]);if(cut)removePicture(p.id,'画像を切り取りました');else say('画像をコピーしました');}catch(e){error(Error('画像をコピーできませんでした: '+(e.message||e)));}focusGrid();}
 // 図形 (Excel's shapes, shapes.js): chosen in the gallery of 挿入 → 図形 and drawn by dragging on the sheet (a click
 // places one of the size Excel gives), then chosen, moved, sized (Shift keeps the proportions, Ctrl sizes from the
 // centre), turned, adjusted by their yellow handles, typed into and formatted as in Excel. A shape is anchored to a cell
 // as a picture is, and drawn over the pictures. Its text can be linked to a cell from the formula bar (=A1), as in Excel.
 // While a shape is chosen, the keys go to #shape-editor, which lies over the shape's text: typing (also with an IME)
 // starts in it at once, and it then shows the text being typed.
 const S=C.SHAPES,shapeEditor=$('shape-editor');
 let drawingItem=null,shapeDrag=null,shapeTyping=false,shapeClip=null,galleryMode='insert',shapeComposing=false,blockedComposition=false,lastPress={t:0,x:0,y:0};
 function pickedShape(){return picked?(sheet().shapes||[]).find(p=>p.id===picked)||null:null;}
 const zoomFactor=()=>(book.view?.zoom??100)/100;
 function surfacePoint(e){const sr=$('sheet-surface').getBoundingClientRect(),z=zoomFactor();return {x:(e.clientX-sr.left)/z,y:(e.clientY-sr.top)/z};}
 // How far a shape anchored in frozen rows or columns is moved with the scroll (stickPictures).
 function frozenShift(s,p){const fr=s.freeze?.rows||0,fc=s.freeze?.cols||0,z=zoomFactor();return {x:p.c<fc?viewport.scrollLeft/z:0,y:p.r<fr?viewport.scrollTop/z:0};}
 function shapeBox(s,p){const left=colLeft(s,p.c)+p.x,top=rowTop(p.r)+p.y,shift=frozenShift(s,p);return {left,top,cx:left+p.w/2+shift.x,cy:top+p.h/2+shift.y,shift};}
 const turn=(x,y,deg)=>{const a=deg*Math.PI/180,c=Math.cos(a),n=Math.sin(a);return [x*c-y*n,x*n+y*c];};
 // A point of the sheet in the box of shape p as it was before it was turned: (0, 0) is the box's top left.
 function inBox(p,box,pt){const [x,y]=turn(pt.x-box.cx,pt.y-box.cy,-(p.rot||0));return {x:x+p.w/2,y:y+p.h/2};}
 // Puts the box of p, turned by p.rot about its centre, with its centre at (cx, cy) of the sheet (without the scroll of frozen panes).
 function centreAt(s,p,cx,cy,shift){placePicture(s,p,cx-shift.x-p.w/2,cy-shift.y-p.h/2);}
 function shapeName(s,p){return (p.textbox?'テキスト ボックス':S.nameOf(p.shape))+' '+((s.images||[]).length+(s.shapes||[]).indexOf(p)+1);}
 const flipAttr=p=>p.flipH||p.flipV?' transform="translate('+(p.flipH?p.w:0)+' '+(p.flipV?p.h:0)+') scale('+(p.flipH?-1:1)+' '+(p.flipV?-1:1)+')"':'';
 const HANDLES={nw:[0,0],n:[.5,0],ne:[1,0],e:[1,.5],se:[1,1],s:[.5,1],sw:[0,1],w:[0,.5]};
 const textCss=st=>({fontFamily:'"'+st.font+'", "Yu Gothic", Meiryo, sans-serif',fontSize:st.size+'pt',color:st.color,fontWeight:st.bold?'700':'400',fontStyle:st.italic?'italic':'normal',
   textDecoration:[st.underline&&'underline',st.strike&&'line-through'].filter(Boolean).join(' ')||'none',textAlign:st.align,lineHeight:String(S.lineSpacing(st.font))});
 // The element of shape p: its form (shapes.js), under it the same paths with a wide line that cannot be seen, so that a
 // thin line or the edge of a shape without a fill can be clicked, its text, and while it is chosen its handles.
 function shapeElement(s,p,key){
   const st=S.look(p),w=p.w,h=p.h,fr=s.freeze?.rows||0,fc=s.freeze?.cols||0,el=document.createElement('div'),chosen=p.id===picked;
   el.className='shape'+(chosen?' picked':'');el.dataset.shape=p.id;el.dataset.freeze=(p.r<fr?'r':'')+(p.c<fc?'c':'');
   Object.assign(el.style,{left:colLeft(s,p.c)+p.x+'px',top:rowTop(p.r)+p.y+'px',width:w+'px',height:h+'px',rotate:(p.rot||0)+'deg',zIndex:p.r<fr&&p.c<fc?'7':p.r<fr||p.c<fc?'5':'3'});
   const art=S.shapeSvgBody(p,w,h,'shape-'+key),g=S.geometry(p.shape,w,h,p.adj||{}),hollow=st.fill==='none';
   const hit=g.paths.map(q=>'<path d="'+q.d+'" fill="'+(hollow||q.fill==='none'?'none':'transparent')+'" stroke="transparent" stroke-width="8"/>').join('');
   el.innerHTML='<svg class="shape-art" width="'+Math.max(1,w)+'" height="'+Math.max(1,h)+'" aria-hidden="true">'+(art.defs?'<defs>'+art.defs+'</defs>':'')+art.body+(key==='drawing'?'':'<g class="shape-hit"'+flipAttr(p)+'>'+hit+'</g>')+'</svg>';
   const text=S.isLine(p.shape)?'':C.shapeText(book,s,p,renderCache);
   if(text&&!(shapeTyping&&chosen)){const r=S.textRect(p,w,h),div=document.createElement('div'),span=document.createElement('span');div.className='shape-text';
     Object.assign(div.style,{left:r.l+'px',top:r.t+'px',width:r.r-r.l+'px',height:r.b-r.t+'px',padding:S.MARGIN.y+'px '+S.MARGIN.x+'px',justifyContent:{top:'flex-start',middle:'center',bottom:'flex-end'}[st.valign]},textCss(st));
     span.textContent=text;div.append(span);el.append(div);}
   if(chosen&&key!=='drawing'){let html='';const dot=(cls,data,x,y,title)=>{html+='<span class="'+cls+'" '+data+' style="left:'+x+'px;top:'+y+'px" title="'+title+'"></span>';};
     if(S.isLine(p.shape)){dot('shape-handle end','data-handle="start"',p.flipH?w:0,p.flipV?h:0,'ドラッグで始点を移動');dot('shape-handle end','data-handle="end"',p.flipH?0:w,p.flipV?0:h,'ドラッグで終点を移動');}
     else{html+='<div class="shape-frame"></div>';for(const [k,[fx,fy]] of Object.entries(HANDLES))dot('shape-handle '+k,'data-handle="'+k+'"',fx*w,fy*h,'ドラッグで大きさを変更（Shiftで縦横比を保つ、Ctrlで中心から）');
       dot('shape-rotate','data-handle="rot"',w/2,-22,'ドラッグで回転（Shiftで15°ずつ）');}
     g.handles.forEach((q,i)=>dot('shape-adjust','data-adj="'+i+'"',p.flipH?w-q.x:q.x,p.flipV?h-q.y:q.y,'ドラッグで形を調整'));
     el.insertAdjacentHTML('beforeend',html);}
   return el;
 }
 function renderShapes(s,layer){(s.shapes||[]).forEach((p,i)=>layer.append(shapeElement(s,p,'k'+i)));}
 function redrawShape(p){const s=sheet(),old=$('pictures').querySelector('[data-shape="'+CSS.escape(p.id)+'"]');if(old){old.replaceWith(shapeElement(s,p,'k'+(s.shapes||[]).indexOf(p)));stickPictures();}}
 // #shape-editor over the text rectangle of the chosen shape, turned with it: as tall as its text and placed in the
 // rectangle as the text is (top, middle, bottom), so that the text does not move when typing starts.
 function placeShapeEditor(){const s=sheet(),p=pickedShape();if(!p){shapeEditor.classList.remove('typing');shapeEditor.style.display='none';return;}
   shapeEditor.style.display='block';const st=S.look(p),box=shapeBox(s,p),r=S.textRect(p,p.w,p.h),left=box.left+box.shift.x+r.l,width=Math.max(12,r.r-r.l),room=r.b-r.t;
   Object.assign(shapeEditor.style,textCss(st),{left:left+'px',width:width+'px',padding:S.MARGIN.y+'px '+S.MARGIN.x+'px',height:'0px'});
   const need=shapeEditor.scrollHeight,top=box.top+box.shift.y+r.t+(st.valign==='middle'?(room-need)/2:st.valign==='bottom'?room-need:0);
   Object.assign(shapeEditor.style,{top:top+'px',height:need+'px',rotate:(p.rot||0)+'deg',transformOrigin:(box.cx-left)+'px '+(box.cy-top)+'px'});}
 function pick(id,{focus=true}={}){if(shapeTyping)finishTyping();picked=id;renderPictures();const p=pickedShape();if(p){shapeEditor.value=p.text??'';shapeEditor.setSelectionRange(shapeEditor.value.length,shapeEditor.value.length);placeShapeEditor();say(shapeName(sheet(),p)+' を選択しました。ドラッグで移動、ハンドルで大きさ・回転・形の調整、文字を打つと図形に入力、Deleteで削除');}if(focus)focusGrid();}
 function unpick(){if(!picked)return;if(shapeTyping)finishTyping();picked=null;renderPictures();paintSelection();focusGrid();say('準備完了');}
 function startTyping(){const p=pickedShape();if(!p)return false;if(shapeTyping)return true;
   if(S.isLine(p.shape)){say('線には文字を入力できません');return false;}
   if(p.textLink!==undefined){say('この図形の文字はセル '+p.textLink+' に結び付いています。結び付きを外すには、数式バーを空にして Enter を押します');return false;}
   shapeTyping=true;shapeEditor.classList.add('typing');renderPictures();say('図形の文字を入力しています。Escで終了');return true;}
 function finishTyping(){if(!shapeTyping)return;shapeTyping=false;shapeEditor.classList.remove('typing');say('準備完了');const p=pickedShape(),v=shapeEditor.value.replace(/\r\n?/g,'\n');
   if(p&&v!==(p.text??''))transaction(()=>{if(v)p.text=v;else delete p.text;});else renderPictures();}
 function caretEnd(){shapeEditor.setSelectionRange(shapeEditor.value.length,shapeEditor.value.length);}
 function addShape(p,note){const s=sheet();if((s.shapes||[]).length>=1000){error(Error('1シートに置ける図形は1000個までです'));return false;}
   if(!transaction(()=>{s.shapes=[...(s.shapes||[]),p];}))return false;pick(p.id);showTab('shape');if(note)say(note);return true;}
 function removeShape(id,note='図形を削除しました'){const s=sheet();shapeTyping=false;shapeEditor.classList.remove('typing');picked=null;transaction(()=>{s.shapes=(s.shapes||[]).filter(p=>p.id!==id);if(!s.shapes.length)delete s.shapes;});focusGrid();say(note);}
 function shapeFormat(patch){const p=pickedShape();if(!p)return;const out={};for(const [k,v] of Object.entries(patch)){if(k==='align')out.align=v==='general'?'left':v;else if(C.FIELDS.shapeStyle.includes(k))out[k]=v;}
   if(!Object.keys(out).length){say('この書式は図形には使えません');focusGrid();return;}if(shapeTyping)finishTyping();transaction(()=>{p.s={...(p.s||{}),...out};});focusGrid();}
 // Excel's 図形の書式: the order of the shapes (前面へ・背面へ), turning and flipping. A flip mirrors the shape where it is
 // seen, so a turned shape turns the other way (Excel: a shape turned 30° and flipped is turned 330°).
 function reorder(kind){const s=sheet(),list=s.shapes||[],i=list.findIndex(p=>p.id===picked);if(i<0)return;
   const j=kind==='front'?list.length-1:kind==='back'?0:kind==='forward'?Math.min(list.length-1,i+1):Math.max(0,i-1);
   if(i===j){say(j?'いちばん前面にあります':'いちばん背面にあります');focusGrid();return;}transaction(()=>{const [p]=list.splice(i,1);list.splice(j,0,p);});focusGrid();}
 function rotateBy(deg){const p=pickedShape();if(!p)return;transaction(()=>{const r=((p.rot||0)+deg+360)%360;if(r)p.rot=r;else delete p.rot;});focusGrid();}
 function flip(axis){const p=pickedShape();if(!p)return;transaction(()=>{const k=axis==='h'?'flipH':'flipV';if(p[k])delete p[k];else p[k]=true;const r=(360-(p.rot||0))%360;if(r)p.rot=r;else delete p.rot;});focusGrid();}
 const CM=96/2.54;
 function sizeTo(k,cm){const p=pickedShape(),v=Math.round(+cm*CM);if(!p||!Number.isFinite(v))return;transaction(()=>{p[k]=Math.max(0,Math.min(10000,v));});focusGrid();}
 function nudge(dx,dy){const s=sheet(),p=pickedShape();if(!p)return;transaction(()=>{const b=shapeBox(s,p);placePicture(s,p,b.left+dx,b.top+dy);});focusGrid();}
 // Tab goes to the next picture or shape of the sheet, Shift+Tab to the one before, as in Excel.
 function cycle(step){const s=sheet(),ids=[...(s.images||[]),...(s.shapes||[])].map(p=>p.id);if(!ids.length)return;const i=ids.indexOf(picked);pick(ids[((i<0?0:i+step)%ids.length+ids.length)%ids.length]);}
 function copyOf(p,dx,dy){const s=sheet(),copy={...C.clone(p),id:uid('shape-')},b=shapeBox(s,p);placePicture(s,copy,b.left+dx,b.top+dy);return copy;}
 function duplicateShape(){const p=pickedShape();if(p)addShape(copyOf(p,10,10),'図形を複製しました');}
 // A text link set from the formula bar (=A1, =$A$1): Excel links the shape's text to one cell, here of the same sheet,
 // and gives the text the cell's font (measured: the run of the linked text takes the cell's font, size and colour).
 // An empty formula bar takes the link away.
 function linkShape(input){const p=pickedShape(),s=sheet();if(!p)return;const v=input.trim();
   if(!v){if(p.textLink!==undefined)transaction(()=>{delete p.textLink;});else paintSelection();focusGrid();return;}
   const m=/^=\s*(?:('(?:[^']|'')+'|[^!'\s]+)!)?\$?([A-Za-z]{1,3})\$?([1-9]\d*)\s*$/.exec(v);
   const other=m&&m[1]&&C.sheetName(m[1]).toLowerCase()!==s.name.toLowerCase();
   let rc=null;if(m&&!other){try{rc=C.coord(m[2]+m[3]);}catch(_){}}
   if(!rc||rc[0]>=s.rows||rc[1]>=s.cols){paintSelection();error(Error(other?'図形の文字は、同じシートのセルにだけ結び付けられます':'図形の文字をセルに結び付けるには、=A1 のように同じシートのセルを1つ入力してください'));return;}
   if(S.isLine(p.shape)){paintSelection();error(Error('線には文字を結び付けられません'));return;}
   const cst=stAt(...rc);transaction(()=>{p.textLink=C.addr(...rc);p.s={...(p.s||{}),font:cst.font,size:cst.size,bold:cst.bold,italic:cst.italic,underline:cst.underline,strike:cst.strike,color:cst.color};});
   focusGrid();say('図形の文字をセル '+p.textLink+' に結び付けました');}
 // The name box, the formula bar and the ribbon show the chosen shape: its name, its text link (=$A$1) and its look.
 function paintPicked(){const p=pickedShape();if(!p)return;const s=sheet(),st=S.look(p),hex=v=>v==='none'?'#ffffff':v;$('name-box').value=shapeName(s,p);
   if(formulaEditing!=='shape')$('formula').value=p.textLink===undefined?'':p.textLink==='#REF!'?'=#REF!':p.textLink.replace(/^([A-Z]+)(\d+)$/,'=$$$1$$$2');
   $('font').value=st.font;$('font-size').value=st.size;$('font-color').value=st.color;$('fill-color').value=hex(st.fill);$('align').value=st.align;$('valign').value=st.valign;
   document.querySelectorAll('[data-style]').forEach(b=>b.setAttribute('aria-pressed',String(!!st[b.dataset.style])));
   $('shape-fill').value=hex(st.fill);$('shape-line').value=st.line==='none'?'#000000':st.line;$('shape-line-width').value=String(st.lineWidth);$('shape-line-dash').value=st.lineDash;
   const ends=S.isLine(p.shape)||p.shape==='arc';$('shape-head').value=st.headEnd;$('shape-tail').value=st.tailEnd;$('shape-head').disabled=!ends;$('shape-tail').disabled=!ends;
   $('shape-width').value=(p.w/CM).toFixed(2);$('shape-height').value=(p.h/CM).toFixed(2);$('selection-size').textContent='';$('stats').textContent='';}
 function updateShapeTab(){const on=!!pickedShape();document.querySelector('[data-tab="shape"]').hidden=!on;if(!on&&!$('ribbon-shape').hidden)showTab('home');}
 // The gallery of 挿入 → 図形: Excel's groups, each shape drawn as an outline. 図形の変更 shows it too, to change the
 // form of the chosen shape (not into a line).
 function galleryIcon(item){const base=S.fromGallery(item),line=S.isLine(item.shape),it={...base,s:{...(base.s||{}),fill:'none',line:'#404040',lineWidth:0.75},flipV:line,w:20,h:line?20:18};
   const art=S.shapeSvgBody(it,it.w,it.h,'gallery-'+Math.random().toString(36).slice(2,8));
   return '<svg width="22" height="22" viewBox="-1 -2 22 22" aria-hidden="true">'+(art.defs?'<defs>'+art.defs+'</defs>':'')+art.body+(item.textbox?'<text x="10" y="13" font-size="9" text-anchor="middle" fill="#404040">A</text>':'')+'</svg>';}
 function openGallery(button,mode){const g=$('shape-gallery');galleryMode=mode;if(!g.dataset.built){g.innerHTML=S.GALLERY.map(([group,items],gi)=>'<h3>'+C.esc(group)+'</h3><div class="gallery-items">'+
     items.map((item,i)=>'<button type="button" data-gallery="'+gi+':'+i+'" title="'+C.esc(item.name||(item.textbox?'テキスト ボックス':S.nameOf(item.shape)))+'">'+galleryIcon(item)+'</button>').join('')+'</div>').join('');g.dataset.built='1';}
   for(const b of g.querySelectorAll('[data-gallery]')){const [gi,i]=b.dataset.gallery.split(':').map(Number);b.disabled=mode==='change'&&S.isLine(S.GALLERY[gi][1][i].shape);}
   g.hidden=false;const r=button.getBoundingClientRect();g.style.left=Math.max(4,Math.min(r.left,innerWidth-g.offsetWidth-4))+'px';g.style.top=r.bottom+2+'px';g.querySelector('button:not([disabled])')?.focus();}
 function closeGallery(){$('shape-gallery').hidden=true;}
 function beginDrawing(item){commit();drawingItem=item;viewport.classList.add('drawing');say('シートの上をドラッグして図形を描きます（Shiftで縦横比を保つ・線は45°ずつ）。クリックだけでも置けます。Escで取り消し');focusGrid();}
 function endDrawing(){drawingItem=null;viewport.classList.remove('drawing');}
 function changeShape(item){const p=pickedShape();if(!p||S.isLine(item.shape))return;transaction(()=>{p.shape=item.shape;delete p.adj;if(item.textbox)p.textbox=true;else delete p.textbox;});focusGrid();}
 // The box a drag from the start point draws: with Shift a square (a circle), or a line at a multiple of 45°. A line
 // keeps its direction in its flips; other shapes are drawn the same whichever way the drag goes.
 function drawnBox(d,pt,shiftKey){const line=S.isLine(d.item.shape);let dx=pt.x-d.start.x,dy=pt.y-d.start.y;
   if(shiftKey){if(line){const len=Math.hypot(dx,dy),a=Math.round(Math.atan2(dy,dx)/(Math.PI/4))*Math.PI/4;dx=len*Math.cos(a);dy=len*Math.sin(a);}else{const m=Math.max(Math.abs(dx),Math.abs(dy));dx=(dx<0?-1:1)*m;dy=(dy<0?-1:1)*m;}}
   return {left:Math.min(d.start.x,d.start.x+dx),top:Math.min(d.start.y,d.start.y+dy),w:Math.round(Math.abs(dx)),h:Math.round(Math.abs(dy)),flipH:line&&dx<0,flipV:line&&dy<0};}
 function drawnShape(d,box){const s=sheet(),p={id:uid('shape-'),...S.fromGallery(d.item),r:0,c:0,x:0,y:0,w:Math.min(10000,box.w),h:Math.min(10000,box.h)};if(box.flipH)p.flipH=true;if(box.flipV)p.flipV=true;placePicture(s,p,box.left,box.top);return p;}
 function startDraw(e){e.preventDefault();e.stopPropagation();commit();if(picked){if(shapeTyping)finishTyping();picked=null;renderPictures();}shapeDrag={kind:'draw',item:drawingItem,start:surfacePoint(e),moved:false};}
 // Excel's size for a shape placed with a click: 2.54cm square (a line 2.54cm across, a text box wide enough for a few words).
 function finishDraw(d,pt,shiftKey){$('pictures').querySelector('.drawing-preview')?.remove();endDrawing();const item=d.item,line=S.isLine(item.shape);
   const box=d.moved?drawnBox(d,pt,shiftKey):{left:d.start.x,top:d.start.y,w:item.textbox?160:96,h:line?0:item.textbox?40:96,flipH:false,flipV:false};
   const p=drawnShape(d,box);if(addShape(p,'図形を挿入しました。文字を打つと図形に入ります。')&&item.textbox&&startTyping())caretEnd();}
 // Pointer: a shape is chosen and dragged by its form or its text, and sized, turned and adjusted by its handles.
 $('pictures').addEventListener('pointerdown',e=>{if(e.button!==0)return;if(drawingItem){startDraw(e);return;}const el=e.target.closest('[data-shape]');if(!el)return;
   e.preventDefault();e.stopPropagation();commit();const s=sheet(),p=(s.shapes||[]).find(x=>x.id===el.dataset.shape);if(!p)return;const handle=e.target.dataset.handle,adj=e.target.dataset.adj;
   // A second click on the chosen shape soon after the first is a double-click, which starts typing as in Excel (the
   // first press draws the shape again with its handles, so the browser's dblclick may not come). It is a double-click
   // only if the button comes up without a drag.
   const now=Date.now(),again=p.id===picked&&now-lastPress.t<500&&Math.hypot(e.clientX-lastPress.x,e.clientY-lastPress.y)<6&&!handle&&adj===undefined;lastPress={t:now,x:e.clientX,y:e.clientY};
   if(picked!==p.id)pick(p.id,{focus:false});
   shapeDrag={kind:adj!==undefined?'adj':handle==='rot'?'rot':handle==='start'||handle==='end'?'end':handle?'size':'move',handle,adj:+adj,id:p.id,start:surfacePoint(e),p0:C.clone(p),box0:shapeBox(s,p),before:checkpoint(),moved:false,copy:e.ctrlKey,again};
   focusGrid();});
 $('pictures').addEventListener('contextmenu',e=>{if(e.target.closest('[data-shape],[data-picture]'))e.preventDefault();});
 function dragShape(d,p,pt,e){const s=sheet(),p0=d.p0,b=d.box0;
   if(d.kind==='move'){let dx=pt.x-d.start.x,dy=pt.y-d.start.y;if(e.shiftKey){if(Math.abs(dx)>Math.abs(dy))dy=0;else dx=0;}placePicture(s,p,b.left+dx,b.top+dy);return;}
   if(d.kind==='rot'){let a=Math.atan2(pt.y-b.cy,pt.x-b.cx)*180/Math.PI+90;a=e.shiftKey?Math.round(a/15)*15:Math.round(a);a=(a%360+360)%360;if(a)p.rot=a;else delete p.rot;return;}
   const L=inBox(p0,b,pt);
   if(d.kind==='adj'){const x=p0.flipH?p0.w-L.x:L.x,y=p0.flipV?p0.h-L.y:L.y,all=S.adjustTo(p0.shape,p0.w,p0.h,p0.adj||{},d.adj,x,y),base=S.adjustValues(p0.shape,{}),adj={};
     for(const [k,v] of Object.entries(all))if(v!==base[k])adj[k]=v;if(Object.keys(adj).length)p.adj=adj;else delete p.adj;return;}
   // Sizing and the ends of a line work in the box before it was turned; the side or end held stays where it is.
   let x1,x2,y1,y2,flipX=false,flipY=false;
   if(d.kind==='end'){const a=[p0.flipH?p0.w:0,p0.flipV?p0.h:0],z=[p0.flipH?0:p0.w,p0.flipV?0:p0.h],fixed=d.handle==='start'?z:a;let mx=L.x,my=L.y;
     if(e.shiftKey){const len=Math.hypot(mx-fixed[0],my-fixed[1]),ang=Math.round(Math.atan2(my-fixed[1],mx-fixed[0])/(Math.PI/4))*Math.PI/4;mx=fixed[0]+len*Math.cos(ang);my=fixed[1]+len*Math.sin(ang);}
     const start=d.handle==='start'?[mx,my]:fixed,end=d.handle==='start'?fixed:[mx,my];x1=Math.min(start[0],end[0]);x2=Math.max(start[0],end[0]);y1=Math.min(start[1],end[1]);y2=Math.max(start[1],end[1]);
     p.flipH=start[0]>end[0];p.flipV=start[1]>end[1];if(!p.flipH)delete p.flipH;if(!p.flipV)delete p.flipV;}
   else{const [hx,hy]=HANDLES[d.handle],centre=e.ctrlKey;
     // The point held: the opposite side, or with Ctrl the centre. The side dragged goes to the pointer, and past the
     // point held it turns the shape over, as in Excel.
     const fx=centre?p0.w/2:hx===0?p0.w:0,fy=centre?p0.h/2:hy===0?p0.h:0;let dx=hx===.5?null:L.x-fx,dy=hy===.5?null:L.y-fy;
     if(e.shiftKey&&dx!==null&&dy!==null&&p0.w&&p0.h){const bw=centre?p0.w/2:p0.w,bh=centre?p0.h/2:p0.h,k=Math.max(Math.abs(dx)/bw,Math.abs(dy)/bh);dx=(dx<0?-1:1)*bw*k;dy=(dy<0?-1:1)*bh*k;}
     const span=(h,f,dv,size)=>dv===null?[0,size,false]:centre?[f-Math.abs(dv),f+Math.abs(dv),h===0?dv>0:dv<0]:[Math.min(f,f+dv),Math.max(f,f+dv),h===0?dv>0:dv<0];
     [x1,x2,flipX]=span(hx,fx,dx,p0.w);[y1,y2,flipY]=span(hy,fy,dy,p0.h);
     if(flipX){if(p0.flipH)delete p.flipH;else p.flipH=true;}else if(p0.flipH)p.flipH=true;else delete p.flipH;
     if(flipY){if(p0.flipV)delete p.flipV;else p.flipV=true;}else if(p0.flipV)p.flipV=true;else delete p.flipV;}
   p.w=Math.round(Math.min(10000,x2-x1));p.h=Math.round(Math.min(10000,y2-y1));
   const [cx,cy]=turn((x1+x2)/2-p0.w/2,(y1+y2)/2-p0.h/2,p0.rot||0);centreAt(s,p,b.cx+cx,b.cy+cy,b.shift);}
 document.addEventListener('pointermove',e=>{const d=shapeDrag;if(!d)return;const s=sheet(),pt=surfacePoint(e);
   if(!d.moved&&Math.hypot(pt.x-d.start.x,pt.y-d.start.y)*zoomFactor()<3)return;d.moved=true;
   if(d.kind==='draw'){const box=drawnBox(d,pt,e.shiftKey),p=drawnShape(d,box),el=shapeElement(s,p,'drawing');el.classList.add('drawing-preview');const old=$('pictures').querySelector('.drawing-preview');if(old)old.replaceWith(el);else $('pictures').append(el);return;}
   const p=(s.shapes||[]).find(x=>x.id===d.id);if(!p)return;dragShape(d,p,pt,e);redrawShape(p);placeShapeEditor();});
 document.addEventListener('pointerup',e=>{const d=shapeDrag;if(!d)return;shapeDrag=null;if(d.kind==='draw'){finishDraw(d,surfacePoint(e),e.shiftKey);return;}if(!d.moved){if(d.again&&startTyping())caretEnd();focusGrid();return;}
   const s=sheet(),p=(s.shapes||[]).find(x=>x.id===d.id);
   // Ctrl+drag leaves the shape where it was and puts a copy where it was dragged, as in Excel.
   if(p&&d.kind==='move'&&d.copy&&e.ctrlKey){const copy={...C.clone(p),id:uid('shape-')};for(const k of ['r','c','x','y'])p[k]=d.p0[k];s.shapes.push(copy);picked=copy.id;}
   if(JSON.stringify(d.before.book)!==JSON.stringify(book)){history.push(d.before);if(history.length>100)history.shift();future=[];}render();focusGrid();});
 // Keys while a shape is chosen (#shape-editor has the focus).
 function shapeKeydown(e){if(e.isComposing||shapeComposing)return;const cmd=e.ctrlKey||e.metaKey,p=pickedShape();if(!p)return;
   if(shapeTyping){if(e.key==='Escape'){e.preventDefault();finishTyping();focusGrid();}else if(e.key==='Tab'){e.preventDefault();shapeEditor.setRangeText('\t',shapeEditor.selectionStart,shapeEditor.selectionEnd,'end');placeShapeEditor();}return;}
   if(drawingItem&&e.key==='Escape'){e.preventDefault();endDrawing();say('図形の挿入を取り消しました');return;}
   if(e.key==='Delete'||e.key==='Backspace'){e.preventDefault();removeShape(p.id);return;}
   if(e.key==='Escape'){e.preventDefault();unpick();return;}
   if((e.key==='Enter'||e.key==='F2')&&!cmd){e.preventDefault();if(startTyping())caretEnd();return;}
   const arrows={ArrowUp:[0,-1],ArrowDown:[0,1],ArrowLeft:[-1,0],ArrowRight:[1,0]};if(arrows[e.key]&&!cmd&&!e.altKey){e.preventDefault();nudge(...arrows[e.key]);return;}
   if(e.key==='Tab'){e.preventDefault();cycle(e.shiftKey?-1:1);return;}
   if(cmd){const k=e.key.toLowerCase(),styles={b:'bold',i:'italic',u:'underline'};
     if(k==='z'){e.preventDefault();undo(e.shiftKey);}else if(k==='y'){e.preventDefault();undo(true);}else if(styles[k]){e.preventDefault();shapeFormat({[styles[k]]:!S.look(p)[styles[k]]});}
     else if(k==='d'){e.preventDefault();duplicateShape();}else if(k==='s'){e.preventDefault();openHandoff();}else if(k==='a'){e.preventDefault();}
     else if(k==='f'||k==='h'){e.preventDefault();unpick();find(k==='h');}}}
 shapeEditor.addEventListener('keydown',shapeKeydown);
 shapeEditor.addEventListener('beforeinput',e=>{if(!shapeTyping&&!startTyping())e.preventDefault();});
 shapeEditor.addEventListener('compositionstart',()=>{shapeComposing=true;if(!shapeTyping&&!startTyping())blockedComposition=true;});
 shapeEditor.addEventListener('compositionend',()=>{shapeComposing=false;if(blockedComposition){blockedComposition=false;shapeEditor.value=pickedShape()?.text??'';}else placeShapeEditor();});
 shapeEditor.addEventListener('input',()=>{if(shapeTyping)placeShapeEditor();});
 // Copy, cut and paste of a chosen shape. Excel takes a shape from the browser only as a picture (PNG): it is drawn with
 // its text and turned as it is. The page keeps the shape itself too, and a paste of that same picture (the same size)
 // puts the shape back as a shape.
 function shapePng(p){const st=S.look(p),measure=(t,size)=>{measureCtx.font=(st.italic?'italic ':'')+(st.bold?'700 ':'400 ')+size+'pt "'+st.font+'", sans-serif';return measureCtx.measureText(t).width;};
   return S.shapePicture(p,S.isLine(p.shape)?'':C.shapeText(book,sheet(),p,renderCache),measure);}
 async function copyShape(cut=false){const p=pickedShape();if(!p)return;const pic=shapePng(p);shapeClip={shape:C.clone(p),w:pic.w,h:pic.h};
   try{await navigator.clipboard.write([new ClipboardItem({'image/png':pngBlob(C.pictureSrc(pic.svg),pic.w,pic.h)})]);}catch(e){shapeClip.local=true;}
   if(cut)removeShape(p.id,'図形を切り取りました');else say('図形をコピーしました。このシートやほかのシートで貼り付けられます（Excelには図として貼り付けられます）');focusGrid();}
 function pasteShape(){const s=sheet(),src=C.clone(shapeClip.shape),p=pickedShape();let copy;
   if(p)copy=copyOf({...src,r:p.r,c:p.c,x:p.x,y:p.y},10,10);else{copy={...src,id:uid('shape-'),r:active[0],c:active[1],x:0,y:0};}
   if(copy.textLink!==undefined&&C.cellRefProblem(s,copy.textLink))delete copy.textLink;for(const [n,ref] of Object.entries(copy.bind||{}))if(C.cellRefProblem(s,ref))copy.bind[n]='#REF!';
   addShape(copy,'図形を貼り付けました');}
 function imageSize(blob){return new Promise(ok=>{const url=URL.createObjectURL(blob),i=new Image();i.onload=()=>{URL.revokeObjectURL(url);ok({w:i.naturalWidth,h:i.naturalHeight});};i.onerror=()=>{URL.revokeObjectURL(url);ok(null);};i.src=url;});}
 // A picture on the clipboard is the copied shape when it has the size of the shape's picture.
 async function pasteImage(image){if(shapeClip){const size=await imageSize(image);if(size&&size.w===shapeClip.w&&size.h===shapeClip.h){pasteShape();return;}}insertPicture(image).catch(error);}
 document.addEventListener('copy',e=>{if(document.activeElement!==shapeEditor||shapeTyping||!pickedShape())return;e.preventDefault();copyShape(false);});
 document.addEventListener('cut',e=>{if(document.activeElement!==shapeEditor||shapeTyping||!pickedShape())return;e.preventDefault();copyShape(true);});
 document.addEventListener('paste',e=>{if(document.activeElement!==shapeEditor||shapeTyping||modalOpen())return;e.preventDefault();
   const html=e.clipboardData.getData('text/html'),text=e.clipboardData.getData('text/plain'),image=[...e.clipboardData.files].find(f=>PICTURE_TYPE.test(f.type));
   if(image&&isPictureOnly(html,text)){pasteImage(image);return;}if(shapeClip?.local&&!html&&!text.trim()&&!image){pasteShape();return;}unpick();pastePayload(html,text);});
 $('insert-shape').addEventListener('click',e=>openGallery(e.currentTarget,'insert'));
 $('shape-insert').addEventListener('click',e=>openGallery(e.currentTarget,'insert'));
 $('shape-change').addEventListener('click',e=>openGallery(e.currentTarget,'change'));
 $('shape-gallery').addEventListener('click',e=>{const b=e.target.closest('[data-gallery]');if(!b||b.disabled)return;const [gi,i]=b.dataset.gallery.split(':').map(Number),item=S.GALLERY[gi][1][i];closeGallery();
   if(galleryMode==='change')changeShape(item);else beginDrawing(item);});
 $('shape-gallery').addEventListener('keydown',e=>{if(e.key==='Escape'){e.preventDefault();closeGallery();focusGrid();}});
 document.addEventListener('pointerdown',e=>{if(!$('shape-gallery').hidden&&!e.target.closest('#shape-gallery,#insert-shape,#shape-insert,#shape-change'))closeGallery();},true);
 $('shape-fill').addEventListener('change',e=>shapeFormat({fill:e.target.value}));$('shape-fill-none').addEventListener('click',()=>shapeFormat({fill:'none'}));
 $('shape-line').addEventListener('change',e=>shapeFormat({line:e.target.value}));$('shape-line-none').addEventListener('click',()=>shapeFormat({line:'none'}));
 $('shape-line-width').addEventListener('change',e=>shapeFormat({lineWidth:+e.target.value}));$('shape-line-dash').addEventListener('change',e=>shapeFormat({lineDash:e.target.value}));
 $('shape-head').addEventListener('change',e=>shapeFormat({headEnd:e.target.value}));$('shape-tail').addEventListener('change',e=>shapeFormat({tailEnd:e.target.value}));
 $('shape-width').addEventListener('change',e=>sizeTo('w',e.target.value));$('shape-height').addEventListener('change',e=>sizeTo('h',e.target.value));
 Object.assign(actions,{textbox:()=>beginDrawing(S.GALLERY.flatMap(([,items])=>items).find(i=>i.textbox)),'shape-front':()=>reorder('front'),'shape-back':()=>reorder('back'),
   'shape-forward':()=>reorder('forward'),'shape-backward':()=>reorder('backward'),'shape-rot-right':()=>rotateBy(90),'shape-rot-left':()=>rotateBy(-90),'shape-flip-v':()=>flip('v'),'shape-flip-h':()=>flip('h')});
 {const cellCopy=actions.copy;actions.copy=()=>pickedShape()?copyShape():cellCopy();}
 // The state handed to the AI: the whole book with the view and the pictures in use. It is taken once each time the
 // dialog opens, so that switching between TOON and JSON shows the same state.
 function handoffState(){commit();const state=C.clone(book);state.view={...state.view,zoom:book.view?.zoom??100,selection:{...selected},active:[...active],scrollTop:viewport.scrollTop,scrollLeft:viewport.scrollLeft};const used={};for(const s of state.sheets)for(const p of s.images||[])if(assets.has(p.asset))used[p.asset]=assets.get(p.asset);if(Object.keys(used).length)state.assets=used;return {schema:'excel-html-state/v1',workbookId:baseline.id,baseRevision:baseline.revision,exportedAt:new Date().toISOString(),workbook:state};}
 let handoff=null;
 // The text in the chosen format (TOON unless JSON is chosen). If it cannot be written, the reason is shown instead.
 function showHandoff(){const format=document.querySelector('input[name="handoff-format"]:checked')?.value??'toon';let text;try{text=C.stateText(handoff,format);}catch(e){$('handoff-text').value='';$('handoff-result').textContent=e.message;return;}$('handoff-text').value=text;$('handoff-result').textContent=text.length>500000?'テキストが大きい（約'+(text.length/1048576).toFixed(1)+'MB）ため、チャットに貼ると途中で切れることがあります。Claude Codeをこのパソコンで動かしているときは、「テキストをコピー」を押してから伝えれば、貼り付けずに渡せます。そうでなければ、「テキストをエクスポート」で保存したファイルを渡してください。':'';}
 function openHandoff(){handoff=handoffState();showHandoff();$('handoff-dialog').showModal();}
 for(const radio of document.querySelectorAll('input[name="handoff-format"]'))radio.onchange=showHandoff;
 $('handoff').onclick=openHandoff;
 $('copy-state').onclick=async()=>{const text=$('handoff-text').value;if(!text)return;try{await navigator.clipboard.writeText(text);}catch(_){$('handoff-text').select();if(!document.execCommand('copy')){$('handoff-result').textContent='コピーできませんでした。テキストを選択してCtrl+Cを押してください。';return;}}savedState=JSON.stringify(book);$('dirty-state').textContent='編集状態をコピー済み';$('handoff-result').textContent='編集状態をコピーしました';};
 $('download-state').onclick=()=>{const text=$('handoff-text').value;if(!text)return;const blob=new Blob([text],{type:'text/plain;charset=utf-8'}),url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download=book.title.replace(/[\\/:*?"<>|]/g,'_')+'-edits.txt';a.click();setTimeout(()=>URL.revokeObjectURL(url),3000);savedState=JSON.stringify(book);$('dirty-state').textContent='編集状態を書き出し済み';$('handoff-result').textContent='テキストのダウンロードを開始しました';};
 $('help-open').onclick=()=>$('help-dialog').showModal();window.addEventListener('beforeunload',e=>{if(dirty()){e.preventDefault();e.returnValue='';}});
 for(const dlg of document.querySelectorAll('dialog'))dlg.addEventListener('close',focusGrid);
 document.addEventListener('keydown',e=>{if((e.ctrlKey||e.metaKey)&&e.key.toLowerCase()==='s'&&!modalOpen()){e.preventDefault();openHandoff();}});
 if(book.view?.active)active=book.view.active;if(book.view?.selection)selected=book.view.selection;anchor=[...active];render();viewport.scrollTop=book.view?.scrollTop??0;viewport.scrollLeft=book.view?.scrollLeft??0;focusGrid();
})();
