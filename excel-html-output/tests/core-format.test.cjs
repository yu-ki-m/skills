// core.js: the lines of a merged cell's edges (mergeStyle) and what a cell needs to hold of a style (ownStyle).
const test=require('node:test'),assert=require('node:assert/strict'),C=require('../assets/core.js');
const make=()=>({schema:C.SCHEMA,id:'test',revision:'draft',title:'test',activeSheet:'s',sheets:[{id:'s',name:'Sheet1',rows:30,cols:15,cells:{},merges:[],rowHeights:[],colWidths:[]}]});
const R='2px solid #ff0000',B='1px dotted #000000';
const edges=st=>[st.borderTop,st.borderRight,st.borderBottom,st.borderLeft];

test('a merged cell written by hand keeps its lines on its top-left cell (SKILL.md); mergeStyle draws them on its edges',()=>{
  const w=make(),s=w.sheets[0],m=C.range('B2:D3');s.merges=[m];s.cells={B2:{t:'s',v:'x',s:{fill:'#ffff00',borderTop:R,borderRight:R,borderBottom:R,borderLeft:R}}};
  const st=C.mergeStyle(w,s,m);
  assert.deepEqual(edges(st),[R,R,R,R]);assert.equal(st.fill,'#ffff00','the other formats are the top-left cell\'s');
});

test('a merged cell as Excel keeps it (each line on the cells along its edge) is drawn with those lines; an edge cell\'s line is drawn over the top-left cell\'s',()=>{
  const w=make(),s=w.sheets[0],m=C.range('B2:C3');s.merges=[m];
  s.cells={B2:{t:'s',v:'x',s:{borderTop:R,borderLeft:R,borderBottom:B}},C2:{t:'s',v:'',s:{borderTop:R,borderRight:R}},B3:{t:'s',v:'',s:{borderBottom:R,borderLeft:R}},C3:{t:'s',v:'',s:{borderRight:R,borderBottom:R}}};
  assert.deepEqual(edges(C.mergeStyle(w,s,m)),[R,R,R,R],'B3 (bottom-left) gives the bottom line, not B2\'s dotted one');
  delete s.cells.B3.s.borderBottom;
  assert.equal(C.mergeStyle(w,s,m).borderBottom,B,'without a line along the bottom edge, the top-left cell\'s');
});

test('ownStyle keeps what differs from the sheet\'s default style (the book\'s and the sheet\'s defaults count)',()=>{
  const w=make(),s=w.sheets[0];
  assert.equal(C.ownStyle(w,s,C.style(w,s,{s:{bold:false,size:11}})),undefined,'the default style itself');
  assert.deepEqual(C.ownStyle(w,s,{...C.style(w,s,{}),bold:true,fill:'#ffff00'}),{bold:true,fill:'#ffff00'});
  w.defaultStyle={size:10};s.defaultStyle={fill:'#eeeeee'};
  assert.deepEqual(C.ownStyle(w,s,{...C.style(w,s,{}),size:11,fill:'#eeeeee'}),{size:11},'11pt differs from the book\'s 10pt; the sheet\'s fill is its default');
  assert.equal(C.ownStyle(w,s,undefined),undefined);
});
