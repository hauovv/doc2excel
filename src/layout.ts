/** Pure, deterministic document-to-editable-cell layout. No Excel input/output. */
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {normalizePdfAlignment} from './pdf-alignment.ts';
import {estimateTextHeight, measureTextWidth} from './text-metrics.ts';
import {planParagraphGeometry} from './paragraph-geometry.ts';
import type {ParagraphGeometry} from './paragraph-geometry.ts';
import {getDisplayText} from './display-text.ts';
import {planPdfFlow} from './pdf-flow.ts';
import {buildSelectionGroups} from './selection-groups.ts';
import type {DisplayEdit} from './types.ts';
import type {DocumentSource, LayoutOptions, LayoutResult, SourceBlock, SourceParagraph, SourceTableData, SourceTableCell, SourcePart, DisplayInsertion, LayoutUnit, StyleProperties, StyleRecord, StyleDefinition, BorderSide, LayoutTable, FlattenedTable, CellRecord, LayoutMerge, LayoutSheet} from './types.ts';

interface Rectangle {row:number; lastRow:number; startCol:number; endCol:number; unit?:LayoutUnit; style:StyleProperties; table:boolean}
interface RegisteredPart {id:string; text:string; p:SourceParagraph; loc:string}
interface NormalizedTable extends SourceTableData {cells:SourceTableCell[]; nr:number; nc:number; cuts:number[]; width:number}
interface TextPlacement {text:string; id:string; sourceParts:SourcePart[]; sc:number; ec:number; start:number; end:number; style:StyleProperties; kind:string; tableId?:string; parentTableId?:string; fragment?:number; displayInsertions?:DisplayInsertion[]; displayEdits?:DisplayEdit[]; continuationOf?:string}
interface PreparedCell {c:SourceTableCell; ps:SourceParagraph[]; sp:SourcePart[]; text:string; displayLength:number; displayInsertions:DisplayInsertion[]; sc:number; ec:number; style:StyleProperties; needed:number; rs:number; id:string}

const NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const xml=(v:unknown):string=>String(v??'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&apos;');
export const columnName=(n:number):string=>{let s='';for(;n;n=Math.floor((n-1)/26))s=String.fromCharCode(65+(n-1)%26)+s;return s;};
const json=JSON.stringify,round=(n:number):number=>Math.round(n*1000)/1000;
const finite=(n:unknown,fallback=0):number=>Number.isFinite(Number(n))?Number(n):fallback;
const clamp=(v:number,a:number,b:number):number=>Math.max(a,Math.min(b,v));
const textOf=(p:SourceParagraph | undefined):string=>typeof p?.text==='string'?p.text:'';
const hash=(s:string):string=>createHash('sha256').update(s).digest('hex');
const copy=<T>(o:T):T=>JSON.parse(JSON.stringify(o)) as T;
const isTable=(b:SourceBlock):boolean=>b?.type==='table'||!!b?.table||Array.isArray(b?.cells);

export function buildLayout(source:DocumentSource,options:LayoutOptions={}):LayoutResult{
 const alignment=options.normalizePdfAlignment===false?{source,changes:[],ruleVersion:null}:normalizePdfAlignment(source);
 source=alignment.source;
 const WIDTH=finite(options.widthPt,510.24),MAX_COLS=clamp(finite(options.maxColumns,160),8,200);
 const FONT=options.fontName||'바탕',MAX_HEIGHT=400,MAX_TEXT=30000;
 const title=source.title||source.source?.title||'문서';
 const warnings:string[]=[],warningSet=new Set<string>();
 const warn=(s:string):void=>{if(!warningSet.has(s)){warningSet.add(s);warnings.push(s);}};
 const units:LayoutUnit[]=[],unitIds=new Set<string>(),rects:Rectangle[]=[],tables:LayoutTable[]=[],flattenedTables:FlattenedTable[]=[],rowHeights=new Map<number,number>([[1,8]]),breakRows:number[]=[];
 const parts=new Map<string,RegisteredPart>(),objectKeys=new WeakMap<SourceParagraph,string>(),covered=new Map<string,string>(),rawIdCounts=new Map<string,number>();
 let nextId=0,row=2,area='본문',chapter='',section='',article='',paragraph='',item='',sourceTableCount=0,nestedTableCount=0;
 const sections=source.sections||[];
 const sourceRoots=[...(source.blocks||[]).map((b,i)=>({b,loc:'blocks/'+i,aux:false})),
  ...(source.auxiliaryTables||[]).map((b,i)=>({b:b.type?b:{id:b.id||'aux/table/'+i,type:'table',table:b.table||b},loc:'auxiliaryTables/'+i,aux:true})),
  ...(source.additionalParagraphs||[]).map((b,i)=>({b,loc:'additionalParagraphs/'+i,aux:true})),
  ...(source.excludedParagraphs||[]).map((b,i)=>({b,loc:'excludedParagraphs/'+i,aux:true}))];
 function registerParagraph(p:SourceParagraph,loc:string):void{
  if(!p||typeof p!=='object'||!textOf(p).trim())return;
  if(objectKeys.has(p))return;
  if(p.id)rawIdCounts.set(p.id,(rawIdCounts.get(p.id)||0)+1);
  let id=String(p.id||'source/'+loc),text=textOf(p);
  if(parts.has(id)&&parts.get(id)!.text!==text){let n=2;while(parts.has(id+'~'+n))n++;warn('Duplicate paragraph identifier with different text was disambiguated.');id+='~'+n;}
  objectKeys.set(p,id);
  if(!parts.has(id))parts.set(id,{id,text,p,loc});
 }
 function registerBlock(b:SourceBlock,loc:string,depth=0):void{
  if(depth>32)throw new Error('Source table nesting exceeds 32 levels.');
  if(isTable(b)){
   sourceTableCount++;if(depth)nestedTableCount++;
   const t=b.table||b;
   for(let i=0;i<(t.cells||[]).length;i++){
    const c=t.cells![i];
    if(c.paragraphs?.length)c.paragraphs.forEach((p,j)=>registerParagraph(p,loc+'/cells/'+i+'/p/'+j));
    else if(typeof c.text==='string'&&c.text.trim()){
     c._layoutParagraph={id:`${b.id||loc}/cell/${i}`,text:c.text,style:c.style||{}};
     registerParagraph(c._layoutParagraph,loc+'/cells/'+i+'/text');
    }
    (c.nestedTables||[]).forEach((x,j)=>registerBlock(x,loc+'/cells/'+i+'/nested/'+j,depth+1));
   }
  }else registerParagraph(b,loc);
 }
 // The caller's source is never mutated. Synthetic paragraph fallbacks belong to a copy.
 const roots=sourceRoots.map(({b,...m})=>({b:copy(b),...m}));
 roots.forEach(({b,loc})=>registerBlock(b,loc));
 const pdfFlow=planPdfFlow(roots.filter(root=>!root.aux).map(root=>root.b),{format:source.format||source.source?.format||'',enabled:options.normalizePdfFlow!==false,sections});
 const flowGroups=new Map<SourceParagraph,Array<{paragraph:SourceParagraph;separator:''|' '}>>(),flowOwners=new Map<SourceParagraph,SourceParagraph>();
 const flowHidden=new Map<SourceParagraph,'page-footer'|'joined-continuation'>();
 for(const p of pdfFlow.footers)if(p.id&&rawIdCounts.get(p.id)===1)flowHidden.set(p,'page-footer');
 for(const group of pdfFlow.continuationGroups){
  const a=group.anchor,b=group.continuation,leader=flowOwners.get(a)||a;
  if(!a.id||!b.id||rawIdCounts.get(a.id)!==1||rawIdCounts.get(b.id)!==1||flowOwners.has(b)||flowHidden.has(b))continue;
  const members=flowGroups.get(leader)||[];
  if(textOf(leader).length+members.reduce((n,m)=>n+textOf(m.paragraph).length+1,0)+textOf(b).length+1>MAX_TEXT)continue;
  members.push({paragraph:b,separator:group.separator});flowGroups.set(leader,members);flowOwners.set(b,leader);flowHidden.set(b,'joined-continuation');
 }
 const hiddenRows=new Set<number>();
 const geometry=options.normalizeContinuationIndent===false?new Map<SourceParagraph,ParagraphGeometry>():planParagraphGeometry(roots.filter(root=>!root.aux).map(root=>root.b),{
  format:source.format||source.source?.format||'',
  measureWidth:(text:string)=>measureTextWidth(text,{fontName:FONT,fontSizePt:14,bold:false,measureText:options.measureText}),
 });
 for(const [p,adjustment] of geometry)if(!p.id||(rawIdCounts.get(p.id)||0)!==1||(rawIdCounts.get(adjustment.continuationOf)||0)!==1)geometry.delete(p);
 const singleLineParents=new Set<SourceParagraph>();
 function sectionWidth(index:number):number{
  const p=sections[index]?.page||{},m=p.marginsPt||{};
  return Math.max(100,finite(p.widthPt,595.28)-finite(m.left,42.51)-finite(m.right,42.51));
 }
 function paraBounds(p:SourceParagraph):[number,number]{
  const scale=WIDTH/sectionWidth(p.sectionIndex||0),style=p.style||{};
  const left=clamp(finite(style.marginLeftPt)*scale+(geometry.get(p)?.additionalLeftPt||0),0,WIDTH*.65);
  const right=singleLineParents.has(p)?WIDTH:clamp(WIDTH-Math.max(0,finite(style.marginRightPt))*scale,left+Math.min(100,WIDTH*.3),WIDTH);
  return [left,right];
 }
 // A confirmed one-line numbered paragraph can need a little of its right margin
 // when reconstructed at the fixed body font. Use only available page space.
 for(const adjustment of geometry.values()){
  const parent=parts.get(adjustment.continuationOf)?.p;
  if(!parent||!Array.isArray(parent.lineSegments)||parent.lineSegments.length!==1||finite(parent.style?.marginRightPt)<=0)continue;
  const [left,right]=paraBounds(parent),needed=measureTextWidth(textOf(parent),{fontName:FONT,fontSizePt:14,bold:false,measureText:options.measureText})+10;
  if(needed>right-left&&needed<=WIDTH-left&&WIDTH-right<=28)singleLineParents.add(parent);
 }
 function normalizedTable(b:SourceBlock):NormalizedTable{
  const t=b.table||b,cells=t.cells||[];
  const nr=cells.reduce((m,c)=>Math.max(m,finite(c.row)+Math.max(1,finite(c.rowSpan,1))),Math.max(1,finite(t.rows)));
  const nc=cells.reduce((m,c)=>Math.max(m,finite(c.col)+Math.max(1,finite(c.colSpan,1))),Math.max(1,finite(t.cols)));
  if(!Number.isInteger(nr)||!Number.isInteger(nc)||nr>100000||nc>16384)throw new Error('Table dimensions exceed supported Excel layout limits.');
  let ws=Array.isArray(t.columnWidthsPt)?t.columnWidthsPt.map(v=>Math.max(.1,finite(v,1))):[];
  if(ws.length!==nc){ws=Array(nc).fill(1);warn('A table had incomplete column widths; its columns use equal proportions.');}
  const total=ws.reduce((a,b)=>a+b,0),native=finite(t.widthPt,total),scale=WIDTH/sectionWidth(b.sectionIndex||0);
  const width=clamp(native*scale,Math.min(WIDTH,nc*5),WIDTH);
  const align=String(t.position?.horzAlign||'LEFT').toUpperCase();
  const left=align==='CENTER'?(WIDTH-width)/2:align==='RIGHT'?WIDTH-width:0;
  let x=left;const cuts=[x];for(const w of ws)cuts.push(x+=width*w/total);
  cuts[cuts.length-1]=left+width;
  return {...t,cells,nr,nc,cuts,width};
 }
 const candidateCuts=new Set([0,WIDTH]);
 function addCuts(b:SourceBlock,depth=0):void{
  if(depth>32)return;
  if(isTable(b)){
   const t=normalizedTable(b);
   if(t.nc<=MAX_COLS)for(const x of t.cuts)candidateCuts.add(round(x));
   for(const c of t.cells)for(const n of c.nestedTables||[])addCuts(n,depth+1);
  }else for(const x of paraBounds(b))candidateCuts.add(round(x));
 }
 roots.forEach(({b})=>addCuts(b));
 let cuts=[...candidateCuts].sort((a,b)=>a-b),snap=.3;
 const cluster=(step:number):number[]=>{const a=[0];for(const x of cuts)if(x>0&&x<WIDTH&&x-a.at(-1)!>=step)a.push(x);if(WIDTH-a.at(-1)!<step&&a.length>1)a.pop();a.push(WIDTH);return a;};
 while(cluster(snap).length-1>MAX_COLS)snap*=1.3;
 cuts=cluster(snap);
 if(snap>.3)warn('Dense horizontal boundaries were combined to keep the worksheet within '+MAX_COLS+' content columns.');
 const nearest=(x:number):number=>{let result=0;for(let i=1;i<cuts.length;i++)if(Math.abs(cuts[i]-x)<Math.abs(cuts[result]-x))result=i;return result;};
 function boundsToColumns(left:number,right:number):[number,number]{let a=nearest(left),b=nearest(right);if(b<=a){b=Math.min(cuts.length-1,a+1);if(b<=a)a=b-1;}return [a+2,b+1];}
 function classify(text:string):string{
  const t=text.trim();
  if(t.replace(/\s/g,'')===title.replace(/\s/g,''))return '문서 제목';
  if(/^부\s*칙/.test(t)){area=t;chapter=section=article=paragraph=item='';return '부칙 제목';}
  if(/^\[?별\s*[표지]/.test(t)){area=t;chapter=section=article=paragraph=item='';return '별표 제목';}
  if(/^제\s*\d+\s*장/.test(t)){chapter=t;section=article=paragraph=item='';return '장';}
  if(/^제\s*\d+\s*절/.test(t)){section=t;article=paragraph=item='';return '절';}
  const a=/^(제\s*\d+\s*조(?:\s*의\s*\d+)?)/.exec(t);if(a){article=a[1].replace(/\s/g,'');paragraph=item='';return '조';}
  const p=/^[①-⑳㉑-㊿]/.exec(t);if(p){paragraph=p[0];item='';return '항';}
  const n=/^\d+[.)]\s/.exec(t);if(n){item=n[0].trim();return '호';}
  if(/^[가나다라마바사아자차카타파하][.)]\s/.test(t))return '목';
  return area==='본문'&&!chapter?'문서 정보':area.startsWith('부칙')?'부칙 본문':'본문';
 }
 function styleFor(p:SourceParagraph,table=false,kind=''):StyleProperties{
  const src=p?.style||{};
  let size=table?11:14;
  if(kind==='문서 제목')size=18;
  else if(['장','절','부칙 제목','별표 제목'].includes(kind))size=15;
  const align=src.align&&['left','center','right'].includes(src.align)?src.align:'left';
  return {font:{name:FONT,size,bold:!!src.bold||['문서 제목','장','절','부칙 제목','별표 제목'].includes(kind),italic:false,color:{type:'rgb',value:'FF000000',tint:0}},
   alignment:{horizontal:align,vertical:table?'center':'top',wrapText:true,indent:0,textRotation:0},
   fill:{type:null,color:{type:'rgb',value:'00000000',tint:0}},borders:{left:{style:null,color:null},right:{style:null,color:null},top:{style:null,color:null},bottom:{style:null,color:null}},numberFormat:'@'};
 }
 function estimate(text:string,style:StyleProperties,width:number):number{
  const result=estimateTextHeight(text,{fontName:style.font.name,fontSizePt:style.font.size,bold:style.font.bold,widthPt:width,
   paddingPt:clamp(finite(options.paragraphPaddingPt,8),0,80),lineHeightMultiplier:options.lineHeightMultiplier,measureText:options.measureText});
  for(const message of result.warnings)warn(message);
  return result.heightPt;
 }
 function sourceParts(paragraphs:SourceParagraph[]):SourcePart[]{return paragraphs.filter(p=>textOf(p).trim()).flatMap(p=>{const id=objectKeys.get(p);return id&&!covered.has(id)?[{id,text:textOf(p)}]:[];});}
 function chunks(text:string):Array<{text:string;start:number;end:number}>{
  const result=[];let offset=0;
  while(offset<text.length){let end=Math.min(text.length,offset+MAX_TEXT);if(end<text.length){const nl=text.lastIndexOf('\n',end);if(nl>offset+MAX_TEXT*.6)end=nl+1;if(/[\uD800-\uDBFF]/.test(text[end-1]))end--;}
   result.push({text:text.slice(offset,end),start:offset,end});offset=end;
  }
  return result.length?result:[{text:'',start:0,end:0}];
 }
 function addText({text,id,sourceParts:sp,sc,ec,start,end,style,kind,tableId='',parentTableId='',fragment=0,displayInsertions=[],displayEdits=[],continuationOf}:TextPlacement):LayoutUnit{
  let uid=id+(fragment?'#fragment-'+fragment:'');
  if(unitIds.has(uid)){const base=uid;let n=2;while(unitIds.has(uid))uid=base+'~'+n++;warn('A repeated layout unit identifier was disambiguated.');}
  unitIds.add(uid);
  const range=`${columnName(sc)}${start}:${columnName(ec)}${end}`;
  const u:LayoutUnit={unit_id:uid,ordinal:units.length+1,kind,area,chapter,section,article,paragraph,item,body_text:text,content_sha256:hash(text),source_sheet:1,source_cell:columnName(sc)+start,source_range:range,sourceParts:sp,table_id:tableId,parent_table_id:parentTableId,
   displayPrefix:displayInsertions.length===1&&displayInsertions[0].offset===0?displayInsertions[0].text:'',displayInsertions,
   ...(displayEdits.length?{displayEdits}:{}),...(continuationOf?{continuationOf}:{})};
  units.push(u);rects.push({row:start,lastRow:end,startCol:sc,endCol:ec,unit:u,style,table:!!tableId});
  return u;
 }
 function addParagraph(p:SourceParagraph,{forcedKind,tableId='',aux=false}:{forcedKind?:string;tableId?:string;aux?:boolean}={}):void{
  const sp=sourceParts([p]);if(!sp.length)return;
  const text=textOf(p),prefix=typeof p.displayPrefix==='string'?p.displayPrefix:'',kind=forcedKind||classify(prefix+text),style=styleFor(p,false,kind),[sc,ec]=boundsToColumns(...paraBounds(p));
  const width=cuts[ec-1]-cuts[sc-2],pieces=chunks(text);
  if(pieces.length>1)warn('An exceptionally long source paragraph was divided into linked Excel-safe text fragments.');
  for(let i=0;i<pieces.length;i++){
   const piece=pieces[i],displayInsertions=i===0&&prefix?[{offset:0,text:prefix}]:[];
   const adjustment=geometry.get(p),displayEdits:DisplayEdit[]=[...(adjustment?.displayEdits||[]),...(pdfFlow.paragraphs.get(p)?.displayEdits||[])].flatMap((edit:DisplayEdit)=>{
    const start=Math.max(piece.start,edit.offset),end=Math.min(piece.end,edit.offset+edit.deleteCount);
    return end>start?[{offset:start-piece.start,deleteCount:end-start,text:edit.text}]:[];
   });
   let visibleText=getDisplayText({body_text:piece.text,displayInsertions,displayEdits});
   for(const member of flowGroups.get(p)||[])visibleText+=member.separator+getDisplayText({body_text:textOf(member.paragraph),displayEdits:pdfFlow.paragraphs.get(member.paragraph)?.displayEdits||[],displayInsertions:[]});
   const height=estimate(visibleText,style,width),count=Math.max(1,Math.ceil(height/MAX_HEIGHT));
   if(p.pageBreak&&row>2)breakRows.push(row);
   const fr=pieces.length>1?[{...sp[0],text:piece.text,start:piece.start,end:piece.end}]:sp;
   addText({text:piece.text,id:sp[0].id,sourceParts:fr,sc,ec,start:row,end:row+count-1,style,kind,tableId,fragment:pieces.length>1?i+1:0,displayInsertions,displayEdits,continuationOf:adjustment?.continuationOf});
   for(let r=row;r<row+count;r++){rowHeights.set(r,round(height/count));if(flowHidden.has(p))hiddenRows.add(r);}row+=count;
  }
  covered.set(sp[0].id,text);
 }
 function flatTable(b:SourceBlock,reason:string,parentTableId=''):void{
  const t=b.table||b;warn(reason);
  const tableId=String(b.id||'table/'+(++nextId));
  flattenedTables.push({id:tableId,reason,parentTableId});
  for(const c of t.cells||[]){for(const p of c.paragraphs||(c._layoutParagraph?[c._layoutParagraph]:[]))addParagraph(p,{forcedKind:'표 항목',tableId});for(const n of c.nestedTables||[])addTable(n,tableId);}
  rowHeights.set(row++,8);
 }
 function addTable(b:SourceBlock,parentTableId=''):void{
  const t=normalizedTable(b),tableId=String(b.id||'table/'+(++nextId));
  if(t.nc>MAX_COLS)return flatTable(b,'A table wider than the supported column limit was unfolded into editable cell entries.',parentTableId);
  const grid=t.cuts.map(nearest);
  if(grid.some((v,i)=>i&&v<=grid[i-1])){
   if(cuts.length-1<t.nc)return flatTable(b,'A table with extremely narrow column boundaries was unfolded into editable cell entries.',parentTableId);
   let first=grid[0],last=grid.at(-1)!;
   while(last-first<t.nc){if(first>0)first--;else if(last<cuts.length-1)last++;else break;}
   grid[0]=first;grid[grid.length-1]=last;
   for(let i=1;i<grid.length-1;i++)grid[i]=clamp(grid[i],grid[i-1]+1,last-(grid.length-1-i));
   warn('Extremely narrow table boundaries were expanded to the nearest distinct worksheet columns.');
  }
  const occupancy=new Map();
  for(const c of t.cells){
   const cr=finite(c.row),cc=finite(c.col),rs=Math.max(1,finite(c.rowSpan,1)),cs=Math.max(1,finite(c.colSpan,1));
   if(!Number.isInteger(cr)||!Number.isInteger(cc)||!Number.isInteger(rs)||!Number.isInteger(cs)||cr<0||cc<0||cr+rs>t.nr||cc+cs>t.nc)return flatTable(b,'A table with inconsistent source cell coordinates was unfolded into editable entries.',parentTableId);
   for(let r=cr;r<cr+rs;r++)for(let col=cc;col<cc+cs;col++){const key=r*t.nc+col;if(occupancy.has(key))return flatTable(b,'Overlapping source table cells were unfolded into editable entries to avoid losing text.',parentTableId);occupancy.set(key,true);}
  }
  const totalStart=row,prepared:PreparedCell[]=[],heights:number[]=Array(t.nr).fill(20);
  for(let n=0;n<t.cells.length;n++){
   const c=t.cells[n],ps=c.paragraphs||(c._layoutParagraph?[c._layoutParagraph]:[]),sp=sourceParts(ps);
   const allowed=new Set(sp.map(p=>p.id));
   const kept=ps.filter(p=>!textOf(p).trim()||allowed.has(objectKeys.get(p)||'')),displayInsertions:DisplayInsertion[]=[];
   let text='',displayText='';
   for(const [i,para]of kept.entries()){if(i){text+='\n';displayText+='\n';}const prefix=typeof para.displayPrefix==='string'?para.displayPrefix:'';if(prefix)displayInsertions.push({offset:text.length,text:prefix});text+=textOf(para);displayText+=prefix+textOf(para);}
   const sc=grid[c.col]+2,ec=grid[c.col+Math.max(1,finite(c.colSpan,1))]+1;
   const p=ps.find(p=>textOf(p).trim())||{},style=styleFor(p,true,'표 항목');
   const width=cuts[ec-1]-cuts[sc-2],needed=estimate(displayText,style,width),rs=Math.max(1,finite(c.rowSpan,1));
   prepared.push({c,ps,sp,text,displayLength:displayText.length,displayInsertions,sc,ec,style,needed,rs,id:tableId+'/r'+c.row+'/c'+c.col});
  }
  for(const p of [...prepared].sort((a,b)=>a.rs-b.rs)){
   const sum=heights.slice(p.c.row,p.c.row+p.rs).reduce((a,b)=>a+b,0);
   if(sum<p.needed){const delta=(p.needed-sum)/p.rs;for(let r=p.c.row;r<p.c.row+p.rs;r++)heights[r]+=delta;}
  }
  const physicalStarts=[row];
  for(const h of heights){const count=Math.max(1,Math.ceil(h/MAX_HEIGHT));for(let i=0;i<count;i++)rowHeights.set(row++,round(h/count));physicalStarts.push(row);}
  const nested:Array<{block:SourceBlock}|{paragraph:SourceParagraph;tableId:string}>=[];
  for(const p of prepared){
   const start=physicalStarts[p.c.row],end=physicalStarts[p.c.row+p.rs]-1;
   if(p.text.length>MAX_TEXT||p.displayLength>32767){
    // The text remains fully queryable. A huge cell is unfolded after the table.
    warn('A table cell exceeding Excel text capacity was unfolded after its table.');
    rects.push({row:start,lastRow:end,startCol:p.sc,endCol:p.ec,style:p.style,table:true});
    for(const para of p.ps)nested.push({paragraph:para,tableId});
   }else{
    if(p.sp.length){
     addText({text:p.text,id:p.id,sourceParts:p.sp,sc:p.sc,ec:p.ec,start,end,style:p.style,kind:'표 항목',tableId,parentTableId,displayInsertions:p.displayInsertions});
     for(const part of p.sp)covered.set(part.id,part.text);
    }else rects.push({row:start,lastRow:end,startCol:p.sc,endCol:p.ec,style:p.style,table:true});
   }
   for(const child of p.c.nestedTables||[])nested.push({block:child});
  }
  tables.push({id:tableId,parentTableId,rows:t.nr,cols:t.nc,sourceCells:t.cells.length,startRow:totalStart,endRow:row-1,nestedTables:nested.filter(n=>'block' in n).length});
  rowHeights.set(row++,8);
  if(nested.length){warn('Nested table content is displayed after its containing table, preserving its parent relationship.');for(const n of nested)if('block' in n)addTable(n.block,tableId);else addParagraph(n.paragraph,{forcedKind:'표 항목',tableId});}
 }
 let previousSection=-1,lastBlank=false;
 for(const {b,aux} of roots){
  if(aux){area='부가 본문 및 각주';chapter=section=article=paragraph=item='';}
  if(b.sectionIndex!==undefined&&b.sectionIndex!==previousSection){if(previousSection>=0)breakRows.push(row);previousSection=b.sectionIndex;}
  if(isTable(b)){addTable(b);lastBlank=false;}
  else if(textOf(b).trim()){addParagraph(b,{aux});lastBlank=false;}
  else if(!lastBlank){rowHeights.set(row++,6);lastBlank=true;}
 }
 for(const part of parts.values())if(!covered.has(part.id)){area='추가 본문';addParagraph(part.p,{forcedKind:'부가 본문'});warn('A source paragraph outside the primary flow was retained in an additional-content section.');}
 if(!units.length)throw new Error('No extractable text is available for an editable document.');
 if(row>1048576)throw new Error('The document exceeds the Excel worksheet row limit.');
 assert.equal(covered.size,parts.size,'Not all source paragraphs were preserved.');
 for(const [id,p]of parts)assert.equal(covered.get(id),p.text,'Source paragraph text mismatch: '+id);
 const rowIntervals=new Map<number,Array<[number,number,string]>>();
 for(const r of rects)for(let y=r.row;y<=r.lastRow;y++){
  const items=rowIntervals.get(y)||[];items.push([r.startCol,r.endCol,r.unit?.unit_id||'empty']);rowIntervals.set(y,items);
 }
 for(const [r,items]of rowIntervals){items.sort((a,b)=>a[0]-b[0]);for(let i=1;i<items.length;i++)assert(items[i][0]>items[i-1][1],'Overlapping cell rectangles at row '+r);}
 const styles:StyleRecord[]=[],styleMap=new Map<string,number>(),cells:CellRecord[]=[],merges:LayoutMerge[]=[];
 function styleId(style:StyleProperties):number{const key=json(style);if(!styleMap.has(key)){const id=styles.length;styles.push({style_id:id,properties_json:key});styleMap.set(key,id);}return styleMap.get(key)!;}
 const normalStyle=styleFor({},false);normalStyle.font.size=11;styleId(normalStyle);
 for(const rect of rects){
  const {row:r,lastRow:er,startCol:sc,endCol:ec,unit,table}=rect;
  if(r!==er||sc!==ec)merges.push({sheet_id:1,ordinal:merges.length,range_ref:`${columnName(sc)}${r}:${columnName(ec)}${er}`});
  // Only the anchor and the perimeter need explicit cells; there is no full blank grid.
  const positions=new Set([r+','+sc]);
  if(table){for(let x=sc;x<=ec;x++){positions.add(r+','+x);positions.add(er+','+x);}for(let y=r;y<=er;y++){positions.add(y+','+sc);positions.add(y+','+ec);}}
  for(const pos of positions){const [y,x]=pos.split(',').map(Number),s=copy(rect.style);
   if(table)for(const [side,present]of ([['left',x===sc],['right',x===ec],['top',y===r],['bottom',y===er]] as Array<[BorderSide,boolean]>))if(present)s.borders[side]={style:'thin',color:{type:'rgb',value:'FF444444',tint:0}};
   const anchor=y===r&&x===sc;cells.push([y,x,anchor&&unit?'text':'blank',null,null,styleId(s),anchor&&unit?unit.unit_id:null]);
  }
 }
 cells.sort((a,b)=>a[0]-b[0]||a[1]-b[1]);
 const max_row=row-1,max_col=cuts.length;
 const rows=[...rowHeights].sort((a,b)=>a[0]-b[0]).map(([r,h])=>({sheet_id:1,row_no:r,height_pt:h,attributes_json:json({r:String(r),ht:String(h),customHeight:'1',...(hiddenRows.has(r)?{hidden:'1'}:{})})}));
 const columnItems=[{min_col:1,max_col:1,width:2}];
 for(let i=0;i<cuts.length-1;i++)columnItems.push({min_col:i+2,max_col:i+2,width:round((cuts[i+1]-cuts[i])/6.6)});
 const columns=columnItems.map((c,i)=>({sheet_id:1,ordinal:i,...c,attributes_json:json({min:String(c.min_col),max:String(c.max_col),width:String(c.width),customWidth:'1'})}));
 const settings=[
  {tag:'dimension',xml_text:`<dimension ref="A1:${columnName(max_col)}${max_row}"/>`},
  {tag:'sheetViews',xml_text:'<sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews>'},
  {tag:'sheetFormatPr',xml_text:'<sheetFormatPr defaultRowHeight="15"/>'},
  {tag:'pageMargins',xml_text:'<pageMargins left="0.25" right="0.25" top="0.35" bottom="0.35" header="0.15" footer="0.15"/>'},
  {tag:'pageSetup',xml_text:'<pageSetup paperSize="9" orientation="portrait" fitToWidth="1" fitToHeight="0"/>'}
 ].map((s,i)=>({sheet_id:1,ordinal:i,...s}));
 const sheet:LayoutSheet={sheet_id:1,name:'문서',ordinal:1,max_row,max_col,part_name:'xl/worksheets/sheet1.xml',root_attributes:json({}),cell_records:cells,blank_runs:[],rows,columns,merges,settings};
 const result:LayoutResult={format:'doc2excel-layout/3',engine:'adaptive-source-layout/3.2',units,cells,rows,columns,merges,settings,styles,max_row,max_col,sheet,
  presentation_flow:{groups:[...flowGroups].map(([p,members])=>({leader_unit_id:objectKeys.get(p)!,members:members.map(m=>({unit_id:objectKeys.get(m.paragraph)!,separator:m.separator}))})),hidden_units:[...flowHidden].map(([p,reason])=>({unit_id:objectKeys.get(p)!,reason}))},
  compatibility_parts:[{path:'xl/styles.xml',xml_text:makeStylesXml(styles,FONT)}],
  alignmentNormalization:{ruleVersion:alignment.ruleVersion,changes:alignment.changes},
  tables,flattenedTables,warnings,sourceWarnings:source.warnings||[],metrics:{sourceParagraphs:parts.size,coveredParagraphs:covered.size,sourceCharacters:[...parts.values()].reduce((n,p)=>n+p.text.length,0),units:units.length,tables:tables.length,sourceTables:sourceTableCount,nestedTables:nestedTableCount,flattenedTables:flattenedTables.length,displayPrefixUnits:units.filter(u=>u.displayInsertions.length).length,alignmentCorrections:alignment.changes.length,nonTextObjects:source.sourceObjects?.length??source.stats?.sourceObjects??null,pictureObjects:Array.isArray(source.sourceObjects)?source.sourceObjects.filter(o=>o.kind==='pic').length:null,rows:max_row,columns:max_col,merges:merges.length,styles:styles.length,sourceTextExact:true,nonOverlapping:true,maxRowHeightPt:[...rowHeights.values()].reduce((a,b)=>Math.max(a,b),0),estimatedHeights:true,imagesRendered:false}};
 result.metrics.indentationCorrections=geometry.size;
 result.selection_groups=buildSelectionGroups(source,result);
 return result;
}

export function makeStylesXml(styles:readonly StyleDefinition[],font='바탕'):string{
 const props:StyleProperties[]=styles.map(s=>typeof s.properties_json==='string'?JSON.parse(s.properties_json) as StyleProperties:s.properties_json);
 const fonts:string[]=[],fontIds=new Map<string,number>(),borders:string[]=[],borderIds=new Map<string,number>(),xfs:string[]=[];
 const intern=(items:string[],map:Map<string,number>,key:string,value:string):number=>{if(!map.has(key)){map.set(key,items.length);items.push(value);}return map.get(key)!;};
 for(const p of props){
  const f:Partial<StyleProperties['font']>=p.font||{},fontXml=`<font>${f.bold?'<b/>':''}${f.italic?'<i/>':''}<sz val="${finite(f.size,14)}"/><color rgb="FF000000"/><name val="${xml(f.name||font)}"/><charset val="129"/></font>`;
  const fontId=intern(fonts,fontIds,fontXml,fontXml);
  const b:Partial<StyleProperties['borders']>=p.borders||{},borderXml='<border>'+(['left','right','top','bottom'] as BorderSide[]).map(side=>b[side]?.style?`<${side} style="${xml(b[side].style)}"><color rgb="${xml(b[side].color?.value||'FF444444')}"/></${side}>`:`<${side}/>`).join('')+'<diagonal/></border>';
  const borderId=intern(borders,borderIds,borderXml,borderXml),a:Partial<StyleProperties['alignment']>=p.alignment||{};
  xfs.push(`<xf numFmtId="49" fontId="${fontId}" fillId="0" borderId="${borderId}" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1" applyNumberFormat="1"><alignment horizontal="${xml(a.horizontal||'left')}" vertical="${xml(a.vertical||'top')}" wrapText="1"/></xf>`);
 }
 return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="${NS}"><fonts count="${fonts.length}">${fonts.join('')}</fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="${borders.length}">${borders.join('')}</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="0"/></styleSheet>`;
}
