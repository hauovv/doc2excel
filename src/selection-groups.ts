import {planPdfTableRegions} from './pdf-table-selection.ts';
import type {DocumentSource,LayoutResult,LayoutUnit,SelectionGroup,SourceBlock,SourceParagraph} from './types.ts';

const isTable=(p:SourceBlock):boolean=>p.type==='table'||!!p.table||Array.isArray(p.cells);
const text=(p:SourceParagraph):string=>(p.text||'').trim();
const row=(u:LayoutUnit):number=>Number(u.source_cell.replace(/[A-Z]/g,''));
const compact=(s:string):string=>s.replace(/\s/g,'');
const explicitCaption=(s:string):boolean=>/^(?:[\[［(<〈【]\s*)?(?:별\s*표|별\s*지(?:\s*제)?\s*\d|표\s*\d|Table\s*\d)/i.test(s)||/^[□■]\s*.+(?:표|현황|기준|내역)$/.test(s);
const structural=(s:string):boolean=>/^(?:제\s*\d+\s*[장절조](?:\s|[（(]|$)|부\s*칙|[①-⑳㉑-㉟㊱-㊿])/.test(s);

function caption(p:SourceParagraph,title:string):boolean{
 const s=text(p),c=compact(s);
 if(!s||s.length>180||c===compact(title)||structural(s)||/[다함됨음][.!。]?$/.test(c)||/^[-–—]?\s*\d+\s*[-–—]?$/.test(s))return false;
 if(explicitCaption(s))return true;
 if(/^(?:제정|개정|시행|폐지|전부개정|일부개정)|^\(?\d{4}\s*[.년/-]/.test(s))return false;
 if(/^\d+(?:\.\d+)+\s+/.test(s)&&c.length<=55&&!/[:：]/.test(s))return true;
 if(/(?:표|기준|현황|서식|명세서|신청서|보고서|대장|평가서|확인서|구성|본사|사업소)$/.test(c)&&c.length<=70)return true;
 return c.length<=65&&!/[.!?。;:：]/.test(s)&&!/^[-•※○◯]/.test(s)&&(p.style?.bold===true||p.style?.align==='center');
}
function captionNote(p:SourceParagraph):boolean{
 const s=text(p);
 return s.length<=160&&(/^[○◯※]\s*(?:근\s*거|단\s*위|기\s*준|작\s*성)/.test(s)||/^[（(][^\n]*[:：][^\n]*[）)]$/.test(s)||/^\[\s*(?:개정|신설)/.test(s));
}
function sameSection(a:SourceParagraph,b:SourceParagraph):boolean{
 if(a.sourcePage!==undefined&&b.sourcePage!==undefined)return a.sourcePage===b.sourcePage;
 return a.sectionIndex===undefined||b.sectionIndex===undefined||a.sectionIndex===b.sectionIndex;
}
function nearby(a:SourceParagraph,b:SourceParagraph):boolean{
 if(!sameSection(a,b))return false;
 const x=a.sourceBboxPt,y=b.sourceBboxPt;
 return !x||!y||y[1]-x[3]<=80;
}

interface Group {tables:Set<string>; members:Set<string>; titles:Set<string>}

/** Construct one logical choice per whole table, without changing any Excel cell. */
export function buildSelectionGroups(source:DocumentSource,layout:Pick<LayoutResult,'units'|'tables'|'flattenedTables'|'presentation_flow'>):SelectionGroup[]{
 const units=new Map(layout.units.map(u=>[u.unit_id,u])),byPart=new Map<string,LayoutUnit[]>();
 const hidden=new Set(layout.presentation_flow?.hidden_units.map(u=>u.unit_id)||[]);
 for(const unit of layout.units)for(const part of unit.sourceParts){const list=byPart.get(part.id)||[];list.push(unit);byPart.set(part.id,list);}
 const parents=new Map<string,string>();
 for(const t of [...layout.tables,...layout.flattenedTables])parents.set(t.id,t.parentTableId||'');
 for(const u of layout.units)if(u.table_id&&!parents.has(u.table_id))parents.set(u.table_id,u.parent_table_id||'');
 const root=(id:string):string=>{const seen=new Set<string>();while(parents.get(id)){if(seen.has(id))throw new Error('Cyclic table ancestry.');seen.add(id);id=parents.get(id)!;}return id;};
 const core=new Map<string,Group>(),owners=new Map<string,Group>();
 for(const id of parents.keys()){
  const parent=root(id);let g=core.get(parent);
  if(!g){g={tables:new Set(),members:new Set(),titles:new Set()};core.set(parent,g);}
  g.tables.add(id);owners.set(id,g);
 }
 for(const u of layout.units)if(u.table_id&&!hidden.has(u.unit_id))owners.get(u.table_id)!.members.add(u.unit_id);
 const groups=new Set(core.values());
 function merge(a:Group,b:Group):Group{
  if(a===b)return a;
  for(const id of b.tables){a.tables.add(id);owners.set(id,a);}
  for(const id of b.members)a.members.add(id);
  for(const id of b.titles)a.titles.add(id);
  groups.delete(b);return a;
 }
 const blocks=source.blocks||[],blockIds=new Map<SourceBlock,string>();
 function identify(b:SourceBlock):string|undefined{
  if(b.id&&owners.has(b.id))return b.id;
  const matches=new Set<string>();
  for(const c of (b.table||b).cells||[])for(const p of c.paragraphs||[])for(const u of byPart.get(p.id||'')||[])if(u.table_id)matches.add(root(u.table_id));
  return matches.size===1?[...matches][0]:undefined;
 }
 for(const b of blocks)if(isTable(b)){const id=identify(b);if(id)blockIds.set(b,id);}
 for(const region of planPdfTableRegions(blocks,{format:source.format||source.source?.format||'',sections:source.sections})){
  const ids=region.tables.map(b=>blockIds.get(b)).filter((id):id is string=>!!id);
  if(!ids.length)continue;let group=owners.get(ids[0])!;
  for(const id of ids.slice(1))group=merge(group,owners.get(id)!);
  for(const p of region.paragraphs)for(const u of byPart.get(p.id||'')||[])if(!hidden.has(u.unit_id))group.members.add(u.unit_id);
 }
 // A large, centered single-cell title table immediately above its data table
 // is a common word-processor representation of one table and its caption.
 for(let i=0;i<blocks.length;i++){
  const b=blocks[i],id=blockIds.get(b);if(!id)continue;
  const t=b.table||b,cells=(t.cells||[]).filter(c=>(c.paragraphs||[]).some(p=>text(p)));
  if(cells.length!==1)continue;
  const ps=cells[0].paragraphs||[],titlePs=ps.filter(p=>text(p));
  if(titlePs.length!==1||text(titlePs[0]).length>100||!(Number(titlePs[0].style?.fontSizePt)>=16||explicitCaption(text(titlePs[0]))))continue;
  let next=i+1;while(next<blocks.length&&!isTable(blocks[next])&&!text(blocks[next]))next++;
  const following=blocks[next],nextId=following&&blockIds.get(following);
  if(!nextId||!nearby(b,following))continue;
  const a=owners.get(id)!,bGroup=owners.get(nextId)!;
  if(a===bGroup)continue;
  const titleIds=[...a.members];merge(a,bGroup);for(const uid of titleIds)a.titles.add(uid);
 }
 const title=source.title||source.source?.title||'';
 const consumed=new Set<string>();for(const g of groups)for(const id of g.members)consumed.add(id);
 // Captions are taken from document order, not sourceIndex (PDF extraction can
 // assign indices before its final reading-order pass).
 for(let i=0;i<blocks.length;i++){
  const table=blocks[i],id=blockIds.get(table);if(!id)continue;
  const group=owners.get(id)!;
  if(!group.members.size)continue;
  const candidates:SourceParagraph[]=[],notes:SourceParagraph[]=[];let next:SourceParagraph=table,blanks=0;
  for(let j=i-1;j>=0&&i-j<=8;j--){
   const p=blocks[j];if(isTable(p))break;
   if(!text(p)){if(++blanks>2)break;continue;}
   if(!nearby(p,next))break;
   const us=byPart.get(p.id||'')||[];
   if(!us.length||us.some(u=>hidden.has(u.unit_id)||consumed.has(u.unit_id)))break;
   if(caption(p,title)){candidates.push(p);next=p;continue;}
   if(captionNote(p)){notes.push(p);next=p;continue;}
   break;
  }
  if(candidates.length){
   for(const p of [...candidates,...notes])for(const u of byPart.get(p.id||'')||[]){group.members.add(u.unit_id);consumed.add(u.unit_id);if(candidates.includes(p))group.titles.add(u.unit_id);}
  }
 }
 const result:SelectionGroup[]=[];const assigned=new Set<string>(),anchors=new Set<number>();
 for(const group of groups){
  const members=[...group.members].map(id=>units.get(id)!).sort((a,b)=>a.ordinal-b.ordinal);
  if(!members.length)continue;
  for(const u of members){if(assigned.has(u.unit_id))throw new Error('Overlapping table selections: '+u.unit_id);assigned.add(u.unit_id);}
  const anchor=members.reduce((a,b)=>row(a)<=row(b)?a:b);
  if(anchors.has(row(anchor)))throw new Error('Table choices share a checkbox row.');anchors.add(row(anchor));
  const tableIds=[...group.tables].sort(),ids=members.map(u=>u.unit_id);
  if(ids.join('\n').length>32767)throw new Error('Table selection ID mapping exceeds Excel cell limit.');
  result.push({group_id:'table:'+tableIds[0],kind:'table',anchor_unit_id:anchor.unit_id,unit_ids:ids,table_ids:tableIds,title_unit_ids:ids.filter(id=>group.titles.has(id))});
 }
 for(const u of layout.units)if(u.table_id&&!hidden.has(u.unit_id)&&!assigned.has(u.unit_id))throw new Error('A table cell has no selection group.');
 return result.sort((a,b)=>row(units.get(a.anchor_unit_id)!)-row(units.get(b.anchor_unit_id)!));
}
