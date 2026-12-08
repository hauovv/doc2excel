import {getDisplayText} from './display-text.ts';
import type {LayoutResult} from './types.ts';

/** Resolve presentation references without modifying canonical text or source IDs. */
export function resolvePresentationTexts(layout:Pick<LayoutResult,'units'|'rows'|'presentation_flow'>):Map<string,string>{
 const units=new Map(layout.units.map(u=>[u.unit_id,u]));
 if(units.size!==layout.units.length)throw new Error('Duplicate unit in presentation flow.');
 const texts=new Map(layout.units.map(u=>[u.unit_id,getDisplayText(u)]));
 const flow=layout.presentation_flow;
 if(!flow)return texts;
 const hidden=new Map<string,string>(),leaders=new Set<string>(),members=new Set<string>();
 const rowHidden=new Set(layout.rows.filter(r=>String(JSON.parse(r.attributes_json).hidden)==='1').map(r=>r.row_no));
 for(const entry of flow.hidden_units){
  const unit=units.get(entry.unit_id);
  if(!unit||hidden.has(entry.unit_id)||!['page-footer','joined-continuation'].includes(entry.reason))throw new Error('Invalid hidden unit.');
  const [first,last]=unit.source_range.split(':').map(ref=>Number(ref.replace(/[A-Z]/g,'')));
  for(let row=first;row<=last;row++)if(!rowHidden.has(row))throw new Error('Hidden unit has a visible row.');
  if(entry.reason==='page-footer'&&!/^\s*[-–—]?\s*\d+\s*[-–—]?\s*$/.test(unit.body_text))throw new Error('Invalid page footer.');
  hidden.set(entry.unit_id,entry.reason);
 }
 for(const group of flow.groups){
  const leader=units.get(group.leader_unit_id);
  if(!leader||hidden.has(leader.unit_id)||leaders.has(leader.unit_id)||!group.members.length)throw new Error('Invalid flow leader.');
  leaders.add(leader.unit_id);let ordinal=leader.ordinal,text=texts.get(leader.unit_id)!;
  for(const member of group.members){
   const unit=units.get(member.unit_id);
   if(!unit||unit.ordinal<=ordinal||members.has(member.unit_id)||hidden.get(member.unit_id)!=='joined-continuation'||!['',' '].includes(member.separator))throw new Error('Invalid flow member.');
   members.add(member.unit_id);ordinal=unit.ordinal;text+=member.separator+texts.get(member.unit_id)!;
  }
  if(text.length>32767)throw new Error('Composed text exceeds Excel cell limit.');
  texts.set(leader.unit_id,text);
 }
 for(const [id,reason]of hidden)if(reason==='joined-continuation'&&!members.has(id))throw new Error('Orphaned flow continuation.');
 for(const unit of units.values())if(!hidden.has(unit.unit_id)){
  const [first,last]=unit.source_range.split(':').map(ref=>Number(ref.replace(/[A-Z]/g,'')));
  for(let row=first;row<=last;row++)if(rowHidden.has(row))throw new Error('Visible text shares a hidden row.');
 }
 return texts;
}
