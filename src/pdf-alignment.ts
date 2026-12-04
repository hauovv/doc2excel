/** Pure PDF alignment policy. Does not mutate text, IDs, geometry, or its input. */
import rules from './pdf-alignment-rules.json' with {type:'json'};
import type {AlignmentChange, DocumentSource, SourceBlock} from './types.ts';

export const PDF_ALIGNMENT_VERSION=rules.version;
const protectedHeading=new RegExp(rules.protectedHeading,'u');
const bodyStarts=rules.bodyStarts.map(rule=>({...rule,regexp:new RegExp(rule.pattern,'u')}));
const compact=(text:string):string=>text.replace(/\s/g,'');
const isTable=(block:SourceBlock):boolean=>block?.type==='table'||!!block?.table||Array.isArray(block?.cells);

/** Explicitly numbered body paragraphs use left alignment.
 * Centered titles/headings and all table-cell paragraphs retain source alignment.
 * Dates beginning with a four-digit year deliberately are not numbered items.
 */
export function pdfBodyKind(text:unknown,{inTable=false,title=''}:{inTable?:boolean;title?:string}={}):string|null{
  if(inTable||typeof text!=='string')return null;
  const value=text.trimStart();
  if(!value||protectedHeading.test(value)||(title&&compact(value)===compact(title)))return null;
  return bodyStarts.find(rule=>rule.regexp.test(value))?.kind||null;
}

export function normalizePdfAlignment(source:DocumentSource):{source:DocumentSource;changes:AlignmentChange[];ruleVersion:string}{
  const changes:AlignmentChange[]=[];
  if(String(source.format||source.source?.format||'').toLowerCase()!=='pdf')return {source,changes,ruleVersion:rules.version};
  const title=source.title||source.source?.title||'';
  let normalized=source;
  // Do not recurse through tables, including nested tables and auxiliary tables.
  for(const field of ['blocks','additionalParagraphs','excludedParagraphs'] as const){
    const items=source[field];
    if(!Array.isArray(items))continue;
    let changed=false;
    const paragraphs=items.map((p,index)=>{
      if(isTable(p))return p;
      const kind=pdfBodyKind(p.text,{title});
      const from=p.style?.align;
      if(!kind||(from!=='center'&&from!=='right'))return p;
      changes.push({id:p.id||null,location:field+'/'+index,sourcePage:p.sourcePage??null,kind,from,to:'left',reason:'numbered-pdf-body',sourceBboxPt:p.sourceBboxPt??null});
      changed=true;
      return {...p,style:{...p.style,align:'left'}};
    });
    if(changed){if(normalized===source)normalized={...source};normalized[field]=paragraphs;}
  }
  return {source:normalized,changes,ruleVersion:rules.version};
}
