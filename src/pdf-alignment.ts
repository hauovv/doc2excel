/** Pure PDF alignment policy. Does not mutate text, IDs, geometry, or its input. */
import rules from './pdf-alignment-rules.json' with {type:'json'};
import type {AlignmentChange, DocumentSource, SourceBlock} from './types.ts';

export const PDF_ALIGNMENT_VERSION=rules.version;
const protectedHeading=new RegExp(rules.protectedHeading,'u');
const bodyStarts=rules.bodyStarts.map(rule=>({...rule,regexp:new RegExp(rule.pattern,'u')}));
const compact=(text:string):string=>text.replace(/\s/g,'');
const isTable=(block:SourceBlock):boolean=>block?.type==='table'||!!block?.table||Array.isArray(block?.cells);

function wideBodyLine(p:SourceBlock,source:DocumentSource):boolean{
  if(p.type!=='paragraph'||p.sourceMethod!=='pdf-text-layer'||p.style?.bold===true||typeof p.text!=='string'||
    p.text.trim().length<25||/[\t\u3000◯○●■□]/.test(p.text)||/ {3,}/.test(p.text))return false;
  const box=p.sourceBboxPt,page=source.sections?.[p.sectionIndex??-1]?.page,margins=page?.marginsPt;
  if(!box||box.length!==4||!box.every(Number.isFinite)||typeof page?.widthPt!=='number'||
    typeof margins?.left!=='number'||typeof margins?.right!=='number')return false;
  const usable=page.widthPt-margins.left-margins.right;
  return usable>0&&box[2]-box[0]>=usable*.88;
}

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
    let changed=false,inBody=false;
    const paragraphs=items.map((p,index)=>{
      if(isTable(p)){inBody=false;return p;}
      const value=typeof p.text==='string'?p.text.trim():'';
      const boundary=protectedHeading.test(value)||(title&&compact(value)===compact(title))||
        /^(?:[\[［(<〈【]\s*)?(?:별\s*표|별\s*지|표\s*\d|Table\s*\d)/i.test(value);
      if(boundary){inBody=false;return p;}
      // Unrecognized forms can arrive as plain paragraphs. Their checkbox
      // fields, spaced columns and signature/date rows end the prose context.
      const formField=/\[\s*\]|[\t\u3000◯○●■□]| {3,}/.test(value)||/(?:귀중|(?:서명|날인|서명 또는 인)\s*[)）]?$)/.test(value);
      const numbered=pdfBodyKind(p.text,{title});
      if(formField)inBody=false;
      else if(numbered)inBody=true;
      else if(p.style?.bold===true)inBody=false;
      const wide=field==='blocks'&&inBody&&wideBodyLine(p,source);
      const kind=numbered||(wide?'body-continuation':null);
      const from=p.style?.align;
      if(!kind||(from!=='center'&&from!=='right'))return p;
      changes.push({id:p.id||null,location:field+'/'+index,sourcePage:p.sourcePage??null,kind,from,to:'left',reason:numbered?'numbered-pdf-body':'full-width-pdf-body',sourceBboxPt:p.sourceBboxPt??null});
      changed=true;
      return {...p,style:{...p.style,align:'left'}};
    });
    if(changed){if(normalized===source)normalized={...source};normalized[field]=paragraphs;}
  }
  return {source:normalized,changes,ruleVersion:rules.version};
}
