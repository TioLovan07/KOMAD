/** Structural headings share one centre; explanation has its own source hierarchy. */
import {direct,val,norm} from './xml.js';

export function structuralHeadingBlocks(rows) {
 const result=new Set();let heading=false;
 for(const row of rows) {
  if(row.sectionKind==='explanation'||row.annexContent){heading=false;continue;}
  for(const block of row.ps) {
   const t=norm(block.text),firstLine=norm(block.text.split('\n')[0]);
   if(block.inlineStructure||block.node.localName!=='p'||/^(?:Pasal\s+(?:\d+[A-Za-z]?|[IVXLCDM]+)|Ditetapkan\b|Diundangkan\b|LAMPIRAN\b)/i.test(t))heading=false;
   else if(/^(?:BAB\s+(?:[IVXLCDM]+[A-Z]?|\d+)|Bagian\s+\S+|Paragraf\s+\d+[A-Za-z]?)$/i.test(firstLine))heading=true;
   else if(block.list)heading=false;
   if(heading)result.add(block);
  }
 }
 return result;
}

/** Reference: cover centred, I/II left, narrative first-line indent, nested details. */
export function explanationLayouts(rows) {
 const layouts=new Map();let phase='cover',ayat=false,letter=false;
 for(const row of rows) {
  if(row.sectionKind!=='explanation')continue;
  for(const block of row.ps) {
   if(block.node.localName!=='p')continue;
   const t=norm(block.text),pp=direct(block.node,'pPr')[0],sp=pp&&direct(pp,'spacing')[0];
   const before=Math.max(Number(val(sp,'before'))||0,Math.min(block.blankBefore||0,2)*240);
   const spacing={before,after:0,line:281,lineRule:'exact'};
   let ind={left:460,right:49,firstLine:0},align='left',keep=false;
   if(/^PENJELASAN$/i.test(t)){phase='cover';ayat=false;letter=false;}
   if(/^(?:I[.)]?\s*)?UMUM$/i.test(t)){phase='general';ind={left:315,right:49,hanging:315};keep=true;}
   else if(/^(?:II[.)]?\s*)?PASAL DEMI PASAL$/i.test(t)){phase='articles';ind={left:388,right:49,hanging:388};keep=true;}
   else if(phase==='cover'){align='center';ind={left:0,right:0,firstLine:0};spacing.line=276;spacing.lineRule='auto';keep=true;}
   else if(phase==='general'){align='both';ind={left:318,right:0,firstLine:709};spacing.line=360;spacing.lineRule='auto';}
   else if(/^Pasal\s+(?:\d+[A-Za-z]?|[IVXLCDM]+)$/i.test(t)){ayat=false;letter=false;keep=true;spacing.before=before===300?3:Math.min(before,240);}
   else if(/^Ayat\s*\(\d+\)$/i.test(t)){ayat=true;letter=false;ind={left:1180,right:49,firstLine:0};keep=true;}
   else if(/^Huruf\s+[a-z]$/i.test(t)){letter=true;ind={left:ayat?1900:1180,right:49,firstLine:0};keep=true;}
   else if(/^TAMBAHAN LEMBARAN\b/i.test(t)){ind={left:116,right:49,firstLine:0};}
   else {ind={left:letter?(ayat?2620:1900):ayat?1900:1180,right:49,firstLine:0};align=/^Cukup jelas\.?$/i.test(t)?'left':'both';}
   layouts.set(block,{ind,spacing,align,keep});
  }
 }
 return layouts;
}
