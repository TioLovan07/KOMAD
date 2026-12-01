/** Document-local aliases from explicit definitions in the selected Pasal 1. */
import {norm,nodes,textOf,addIssue} from './xml.js';
const key=s=>norm(s).toLocaleLowerCase('id');
const escape=s=>s.replace(/[.*+?^${}()|[\]\\]/g,'\\$&');
const paragraphs=block=>block.node.localName==='p'?[block.node]:nodes(block.node,'p');
export function readDefinition(text) {
 const t=norm(text).replace(/^\s*(?:\(\d+\)|\d+[.)])\s*/,'');
 const m=t.match(/^(.{2,220}?)\s+(?:(?:yang\s+)?(?:untuk\s+)?selanjutnya\s+|yang\s+)?(disingkat|disebut)\s+(?:dengan\s+)?(.{1,100}?)\s+(?:adalah|merupakan)\b/i);
 if(!m||/[;:!?]/.test(m[1])||/^(?:Dalam|Ketentuan|Apabila|Jika)\b/i.test(m[1]))return null;
 const full=norm(m[1]).replace(/,$/,''),alias=norm(m[3]).replace(/,$/,'').replace(/^[“"']|[”"']$/g,'');
 if(key(full)===key(alias)||!/[\p{L}]/u.test(alias)||m[2].toLowerCase()==='disingkat'&&!/^[\p{L}\p{N}()./-]{1,24}$/u.test(alias))return null;
 return {full,alias,kind:m[2].toLowerCase()};
}
function quoted(text,start,end,initial=false) {
 let open=initial;
 for(let i=0;i<end;i++)if(/["“”]/.test(text[i])){if(i>=start)return true;open=!open;}
 return open;
}
export function termOccurrences(text,definitions,{quoteOpen=false}={}) {
 const candidates=[];
 for(const definition of definitions) {
  const re=new RegExp(escape(definition.full).replace(/\s+/g,'\\s+'),'giu');
  for(const m of text.matchAll(re)) {
   const start=m.index,end=start+m[0].length;
   if(/[\p{L}\p{N}_]/u.test(text[start-1]||'')||/[\p{L}\p{N}_]/u.test(text[end]||'')||quoted(text,start,end,quoteOpen))continue;
   const lead=text.slice(0,start).split(/[;\n]/).at(-1);
   if(/\b(?:Peraturan|Undang[- ]Undang|Keputusan)\b.*\btentang\b/i.test(lead))continue;
   candidates.push({start,end,word:m[0],replacement:definition.alias,definition});
  }
 }
 const chosen=[];
 for(const c of candidates.sort((a,b)=>(b.end-b.start)-(a.end-a.start)||a.start-b.start))if(!chosen.some(x=>c.start<x.end&&c.end>x.start))chosen.push(c);
 return chosen.sort((a,b)=>a.start-b.start);
}
export function checkDefinedTerms(m) {
 const entries=[];let article='',excluded=false;
 for(const row of m.rows) {
  if(row.annexContent||row.sectionKind==='explanation'||/^Lampiran\b/i.test(row.label)){excluded=true;continue;}
  for(let blockIndex=0;blockIndex<row.ps.length;blockIndex++) {
   const block=row.ps[blockIndex],t=norm(block.text),heading=t.match(/^Pasal\s+(\d+[A-Za-z]?|[IVXLCDM]+)$/i);
   if(heading){article=heading[1];continue;}
   if(/^(?:PENJELASAN|LAMPIRAN\b|Ditetapkan di|Diundangkan di|Agar setiap orang)/i.test(t))excluded=true;
   if(excluded||!article||/^BAB\b|^Bagian\b|^Paragraf\s+\d/i.test(t)||t===t.toUpperCase())continue;
   paragraphs(block).forEach((p,paragraphIndex)=>entries.push({row,blockIndex,paragraphIndex,article,text:textOf(p)}));
  }
 }
 const definitions=entries.filter(x=>x.article==='1').map(x=>({...readDefinition(x.text),source:x})).filter(d=>d.full);
 const ambiguous=new Set();
 for(const a of definitions)for(const b of definitions)if(a!==b&&((key(a.full)===key(b.full)&&key(a.alias)!==key(b.alias))||(key(a.alias)===key(b.alias)&&key(a.full)!==key(b.full)))){ambiguous.add(a);ambiguous.add(b);}
 if(ambiguous.size)addIssue(m,{kind:'review',row:[...ambiguous][0].source.row,blockIndex:[...ambiguous][0].source.blockIndex,title:'Definisi istilah memiliki pasangan yang bertentangan',message:'Ada istilah asal atau nama sebutan yang digunakan untuk pasangan berbeda pada Pasal 1. Rekomendasi untuk pasangan tersebut ditahan; periksa definisinya.',action:'Periksa pasangan istilah pada Pasal 1. Perbaiki sumber jika diperlukan; rekomendasi penggantian tidak dibuat untuk pasangan yang ambigu.'});
 const unique=new Map(definitions.filter(d=>!ambiguous.has(d)).map(d=>[key(d.full),d]));
 m.definedTerms=[...unique.values()].map(({full,alias,kind})=>({full,alias,kind}));
 let quoteOpen=false;
 for(const e of entries.filter(x=>/^\d+[A-Za-z]?$/.test(x.article)&&x.article!=='1')) {
  const hits=termOccurrences(e.text,m.definedTerms,{quoteOpen});
  for(const c of e.text)if(/["“”]/.test(c))quoteOpen=!quoteOpen;
  for(const hit of hits)addIssue(m,{kind:'term',row:e.row,blockIndex:e.blockIndex,paragraphIndex:e.paragraphIndex,sourceText:e.text,start:hit.start,end:hit.end,word:hit.word,replacement:hit.replacement,title:'Gunakan istilah yang sudah didefinisikan: '+hit.replacement,message:'Pasal 1 mendefinisikan “'+hit.definition.full+'” sebagai “'+hit.replacement+'”. Frasa lengkap ditemukan lagi pada Pasal '+e.article+'.',action:'Periksa konteks pada lokasi ini. Pilih Terapkan Rekomendasi untuk mengganti kemunculan ini saja, atau Biarkan Sesuai Sumber.',article:e.article});
 }
}
export function refreshDefinedTerms(m) {
 const identity=i=>[i.row.index,i.sourceText,i.paragraphIndex,i.start,i.word,i.replacement].join('\u0000');
 const old=new Map(m.issues.filter(i=>i.kind==='term').map(i=>[identity(i),i]));
 m.issues=m.issues.filter(i=>i.kind!=='term'&&i.title!=='Definisi istilah memiliki pasangan yang bertentangan');
 checkDefinedTerms(m);
 for(const i of m.issues.filter(i=>i.kind==='term')){const prior=old.get(identity(i));if(prior){i.choice=prior.choice;i.resolved=prior.resolved;}}
 m.issues.forEach((i,id)=>i.id=id);
}
/** Replace a single source occurrence across runs, keeping the first run formatting. */
export function replaceTermRange(paragraph,start,end,replacement) {
 let offset=0;const ranges=[];
 function visit(node) {
  for(const n of Array.from(node.childNodes||[])) {
   if(n.nodeType!==1)continue;
   if(['pPr','rPr','sectPr'].includes(n.localName))continue;
   if(n.localName==='t'){ranges.push({node:n,start:offset,end:offset+n.textContent.length});offset+=n.textContent.length;}
   else if(['tab','br','cr'].includes(n.localName)) {ranges.push({node:n,start:offset,end:offset+1,separator:true});offset++;}
   else visit(n);
  }
 }
 visit(paragraph);let first=true;
 for(const r of ranges){if(r.end<=start||r.start>=end)continue;if(r.separator){r.node.remove();continue;}const a=Math.max(0,start-r.start),b=Math.min(r.end-r.start,end-r.start);r.node.textContent=r.node.textContent.slice(0,a)+(first?replacement:'')+r.node.textContent.slice(b);r.node.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');first=false;}
}
