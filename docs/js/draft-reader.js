/** Read a regulation draft into editable, ordered matrix rows. No persistent dictionary. */
import {prepareWordFile} from './legacy-import.js';
import {materializeSourceColors} from './source-colors.js';
import {matrixNumberingCatalog,matrixParagraphs,matrixHeader,matrixNativeMarker} from './matrix-reader.js';
import {parse,nodes,direct,norm,textOf,we,blockText,addIssue,property} from './xml.js';
import {replaceTermRange} from './defined-terms.js';

function paragraph(doc,text){const p=we(doc,'p'),r=we(doc,'r'),t=we(doc,'t');t.textContent=text;r.appendChild(t);p.appendChild(r);return {node:p,text,source:''};}
function cropped(block,start,end){const node=block.node.cloneNode(true),text=textOf(node);if(end<text.length)replaceTermRange(node,end,text.length,'');if(start)replaceTermRange(node,0,start,'');return {...block,node,text:textOf(node),list:null};}
function splitHeading(block) {
 const t=block.text;
 if(block.node.localName!=='p'||!t.includes('\n')||!/^\s*(?:Pasal\s+\S+|BAB\s+\S+|LAMPIRAN\b)/i.test(t))return [block];
 let at=0;return t.split('\n').flatMap(line=>{const p=cropped(block,at,at+line.length);at+=line.length+1;return norm(p.text)?[p]:[];});
}
function flattenLayout(block,doc) {
 if(block.node.localName!=='tbl')return [block];
 const rows=direct(block.node,'tr'),first=rows[0]&&direct(rows[0],'tc');
 const label=first&&norm(textOf(first[0]));
 if(!first||![3,4].includes(first.length)||!/^Menimbang|^Mengingat|^Menetapkan/i.test(label)||norm(textOf(first[1]))!==':')return [block];
 const out=[];
 for(const row of rows){const cells=direct(row,'tc');if(cells.length!==first.length)return [block];const section=norm(textOf(cells[0]));if(section){if(!/^(?:Menimbang|Mengingat|Menetapkan)\s*:?$/i.test(section))return [block];out.push(paragraph(doc,section.replace(/:$/,'')+':'));}const marker=cells.length===4?norm(textOf(cells[2])):'';const ps=Array.from(cells.at(-1).children).filter(n=>['p','tbl'].includes(n.localName));ps.forEach((p,i)=>{const node=p.cloneNode(true);if(marker&&!i&&node.localName==='p'){const r=we(doc,'r'),t=we(doc,'t');t.textContent=marker+'\t';r.appendChild(t);node.insertBefore(r,direct(node,'r')[0]||null);}out.push({node,text:blockText(node)});});}
 return out;
}
function annexStart(block,following=[]) {
 if(block.node.localName!=='p')return false;
 const t=norm(block.text);
 return /^LAMPIRAN(?:\s+(?:[IVXLCDM]+|\d+))?$/i.test(t)||(/^LAMPIRAN\b/i.test(t)&&t.length<220&&!/\bdiubah\b/i.test(t)&&/\bNOMOR\b/.test([t,...following.slice(0,6).map(p=>p.text)].join(' '))&&/\bTENTANG\b/.test([t,...following.slice(0,8).map(p=>p.text)].join(' ')));
}
export function annexFrame(blocks) {
 const about=blocks.findIndex(p=>/\bTENTANG\b/.test(norm(p.text)));
 let end=about<0?0:about;
 for(let i=end+1;i<blocks.length;i++) {
  const p=blocks[i],t=norm(p.text);
  if(p.node.localName==='tbl'||p.list||/^BAB\s|^(?:BUPATI|GUBERNUR|WALI\s*KOTA|PRESIDEN|MENTERI|KEPALA)\b|^…$|^\.{2,}$/i.test(t)||t!==t.toUpperCase()||t.length>220)break;
  end=i;
 }
 const header=blocks.slice(0,end+1),signature=blocks.findLastIndex((p,i)=>i>end&&/^(?:Pj\.\s*)?(?:BUPATI|GUBERNUR|WALI\s*KOTA|PRESIDEN|MENTERI|KEPALA)\b/i.test(norm(p.text)));
 return {ps:[...header,...(signature>=0?blocks.slice(signature):[])],omitted:blocks.slice(end+1,signature<0?blocks.length:signature).length,signatureMissing:signature<0};
}
export function groupDraft(blocks,doc) {
 const rows=[];let current=null,explanation=false,opening=true;
 const start=(label,sectionKind)=>{current={index:rows.length+2,label,prefix:null,ps:[],left:[],right:[]};if(sectionKind)current.sectionKind=sectionKind;rows.push(current);};
 for(let i=0;i<blocks.length;i++) {
  let block=blocks[i],t=norm(block.text);
  if(annexStart(block,blocks.slice(i+1))){start('Lampiran');current.annexContent=true;}
  else if(/^PENJELASAN$/i.test(t)){start('Penjelasan');current.sectionKind='explanation';explanation=true;}
  else if(!explanation&&!current?.annexContent) {
   const section=t.match(/^(Menimbang|Mengingat|Menetapkan)\s*:?\s*/i);
   if(section){opening=false;start(section[1][0].toUpperCase()+section[1].slice(1).toLowerCase());current.prefix=current.label;if(t.length===section[0].length)continue;const raw=block.text.match(/^\s*(?:Menimbang|Mengingat|Menetapkan)\s*:?\s*/i);block=cropped(block,raw[0].length,block.text.length);}
   else if(/^MEMUTUSKAN\s*:/i.test(t)){opening=false;start('Memutuskan');}
   else if(/^Dengan Persetujuan Bersama$/i.test(t))start('Persetujuan Bersama');
   else if(/^Pasal\s+(?:\d+[A-Za-z]?|[IVXLCDM]+)$/i.test(t)){opening=false;start(t);}
   else if(block.node.localName==='p'&&/^BAB\s+(?:[IVXLCDM]+[A-Z]?|\d+)(?:\s|$)/i.test(t)&&!/^BAB\s+\S+\s*:/i.test(t)){opening=false;start('BAB');}
   else if(block.node.localName==='p'&&/^(?:Bagian\s+\S+|Paragraf\s+\d+[A-Za-z]?)$/i.test(t))start(t);
   else if(/^Ditetapkan\s+di\b/i.test(t)){opening=false;start('Penetapan');}
   else if(/^Diundangkan\s+di\b/i.test(t)){opening=false;start('Pengundangan');}
   else if(/^(?:BERITA|LEMBARAN)\s+(?:DAERAH|NEGARA)\b/i.test(t)){opening=false;start(t.match(/^(?:BERITA|LEMBARAN)\s+(?:DAERAH|NEGARA)/i)[0].toLowerCase().replace(/\b\w/g,c=>c.toUpperCase()));}
   // The publication instruction follows the final article in the reference matrix.
   else if(/^Agar setiap orang\b/i.test(t)&&!/^Pasal\s/i.test(current?.label||'')){opening=false;start('Penutup');}
   else if(opening&&/^DENGAN RAHMAT TUHAN YANG MAHA ESA\b/i.test(t))start('Pembukaan','opening');
   else if(opening&&current?.label==='Pembukaan'&&/^(?:Pj\.\s*)?(?:BUPATI|GUBERNUR|WALI\s*KOTA|PRESIDEN|MENTERI|KEPALA)\b/i.test(t))start('Jabatan Pembentuk','opening');
   else if(opening&&/^(?:RANCANGAN|PERATURAN|KEPUTUSAN)(?:\s|$)/i.test(t)&&current?.label!=='Judul')start('Judul','opening');
  }
  if(!current){const kop=!t||/^(?:(?:Pj\.\s*)?(?:BUPATI|GUBERNUR|WALI\s*KOTA|PRESIDEN|MENTERI|KEPALA)\b|PROVINSI\b)/i.test(t);start(kop?'Kop':'Judul','opening');}
  current.ps.push(block);
 }
 return rows.filter(r=>r.ps.length).map((r,i)=>({...r,index:i+2}));
}
export async function readDraft(file) {
 const name=file.name,imported=await prepareWordFile(file);
 const zip=await JSZip.loadAsync(imported.file);
 const total=Object.values(zip.files).reduce((s,f)=>s+(f._data?.uncompressedSize||0),0);
 if(imported.file.size>20*1024*1024||total>100*1024*1024)throw Error('Dokumen terlalu besar untuk diproses. Batas file 20 MB dan isi 100 MB.');
 const main=zip.file('word/document.xml');if(!main)throw Error('Dokumen ini bukan Word yang didukung.');
 const doc=parse(await main.async('string')),body=nodes(doc,'body')[0];
 if(!body)throw Error('Isi dokumen Word tidak ditemukan.');
 if(direct(body,'tbl').some(t=>matrixHeader(t)))throw Error('File ini sudah berupa matriks. Pilih mode Matriks ke Draft untuk membacanya.');
 const read=async path=>zip.file(path)?parse(await zip.file(path).async('string')):null;
 const styles=await read('word/styles.xml'),numbering=await read('word/numbering.xml'),theme=await read('word/theme/theme1.xml');
 materializeSourceColors(doc,styles,theme);
 // Content controls and accepted insertions can wrap otherwise ordinary body blocks.
 const unwrap=parent=>{for(const child of Array.from(parent.children)){if(['sdt','sdtContent','ins','customXml'].includes(child.localName)){unwrap(child);const content=child.localName==='sdt'?direct(child,'sdtContent')[0]:child;for(const n of Array.from(content?.children||[]))parent.insertBefore(n,child);child.remove();}}};unwrap(body);
 const catalog=matrixNumberingCatalog(numbering,styles);
 const raw=matrixParagraphs(body,catalog,new Map());
 for(const block of raw.filter(b=>b.node.localName==='tbl')){const state=new Map();block.nestedLists=nodes(block.node,'p').map(p=>matrixNativeMarker(p,catalog,state));}
 const flattened=raw.flatMap(b=>flattenLayout(b,doc)).flatMap(splitHeading);
 const rows=groupDraft(flattened,doc);
 if(!rows.some(r=>/^Pasal\s+(?:\d+[A-Za-z]?|[IVXLCDM]+)$/i.test(r.label)))throw Error('Judul Pasal belum ditemukan sebagai bagian yang terpisah. Gunakan draft dengan judul seperti “Pasal 1”, lalu isi di bawahnya.');
 const model={mode:'draft-to-matrix',zip,doc,name,rows,issues:[],decisions:[],filename:'matriks.docx'};
 model.decisions.push('Draft disusun menjadi matriks lima kolom landscape. Rancangan awal dan hasil penyempurnaan berisi salinan yang sama; keterangan dibiarkan kosong.');
 for(const row of rows)if(row.annexContent){const frame=annexFrame(row.ps);row.ps=frame.ps;if(frame.omitted)model.decisions.push('Lampiran pada baris '+row.index+': '+frame.omitted+' blok isi tidak dimasukkan; hanya judul/kepala dan tanda tangan dipertahankan sesuai pilihan format matriks.');if(frame.signatureMissing)addIssue(model,{kind:'review',row,title:'Tanda tangan lampiran belum ditemukan',message:'Kepala lampiran tersedia tetapi penandatanganannya tidak ditemukan. Bagian tersebut tidak dibuat otomatis.'});}
 if(imported.legacy)addIssue(model,{kind:'review',title:'Periksa hasil pembacaan DOC 97–2003',message:'Struktur DOC dibaca secara lokal. Periksa nomor daftar, gambar dan tabel pada matriks hasil; beberapa shape atau WMF/EMF belum didukung.'});
 if(nodes(doc,'ins').length||nodes(doc,'del').length)addIssue(model,{kind:'review',title:'Ada Track Changes',message:'Sisipan digunakan dan penghapusan terlacak dikeluarkan. Periksa rumusan yang menjadi dasar kedua kolom matriks.'});
 if(flattened.some(b=>b.node.localName==='tbl'))addIssue(model,{kind:'review',title:'Periksa tabel di dalam rancangan',message:'Tabel isi diteruskan sebagai tabel Word yang dapat diedit di dalam sel matriks. Bandingkan nomor, lebar kolom dan isi dengan draft sumber.'});
 return model;
}
