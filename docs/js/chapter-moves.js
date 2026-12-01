import {norm,addIssue} from './xml.js';
/** An empty result normally means keep. Reconcile only an exact chapter-only
 * source row whose complete heading is explicitly present once in a result. */
export function reconcileChapterMoves(m) {
 for(const row of m.rows) {
  if(row.useRight||row.annexContent||row.ps.length<1||row.ps.length>4||!/^BAB\s+(?:[IVXLCDM]+|\d+)$/i.test(norm(row.ps[0].text))||row.ps.some(p=>/^Pasal\b/i.test(norm(p.text))))continue;
  const texts=row.ps.map(p=>norm(p.text));
  const destinations=m.rows.filter(r=>r!==row&&r.useRight&&!r.annexContent&&r.ps.some((p,i)=>texts.every((t,j)=>norm(r.ps[i+j]?.text||'')===t)));
  if(destinations.length===1){row.ps=[];m.decisions.push('Judul '+texts[0]+' dari baris '+row.index+' digunakan sekali pada rumusan hasil baris '+destinations[0].index+'.');}
  else if(destinations.length>1)addIssue(m,{kind:'review',row,title:'Tujuan pemindahan '+texts[0]+' lebih dari satu',message:'Judul BAB lengkap ditemukan pada beberapa baris hasil. Periksa tujuan pemindahannya dan perbaiki matriks sebelum mengunduh.',hard:true});
 }
}
