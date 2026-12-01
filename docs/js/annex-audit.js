import {norm,addIssue} from './xml.js';
export function checkMissingAnnex(m) {
 if(m.rows.some(r=>(r.annexContent||/^Lampiran\b/i.test(r.label))&&r.ps.length))return;
 for(const row of m.rows) {
  if(row.sectionKind==='explanation')continue;
  const blockIndex=row.ps.findIndex(p=>/\b(?:tercantum|sebagaimana|diatur|ditetapkan|ditentukan|dimuat)\b.*\bLampiran\b/i.test(norm(p.text)));
  if(blockIndex>=0){addIssue(m,{kind:'missing-annex',row,blockIndex,title:'Lampiran disebut tetapi belum tersedia dalam matriks',message:'Rumusan menyebut Lampiran, tetapi bagian lampiran tidak ditemukan dalam matriks terpilih. Aplikasi tidak membuat halaman lampiran otomatis.',action:'Periksa sumber. Pilih Diisi Nanti untuk mengunduh draft dan melengkapi lampirannya di Word, atau unggah matriks yang sudah memuat bagian lampiran.'});return;}
 }
}
