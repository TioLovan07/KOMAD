/** A complete, reworded article is not partial merely because it is shorter. */
import {norm,addIssue} from './xml.js';
import {matrixCloneBlock as clone,matrixKeepText} from './matrix-reader.js';
const article=p=>norm(p.text).match(/^Pasal\s+(\d+[A-Za-z]?)$/i)?.[1];
const ayat=ps=>ps.filter(p=>p.list?.kind==='ayat');
const number=p=>Number(p.list.marker.replace(/[()\s]/g,''));
const wording=p=>norm(p?.text||'').toLowerCase();

export function selectCompleteArticle(left,right,{m,rowIndex,note=''}) {
    const old=left.filter(article),now=right.filter(article);
    if(old.length!==1||now.length!==1||article(old[0])!==article(now[0])||right.some(matrixKeepText))return null;
    if(/(?:hanya|khusus)\s+(?:ayat|huruf|angka)|(?:ayat|huruf|angka)\s+\(?[0-9a-z]+\)?\s+(?:diubah|diperbaiki|disempurnakan)/i.test(note))return null;
    const aa=ayat(left),bb=ayat(right);
    if(bb.length<2||bb.length>=aa.length||!bb.every((p,i)=>number(p)===i+1))return null;
    if(wording(aa[0])===wording(bb[0])||!bb[0].list?.native)return null;
    if(right.some((p,i)=>/:\s*$/.test(p.text)&&i===right.length-1))return null;
    addIssue(m,{kind:'review',rowIndex,title:'Periksa penggantian lengkap Pasal '+article(now[0]),
        message:'Kolom hasil menulis ulang Pasal '+article(now[0])+' dari ayat (1) sampai ('+bb.length+'), lebih ringkas daripada '+aa.length+' ayat awal. Draft mengikuti seluruh rumusan hasil; ayat awal di luar rumusan pengganti tidak disisipkan kembali.',
        action:'Bandingkan seluruh Pasal '+article(now[0])+' dengan kolom hasil dan keterangan. Pastikan hasil ini memang rumusan pengganti lengkap. Jika yang dimaksud hanya revisi sebagian, jelaskan cakupan ayat pada keterangan lalu unggah ulang.'});
    return {ps:right.map(clone),useRight:true,fullReplacement:true,rule:'Pasal lengkap yang ditulis ulang dari ayat (1) digunakan seluruhnya; pengurangan jumlah ayat ditandai untuk pemeriksaan.'};
}
