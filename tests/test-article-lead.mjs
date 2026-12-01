import assert from 'node:assert/strict';
import {paragraph,doc} from './word-dom.mjs';
import {splitArticleContents,matrixArticleRows,articleLeadCut} from '../docs/js/article-lead.js';
import {nodes,direct,textOf,we,property,val} from '../docs/js/xml.js';
let id=1;
const clone=ps=>ps.map(p=>p.cloneNode(true));
function split(ps){return splitArticleContents([[paragraph('')],[paragraph('Pasal 11')],clone(ps),clone(ps),[paragraph('')]],{key:String(id++),nextBookmark:()=>id++,blank:()=>paragraph('')});}
function row(contents,merge){const tr=we(doc,'tr');for(const [i,ps]of contents.entries()){const tc=we(doc,'tc'),pr=we(doc,'tcPr');if(merge&&[0,1,4].includes(i))pr.appendChild(we(doc,'vMerge',{val:merge}));tc.append(pr,...ps);tr.appendChild(tc);}return tr;}
function table(parts){const t=we(doc,'tbl');t.appendChild(row(parts.lead,parts.tail?'restart':null));if(parts.tail)t.appendChild(row(parts.tail,'continue'));return t;}
for(const text of ['Isi pendek.', '(1) '+'Rumusan panjang tetap harus lengkap dan dapat diedit. '.repeat(400)]){
    const ps=[paragraph('Pasal 11'),paragraph(text),paragraph('(2) Ayat berikutnya.')],parts=split(ps);
    assert.ok(parts.tail);assert.ok(parts.lead[2].map(textOf).join('').length<=450);
    const logical=matrixArticleRows(table(parts));assert.equal(logical.length,1);
    assert.deepEqual(direct(direct(logical[0],'tc')[2],'p').map(textOf),ps.map(textOf));
    assert.equal(textOf(ps[1]),text);assert.equal(direct(direct(logical[0],'tc')[2],'p')[1].textContent,text);
}
assert.equal(split([paragraph('Pasal 11'),paragraph('Singkat.')]).tail,null);
const noted=split([paragraph('Pasal 11'),paragraph('Awal.'),paragraph('Lanjutan.')]);noted.tail[4]=[paragraph('Catatan tambahan pengguna.')];
assert.equal(textOf(direct(matrixArticleRows(table(noted))[0],'tc')[4]),'Catatan tambahan pengguna.');
assert.equal(split([paragraph('Pasal 11')]),null);
const source=we(doc,'tbl'),unrelated=row([[paragraph('')],[paragraph('')],[paragraph('Data pengguna')],[paragraph('Data pengguna')],[paragraph('')]]);source.appendChild(unrelated);assert.equal(matrixArticleRows(source)[0],unrelated);
const text='(1) '+'Rumusan sumber tetap utuh. '.repeat(50),parts=split([paragraph('Pasal 11'),paragraph(text)]),t=table(parts);
const tail=direct(t,'tr')[1];nodes(tail,'bookmarkStart').forEach(n=>n.remove());
assert.equal(matrixArticleRows(t).length,2);assert.equal(direct(t,'tr').flatMap(r=>direct(direct(r,'tc')[2],'p').map(textOf)).join(''),'Pasal 11'+text);
const body=paragraph('(1) '+'Rumusan merah. '.repeat(100)),rp=we(doc,'rPr');property(rp,'color',{val:'FF0000'});direct(body,'r')[0].insertBefore(rp,direct(body,'r')[0].firstChild);
const colored=matrixArticleRows(table(split([paragraph('Pasal 11'),body])))[0];assert.equal(nodes(direct(colored,'tc')[2],'color').filter(n=>val(n)==='FF0000').length,2);
assert.equal(articleLeadCut('a'.repeat(179)+'😀'+'b'.repeat(20),180),179);
assert.ok(articleLeadCut('Baris.\n'.repeat(200))<100);
console.log('PASS: bounded article opening, complete long-body rejoin, independent columns, colors, ordinary rows and missing-marker fallback.');
