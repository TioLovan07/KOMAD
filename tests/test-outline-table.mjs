import assert from 'node:assert/strict';
import {outlineTableRows} from '../docs/js/outline-table.js';
import {DRAFT_FORMAT} from '../docs/js/format-profile.js';
const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const e=(name,children=[],text='')=>({nodeType:1,namespaceURI:W,localName:name,children,childNodes:children,textContent:text});
const p=t=>e('p',[e('r',[e('t',[],t)])]);
const cell=ss=>e('tc',ss.map(p));
const row=(a,b,c)=>e('tr',[cell(a),cell(b),cell(c)]);
const table=e('tbl',[row(['BAB I'],[':'],['PENDAHULUAN.']),row(['BAB II','BAB III'],[':',':'],['METODOLOGI.','PROFIL DAERAH.'])]);
const normalized=outlineTableRows(table);
assert.equal(normalized.length,3);
assert.deepEqual(normalized.map(r=>r.map(p=>p.children[0].children[0].textContent)),[['BAB I',':','PENDAHULUAN.'],['BAB II',':','METODOLOGI.'],['BAB III',':','PROFIL DAERAH.']]);
assert.equal(outlineTableRows(e('tbl',[row(['BAB I','BAB II'],[':'],['Judul satu','Judul dua'])])),null);
assert.equal(outlineTableRows(e('tbl',[row(['Pasal 3'],[':'],['Bukan daftar BAB'])])),null);
for(const role of ['annexChapter','annexChapterTitle']) {
 const pr=DRAFT_FORMAT.roles[role],ind=pr.children.find(c=>c.tag==='ind');
 assert.deepEqual(ind.attrs,{left:'0',right:'0',firstLine:'0'});
 assert.equal(pr.children.find(c=>c.tag==='jc').attrs.val,'center');
}
console.log('PASS: explicit nested outline pairs remain paired; mismatched columns are not guessed; annex chapter profiles use full page width.');
