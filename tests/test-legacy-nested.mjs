import assert from 'node:assert/strict';
globalThis.self=globalThis;
const {prepareWordFile}=await import('../docs/js/legacy-import.js');

// Exercise the real OOXML adapter with explicit DOC reader cell/row markers.
let source,xml;
globalThis.docToText={model:()=>source,images:()=>[]};
globalThis.JSZip=class {
 file(name,value){if(name==='word/document.xml')xml=value;return this;}
 async generateAsync(){return new Uint8Array([0]);}
};
const p=(text,kind='p',tableDepth=1,extra={})=>({runs:[{text}],kind,tableDepth,...extra});
const file={name:'nested.doc',size:1,arrayBuffer:async()=>new Uint8Array([0]).buffer};
const nested=[p('BAB I','innerCell',2),p(':','innerCell',2),p('PENDAHULUAN.','innerRowEnd',2,{tblw:[0,100,120,600]}),
 p('BAB II','p',2),p('BAB III','innerCell',2),p(':','p',2),p(':','innerCell',2),
 p('METODOLOGI.','p',2),p('PROFIL DAERAH.','innerRowEnd',2,{tblw:[0,100,120,600]})];
source={body:[p('1','cell'),p('Pasal 3'),...nested,p('','cell'),p('Tetap','rowEnd',1,{tblw:[0,100,700,900]})]};
assert.equal((await prepareWordFile(file)).legacy,true);
assert.equal((xml.match(/<w:tbl>/g)||[]).length,2);
assert.equal((xml.match(/<w:tr>/g)||[]).length,3);
assert.equal((xml.match(/<w:tc>/g)||[]).length,9);
assert.match(xml,/<w:tblGrid><w:gridCol w:w="100"\/><w:gridCol w:w="20"\/><w:gridCol w:w="480"\/><\/w:tblGrid>/);
assert.ok(xml.indexOf('BAB II')<xml.indexOf('BAB III'));
assert.match(xml,/<\/w:tbl><w:p>/); // The outer cell continues after its nested table.
const end=source.body.find(p=>p.kind==='innerRowEnd');
delete end.tblw;
await assert.rejects(prepareWordFile(file),/Batas kolom tabel di dalam sel/);
end.tblw=[0,100,120,600];
end.kind='innerCell';
await assert.rejects(prepareWordFile(file),/Batas kolom|belum lengkap/);
console.log('PASS: DOC nested rows and multi-paragraph cells survive; ambiguous or incomplete nested rows are rejected.');
