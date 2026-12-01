import assert from 'node:assert/strict';
globalThis.window={};
const elements=new Map(),downloads=[];
const element=()=>({replaceChildren(){},append(){},remove(){},click(){downloads.push(this.download);}});
globalThis.document={getElementById:id=>{if(!elements.has(id))elements.set(id,element());return elements.get(id);},createElement:element};
const {setModel,hasUndownloadedWork}=await import('../docs/js/state.js');
const {downloadWord,downloadReport,clearDownloadLinks}=await import('../docs/js/downloads.js');
setModel(null);assert.equal(hasUndownloadedWork(),false);
const model={name:'contoh.docx',mode:'draft-to-matrix',filename:'matriks.docx',revision:1,previewReady:1,outputBlob:new Blob(['word']),issues:[],decisions:[]};
setModel(model);assert.equal(hasUndownloadedWork(),true);
downloadReport();assert.equal(downloads.at(-1),'Catatan_Penyusunan_Draft.txt');assert.equal(hasUndownloadedWork(),true);
downloadWord();assert.equal(downloads.at(-1),'matriks.docx');assert.equal(hasUndownloadedWork(),false);
model.revision++;assert.equal(hasUndownloadedWork(),true);
downloadWord();assert.equal(hasUndownloadedWork(),true); // stale preview cannot mark the revision downloaded
model.previewReady=model.revision;downloadWord();assert.equal(hasUndownloadedWork(),false);
model.issues.push({resolved:false});model.revision++;model.previewReady=model.revision;
downloadWord();assert.equal(hasUndownloadedWork(),true); // unresolved review still gates Word download
clearDownloadLinks();setModel(null);assert.equal(hasUndownloadedWork(),false);
console.log('PASS: report is not Word, stale previews/review cannot save work, and each changed revision needs its own download.');
