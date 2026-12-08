/** Editable five-column Word table. Both text columns are independent clones. */
import {parse,xml,nodes,direct,we,property,val,norm,textOf} from './xml.js';
import {matrixInlineDrawings,matrixManualMarker,matrixStripLeading} from './matrix-reader.js';
import {model} from './state.js';
import {effectiveRows,pending} from './draft-model.js';
import {matrixRowNumbers,matrixHeadingLines,matrixMaterialLabels,matrixInitialColumnLabel,matrixListIndent} from './matrix-layout.js';
import {structuralHeadingBlocks,explanationLayouts} from './section-format.js';
const widths=[600,2100,5670,5670,1800];
export async function buildMatrix({allowPending=false}={}) {
 if(!allowPending&&pending().length)throw Error('Periksa catatan sebelum mengunduh matriks.');
 const d=parse(xml(model.doc)),body=nodes(d,'body')[0];body.replaceChildren();
 const out=await JSZip.loadAsync(await model.zip.generateAsync({type:'uint8array'}));
 let bookmark=1000,image=1;
 const rows=effectiveRows(),headings=structuralHeadingBlocks(rows),explanations=explanationLayouts(rows);
 function order(parent,names){const rank=n=>{const i=names.indexOf(n.localName);return i<0?99:i;};for(const child of Array.from(parent.children).sort((a,b)=>rank(a)-rank(b)))parent.appendChild(child);}
 function borderSet(name){const b=we(d,name);for(const side of (name==='tblBorders'?['top','left','bottom','right','insideH','insideV']:['top','left','bottom','right']))b.appendChild(we(d,side,{val:'single',sz:4,color:'000000'}));return b;}
 function plain(text){const p=we(d,'p'),r=we(d,'r'),rp=we(d,'rPr'),t=we(d,'t');rp.appendChild(we(d,'color',{val:'000000'}));t.textContent=text;r.append(rp,t);p.appendChild(r);return p;}
 function compact(p,block,row){
  let pr=direct(p,'pPr')[0];if(!pr){pr=we(d,'pPr');p.insertBefore(pr,p.firstChild);}
  for(const tag of ['sectPr','pageBreakBefore','keepNext','numPr','tabs','framePr','contextualSpacing'])direct(pr,tag).forEach(n=>n.remove());
  // Also suppress numbering inherited through a paragraph style, since the
  // visible marker below is independent in each editable column.
  const numbering=we(d,'numPr');numbering.appendChild(we(d,'numId',{val:0}));pr.appendChild(numbering);
  pr.appendChild(we(d,'keepNext',{val:0}));
  const list=block?.list||matrixManualMarker(textOf(p));
  // Manual leading spaces in the source explanation represented indentation.
  // Its dedicated paragraph indent replaces them in both independent columns.
  if(explanations.has(block)&&!list){const leading=textOf(p).match(/^[ \t]+/);if(leading)matrixStripLeading(p,leading[0].length);}
  // Native numbering is materialized once before cloning to prevent the right column continuing the left list.
  const indent=matrixListIndent({...block,list},row);
  if(list){if(list.prefixLength)matrixStripLeading(p,list.prefixLength);const r=we(d,'r'),t=we(d,'t');t.textContent=list.marker;r.append(t,we(d,'tab'));p.insertBefore(r,direct(p,'r')[0]||null);const tabs=we(d,'tabs');tabs.appendChild(we(d,'tab',{val:'left',pos:indent.left}));pr.appendChild(tabs);}
  property(pr,'spacing',{before:0,after:40,line:240,lineRule:'auto'});
  property(pr,'ind',indent);
  if(block&&/^Pasal\s+(?:\d+[A-Za-z]?|[IVXLCDM]+)$/i.test(norm(textOf(p)))){property(pr,'jc',{val:'center'});property(pr,'keepNext',{val:1});}
  if(headings.has(block)){property(pr,'jc',{val:'center'});property(pr,'ind',{left:0,right:0,firstLine:0});property(pr,'keepNext',{val:1});}
  const explanation=explanations.get(block);
  if(explanation){property(pr,'jc',{val:explanation.align});property(pr,'ind',explanation.ind);property(pr,'spacing',explanation.spacing);property(pr,'keepNext',{val:explanation.keep?1:0});if(list){const tabs=property(pr,'tabs',{});tabs.appendChild(we(d,'tab',{val:'left',pos:explanation.ind.left}));}}
  for(const r of nodes(p,'r')){let rp=direct(r,'rPr')[0];if(!rp){rp=we(d,'rPr');r.insertBefore(rp,r.firstChild);}property(rp,'rFonts',{ascii:'Bookman Old Style',hAnsi:'Bookman Old Style'});property(rp,'sz',{val:24});property(rp,'szCs',{val:24});}
  // Paragraph-mark formatting can otherwise retain the original large line height.
  let rp=direct(pr,'rPr')[0];if(!rp){rp=we(d,'rPr');pr.appendChild(rp);}property(rp,'rFonts',{ascii:'Bookman Old Style',hAnsi:'Bookman Old Style'});property(rp,'sz',{val:24});property(rp,'szCs',{val:24});
  order(pr,['pStyle','keepNext','keepLines','pageBreakBefore','framePr','widowControl','numPr','tabs','suppressAutoHyphens','spacing','ind','contextualSpacing','jc','rPr','sectPr']);
 }
 function normalize(node,block,row,blockIndex){
  const sourcePr=node.localName==='p'?direct(node,'pPr')[0]:null;
  const sourceIndent=Number(val(sourcePr&&direct(sourcePr,'ind')[0],'left'))||0;
  const sourceBefore=Number(val(sourcePr&&direct(sourcePr,'spacing')[0],'before'))||0;
  // Each column must be ordinary, independent Word content, including when
  // the input used locked or XML-bound content controls.
  for(const control of nodes(node,'sdt').reverse()){const content=direct(control,'sdtContent')[0],parent=control.parentNode;if(parent&&content){for(const child of Array.from(content.childNodes))parent.insertBefore(child,control);control.remove();}}
  [...nodes(node,'bookmarkStart'),...nodes(node,'bookmarkEnd')].forEach(n=>n.remove());
  [...nodes(node,'lock'),...nodes(node,'permStart'),...nodes(node,'permEnd'),...nodes(node,'trHeight'),...nodes(node,'cantSplit')].forEach(n=>n.remove());
  // Cached page boundaries belong to the portrait draft, not this landscape table.
  nodes(node,'lastRenderedPageBreak').forEach(n=>n.remove());
  nodes(node,'br').filter(n=>['page','column'].includes(val(n,'type'))).forEach(n=>n.remove());
  matrixInlineDrawings(node);
  if(node.localName==='p')compact(node,block,row);else nodes(node,'p').forEach((p,i)=>compact(p,{list:block?.nestedLists?.[i]},row));
  if(node.localName==='p'&&['Penetapan','Pengundangan'].includes(row.label)){
   const pp=direct(node,'pPr')[0];property(pp,'jc',{val:'left'});property(pp,'ind',{left:row.label==='Penetapan'?2800:0,right:0,firstLine:0});
   const official=row.ps.findIndex(p=>/^(?:Pj\.\s*)?(?:BUPATI|GUBERNUR|WALI\s*KOTA|PRESIDEN|MENTERI|KEPALA|SEKRETARIS)\b/i.test(norm(p.text)));
   if(official>=0&&blockIndex===official+1)property(pp,'spacing',{before:720,after:40,line:240,lineRule:'auto'});
  }
  if(node.localName==='p'&&row.annexContent){
   const pp=direct(node,'pPr')[0];
   if(sourceIndent>0)property(pp,'ind',{left:2800,right:0,firstLine:0});
   property(pp,'spacing',{before:Math.min(480,sourceBefore),after:40,line:240,lineRule:'auto'});
   if(/^(?:Pj\.\s*)?(?:BUPATI|GUBERNUR|WALI\s*KOTA|PRESIDEN|MENTERI|KEPALA)\b/i.test(norm(block.text)))property(pp,'keepNext',{val:1});
  }
  if(node.localName==='p')order(direct(node,'pPr')[0],['pStyle','keepNext','keepLines','pageBreakBefore','framePr','widowControl','numPr','tabs','suppressAutoHyphens','spacing','ind','contextualSpacing','jc','rPr','sectPr']);
  for(const n of [...node.getElementsByTagNameNS('*','docPr')])n.setAttribute('id',String(image++));
  const maxImage=row.label==='Kop'?850000:3400000;
  for(const extent of [...node.getElementsByTagNameNS('*','extent')]){const cx=Number(extent.getAttribute('cx')),cy=Number(extent.getAttribute('cy'));if(cx>maxImage){extent.setAttribute('cx',String(maxImage));extent.setAttribute('cy',String(Math.round(cy*maxImage/cx)));}}
  function fit(t,available){let pr=direct(t,'tblPr')[0];if(!pr){pr=we(d,'tblPr');t.insertBefore(pr,t.firstChild);}property(pr,'tblW',{w:available,type:'dxa'});property(pr,'tblInd',{w:0,type:'dxa'});property(pr,'tblLayout',{type:'fixed'});const grid=direct(t,'tblGrid')[0],cols=grid?direct(grid,'gridCol'):[],total=cols.reduce((s,c)=>s+Number(val(c,'w')),0);if(total)for(const c of cols)c.setAttributeNS(c.namespaceURI,'w:w',String(Math.max(1,Math.round(Number(val(c,'w'))*available/total))));for(const row of direct(t,'tr')){let at=0;const cells=direct(row,'tc');for(const c of cells){let cp=direct(c,'tcPr')[0];if(!cp){cp=we(d,'tcPr');c.insertBefore(cp,c.firstChild);}const span=Number(val(direct(cp,'gridSpan')[0]))||1,width=cols.length?cols.slice(at,at+span).reduce((s,c)=>s+Number(val(c,'w')),0):Math.floor(available/cells.length);property(cp,'tcW',{w:width,type:'dxa'});at+=span;for(const child of direct(c,'tbl'))fit(child,Math.max(200,width-160));}}}
  if(node.localName==='tbl')fit(node,widths[2]-160);else for(const t of direct(node,'tbl'))fit(t,widths[2]-160);
  return node;
 }
 const numbers=matrixRowNumbers(rows),labels=matrixMaterialLabels(rows),heading=matrixHeadingLines(rows);
 heading.forEach((text,i)=>{const p=plain(text);compact(p);const pp=direct(p,'pPr')[0];property(pp,'jc',{val:'center'});property(pp,'spacing',{before:text==='TENTANG'?120:0,after:i===heading.length-1?240:text==='TENTANG'?120:0,line:240,lineRule:'auto'});property(pp,'keepNext',{val:1});body.appendChild(p);});
 const table=we(d,'tbl'),pr=we(d,'tblPr');pr.append(we(d,'tblW',{w:15840,type:'dxa'}),borderSet('tblBorders'),we(d,'tblLayout',{type:'fixed'}));
 const margin=we(d,'tblCellMar');for(const side of ['top','left','bottom','right'])margin.appendChild(we(d,side,{w:80,type:'dxa'}));pr.appendChild(margin);table.appendChild(pr);
 const grid=we(d,'tblGrid');for(const w of widths)grid.appendChild(we(d,'gridCol',{w}));table.appendChild(grid);body.appendChild(table);
 function makeRow(contents,header=false,signature=false,position=null){const tr=we(d,'tr');if(header||signature){const trpr=we(d,'trPr');trpr.appendChild(we(d,header?'tblHeader':'cantSplit',{val:1}));tr.appendChild(trpr);}contents.forEach((content,i)=>{const cell=we(d,'tc'),cp=we(d,'tcPr');cp.appendChild(we(d,'tcW',{w:widths[i],type:'dxa'}));if(position&&[0,1,4].includes(i))cp.appendChild(we(d,'vMerge',{val:position}));cp.appendChild(borderSet('tcBorders'));if(header)cp.appendChild(we(d,'shd',{fill:'E9EEF3',val:'clear'}));if(position){const cm=we(d,'tcMar');cm.appendChild(we(d,position==='restart'?'bottom':'top',{w:0,type:'dxa'}));cp.appendChild(cm);}cp.appendChild(we(d,'vAlign',{val:'top'}));cell.appendChild(cp);for(const p of content)cell.appendChild(p);if(!content.length||content.at(-1).localName==='tbl'){const empty=plain('');compact(empty);cell.appendChild(empty);}tr.appendChild(cell);});table.appendChild(tr);}
 makeRow(['No','Materi',matrixInitialColumnLabel(rows),'Hasil Penyempurnaan','Keterangan'].map(t=>{const p=plain(t),pr=we(d,'pPr');pr.appendChild(we(d,'jc',{val:'center'}));p.insertBefore(pr,p.firstChild);compact(p);return [p];}),true);
 for(const [i,row] of rows.entries()) {
  const clones=column=>row.ps.map((block,j)=>{const node=normalize(block.node.cloneNode(true),block,row,j);if(j===1&&/^Pasal\s/i.test(row.label)&&node.localName==='p')property(direct(node,'pPr')[0],'keepLines',{val:1});if(column==='hasil'){const target=node.localName==='p'?node:nodes(node,'p')[0];if(target){const id=bookmark++,start=we(d,'bookmarkStart',{id,name:'p3h_'+row.index+'_'+j}),end=we(d,'bookmarkEnd',{id});target.insertBefore(start,direct(target,'r')[0]||null);target.appendChild(end);}}return node;});
  const no=plain(numbers[i]),label=plain(labels[i]),note=plain('');[no,label,note].forEach(p=>compact(p));
  const contents=[[no],[label],clones('awal'),clones('hasil'),[note]];
  // One semantic row stays one native Word row. Long articles flow across pages.
  makeRow(contents,false,row.structuralHeading||['Penetapan','Pengundangan'].includes(row.label)||(row.annexContent&&row.ps.length<=20));
 }
 const sect=we(d,'sectPr');sect.append(we(d,'pgSz',{w:18720,h:12240,orient:'landscape'}),we(d,'pgMar',{top:1440,right:1440,bottom:1440,left:1440,header:720,footer:720,gutter:0}));body.appendChild(sect);
 out.file('word/document.xml',xml(d));
 const settingsFile=out.file('word/settings.xml');
 if(settingsFile){const settings=parse(await settingsFile.async('string'));[...nodes(settings,'documentProtection'),...nodes(settings,'writeProtection')].forEach(n=>n.remove());out.file('word/settings.xml',xml(settings));}
 return out.generateAsync({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'});
}
