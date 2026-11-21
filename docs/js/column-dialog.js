/** Source-based mapping for unfamiliar table headers. */
import {$,el} from './xml.js';
export function chooseMatrixColumns(tables) {
 if(!tables.length)return Promise.resolve(null);
 const dialog=$('column-dialog'),table=$('column-table'),header=$('column-header');
 const option=(label,value)=>{const o=el('option',label);o.value=String(value);return o;};
 table.replaceChildren(...tables.map((t,i)=>option('Tabel '+(t.tableIndex+1)+' · '+t.columns+' kolom · '+t.rows+' baris',i)));
 const refresh=()=>{
  const t=tables[Number(table.value)];
  header.replaceChildren(option('Tidak ada baris judul',-1),...t.samples.map(row=>option('Baris '+(row.index+1)+' — '+row.cells.filter(Boolean).join(' | ').slice(0,100),row.index)));
  header.value=String(t.samples[0]?.index??-1);
  for(const role of ['awal','hasil','ket']) {
   const select=$('column-'+role);
   select.replaceChildren(...(role==='ket'?[option('Tidak ada kolom keterangan',-1)]:[]),...Array.from({length:t.columns},(_,i)=>option('Kolom '+(i+1)+' — '+(t.samples.map(r=>r.cells[i]).find(Boolean)||'Kosong').slice(0,75),i)));
   select.value=String(role==='awal'?(t.columns>=5?2:Math.max(0,t.columns-3)):role==='hasil'?(t.columns>=5?3:Math.max(1,t.columns-2)):(t.columns>=3?t.columns-1:-1));
  }
  const body=$('column-samples');body.replaceChildren();
  for(const row of t.samples.slice(0,3)) {
   const tr=el('tr');tr.append(el('th','Baris '+(row.index+1)));
   for(const value of row.cells)tr.append(el('td',value||'—'));
   body.append(tr);
  }
  $('column-error').textContent='';
 };
 table.onchange=refresh;refresh();
 return new Promise(resolve=>{
  let result=null;
  $('column-form').onsubmit=event=>{
   if(event.submitter?.value!=='apply')return;
   event.preventDefault();
   const mapping={tableIndex:tables[Number(table.value)].tableIndex,header:Number(header.value),awal:Number($('column-awal').value),hasil:Number($('column-hasil').value),ket:Number($('column-ket').value)};
   if(mapping.awal===mapping.hasil||(mapping.ket>=0&&[mapping.awal,mapping.hasil].includes(mapping.ket))) {$('column-error').textContent='Pilih kolom yang berbeda untuk setiap peran.';return;}
   result=mapping;dialog.close();
  };
  dialog.onclose=()=>{dialog.onclose=null;resolve(result);};
  dialog.showModal();
 });
}
