/** Recognize explicit three-column BAB / separator / title tables without guessing pairs. */
import {direct,norm,textOf} from './xml.js';
export function outlineTableRows(table) {
 const rows=[];
 for(const tr of direct(table,'tr')) {
  const cells=direct(tr,'tc');
  if(cells.length!==3||cells.some(c=>direct(c,'tbl').length))return null;
  const ps=cells.map(c=>direct(c,'p').filter(p=>norm(textOf(p))));
  if(!ps[0].length||ps.some(p=>p.length!==ps[0].length))return null;
  for(let i=0;i<ps[0].length;i++) {
   if(!/^BAB\s+(?:[IVXLCDM]+|\d+)[.]?$/i.test(norm(textOf(ps[0][i])))||norm(textOf(ps[1][i]))!==':')return null;
   rows.push(ps.map(p=>p[i]));
  }
 }
 return rows.length?rows:null;
}
