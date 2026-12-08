/** Unwrap layout tables only when label/content structure is unambiguous. */
import {direct,norm,textOf,we,blockText} from './xml.js';
import {matrixParagraphs} from './matrix-reader.js';
const labelPattern=/^(?:Menimbang|Mengingat|Menetapkan)\s*:?$/i;
const titlePattern=/^Pasal\s+(?:\d+[A-Za-z]?|[IVXLCDM]+)$/i;
function labelBlock(doc,text) {
    const node=we(doc,'p'),run=we(doc,'r'),t=we(doc,'t');
    t.textContent=text;run.appendChild(t);node.appendChild(run);
    return {node,text,source:''};
}
export function flattenDraftLayout(block,doc,catalog,state=new Map()) {
    if(block.node.localName!=='tbl')return [block];
    const cells=direct(block.node,'tr').map(r=>direct(r,'tc'));
    if(!cells.length)return [block];
    // A substantive table with ordinary text in its first column stays intact.
    const twoColumn=cells.some(cs=>cs.length===2)&&cells.every(cs=>
        cs.length===1||(cs.length===2&&(!norm(textOf(cs[0]))||labelPattern.test(norm(textOf(cs[0]))))))&&
        cells.some(cs=>direct(cs.at(-1),'p').some(p=>titlePattern.test(norm(textOf(p)))));
    const first=cells[0],preamble=[3,4].includes(first.length)&&
        cells.every(cs=>cs.length===first.length&&(!norm(textOf(cs[0]))||labelPattern.test(norm(textOf(cs[0])))))&&
        norm(textOf(first[1]))===':'&&cells.every(cs=>['',':'].includes(norm(textOf(cs[1]))));
    if(!twoColumn&&!preamble)return [block];
    const out=[];
    for(const cs of cells) {
        const content=matrixParagraphs(cs.at(-1),catalog,state);
        const label=cs.length>1?norm(textOf(cs[0])):'';
        // Some layouts put Menetapkan beside MEMUTUSKAN in the same table row.
        if(/^Menetapkan\s*:?$/i.test(label)&&/^MEMUTUSKAN\s*:/i.test(norm(content[0]?.text||'')))out.push(content.shift());
        if(label)out.push(labelBlock(doc,label.replace(/\s*:\s*$/,'')+':'));
        const marker=preamble&&cs.length===4?norm(textOf(cs[2])):'';
        if(marker&&content[0]?.node.localName==='p'&&!content[0].list){
            const p=content[0].node,r=we(doc,'r'),t=we(doc,'t');t.textContent=marker+'\t';r.appendChild(t);p.insertBefore(r,direct(p,'r')[0]||null);content[0].text=blockText(p);
        }
        out.push(...content);
    }
    return out;
}
