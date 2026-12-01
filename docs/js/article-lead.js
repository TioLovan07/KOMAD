/** Bounded, non-splitting article opening plus an editable continuation in the same visual group. */
import {direct,nodes,val,norm,textOf,we,property} from './xml.js';
import {replaceTermRange} from './defined-terms.js';

const LEAD='komad_lead_',TAIL='komad_tail_';
const heading=p=>p?.localName==='p'&&/^Pasal\s+(?:\d+[A-Za-z]?|[IVXLCDM]+)$/i.test(norm(textOf(p)));
export function articleLeadCut(text,limit=420) {
    let end=0,budget=0;
    while(end<text.length){const cost=/[\r\n]/.test(text[end])?40:text[end]==='\t'?8:1;if(budget+cost>limit)break;budget+=cost;end++;}
    if(end===text.length)return end;
    let cut=text.lastIndexOf(' ',end);cut=cut>end/2?cut+1:end;
    if(/[\uDC00-\uDFFF]/.test(text[cut]||''))cut--;
    return cut;
}
function orderProperties(pr){const names=['pStyle','keepNext','keepLines','pageBreakBefore','framePr','widowControl','numPr','tabs','suppressAutoHyphens','spacing','ind','contextualSpacing','jc','rPr','sectPr'];for(const n of Array.from(pr.children).sort((a,b)=>names.indexOf(a.localName)-names.indexOf(b.localName)))pr.appendChild(n);}
function mark(p,name,nextBookmark){const doc=p.ownerDocument,id=nextBookmark(),start=we(doc,'bookmarkStart',{id,name}),end=we(doc,'bookmarkEnd',{id});p.insertBefore(start,direct(p,'r')[0]||null);p.appendChild(end);}
function stripMarkers(node){const starts=nodes(node,'bookmarkStart').filter(n=>[LEAD,TAIL].some(p=>val(n,'name').startsWith(p))),ids=new Set(starts.map(n=>val(n,'id')));[...starts,...nodes(node,'bookmarkEnd').filter(n=>ids.has(val(n,'id')))].forEach(n=>n.remove());}

export function splitArticleContents(contents,{key,nextBookmark,blank}) {
    const parts=[];
    for(const col of [2,3]) {
        const source=contents[col],at=source.findIndex(heading),body=source[at+1];
        if(at<0||body?.localName!=='p'||!norm(textOf(body))||/^(?:Pasal|BAB|LAMPIRAN)\b/i.test(norm(textOf(body)))||['drawing','pict','object'].some(tag=>nodes(body,tag).length))return null;
        const text=textOf(body),cut=articleLeadCut(text),join=cut<text.length;
        if(join&&['fldChar','footnoteReference','endnoteReference'].some(tag=>nodes(body,tag).length))return null;
        const first=body.cloneNode(true),rest=join?body.cloneNode(true):null;
        if(rest){
            replaceTermRange(first,cut,text.length,'');replaceTermRange(rest,0,cut,'');
            [...nodes(rest,'bookmarkStart'),...nodes(rest,'bookmarkEnd')].forEach(n=>n.remove());
            const fp=direct(first,'pPr')[0],rp=direct(rest,'pPr')[0],ind=direct(rp,'ind')[0];
            property(fp,'spacing',{before:0,after:0,line:240,lineRule:'auto'});property(rp,'spacing',{before:0,after:40,line:240,lineRule:'auto'});
            property(rp,'ind',{left:val(ind,'left')||0,right:0,firstLine:0});orderProperties(fp);orderProperties(rp);
        }
        parts.push({lead:[...source.slice(0,at+1),first],tail:[...(rest?[rest]:[]),...source.slice(at+2)],join});
    }
    const lead=contents.map((ps,i)=>i===2?parts[0].lead:i===3?parts[1].lead:ps);
    if(parts.every(p=>!p.tail.length))return {lead,tail:null};
    const tail=contents.map((ps,i)=>i===2?parts[0].tail:i===3?parts[1].tail:[blank()]);
    for(const [i,col] of [2,3].entries()){
        const id=key+'_'+col,part=parts[i],first=part.lead.find(heading),last=part.tail[0]?.localName==='p'?part.tail[0]:part.tail[0]&&nodes(part.tail[0],'p')[0];
        if(!last)return null;
        mark(first,LEAD+(part.join?'j_':'p_')+id,nextBookmark);mark(last,TAIL+id,nextBookmark);
    }
    return {lead,tail};
}

/** Recombine only matching generated continuations, keeping user tables and paragraphs intact. */
export function matrixArticleRows(table) {
    const rows=direct(table,'tr'),out=[];
    for(let i=0;i<rows.length;i++) {
        const row=rows[i],next=rows[i+1],cells=direct(row,'tc'),tails=next&&direct(next,'tc');
        if(cells.length!==5||tails?.length!==5){out.push(row);continue;}
        const links=[2,3].map(col=>{
            const mark=nodes(cells[col],'bookmarkStart').find(n=>/^komad_lead_[jp]_\w+$/.test(val(n,'name'))),m=mark&&val(mark,'name').match(/^komad_lead_([jp])_(\w+)$/);
            return m&&nodes(tails[col],'bookmarkStart').some(n=>val(n,'name')===TAIL+m[2])?{join:m[1]==='j',key:m[2]}:null;
        });
        if(!links.every(Boolean)){out.push(row);continue;}
        const merge=cell=>{const pr=direct(cell,'tcPr')[0];return pr&&direct(pr,'vMerge')[0];};
        const merged=[0,1,4].every(col=>val(merge(cells[col]))==='restart'&&!!merge(tails[col]));
        if(!merged){out.push(row);continue;}
        const combined=row.cloneNode(true),target=direct(combined,'tc');
        for(const [n,col] of [2,3].entries()){
            const blocks=Array.from(tails[col].children).filter(p=>['p','tbl'].includes(p.localName)).map(p=>p.cloneNode(true));
            const first=blocks[0],last=direct(target[col],'p').at(-1);
            if(links[n].join&&first?.localName==='p'&&last&&nodes(first,'bookmarkStart').some(marker=>val(marker,'name')===TAIL+links[n].key)){
                stripMarkers(first);for(const child of Array.from(first.children))if(child.localName!=='pPr')last.appendChild(child);blocks.shift();
            }
            for(const block of blocks)target[col].appendChild(block);
        }
        for(const block of Array.from(tails[4].children).filter(p=>['p','tbl'].includes(p.localName)&&norm(textOf(p))))target[4].appendChild(block.cloneNode(true));
        stripMarkers(combined);for(const col of [0,1,4])direct(direct(target[col],'tcPr')[0],'vMerge').forEach(n=>n.remove());
        out.push(combined);i++;
    }
    return out;
}
