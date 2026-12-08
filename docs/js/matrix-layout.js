/** Opening numbers and document heading come from source rows, never invented fields. */
export function matrixRowNumbers(rows) {
    let number=0, opening=true;
    return rows.map(row=>{
        if(row.sectionKind!=='opening')opening=false;
        return opening?String(++number):'';
    });
}

/** Material labels follow the reference matrix rather than repeating every heading. */
export function matrixMaterialLabels(rows) {
    const lastArticle=rows.findLastIndex(row=>/^Pasal\s+(?:\d+[A-Za-z]?|[IVXLCDM]+)$/i.test(row.label||'')&&!row.annexContent&&row.sectionKind!=='explanation');
    let annex=false,body=false;
    return rows.map((row,index)=>{
        const label=row.label||'';
        if(row.annexContent||label==='Lampiran'){const value=annex?'':'Lampiran';annex=true;return value;}
        if(['Kop','Judul','Pembukaan'].includes(label))return label;
        if(/^(Menimbang|Mengingat|Menetapkan)$/i.test(label))return label+' :';
        if(index===lastArticle&&row.ps?.some(p=>/^Peraturan\b.*\bmulai berlaku\b/i.test((p.text||'').replace(/\s+/g,' '))))return 'Ketentuan Penutup';
        if(label==='BAB'){const value=body?'':'Batang Tubuh';body=true;return value;}
        if(row.sectionKind==='explanation'&&label==='Penjelasan')return 'Penjelasan';
        return '';
    });
}

export function matrixHeadingLines(rows) {
    const title=rows.find(row=>row.label==='Judul'&&row.sectionKind==='opening');
    const lines=(title?.ps||[]).filter(p=>p.node.localName==='p').map(p=>p.text.replace(/\s+/g,' ').trim()).filter(Boolean);
    if(/^RANCANGAN$/i.test(lines[0]||'')&&/^(?:PERATURAN|KEPUTUSAN)\b/i.test(lines[1]||''))lines.splice(0,2,lines[0]+' '+lines[1]);
    return lines;
}

/** Inspect the regulation title, never citations in the preamble/body. */
export function matrixInitialColumnLabel(rows) {
    const title=matrixHeadingLines(rows).join(' ').replace(/\s+/g,' ').trim();
    if(/^(?:RANCANGAN\s+)?PERATURAN\s+DAERAH\b/i.test(title))return 'Ranperda Awal';
    if(/^(?:RANCANGAN\s+)?PERATURAN\s+GUBERNUR\b/i.test(title))return 'Ranpergub Awal';
    return 'Rancangan Awal';
}

/** 420 twips for the marker, with 480 twips per child level. */
export function matrixListIndent(block,row) {
    const list=block?.list;
    if(!list)return block?.continuationLevel!=null?{left:420+480*block.continuationLevel,right:0,firstLine:0}:{left:0,right:0,firstLine:0};
    const body=!row?.prefix&&row?.sectionKind!=='opening';
    const level=body?Math.max(block.layoutLevel||0,list.kind==='letter'?1:list.kind==='number'&&block.layoutLevel>0?2:0):0;
    return {left:420+480*level,right:0,hanging:420};
}
