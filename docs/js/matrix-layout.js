/** Opening numbers and document heading come from source rows, never invented fields. */
export function matrixRowNumbers(rows) {
    let number=0, opening=true;
    return rows.map(row=>{
        if(row.sectionKind!=='opening')opening=false;
        return opening?String(++number):'';
    });
}

export function matrixHeadingLines(rows) {
    const title=rows.find(row=>row.label==='Judul'&&row.sectionKind==='opening');
    const lines=(title?.ps||[]).filter(p=>p.node.localName==='p').map(p=>p.text.replace(/\s+/g,' ').trim()).filter(Boolean);
    if(/^RANCANGAN$/i.test(lines[0]||'')&&/^(?:PERATURAN|KEPUTUSAN)\b/i.test(lines[1]||''))lines.splice(0,2,lines[0]+' '+lines[1]);
    return lines;
}
