import {issueGuidance} from './issue-guidance.js';
import {textOf,nodes} from './xml.js';
/** Sorotan hanya hidup di iframe pratinjau; tidak dimasukkan ke file Word. */
import {
    $
} from './xml.js';
import {
    model
} from './state.js';
import {
    effectiveRows,
    replacementMatches
} from './draft-model.js';

export function highlightIssue(issue, scroll = false, locationIndex = null) {
    const viewer = $('draft-frame')?.contentWindow;
    if (!viewer?.highlightDraft) return 0;
    viewer.clearDraftHighlights();
    const explanation=$('issue-explanation');
    if(explanation) {
        explanation.hidden=!issue;
        if(issue) {
            const g=issueGuidance(issue);
            const brief=(text,limit)=>text.length>limit?text.slice(0,limit)+'… (rincian lengkap pada kartu catatan)':text;
            explanation.textContent=issue.title+'\nMasalah: '+brief(g.problem,320)+'\nTindakan: '+brief(g.action,360);
        } else explanation.textContent='';
    }
    if (!issue || !model) return 0;
    const rows = effectiveRows();
    const targets = [];
    const locations = locationIndex === null ? issue.locations : [issue.locations[locationIndex]];
    for (const location of locations || []) {
        if (location.sourceOnly) continue;
        const source = rows.find(row => row.index === location.rowIndex)?.ps.find(block => block.sourceBlockIndex === location.blockIndex)?.text;
        if (!source) continue;
        let needle = location.word;
        if (['correction','term'].includes(issue.kind) && issue.choice === 'apply') needle = issue.replacement;
        let ranges = [];
        if (needle) {
            let positions = issue.kind === 'correction' ? replacementMatches(source, needle) : [...source.matchAll(new RegExp(needle.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'g'))].map(match => match.index);
            if (location.sourceStart !== undefined) positions = positions.filter(position => position === location.sourceStart);
            ranges = positions.map(start => ({
                start,
                end: start + needle.length
            }));
            if(issue.kind==='term') {
                const block=rows.find(r=>r.index===location.rowIndex)?.ps.find(b=>b.sourceBlockIndex===location.blockIndex);
                const ps=block?.node.localName==='p'?[block.node]:block?nodes(block.node,'p'):[];
                const paragraph=ps[issue.paragraphIndex];
                const paragraphText=paragraph?textOf(paragraph):'';
                const applied=model.issues.filter(i=>i.kind==='term'&&i.choice==='apply'&&i.row.index===location.rowIndex&&i.blockIndex===location.blockIndex&&i.paragraphIndex===issue.paragraphIndex&&i.start<issue.start);
                let prefix=issue.sourceText.slice(0,issue.start);
                for(const i of applied.sort((a,b)=>b.start-a.start))prefix=prefix.slice(0,i.start)+i.replacement+prefix.slice(i.end);
                for(const i of model.issues.filter(i=>i.kind==='correction'&&i.choice==='apply'))for(const start of replacementMatches(prefix,i.word).reverse())prefix=prefix.slice(0,start)+i.replacement+prefix.slice(start+i.word.length);
                const adjusted=prefix.length;
                const offset=source.indexOf(paragraphText);
                const start=offset+adjusted;
                ranges=offset>=0&&source.slice(start,start+needle.length)===needle?[{start,end:start+needle.length}]:ranges.slice(0,1);
            }
        } else {
            const trimmed = source.trim();
            if (trimmed) ranges = [{
                start: source.indexOf(trimmed),
                end: source.indexOf(trimmed) + Math.min(trimmed.length, 180)
            }];
        }
        targets.push({
            anchor: 'p3h_' + location.rowIndex + '_' + location.blockIndex,
            text: source,
            ranges,
            tooltip: location.label + ' — ' + issue.title + '. Masalah: ' + issueGuidance(issue).problem + ' Tindakan: ' + issueGuidance(issue).action
        });
    }
    return viewer.highlightDraft(targets, scroll);
}
