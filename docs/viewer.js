'use strict';
let scaleMode = '100',
    pageWidths = [];
const pages = document.getElementById('pages');

function resize() {
    const height = Math.ceil(pages.getBoundingClientRect().height + 8);
    parent.postMessage({
        type: 'draft-viewer-size',
        height
    }, parent.location.origin === 'null' ? '*' : parent.location.origin);
}

function setScale(value) {
    scaleMode = String(value);
    const wrapper = pages.querySelector('.worddoc-wrapper');
    if (!wrapper) return;
    const width = Math.max(1, ...pageWidths);
    const zoom = value === 'fit' ? Math.min(1, (document.documentElement.clientWidth - 44) / width) : Number(value) / 100;
    wrapper.style.zoom = String(Math.max(.25, zoom));
    requestAnimationFrame(() => requestAnimationFrame(resize));
    return Math.round(zoom * 100);
}
window.setDraftScale = setScale;
window.renderDraft = async function(buffer) {
    document.getElementById('empty').hidden = true;
    await docx.renderAsync(new Uint8Array(buffer), pages, document.getElementById('styles'), {
        className: 'worddoc',
        inWrapper: true,
        ignoreWidth: false,
        ignoreHeight: false,
        ignoreFonts: false,
        breakPages: true,
        paginate: true,
        beforePaginate: preparePreview,
        experimental: true,
        renderHeaders: true,
        renderFooters: true,
        renderFootnotes: true,
        renderEndnotes: true,
        renderChanges: false,
        renderComments: false,
        renderAltChunks: false,
        ignoreLastRenderedPageBreak: true,
        useBase64URL: false
    });
    // Page-relative floating images have no effect on the body/pagination flow.
    for (const drawing of pages.querySelectorAll('[data-page-anchor]')) {
        const position = JSON.parse(drawing.dataset.pageAnchor);
        const section = drawing.closest('section.worddoc');
        section.appendChild(drawing);
        Object.assign(drawing.style, {display:'block', position:'absolute', width:position.width,
            height:position.height, top:position.top, zIndex:'2',
            left:position.align === 'center' ? '50%' : position.left,
            transform:position.align === 'center' ? 'translateX(-50%)' : ''});
    }
    await Promise.all(Array.from(pages.querySelectorAll('img')).map(img => img.complete ? Promise.resolve() : new Promise(resolve => {
        img.onload = resolve;
        img.onerror = resolve;
    })));
    // Links are preview text, never executable/navigation targets.
    for (const link of pages.querySelectorAll('a[href]')) link.removeAttribute('href');
    for (const p of pages.querySelectorAll('article p')) {
        if (getComputedStyle(p).textAlign === 'justify') p.style.textAlignLast = 'start';
    }
    await document.fonts.ready;
    stabilizeNumberedPreview();
    // docx renderer leaves explicit tab widths in inline spans. Keep those intact.
    const sections = Array.from(pages.querySelectorAll('section.worddoc'));
    pageWidths = sections.map(s => s.offsetWidth);
    sections.forEach((s, i) => {
        s.dataset.pageLabel = 'Halaman ' + (i + 1) + ' / ' + sections.length;
    });
    const zoom = setScale(scaleMode);
    resize();
    return {
        pages: sections.length,
        images: pages.querySelectorAll('img').length,
        zoom
    };
};
window.clearDraftHighlights = function() {
    hideTooltip();
    for (const m of pages.querySelectorAll('.draft-highlight')) m.replaceWith(document.createTextNode(m.textContent));
    pages.normalize();
};

function normalizedWithMap(text) {
    let s = '',
        map = [];
    for (let i = 0; i < text.length; i++) {
        if (/\s/.test(text[i])) {
            if (s && !s.endsWith(' ')) {
                s += ' ';
                map.push(i);
            }
        } else {
            s += text[i];
            map.push(i);
        }
    }
    return {
        text: s,
        map
    };
}

function paintRange(p, start, end) {
    const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    const parts = [];
    let n, offset = 0;
    while ((n = walker.nextNode())) {
        parts.push({
            node: n,
            start: offset,
            end: offset + n.textContent.length
        });
        offset += n.textContent.length;
    }
    let first = null;
    for (const part of parts.reverse()) {
        const from = Math.max(start, part.start), to = Math.min(end, part.end);
        if (from >= to) continue;
        const range = document.createRange();
        range.setStart(part.node, from - part.start);
        range.setEnd(part.node, to - part.start);
        const mark = document.createElement('span');
        mark.className = 'draft-highlight';
        mark.appendChild(range.extractContents());
        range.insertNode(mark);
        first = mark;
    }
    return first;
}

window.highlightDraft = function(targets, scroll) {
    window.clearDraftHighlights();
    let first = null;
    for (const target of targets) {
        const anchors = Array.from(pages.querySelectorAll('[id="' + target.anchor + '"],[id^="' + target.anchor + '__"]'));
        if (!anchors.length) continue;
        const all = Array.from(pages.querySelectorAll('article p'));
        const candidates = [];
        for (const anchor of anchors) {
            const firstP = anchor.closest('p');
            if (!firstP) continue;
            const startAt = all.indexOf(firstP);
            for (let i = startAt; i < all.length; i++) {
                if (i > startAt && all[i].querySelector('[id^="p3h_"]')) break;
                if (!candidates.includes(all[i])) candidates.push(all[i]);
            }
        }

        const source = normalizedWithMap(target.text);
        for (const range of target.ranges) {
            const sourceStart = normalizedWithMap(target.text.slice(0, range.start)).text.length;
            const word = normalizedWithMap(target.text.slice(range.start, range.end)).text;
            const before = source.text.slice(Math.max(0, sourceStart - 28), sourceStart).trim(),
                after = source.text.slice(sourceStart + word.length, sourceStart + word.length + 28).trim();
            let best = null;
            for (const p of candidates) {
                const actual = normalizedWithMap(p.textContent);
                let pos = -1;
                while ((pos = actual.text.indexOf(word, pos + 1)) >= 0) {
                    const left = actual.text.slice(Math.max(0, pos - 28), pos).trim(),
                        right = actual.text.slice(pos + word.length, pos + word.length + 28).trim();
                    let score = 0;
                    for (let k = 1; k <= Math.min(before.length, left.length); k++)
                        if (before.slice(-k) === left.slice(-k)) score = k;
                    for (let k = 1; k <= Math.min(after.length, right.length); k++)
                        if (after.slice(0, k) === right.slice(0, k)) score += 1;
                    if (!best || score > best.score) best = {
                        p,
                        score,
                        start: actual.map[pos],
                        end: actual.map[pos + word.length - 1] + 1
                    };
                }
            }
            if (best) {
                const mark = paintRange(best.p, best.start, best.end);
                if (mark) {
                    for (const mark of best.p.querySelectorAll('.draft-highlight')) {
                    mark.tabIndex = 0;
                    mark.dataset.note = target.tooltip || 'Bagian ini perlu diperiksa.';
                    mark.setAttribute('role', 'button');
                    mark.setAttribute('aria-label', mark.textContent + '. ' + mark.dataset.note);
                    }
                }
                first = first || mark;
            }
        }
    }
    if (scroll && first) {
        const rect = first.getBoundingClientRect();
        parent.postMessage({
            type: 'draft-viewer-location',
            top: rect.top + window.scrollY
        }, parent.location.origin === 'null' ? '*' : parent.location.origin);
    }
    return pages.querySelectorAll('.draft-highlight').length;
};
window.addEventListener('resize', () => {
    if (scaleMode === 'fit') setScale(scaleMode);
    resize();
});
// Tooltip berada di luar paragraf Word agar tidak mengubah pemenggalan halaman.
const notePopup = document.createElement('div');
notePopup.id = 'note-popup';
notePopup.setAttribute('role', 'tooltip');
notePopup.hidden = true;
document.body.appendChild(notePopup);
let pinnedMark = null;

function hideTooltip() {
    notePopup.hidden = true;
    pinnedMark = null;
}

function showTooltip(mark, pinned = false) {
    notePopup.textContent = mark.dataset.note;
    notePopup.hidden = false;
    if (pinned) pinnedMark = mark;
    const rect = mark.getBoundingClientRect();
    const width = Math.min(340, innerWidth - 24);
    notePopup.style.width = width + 'px';
    notePopup.style.left = Math.max(12, Math.min(rect.left, innerWidth - width - 12)) + 'px';
    const height = notePopup.getBoundingClientRect().height;
    notePopup.style.top = Math.max(12, rect.top > height + 18 ? rect.top - height - 10 : Math.min(innerHeight - height - 12, rect.bottom + 10)) + 'px';
}
pages.addEventListener('pointerover', event => {
    const mark = event.target.closest('.draft-highlight');
    if (mark) showTooltip(mark);
});
pages.addEventListener('pointerout', event => {
    if (!pinnedMark && !notePopup.matches(':hover')) notePopup.hidden = true;
});
pages.addEventListener('focusin', event => {
    const mark = event.target.closest('.draft-highlight');
    if (mark) showTooltip(mark);
});
pages.addEventListener('focusout', () => {
    if (!pinnedMark) notePopup.hidden = true;
});
pages.addEventListener('click', event => {
    const mark = event.target.closest('.draft-highlight');
    if (mark) showTooltip(mark, true);
    else hideTooltip();
});
pages.addEventListener('keydown', event => {
    const mark = event.target.closest('.draft-highlight');
    if (mark && ['Enter', ' '].includes(event.key)) {
        event.preventDefault();
        showTooltip(mark, true);
    }
    if (event.key === 'Escape') hideTooltip();
});
window.addEventListener('scroll', hideTooltip);

/** Preview only: keep the label outside the justified text area.
 * Range extraction preserves inline italics, bookmarks and exact textContent.
 */
function preparePreview() {
    // HTML rowSpan cannot cross page tables. Give each matrix continuation its
    // own empty grid cells before pagination; exported Word merges stay intact.
    for (const table of pages.querySelectorAll('article table')) {
        const rows=Array.from(table.rows),head=rows[0]&&Array.from(rows[0].cells);
        if(!head||head.length!==5||!/^No$/i.test(head[0].textContent.trim())||!/^(?:Rancangan|Ranperda|Ranpergub) Awal$/i.test(head[2].textContent.trim())||!/Hasil Penyempurnaan/i.test(head[3].textContent))continue;
        table.dataset.matrix='true';
        table.style.tableLayout='fixed';
        table.style.border='0.5pt solid #000';
        const ends=[];
        rows.forEach((row,index)=>{
            let column=0;
            for(const cell of Array.from(row.cells)){
                const width=cell.colSpan||1,span=cell.rowSpan||1;
                cell.dataset.gridColumn=String(column);
                if(span>1){for(let k=0;k<width;k++)ends[column+k]=index+span-1;cell.rowSpan=1;}
                else if(cell.style.display==='none'&&ends[column]>=index){cell.style.removeProperty('display');cell.rowSpan=1;}
                column+=width;
            }
        });
    }
    stabilizeNumberedPreview();
}

function stabilizeNumberedPreview() {
    for (const p of pages.querySelectorAll('article p')) {
        if (p.querySelector(':scope > .preview-marker')) continue;
        if (stabilizeOutlinePreview(p)) continue;
        const tab = p.querySelector('.worddoc-tab-stop');
        if (!tab || !/^\s*(?:\(\d+\)|[a-z]\.|\d+\.)[\s\u00a0]/i.test(p.textContent)) continue;
        const before = p.textContent;
        const style = getComputedStyle(p);
        const alignment = style.textAlign;
        const hanging = Math.max(24, -parseFloat(style.textIndent) || 0);
        const left = parseFloat(style.marginInlineStart) || 0;
        const range = document.createRange();
        range.setStart(p, 0);
        range.setEndAfter(tab);
        const marker = document.createElement('span');
        marker.className = 'preview-marker';
        marker.append(range.extractContents());
        const content = document.createElement('span');
        content.className = 'preview-content';
        while (p.firstChild) content.append(p.firstChild);
        p.append(marker, content);
        p.style.display = 'grid';
        p.style.gridTemplateColumns = hanging + 'px minmax(0, 1fr)';
        p.style.marginInlineStart = Math.max(0, left - hanging) + 'px';
        p.style.textIndent = '0px';
        p.style.textAlign = 'left';
        content.style.textAlign = alignment;
        content.style.textAlignLast = 'start';
        if (p.textContent !== before) throw Error('Teks pratinjau berubah saat merapikan penomoran.');
    }
}

/** The renderer represents Word tabs as em spaces. Keep BAB references inside
 * an ayat in the same three columns as their exported hanging-indent layout. */
function stabilizeOutlinePreview(p) {
    const tabs = [...p.querySelectorAll('.worddoc-tab-stop')];
    if (tabs.length !== 2 || !/^\s*BAB\s+[IVXLCDM]+\.?\s*:\s+\S/i.test(p.textContent)) return false;
    const before = p.textContent;
    const style = getComputedStyle(p);
    const hanging = -parseFloat(style.textIndent);
    if (!(hanging > 30)) return false;
    const left = parseFloat(style.marginInlineStart) || 0;
    const marker = document.createElement('span');
    marker.className = 'preview-marker';
    const range = document.createRange();
    range.setStart(p, 0);
    range.setEndAfter(tabs[0]);
    marker.append(range.extractContents());
    const colon = document.createElement('span');
    colon.className = 'preview-colon';
    range.setStart(p, 0);
    range.setEndAfter(tabs[1]);
    colon.append(range.extractContents());
    const content = document.createElement('span');
    content.className = 'preview-content';
    while (p.firstChild) content.append(p.firstChild);
    p.append(marker, colon, content);
    // Exported stops are 4819 and 5103 twips (284 twips between : and text).
    const colonWidth = Math.min(284 / 15, hanging / 4);
    p.classList.add('preview-outline');
    p.style.display = 'grid';
    p.style.gridTemplateColumns = (hanging - colonWidth) + 'px ' + colonWidth + 'px minmax(0, 1fr)';
    p.style.marginInlineStart = Math.max(0, left - hanging) + 'px';
    p.style.textIndent = '0px';
    p.style.textAlign = 'left';
    if (p.textContent !== before) throw Error('Teks pratinjau berubah saat merapikan daftar BAB.');
    return true;
}
