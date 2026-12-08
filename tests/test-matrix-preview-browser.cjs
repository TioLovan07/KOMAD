/* Optional browser regression check for exported five-column matrices. Start a local docs server first.
 * KOMAD_PLAYWRIGHT_MODULE=/path/to/playwright KOMAD_BROWSER_EXECUTABLE=/path/to/chromium
 * node tests/test-matrix-preview-browser.cjs /path/to/matriks.docx [...]
 * No office documents are bundled with this test.
 */
const fs = require('node:fs');
const assert = require('node:assert/strict');
const {chromium} = require(process.env.KOMAD_PLAYWRIGHT_MODULE || 'playwright');
(async () => {
    assert.ok(process.argv.length > 2, 'Supply exported DOCX paths');
    for (const file of process.argv.slice(2)) {
        const browser = await chromium.launch({
            executablePath: process.env.KOMAD_BROWSER_EXECUTABLE,
            args: ['--no-sandbox','--disable-gpu','--disable-dev-shm-usage','--no-zygote','--single-process']
        });
        try {
            const page = await browser.newPage();
            await page.goto((process.env.KOMAD_TEST_URL || 'http://localhost:8765') + '/viewer.html');
            const result = await page.evaluate(async bytes => {
                const archive=await JSZip.loadAsync(new Uint8Array(bytes));
                const xml=new DOMParser().parseFromString(await archive.file('word/document.xml').async('string'),'application/xml');
                const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
                const direct=(e,n)=>[...e.children].filter(c=>c.namespaceURI===W&&c.localName===n);
                const table=direct(xml.getElementsByTagNameNS(W,'body')[0],'tbl')[0];
                const key=s=>s.replace(/\s/g,'');
                const expected=[2,3].map(col=>key(direct(table,'tr').map(r=>[...direct(r,'tc')[col].getElementsByTagNameNS(W,'t')].map(t=>t.textContent).join('')).join('')));
                await renderDraft(new Uint8Array(bytes).buffer);
                const tables=[...document.querySelectorAll('article table[data-matrix]')];
                const actual=[2,3].map(col=>key(tables.map(t=>[...t.rows].filter(r=>r.dataset.repeatClone!=='true').map(r=>r.cells[col]?.textContent||'').join('')).join('')));
                const widths=tables.map(t=>[...t.rows[0].cells].map(c=>c.getBoundingClientRect().width));
                return {
                    same:expected.every((s,i)=>s===actual[i]),
                    pages:tables.length,
                    stableColumns:widths.every(row=>row.length===5&&row.every((w,i)=>Math.abs(w-widths[0][i])<1)),
                    fullCells:tables.every(t=>[...t.rows].every(r=>r.cells.length===5&&[2,3].every(i=>Math.abs(r.cells[i].getBoundingClientRect().width-widths[0][i])<1))),
                    fullGrids:[...document.querySelectorAll('article td .preview-content')].every(c=>c.getBoundingClientRect().width>150),
                    headers:tables.every(t=>[...t.rows].filter(r=>r.dataset.repeatHeader==='true').length===1),
                    images:[...document.images].every(i=>i.complete&&i.naturalWidth>0)
                };
            }, [...fs.readFileSync(file)]);
            assert.ok(result.same,'Preview lost, duplicated or moved text between wording columns');
            assert.ok(result.stableColumns&&result.fullCells,'Matrix columns shifted on a continuation page');
            assert.ok(result.fullGrids,'Numbered continuation fell into the marker column');
            assert.ok(result.headers,'Each continuation table must repeat exactly one header');
            assert.ok(result.images,'Preview contains a broken image');
            console.log('PASS:',file,result.pages,'pages; intact wording columns, numbering grids, repeated headers and images.');
        } finally { await browser.close(); }
    }
})().catch(error=>{ console.error(error); process.exit(1); });
