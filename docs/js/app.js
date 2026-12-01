/** Titik masuk antarmuka KOMAD. Alur: pilih matriks → periksa → unduh Word. */
import {
    $,
    el,
    norm
} from './xml.js';
import {
    model,
    setModel,
    hasUndownloadedWork
} from './state.js';
import {
    readMatrix
} from './matrix-parser.js';
import {chooseMatrixColumns} from './column-dialog.js';
import {readDraft} from './draft-reader.js';
import {
    pending,
    effectiveRows
} from './draft-model.js';
import {
    renderReview
} from './review-panel.js';
import {
    initializePreview,
    schedulePreview,
    cancelPreview
} from './preview.js';
import {
    clearDownloadLinks,
    isDraftReady,
    downloadWord,
    downloadReport
} from './downloads.js';

let currentStage = 1;
let importSerial = 0;
let conversionMode='matrix-to-draft';

function updateMode() {
    const reverse=conversionMode==='draft-to-matrix';
    document.querySelectorAll('[data-conversion]').forEach(button=>button.setAttribute('aria-pressed',String(button.dataset.conversion===conversionMode)));
    $('heading-1').textContent=reverse?'Dari draft, menjadi matriks peraturan.':'Dari matriks, menjadi draft peraturan.';
    $('mode-description').textContent=reverse?'Pilih draft Word. Periksa susunan tabel, lalu unduh matriks yang dapat diedit.':'Pilih matriks hasil harmonisasi, periksa bagian yang ditandai dan kelengkapan isinya, lalu unduh draft Word.';
    $('upload-title').textContent=reverse?'Mulai dengan file draft':'Mulai dengan file matriks';
    $('pick').textContent=reverse?'Pilih File Draft Word':'Pilih File Matriks Word';
    $('mode-tip').textContent=reverse?'Kedua kolom diisi dengan naskah yang sama. Edit kolom Hasil Penyempurnaan dan isi Keterangan di Word. Lampiran hanya memuat judul/kepala dan tanda tangan yang tersedia.':'Seluruh teks hitam dan merah pada kolom hasil digunakan. Jika kosong atau bertuliskan “Tetap”, rumusan awal digunakan sesuai bagian yang cocok.';
    $('upload-hint').textContent=reverse?'Gunakan draft dengan judul BAB dan Pasal yang jelas. Spasi atau margin yang berbeda dapat dibaca.':'Siapkan matriks dengan kolom rumusan awal dan hasil penyempurnaan. Gunakan “Lihat Contoh” untuk mengenali susunannya.';
    $('mode-tip-title').textContent=reverse?'Matriks siap disunting.':'Rumusan hasil diutamakan.';
    $('step-pick').textContent=reverse?'Pilih draft':'Pilih matriks';
    $('heading-pick-step').textContent=reverse?'01 / Pilih draft':'01 / Pilih matriks';
    $('step-review').textContent=reverse?'Periksa matriks':'Periksa draft';
    $('heading-review-step').textContent=reverse?'02 / Periksa matriks':'02 / Periksa draft';
    $('preview-title').textContent=reverse?'Pratinjau matriks':'Pratinjau draft';
    $('revise').textContent=reverse?'Ganti File Draft':'Ganti File Matriks';
    $('result-ready').textContent=reverse?'Matriks siap disimpan':'Draft siap disimpan';
    $('download').textContent=reverse?'Unduh Matriks Word':'Unduh Draft Word';
    $('instruction-pick').textContent=reverse?'Pilih draft':'Pilih matriks';
    $('instruction-review').textContent=reverse?'Periksa matriks':'Periksa draft';
    $('instruction-pick-detail').textContent=reverse?'Pilih naskah peraturan yang akan disusun menjadi tabel matriks.':'Pilih file hasil harmonisasi yang akan disusun menjadi draft.';
}

function setStatus(message, error = false) {
    $('status').textContent = message;
    $('status').className = 'status-message' + (error ? ' error' : '');
}

function showStage(number) {
    if (number > 1 && !model) return;
    if (number === 3 && !isDraftReady()) {
        setStatus('Selesaikan seluruh catatan dan tunggu pratinjau selesai sebelum melanjutkan ke unduhan.');
        return;
    }
    currentStage = number;
    $('stage-1').hidden = number !== 1;
    $('work').hidden = number === 1;
    $('stage-2').hidden = number !== 2;
    $('stage-3').hidden = number !== 3;
    document.querySelectorAll('.step').forEach(button => {
        if (Number(button.dataset.stage) === number) button.setAttribute('aria-current', 'step');
        else button.removeAttribute('aria-current');
    });
    if (number === 3) renderDownloadSummary();
    window.scrollTo({
        top: 0,
        behavior: 'smooth'
    });
}

function updateReadiness() {
    const count = model ? pending().length : 0;
    const ready = isDraftReady();
    $('to-download').disabled = !ready;
    $('download').disabled = !ready;
    $('count').textContent = String(count);
    $('ready').textContent = !model ? '' : count ? count + ' catatan perlu ditangani sebelum unduhan.' : ready ? 'Seluruh catatan telah ditangani. Periksa hasil, lalu lanjutkan ke unduhan.' : 'Menunggu seluruh halaman selesai ditampilkan…';
    document.querySelector('[data-stage="2"]').disabled = !model;
    document.querySelector('[data-stage="3"]').disabled = !ready;
}

function renderDownloadSummary() {
    $('download-filename').textContent = model.filename;
    const remainingData = model.issues.filter(issue => issue.kind === 'advisory').length;
    const correctionCount = model.issues.filter(issue => ['correction','term'].includes(issue.kind) && issue.choice === 'apply').length;
    const entries = [
        ['Status pemeriksaan', pending().length ? pending().length + ' catatan belum ditangani' : 'Seluruh catatan ditangani'],
        ['Rekomendasi diterapkan', correctionCount + ' rekomendasi'],
        ['Tempat isian', remainingData ? 'Masih perlu dilengkapi sesuai sumber' : 'Tidak ada penanda kosong terdeteksi'],
        ['Format dokumen', model.mode==='draft-to-matrix'?'Tabel lima kolom · landscape 33 × 21,6 cm · isi sel dapat diedit':'Bookman Old Style 12 pt · F4 potret · Pasal: Before 8 pt, After 0 pt · halaman pertama: teks 8 cm dari atas'],
        ['Lampiran', model.mode==='draft-to-matrix'?'Hanya judul/kepala dan tanda tangan sumber; rincian isi tidak dimasukkan':model.rows.some(r=>r.annexContent)?'Bagian lampiran yang tersedia pada matriks diteruskan':'Tidak ada bagian lampiran pada matriks; halaman lampiran tidak dibuat'],
    ];
    $('download-summary').replaceChildren(...entries.map(([label, value]) => {
        const row = el('div', undefined, 'summary-row');
        row.append(el('span', label), el('strong', value));
        return row;
    }));
}

function renderDocument() {
    $('filename').textContent = model.name;
    const articleCount = effectiveRows().flatMap(row => row.ps).filter(block => /^Pasal\s+\d+[A-Za-z]?$/i.test(norm(block.text))).length;
    $('stats').replaceChildren(...[model.rows.length + (model.mode==='draft-to-matrix'?' baris keluaran':' baris matriks'), articleCount + ' pasal'].map(text => el('span', text)));
    renderReview(() => {
        clearDownloadLinks();
        renderDocument();
        setStatus('Pilihan dicatat. Pratinjau dan draft Word diperbarui.');
    });
    schedulePreview();
    updateReadiness();
}

async function importMatrix(file) {
    if (!file) return;
    const serial = ++importSerial;
    $('pick').disabled = true;
    setStatus(conversionMode==='draft-to-matrix'?'Membaca draft dan menyusun matriks…':'Membaca matriks dan memeriksa rumusan…');
    try {
        let nextModel;
        try {nextModel=await (conversionMode==='draft-to-matrix'?readDraft:readMatrix)(file);}
        catch(error) {
            if(!error.columnChoices?.length)throw error;
            setStatus('Cocokkan kolom dengan contoh isi matriks.');
            const mapping=await chooseMatrixColumns(error.columnChoices);
            if(serial!==importSerial)return;
            if(!mapping){setStatus('Pemilihan kolom dibatalkan.');return;}
            nextModel=await readMatrix(file,{mapping});
        }
        if (serial !== importSerial) return;
        cancelPreview();
        clearDownloadLinks();
        setModel(nextModel);
        renderDocument();
        showStage(2);
        setStatus(conversionMode==='draft-to-matrix'?'Draft terbaca. Periksa susunan tabel dan seluruh halaman matriks.':'Matriks terbaca. Periksa catatan dan seluruh halaman draft.');
    } catch (error) {
        if (serial !== importSerial) return;
        // Draft yang sedang dikerjakan tetap tersedia jika unggahan revisi gagal.
        setStatus('Dokumen belum dapat diproses. ' + error.message, true);
    } finally {
        if (serial === importSerial) $('pick').disabled = false;
    }
}

function resetDocument() {
    importSerial++;
    cancelPreview();
    clearDownloadLinks();
    setModel(null);
    $('file').value = '';
    $('pick').disabled = false;
    setStatus('');
    updateReadiness();
    showStage(1);
}

function confirmDiscard(action) {
    if(!hasUndownloadedWork())return Promise.resolve(true);
    const dialog=$('switch-dialog');
    if(dialog.open)return Promise.resolve(false);
    $('switch-question').textContent='Hasil pekerjaan terbaru belum diunduh. Apakah yakin ingin '+action+'?';
    dialog.returnValue='';
    return new Promise(resolve=>{
        dialog.onclose=()=>{dialog.onclose=null;resolve(dialog.returnValue==='discard');};
        dialog.showModal();
    });
}

async function changeMode(nextMode) {
    if(nextMode===conversionMode)return;
    if(!await confirmDiscard('ganti fitur'))return;
    resetDocument();
    conversionMode=nextMode;
    updateMode();
    setStatus(nextMode==='draft-to-matrix'?'Fitur Draft → Matriks dipilih. Silakan pilih file draft.':'Fitur Matriks → Draft dipilih. Silakan pilih file matriks.');
}

function initializeHelp() {
    $('help').onclick = () => $('guide').showModal();
    $('example').onclick = () => $('example-dialog').showModal();
    $('guide-example').onclick = () => {
        $('guide').close();
        $('example-dialog').showModal();
    };
    $('install-info').onclick = () => $('offline').showModal();
    document.querySelectorAll('.close').forEach(button => button.onclick = () => button.closest('dialog').close());
    $('try-example').onclick = async () => {
        if(!await confirmDiscard('membuka contoh'))return;
        resetDocument();
        conversionMode='matrix-to-draft';updateMode();
        $('example-dialog').close();
        setStatus('Membuka matriks contoh…');
        try {
            const response = await fetch('./assets/Contoh_Matriks_KOMAD.docx');
            if (!response.ok) throw Error('Contoh belum tersedia.');
            await importMatrix(new File([await response.blob()], 'Contoh_Matriks_KOMAD.docx', {
                type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
            }));
        } catch (error) {
            setStatus('Contoh belum dapat dibuka. ' + error.message, true);
        }
    };
}

function initializeInterface() {
    document.querySelectorAll('[data-conversion]').forEach(button=>button.onclick=()=>changeMode(button.dataset.conversion));
    $('pick').onclick = () => $('file').click();
    $('file').onchange = event => importMatrix(event.target.files[0]);
    $('revise').onclick = () => {
        $('file').value = '';
        $('file').click();
    };
    $('new-doc').onclick = async () => {if(await confirmDiscard('mulai dokumen baru'))resetDocument();};
    $('to-download').onclick = () => showStage(3);
    $('back-review').onclick = () => showStage(2);
    $('download').onclick = downloadWord;
    $('report').onclick = downloadReport;
    document.querySelectorAll('.step').forEach(button => button.onclick = () => showStage(Number(button.dataset.stage)));
    $('text-size').onchange = () => {
        const percent = Number($('text-size').value);
        document.documentElement.style.setProperty('--text-scale', percent / 100);
        $('small-text-hint').hidden = percent >= 75;
    };
    document.addEventListener('komad:preview-state', updateReadiness);
    window.addEventListener('beforeunload', event => {
        if (hasUndownloadedWork()) {
            event.preventDefault();
            event.returnValue = '';
        }
    });
    initializeHelp();
    updateMode();
    initializePreview();
    updateReadiness();
}

initializeInterface();
