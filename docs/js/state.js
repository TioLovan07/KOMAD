/**
 * Satu sumber keadaan dokumen. Modul lain mengimpor binding model yang sama.
 */
export let model = null;
// A report download does not save the Word result. A later revision is new work.
export function hasUndownloadedWork(value = model) {
    return !!value && (!value.outputBlob || value.downloadedRevision !== value.revision);
}
export function setModel(value) {
    model = value;
    window.KOMAD_DOCUMENT_OPEN = !!value;
}
