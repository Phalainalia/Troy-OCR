// =====================================================================
//  OCR for book photos stored in Google Drive (Google Apps Script)
//  One Drive folder = one book. Output = one Google Doc per book.
// =====================================================================

// ===== SETTINGS (edit these) =====
const BOOKS = [
  { name: 'Découvertes dans la Troade', folderId: '1-wPUr3FoN3-NWv6vgxIQX_qrmCu-s5Zd' },
];

const LANGUAGE = 'fr';     // language of the books: 'en', 'es', 'fr', 'de', 'it', 'el' (Greek)...
const SORT_BY = 'name';    // 'name' (recommended) or 'date' (Drive upload time)
const PAGES_PER_RUN = 40;  // Apps Script stops after ~6 minutes, so we work in chunks


// ---------------------------------------------------------------------
// STEP 1: Run this first. It only LISTS the pages in the order the
// script will use, so you can check the order before doing any OCR.
// ---------------------------------------------------------------------
function previewOrder() {
  for (const book of BOOKS) {
    const pages = getSortedImages(book.folderId);
    Logger.log('=== ' + book.name + ': ' + pages.length + ' images ===');
    pages.slice(0, 15).forEach((p, i) => Logger.log((i + 1) + '. ' + p.name));
    Logger.log('...');
    pages.slice(-5).forEach((p, i) => Logger.log((pages.length - 4 + i) + '. ' + p.name));
  }
}


// ---------------------------------------------------------------------
// STEP 2: Run this repeatedly (or with a timer) until the log says
// "All books finished!". It remembers where it stopped each time.
// ---------------------------------------------------------------------
function runOCR() {
  const props = PropertiesService.getScriptProperties();

  for (const book of BOOKS) {
    const progressKey = 'progress_' + book.folderId;
    let done = Number(props.getProperty(progressKey) || 0);   // pages already processed

    const pages = getSortedImages(book.folderId);
    if (done >= pages.length) continue;                       // this book is finished

    const doc = getOrCreateOutputDoc(book, props);
    const body = doc.getBody();
    let processedNow = 0;

    while (done < pages.length && processedNow < PAGES_PER_RUN) {
      const page = pages[done];
      let text;
      try {
        text = ocrImage(page.file);
      } catch (e) {
        text = '[OCR FAILED: ' + e.message + ']';             // keep going, mark the page
      }

      body.appendParagraph('===== Page ' + (done + 1) + ' (' + page.name + ') =====');
      body.appendParagraph(text);

      done++;
      processedNow++;
      props.setProperty(progressKey, String(done));            // save progress after every page
    }

    doc.saveAndClose();
    Logger.log(book.name + ': ' + done + ' / ' + pages.length + ' pages');

    if (done < pages.length) {
      Logger.log('Not finished yet. Run runOCR again to continue.');
      return;
    }
  }
  Logger.log('All books finished!');
}


// ---------------------------------------------------------------------
// Get all images in a folder, sorted in page order.
// ---------------------------------------------------------------------
function getSortedImages(folderId) {
  const iterator = DriveApp.getFolderById(folderId).getFiles();
  const pages = [];

  while (iterator.hasNext()) {
    const file = iterator.next();
    if (file.getMimeType().startsWith('image/')) {
      pages.push({ file: file, name: file.getName(), date: file.getDateCreated().getTime() });
    }
  }

  // "numeric: true" makes IMG_998 come before IMG_1000 (natural order)
  const byName = (a, b) => a.name.localeCompare(b.name, undefined, { numeric: true });
  const byDate = (a, b) => a.date - b.date;

  pages.sort((a, b) => {
    if (SORT_BY === 'date') return byDate(a, b) || byName(a, b);
    return byName(a, b) || byDate(a, b);   // same name? use upload time to break the tie
  });
  return pages;
}


// ---------------------------------------------------------------------
// OCR one image: Drive converts it into a temporary Google Doc
// (this is Google's own OCR), we read the text, then trash the temp doc.
// ---------------------------------------------------------------------
function ocrImage(file) {
  const tempDoc = Drive.Files.create(
    { name: 'temp_ocr', mimeType: MimeType.GOOGLE_DOCS },
    file.getBlob(),
    { ocrLanguage: LANGUAGE }
  );
  const text = DocumentApp.openById(tempDoc.id).getBody().getText();
  DriveApp.getFileById(tempDoc.id).setTrashed(true);
  return text;
}


// ---------------------------------------------------------------------
// One output Google Doc per book (created once, then reused).
// ---------------------------------------------------------------------
function getOrCreateOutputDoc(book, props) {
  const docKey = 'doc_' + book.folderId;
  const existingId = props.getProperty(docKey);
  if (existingId) return DocumentApp.openById(existingId);

  const doc = DocumentApp.create(book.name + ' - OCR');
  props.setProperty(docKey, doc.getId());
  return doc;
}


// ---------------------------------------------------------------------
// Start over from page 1 (does NOT delete the output docs already made).
// ---------------------------------------------------------------------
function resetProgress() {
  PropertiesService.getScriptProperties().deleteAllProperties();
  Logger.log('Progress reset.');
}
