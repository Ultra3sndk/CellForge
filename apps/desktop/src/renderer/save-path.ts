/**
 * Where a save writes, and under what name.
 *
 * Two decisions that look like details and are not. A workbook that carries
 * macros is written by a version that cannot write them back, so pressing Save
 * on one used to overwrite it in place: the macros were gone for good, and the
 * notice saying so arrived *after* the file had been replaced. And the name
 * offered by Save As used to be built by appending `.xlsx` whatever the document
 * was called, which turned `budget.xlsm` into `budget.xlsm.xlsx`.
 *
 * Both are pure functions, kept here rather than inline in the interface so that
 * what they decide can be read and tested without a window.
 */

/** Extensions that mean the workbook holds something this writer cannot keep. */
const MACRO_ENABLED = /\.(xlsm|xlsb|xltm|xlam)$/i;

/** Extensions a spreadsheet document can carry. */
const WORKBOOK_EXTENSIONS = /\.(xlsx|xlsm|xlsb|xltx|xltm|xlam)$/i;

/**
 * Reports whether a file is one whose macros this writer cannot keep.
 *
 * @param path Path of the document, when it has one.
 * @returns True when saving in place would drop macros.
 */
export function holdsMacros(path: string | undefined): boolean {
  return path !== undefined && MACRO_ENABLED.test(path);
}

/**
 * Reports whether a save may write over the file it was opened from.
 *
 * A macro-enabled workbook is never written in place: this writer produces a
 * plain `.xlsx`, and the only way not to destroy the macros is to leave the file
 * alone and offer a copy. An explicit Save As never writes in place either — that
 * is what the command means.
 *
 * @param path Path of the document, when it has one.
 * @param saveAs Whether the user asked for Save As.
 * @returns True when the save may reuse the document's own path.
 */
export function overwritesInPlace(path: string | undefined, saveAs: boolean): boolean {
  return !saveAs && path !== undefined && !holdsMacros(path);
}

/**
 * Builds the name a save dialog should offer for a document.
 *
 * @param documentName Name of the document, extension included.
 * @returns That name with a spreadsheet extension this writer produces.
 */
export function suggestedWorkbookName(documentName: string): string {
  return WORKBOOK_EXTENSIONS.test(documentName)
    ? documentName.replace(WORKBOOK_EXTENSIONS, '.xlsx')
    : `${documentName}.xlsx`;
}

/**
 * Builds the CSV file name offered when exporting the active sheet.
 *
 * @param documentName Name of the document, extension included.
 * @returns That name with any workbook extension replaced by `.csv`.
 */
export function suggestedCsvName(documentName: string): string {
  return `${documentName.replace(WORKBOOK_EXTENSIONS, '')}.csv`;
}

/**
 * Builds the PDF file name offered when exporting the active sheet.
 *
 * @param documentName Name of the document, extension included.
 * @returns That name with any workbook extension replaced by `.pdf`.
 */
export function suggestedPdfName(documentName: string): string {
  return `${documentName.replace(WORKBOOK_EXTENSIONS, '')}.pdf`;
}
