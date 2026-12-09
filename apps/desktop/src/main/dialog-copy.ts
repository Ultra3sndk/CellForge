/**
 * What the native dialogs say.
 *
 * The menu was the first thing localised; the dialogs were the second half of the
 * same defect — an English interface with French dialog titles, filter names, and
 * buttons. Nothing here needs Electron: the strings are a data structure, and the
 * order of the confirmation's choices is a contract the tests can check, because
 * Electron answers with the *index* of the button that was pressed.
 */

import type { MenuLocale } from './menu-template.js';

/** Every string the native dialogs render. */
export interface DialogCopy {
  /** Fallback document name used in window titles and dialogs before a file is saved. */
  untitled: string;
  /** Title of the dialog that opens a workbook. */
  openWorkbookTitle: string;
  /** Filter naming the workbooks the open dialog offers. */
  workbookFilter: string;
  /** Filter offering everything. */
  allFilesFilter: string;
  /** Title of the dialog that saves a workbook. */
  saveWorkbookTitle: string;
  /** Filter naming the workbook the save dialog writes. */
  saveWorkbookAsFilter: string;
  /** Title of the dialog that imports a CSV. */
  importCsvTitle: string;
  /** Filter naming the CSV files the import dialog offers. */
  csvFilesFilter: string;
  /** Title of the dialog that exports a CSV. */
  exportCsvTitle: string;
  /** Filter naming the CSV file the export dialog writes. */
  csvFilter: string;
  /** Title of the dialog that exports a PDF. */
  exportPdfTitle: string;
  /** Filter naming the PDF document the export dialog writes. */
  pdfFilter: string;
  /** Title of the dialog that selects an image to insert. */
  pickImageTitle: string;
  /** Filter naming supported image files. */
  imageFilesFilter: string;
  /** Title of the dialog that selects a CSV or JSON data source. */
  pickDataFileTitle: string;
  /** Filter naming CSV and JSON data files. */
  dataFilesFilter: string;
  /** Title of the dialog that selects a source workbook for an external link. */
  pickSourceWorkbookTitle: string;
  /** Button accepting the save, when closing would lose the changes. */
  save: string;
  /** Button refusing it. */
  discard: string;
  /** Button going back to the document. */
  cancel: string;
  /** Question the confirmation asks, with the document's name in place. */
  discardMessage: (name: string) => string;
  /** What happens if the changes are not saved. */
  discardDetail: string;
  /** Message when no newer update is available. */
  updateUpToDateMessage: (version: string) => string;
  /** Detail when the application is already up to date. */
  updateUpToDateDetail: string;
  /** Message when checking for updates fails. */
  updateFailedMessage: string;
  /** Message when a newer version is available. */
  updateAvailableMessage: (latest: string) => string;
  /** Detail showing installed version and prompting for automatic install. */
  updateAvailableDetail: (current: string) => string;
  /** Button to download, verify, replace and relaunch on macOS. */
  updateInstallAndRelaunch: string;
  /** Button to open the DMG download URL in the browser. */
  updateDownloadDmg: string;
  /** Button to postpone an available update. */
  updateLater: string;
  /** Error message when automatic installation fails. */
  updateInstallFailedMessage: string;
  /** Generic close button label. */
  close: string;
}

const FRENCH: DialogCopy = {
  untitled: 'Sans titre',
  openWorkbookTitle: 'Ouvrir un classeur',
  workbookFilter: 'Classeurs Excel',
  allFilesFilter: 'Tous les fichiers',
  saveWorkbookTitle: 'Enregistrer le classeur',
  saveWorkbookAsFilter: 'Classeur Excel',
  importCsvTitle: 'Importer un fichier CSV',
  csvFilesFilter: 'Fichiers CSV',
  exportCsvTitle: 'Exporter en CSV',
  csvFilter: 'Fichier CSV',
  exportPdfTitle: 'Exporter en PDF',
  pdfFilter: 'Document PDF',
  pickImageTitle: 'Insérer une image',
  imageFilesFilter: 'Images (PNG, JPEG, GIF, BMP)',
  pickDataFileTitle: 'Choisir un fichier de données',
  dataFilesFilter: 'Fichiers de données (CSV, JSON)',
  pickSourceWorkbookTitle: 'Choisir le classeur source',
  save: 'Enregistrer',
  discard: 'Ne pas enregistrer',
  cancel: 'Annuler',
  discardMessage: (name) => `Enregistrer les modifications de « ${name} » ?`,
  discardDetail: 'Vos modifications seront perdues si vous ne les enregistrez pas.',
  updateUpToDateMessage: (version) => `CellForge ${version} est à jour.`,
  updateUpToDateDetail: 'Vous utilisez déjà la dernière version publiée.',
  updateFailedMessage: 'Impossible de vérifier les mises à jour.',
  updateAvailableMessage: (latest) => `CellForge ${latest} est disponible`,
  updateAvailableDetail: (current) =>
    `Version installée : ${current}. Voulez-vous installer la mise à jour automatiquement ?`,
  updateInstallAndRelaunch: 'Installer et relancer',
  updateDownloadDmg: 'Télécharger le DMG',
  updateLater: 'Plus tard',
  updateInstallFailedMessage: 'Installation automatique impossible',
  close: 'Fermer',
};

const ENGLISH: DialogCopy = {
  untitled: 'Untitled',
  openWorkbookTitle: 'Open a workbook',
  workbookFilter: 'Excel workbooks',
  allFilesFilter: 'All files',
  saveWorkbookTitle: 'Save the workbook',
  saveWorkbookAsFilter: 'Excel workbook',
  importCsvTitle: 'Import a CSV file',
  csvFilesFilter: 'CSV files',
  exportCsvTitle: 'Export as CSV',
  csvFilter: 'CSV file',
  exportPdfTitle: 'Export as PDF',
  pdfFilter: 'PDF document',
  pickImageTitle: 'Insert an image',
  imageFilesFilter: 'Image files (PNG, JPEG, GIF, BMP)',
  pickDataFileTitle: 'Choose a data file',
  dataFilesFilter: 'Data files (CSV, JSON)',
  pickSourceWorkbookTitle: 'Choose the source workbook',
  save: 'Save',
  discard: 'Do not save',
  cancel: 'Cancel',
  discardMessage: (name) => `Save the changes to “${name}”?`,
  discardDetail: 'Your changes will be lost if you do not save them.',
  updateUpToDateMessage: (version) => `CellForge ${version} is up to date.`,
  updateUpToDateDetail: 'You are already running the latest published version.',
  updateFailedMessage: 'Could not check for updates.',
  updateAvailableMessage: (latest) => `CellForge ${latest} is available`,
  updateAvailableDetail: (current) =>
    `Installed version: ${current}. Do you want to install the update automatically?`,
  updateInstallAndRelaunch: 'Install and relaunch',
  updateDownloadDmg: 'Download DMG',
  updateLater: 'Later',
  updateInstallFailedMessage: 'Automatic installation failed',
  close: 'Close',
};

const DICTIONARIES: Record<MenuLocale, DialogCopy> = { fr: FRENCH, en: ENGLISH };

/**
 * Returns the dialog copy for a locale.
 *
 * @param locale Locale to render the dialogs in.
 * @returns Its dictionary.
 */
export function dialogCopyFor(locale: MenuLocale): DialogCopy {
  return DICTIONARIES[locale];
}

/** What a user answered when asked about unsaved changes. */
export type DiscardChoice = 'save' | 'discard' | 'cancel';

/**
 * The confirmation's choices, in the order the dialog shows them.
 *
 * The order is the contract, not a detail: Electron answers with the index of the
 * button that was pressed, so the buttons and the reading of the answer are both
 * derived from this list rather than written out twice.
 */
export const DISCARD_CHOICES: readonly DiscardChoice[] = ['save', 'discard', 'cancel'];

/**
 * Builds the buttons of the unsaved-changes confirmation.
 *
 * @param locale Locale to render them in.
 * @returns Their labels, in the order the choices are declared.
 */
export function discardButtons(locale: MenuLocale): string[] {
  const copy = dialogCopyFor(locale);
  return DISCARD_CHOICES.map((choice) => copy[choice]);
}

/**
 * Reads what a pressed button means.
 *
 * An answer that is not a button — Electron says `-1` when the dialog was closed
 * — keeps the document rather than discarding it.
 *
 * @param response Index Electron reported.
 * @returns The choice it stands for.
 */
export function discardChoiceFrom(response: number): DiscardChoice {
  return DISCARD_CHOICES[response] ?? 'cancel';
}
