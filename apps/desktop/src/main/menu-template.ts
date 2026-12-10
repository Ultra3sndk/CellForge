/**
 * What the application menu offers.
 *
 * The template lives apart from the code that installs it, because nothing in it
 * needs Electron: it is a data structure, and it is where the shortcuts the
 * application documents are declared. Keeping it free of the `electron` import is
 * what lets `menu.test.ts` check that every shortcut `docs/SHORTCUTS.md` lists is
 * really declared — without a window and without a running application.
 *
 * The labels live in dictionaries, one per locale, so that the two menus differ
 * in nothing but their words: the commands and the accelerators are declared
 * once, and `menu.test.ts` walks both locales to say so.
 */

import type { MenuItemConstructorOptions } from 'electron';

import type { CommandMessage, RecentFile } from '../shared/ipc.cjs';

const isMac = process.platform === 'darwin';

/** Locales the application menu ships. */
export type MenuLocale = 'fr' | 'en';

/** Every string the menu renders. */
export interface MenuCopy {
  file: string;
  newWorkbook: string;
  open: string;
  openRecent: string;
  noRecentFile: string;
  save: string;
  saveAs: string;
  saveEncrypted: string;
  importCsv: string;
  exportCsv: string;
  pageSetupPdf: string;
  checkUpdates: string;
  closeWindow: string;
  quit: string;
  edit: string;
  undo: string;
  redo: string;
  cut: string;
  copy: string;
  paste: string;
  pasteSpecial: string;
  editRichText: string;
  find: string;
  replace: string;
  selectAll: string;
  insert: string;
  insertChart: string;
  insertSparkline: string;
  insertTable: string;
  insertPivot: string;
  insertSlicer: string;
  pivotPanel: string;
  insertComment: string;
  threadedComments: string;
  insertDrawing: string;
  insertHyperlink: string;
  data: string;
  sortFilter: string;
  conditionalFormat: string;
  dataValidation: string;
  removeDuplicates: string;
  textToColumns: string;
  flashFill: string;
  nameManager: string;
  manageQueries: string;
  manageExternalLinks: string;
  tools: string;
  goalSeek: string;
  solver: string;
  formulaAudit: string;
  automationScripts: string;
  protectSheet: string;
  view: string;
  toggleFormulas: string;
  freezePanes: string;
  freezeTopRow: string;
  freezeFirstCol: string;
  unfreezePanes: string;
  commandPalette: string;
  shortcuts: string;
  reload: string;
  developerTools: string;
  actualSize: string;
  zoomIn: string;
  zoomOut: string;
  fullScreen: string;
  window: string;
  minimize: string;
  zoom: string;
  bringAllToFront: string;
}

const FRENCH: MenuCopy = {
  file: 'Fichier',
  newWorkbook: 'Nouveau classeur',
  open: 'Ouvrir…',
  openRecent: 'Ouvrir un fichier récent',
  noRecentFile: 'Aucun fichier récent',
  save: 'Enregistrer',
  saveAs: 'Enregistrer sous…',
  saveEncrypted: 'Enregistrer avec mot de passe…',
  importCsv: 'Importer un CSV…',
  exportCsv: 'Exporter en CSV…',
  pageSetupPdf: 'Mise en page et PDF…',
  checkUpdates: 'Vérifier les mises à jour…',
  closeWindow: 'Fermer la fenêtre',
  quit: 'Quitter',
  edit: 'Édition',
  undo: 'Annuler',
  redo: 'Rétablir',
  cut: 'Couper',
  copy: 'Copier',
  paste: 'Coller',
  pasteSpecial: 'Collage spécial…',
  editRichText: 'Texte riche de la cellule…',
  find: 'Rechercher…',
  replace: 'Rechercher et remplacer…',
  selectAll: 'Tout sélectionner',
  insert: 'Insertion',
  insertChart: 'Graphique…',
  insertSparkline: 'Graphique sparkline…',
  insertTable: 'Tableau structuré…',
  insertPivot: 'Tableau croisé dynamique…',
  insertSlicer: 'Segment de TCD…',
  pivotPanel: 'Volet Tableau croisé…',
  insertComment: 'Note de cellule…',
  threadedComments: 'Commentaires en fil…',
  insertDrawing: 'Forme ou image…',
  insertHyperlink: 'Lien hypertexte…',
  data: 'Données',
  sortFilter: 'Trier et filtrer…',
  conditionalFormat: 'Mise en forme conditionnelle…',
  dataValidation: 'Validation des données…',
  removeDuplicates: 'Supprimer les doublons…',
  textToColumns: 'Convertir (texte en colonnes)…',
  flashFill: 'Remplissage instantané',
  nameManager: 'Gestionnaire de noms…',
  manageQueries: 'Requêtes d’import…',
  manageExternalLinks: 'Liaisons externes…',
  tools: 'Outils',
  goalSeek: 'Valeur cible…',
  solver: 'Solveur…',
  formulaAudit: 'Audit de formules…',
  automationScripts: 'Scripts d’automatisation…',
  protectSheet: 'Protéger la feuille…',
  view: 'Affichage',
  toggleFormulas: 'Afficher les formules',
  freezePanes: 'Figer les volets (cellule active)',
  freezeTopRow: 'Figer la ligne supérieure',
  freezeFirstCol: 'Figer la première colonne',
  unfreezePanes: 'Libérer les volets',
  commandPalette: 'Palette de commandes…',
  shortcuts: 'Raccourcis clavier…',
  reload: 'Recharger',
  developerTools: 'Outils de développement',
  actualSize: 'Taille réelle',
  zoomIn: 'Agrandir',
  zoomOut: 'Réduire',
  fullScreen: 'Plein écran',
  window: 'Fenêtre',
  minimize: 'Réduire',
  zoom: 'Agrandir la fenêtre',
  bringAllToFront: 'Tout ramener au premier plan',
};

const ENGLISH: MenuCopy = {
  file: 'File',
  newWorkbook: 'New workbook',
  open: 'Open…',
  openRecent: 'Open a recent file',
  noRecentFile: 'No recent file',
  save: 'Save',
  saveAs: 'Save as…',
  saveEncrypted: 'Save with password…',
  importCsv: 'Import a CSV…',
  exportCsv: 'Export as CSV…',
  pageSetupPdf: 'Page setup & PDF…',
  checkUpdates: 'Check for updates…',
  closeWindow: 'Close window',
  quit: 'Quit',
  edit: 'Edit',
  undo: 'Undo',
  redo: 'Redo',
  cut: 'Cut',
  copy: 'Copy',
  paste: 'Paste',
  pasteSpecial: 'Paste special…',
  editRichText: 'Cell rich text…',
  find: 'Find…',
  replace: 'Find and replace…',
  selectAll: 'Select all',
  insert: 'Insert',
  insertChart: 'Chart…',
  insertSparkline: 'Sparkline…',
  insertTable: 'Structured table…',
  insertPivot: 'Pivot table…',
  insertSlicer: 'Pivot slicer…',
  pivotPanel: 'Pivot table panel',
  insertComment: 'Cell note…',
  threadedComments: 'Threaded comments…',
  insertDrawing: 'Shape or image…',
  insertHyperlink: 'Hyperlink…',
  data: 'Data',
  sortFilter: 'Sort and filter…',
  conditionalFormat: 'Conditional formatting…',
  dataValidation: 'Data validation…',
  removeDuplicates: 'Remove duplicates…',
  textToColumns: 'Text to columns…',
  flashFill: 'Flash Fill',
  nameManager: 'Name manager…',
  manageQueries: 'Import queries…',
  manageExternalLinks: 'External links…',
  tools: 'Tools',
  goalSeek: 'Goal Seek…',
  solver: 'Solver…',
  formulaAudit: 'Formula audit…',
  automationScripts: 'Automation scripts…',
  protectSheet: 'Protect sheet…',
  view: 'View',
  toggleFormulas: 'Show formulas',
  freezePanes: 'Freeze panes (active cell)',
  freezeTopRow: 'Freeze top row',
  freezeFirstCol: 'Freeze first column',
  unfreezePanes: 'Unfreeze panes',
  commandPalette: 'Command palette…',
  shortcuts: 'Keyboard shortcuts…',
  reload: 'Reload',
  developerTools: 'Developer tools',
  actualSize: 'Actual size',
  zoomIn: 'Zoom in',
  zoomOut: 'Zoom out',
  fullScreen: 'Full screen',
  window: 'Window',
  minimize: 'Minimize',
  zoom: 'Zoom',
  bringAllToFront: 'Bring all to front',
};

const DICTIONARIES: Record<MenuLocale, MenuCopy> = { fr: FRENCH, en: ENGLISH };

/**
 * Returns the menu copy for a locale.
 *
 * @param locale Locale to render the menu in.
 * @returns Its dictionary.
 */
export function menuCopyFor(locale: MenuLocale): MenuCopy {
  return DICTIONARIES[locale];
}

/**
 * Reads the locale a system tag asks for.
 *
 * Electron states the locale as a tag — `fr-FR`, `en-US` — and the two locales
 * this application ships are recognized by their language alone. Anything else
 * gets French, the application's first locale, which is the same default the
 * interface uses.
 *
 * @param tag Locale tag, as the system states it.
 * @returns The locale to render the menu in.
 */
export function menuLocaleFromTag(tag: string): MenuLocale {
  return tag.toLowerCase().startsWith('en') ? 'en' : 'fr';
}

/**
 * Delivers a command, and the argument it carries, to the window's user interface.
 *
 * @param message Command to deliver.
 */
export type SendCommand = (message: CommandMessage) => void;

/**
 * Builds the recent-files submenu.
 *
 * @param recentFiles Entries to offer, most recent first.
 * @param send Delivers the command to the user interface.
 * @returns The submenu, holding a disabled line when the list is empty.
 */
function recentSubmenu(
  recentFiles: readonly RecentFile[],
  send: SendCommand,
  copy: MenuCopy,
): MenuItemConstructorOptions[] {
  if (recentFiles.length === 0) {
    return [{ label: copy.noRecentFile, enabled: false }];
  }
  return recentFiles.map((file) => ({
    label: file.name,
    // The full path is the tooltip: two workbooks can share a base name, and the
    // menu is the only place the user can tell them apart before opening one.
    toolTip: file.path,
    click: () => send({ command: 'open-recent', path: file.path }),
  }));
}

/**
 * Builds the application menu.
 *
 * @param send Delivers the command to the user interface.
 * @param recentFiles Recently opened workbooks, most recent first.
 * @returns The menu, as Electron describes one.
 */
export function applicationMenu(
  send: SendCommand,
  recentFiles: readonly RecentFile[] = [],
  locale: MenuLocale = 'fr',
): MenuItemConstructorOptions[] {
  const copy = menuCopyFor(locale);
  return [
    ...(isMac ? [{ role: 'appMenu' as const }] : []),
    {
      label: copy.file,
      submenu: [
        { label: copy.newWorkbook, accelerator: 'CmdOrCtrl+N', click: () => send({ command: 'new' }) },
        { label: copy.open, accelerator: 'CmdOrCtrl+O', click: () => send({ command: 'open' }) },
        {
          label: copy.openRecent,
          submenu: recentSubmenu(recentFiles, send, copy),
        },
        { type: 'separator' },
        { label: copy.save, accelerator: 'CmdOrCtrl+S', click: () => send({ command: 'save' }) },
        { label: copy.saveAs, accelerator: 'CmdOrCtrl+Shift+S', click: () => send({ command: 'save-as' }) },
        { label: copy.saveEncrypted, click: () => send({ command: 'save-encrypted' }) },
        { type: 'separator' },
        { label: copy.importCsv, click: () => send({ command: 'import-csv' }) },
        { label: copy.exportCsv, click: () => send({ command: 'export-csv' }) },
        { type: 'separator' },
        { label: copy.pageSetupPdf, accelerator: 'CmdOrCtrl+P', click: () => send({ command: 'page-setup-pdf' }) },
        { type: 'separator' },
        { label: copy.checkUpdates, accelerator: 'CmdOrCtrl+U', click: () => send({ command: 'check-updates' }) },
        { type: 'separator' },
        isMac ? { role: 'close', label: copy.closeWindow } : { role: 'quit', label: copy.quit },
      ],
    },
    {
      label: copy.edit,
      submenu: [
        { label: copy.undo, accelerator: 'CmdOrCtrl+Z', click: () => send({ command: 'undo' }) },
        { label: copy.redo, accelerator: isMac ? 'Cmd+Shift+Z' : 'Ctrl+Y', click: () => send({ command: 'redo' }) },
        { type: 'separator' },
        { role: 'cut', label: copy.cut },
        { role: 'copy', label: copy.copy },
        { role: 'paste', label: copy.paste },
        { label: copy.pasteSpecial, accelerator: 'CmdOrCtrl+Shift+V', click: () => send({ command: 'paste-special' }) },
        { label: copy.editRichText, click: () => send({ command: 'edit-rich-text' }) },
        { type: 'separator' },
        { label: copy.find, accelerator: 'CmdOrCtrl+F', click: () => send({ command: 'find' }) },
        { label: copy.replace, accelerator: 'CmdOrCtrl+H', click: () => send({ command: 'replace' }) },
        { role: 'selectAll', label: copy.selectAll },
      ],
    },
    {
      label: copy.insert,
      submenu: [
        { label: copy.insertChart, accelerator: 'CmdOrCtrl+Shift+G', click: () => send({ command: 'insert-chart' }) },
        { label: copy.insertSparkline, click: () => send({ command: 'insert-sparkline' }) },
        { label: copy.insertTable, accelerator: 'CmdOrCtrl+T', click: () => send({ command: 'insert-table' }) },
        { label: copy.insertPivot, accelerator: 'CmdOrCtrl+Shift+D', click: () => send({ command: 'insert-pivot' }) },
        { label: copy.insertSlicer, click: () => send({ command: 'insert-slicer' }) },
        { type: 'separator' },
        { label: copy.insertComment, accelerator: 'CmdOrCtrl+Shift+M', click: () => send({ command: 'insert-comment' }) },
        { label: copy.threadedComments, click: () => send({ command: 'threaded-comments' }) },
        { label: copy.insertDrawing, click: () => send({ command: 'insert-drawing' }) },
        { label: copy.insertHyperlink, accelerator: 'CmdOrCtrl+K', click: () => send({ command: 'insert-hyperlink' }) },
      ],
    },
    {
      label: copy.data,
      submenu: [
        { label: copy.sortFilter, accelerator: 'CmdOrCtrl+Shift+F', click: () => send({ command: 'sort-filter' }) },
        { label: copy.conditionalFormat, click: () => send({ command: 'conditional-format' }) },
        { label: copy.dataValidation, click: () => send({ command: 'data-validation' }) },
        { type: 'separator' },
        { label: copy.removeDuplicates, click: () => send({ command: 'remove-duplicates' }) },
        { label: copy.textToColumns, click: () => send({ command: 'text-to-columns' }) },
        { label: copy.flashFill, accelerator: 'CmdOrCtrl+E', click: () => send({ command: 'flash-fill' }) },
        { label: copy.nameManager, accelerator: 'CmdOrCtrl+F3', click: () => send({ command: 'name-manager' }) },
        { type: 'separator' },
        { label: copy.manageQueries, click: () => send({ command: 'manage-queries' }) },
        { label: copy.manageExternalLinks, click: () => send({ command: 'manage-external-links' }) },
      ],
    },
    {
      label: copy.tools,
      submenu: [
        { label: copy.goalSeek, accelerator: 'CmdOrCtrl+Shift+K', click: () => send({ command: 'goal-seek' }) },
        { label: copy.solver, accelerator: 'CmdOrCtrl+Shift+L', click: () => send({ command: 'solver' }) },
        { type: 'separator' },
        { label: copy.formulaAudit, accelerator: 'CmdOrCtrl+Shift+A', click: () => send({ command: 'formula-audit' }) },
        { label: copy.automationScripts, click: () => send({ command: 'automation-scripts' }) },
        { type: 'separator' },
        { label: copy.protectSheet, click: () => send({ command: 'protect-sheet' }) },
      ],
    },
    {
      label: copy.view,
      submenu: [
        {
          label: copy.commandPalette,
          accelerator: 'CmdOrCtrl+Shift+P',
          click: () => send({ command: 'command-palette' }),
        },
        {
          label: copy.shortcuts,
          accelerator: 'CmdOrCtrl+/',
          click: () => send({ command: 'shortcuts' }),
        },
        { type: 'separator' },
        { label: copy.freezePanes, click: () => send({ command: 'freeze-panes' }) },
        { label: copy.freezeTopRow, click: () => send({ command: 'freeze-top-row' }) },
        { label: copy.freezeFirstCol, click: () => send({ command: 'freeze-first-col' }) },
        { label: copy.unfreezePanes, click: () => send({ command: 'unfreeze-panes' }) },
        { label: copy.pivotPanel, click: () => send({ command: 'pivot-panel' }) },
        { label: copy.toggleFormulas, accelerator: 'CmdOrCtrl+`', click: () => send({ command: 'toggle-formulas' }) },
        { type: 'separator' },
        { role: 'reload', label: copy.reload },
        { role: 'toggleDevTools', label: copy.developerTools },
        { type: 'separator' },
        { role: 'resetZoom', label: copy.actualSize },
        { role: 'zoomIn', label: copy.zoomIn },
        { role: 'zoomOut', label: copy.zoomOut },
        { type: 'separator' },
        { role: 'togglefullscreen', label: copy.fullScreen },
      ],
    },
    {
      label: copy.window,
      submenu: [
        { role: 'minimize', label: copy.minimize },
        { role: 'zoom', label: copy.zoom },
        { type: 'separator' },
        { role: 'front', label: copy.bringAllToFront },
      ],
    },
  ];
}
