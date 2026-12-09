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
  importCsv: string;
  exportCsv: string;
  pageSetupPdf: string;
  closeWindow: string;
  quit: string;
  edit: string;
  undo: string;
  redo: string;
  cut: string;
  copy: string;
  paste: string;
  find: string;
  selectAll: string;
  insert: string;
  insertChart: string;
  insertTable: string;
  insertPivot: string;
  insertComment: string;
  insertDrawing: string;
  data: string;
  manageQueries: string;
  manageExternalLinks: string;
  tools: string;
  goalSeek: string;
  solver: string;
  view: string;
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
  importCsv: 'Importer un CSV…',
  exportCsv: 'Exporter en CSV…',
  pageSetupPdf: 'Mise en page et PDF…',
  closeWindow: 'Fermer la fenêtre',
  quit: 'Quitter',
  edit: 'Édition',
  undo: 'Annuler',
  redo: 'Rétablir',
  cut: 'Couper',
  copy: 'Copier',
  paste: 'Coller',
  find: 'Rechercher…',
  selectAll: 'Tout sélectionner',
  insert: 'Insertion',
  insertChart: 'Graphique…',
  insertTable: 'Tableau structuré…',
  insertPivot: 'Tableau croisé dynamique…',
  insertComment: 'Note de cellule…',
  insertDrawing: 'Forme ou image…',
  data: 'Données',
  manageQueries: 'Requêtes d’import…',
  manageExternalLinks: 'Liaisons externes…',
  tools: 'Outils',
  goalSeek: 'Valeur cible…',
  solver: 'Solveur…',
  view: 'Affichage',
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
  importCsv: 'Import a CSV…',
  exportCsv: 'Export as CSV…',
  pageSetupPdf: 'Page setup & PDF…',
  closeWindow: 'Close window',
  quit: 'Quit',
  edit: 'Edit',
  undo: 'Undo',
  redo: 'Redo',
  cut: 'Cut',
  copy: 'Copy',
  paste: 'Paste',
  find: 'Find…',
  selectAll: 'Select all',
  insert: 'Insert',
  insertChart: 'Chart…',
  insertTable: 'Structured table…',
  insertPivot: 'Pivot table…',
  insertComment: 'Cell note…',
  insertDrawing: 'Shape or image…',
  data: 'Data',
  manageQueries: 'Import queries…',
  manageExternalLinks: 'External links…',
  tools: 'Tools',
  goalSeek: 'Goal Seek…',
  solver: 'Solver…',
  view: 'View',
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
        { type: 'separator' },
        { label: copy.importCsv, click: () => send({ command: 'import-csv' }) },
        { label: copy.exportCsv, click: () => send({ command: 'export-csv' }) },
        { type: 'separator' },
        { label: copy.pageSetupPdf, accelerator: 'CmdOrCtrl+P', click: () => send({ command: 'page-setup-pdf' }) },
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
        { type: 'separator' },
        { label: copy.find, accelerator: 'CmdOrCtrl+F', click: () => send({ command: 'find' }) },
        { role: 'selectAll', label: copy.selectAll },
      ],
    },
    {
      label: copy.insert,
      submenu: [
        { label: copy.insertChart, accelerator: 'CmdOrCtrl+Shift+G', click: () => send({ command: 'insert-chart' }) },
        { label: copy.insertTable, accelerator: 'CmdOrCtrl+T', click: () => send({ command: 'insert-table' }) },
        { label: copy.insertPivot, accelerator: 'CmdOrCtrl+Shift+D', click: () => send({ command: 'insert-pivot' }) },
        { type: 'separator' },
        { label: copy.insertComment, accelerator: 'CmdOrCtrl+Shift+M', click: () => send({ command: 'insert-comment' }) },
        { label: copy.insertDrawing, click: () => send({ command: 'insert-drawing' }) },
      ],
    },
    {
      label: copy.data,
      submenu: [
        { label: copy.manageQueries, click: () => send({ command: 'manage-queries' }) },
        { label: copy.manageExternalLinks, click: () => send({ command: 'manage-external-links' }) },
      ],
    },
    {
      label: copy.tools,
      submenu: [
        { label: copy.goalSeek, accelerator: 'CmdOrCtrl+Shift+K', click: () => send({ command: 'goal-seek' }) },
        { label: copy.solver, accelerator: 'CmdOrCtrl+Shift+L', click: () => send({ command: 'solver' }) },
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
