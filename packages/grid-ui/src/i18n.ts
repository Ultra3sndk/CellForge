/**
 * User-visible copy of the grid shell, in the two locales the application ships.
 *
 * Copy lives here rather than beside the components so that adding a locale is a
 * data change, and so a missing translation is a type error rather than an
 * English string leaking into a French interface.
 */

/** Locales the application ships. */
export type GridLocale = 'fr' | 'en';

/** Every string the grid shell renders. */
export interface GridCopy {
  untitled: string;
  open: string;
  save: string;
  saveAs: string;
  newWorkbook: string;
  formulaBarPlaceholder: string;
  cellReference: string;
  sheetLabel: string;
  statusSum: string;
  statusAverage: string;
  statusCount: string;
  statusSelection: string;
  statusEmpty: string;
  loading: string;
  defaultSheetName: string;
  openFailed: string;
  saveFailed: string;
  unsupportedFile: string;
  ready: string;
  /** Header chrome. */
  unsavedChanges: string;
  dismiss: string;
  compatibility: string;
  /** CSV import and export. */
  importCsv: string;
  exportCsv: string;
  csvImportTitle: string;
  csvExportTitle: string;
  csvImported: string;
  csvExported: string;
  csvImportFailed: string;
  csvExportFailed: string;
  csvEmptySheet: string;
  csvUnresolved: string;
  /** Crash recovery. */
  recoveryRestored: string;
  /** Search. */
  search: string;
  searchPlaceholder: string;
  searchNext: string;
  searchClose: string;
  searchNoResult: string;
  searchWrapped: string;
  /** Charts. */
  chartInsert: string;
  chartEdit: string;
  chartType: string;
  chartTitle: string;
  chartDataRange: string;
  chartShowLegend: string;
  chartLegendPosition: string;
  chartLegendRight: string;
  chartLegendLeft: string;
  chartLegendTop: string;
  chartLegendBottom: string;
  chartCancel: string;
  chartApply: string;
  chartResize: string;
  chartEditHint: string;
  chartUnsupported: string;
  chartTypeCol: string;
  chartTypeBar: string;
  chartTypeLine: string;
  chartTypePie: string;
  chartTypeDoughnut: string;
  chartTypeArea: string;
  chartTypeScatter: string;
  chartTypeRadar: string;
  chartTypeBubble: string;
  chartTypeSurface: string;
  chart3D: string;
  chartRadarFilled: string;
  chartNeedSelection: string;
}

const FRENCH: GridCopy = {
  untitled: 'Sans titre',
  open: 'Ouvrir',
  save: 'Enregistrer',
  saveAs: 'Enregistrer sous',
  newWorkbook: 'Nouveau',
  formulaBarPlaceholder: 'Saisissez une valeur ou une formule',
  cellReference: 'Référence',
  sheetLabel: 'Feuille',
  statusSum: 'Somme',
  statusAverage: 'Moyenne',
  statusCount: 'Nombre',
  statusSelection: 'Sélection',
  statusEmpty: 'Prêt',
  loading: 'Chargement…',
  defaultSheetName: 'Feuille1',
  openFailed: "Ce fichier n'a pas pu être ouvert",
  saveFailed: "Ce fichier n'a pas pu être enregistré",
  unsupportedFile: 'Format non pris en charge',
  ready: 'Prêt',
  unsavedChanges: 'Modifications non enregistrées',
  dismiss: 'Masquer',
  compatibility: 'Compatibilité',
  importCsv: 'Importer un CSV',
  exportCsv: 'Exporter en CSV',
  csvImportTitle: 'Importer un fichier CSV',
  csvExportTitle: 'Exporter en CSV',
  csvImported: 'Importé depuis',
  csvExported: 'Exporté vers',
  csvImportFailed: "Ce fichier CSV n'a pas pu être importé",
  csvExportFailed: "Ce fichier CSV n'a pas pu être exporté",
  csvEmptySheet: 'Cette feuille est vide : il n’y a rien à exporter.',
  csvUnresolved: 'Formules sans résultat calculé, exportées vides',
  recoveryRestored:
    'Copie de secours restaurée après un arrêt brutal — enregistrez-la pour la conserver',
  search: 'Rechercher',
  searchPlaceholder: 'Rechercher dans le classeur',
  searchNext: 'Suivant',
  searchClose: 'Fermer la recherche',
  searchNoResult: 'Aucun résultat',
  searchWrapped: 'retour au début',
  chartInsert: 'Insérer un graphique',
  chartEdit: 'Modifier le graphique',
  chartType: 'Type',
  chartTitle: 'Titre',
  chartDataRange: 'Plage de données',
  chartShowLegend: 'Afficher la légende',
  chartLegendPosition: 'Position de la légende',
  chartLegendRight: 'Droite',
  chartLegendLeft: 'Gauche',
  chartLegendTop: 'Haut',
  chartLegendBottom: 'Bas',
  chartCancel: 'Annuler',
  chartApply: 'Appliquer',
  chartResize: 'Redimensionner le graphique',
  chartEditHint: 'Double-cliquer pour modifier',
  chartUnsupported: 'Ce type de graphique est conservé tel quel et ne peut pas être modifié.',
  chartTypeCol: 'Histogramme (colonnes)',
  chartTypeBar: 'Barres',
  chartTypeLine: 'Lignes',
  chartTypePie: 'Secteurs',
  chartTypeDoughnut: 'Anneau',
  chartTypeArea: 'Aires',
  chartTypeScatter: 'Nuage de points',
  chartTypeRadar: 'Radar',
  chartTypeBubble: 'Bulles',
  chartTypeSurface: 'Surface',
  chart3D: 'Rendu 3D',
  chartRadarFilled: 'Radar rempli',
  chartNeedSelection: 'Sélectionnez une plage de données avant d’insérer un graphique.',
};

const ENGLISH: GridCopy = {
  untitled: 'Untitled',
  open: 'Open',
  save: 'Save',
  saveAs: 'Save as',
  newWorkbook: 'New',
  formulaBarPlaceholder: 'Type a value or a formula',
  cellReference: 'Reference',
  sheetLabel: 'Sheet',
  statusSum: 'Sum',
  statusAverage: 'Average',
  statusCount: 'Count',
  statusSelection: 'Selection',
  statusEmpty: 'Ready',
  loading: 'Loading…',
  defaultSheetName: 'Sheet1',
  openFailed: 'That file could not be opened',
  saveFailed: 'That file could not be saved',
  unsupportedFile: 'Unsupported format',
  ready: 'Ready',
  unsavedChanges: 'Unsaved changes',
  dismiss: 'Dismiss',
  compatibility: 'Compatibility',
  importCsv: 'Import a CSV',
  exportCsv: 'Export as CSV',
  csvImportTitle: 'Import a CSV file',
  csvExportTitle: 'Export as CSV',
  csvImported: 'Imported from',
  csvExported: 'Exported to',
  csvImportFailed: 'That CSV file could not be imported',
  csvExportFailed: 'That CSV file could not be exported',
  csvEmptySheet: 'This sheet is empty: there is nothing to export.',
  csvUnresolved: 'Formulas with no computed result, exported empty',
  recoveryRestored: 'Recovery copy restored after an unexpected stop — save it to keep it',
  search: 'Find',
  searchPlaceholder: 'Find in the workbook',
  searchNext: 'Next',
  searchClose: 'Close the search field',
  searchNoResult: 'No result',
  searchWrapped: 'restarted from the top',
  chartInsert: 'Insert chart',
  chartEdit: 'Edit chart',
  chartType: 'Type',
  chartTitle: 'Title',
  chartDataRange: 'Data range',
  chartShowLegend: 'Show legend',
  chartLegendPosition: 'Legend position',
  chartLegendRight: 'Right',
  chartLegendLeft: 'Left',
  chartLegendTop: 'Top',
  chartLegendBottom: 'Bottom',
  chartCancel: 'Cancel',
  chartApply: 'Apply',
  chartResize: 'Resize chart',
  chartEditHint: 'Double-click to edit',
  chartUnsupported: 'This chart type is kept as-is and cannot be edited.',
  chartTypeCol: 'Column (histogram)',
  chartTypeBar: 'Bar',
  chartTypeLine: 'Line',
  chartTypePie: 'Pie',
  chartTypeDoughnut: 'Doughnut',
  chartTypeArea: 'Area',
  chartTypeScatter: 'Scatter',
  chartTypeRadar: 'Radar',
  chartTypeBubble: 'Bubble',
  chartTypeSurface: 'Surface',
  chart3D: '3D rendering',
  chartRadarFilled: 'Filled radar',
  chartNeedSelection: 'Select a data range before inserting a chart.',
};

const DICTIONARIES: Record<GridLocale, GridCopy> = { fr: FRENCH, en: ENGLISH };

/**
 * Returns the copy for a locale.
 *
 * @param locale Locale to render.
 * @returns The matching dictionary.
 */
export function copyFor(locale: GridLocale): GridCopy {
  return DICTIONARIES[locale];
}

/**
 * Picks the locale matching the operating system, defaulting to French.
 *
 * @param languages Languages reported by the host, most preferred first.
 * @returns The locale to use.
 */
export function localeFromLanguages(languages: readonly string[]): GridLocale {
  for (const language of languages) {
    if (language.toLowerCase().startsWith('en')) return 'en';
    if (language.toLowerCase().startsWith('fr')) return 'fr';
  }
  return 'fr';
}
