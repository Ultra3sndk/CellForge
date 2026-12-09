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
  statusSum: string;
  statusAverage: string;
  statusCount: string;
  statusEmpty: string;
  defaultSheetName: string;
  openFailed: string;
  saveFailed: string;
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
  searchMatchCase: string;
  searchEntireCell: string;
  /** Charts. */
  chartInsert: string;
  chartEdit: string;
  chartDelete: string;
  chartType: string;
  chartTitle: string;
  chartDataRange: string;
  chartShowLegend: string;
  chartLegendPosition: string;
  chartLegendRight: string;
  chartLegendTopRight: string;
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
  chartGrouping: string;
  chartGroupingClustered: string;
  chartGroupingStacked: string;
  chartGroupingPercentStacked: string;
  chartShowDataLabels: string;
  chartTrendline: string;
  /** Shared dialog actions. */
  dialogClose: string;
  dialogAdd: string;
  dialogRemove: string;
  dialogRefresh: string;
  dialogRefreshAll: string;
  dialogRun: string;
  dialogRunning: string;
  dialogEmptyList: string;
  /** Page setup & PDF export. */
  pageSetupPdfButton: string;
  pageSetupTitle: string;
  pageOrientation: string;
  pagePortrait: string;
  pageLandscape: string;
  pagePaperSize: string;
  pageScalingMode: string;
  pageScalePercent: string;
  pageFitToPage: string;
  pageFitWidth: string;
  pageFitHeight: string;
  pageMargins: string;
  pageMarginNormal: string;
  pageMarginNarrow: string;
  pageMarginWide: string;
  pagePrintGridlines: string;
  pagePrintHeadings: string;
  pageHeader: string;
  pageFooter: string;
  pagePreviewCount: string;
  pageSaveSetup: string;
  pageExportPdf: string;
  /** Goal Seek & Solver. */
  goalSeekTitle: string;
  goalSeekTargetCell: string;
  goalSeekTargetValue: string;
  goalSeekChangingCell: string;
  goalSeekMin: string;
  goalSeekMax: string;
  goalSeekConverged: string;
  goalSeekNotConverged: string;
  solverTitle: string;
  solverObjectiveCell: string;
  solverGoal: string;
  solverGoalMax: string;
  solverGoalMin: string;
  solverGoalValue: string;
  solverVariables: string;
  solverMethod: string;
  solverMethodAuto: string;
  solverMethodSimplex: string;
  solverMethodNonlinear: string;
  solverNonNegative: string;
  solverConstraints: string;
  solverAddConstraint: string;
  solverConstraintCell: string;
  solverConstraintOp: string;
  solverConstraintRhs: string;
  solverStatusLabel: string;
  solverObjectiveResult: string;
  /** Structured tables. */
  tableDialogTitle: string;
  tableName: string;
  tableRange: string;
  tableStyle: string;
  tableHeaderRow: string;
  tableTotalsRow: string;
  tableRowStripes: string;
  tableCreate: string;
  tableToggleTotals: string;
  tableExisting: string;
  /** Cell comments / notes. */
  commentDialogTitle: string;
  commentCell: string;
  commentAuthor: string;
  commentText: string;
  commentVisible: string;
  commentSave: string;
  commentExisting: string;
  /** Drawings: shapes & images. */
  drawingDialogTitle: string;
  drawingTabShape: string;
  drawingTabImage: string;
  drawingAnchorCell: string;
  drawingPreset: string;
  drawingFillColor: string;
  drawingText: string;
  drawingChooseImage: string;
  drawingSelectedImage: string;
  drawingInsert: string;
  drawingExisting: string;
  /** Pivot tables. */
  pivotDialogTitle: string;
  pivotSourceRange: string;
  pivotDestination: string;
  pivotRowField: string;
  pivotColField: string;
  pivotValueField: string;
  pivotAggregation: string;
  pivotNoneOption: string;
  pivotCreate: string;
  pivotExisting: string;
  /** Queries. */
  queriesDialogTitle: string;
  queryName: string;
  querySourceKind: string;
  querySourceFile: string;
  querySourceWeb: string;
  querySourceLocation: string;
  queryChooseFile: string;
  queryFormat: string;
  queryTargetSheet: string;
  queryFilterColumn: string;
  queryFilterValue: string;
  queryRowLimit: string;
  queryCreate: string;
  queryExisting: string;
  /** External links. */
  externalLinksTitle: string;
  externalLinkTarget: string;
  externalLinkCached: string;
  externalLinkPickSource: string;
  /** Command palette, shortcuts, and theme chrome. */
  paletteButton: string;
  paletteTitle: string;
  palettePlaceholder: string;
  paletteEmpty: string;
  shortcutsButton: string;
  shortcutsTitle: string;
  themeSystem: string;
  themeLight: string;
  themeDark: string;
  themeSwitchAction: string;
  keyEsc: string;
  categoryFile: string;
  categoryEdit: string;
  categoryInsert: string;
  categoryData: string;
  categoryAnalysis: string;
  categoryView: string;
  actionUndo: string;
  actionRedo: string;
  shortcutClipboard: string;
  shortcutSelectAll: string;
  shortcutZoom: string;
}

const FRENCH: GridCopy = {
  untitled: 'Sans titre',
  open: 'Ouvrir',
  save: 'Enregistrer',
  saveAs: 'Enregistrer sous',
  newWorkbook: 'Nouveau',
  formulaBarPlaceholder: 'Saisissez une valeur ou une formule',
  cellReference: 'Référence',
  statusSum: 'Somme',
  statusAverage: 'Moyenne',
  statusCount: 'Nombre',
  statusEmpty: 'Prêt',
  defaultSheetName: 'Feuille1',
  openFailed: "Ce fichier n'a pas pu être ouvert",
  saveFailed: "Ce fichier n'a pas pu être enregistré",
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
  searchMatchCase: 'Respecter la casse',
  searchEntireCell: 'Cellule entière',
  chartInsert: 'Insérer un graphique',
  chartEdit: 'Modifier le graphique',
  chartDelete: 'Supprimer',
  chartType: 'Type',
  chartTitle: 'Titre',
  chartDataRange: 'Plage de données',
  chartShowLegend: 'Afficher la légende',
  chartLegendPosition: 'Position de la légende',
  chartLegendRight: 'Droite',
  chartLegendTopRight: 'Haut droite',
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
  chartGrouping: 'Empilement',
  chartGroupingClustered: 'Groupé',
  chartGroupingStacked: 'Empilé',
  chartGroupingPercentStacked: 'Empilé 100 %',
  chartShowDataLabels: 'Afficher les étiquettes de données',
  chartTrendline: 'Afficher une courbe de tendance linéaire',
  dialogClose: 'Fermer',
  dialogAdd: 'Ajouter',
  dialogRemove: 'Supprimer',
  dialogRefresh: 'Actualiser',
  dialogRefreshAll: 'Tout actualiser',
  dialogRun: 'Calculer',
  dialogRunning: 'Calcul en cours…',
  dialogEmptyList: 'Aucun élément sur cette feuille.',
  pageSetupPdfButton: 'PDF',
  pageSetupTitle: 'Mise en page et export PDF',
  pageOrientation: 'Orientation',
  pagePortrait: 'Portrait',
  pageLandscape: 'Paysage',
  pagePaperSize: 'Format du papier',
  pageScalingMode: 'Mise à l’échelle',
  pageScalePercent: 'Échelle (%)',
  pageFitToPage: 'Ajuster aux pages',
  pageFitWidth: 'Pages en largeur',
  pageFitHeight: 'Pages en hauteur',
  pageMargins: 'Marges',
  pageMarginNormal: 'Normales',
  pageMarginNarrow: 'Étroites',
  pageMarginWide: 'Larges',
  pagePrintGridlines: 'Imprimer le quadrillage',
  pagePrintHeadings: 'Imprimer les en-têtes (A, B, 1, 2)',
  pageHeader: 'En-tête (codes Excel, ex. &C&A)',
  pageFooter: 'Pied de page (ex. &RPage &P / &N)',
  pagePreviewCount: 'Pages estimées',
  pageSaveSetup: 'Enregistrer la mise en page',
  pageExportPdf: 'Exporter en PDF',
  goalSeekTitle: 'Valeur cible',
  goalSeekTargetCell: 'Cellule à définir (formule)',
  goalSeekTargetValue: 'Valeur à atteindre',
  goalSeekChangingCell: 'Cellule à modifier',
  goalSeekMin: 'Borne minimale (optionnel)',
  goalSeekMax: 'Borne maximale (optionnel)',
  goalSeekConverged: 'Solution trouvée',
  goalSeekNotConverged: 'Convergence non atteinte',
  solverTitle: 'Solveur d’optimisation',
  solverObjectiveCell: 'Cellule objectif',
  solverGoal: 'Objectif',
  solverGoalMax: 'Maximiser',
  solverGoalMin: 'Minimiser',
  solverGoalValue: 'Valeur cible',
  solverVariables: 'Cellules variables (ex. B2:B5, D2)',
  solverMethod: 'Méthode',
  solverMethodAuto: 'Automatique (Simplexe / Non linéaire)',
  solverMethodSimplex: 'Simplexe linéaire',
  solverMethodNonlinear: 'Non linéaire',
  solverNonNegative: 'Rendre les variables sans contrainte non négatives',
  solverConstraints: 'Contraintes',
  solverAddConstraint: 'Ajouter une contrainte',
  solverConstraintCell: 'Cellule / plage',
  solverConstraintOp: 'Opérateur',
  solverConstraintRhs: 'Second membre',
  solverStatusLabel: 'Statut',
  solverObjectiveResult: 'Objectif atteint',
  tableDialogTitle: 'Tableaux structurés',
  tableName: 'Nom du tableau',
  tableRange: 'Plage de cellules',
  tableStyle: 'Style visuel',
  tableHeaderRow: 'Ligne d’en-tête',
  tableTotalsRow: 'Ligne de totaux (SOUS.TOTAL)',
  tableRowStripes: 'Lignes à bandes',
  tableCreate: 'Créer le tableau',
  tableToggleTotals: 'Basculer totaux',
  tableExisting: 'Tableaux existants',
  commentDialogTitle: 'Notes de cellule',
  commentCell: 'Cellule',
  commentAuthor: 'Auteur',
  commentText: 'Texte de la note',
  commentVisible: 'Afficher la note en permanence',
  commentSave: 'Enregistrer la note',
  commentExisting: 'Notes sur cette feuille',
  drawingDialogTitle: 'Formes et images',
  drawingTabShape: 'Forme vectorielle',
  drawingTabImage: 'Image locale',
  drawingAnchorCell: 'Cellule d’ancrage',
  drawingPreset: 'Géométrie',
  drawingFillColor: 'Couleur de remplissage',
  drawingText: 'Texte dans la forme',
  drawingChooseImage: 'Choisir une image…',
  drawingSelectedImage: 'Image sélectionnée',
  drawingInsert: 'Insérer sur la feuille',
  drawingExisting: 'Objets sur cette feuille',
  pivotDialogTitle: 'Tableaux croisés dynamiques',
  pivotSourceRange: 'Plage source (avec en-têtes)',
  pivotDestination: 'Cellule de destination',
  pivotRowField: 'Champ en lignes',
  pivotColField: 'Champ en colonnes (optionnel)',
  pivotValueField: 'Champ de valeurs',
  pivotAggregation: 'Agrégation',
  pivotNoneOption: 'Aucun',
  pivotCreate: 'Créer le tableau croisé',
  pivotExisting: 'Tableaux croisés existants',
  queriesDialogTitle: 'Requêtes d’import (CSV / JSON / Web)',
  queryName: 'Nom de la requête',
  querySourceKind: 'Type de source',
  querySourceFile: 'Fichier local',
  querySourceWeb: 'Adresse web (HTTP/HTTPS)',
  querySourceLocation: 'Chemin ou URL',
  queryChooseFile: 'Parcourir…',
  queryFormat: 'Format des données',
  queryTargetSheet: 'Feuille de destination',
  queryFilterColumn: 'Filtrer la colonne (optionnel)',
  queryFilterValue: 'Contient le texte',
  queryRowLimit: 'Limiter aux N premières lignes (optionnel)',
  queryCreate: 'Créer et exécuter',
  queryExisting: 'Requêtes enregistrées',
  externalLinksTitle: 'Liaisons vers d’autres classeurs',
  externalLinkTarget: 'Classeur lié',
  externalLinkCached: 'Cellules en cache',
  externalLinkPickSource: 'Actualiser depuis un fichier…',
  paletteButton: 'Commandes',
  paletteTitle: 'Palette de commandes',
  palettePlaceholder: 'Rechercher une commande (ex. PDF, graphique, solveur, thème…)',
  paletteEmpty: 'Aucune commande correspondante.',
  shortcutsButton: 'Raccourcis',
  shortcutsTitle: 'Raccourcis clavier — CellForge',
  themeSystem: 'Thème : Système',
  themeLight: 'Thème : Clair',
  themeDark: 'Thème : Sombre',
  themeSwitchAction: 'Changer de thème (Système / Clair / Sombre)',
  keyEsc: 'Échap',
  categoryFile: 'Fichier',
  categoryEdit: 'Édition',
  categoryInsert: 'Insertion',
  categoryData: 'Données',
  categoryAnalysis: 'Analyse',
  categoryView: 'Affichage',
  actionUndo: 'Annuler',
  actionRedo: 'Rétablir',
  shortcutClipboard: 'Couper / Copier / Coller',
  shortcutSelectAll: 'Tout sélectionner',
  shortcutZoom: 'Zoom avant / arrière / 100 %',
};

const ENGLISH: GridCopy = {
  untitled: 'Untitled',
  open: 'Open',
  save: 'Save',
  saveAs: 'Save as',
  newWorkbook: 'New',
  formulaBarPlaceholder: 'Type a value or a formula',
  cellReference: 'Reference',
  statusSum: 'Sum',
  statusAverage: 'Average',
  statusCount: 'Count',
  statusEmpty: 'Ready',
  defaultSheetName: 'Sheet1',
  openFailed: 'That file could not be opened',
  saveFailed: 'That file could not be saved',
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
  searchMatchCase: 'Match case',
  searchEntireCell: 'Entire cell',
  chartInsert: 'Insert chart',
  chartEdit: 'Edit chart',
  chartDelete: 'Delete',
  chartType: 'Type',
  chartTitle: 'Title',
  chartDataRange: 'Data range',
  chartShowLegend: 'Show legend',
  chartLegendPosition: 'Legend position',
  chartLegendRight: 'Right',
  chartLegendTopRight: 'Top right',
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
  chartGrouping: 'Stacking',
  chartGroupingClustered: 'Clustered',
  chartGroupingStacked: 'Stacked',
  chartGroupingPercentStacked: '100% stacked',
  chartShowDataLabels: 'Show data labels',
  chartTrendline: 'Show linear trendline',
  dialogClose: 'Close',
  dialogAdd: 'Add',
  dialogRemove: 'Remove',
  dialogRefresh: 'Refresh',
  dialogRefreshAll: 'Refresh all',
  dialogRun: 'Compute',
  dialogRunning: 'Computing…',
  dialogEmptyList: 'No items on this worksheet.',
  pageSetupPdfButton: 'Export PDF',
  pageSetupTitle: 'Page setup & PDF export',
  pageOrientation: 'Orientation',
  pagePortrait: 'Portrait orientation',
  pageLandscape: 'Landscape orientation',
  pagePaperSize: 'Paper size',
  pageScalingMode: 'Scaling',
  pageScalePercent: 'Scale (%)',
  pageFitToPage: 'Fit to pages',
  pageFitWidth: 'Pages wide',
  pageFitHeight: 'Pages tall',
  pageMargins: 'Margins',
  pageMarginNormal: 'Normal',
  pageMarginNarrow: 'Narrow',
  pageMarginWide: 'Wide',
  pagePrintGridlines: 'Print gridlines',
  pagePrintHeadings: 'Print row & column headings',
  pageHeader: 'Header (Excel codes, e.g. &C&A)',
  pageFooter: 'Footer (e.g. &RPage &P / &N)',
  pagePreviewCount: 'Estimated pages',
  pageSaveSetup: 'Save page setup',
  pageExportPdf: 'Export as PDF',
  goalSeekTitle: 'Goal Seek',
  goalSeekTargetCell: 'Set cell (formula)',
  goalSeekTargetValue: 'To value',
  goalSeekChangingCell: 'By changing cell',
  goalSeekMin: 'Lower bound (optional)',
  goalSeekMax: 'Upper bound (optional)',
  goalSeekConverged: 'Solution found',
  goalSeekNotConverged: 'Did not converge',
  solverTitle: 'Optimization Solver',
  solverObjectiveCell: 'Objective cell',
  solverGoal: 'Goal',
  solverGoalMax: 'Maximize',
  solverGoalMin: 'Minimize',
  solverGoalValue: 'Target value',
  solverVariables: 'Variable cells (e.g. B2:B5, D2)',
  solverMethod: 'Method',
  solverMethodAuto: 'Automatic (Simplex / Nonlinear)',
  solverMethodSimplex: 'Simplex LP',
  solverMethodNonlinear: 'Nonlinear',
  solverNonNegative: 'Make unconstrained variables non-negative',
  solverConstraints: 'Constraints',
  solverAddConstraint: 'Add constraint',
  solverConstraintCell: 'Cell / range',
  solverConstraintOp: 'Operator',
  solverConstraintRhs: 'Right-hand side',
  solverStatusLabel: 'Status',
  solverObjectiveResult: 'Objective value',
  tableDialogTitle: 'Structured tables',
  tableName: 'Table name',
  tableRange: 'Cell range',
  tableStyle: 'Visual style',
  tableHeaderRow: 'Header row',
  tableTotalsRow: 'Totals row (SUBTOTAL)',
  tableRowStripes: 'Banded rows',
  tableCreate: 'Create table',
  tableToggleTotals: 'Toggle totals',
  tableExisting: 'Existing tables',
  commentDialogTitle: 'Cell notes',
  commentCell: 'Cell',
  commentAuthor: 'Author',
  commentText: 'Note text',
  commentVisible: 'Keep note always visible',
  commentSave: 'Save note',
  commentExisting: 'Notes on this sheet',
  drawingDialogTitle: 'Shapes & images',
  drawingTabShape: 'Vector shape',
  drawingTabImage: 'Local image',
  drawingAnchorCell: 'Anchor cell',
  drawingPreset: 'Geometry',
  drawingFillColor: 'Fill colour',
  drawingText: 'Text inside shape',
  drawingChooseImage: 'Choose an image…',
  drawingSelectedImage: 'Selected image',
  drawingInsert: 'Insert on sheet',
  drawingExisting: 'Objects on this sheet',
  pivotDialogTitle: 'Pivot tables',
  pivotSourceRange: 'Source range (with headers)',
  pivotDestination: 'Destination cell',
  pivotRowField: 'Row field',
  pivotColField: 'Column field (optional)',
  pivotValueField: 'Value field',
  pivotAggregation: 'Aggregation',
  pivotNoneOption: 'None',
  pivotCreate: 'Create pivot table',
  pivotExisting: 'Existing pivot tables',
  queriesDialogTitle: 'Import queries (CSV / JSON / Web)',
  queryName: 'Query name',
  querySourceKind: 'Source kind',
  querySourceFile: 'Local file',
  querySourceWeb: 'Web address (HTTP/HTTPS)',
  querySourceLocation: 'Path or URL',
  queryChooseFile: 'Browse…',
  queryFormat: 'Data format',
  queryTargetSheet: 'Destination sheet',
  queryFilterColumn: 'Filter column (optional)',
  queryFilterValue: 'Contains text',
  queryRowLimit: 'Limit to first N rows (optional)',
  queryCreate: 'Create and run',
  queryExisting: 'Saved queries',
  externalLinksTitle: 'External workbook links',
  externalLinkTarget: 'Linked workbook',
  externalLinkCached: 'Cached cells',
  externalLinkPickSource: 'Refresh from file…',
  paletteButton: 'Commands',
  paletteTitle: 'Command palette',
  palettePlaceholder: 'Search a command (e.g. PDF, chart, solver, theme…)',
  paletteEmpty: 'No matching command.',
  shortcutsButton: 'Shortcuts',
  shortcutsTitle: 'Keyboard shortcuts — CellForge',
  themeSystem: 'Theme: System',
  themeLight: 'Theme: Light',
  themeDark: 'Theme: Dark',
  themeSwitchAction: 'Cycle theme (System / Light / Dark)',
  keyEsc: 'Esc',
  categoryFile: 'File',
  categoryEdit: 'Edit',
  categoryInsert: 'Insert',
  categoryData: 'Data',
  categoryAnalysis: 'Analysis',
  categoryView: 'View',
  actionUndo: 'Undo',
  actionRedo: 'Redo',
  shortcutClipboard: 'Cut / Copy / Paste',
  shortcutSelectAll: 'Select all',
  shortcutZoom: 'Zoom in / out / 100%',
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
