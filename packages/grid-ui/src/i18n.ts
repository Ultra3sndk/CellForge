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
  searchInFormulas: string;
  searchReplacePlaceholder: string;
  searchReplaceOne: string;
  searchReplaceAll: string;
  searchToggleReplace: string;
  searchReplacedOne: string;
  searchReplacedMany: string;
  /** Palier 1: Sort & Filter, Conditional Formatting, Data Validation, Names, Hyperlinks, Paste Special, Data Tools, Freeze. */
  sortFilterTitle: string;
  sortSectionTitle: string;
  filterSectionTitle: string;
  sortRangeLabel: string;
  sortHasHeader: string;
  sortColumnLabel: string;
  sortDirectionAsc: string;
  sortDirectionDesc: string;
  sortAddLevel: string;
  sortApply: string;
  filterColumnLabel: string;
  filterSelectAll: string;
  filterBlankValue: string;
  filterApply: string;
  filterClear: string;
  cfTitle: string;
  cfRange: string;
  cfKind: string;
  cfOperator: string;
  cfValue1: string;
  cfValue2: string;
  cfFillColor: string;
  cfTextColor: string;
  cfBold: string;
  cfDataBarColor: string;
  cfColorScale: string;
  cfScaleRedYellowGreen: string;
  cfScaleGreenYellowRed: string;
  cfScaleWhiteBlue: string;
  cfAddRule: string;
  cfExisting: string;
  cfKindCellIs: string;
  cfKindContainsText: string;
  cfKindNotContainsText: string;
  cfKindBeginsWith: string;
  cfKindEndsWith: string;
  cfKindDuplicate: string;
  cfKindUnique: string;
  cfKindTop10: string;
  cfKindAboveAverage: string;
  cfKindDataBar: string;
  cfKindColorScale: string;
  opGreaterThan: string;
  opGreaterThanOrEqual: string;
  opLessThan: string;
  opLessThanOrEqual: string;
  opEqual: string;
  opNotEqual: string;
  opBetween: string;
  opNotBetween: string;
  dvTitle: string;
  dvRange: string;
  dvType: string;
  dvOperator: string;
  dvFormula1: string;
  dvFormula2: string;
  dvAllowBlank: string;
  dvShowDropDown: string;
  dvPromptTitle: string;
  dvPrompt: string;
  dvErrorTitle: string;
  dvError: string;
  dvAddRule: string;
  dvExisting: string;
  dvTypeList: string;
  dvTypeWhole: string;
  dvTypeDecimal: string;
  dvTypeDate: string;
  dvTypeTextLength: string;
  dvTypeCustom: string;
  dvDropdownAria: string;
  nameManagerTitle: string;
  nameManagerName: string;
  nameManagerRefersTo: string;
  nameManagerScope: string;
  nameManagerScopeWorkbook: string;
  nameManagerSave: string;
  nameManagerExisting: string;
  hyperlinkTitle: string;
  hyperlinkCell: string;
  hyperlinkTarget: string;
  hyperlinkLabel: string;
  hyperlinkTooltip: string;
  hyperlinkSave: string;
  hyperlinkRemove: string;
  hyperlinkOpen: string;
  hyperlinkExisting: string;
  pasteSpecialTitle: string;
  pasteSpecialSource: string;
  pasteSpecialTarget: string;
  pasteSpecialMode: string;
  pasteSpecialValues: string;
  pasteSpecialFormulas: string;
  pasteSpecialFormats: string;
  pasteSpecialValuesAndFormats: string;
  pasteSpecialTranspose: string;
  pasteSpecialAdd: string;
  pasteSpecialSubtract: string;
  pasteSpecialMultiply: string;
  pasteSpecialDivide: string;
  pasteSpecialApply: string;
  dataToolsTitle: string;
  dataToolsTabDuplicates: string;
  dataToolsTabTextToCols: string;
  duplicatesRange: string;
  duplicatesHasHeader: string;
  duplicatesColumnsHint: string;
  duplicatesRun: string;
  textToColsRange: string;
  textToColsDelimiter: string;
  textToColsDelimComma: string;
  textToColsDelimSemicolon: string;
  textToColsDelimTab: string;
  textToColsDelimSpace: string;
  textToColsDelimCustom: string;
  textToColsConsecutive: string;
  textToColsParseTypes: string;
  textToColsPreview: string;
  textToColsRun: string;
  freezePanes: string;
  freezeTopRow: string;
  freezeFirstCol: string;
  unfreezePanes: string;
  /** Palier 2: Sparklines, Combo/Axis charts, Drawings overlay, Pivot side panel, Print preview. */
  sparklineDialogTitle: string;
  sparklineCell: string;
  sparklineDataRange: string;
  sparklineType: string;
  sparklineTypeLine: string;
  sparklineTypeColumn: string;
  sparklineTypeWinLoss: string;
  sparklineColor: string;
  sparklineNegColor: string;
  sparklineMarkers: string;
  sparklineAdd: string;
  sparklineExisting: string;
  chartComboLine: string;
  chartXAxisTitle: string;
  chartYAxisTitle: string;
  chartYAxisMin: string;
  chartYAxisMax: string;
  chartYAxisLog: string;
  drawingResize: string;
  drawingEditHint: string;
  commentEditHint: string;
  pivotPanelTitle: string;
  pivotPanelToggle: string;
  pivotPanelSelect: string;
  pivotPanelFields: string;
  pivotPanelRows: string;
  pivotPanelCols: string;
  pivotPanelValues: string;
  pivotPanelFilters: string;
  pivotPanelFilterValues: string;
  pivotPanelGrouping: string;
  pivotPanelGroupNone: string;
  pivotPanelGroupStep: string;
  pivotPanelGroupYear: string;
  pivotPanelGroupMonth: string;
  pivotPanelStepSize: string;
  pivotPanelApplyRefresh: string;
  pivotPanelEmpty: string;
  pagePreviewTitle: string;
  pagePreviewPrev: string;
  pagePreviewNext: string;
  pagePrintNow: string;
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
  /** Palier 3 — Formula audit, Flash Fill, Rich Text, Automation Scripts, Queries & Solver extensions. */
  auditDialogTitle: string;
  auditActiveCell: string;
  auditFormulaLabel: string;
  auditNoFormula: string;
  auditTracePrecedents: string;
  auditTraceDependents: string;
  auditClearArrows: string;
  auditPrecedents: string;
  auditDependents: string;
  auditStepsTitle: string;
  auditFinalResult: string;
  auditNone: string;
  auditShowFormulas: string;
  flashFillLabel: string;
  richTextDialogTitle: string;
  richTextAddSegment: string;
  richTextSegmentText: string;
  richTextBold: string;
  richTextItalic: string;
  richTextUnderline: string;
  richTextStrike: string;
  richTextColor: string;
  richTextSize: string;
  richTextPreview: string;
  richTextClear: string;
  scriptsDialogTitle: string;
  scriptName: string;
  scriptDescription: string;
  scriptCode: string;
  scriptRun: string;
  scriptSave: string;
  scriptNew: string;
  scriptSavedList: string;
  scriptOutput: string;
  scriptTemplates: string;
  scriptTemplateSummary: string;
  scriptTemplateNormalize: string;
  queryCalcColName: string;
  queryCalcColExpr: string;
  queryGroupByCol: string;
  queryGroupAggCol: string;
  queryGroupAggFn: string;
  queryPreviewTitle: string;
  solverSaveModel: string;
  solverLoadModel: string;
  solverCreateReport: string;
  /** Palier 4 — Icon Sets, Sheet Protection, Encryption, Slicers, Pivot Calculated Fields/Drill-Down, Threaded Comments. */
  cfKindIconSet: string;
  cfIconSetPreset: string;
  cfIconSetTraffic: string;
  cfIconSetArrows3: string;
  cfIconSetFlags3: string;
  cfIconSetStars3: string;
  cfIconSetArrows4: string;
  cfIconSetRating5: string;
  cfIconReverse: string;
  cfIconShowValue: string;
  protectionTitle: string;
  protectionActiveBadge: string;
  protectionPassword: string;
  protectionPasswordHint: string;
  protectionAllowSort: string;
  protectionAllowAutoFilter: string;
  protectionAllowFormatCells: string;
  protectionAllowInsertRows: string;
  protectionAllowDeleteRows: string;
  protectionAllowPivot: string;
  protectionEnable: string;
  protectionDisable: string;
  protectionUnlockCells: string;
  protectionLockCells: string;
  protectionWrongPassword: string;
  protectionBlockedNotice: string;
  passwordOpenTitle: string;
  passwordOpenPrompt: string;
  passwordSaveTitle: string;
  passwordSavePrompt: string;
  passwordFieldLabel: string;
  passwordConfirmLabel: string;
  passwordMismatch: string;
  passwordSubmitOpen: string;
  passwordSubmitSave: string;
  passwordInvalidNotice: string;
  slicerDialogTitle: string;
  slicerPivotSelect: string;
  slicerFieldSelect: string;
  slicerNameLabel: string;
  slicerColumnsLabel: string;
  slicerAdd: string;
  slicerExisting: string;
  slicerClearFilter: string;
  slicerAllValues: string;
  slicerNoPivot: string;
  pivotCalcFieldsTitle: string;
  pivotCalcFieldName: string;
  pivotCalcFieldFormula: string;
  pivotCalcFieldAdd: string;
  pivotDrillDownButton: string;
  threadedDialogTitle: string;
  threadedCellLabel: string;
  threadedAuthorLabel: string;
  threadedMessageLabel: string;
  threadedStartButton: string;
  threadedReplyPlaceholder: string;
  threadedReplyButton: string;
  threadedResolve: string;
  threadedReopen: string;
  threadedResolvedBadge: string;
  threadedEmpty: string;
  threadedEditHint: string;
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
  searchInFormulas: 'Dans les formules',
  searchReplacePlaceholder: 'Remplacer par…',
  searchReplaceOne: 'Remplacer',
  searchReplaceAll: 'Tout remplacer',
  searchToggleReplace: 'Afficher le remplacement',
  searchReplacedOne: '1 remplacement effectué',
  searchReplacedMany: 'remplacements effectués',
  sortFilterTitle: 'Trier et filtrer',
  sortSectionTitle: 'Tri multicolonne',
  filterSectionTitle: 'Filtre automatique',
  sortRangeLabel: 'Plage de cellules',
  sortHasHeader: 'La première ligne contient des en-têtes',
  sortColumnLabel: 'Colonne',
  sortDirectionAsc: 'Croissant (A → Z / 0 → 9)',
  sortDirectionDesc: 'Décroissant (Z → A / 9 → 0)',
  sortAddLevel: 'Ajouter un niveau de tri',
  sortApply: 'Appliquer le tri',
  filterColumnLabel: 'Filtrer la colonne',
  filterSelectAll: 'Tout sélectionner',
  filterBlankValue: '(Vide)',
  filterApply: 'Appliquer le filtre',
  filterClear: 'Effacer le filtre',
  cfTitle: 'Mise en forme conditionnelle',
  cfRange: 'Plage cible (ex. B2:B20)',
  cfKind: 'Type de règle',
  cfOperator: 'Condition',
  cfValue1: 'Valeur / texte / formule',
  cfValue2: 'Seconde borne (si Entre)',
  cfFillColor: 'Couleur de fond',
  cfTextColor: 'Couleur de texte',
  cfBold: 'Texte en gras',
  cfDataBarColor: 'Couleur de la barre',
  cfColorScale: 'Palette de nuances',
  cfScaleRedYellowGreen: 'Rouge → Jaune → Vert',
  cfScaleGreenYellowRed: 'Vert → Jaune → Rouge',
  cfScaleWhiteBlue: 'Blanc → Bleu',
  cfAddRule: 'Ajouter la règle',
  cfExisting: 'Règles actives sur cette feuille',
  cfKindCellIs: 'Valeur de la cellule',
  cfKindContainsText: 'Contient le texte',
  cfKindNotContainsText: 'Ne contient pas le texte',
  cfKindBeginsWith: 'Commence par',
  cfKindEndsWith: 'Se termine par',
  cfKindDuplicate: 'Valeurs en double',
  cfKindUnique: 'Valeurs uniques',
  cfKindTop10: 'Premiers N éléments',
  cfKindAboveAverage: 'Au-dessus de la moyenne',
  cfKindDataBar: 'Barre de données',
  cfKindColorScale: 'Nuance de couleurs',
  opGreaterThan: 'Supérieur à',
  opGreaterThanOrEqual: 'Supérieur ou égal à',
  opLessThan: 'Inférieur à',
  opLessThanOrEqual: 'Inférieur ou égal à',
  opEqual: 'Égal à',
  opNotEqual: 'Différent de',
  opBetween: 'Compris entre',
  opNotBetween: 'Non compris entre',
  dvTitle: 'Validation des données',
  dvRange: 'Plage cible (ex. C2:C50)',
  dvType: 'Autoriser',
  dvOperator: 'Données',
  dvFormula1: 'Source ou borne min (ex. "Oui,Non" ou =A1:A5)',
  dvFormula2: 'Borne maximale (si Entre)',
  dvAllowBlank: 'Ignorer si vide',
  dvShowDropDown: 'Afficher la liste déroulante dans la cellule',
  dvPromptTitle: 'Titre d’aide à la saisie (optionnel)',
  dvPrompt: 'Message d’aide (optionnel)',
  dvErrorTitle: 'Titre d’alerte (optionnel)',
  dvError: 'Message d’erreur (optionnel)',
  dvAddRule: 'Ajouter la validation',
  dvExisting: 'Règles de validation sur cette feuille',
  dvTypeList: 'Liste déroulante',
  dvTypeWhole: 'Nombre entier',
  dvTypeDecimal: 'Décimal',
  dvTypeDate: 'Date (numéro de série)',
  dvTypeTextLength: 'Longueur du texte',
  dvTypeCustom: 'Personnalisé (formule)',
  dvDropdownAria: 'Ouvrir la liste de validation',
  nameManagerTitle: 'Gestionnaire de noms',
  nameManagerName: 'Nom défini',
  nameManagerRefersTo: 'Fait référence à (ex. =Feuille1!$A$1:$B$10)',
  nameManagerScope: 'Étendue',
  nameManagerScopeWorkbook: 'Classeur entier',
  nameManagerSave: 'Enregistrer le nom',
  nameManagerExisting: 'Noms définis du classeur',
  hyperlinkTitle: 'Lien hypertexte',
  hyperlinkCell: 'Cellule',
  hyperlinkTarget: 'Adresse (https://…, mailto:… ou #Feuille!A1)',
  hyperlinkLabel: 'Texte affiché (optionnel)',
  hyperlinkTooltip: 'Info-bulle (optionnel)',
  hyperlinkSave: 'Enregistrer le lien',
  hyperlinkRemove: 'Supprimer le lien',
  hyperlinkOpen: 'Ouvrir le lien',
  hyperlinkExisting: 'Liens sur cette feuille',
  pasteSpecialTitle: 'Collage spécial',
  pasteSpecialSource: 'Plage source (ex. A1:C5)',
  pasteSpecialTarget: 'Cellule de destination (ex. E1)',
  pasteSpecialMode: 'Mode de collage',
  pasteSpecialValues: 'Valeurs uniquement',
  pasteSpecialFormulas: 'Formules uniquement',
  pasteSpecialFormats: 'Formats uniquement',
  pasteSpecialValuesAndFormats: 'Valeurs et formats',
  pasteSpecialTranspose: 'Transposer (lignes ↔ colonnes)',
  pasteSpecialAdd: 'Additionner aux cellules cibles',
  pasteSpecialSubtract: 'Soustraire aux cellules cibles',
  pasteSpecialMultiply: 'Multiplier les cellules cibles',
  pasteSpecialDivide: 'Diviser les cellules cibles',
  pasteSpecialApply: 'Appliquer le collage',
  dataToolsTitle: 'Outils de données',
  dataToolsTabDuplicates: 'Supprimer les doublons',
  dataToolsTabTextToCols: 'Convertir (texte en colonnes)',
  duplicatesRange: 'Plage à dédoublonner',
  duplicatesHasHeader: 'Mes données ont des en-têtes',
  duplicatesColumnsHint: 'Indices de colonnes clés (vide = toutes, ex. 1,2)',
  duplicatesRun: 'Supprimer les doublons',
  textToColsRange: 'Plage source (colonne à découper)',
  textToColsDelimiter: 'Séparateur',
  textToColsDelimComma: 'Virgule (,)',
  textToColsDelimSemicolon: 'Point-virgule (;)',
  textToColsDelimTab: 'Tabulation',
  textToColsDelimSpace: 'Espace',
  textToColsDelimCustom: 'Autre caractère',
  textToColsConsecutive: 'Traiter les séparateurs consécutifs comme un seul',
  textToColsParseTypes: 'Convertir automatiquement nombres et booléens',
  textToColsPreview: 'Aperçu du découpage',
  textToColsRun: 'Convertir en colonnes',
  freezePanes: 'Figer les volets (cellule active)',
  freezeTopRow: 'Figer la ligne supérieure',
  freezeFirstCol: 'Figer la première colonne',
  unfreezePanes: 'Libérer les volets',
  sparklineDialogTitle: 'Graphiques sparkline (mini-courbes)',
  sparklineCell: 'Cellule de destination',
  sparklineDataRange: 'Plage de données (ex. A2:D2)',
  sparklineType: 'Type de sparkline',
  sparklineTypeLine: 'Courbe',
  sparklineTypeColumn: 'Histogramme',
  sparklineTypeWinLoss: 'Positif / Négatif',
  sparklineColor: 'Couleur principale',
  sparklineNegColor: 'Couleur négative',
  sparklineMarkers: 'Afficher les marqueurs',
  sparklineAdd: 'Insérer le sparkline',
  sparklineExisting: 'Sparklines sur cette feuille',
  chartComboLine: 'Combiné : dernière série en ligne (axe secondaire)',
  chartXAxisTitle: 'Titre de l’axe horizontal (X)',
  chartYAxisTitle: 'Titre de l’axe vertical (Y)',
  chartYAxisMin: 'Borne min Y (auto si vide)',
  chartYAxisMax: 'Borne max Y (auto si vide)',
  chartYAxisLog: 'Échelle logarithmique (base 10)',
  drawingResize: 'Redimensionner l’objet',
  drawingEditHint: 'Double-cliquer pour gérer les formes et images',
  commentEditHint: 'Cliquer pour modifier la note',
  pivotPanelTitle: 'Volet Tableau croisé dynamique',
  pivotPanelToggle: 'Volet TCD',
  pivotPanelSelect: 'Tableau croisé actif',
  pivotPanelFields: 'Champs disponibles',
  pivotPanelRows: 'Lignes',
  pivotPanelCols: 'Colonnes',
  pivotPanelValues: 'Valeurs',
  pivotPanelFilters: 'Filtres de rapport',
  pivotPanelFilterValues: 'Valeurs autorisées',
  pivotPanelGrouping: 'Regroupement de la première ligne',
  pivotPanelGroupNone: 'Aucun regroupement',
  pivotPanelGroupStep: 'Tranches numériques',
  pivotPanelGroupYear: 'Dates par année',
  pivotPanelGroupMonth: 'Dates par mois',
  pivotPanelStepSize: 'Pas de tranche',
  pivotPanelApplyRefresh: 'Actualiser le TCD',
  pivotPanelEmpty: 'Aucun tableau croisé éditable sur cette feuille.',
  pagePreviewTitle: 'Aperçu avant impression',
  pagePreviewPrev: 'Précédente',
  pagePreviewNext: 'Suivante',
  pagePrintNow: 'Imprimer…',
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
  auditDialogTitle: 'Audit de formules',
  auditActiveCell: 'Cellule active',
  auditFormulaLabel: 'Formule',
  auditNoFormula: 'Cette cellule ne contient pas de formule.',
  auditTracePrecedents: 'Repérer les antécédents',
  auditTraceDependents: 'Repérer les dépendants',
  auditClearArrows: 'Effacer les flèches',
  auditPrecedents: 'Antécédents',
  auditDependents: 'Dépendants',
  auditStepsTitle: 'Évaluation pas à pas',
  auditFinalResult: 'Résultat final',
  auditNone: 'Aucune référence.',
  auditShowFormulas: 'Afficher les formules',
  flashFillLabel: 'Remplissage instantané',
  richTextDialogTitle: 'Texte riche dans la cellule',
  richTextAddSegment: 'Ajouter un segment',
  richTextSegmentText: 'Texte',
  richTextBold: 'Gras',
  richTextItalic: 'Italique',
  richTextUnderline: 'Souligné',
  richTextStrike: 'Barré',
  richTextColor: 'Couleur',
  richTextSize: 'Taille',
  richTextPreview: 'Aperçu',
  richTextClear: 'Revenir au texte simple',
  scriptsDialogTitle: 'Scripts d’automatisation',
  scriptName: 'Nom du script',
  scriptDescription: 'Description (optionnel)',
  scriptCode: 'Code JavaScript (API cf)',
  scriptRun: 'Exécuter',
  scriptSave: 'Enregistrer',
  scriptNew: 'Nouveau script',
  scriptSavedList: 'Scripts enregistrés dans le classeur',
  scriptOutput: 'Console d’exécution',
  scriptTemplates: 'Modèles prêts à l’emploi',
  scriptTemplateSummary: 'Somme automatique',
  scriptTemplateNormalize: 'Normaliser en-têtes',
  queryCalcColName: 'Colonne calculée (optionnel)',
  queryCalcColExpr: 'Formule (ex. [Prix] * [Qté])',
  queryGroupByCol: 'Grouper par colonne (optionnel)',
  queryGroupAggCol: 'Colonne à agréger',
  queryGroupAggFn: 'Agrégation',
  queryPreviewTitle: 'Aperçu des données chargées',
  solverSaveModel: 'Enregistrer le modèle',
  solverLoadModel: 'Charger le modèle',
  solverCreateReport: 'Générer le rapport',
  cfKindIconSet: 'Jeux d’icônes',
  cfIconSetPreset: 'Style d’icônes',
  cfIconSetTraffic: 'Feux tricolores (3)',
  cfIconSetArrows3: 'Flèches (3)',
  cfIconSetFlags3: 'Drapeaux (3)',
  cfIconSetStars3: 'Étoiles (3)',
  cfIconSetArrows4: 'Flèches (4)',
  cfIconSetRating5: 'Barres de niveau (5)',
  cfIconReverse: 'Inverser l’ordre des icônes',
  cfIconShowValue: 'Afficher la valeur à côté de l’icône',
  protectionTitle: 'Protection de la feuille',
  protectionActiveBadge: 'Feuille protégée',
  protectionPassword: 'Mot de passe (optionnel)',
  protectionPasswordHint: 'Utilisé pour déverrouiller la feuille dans CellForge et Excel.',
  protectionAllowSort: 'Autoriser le tri',
  protectionAllowAutoFilter: 'Autoriser le filtre automatique',
  protectionAllowFormatCells: 'Autoriser la mise en forme des cellules',
  protectionAllowInsertRows: 'Autoriser l’insertion de lignes',
  protectionAllowDeleteRows: 'Autoriser la suppression de lignes',
  protectionAllowPivot: 'Autoriser les tableaux croisés dynamiques',
  protectionEnable: 'Protéger la feuille',
  protectionDisable: 'Ôter la protection',
  protectionUnlockCells: 'Déverrouiller la sélection',
  protectionLockCells: 'Verrouiller la sélection',
  protectionWrongPassword: 'Mot de passe incorrect pour cette feuille.',
  protectionBlockedNotice: 'Cellule verrouillée : ôtez la protection de la feuille ou déverrouillez la cellule pour modifier.',
  passwordOpenTitle: 'Classeur protégé par mot de passe',
  passwordOpenPrompt: 'Saisissez le mot de passe pour déchiffrer ce fichier Excel (.xlsx).',
  passwordSaveTitle: 'Enregistrer avec mot de passe',
  passwordSavePrompt: 'Le fichier sera chiffré en AES-256 (ECMA-376 Agile), compatible Excel et LibreOffice.',
  passwordFieldLabel: 'Mot de passe',
  passwordConfirmLabel: 'Confirmer le mot de passe',
  passwordMismatch: 'Les deux mots de passe ne correspondent pas.',
  passwordSubmitOpen: 'Déverrouiller',
  passwordSubmitSave: 'Chiffrer et enregistrer',
  passwordInvalidNotice: 'Mot de passe invalide pour ce classeur.',
  slicerDialogTitle: 'Segments de tableau croisé (Slicers)',
  slicerPivotSelect: 'Tableau croisé cible',
  slicerFieldSelect: 'Champ à filtrer',
  slicerNameLabel: 'Titre du segment',
  slicerColumnsLabel: 'Colonnes de boutons',
  slicerAdd: 'Insérer le segment',
  slicerExisting: 'Segments sur cette feuille',
  slicerClearFilter: 'Effacer le filtre',
  slicerAllValues: 'Tout afficher',
  slicerNoPivot: 'Créez d’abord un tableau croisé dynamique sur le classeur.',
  pivotCalcFieldsTitle: 'Champs calculés',
  pivotCalcFieldName: 'Nom du champ',
  pivotCalcFieldFormula: 'Formule (ex. [Ventes] - [Coût])',
  pivotCalcFieldAdd: 'Ajouter le champ',
  pivotDrillDownButton: 'Voir les lignes détaillées (Drill-down)',
  threadedDialogTitle: 'Commentaires en fil',
  threadedCellLabel: 'Cellule',
  threadedAuthorLabel: 'Auteur',
  threadedMessageLabel: 'Nouveau message',
  threadedStartButton: 'Démarrer le fil',
  threadedReplyPlaceholder: 'Écrire une réponse…',
  threadedReplyButton: 'Répondre',
  threadedResolve: 'Résoudre',
  threadedReopen: 'Rouvrir',
  threadedResolvedBadge: 'Résolu',
  threadedEmpty: 'Aucun fil de discussion sur cette feuille.',
  threadedEditHint: 'Cliquer pour ouvrir le fil de discussion',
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
  searchInFormulas: 'In formulas',
  searchReplacePlaceholder: 'Replace with…',
  searchReplaceOne: 'Replace',
  searchReplaceAll: 'Replace all',
  searchToggleReplace: 'Toggle replace',
  searchReplacedOne: '1 replacement made',
  searchReplacedMany: 'replacements made',
  sortFilterTitle: 'Sort & Filter',
  sortSectionTitle: 'Multi-column sort',
  filterSectionTitle: 'AutoFilter',
  sortRangeLabel: 'Cell range',
  sortHasHeader: 'First row has headers',
  sortColumnLabel: 'Column',
  sortDirectionAsc: 'Ascending (A → Z / 0 → 9)',
  sortDirectionDesc: 'Descending (Z → A / 9 → 0)',
  sortAddLevel: 'Add sort level',
  sortApply: 'Apply sort',
  filterColumnLabel: 'Filter column',
  filterSelectAll: 'Select all',
  filterBlankValue: '(Blank)',
  filterApply: 'Apply filter',
  filterClear: 'Clear filter',
  cfTitle: 'Conditional formatting',
  cfRange: 'Target range (e.g. B2:B20)',
  cfKind: 'Rule type',
  cfOperator: 'Condition',
  cfValue1: 'Value / text / formula',
  cfValue2: 'Second bound (for Between)',
  cfFillColor: 'Fill color',
  cfTextColor: 'Text color',
  cfBold: 'Bold text',
  cfDataBarColor: 'Data bar color',
  cfColorScale: 'Color scale palette',
  cfScaleRedYellowGreen: 'Red → Yellow → Green',
  cfScaleGreenYellowRed: 'Green → Yellow → Red',
  cfScaleWhiteBlue: 'White → Blue',
  cfAddRule: 'Add rule',
  cfExisting: 'Active rules on this sheet',
  cfKindCellIs: 'Cell value',
  cfKindContainsText: 'Contains text',
  cfKindNotContainsText: 'Does not contain text',
  cfKindBeginsWith: 'Begins with',
  cfKindEndsWith: 'Ends with',
  cfKindDuplicate: 'Duplicate values',
  cfKindUnique: 'Unique values',
  cfKindTop10: 'Top N items',
  cfKindAboveAverage: 'Above average',
  cfKindDataBar: 'Data bar',
  cfKindColorScale: 'Color scale',
  opGreaterThan: 'Greater than',
  opGreaterThanOrEqual: 'Greater than or equal',
  opLessThan: 'Less than',
  opLessThanOrEqual: 'Less than or equal',
  opEqual: 'Equal to',
  opNotEqual: 'Not equal to',
  opBetween: 'Between',
  opNotBetween: 'Not between',
  dvTitle: 'Data validation',
  dvRange: 'Target range (e.g. C2:C50)',
  dvType: 'Allow',
  dvOperator: 'Data',
  dvFormula1: 'Source or min bound (e.g. "Yes,No" or =A1:A5)',
  dvFormula2: 'Max bound (for Between)',
  dvAllowBlank: 'Ignore blank',
  dvShowDropDown: 'Show in-cell dropdown list',
  dvPromptTitle: 'Input prompt title (optional)',
  dvPrompt: 'Input message (optional)',
  dvErrorTitle: 'Error alert title (optional)',
  dvError: 'Error message (optional)',
  dvAddRule: 'Add validation',
  dvExisting: 'Validation rules on this sheet',
  dvTypeList: 'Dropdown list',
  dvTypeWhole: 'Whole number',
  dvTypeDecimal: 'Decimal',
  dvTypeDate: 'Date (serial)',
  dvTypeTextLength: 'Text length',
  dvTypeCustom: 'Custom (formula)',
  dvDropdownAria: 'Open validation list',
  nameManagerTitle: 'Name Manager',
  nameManagerName: 'Defined name',
  nameManagerRefersTo: 'Refers to (e.g. =Sheet1!$A$1:$B$10)',
  nameManagerScope: 'Scope',
  nameManagerScopeWorkbook: 'Entire workbook',
  nameManagerSave: 'Save name',
  nameManagerExisting: 'Workbook defined names',
  hyperlinkTitle: 'Hyperlink',
  hyperlinkCell: 'Cell',
  hyperlinkTarget: 'Address (https://…, mailto:… or #Sheet!A1)',
  hyperlinkLabel: 'Display text (optional)',
  hyperlinkTooltip: 'Tooltip (optional)',
  hyperlinkSave: 'Save link',
  hyperlinkRemove: 'Remove link',
  hyperlinkOpen: 'Open link',
  hyperlinkExisting: 'Links on this sheet',
  pasteSpecialTitle: 'Paste Special',
  pasteSpecialSource: 'Source range (e.g. A1:C5)',
  pasteSpecialTarget: 'Destination cell (e.g. E1)',
  pasteSpecialMode: 'Paste mode',
  pasteSpecialValues: 'Values only',
  pasteSpecialFormulas: 'Formulas only',
  pasteSpecialFormats: 'Formats only',
  pasteSpecialValuesAndFormats: 'Values and formats',
  pasteSpecialTranspose: 'Transpose (rows ↔ columns)',
  pasteSpecialAdd: 'Add to target cells',
  pasteSpecialSubtract: 'Subtract from target cells',
  pasteSpecialMultiply: 'Multiply target cells',
  pasteSpecialDivide: 'Divide target cells',
  pasteSpecialApply: 'Apply paste',
  dataToolsTitle: 'Data tools',
  dataToolsTabDuplicates: 'Remove duplicates',
  dataToolsTabTextToCols: 'Text to columns',
  duplicatesRange: 'Range to deduplicate',
  duplicatesHasHeader: 'My data has headers',
  duplicatesColumnsHint: 'Key column numbers (blank = all, e.g. 1,2)',
  duplicatesRun: 'Remove duplicates',
  textToColsRange: 'Source range (column to split)',
  textToColsDelimiter: 'Delimiter',
  textToColsDelimComma: 'Comma (,)',
  textToColsDelimSemicolon: 'Semicolon (;)',
  textToColsDelimTab: 'Tab',
  textToColsDelimSpace: 'Space',
  textToColsDelimCustom: 'Custom character',
  textToColsConsecutive: 'Treat consecutive delimiters as one',
  textToColsParseTypes: 'Automatically parse numbers and booleans',
  textToColsPreview: 'Split preview',
  textToColsRun: 'Split into columns',
  freezePanes: 'Freeze panes (active cell)',
  freezeTopRow: 'Freeze top row',
  freezeFirstCol: 'Freeze first column',
  unfreezePanes: 'Unfreeze panes',
  sparklineDialogTitle: 'Sparklines (in-cell mini charts)',
  sparklineCell: 'Destination cell',
  sparklineDataRange: 'Data range (e.g. A2:D2)',
  sparklineType: 'Sparkline type',
  sparklineTypeLine: 'Line',
  sparklineTypeColumn: 'Column',
  sparklineTypeWinLoss: 'Win / Loss',
  sparklineColor: 'Primary color',
  sparklineNegColor: 'Negative color',
  sparklineMarkers: 'Show markers',
  sparklineAdd: 'Insert sparkline',
  sparklineExisting: 'Sparklines on this sheet',
  chartComboLine: 'Combo: last series as line (secondary axis)',
  chartXAxisTitle: 'Horizontal axis title (X)',
  chartYAxisTitle: 'Vertical axis title (Y)',
  chartYAxisMin: 'Y axis min (auto if blank)',
  chartYAxisMax: 'Y axis max (auto if blank)',
  chartYAxisLog: 'Logarithmic scale (base 10)',
  drawingResize: 'Resize object',
  drawingEditHint: 'Double-click to manage shapes and images',
  commentEditHint: 'Click to edit note',
  pivotPanelTitle: 'Pivot Table Side Panel',
  pivotPanelToggle: 'Pivot Panel',
  pivotPanelSelect: 'Active pivot table',
  pivotPanelFields: 'Available fields',
  pivotPanelRows: 'Rows',
  pivotPanelCols: 'Columns',
  pivotPanelValues: 'Values',
  pivotPanelFilters: 'Report filters',
  pivotPanelFilterValues: 'Allowed values',
  pivotPanelGrouping: 'First row field grouping',
  pivotPanelGroupNone: 'No grouping',
  pivotPanelGroupStep: 'Numeric buckets',
  pivotPanelGroupYear: 'Dates by year',
  pivotPanelGroupMonth: 'Dates by month',
  pivotPanelStepSize: 'Bucket step',
  pivotPanelApplyRefresh: 'Refresh pivot',
  pivotPanelEmpty: 'No editable pivot table on this sheet.',
  pagePreviewTitle: 'Print preview',
  pagePreviewPrev: 'Previous',
  pagePreviewNext: 'Next',
  pagePrintNow: 'Print…',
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
  auditDialogTitle: 'Formula audit',
  auditActiveCell: 'Active cell',
  auditFormulaLabel: 'Formula',
  auditNoFormula: 'This cell does not contain a formula.',
  auditTracePrecedents: 'Trace precedents',
  auditTraceDependents: 'Trace dependents',
  auditClearArrows: 'Clear arrows',
  auditPrecedents: 'Precedents',
  auditDependents: 'Dependents',
  auditStepsTitle: 'Step-by-step evaluation',
  auditFinalResult: 'Final result',
  auditNone: 'No references.',
  auditShowFormulas: 'Show formulas',
  flashFillLabel: 'Flash Fill',
  richTextDialogTitle: 'Cell rich text',
  richTextAddSegment: 'Add segment',
  richTextSegmentText: 'Text',
  richTextBold: 'Bold',
  richTextItalic: 'Italic',
  richTextUnderline: 'Underline',
  richTextStrike: 'Strike',
  richTextColor: 'Color',
  richTextSize: 'Size',
  richTextPreview: 'Preview',
  richTextClear: 'Reset to plain text',
  scriptsDialogTitle: 'Automation scripts',
  scriptName: 'Script name',
  scriptDescription: 'Description (optional)',
  scriptCode: 'JavaScript code (cf API)',
  scriptRun: 'Run',
  scriptSave: 'Save',
  scriptNew: 'New script',
  scriptSavedList: 'Scripts saved in workbook',
  scriptOutput: 'Execution console',
  scriptTemplates: 'Ready-to-use templates',
  scriptTemplateSummary: 'Auto summary',
  scriptTemplateNormalize: 'Normalize headers',
  queryCalcColName: 'Calculated column (optional)',
  queryCalcColExpr: 'Formula (e.g. [Price] * [Qty])',
  queryGroupByCol: 'Group by column (optional)',
  queryGroupAggCol: 'Column to aggregate',
  queryGroupAggFn: 'Aggregation',
  queryPreviewTitle: 'Loaded data preview',
  solverSaveModel: 'Save model',
  solverLoadModel: 'Load model',
  solverCreateReport: 'Generate report',
  cfKindIconSet: 'Icon sets',
  cfIconSetPreset: 'Icon style',
  cfIconSetTraffic: 'Traffic lights (3)',
  cfIconSetArrows3: 'Arrows (3)',
  cfIconSetFlags3: 'Flags (3)',
  cfIconSetStars3: 'Stars (3)',
  cfIconSetArrows4: 'Arrows (4)',
  cfIconSetRating5: 'Rating bars (5)',
  cfIconReverse: 'Reverse icon order',
  cfIconShowValue: 'Show cell value beside icon',
  protectionTitle: 'Sheet protection',
  protectionActiveBadge: 'Sheet protected',
  protectionPassword: 'Password (optional)',
  protectionPasswordHint: 'Used to unprotect this worksheet in CellForge and Excel.',
  protectionAllowSort: 'Allow sorting',
  protectionAllowAutoFilter: 'Allow AutoFilter',
  protectionAllowFormatCells: 'Allow formatting cells',
  protectionAllowInsertRows: 'Allow inserting rows',
  protectionAllowDeleteRows: 'Allow deleting rows',
  protectionAllowPivot: 'Allow PivotTables',
  protectionEnable: 'Protect sheet',
  protectionDisable: 'Unprotect sheet',
  protectionUnlockCells: 'Unlock selection',
  protectionLockCells: 'Lock selection',
  protectionWrongPassword: 'Incorrect password for this worksheet.',
  protectionBlockedNotice: 'Cell is locked: unprotect the sheet or unlock the cell before editing.',
  passwordOpenTitle: 'Password-protected workbook',
  passwordOpenPrompt: 'Enter the password to decrypt this Excel (.xlsx) workbook.',
  passwordSaveTitle: 'Save with password',
  passwordSavePrompt: 'The workbook will be encrypted with AES-256 (ECMA-376 Agile), compatible with Excel and LibreOffice.',
  passwordFieldLabel: 'Password',
  passwordConfirmLabel: 'Confirm password',
  passwordMismatch: 'Passwords do not match.',
  passwordSubmitOpen: 'Unlock',
  passwordSubmitSave: 'Encrypt and save',
  passwordInvalidNotice: 'Invalid password for this workbook.',
  slicerDialogTitle: 'Pivot table slicers',
  slicerPivotSelect: 'Target pivot table',
  slicerFieldSelect: 'Field to filter',
  slicerNameLabel: 'Slicer caption',
  slicerColumnsLabel: 'Button columns',
  slicerAdd: 'Insert slicer',
  slicerExisting: 'Slicers on this sheet',
  slicerClearFilter: 'Clear filter',
  slicerAllValues: 'Show all',
  slicerNoPivot: 'Create an editable pivot table in the workbook first.',
  pivotCalcFieldsTitle: 'Calculated fields',
  pivotCalcFieldName: 'Field name',
  pivotCalcFieldFormula: 'Formula (e.g. [Sales] - [Cost])',
  pivotCalcFieldAdd: 'Add field',
  pivotDrillDownButton: 'Show detail rows (Drill-down)',
  threadedDialogTitle: 'Threaded comments',
  threadedCellLabel: 'Cell',
  threadedAuthorLabel: 'Author',
  threadedMessageLabel: 'New comment',
  threadedStartButton: 'Start thread',
  threadedReplyPlaceholder: 'Write a reply…',
  threadedReplyButton: 'Reply',
  threadedResolve: 'Resolve',
  threadedReopen: 'Reopen',
  threadedResolvedBadge: 'Resolved',
  threadedEmpty: 'No threaded discussions on this sheet.',
  threadedEditHint: 'Click to open threaded discussion',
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
