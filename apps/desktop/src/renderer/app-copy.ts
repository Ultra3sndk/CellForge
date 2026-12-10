/**
 * What the application says, in the language its reader reads.
 *
 * The main process has its own dictionaries for what the system draws — the menu
 * and the native dialogs. This one is for what the window says: the compatibility
 * report, whose sentences used to be written inside the file layer, in French,
 * whichever language the interface was in.
 *
 * The report itself is data now (a list of feature identifiers). Rendering it
 * here is what makes the sentence translatable, and typing the dictionary as
 * `Record<ReportFeature, string>` is what stops a feature from being reported
 * without anything to say about it.
 */

import type { ReportFeature } from '@cellforge/xlsx-io';

/**
 * Locales the application ships.
 *
 * The interface package states the same two, as `GridLocale`, and this file
 * deliberately does not import it: a dictionary needs the two names, not the
 * whole component library, and the entry point of that library is a set of `.tsx`
 * files a plain Node test cannot read.
 */
export type AppLocale = 'fr' | 'en';

/** Every sentence the window says that is not part of the shell's copy. */
export interface AppCopy {
  /** One sentence per feature a compatibility report can name. */
  reportLosses: Record<ReportFeature, string>;
  /** Shown when the interface runs outside the application, with no file access. */
  noFileAccess: string;
  /**
   * Shown when a save leaves a macro workbook alone and writes a copy instead.
   *
   * The macros are announced as dropped either way; what this says is that the
   * file they came from is still there.
   */
  macroWorkbookKept: string;
  /** Shown after a CSV file has been imported into a new workbook. */
  csvImportedNotice(name: string, count: number): string;
  /** Shown after a PDF export succeeds. */
  pdfExportedNotice(name: string, pages: number): string;
  /** Shown after page setup is saved to the active sheet. */
  pageSetupSavedNotice: string;
  /** Shown after Goal Seek or Solver applies a solution. */
  analysisAppliedNotice: string;
  /** Shown after one or more queries refresh. */
  queriesRefreshedNotice(refreshed: number, failed: number): string;
  /** Shown after an external link cache is refreshed. */
  externalLinkRefreshedNotice(name: string, updatedCells: number): string;
  /** Shown after removing duplicate rows. */
  duplicatesRemovedNotice(removed: number): string;
  /** Shown after splitting text into columns. */
  textToColsNotice(rows: number, cols: number): string;
  /** Shown after freezing or unfreezing panes. */
  panesUpdatedNotice: string;
  /** Shown when data validation rejects a value. */
  validationRejectedNotice(reason: string): string;
  /** Shown after Flash Fill executes on a column. */
  flashFillNotice(filled: number): string;
  /** Shown after toggling Show Formulas mode on the active sheet. */
  showFormulasNotice(enabled: boolean): string;
  /** Shown when Solver model parameters are persisted as hidden defined names. */
  solverModelSavedNotice: string;
  /** Shown when Solver model parameters are restored from hidden defined names. */
  solverModelLoadedNotice: string;
  /** Shown when a Solver Answer & Sensitivity report sheet is generated. */
  solverReportCreatedNotice(sheetName: string): string;
  /** Shown after running an automation script. */
  scriptExecutedNotice(name: string, ops: number): string;
  /** Short label shown on the update badge when a newer release exists. */
  updateAvailableLabel(version: string): string;
  /** Tooltip when a newer release is available. */
  updateAvailableTitle(version: string): string;
  /** Short label shown while installing an update. */
  updateInstallingLabel: string;
  /** Tooltip while downloading and installing an update. */
  updateInstallingTitle(version: string): string;
  /** Tooltip while checking for updates. */
  updateCheckingTitle: string;
  /** Tooltip when the installed version is already up to date. */
  updateUpToDateTitle(version: string): string;
  /** Tooltip when an update check fails. */
  updateFailedTitle(detail: string): string;
  /** Default tooltip on the version badge. */
  updateIdleTitle(version: string): string;
  /** Shown after enabling or disabling worksheet protection. */
  sheetProtectedNotice(protectedNow: boolean): string;
  /** Shown after saving an AES-256 password-encrypted `.xlsx`. */
  encryptedSavedNotice(name: string): string;
  /** Shown after creating a pivot drill-down details worksheet. */
  pivotDrillDownNotice(sheetName: string): string;
  /** Shown after inserting a pivot slicer card. */
  slicerAddedNotice(name: string): string;
}

const FRENCH: AppCopy = {
  reportLosses: {
    charts: 'Les graphiques sont lus et réécrits (DrawingML) ; les types non supportés sont conservés à l’identique.',
    pivotTables:
      'Les tableaux croisés dynamiques sont lus et réécrits (pivotTable / pivotCache) ; les tables importées non remodelables sont conservées à l’identique.',
    images:
      'Les images insérées ici sont lues et réécrites ; celles d’un autre outil sont conservées à l’identique.',
    macros:
      'Les macros VBA ne sont pas conservées : elles demandent un classeur qui se déclare « macro-enabled », ce que cette version n’écrit pas.',
    tables:
      'Les tableaux structurés créés ici sont lus et réécrits ; ceux d’un autre outil sont conservés à l’identique.',
    comments:
      'Les notes créées ici sont lues et réécrites ; les commentaires d’un autre outil, fils de discussion compris, sont conservés à l’identique.',
    externalLinks:
      'Les liaisons vers d’autres classeurs sont conservées avec leurs valeurs en cache ; elles ne sont actualisées que sur demande.',
    queries:
      'Les requêtes d’import (CSV, JSON, web) créées ici sont enregistrées dans le fichier ; les requêtes Power Query d’Excel sont conservées à l’identique, non éditables ici.',
    drawings:
      'Les formes simples créées ici sont lues et réécrites ; les autres formes et zones de texte sont conservées à l’identique.',
    conditionalFormatting:
      'Les règles de mise en forme conditionnelle créées ici sont lues et réécrites ; celles d’un autre outil sont conservées à l’identique.',
    dataValidation:
      'Les listes déroulantes et règles de validation créées ici sont lues et réécrites ; celles d’un autre outil sont conservées à l’identique.',
    sheetProtection:
      'La protection de feuille créée ici est éditable et réécrite ; celle d’un autre outil est conservée à l’identique.',
    cells: 'Valeurs, textes, booléens et erreurs.',
    formulas: 'Formules et formules matricielles.',
    numberFormats: 'Formats numériques standards et personnalisés.',
    cellStyles: 'Polices, gras, italique, souligné, barré, remplissages unis et alignements courants.',
    layout: 'Fusions, largeurs, hauteurs, lignes et colonnes masquées, volets figés.',
    definedNames: 'Noms définis et visibilité des feuilles.',
    fontAttributes: 'Un effet de texte ancien (contour, ombre, condensé, étendu) est abandonné ; soulignements, exposants et indices sont conservés.',
    themeColors: 'Une couleur qui désigne un emplacement de thème ou de palette introuvable est ramenée à la couleur par défaut.',
    gradientFills: 'Un remplissage dégradé sans aucun arrêt de couleur est ramené à un aplat.',
    fontDecoration: 'L’italique, le souligné et le barré n’ont pas pu être réécrits dans ce fichier.',
    sheetStructure:
      'Les colonnes, les regroupements ou les dimensions par défaut n’ont pas pu être réécrits dans ce fichier.',
    preservedParts:
      'La mise en forme conditionnelle, la validation de données ou la protection n’ont pas pu être réécrites dans ce fichier.',
    differentialStyles: 'Les formats qu’une règle de mise en forme conditionnelle nomme n’ont pas pu être réécrits.',
    tabColor: 'La couleur d’onglet n’a pas pu être réécrite dans ce fichier.',
    defaultFormats:
      'Le format par défaut d’une ligne ou d’une colonne n’est pas conservé : les cellules qui n’ont pas de format à elles s’afficheront sans lui après un enregistrement.',
    calcChain:
      'La chaîne de calcul n’est pas recopiée : c’est un cache qui devient faux dès qu’une cellule change, et qu’Excel reconstruit à l’ouverture.',
    strictNamespaces:
      'Ce classeur est écrit dans le format strict (ISO 29500) : l’enregistrement écrit le format de transition, que tous les lecteurs acceptent, et les espaces de noms changent avec lui.',
    richText:
      'Les segments de texte riche standard (gras, italique, souligné, barré, couleur RGB, taille, police) sont conservés ; un attribut de segment avancé (jeu de caractères, phonétique ou couleur de thème) ne peut pas être réécrit.',
  },
  noFileAccess: "L’accès aux fichiers n’est disponible que dans l’application.",
  macroWorkbookKept:
    'Ce classeur contient des macros, que cette version ne sait pas écrire : l’enregistrement écrit une copie .xlsx et laisse le fichier d’origine intact.',
  csvImportedNotice: (name, count) =>
    `Importé depuis ${name} — ${String(count)} ${count <= 1 ? 'cellule' : 'cellules'}`,
  pdfExportedNotice: (name, pages) =>
    `PDF exporté vers ${name} (${String(pages)} ${pages <= 1 ? 'page' : 'pages'})`,
  pageSetupSavedNotice: 'Mise en page enregistrée sur la feuille active.',
  analysisAppliedNotice: 'Résultat appliqué au classeur.',
  queriesRefreshedNotice: (refreshed, failed) =>
    failed === 0
      ? `${String(refreshed)} ${refreshed <= 1 ? 'requête actualisée' : 'requêtes actualisées'}`
      : `${String(refreshed)} actualisée(s), ${String(failed)} en échec`,
  externalLinkRefreshedNotice: (name, updatedCells) =>
    `Liaison actualisée depuis ${name} (${String(updatedCells)} ${updatedCells <= 1 ? 'cellule mise à jour' : 'cellules mises à jour'})`,
  duplicatesRemovedNotice: (removed) =>
    removed === 0
      ? 'Aucun doublon détecté dans la plage sélectionnée.'
      : `${String(removed)} ${removed === 1 ? 'ligne en double supprimée' : 'lignes en double supprimées'}.`,
  textToColsNotice: (rows, cols) =>
    `${String(rows)} ${rows <= 1 ? 'ligne découpée' : 'lignes découpées'} sur ${String(cols)} ${cols <= 1 ? 'colonne' : 'colonnes'}.`,
  panesUpdatedNotice: 'Volets de la feuille mis à jour.',
  validationRejectedNotice: (reason) => `Saisie refusée par la validation : ${reason}`,
  flashFillNotice: (filled) =>
    filled === 0
      ? 'Remplissage instantané : aucun motif détecté à partir des exemples.'
      : `Remplissage instantané : ${String(filled)} ${filled === 1 ? 'cellule complétée' : 'cellules complétées'}.`,
  showFormulasNotice: (enabled) =>
    enabled ? 'Affichage des formules activé sur la feuille.' : 'Affichage des valeurs calculées rétabli.',
  solverModelSavedNotice: 'Modèle du solveur enregistré dans le classeur (noms définis solver_*).',
  solverModelLoadedNotice: 'Modèle du solveur restauré depuis la feuille active.',
  solverReportCreatedNotice: (sheetName) => `Rapport de réponse généré sur la feuille « ${sheetName} ».`,
  scriptExecutedNotice: (name, ops) =>
    `Script « ${name} » exécuté (${String(ops)} ${ops <= 1 ? 'opération' : 'opérations'}).`,
  updateAvailableLabel: (version) => `MAJ v${version}`,
  updateAvailableTitle: (version) =>
    `Nouvelle version ${version} disponible — cliquer pour installer et relancer`,
  updateInstallingLabel: 'Installation…',
  updateInstallingTitle: (version) => `Téléchargement et installation de CellForge ${version}…`,
  updateCheckingTitle: 'Vérification des mises à jour en cours…',
  updateUpToDateTitle: (version) => `CellForge ${version} est à jour — cliquer pour revérifier`,
  updateFailedTitle: (detail) => `Vérification indisponible (${detail}) — cliquer pour réessayer`,
  updateIdleTitle: (version) => `CellForge ${version} — cliquer pour vérifier les mises à jour`,
  sheetProtectedNotice: (protectedNow) =>
    protectedNow ? 'Protection de la feuille activée.' : 'Protection de la feuille désactivée.',
  encryptedSavedNotice: (name) => `Classeur chiffré (AES-256) enregistré sous ${name}.`,
  pivotDrillDownNotice: (sheetName) => `Lignes détaillées extraites dans la feuille « ${sheetName} ».`,
  slicerAddedNotice: (name) => `Segment « ${name} » ajouté à la feuille.`,
};

const ENGLISH: AppCopy = {
  reportLosses: {
    charts: 'Charts are read and rewritten (DrawingML); unsupported kinds are kept byte for byte.',
    pivotTables:
      'Pivot tables are read and rewritten (pivotTable / pivotCache); imported tables that cannot be reshaped are kept byte for byte.',
    images: 'Pictures inserted here are read and rewritten; those from another tool are kept byte for byte.',
    macros:
      'VBA macros are not kept: they need a workbook that declares itself macro-enabled, which this version does not write.',
    tables:
      'Structured tables created here are read and rewritten; those written by another tool are kept byte for byte.',
    comments:
      'Notes created here are read and rewritten; comments written by another tool, threaded ones included, are kept byte for byte.',
    externalLinks:
      'Links to other workbooks are kept with their cached values; they are only refreshed on request.',
    queries:
      'Import queries (CSV, JSON, web) created here are saved in the file; Excel’s own Power Query queries are kept byte for byte, and cannot be edited here.',
    drawings:
      'Simple shapes created here are read and rewritten; other shapes and text boxes are kept byte for byte.',
    conditionalFormatting:
      'Conditional formatting rules created here are read and rewritten; rules written by another tool are kept byte for byte.',
    dataValidation:
      'Drop-down lists and validation rules created here are read and rewritten; rules written by another tool are kept byte for byte.',
    sheetProtection:
      'Sheet protection created here is editable and rewritten; protection from another tool is kept byte for byte.',
    cells: 'Values, text, booleans, and errors.',
    formulas: 'Formulas and array formulas.',
    numberFormats: 'Standard and custom number formats.',
    cellStyles: 'Fonts, bold, italic, underline, strike, solid fills, and common alignments.',
    layout: 'Merges, widths, heights, hidden rows and columns, and frozen panes.',
    definedNames: 'Defined names and sheet visibility.',
    fontAttributes: 'An old text effect (outline, shadow, condense, extend) is dropped; underlines, superscripts and subscripts are kept.',
    themeColors: 'A colour naming a theme or palette slot that cannot be found is reduced to the default colour.',
    gradientFills: 'A gradient fill with no colour stop is reduced to a flat colour.',
    fontDecoration: 'Italic, underline, and strike could not be rewritten in this file.',
    sheetStructure: 'Columns, grouping, or default dimensions could not be rewritten in this file.',
    preservedParts: 'Conditional formatting, data validation, or protection could not be rewritten in this file.',
    differentialStyles: 'The formats a conditional formatting rule names could not be rewritten.',
    tabColor: 'The tab colour could not be rewritten in this file.',
    defaultFormats:
      'The default format of a row or a column is not kept: cells without a format of their own are shown without it after a save.',
    calcChain:
      'The calculation chain is not copied: it is a cache that any cell change makes wrong, and Excel rebuilds it on load.',
    strictNamespaces:
      'This workbook is written in the strict format (ISO 29500): saving writes the transitional one, which every reader accepts, and the namespaces change with it.',
    richText:
      'Standard rich-text runs (bold, italic, underline, strike, RGB colour, size, font) are preserved; an advanced run attribute (charset, phonetic run, or theme colour) cannot be rewritten.',
  },
  noFileAccess: 'File access is only available in the application.',
  macroWorkbookKept:
    'This workbook holds macros, which this version cannot write: saving writes a .xlsx copy and leaves the original file untouched.',
  csvImportedNotice: (name, count) =>
    `Imported from ${name} — ${String(count)} ${count === 1 ? 'cell' : 'cells'}`,
  pdfExportedNotice: (name, pages) =>
    `PDF exported to ${name} (${String(pages)} ${pages === 1 ? 'page' : 'pages'})`,
  pageSetupSavedNotice: 'Page setup saved on the active sheet.',
  analysisAppliedNotice: 'Result applied to the workbook.',
  queriesRefreshedNotice: (refreshed, failed) =>
    failed === 0
      ? `${String(refreshed)} ${refreshed === 1 ? 'query refreshed' : 'queries refreshed'}`
      : `${String(refreshed)} refreshed, ${String(failed)} failed`,
  externalLinkRefreshedNotice: (name, updatedCells) =>
    `Link refreshed from ${name} (${String(updatedCells)} ${updatedCells === 1 ? 'cell updated' : 'cells updated'})`,
  duplicatesRemovedNotice: (removed) =>
    removed === 0
      ? 'No duplicate rows found in the selected range.'
      : `${String(removed)} duplicate ${removed === 1 ? 'row removed' : 'rows removed'}.`,
  textToColsNotice: (rows, cols) =>
    `${String(rows)} ${rows === 1 ? 'row split' : 'rows split'} into ${String(cols)} ${cols === 1 ? 'column' : 'columns'}.`,
  panesUpdatedNotice: 'Worksheet panes updated.',
  validationRejectedNotice: (reason) => `Input rejected by validation rule: ${reason}`,
  flashFillNotice: (filled) =>
    filled === 0
      ? 'Flash Fill: no pattern inferred from the current examples.'
      : `Flash Fill completed ${String(filled)} ${filled === 1 ? 'cell' : 'cells'}.`,
  showFormulasNotice: (enabled) =>
    enabled ? 'Show formulas enabled on this sheet.' : 'Calculated values view restored.',
  solverModelSavedNotice: 'Solver model saved in workbook (solver_* defined names).',
  solverModelLoadedNotice: 'Solver model loaded from the active sheet.',
  solverReportCreatedNotice: (sheetName) => `Answer & sensitivity report created on sheet "${sheetName}".`,
  scriptExecutedNotice: (name, ops) =>
    `Script "${name}" executed (${String(ops)} ${ops === 1 ? 'operation' : 'operations'}).`,
  updateAvailableLabel: (version) => `Update v${version}`,
  updateAvailableTitle: (version) =>
    `New version ${version} available — click to install and relaunch`,
  updateInstallingLabel: 'Installing…',
  updateInstallingTitle: (version) => `Downloading and installing CellForge ${version}…`,
  updateCheckingTitle: 'Checking for updates…',
  updateUpToDateTitle: (version) => `CellForge ${version} is up to date — click to check again`,
  updateFailedTitle: (detail) => `Update check unavailable (${detail}) — click to retry`,
  updateIdleTitle: (version) => `CellForge ${version} — click to check for updates`,
  sheetProtectedNotice: (protectedNow) =>
    protectedNow ? 'Worksheet protection enabled.' : 'Worksheet protection removed.',
  encryptedSavedNotice: (name) => `Encrypted workbook (AES-256) saved to ${name}.`,
  pivotDrillDownNotice: (sheetName) => `Detail rows extracted to sheet "${sheetName}".`,
  slicerAddedNotice: (name) => `Slicer "${name}" added to worksheet.`,
};

const DICTIONARIES: Record<AppLocale, AppCopy> = { fr: FRENCH, en: ENGLISH };

/**
 * Returns the copy for a locale.
 *
 * @param locale Locale of the interface.
 * @returns Its dictionary.
 */
export function appCopyFor(locale: AppLocale): AppCopy {
  return DICTIONARIES[locale];
}
