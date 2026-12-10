# Format des données — CellForge

> Mis à jour le 10/12/2026. Contrat des formats de fichiers, des structures internes du modèle,
> du stockage local et des protocoles IPC/moteur. Voir [ARCHITECTURE](ARCHITECTURE.md),
> [COMPATIBILITY](COMPATIBILITY.md), [EXPLOITATION](EXPLOITATION.md),
> [UTILISATION](UTILISATION.md) et [TESTS](TESTS.md).

## Résumé

CellForge lit et écrit des classeurs **OOXML `.xlsx`** (y compris les classeurs **chiffrés par mot de passe ECMA-376** sur conteneur OLE2/CFB : lecture et écriture **Agile Encryption AES-256-CBC + SHA-512 + HMAC-SHA512** à 100 000 itérations, et lecture **Standard Encryption AES-128-ECB + SHA-1**, ainsi que la lecture `.xlsm` enregistrée en copie `.xlsx`) au travers d'un modèle documentaire interne sans dépendance (`WorkbookModel`), importe et exporte du **CSV**, échange via le **presse-papiers** (TSV + HTML Excel), génère des **PDF 1.4** (`workbookToPdf`), et persiste localement deux fichiers JSON dans le répertoire utilisateur Electron (`preferences.json` et `recovery/recovery.json`). L'application n'expose aucune API HTTP réseau et n'utilise aucune base de données externe.

## 1. Format externe principal : classeur OOXML (`.xlsx`)

### Pipeline hybride et dialectes

- **Standard cible** : ECMA-376 / ISO 29500-1 **Transitional** (archive ZIP contenant `[Content_Types].xml`, `_rels/.rels`, `docProps/core.xml`, `xl/workbook.xml`, `xl/styles.xml`, `xl/sharedStrings.xml`, `xl/worksheets/sheetN.xml`, etc.).
- **Classeurs Strict (`purl.oclc.org`)** : lus sans erreur puis enregistrés en format Transitional ; la conversion des espaces de noms est déclarée dans le rapport (`strictNamespaces`).
- **Recalcul garanti** : `<calcPr calcId="0" fullCalcOnLoad="1"/>` est écrit dans `xl/workbook.xml` pour que les lecteurs recalculent les formules après modification.
- **Parties exclues à la recopie** :
  - `xl/calcChain.xml` : cache invalidé par toute édition, reconstruit par Excel (signalé `calcChain`) ;
  - `xl/vbaProject.bin` : projet de macros VBA incompatible avec le type de contenu `.xlsx` (signalé `macros`) ;
  - `xl/metadata.xml` : régénéré par la couche d'écriture pour les tableaux dynamiques (`XLDAPR`, `cm="1"`).

### Estampille CellForge (fidélité sélective)

Pour éviter de dégrader des objets créés par Excel ou LibreOffice, `packages/xlsx-io/src/package-parts.ts` appose une estampille dans les parties générées par CellForge :

| Propriété | Valeur |
| --- | --- |
| URI d'extension (`CELLFORGE_EXT_URI`) | `{43656C6C-466F-7267-6500-000000000001}` |
| Espace de noms (`CELLFORGE_NS`) | `urn:cellforge:stamp:1` |
| Élément SpreadsheetML (`tables`, `comments`, `threadedComments`, `rules`, `sparklines`) | `<extLst><ext uri="{43656C6C-466F-7267-6500-000000000001}" xmlns:cf="urn:cellforge:stamp:1"><cf:stamp/></ext></extLst>` |
| Extension protection de feuille (`PROTECTION_EXT_URI`) | `<ext uri="{43656C6C-466F-7267-6500-000000000005}" xmlns:cf="urn:cellforge:protection:1"><cf:sheetProtectionStamped/></ext>` |
| Élément DrawingML (`cNvPr` des images et formes) | `<a:extLst><a:ext uri="{43656C6C-466F-7267-6500-000000000001}"><cf:stamp xmlns:cf="urn:cellforge:stamp:1"/></a:ext></a:extLst>` |

Une partie n'est remontée dans `WorkbookModel` que si elle porte cette estampille **et** se resérialise à l'octet près ; toute autre partie reste dans `preservedParts` et repart inchangée avec ses relations (`cfpN` / `cfwN`) et types de contenu.

### Parties XML personnalisées (`customXml/itemN.xml`) : requêtes et scripts

Les requêtes d'import (`packages/xlsx-io/src/queries.ts`) et les scripts d'automatisation (`packages/xlsx-io/src/scripts.ts`) sont stockés séparément du `DataMashup` d'Excel dans des parties standard OOXML `customXml` :

- **Requêtes (`urn:cellforge:queries:1`, `ds:itemID="{43656C6C-466F-7267-6500-000000000002}"`, relation `cfqN`)** : `<cellforgeQueries xmlns="urn:cellforge:queries:1" version="1">...</cellforgeQueries>` contenant le JSON échappé XML de `QueryModel[]` (formats `csv`, `json`, `html` ; étapes incluant `addColumn`, `groupBy`, `mergeQuery`, `appendQuery`).
- **Scripts d'automatisation (`urn:cellforge:scripts:1`, `ds:itemID="{43656C6C-466F-7267-6500-000000000003}"`, relation `cfsN`)** : `<cellforgeScripts xmlns="urn:cellforge:scripts:1" version="1">...</cellforgeScripts>` contenant le JSON échappé XML de `AutomationScriptModel[]`.
- **Segments de TCD / Slicers (`urn:cellforge:slicers:1`, `ds:itemID="{43656C6C-466F-7267-6500-000000000004}"`, `packages/xlsx-io/src/slicers.ts`)** : stockage JSON typé par feuille + nom de TCD cible (re-liaison automatique sur le `pivotId` frais à la relecture), sans interférer avec les `customXml` tiers.
- **Commentaires en fil modernes (`packages/xlsx-io/src/threaded-comments.ts`)** : `xl/threadedComments/threadedCommentN.xml` + `xl/persons/person.xml` (espace de noms `http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments`, relations `threadedComment` et `person`) avec estampille CellForge ; les fils Excel tiers sans estampille restent recopiés à l'octet près.
- **Champs calculés de TCD (`packages/xlsx-io/src/pivots.ts`)** : éléments `<cacheField name="..." formula="..." databaseField="0"/>` dans `xl/pivotCache/pivotCacheDefinitionN.xml` et champs de valeurs associés.
- **Chiffrement ECMA-376 (`packages/xlsx-io/src/encryption.ts` & `hash.ts`)** : détection d'en-tête OLE2/CFB (`D0 CF 11 E0 A1 B1 1A E1`), flux `EncryptionInfo` + `EncryptedPackage`, chiffrement Agile AES-256-CBC + SHA-512 + HMAC-SHA512 (100 000 tours) via WebCrypto + SHA pur TypeScript (zéro `node:*`), et déchiffrement Agile & Standard AES-128-ECB.
- **Sparklines (`packages/xlsx-io/src/sparklines.ts`)** : `<x14:sparklineGroups>` dans `<extLst>` de la feuille (URI `{05C60535-1F16-4fd2-B633-F4F36F0B64E0}`) accompagné de l'estampille CellForge.
- **Texte riche en cellule (`packages/xlsx-io/src/rich-text.ts`)** : segments `<si><r><rPr>...</rPr><t>...</t></r></si>` dans `xl/sharedStrings.xml` (relecture également des chaînes en ligne `<is><r>`).
- **Modèles Solveur (`packages/engine/src/solver/workbook-solver.ts`)** : noms définis masqués de portée feuille compatibles Excel (`solver_opt`, `solver_adj`, `solver_typ`, `solver_val`, `solver_neg`, `solver_eng`, `solver_num`, `solver_lhsN`, `solver_relN`, `solver_rhsN`).

Exemple du JSON contenu dans `customXml/itemN.xml` :

```json
[
  {
    "name": "Ventes_2026",
    "source": {
      "kind": "file",
      "location": "ventes.csv",
      "format": "csv",
      "delimiter": ";",
      "headers": true
    },
    "steps": [
      {
        "kind": "filterRows",
        "column": "Statut",
        "op": "eq",
        "value": "Paye",
        "caseSensitive": false
      },
      {
        "kind": "changeType",
        "column": "Montant",
        "to": "number"
      },
      {
        "kind": "sortRows",
        "column": "Montant",
        "descending": true
      }
    ],
    "load": {
      "sheet": "Ventes",
      "anchor": "A1",
      "header": true
    },
    "loaded": {
      "sheet": "Ventes",
      "range": "A1:C12",
      "refreshedAt": "2026-12-01T20:00:00.000Z"
    }
  }
]
```

### Codes d'erreurs Excel et préfixes de fonctions récentes

- **Erreurs Excel** (`packages/xlsx-io/src/errors.ts`) :
  - 8 erreurs historiques traduites en codes numériques BIFF/OOXML : `#NULL!` (`0x00`), `#DIV/0!` (`0x07`), `#VALUE!` (`0x0f`), `#REF!` (`0x17`), `#NAME?` (`0x1d`), `#NUM!` (`0x24`), `#N/A` (`0x2a`), `#GETTING_DATA` (`0x2b`).
  - 6 erreurs modernes écrites littéralement dans `<c t="e">` : `#SPILL!`, `#CALC!`, `#FIELD!`, `#BLOCKED!`, `#CONNECT!`, `#UNKNOWN!`.
- **Fonctions récentes** (`packages/xlsx-io/src/formula-names.ts`) : préfixes `_xlfn.`, `_xlfn._xlws.`, `_xlpm.` et `_xlfn.ANCHORARRAY` (référence `A1#`) retirés à la lecture et réécrits à l'écriture pour les 29 fonctions reconnues (`FILTER`, `SORT`, `UNIQUE`, `SEQUENCE`, `XLOOKUP`, `XMATCH`, `LET`, `LAMBDA`, `MAP`, `REDUCE`, `SCAN`, `BYROW`, `BYCOL`, `MAKEARRAY`, `SORTBY`, `HSTACK`, `VSTACK`, `TAKE`, `DROP`, `TOCOL`, `TOROW`, `CHOOSECOLS`, `CHOOSEROWS`, `EXPAND`, `WRAPCOLS`, `WRAPROWS`, `RANDARRAY`, `ISOMITTED`, `ANCHORARRAY`).

## 2. Format interne : modèle documentaire (`@cellforge/model`)

Défini dans `packages/model/src/types.ts` (sans dépendance DOM ni Node).

### Schéma principal de `WorkbookModel`

| Champ | Type | Obligatoire | Description |
| --- | --- | --- | --- |
| `id` | `string` | Oui | Identifiant stable du classeur (survit aux clones d'annulation). |
| `sheets` | `SheetModel[]` | Oui | Feuilles dans l'ordre des onglets (au moins une feuille). |
| `styles` | `StyleTableModel` | Oui | Table `cellXfs: CellStyleModel[]` internée + `preservedElements` (dont `<dxfs>`). |
| `dateSystem` | `'1900' \| '1904'` | Oui | Époque de dates ; les dates restent des numéros de série numériques (jamais de `Date` JS ; `60` = `1900-02-29`). |
| `activeSheet` | `number` | Oui | Indice 0-based de l'onglet actif à l'ouverture. |
| `definedNames` | `DefinedNameModel[]` | Oui | Noms définis (portée classeur ou feuille via `sheetId`, y compris `_xlnm.Print_Area` et `_xlnm.Print_Titles`). |
| `props` | `DocumentPropsModel` | Oui | Propriétés de `docProps/core.xml` (titre, sujet, créateur, dernier modificateur, dates, mots-clés, description). |
| `themePalette` | `string[]` | Non | Les 12 couleurs ARGB du thème (`theme1.xml`, emplacements `0..11`). |
| `preservedParts` | `Map<string, Uint8Array>` | Oui | Entrées ZIP non régénérées conservées à l'octet près. |
| `preservedContentTypes` | `string` | Non | Contenu `[Content_Types].xml` d'origine fusionné à l'écriture. |
| `preservedWorkbookElements` | `Map<string, string[]>` | Oui | Éléments XML bruts de `xl/workbook.xml` (ex. `<pivotCaches>`, `<externalReferences>`). |
| `preservedWorkbookNamespaces` | `Record<string, string>` | Non | Déclarations `xmlns:*` de `<workbook>` conservées (ex. `xr2`). |
| `preservedWorkbookRelationships` | `PreservedRelationshipModel[]` | Non | Relations de `xl/_rels/workbook.xml.rels` à restaurer. |
| `externalLinks` | `ExternalLinkModel[]` | Non | Liaisons vers d'autres classeurs (`[1]Feuil1!A1`), noms de feuilles, cache de valeurs. |
| `queries` | `QueryModel[]` | Non | Définitions de requêtes d'import CellForge (`csv`, `json`, `html` et transformations). |
| `scripts` | `AutomationScriptModel[]` | Non | Scripts JavaScript d'automatisation isolés enregistrés dans le classeur. |

### Schéma d'une feuille (`SheetModel`) et d'une cellule (`CellModel`)

- **Stockage creux** : `SheetModel.cells` est une `Map<CellKey, CellModel>` indexée par adresse A1 en majuscules (`A1`, `BC42`).
- **Types de cellule (`CellType`)** : `n` (nombre), `s` (chaîne), `b` (booléen), `e` (erreur Excel), `d` (numéro de série de date), `z` (cellule vide mise en forme).
- **Attributs d'une cellule** : `t`, `v` (valeur), `f` (formule sans `=`), `F` (plage matricielle ou de débordement), `D` (drapeau de tableau dynamique), `z` (format numérique propre à la cellule), `s` (indice dans `styles.cellXfs`), `w` (texte affiché en cache), `l` (lien hypertexte `{ target, tooltip }`), `richText` (`RichTextRunModel[]`).
- **Structure et objets d'une feuille** : `visibility` (`visible` / `hidden` / `veryHidden`), `merges`, `panes` (volets figés), `splitPanes` (volets fractionnés), `colWidths` (caractères Excel), `rowHeights` (points), `hiddenCols`, `hiddenRows`, `rowLevels`, `colLevels`, `autoFilter`, `tabColor`, réglages de vue (`showGridLines`, `zoomScale`, `rightToLeft`, `showZeros`, `showFormulas`, `showRowColHeaders`, `viewMode`, `zoomScaleNormal`, `preservedViewAttributes`), `selections`, `charts`, `pivots` (incluant `calculatedFields`), `slicers` (`SlicerModel[]`), `tables`, `comments`, `threadedComments` (`ThreadedCommentModel[]`), `protection` (`SheetProtectionModel`), `drawings`, `conditionalFormats` (dont `iconSet` / `iconReverse` / `iconShowValue`), `dataValidations`, `sparklines`, `pageSetup`, `preservedElements`, `preservedSheetNamespaces`, `preservedRelationships`.

## 3. Rapport de compatibilité (`CompatibilityReport`)

Produit par `inventoryWorkbook`, `readWorkbook` et `writeWorkbook` (`packages/xlsx-io/src/report.ts`), le rapport est structuré en identifiants neutres (`ReportFeature`, 30 valeurs) traduits dans `apps/desktop/src/renderer/app-copy.ts`.

```json
{
  "preserved": [
    { "feature": "charts" },
    { "feature": "conditionalFormatting" },
    { "feature": "cells" },
    { "feature": "formulas" },
    { "feature": "numberFormats" },
    { "feature": "cellStyles" },
    { "feature": "layout" },
    { "feature": "definedNames" }
  ],
  "degraded": [
    { "feature": "strictNamespaces" },
    { "feature": "richText" }
  ],
  "dropped": [
    { "feature": "calcChain" },
    { "feature": "macros" }
  ],
  "parts": [
    "[Content_Types].xml",
    "xl/calcChain.xml",
    "xl/charts/chart1.xml",
    "xl/styles.xml",
    "xl/vbaProject.bin",
    "xl/workbook.xml",
    "xl/worksheets/sheet1.xml"
  ]
}
```

## 4. Formats CSV, presse-papiers et PDF

- **CSV** (`packages/xlsx-io/src/csv.ts`, `apps/desktop/src/main/files.ts`) :
  - **Entrée** : décodage UTF-8 strict (`fatal: true`) avec repli `windows-1252`, retrait du BOM `\uFEFF`, lecture optionnelle de `sep=<char>` sur la première ligne, détection du séparateur sur les 5 premières lignes parmi `,`, `;`, `\t`, `|`. Typage conservateur : nombres sans séparateur de milliers (point décimal, ou virgule décimale pour le dialecte `;`), booléens (`true`/`false`/`vrai`/`faux`), erreurs Excel ; tout le reste demeure texte.
  - **Sortie** : UTF-8 avec BOM (`\uFEFF`) pour Excel, séparateur de lignes `\r\n`, échappement RFC 4180 par guillemets doublés ; renvoie `CsvExport { text, unresolved }` listant les formules sans valeur en cache.
- **Presse-papiers** (`packages/grid-ui/src/clipboard.ts`) :
  - **Copie** : écrit à la fois `text/plain` (TSV séparé par `\t` et `\r\n`) et `text/html` (`<table><tr><td x:num="1250.5">1250,5</td></tr></table>`).
  - **Collage** : privilégie `text/html` (lit `x:fmla` pour les formules et `x:num` pour les nombres indépendants de la locale), avec repli sur `text/plain` (TSV).
- **Export PDF** (`packages/xlsx-io/src/pdf.ts`) : PDF 1.4 compressé Flate (`zlibSync`), métriques Helvetica (translittération Unicode étendue), texte, remplissages unis, mises en forme conditionnelles, barres de données et **jeux d'icônes vectoriels**, sparklines vectoriels, bordures sur les 4 côtés, graphiques vectoriels ancrés, formes vectorielles, images **JPEG** (`/Subtype /Image /Filter /DCTDecode`) et **PNG natif** (types couleur 0/2/3/4/6, profondeurs 8/16 bits, `PLTE`+`tRNS`, 5 filtres de ligne, `/Filter /FlateDecode` + canal alpha `/SMask`), quadrillage, en-têtes/pieds de page, cellules fusionnées et indicateur `####`.

## 5. Stockage local (`<userData>`)

Tous les fichiers persistés par Electron vivent sous `app.getPath('userData')` (redirigeable via `CELLFORGE_USER_DATA`) et sont écrits de façon atomique (`writeFileAtomic`).

### `<userData>/preferences.json` (`apps/desktop/src/main/preferences.ts`)

```json
{
  "recentFiles": [
    {
      "path": "/Users/utilisateur/Documents/budget.xlsx",
      "name": "budget.xlsx",
      "openedAt": "2026-12-01T19:45:00.000Z"
    }
  ],
  "windowBounds": {
    "width": 1280,
    "height": 820,
    "x": 120,
    "y": 80
  }
}
```

| Champ | Type | Obligatoire | Description |
| --- | --- | --- | --- |
| `recentFiles` | `RecentFile[]` | Oui | Liste ordonnée du plus récent au plus ancien, plafonnée à `10` entrées (`path`, `name`, `openedAt` ISO 8601). Les chemins disparus du disque sont filtrés à la lecture. |
| `windowBounds` | `WindowBounds` | Non | Dernière géométrie connue (`width`, `height`, `x`, `y`), enregistrée 500 ms après la fin d'un déplacement ou redimensionnement. |

### `<userData>/recovery/recovery.json` (`apps/desktop/src/main/recovery.ts`)

Écriture strictement en **deux temps** : d'abord les octets dans `recovery-<timestamp36>-<rand>.xlsx`, ensuite le manifeste `recovery.json` (remplacement atomique), puis suppression de l'ancienne copie.

```json
{
  "file": "recovery-m8x9k2a1-4tjvrg.xlsx",
  "name": "budget.xlsx",
  "savedAt": "2026-12-01T20:10:00.000Z",
  "documentPath": "/Users/utilisateur/Documents/budget.xlsx"
}
```

| Champ | Type | Obligatoire | Description |
| --- | --- | --- | --- |
| `file` | `string` | Oui | Nom de fichier simple sans chemin ni séparateur (`isRecoveryFileName`) situé dans `<userData>/recovery/`. |
| `name` | `string` | Oui | Nom affiché à l'utilisateur lors de la restauration. |
| `savedAt` | `string` | Oui | Horodatage ISO 8601 de la copie de secours. |
| `documentPath` | `string` | Non | Chemin d'origine si le classeur avait déjà été enregistré sur disque. |

## 6. Contrat IPC et protocole du moteur

- **Pont preload `window.cellforge`** (`apps/desktop/src/shared/ipc.cts`) : 25 canaux nommés `cellforge:*` :
  - Appels `invoke` (renderer → main) : `open-file`, `open-path`, `save-file`, `import-csv`, `export-csv`, `export-pdf`, `print-page`, `pick-image`, `pick-data-file`, `read-data-file`, `pick-workbook-bytes`, `fetch-query-url`, `recent-files`, `autosave`, `recover-document`, `discard-recovery`, `confirm-discard`, `get-update-status`, `check-updates`, `install-update`.
  - Notifications `send` (renderer → main) : `set-document-state`, `close-window`.
  - Événements poussés (main → renderer) : `command` (`MenuCommand`, 48 commandes utilisateur dont `save-encrypted`, `insert-slicer`, `threaded-comments`, `protect-sheet` et `check-updates` `Cmd/Ctrl+U`), `open-request` (chemin `.xlsx`/`.xlsm` transmis par l'OS ou une seconde instance), `update-state` (`update-status`, état en direct de l'auto-updater).
- **Protocole worker moteur** (`packages/engine/src/worker-protocol.ts`) : messages structurés `EngineRequest` (`load`, `recalc`, `evaluate`, `dispose`) et `EngineResponse` (`loaded`, `recalculated`, `evaluated`, `failed`), types de sortie autorisés `ENGINE_OUTPUT_TYPES = ['n', 's', 'b', 'e']`.

## 7. Règles de validation, versionnage et sécurité

### Règles de validation et limites numériques

| Contrôle | Module | Plafond / Règle |
| --- | --- | --- |
| Taille de charge utile IPC (binaire ou CSV) | `apps/desktop/src/main/ipc-limits.ts` | `MAX_IPC_BYTES` = `104 857 600` octets (`100 Mio`) |
| Archive ZIP compressée | `packages/xlsx-io/src/archive.ts` | `MAX_COMPRESSED_BYTES` = `80 Mio` |
| Taille totale décompressée déclarée | `packages/xlsx-io/src/archive.ts` | `MAX_UNCOMPRESSED_BYTES` = `200 Mio` |
| Taille d'une entrée ZIP décompressée | `packages/xlsx-io/src/archive.ts` | `MAX_ENTRY_BYTES` = `100 Mio` |
| Nombre d'entrées ZIP | `packages/xlsx-io/src/archive.ts` | `MAX_ZIP_ENTRIES` = `10 000` |
| Ratio d'expansion anti-zip-bomb | `packages/xlsx-io/src/archive.ts` | `MAX_COMPRESSION_RATIO` = `900×` (à partir de `1 Mio` décompressé) |
| Taille d'une partie XML analysée | `packages/xlsx-io/src/xml-text.ts` | `MAX_XML_PART_CHARS` = `32 Mio` de caractères |
| Chemins accessibles par IPC | `apps/desktop/src/main/allowed-paths.ts` | Chemin absolu requis + inscription préalable en liste blanche par le processus principal |
| Confinement de récupération | `apps/desktop/src/main/recovery.ts` | Rejet de `..`, `/`, `\`, `\0` dans `recovery.json` (`confinedRecoveryPath`) |
| URL externes | `apps/desktop/src/main/external-url.ts` | `http:`/`https:` uniquement, sans identifiants, refus de `localhost`, `*.local`, loopback, RFC 1918, link-local et IPv6 privées |
| Validation des requêtes d'import | `packages/model/src/queries.ts` | `validateQuery` : unicité du nom (insensible à la casse), source, étapes et destination valides (tout ou rien à la lecture de `customXml`) |

### Versionnage et compatibilité ascendante

- **Format applicatif** : version `1.1.1` (build `3`, `package.json`), injectée à la construction dans `__CELLFORGE_VERSION__`.
- **Schémas internes OOXML** : estampille `urn:cellforge:stamp:1`, protection `urn:cellforge:protection:1`, requêtes `urn:cellforge:queries:1` (`version="1"`), scripts `urn:cellforge:scripts:1` (`version="1"`) et segments `urn:cellforge:slicers:1` (`version="1"`). Une partie portant un espace de noms ou une version inconnue (ou une définition invalide) n'est pas interprétée et reste conservée telle quelle dans `preservedParts`.
- **Fichiers locaux** : un fichier `preferences.json` absent ou illisible revient aux valeurs par défaut sans bloquer le démarrage ; un `recovery.json` mal formé ou pointant hors dossier est ignoré.

## 8. Vecteurs de test

| Entrée | Suite de référence | Résultat attendu |
| --- | --- | --- |
| Numéro de série `60` en système `1900` | `packages/model/test/date.test.ts` | `serialToParts(60)` retourne `1900-02-29` (fidélité au bug historique d'Excel). |
| Erreur `#DIV/0!` (code `7`) et `#SPILL!` (sans code) | `packages/xlsx-io/test/round-trip.test.ts` | `#DIV/0!` converti via code `0x07`, `#SPILL!` écrit littéralement en `<c t="e">`, relus tous deux en type `e`. |
| Archive ZIP dépassant `900×` ou `200 Mio` | `packages/xlsx-io/test/archive-limits.test.ts` | Rejet avant allocation par `ArchiveLimitError`. |
| `recovery.json` avec `"file": "../secret.txt"` | `apps/desktop/test/recovery.test.ts` | Rejeté par `isRecoveryFileName` / `confinedRecoveryPath`, aucune lecture hors `recovery/`. |
| Chemin relatif ou non autorisé sur `openPath` / `saveFile` | `apps/desktop/test/allowed-paths.test.ts` | Exception `Path rejected` avant tout accès disque. |
| URL `http://127.0.0.1:8788` ou `file:///etc/passwd` | `apps/desktop/test/external-url.test.ts` | `allowedExternalUrl` retourne `undefined`, ouverture bloquée. |
| CSV encodé Windows-1252 avec accents + directive `sep=;` | `apps/desktop/test/files.test.ts`, `packages/xlsx-io/test/csv.test.ts` | Décodé sans corruption d'accents, délimiteur `;` détecté, nombres décimaux à virgule typés en `n`. |
| Partie `customXml/item1.xml` contenant un `DataMashup` Excel à côté de `urn:cellforge:queries:1` | `packages/xlsx-io/test/queries.test.ts` | `DataMashup` recopié à l'octet près ; requêtes CellForge extraites et réécrites dans une partie dédiée. |

## Références

- [Architecture](ARCHITECTURE.md)
- [Compatibilité](COMPATIBILITY.md)
- [Exploitation](EXPLOITATION.md)
- [Guide utilisateur](UTILISATION.md)
- [Tests](TESTS.md)
