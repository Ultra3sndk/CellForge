# Compatibilité

Ce document décrit **ce qui est mesuré**, pas ce qui est espéré. Chaque lecture et
chaque écriture produit un `CompatibilityReport` (`preserved`, `degraded`,
`dropped`, `parts`), affiché dans l'application avant tout enregistrement qui
perdrait quelque chose.

Le rapport est de la **donnée**, pas des phrases : il nomme les fonctions
concernées (`charts`, `macros`, `cellStyles`…) et l'interface les dit dans la
langue de son lecteur. Les messages vivaient auparavant dans la couche fichier, en
français, quelle que soit la langue de la fenêtre — un lecteur anglophone était
averti en français de ce qu'il allait perdre. Les dictionnaires sont typés
`Record<ReportFeature, string>` : une fonction signalée sans phrase à dire est une
erreur de compilation, et un test balaie les sources du produit pour refuser une
phrase accentuée hors dictionnaire.

## Aujourd'hui (phases 2 à 4 livrées, phase 5 en cours)

### Préservé à l'aller-retour

| Élément | Vérification |
| --- | --- |
| Nombres, textes, booléens | Test d'aller-retour, types conservés |
| Erreurs (`#DIV/0!`, `#N/A`, …) | Codes BIFF ⇄ littéraux testés |
| Formules, formules matricielles | `f`, `F`, drapeau de tableau dynamique |
| **Tableaux dynamiques** (`FILTER`, `SORT`, `SORTBY`, `UNIQUE`, `SEQUENCE`, `XLOOKUP`, `LET`, `LAMBDA`) et leur **débordement** | Calculés par la grille (Univer 1.6.2) et par `FormulaEngine` (`packages/engine`). L'ancre porte `D` et la plage dans `F` (sa propre cellule quand le résultat est unique), les cellules remplies portent leurs valeurs, comme Excel les enregistre : `<f t="array" ref="H1:H6">` + `cm="1"` + `xl/metadata.xml` (`XLDAPR`). `#SPILL!` quand une cellule gêne. Relevé dans la grille par `SpillSource` ; vérifié par `dynamic-arrays.test.ts`, `spill.test.ts`, `formula-spill.test.ts` et `verify_dynamic_arrays.py` (openpyxl) |
| **Noms de fonctions récentes** (`_xlfn.`, `_xlfn._xlws.`, `_xlpm.`, `_xlfn.ANCHORARRAY`) | Retirés à la lecture et ajoutés à l'écriture, **seulement pour les fonctions que le module connaît** (`FILTER`, `SORT`, `UNIQUE`, `SEQUENCE`, `XLOOKUP`, `XMATCH`, `LET`, `LAMBDA`, `MAP`, `REDUCE`, `SCAN`, `BYROW`, `BYCOL`, `MAKEARRAY`, `SORTBY`, `HSTACK`, `VSTACK`, `TAKE`, `DROP`, `TOCOL`, `TOROW`, `CHOOSECOLS`, `CHOOSEROWS`, `EXPAND`, `WRAPCOLS`, `WRAPROWS`, `RANDARRAY`, `ISOMITTED`, `ANCHORARRAY`) : tout autre nom préfixé passe tel quel. Sans le préfixe, Excel affiche `#NAME?` jusqu'à ce qu'on réédite la cellule. `A1#` est écrit `_xlfn.ANCHORARRAY(A1)` et relu `ANCHORARRAY(A1)`, forme que la grille calcule. `formula-names.test.ts` |
| **Valeur cible, Solveur et persistance `solver_*`** (exposés dans `Outils ▸ Valeur cible…` / `Solveur…`) | `packages/engine/src/solver/` : `goalSeek` / `goalSeekWorkbook` (Newton puis bissection), `solveLinearProgram` (simplexe, entiers par séparation-évaluation), `solveNonlinear` (optimum local, sans dérivées), `solveWorkbook` (mesure la linéarité du modèle puis choisit), exécutés hors thread UI dans le Web Worker (`io-worker.ts`) avec recalcul incrémental par graphe de dépendances AST (`IncrementalWorkbookCalculator`). Le modèle du Solveur peut être enregistré et rechargé dans le classeur via les noms définis masqués compatibles Excel (`solver_opt`, `solver_adj`, `solver_typ`, `solver_val`, `solver_neg`, `solver_eng`, `solver_num`, `solver_lhsN`/`solver_relN`/`solver_rhsN`) et un **Rapport de réponse et sensibilité** (`createSolverReportSheet`) peut être généré en feuille dédiée (vérifié par `verify_palier3.py`) |
| **Moteur de formules étendu (115+ fonctions) et Audit de formules** (`Outils ▸ Audit de formules…`, `Cmd/Ctrl+Shift+A`, `Affichage ▸ Afficher les formules`, `` Cmd/Ctrl+` ``) | `packages/engine/src/formula/` : 65+ fonctions supplémentaires (`IFS`, `SWITCH`, `CHOOSE`, `SUMIF`/`SUMIFS`, `COUNTIF`/`COUNTIFS`, `AVERAGEIF`/`AVERAGEIFS`, `MINIFS`/`MAXIFS`, `MEDIAN`, `STDEV.S`/`STDEV.P`, `PERCENTILE.INC`, `LARGE`, `SMALL`, `RANK.EQ`, `VLOOKUP`, `HLOOKUP`, `MATCH`, `LOOKUP`, `TAKE`, `DROP`, `TOCOL`, `TOROW`, `CHOOSECOLS`, `CHOOSEROWS`, `EXPAND`, `WRAPROWS`, `WRAPCOLS`, `TEXTSPLIT`, `TEXTBEFORE`, `TEXTAFTER`, `TEXTJOIN`, `LEFT`, `RIGHT`, `MID`, `FIND`, `SEARCH`, `SUBSTITUTE`, `REPLACE`, `REPT`, `PROPER`, `VALUE`, `TEXT`, `ROUNDUP`, `ROUNDDOWN`, `CEILING`, `FLOOR`, `MROUND`, `EXP`, `LN`, `LOG`, `LOG10`, `PRODUCT`, `XOR`, `DATE`/`YEAR`/`MONTH`/`DAY`/`EDATE`/`EOMONTH`/`WEEKDAY`/`DATEDIF`/`NETWORKDAYS`/`DAYS`, `PMT`/`FV`/`PV`/`NPV`/`IRR`/`NPER`), traçage graphique des antécédents/dépendants (`AuditLayer`), évaluation pas à pas (`evaluateFormulaSteps`) et mode « Afficher les formules » |
| **Requêtes d'import avancées** (CSV, JSON, **tables HTML web**, colonnes calculées, groupements, fusion/ajout — `Données ▸ Requêtes d’import…`) | Portées par `WorkbookModel.queries` ; définition écrite dans `customXml/itemN.xml` (JSON dans l'espace de noms `urn:cellforge:queries:1`, avec `itemPropsN.xml`, ses relations et son type de contenu) et relue seulement si **chaque** définition est valide. Prend en charge `addColumn` (expressions arithmétiques sur colonnes), `groupBy` (`sum`/`count`/`avg`/`min`/`max`), `mergeQuery` (`left`/`inner` sur requête sœur chargée), `appendQuery` et l'extraction de tables `<table>` HTML (`htmlToTable`) avec aperçu des données chargées. Les requêtes Power Query `DataMashup` d'Excel restent recopiées à l'octet près. Les téléchargements web passent par `safe-fetch.ts` (protection SSRF IP/DNS + redirections) |
| **Texte riche en cellule (`RichTextRunModel`)** (`Édition ▸ Texte riche de la cellule…`) | Porté par `CellModel.richText` (`bold`, `italic`, `underline`, `strike`, couleur `#RRGGBB`, `fontSize`, `fontName`), relu depuis `xl/sharedStrings.xml` (`<si><r>`) et les chaînes en ligne `<is><r>`, et réécrit en `<si><r>` conformes ECMA-376 (`packages/xlsx-io/src/rich-text.ts`, 3 allers-retours + vérification `openpyxl` dans `verify_palier3.py`) sans dégradation pour les segments standards. Les attributs exotiques non modélisés (`charset`, phonétique `<rPh>`, couleur de thème sur segment) restent signalés en dégradation `richText` |
| **Remplissage instantané (Flash Fill)** (`Données ▸ Remplissage instantané`, `Cmd/Ctrl+E`) | Synthèse déterministe par l'exemple (`packages/model/src/flash-fill.ts`) : casse, initiales, découpage par séparateur, extraction numérique, affixes et concaténation/réordonnancement multicolonne |
| **Scripts d'automatisation JavaScript** (`Outils ▸ Scripts d’automatisation…`) | Portés par `WorkbookModel.scripts`, persistés dans `customXml/itemN.xml` (`urn:cellforge:scripts:1`, vérifié par `verify_palier3.py`) sans interférer avec les parties `customXml` étrangères, et exécutés dans un bac à sable strict sur un clone du classeur (`packages/engine/src/scripts/runner.ts`) avec API `cf` figée, plafond d'opérations et rejet des globals dangereux |
| **Mise en page et impression** (`Fichier ▸ Mise en page et PDF…`, `Cmd/Ctrl+P`) : papier, orientation, échelle ou ajustement en pages, marges, centrage, quadrillage, en-têtes de lignes et colonnes, en-têtes et pieds, sauts de page manuels, première page | Portés par `SheetModel.pageSetup` : `printOptions`, `pageMargins`, `pageSetup`, `headerFooter`, `rowBreaks`, `colBreaks` et `pageSetUpPr` de `sheetPr` sont lus **tout ou rien** (un élément qui ne se lit pas en entier laisse le groupe recopié tel quel) puis réécrits depuis le modèle, dans l'ordre du schéma. Les attributs sans champ (`horizontalDpi`, `verticalDpi`, `copies`, `r:id` de `printerSettings`) sont gardés par nom ; un `r:id` dont la relation n'existe plus est retiré sans perdre le reste. Un saut de colonne à `max="16383"` (openpyxl) est relu comme un saut complet. `legacyDrawingHF` (images d'en-tête) reste recopié |
| **Zone d'impression et titres à répéter** | Noms définis `_xlnm.Print_Area` / `_xlnm.Print_Titles` de la feuille (`localSheetId`), manipulés par `getPrintArea`, `setPrintArea`, `getPrintTitles`, `setPrintTitles` ; renommer la feuille réécrit leur référence. Plusieurs zones donnent chacune leurs pages. Elles ne suivent pas les insertions de lignes ou de colonnes |
| **Aperçu avant impression et export PDF vectoriel** (`Fichier ▸ Mise en page et PDF…` / bouton `PDF`) | `computePrintLayout` (pages, échelle, titres, numéros, en-têtes et pieds résolus, avertissements), **aperçu visuel paginé** + impression directe (`Imprimer…`), et `workbookToPdf` (PDF 1.4 sans dépendance exécuté dans le Web Worker : texte avec translittération Unicode étendue, remplissages unis, **mises en forme conditionnelles et barres de données**, **sparklines vectoriels**, **bordures de cellules** sur les 4 côtés, **graphiques vectoriels ancrés**, **formes vectorielles** et **images JPEG embarquées** en XObject `/DCTDecode`, quadrillage, cellules fusionnées, `####`). Les images PNG/GIF/BMP sont représentées par un cadre étiqueté ; coupures de page proches de celles d'Excel ; papier personnalisé remplacé par A4 |
| Valeurs de formule sans cache | Une cellule à formule peut n'avoir aucune valeur calculée |
| Recalcul à l'ouverture | `fullCalcOnLoad` écrit dans `workbook.xml` : un résultat périmé n'est jamais affiché |
| Formats numériques (standard et personnalisé) | `z` par cellule, `numFmt` par style |
| Polices : nom, taille, gras, couleur | Test de style |
| Italique, souligné, barré | Lus et écrits par la couche OOXML maison (`ooxml.ts`) |
| **Soulignements** (simple, **double**, comptable simple et double) | `FontModel.underlineStyle` ; `theme-styles.test.ts` + relecture par openpyxl (`verify_styles.py`) |
| **Exposant et indice** (`<vertAlign>`) | `FontModel.vertAlign`, écrit à sa place dans le schéma de `<font>` ; affichés par la grille |
| **Couleurs de thème** (police, remplissage uni ou à motif, bordures) avec leur **teinte** | Gardées comme référence (`theme` 0-11 + `tint`) à côté de la valeur résolue contre le thème **du fichier** (`WorkbookModel.themePalette`, lue de `theme1.xml`). Une couleur indexée est résolue vers sa valeur |
| **Remplissages dégradés** (`<gradientFill>`, linéaire ou `path`, avec arrêts de couleur ou de thème) | `GradientFillModel` ; `theme-styles.test.ts` + relecture par openpyxl. La grille l'affiche en aplat (première couleur) mais le restitue tant que cette couleur n'est pas modifiée |
| Remplissages unis | Test de style |
| **Remplissages à motif, avec leurs deux couleurs** | `style-extras.test.ts` + relecture par openpyxl |
| **Bordures : tous les styles de trait** (`dashed`, `dotted`, `double`, `thick`, …) | `style-extras.test.ts` + relecture par openpyxl |
| **Bordure diagonale et ses deux sens** (`diagonalUp`, `diagonalDown`) | `style-extras.test.ts` + relecture par openpyxl |
| **Bordure diagonale sans direction** | Excel ne dessine la diagonale que si un sens est énoncé, et la bibliothèque abandonne l'arête dans ce cas ; un modèle peut la porter, elle est donc écrite par la couche OOXML |
| **Le format de nombre de la cellule, quand son style en énonce un autre** | Le modèle documente `z` comme le format **de la cellule** ; la bibliothèque faisait gagner celui du style, en silence. Le format de la cellule est maintenant écrit en patchant le format qu'elle désigne, avec un identifiant au-dessus des 164 réservés |
| Alignement horizontal, vertical, renvoi à la ligne | Test de style |
| **Alignements exotiques** (`justify`, `distributed`, `centerContinuous`, `fill`) | `style-extras.test.ts` + relecture par openpyxl |
| **`textRotation`, `indent`, `shrinkToFit`, `readingOrder`** | `style-extras.test.ts` + relecture par openpyxl |
| **Protection de cellule (`<protection locked hidden/>`)** | `CellStyleModel.protection` lu et écrit dans `ooxml-styles.ts`, transporté par `univer-adapter.ts` et couvert par `audit-regressions.test.ts` |
| **Format par défaut de ligne et de colonne (`<row s customFormat>`, `<col style>`)** | `SheetModel.rowStyles` et `SheetModel.colStyles` résolus et ré-internés dans `ooxml-structure.ts` / `ooxml-styles.ts` et transportés par `univer-adapter.ts` (`default-formats.test.ts`) |
| **Cellule vide portant l'un de ces styles** | Conservée : le style survit même sans contenu |
| **Le calcul des formules** | Il se fait **dans la grille**, pas à l'ouverture : Univer embarque un moteur de formules, une formule tapée ou chargée sans valeur en cache est calculée, et modifier une entrée **recalcule les formules qui en dépendent** — mesuré, et vérifié à chaque `smoke:model` : `SUM(A1:A3)` vaut 5 (le texte est ignoré), puis 15 après avoir écrit 10 dans la plage. À l'ouverture, en revanche, les valeurs en cache du fichier sont affichées telles quelles et le classeur demande à Excel un recalcul complet |
| **Erreurs modernes (`#SPILL!`, `#CALC!`, `#FIELD!`…)** | Écrites comme Excel les écrit — le texte, dans une cellule de type `e` — et relues à l'identique : notre lecteur **et** openpyxl les voient en erreur. Le contrôle dans le vrai Excel reste à faire |
| **Périmètre des noms définis** (classeur ou feuille) | `round-trip.test.ts` — le périmètre était silencieusement perdu |
| **Visibilité des feuilles** (`hidden`, `veryHidden`) | Le fichier la déclare, le lecteur l'ignorait : une feuille masquée revenait visible, et l'enregistrement suivant le rendait vrai |
| **Feuille active** (l'onglet ouvert) | Écrite dans `<bookViews activeTab>`, relue **et activée dans la grille à l'ouverture** : l'instantané dont Univer crée un classeur n'a pas de champ pour elle, si bien qu'un fichier ouvert sur le troisième onglet s'affichait sur le premier — et l'enregistrement suivant inscrivait celui-là |
| **Largeur de colonne et hauteur de ligne par défaut** | Ce sont des propriétés du document que l'interface permet de changer ; la bibliothèque n'en écrit ni n'en lit aucune |
| **Réglages de vue et de mise en page de la feuille** : quadrillage, zoom d'affichage et zoom normal, sens droite-gauche, affichage des zéros, des formules et des en-têtes, mode d'affichage (`normal`, `pageLayout`, `pageBreakPreview`) | Lus dans `<sheetViews><sheetView>` et réécrits attribut par attribut, `<sheetView>` étant **patché** et non remplacé : la bibliothèque y écrit `workbookViewId` et `tabSelected`, qui ne sont pas à nous. Aucun de ces réglages n'était connu du modèle : ils disparaissaient à chaque enregistrement sans un mot au rapport |
| **Réglages de mise en page par défaut** : largeur de base des colonnes, lignes masquées par défaut (`zeroHeight`), hauteur de ligne posée à la main (`customHeight`), bords épais (`thickTop`, `thickBottom`) | Même élément et même mécanisme côté `<sheetFormatPr>`, que la couche écrivait déjà pour les dimensions par défaut |
| **Attributs de `<sheetView>` que ce modèle ne nomme pas** (`showRuler`, `topLeftCell`, `defaultGridColor`, …) | Conservés **par nom et par valeur**, comme les éléments inconnus : le format en compte plus qu'aucune application n'en modélise, et Excel en ajoute. Un champ par attribut serait une course perdue ; les jeter serait la perte silencieuse que ce projet refuse. Un attribut que la couche écrit elle-même (`workbookViewId`, `tabSelected`) est exclu, sinon la partie porterait deux affirmations contraires |
| **Position du curseur et sélection** (`<selection activeCell sqref>`, une par volet) | Conservées **telles que le fichier les énonce**, une par volet, l'élément étant reconstruit plutôt que complété : la bibliothèque écrit de son côté une sélection vide, et deux sélections pour un même volet laisseraient un lecteur deviner quelle cellule le fichier voulait dire. Une sélection qui n'énonce ni curseur ni zone ne compte pour rien. L'application ne consigne pas son propre curseur : voir ci-dessous |
| **Volets fractionnés** (`<pane state="split">`) | Une feuille se divise de deux façons : un volet **figé** garde des lignes ou des colonnes à l'écran, un volet **fractionné** place une barre là où l'utilisateur l'a tirée. La bibliothèque ne connaît que le premier : un fractionnement était perdu sans un mot, et le modèle ne disait même pas que le fichier en avait eu un. Il est lu dans le XML, porté par le modèle, réécrit **à la place** du volet que la bibliothèque écrit — une feuille n'a qu'un volet — et gardé tel quel par la grille, qui n'en dessine aucun |
| **Tout cela, relu par un lecteur étranger** | openpyxl relit ces réglages, ces sélections et ces volets dans le classeur écrit par l'application (184 attentes au total), et le sens inverse est vérifié : openpyxl écrit, nous lisons |
| **Tableaux dynamiques** (drapeau de spill `cm`/`XLDAPR`) | Le fichier écrit était correct, mais la lecture ne résolvait pas la référence `cm` : la formule revenait comme une formule ordinaire, et l'enregistrement suivant la dégradait pour de bon |
| **Propriétés du document** : titre, sujet, créateur, dernier modificateur, mots-clés, description, date de création, date de modification | La bibliothèque en écrit **trois** et en lit quatre : un créateur, une description et un dernier modificateur étaient donc perdus à chaque enregistrement, sans un mot au rapport. `docProps/core.xml` est maintenant **patché depuis le modèle** — élément par élément, dans l'ordre du schéma, valeurs échappées — et relu par la couche brute pour les champs que la bibliothèque ignore. Ce que le modèle ne nomme pas (catégorie, révision, statut) reste exactement comme le fichier le portait |
| **Regroupements de lignes et de colonnes, y compris une ligne groupée vide** | `grouping.test.ts` + relecture par openpyxl |
| **Mise en forme conditionnelle créée dans CellForge** (12 types : `cellIs`, texte, doublons/uniques, Top N, moyenne, **barres de données**, **nuances de couleurs**) | Portée par `SheetModel.conditionalFormats` (`packages/model/src/rules.ts`), évaluée en temps réel dans le calque `SheetRulesLayer` et réécrite en ECMA-376 `<conditionalFormatting>` + `<dxfs>` avec estampille CellForge (`packages/xlsx-io/src/rules.ts`, 3 allers-retours + vérification indépendante `openpyxl` dans `verify_rules.py`). Les règles importées d'un autre outil sans estampille restent conservées à l'octet près dans `preservedElements` |
| **Validation des données créée dans CellForge** (listes déroulantes inline ou par plage, entiers, décimaux, dates, longueur de texte, formules, messages d'aide et d'alerte) | Portée par `SheetModel.dataValidations`, menu déroulant interactif dans la grille + contrôle à la saisie, écriture ECMA-376 `<dataValidations>` (avec inversion `showDropDown` conforme au standard) et relecture vérifiée par `openpyxl` (`verify_rules.py`). Les règles étrangères restent conservées à l'octet près |
| **Protection de feuille** | Reprise telle quelle : le fragment XML est conservé à l'octet près (`preserved-parts.test.ts` + relecture par openpyxl) |
| **Formats différentiels (`<dxfs>`) qu'une règle de MFC nomme** | Conservés : sans eux, une règle conservée pointerait vers un format inexistant, c'est-à-dire un fichier cassé |
| **Couleur d'onglet** | Écrite dans `<sheetPr><tabColor/></sheetPr>`, relue (`preserved-parts.test.ts`) |
| **Filtre automatique** | Écrit et relu — il était lu dans le modèle et jamais réécrit : perte silencieuse corrigée |
| **Un classeur macro enregistré** (`.xlsm`, `.xlsb`, `.xltm`, `.xlam`) | Les macros ne sont pas conservées, et l'enregistrement **n'écrase plus** le fichier d'origine : il écrit une copie `.xlsx` et le dit. Avant, ⌘S remplaçait le classeur et les macros disparaissaient — annoncé, mais après coup, et sans retour possible |
| **Graphiques DrawingML éditables** (histogramme/colonnes, barres, lignes, secteurs, anneau, aires, nuage de points, **radar** simple ou rempli, **bulles** avec `bubbleSize`, **surface**, **graphiques combinés colonnes + ligne à axe secondaire** créés dans CellForge) | Lus depuis le dessin de la feuille, portés par `SheetModel.charts` (incluant `grouping` `clustered`/`stacked`/`percentStacked`, `showDataLabels`, `trendline` linéaire OLS, titres d'axes X/Y, bornes min/max et échelle logarithmique), affichés et modifiés dans la grille (`ChartDialog`, `chart-svg.tsx`), rendus en PDF vectoriel et réécrits en `xl/charts/chartN.xml` + ancre dans le drawing. Vérifiés par aller-retour, openpyxl (`verify_charts.py`, `verify_sparklines.py`) et LibreOffice headless |
| **Sparklines (mini-graphiques en cellule)** (`Insertion ▸ Graphique sparkline…`) | Portés par `SheetModel.sparklines` (`line`, `column`, `winLoss` avec couleurs, négatifs et marqueurs), rendus en SVG dans la grille (`CommentsSparklinesLayer`) et dans l'export PDF, et écrits en Excel 2010+ `<x14:sparklineGroups>` avec estampille CellForge (`packages/xlsx-io/src/sparklines.ts`, 3 allers-retours + vérification `verify_sparklines.py`). Les sparklines Excel étrangers sans estampille restent conservés à l'octet près |
| **Variantes 3D** (colonnes, barres, lignes, aires, secteurs, surface) | `ChartModel.view3D` (`rotX`, `rotY`, `hPercent`, `depthPercent`, `rAngAx`, `perspective`) : sa présence fait écrire `bar3DChart`, `line3DChart`, `area3DChart`, `pie3DChart` ou `surface3DChart` avec `<c:view3D>` et, pour ligne/aire/surface, l'axe de séries `serAx` ; un tracé 3D sans `view3D` reçoit la caméra par défaut d'Excel. Rendu dans la grille en projection oblique (colonnes, barres, lignes, aires), ellipse épaissie (secteurs) ou maillage isométrique (surface) — une **approximation** de la caméra, pas un moteur 3D : l'angle `rotY` ne fait pas tourner le tracé. Pas de variante 3D pour anneau, nuage de points, radar ni bulles (Excel n'en a pas) |
| **Graphiques d'un type non supporté** (boursier, secteur de secteur / barre de secteur, **graphiques combinés** qui mêlent plusieurs éléments de tracé, …) | Conservés **à l'octet près** (`ChartModel.rawXml`) et réécrits tels quels ; affichés comme objet non éditable. Un graphique combiné (barres + lignes, axe secondaire) n'est plus ramené au premier tracé : il reste brut plutôt que de perdre des séries |
| **Tableaux croisés dynamiques éditables** | Création depuis une plage (`createPivotTable`), volet latéral interactif (`PivotSidePanel`, `Affichage ▸ Volet Tableau croisé…`), champs lignes / colonnes / valeurs / filtres de rapport avec sélection de valeurs (`pageFilterValues`), regroupements numériques par pas et par année/mois (`rowGrouping`), agrégations (`sum`, `count`, `average`, `max`, `min`, …), `refreshPivot` qui matérialise la grille, lecture et écriture de `xl/pivotTables/` + `xl/pivotCache/`. Vérifiés par `packages/xlsx-io/test/pivots.test.ts`, `verify_pivots.py` (openpyxl) et `tools/libreoffice/test/pivots.test.ts` |
| **Tableaux croisés importés non remodelables** | Conservés **à l'octet près** (`PivotTableModel.rawXml` + cache) et réécrits tels quels |
| **Tableaux structurés créés dans CellForge** | Portés par `SheetModel.tables` (`createTable` / `insertTable`), écrits en `xl/tables/tableN.xml` avec relation, type de contenu et `<tableParts>` placé à sa position du schéma. Ligne d'en-tête, ligne de total (`SUBTOTAL`), style, filtre. Les cellules d'en-tête suivent les noms de colonnes (Excel répare un fichier où ils diffèrent). Vérifiés par `packages/xlsx-io/test/tables.test.ts` et `verify_tables.py` (openpyxl) |
| **Tableaux structurés d'un autre outil** | Conservés **à l'octet près** : seule une partie portant l'estampille CellForge (`extLst` à l'URI `{43656C6C-…0001}`) **et** identique à sa propre resérialisation est remontée dans le modèle. Un tableau enrichi par Excel (tri, colonne calculée…) repasse donc par le chemin d'origine. À l'écriture, un nouveau tableau qui recouvre un tableau conservé est omis et signalé ; un nom déjà pris est suffixé |
| **Notes (commentaires) créées dans CellForge** | Portées par `SheetModel.comments` (texte brut, auteur, visibilité, taille de la boîte), écrites en `xl/commentsN.xml` + `xl/drawings/vmlDrawingN.vml` + `<legacyDrawing>` à sa position du schéma, avec un bloc d'identifiants de formes propre à chaque feuille. Vérifiées par `packages/xlsx-io/test/comments.test.ts` et `verify_comments.py` (openpyxl) |
| **Commentaires d'un autre outil** (notes à texte riche, fils de discussion) | Conservés **à l'octet près**. Seule une partie estampillée CellForge, identique à sa resérialisation, et dont le dessin ne contient que des notes, est remontée. Une note ajoutée sur une feuille qui porte déjà des commentaires conservés est **fusionnée** dans cette partie (auteur ajouté si besoin, la note d'une même cellule est remplacée, identifiants de formes uniques) ; si la partie conservée n'a pas la structure attendue, la note n'est pas écrite et le rapport le dit. Les commentaires conservés ne sont pas listés dans le modèle : ils ne sont ni éditables ni supprimables ici |
| **Images et formes simples créées dans CellForge** | Portées par `SheetModel.drawings` : image (PNG, JPEG, GIF, BMP — format lu dans les octets, pas dans l'extension) ou forme prédéfinie (rectangle, rectangle arrondi, ellipse, triangle, losange, quatre flèches, étoile à 5 branches) avec fond, contour, épaisseur et texte. Écrites dans `xl/drawings/drawingN.xml` **à la suite des graphiques** de la feuille, médias dans `xl/media/imageN.ext` (une partie par image distincte), ids `cNvPr` uniques par dessin. Vérifiées par `packages/xlsx-io/test/drawings.test.ts` et `verify_drawings.py` (openpyxl + lecture du paquet) |
| **Images, formes et dessins d'un autre outil** (groupes, connecteurs, SmartArt, images retouchées, contrôles) | Conservés **à l'octet près**, ancrage par ancrage, avec leurs médias et leurs relations. Seul un ancrage estampillé CellForge (sur `cNvPr`) et identique à sa resérialisation est remonté ; un ancrage estampillé puis retouché ailleurs reste donc conservé. Nos objets s'ajoutent à la suite d'un dessin conservé sans le modifier ; si ce dessin est illisible, ils ne sont pas écrits et le rapport le dit. Ces objets ne sont ni listés ni éditables ici |
| **Liens hypertexte** (`Insertion ▸ Lien hypertexte…`, `Cmd/Ctrl+K`) | Éditables, créables et supprimables (cibles `https://`, `http://`, `mailto:` ou ancres internes `#Feuille!A1`), avec puce d'ouverture directe sur la cellule active et aller-retour OOXML complet |
| **Liaisons vers d'autres classeurs** (liens ordinaires vers un classeur) | Portées par `WorkbookModel.externalLinks` : cible, noms de feuilles, valeurs en cache (nombre, texte, booléen, erreur), noms définis du classeur lié. Écrites en `xl/externalLinks/externalLinkN.xml` + relation `externalLinkPath` + `<externalReferences>` placé entre `sheets` et `definedNames`. Un lien non modifié est réécrit **comme le fichier le portait** (extensions et attributs inconnus compris) ; un lien modifié est régénéré, et les extensions qu'il portait sont alors perdues. Actualisation des valeurs par `refreshExternalLinks` quand le fichier cible est disponible : seules les formules réduites à une référence reçoivent la nouvelle valeur, les autres gardent leur résultat stocké jusqu'au recalcul à l'ouverture. Vérifiées par `packages/model/test/external-links.test.ts`, `packages/xlsx-io/test/external-links.test.ts` et `verify_links.py` (openpyxl) |
| **Liaisons DDE / OLE, ou classeur dont un lien n'est pas ordinaire** | **Tous** les liens restent recopiés à l'octet près avec leur relation : une formule désigne un lien par son rang, en remonter une partie renuméroterait les autres. Non éditables ici |
| Fusions | Test d'aller-retour |
| Largeurs de colonnes, hauteurs de lignes | Arrondi pixel ⇄ caractère/point : la borne est **la moitié d'un pixel**, exprimée dans l'unité du champ et vérifiée contre les conversions elles-mêmes (`packages/grid-ui/test/model-digest.test.ts`), parce qu'un caractère fait sept pixels et qu'« à 0,5 près » laissait passer près de quatre pixels de perte. Les deux harnais comparent donc les tailles dans cette borne au lieu de les ignorer. Le contrôle croisé avec Excel, lui, reste à faire : il demande un poste Windows |
| Lignes et colonnes masquées | Test d'aller-retour |
| Volets figés | Test d'aller-retour |
| Cellules vides mises en forme | Conservées : une cellule colorée sans contenu reste colorée |
| Plusieurs feuilles, ordre, noms | Test d'aller-retour |
| Noms définis, propriétés de document | Lus et réécrits |
| Système de dates 1900 / 1904 | Séries vérifiées contre les valeurs publiées |

### Dégradé (signalé dans le rapport)

| Élément | Réduction |
| --- | --- |
| Remplissage dégradé **sans aucun arrêt** (`<gradientFill/>` vide) | Il n'y a rien à réécrire : ramené à l'absence de remplissage ; signalé |
| Couleur de thème dont l'emplacement n'existe pas (hors 0-11) ou dont le thème est illisible | Ramenée à la couleur par défaut ; signalée. Les couleurs de thème ordinaires, y compris `theme="1"`, ne le sont plus : elles sont portées |
| Effets de police `outline`, `shadow`, `condense`, `extend` | Sans champ dans le modèle : abandonnés ; signalés |
| Dégradé affiché dans la grille | Aplat de la première couleur : c'est un affichage, le dégradé reste dans le modèle et est réécrit |
| **Attributs avancés de texte riche en cellule** (`charset`, phonétique `<rPh>`, couleur de thème/indexée ou soulignement double sur un segment) | Les segments standards (gras, italique, souligné, barré, couleur RGB, taille, police) sont désormais portés et réécrits sans perte ; seuls les attributs de segment non modélisés restent signalés dans le rapport (`richText`) |
| **Un classeur écrit au format strict** (`purl.oclc.org`) | Lu sans difficulté, et **enregistré au format de transition** : les deux sont des formats Excel, tous les lecteurs acceptent les deux, et les espaces de noms changent avec la conversion. C'est **signalé** — le classeur revient dans une autre saveur du même format, ce qui n'est pas rien |
| `xl/calcChain.xml` | Abandonné à dessein : c'est un cache de quelles cellules portent une formule, toute édition le rend faux, et Excel le reconstruit. **Signalé** — le premier fichier réel du corpus a mis le doigt sur l'incohérence : la partie et la relation qui la nomme disparaissaient sans un mot, alors que cette table l'annonçait déjà |
| `xl/metadata.xml` | Réécrit par la bibliothèque, qui le nomme depuis sa propre partie `workbook.xml` : garder celui du fichier laisserait deux récits contradictoires. **Non signalé**, parce que le lecteur interprète ce que ce fichier décrit — les tableaux dynamiques — et le réécrit à l'identique ; un enregistrement qu'il n'interprète pas (une valeur riche, `XLRICHVALUE`) partirait en revanche sans un mot. Aucun fichier réel ne l'a encore mis en défaut, et c'est écrit ici pour que ce ne soit pas découvert par un utilisateur |
| `xl/vbaProject.bin` | Abandonné à dessein : un projet de macros n'a de sens que dans un classeur qui se déclare « macro-enabled », ce que cette version n'écrit pas. Le transporter laisserait une partie qu'Excel ignore ou signale |

### Ce que la grille fait d'un style

La grille affiche moins que le modèle ne porte : Univer n'a pas de motif de
remplissage, pas de couleur de fond distincte, pas de retrait, et n'encode la
rotation que dans un sens. Deux règles, appliquées par `univer-adapter.ts` :

| Cas | Règle |
| --- | --- |
| Ce que la grille sait afficher : police, format de nombre, côtés de bordure, **diagonale et son sens**, **ajustement à la largeur**, rotation du quart de tour, texte empilé, alignements, renvoi à la ligne | Transporté dans les deux sens, et vérifié sur ce qui est **montré** à la grille autant que sur ce qui en revient |
| Ce qu'elle ne sait pas : motif de remplissage, couleur de fond, retrait, ordre de lecture, rotation au-delà de 90° | L'enregistrement **du modèle** est gardé quand la grille rend le style qu'elle a reçu — un style que personne n'a touché ne doit pas être aplati parce qu'une valeur a été tapée dans la cellule |
| Un style que l'utilisateur a réellement changé | La grille gagne : c'est ce qu'il vient de choisir |
| Ces deux règles, sous une **vraie grille** | Vérifiées par `smoke:model`, qui monte un document contenant une de chaque chose, le relit, puis **tape dans une cellule** qui porte un motif, une diagonale et un retrait, et compare 50 champs avant et après — dont les hauteurs de lignes et les largeurs de colonnes, comparées dans l'arrondi mesuré plutôt que laissées de côté. Les tests de conversion, eux, tournent sur l'adaptateur seul — ils ne peuvent pas dire ce qu'Univer fait de ce qu'on lui remet |
| Tout le reste de la feuille : relations conservées, filtre automatique, regroupements, éléments conservés, réglages de vue, curseur | Gardé depuis l'enregistrement du modèle, parce que la grille n'en montre rien. Les **relations** comptent double : c'est la référence restaurée qui rend un dessin ou un graphique atteignable, et l'écrivain abandonne une référence à laquelle rien ne répond — sans elles, le dessin disparaissait du fichier enregistré |

Le style gardé est **ré-interné** dans la table en cours de construction : la
table est refaite à chaque lecture, et un index de la précédente n'y désigne
rien. Comparer se fait d'abord par référence — la grille rend souvent l'objet
qu'on lui a remis — puis par contenu, ce qui coûte environ un cinquième de plus
sur une lecture de cinq mille cellules stylées.

### Ce qui est perdu sans être signalé, et pourquoi

Une seule réduction est délibérément **silencieuse** : **`family`, `scheme` et
`charset`**, des indications de substitution de police, sans effet sur ce qu'un
lecteur affiche tant que le nom et la taille sont là — et qu'Excel écrit sur la
quasi-totalité des classeurs. Un avertissement présent à chaque ouverture
n'avertit plus de rien.

**Ce qui change une cellule est signalé** : un remplissage dégradé sans arrêt,
un emplacement de thème inexistant, un effet de police sans champ.
`degradations.test.ts` l'établit pour chaque cas, et le harnais d'écrivain
étranger le vérifie sur un fichier qu'aucun code de ce dépôt n'a écrit.

**Le format par défaut d'une ligne ou d'une colonne** (`<row s customFormat>`,
`<col style>`) est désormais **conservé et ré-interné** par contenu dans
`SheetModel.rowStyles` et `SheetModel.colStyles` (`ooxml-structure.ts` +
`ooxml-styles.ts` + `univer-adapter.ts`, vérifié par `default-formats.test.ts`).
La feature `defaultFormats` ne figure plus que pour les cas où un style de ligne
ou de colonne référence un index `xf` inexistant dans l'archive source.

Le **curseur** n'est plus dans cette liste : il est transporté tel quel. Une
précision qui compte : l'application conserve la position **du fichier**, pas la
sienne. Déplacer le curseur dans la grille puis enregistrer laisse donc le
fichier sur la position qu'il énonçait. C'est un choix : le modèle n'a pas de
curseur vivant (la grille ne le donne pas dans son instantané), et la position
d'origine est ce que les autres lecteurs attendent. Le dire ici vaut mieux que de
laisser croire que l'application suit le curseur.

### Perdu (détecté et signalé, jamais silencieux)

Macros VBA.

C'est la seule chose qui reste perdue, et c'est un choix : recopier le projet de
macros ne servirait à rien dans un classeur dont le type de contenu dit
« sans macros ». Le rendre utile demanderait d'écrire un `.xlsm` et de changer le
type de contenu du classeur — un autre produit que cette version.

Ce qui vit dans `sheetN.xml`, dans les relations d'une feuille, ou dans
`workbook.xml` — mise en forme conditionnelle, validation, protection, dessins,
images, tableaux structurés, commentaires, liens hypertexte, tableaux croisés
dynamiques, liaisons externes — n'est plus dans cette liste : ces éléments sont
**repris tels quels**, avec leur référence.

## Comment c'est mesuré

Les lignes de ce tableau citent le **fichier** qui porte la vérification plutôt
qu'un nombre de tests : un compte que rien ne contrôle dérive, et **sept** d'entre eux
avaient dérivé — vingt pour vingt-et-un, vingt-trois pour dix-huit, trente-deux
pour vingt-trois, sept pour dix — sans que rien ne le signale. Le fichier, lui, ne ment pas, et la commande qui l'exécute est
écrite plus haut.

| Niveau | Outil | Où |
| --- | --- | --- |
| Aller-retour | `round-trip.test.ts` : un classeur de synthèse, dont le périmètre des noms définis | CI, 3 OS |
| **Graphiques DrawingML** | `packages/xlsx-io/test/charts.test.ts` (création des 10 types, 6 variantes 3D, bulles, radar rempli, combinés bruts + fixture openpyxl), `packages/grid-ui/test/chart-geometry.test.ts` et `chart-svg.test.ts` (rendu), `tools/xlsx-verify/verify_charts.py` (relecture openpyxl : `RadarChart`, `BubbleChart`, `SurfaceChart`, `BarChart3D`, `LineChart3D`, `AreaChart3D`, `PieChart3D`, `SurfaceChart3D`), `tools/libreoffice/test/charts.test.ts` (re-save headless) | CI + poste avec openpyxl / LibreOffice |
| **Tableaux structurés** | `packages/model/test/tables.test.ts`, `packages/xlsx-io/test/tables.test.ts`, `tools/xlsx-verify/verify_tables.py` (via `tools/xlsx-verify/test/tables-reader.test.ts`), `tools/libreoffice/test/tables.test.ts` | CI + poste avec openpyxl / LibreOffice |
| **Images et formes** | `packages/model/test/drawings.test.ts`, `packages/xlsx-io/test/drawings.test.ts`, `tools/xlsx-verify/verify_drawings.py` (via `tools/xlsx-verify/test/drawings-reader.test.ts`; Pillow requis pour que openpyxl relise les images), `tools/libreoffice/test/drawings.test.ts` | CI + poste avec openpyxl / LibreOffice |
| **Liaisons externes** | `packages/model/test/external-links.test.ts`, `packages/xlsx-io/test/external-links.test.ts`, `tools/xlsx-verify/verify_links.py` (via `tools/xlsx-verify/test/links-reader.test.ts` : openpyxl écrit un lien, CellForge le lit, l'actualise, en ajoute un second, puis openpyxl relit) | CI + poste avec openpyxl |
| **Valeur cible et Solveur** | `packages/engine/test/goal-seek.test.ts`, `packages/engine/test/solver.test.ts` (production, phase 1, sommet dégénéré, contrainte redondante, entiers, sac à dos binaire, optimum sous contrainte d'égalité et d'inégalité, infaisable, non borné) | CI, 3 OS |
| **Requêtes d'import** | `packages/model/test/queries.test.ts`, `packages/xlsx-io/test/queries.test.ts` (fixtures locales, serveur HTTP local, `DataMashup` factice à côté de la partie), `tools/xlsx-verify/verify_queries.py` (via `tools/xlsx-verify/test/queries-reader.test.ts` : `zipfile` et `xml.etree` relisent la partie, ses relations et son type de contenu ; openpyxl recharge le classeur et ses cellules) | CI + poste avec openpyxl |
| **Mise en page, impression et PDF** | `packages/model/test/print.test.ts` (validation, noms définis, en-têtes et pieds, pagination, sauts, ajustement, titres, ordre des pages), `packages/xlsx-io/test/page-setup.test.ts` (lecture d'Excel et d'openpyxl, tout ou rien, ordre d'écriture, stabilité), `packages/xlsx-io/test/pdf.test.ts` (références croisées, arbre de pages, flux décompressés, texte par page), `tools/xlsx-verify/verify_print.py` (via `tools/xlsx-verify/test/print-reader.test.ts` : openpyxl relit la mise en page écrite et celle de son propre fichier après un aller-retour ; sous macOS, `sips` ouvre le PDF et Pillow compte l'encre) ; le harnais de corpus compare `pageSetup` | CI + poste avec openpyxl (rendu PDF : macOS seulement) |
| **Notes (commentaires)** | `packages/model/test/comments.test.ts`, `packages/xlsx-io/test/comments.test.ts`, `tools/xlsx-verify/verify_comments.py` (via `tools/xlsx-verify/test/comments-reader.test.ts`), `tools/libreoffice/test/comments.test.ts` | CI + poste avec openpyxl / LibreOffice |
| **Tableaux croisés dynamiques** | `packages/model/test/pivots.test.ts`, `packages/xlsx-io/test/pivots.test.ts`, `tools/xlsx-verify/verify_pivots.py`, `tools/libreoffice/test/pivots.test.ts` | CI + poste avec openpyxl / LibreOffice |
| **Sens inverse (modèle → fichier → modèle)** | Le harnais de corpus compare aussi le modèle **construit** à celui qui revient : les trois tours partent d'un fichier, donc ils ne peuvent pas voir ce que l'écriture oublie. C'est cette comparaison qui a trouvé les dimensions par défaut, la feuille active, la visibilité et le drapeau de tableau dynamique | CI, 3 OS |
| Polices décorées | `font-decorations.test.ts` : l'archive produite est lue en XML, l'indice de style réutilisé | CI, 3 OS |
| Styles refusés par la bibliothèque | `style-extras.test.ts` : bordures, motifs, alignements, correspondance feuille ⇄ partie, et trois aller-retours consécutifs | CI, 3 OS |
| Regroupements, colonnes, dimensions | `grouping.test.ts` : écriture, insertion d'une ligne groupée vide, largeur conservée, régression sur la ligne insérée qui avalait la suivante, trois aller-retours | CI, 3 OS |
| Éléments conservés tels quels | `preserved-parts.test.ts` et `workbook-parts.test.ts` : MFC, validation, protection, formats différentiels, couleur d'onglet, filtre automatique, ordre dans le schéma, trois aller-retours | CI, 3 OS |
| **Fidélité du paquet** | `preserved-archive.test.ts` et `preserved-parts.test.ts` : parties inconnues recopiées à l'octet près, types de contenu fusionnés, relations restaurées sous un identifiant à part (feuille *et* classeur), référence pendante supprimée plutôt qu'écrite, trois aller-retours | CI, 3 OS |
| **Tableaux dynamiques** | `packages/engine/test/formula-parser.test.ts`, `formula-functions.test.ts` (évaluation de chaque fonction, erreurs, composition, noms de fichier), `formula-spill.test.ts` (plage, blocage, lecture d'un débordement, écriture dans le modèle, port) ; `packages/grid-ui/test/spill.test.ts` (relevé du débordement de la grille) ; `packages/xlsx-io/test/dynamic-arrays.test.ts` (drapeau, plage, trois aller-retours) et `formula-names.test.ts` ; `tools/xlsx-verify/verify_dynamic_arrays.py` (relecture openpyxl) | CI + poste avec openpyxl |
| Dégradations signalées | `degradations.test.ts` : dégradé sans arrêt, emplacement de thème inexistant, effet de police sans champ — et le silence gardé sur ce que le modèle porte, sur la couleur de texte par défaut et sur les formats qu'aucune cellule n'utilise | CI, 3 OS |
| **Soulignements, exposant, indice, couleurs de thème, dégradés** | `packages/xlsx-io/test/theme-styles.test.ts` (aller-retour, ordre des enfants de `<font>`, thème du fichier), `packages/model/test/theme-colors.test.ts` (teintes, `patchStyle`), `packages/grid-ui/test/style-round-trip.test.ts` (restitution à travers la grille), `tools/xlsx-verify/verify_styles.py` (relecture openpyxl) | CI + poste avec openpyxl |
| CSV | `csv.test.ts` : analyse, sérialisation, dialectes | CI, 3 OS |
| Presse-papiers | `clipboard.test.ts` : conversions TSV et HTML | CI, 3 OS |
| Types et invariants | Les tests de `@cellforge/model` : adresses, dates, styles, structure | CI, 3 OS |
| Isomorphisme | `portability.test.ts` : `node:*` est interdit dans `xlsx-io/src` | CI |
| Démarrage réel | `smoke` : construit puis lance Electron et attend `CELLFORGE_SMOKE_OK` | CI, 3 OS |
| **Lecteur indépendant** | `tools/xlsx-verify/verify_workbook.py` : openpyxl (Python, sans lien avec SheetJS) relit 69 propriétés d'un classeur écrit par l'application, dont la MFC, la validation, la protection, le format différentiel qu'elles nomment, et la chaîne feuille → relation → dessin → image. Un test négatif prouve que le vérificateur détecte une perte | Poste avec `pnpm setup:verify` |
| **Classeurs tirés au hasard** | `tools/corpus/fuzz.ts` : 80 classeurs tirés d'une graine, chacun sur trois tours, **et comparés dans les deux sens** — du modèle tiré à celui qui revient, ce qui est la seule façon de voir ce que l'écriture oublie. Le tirage combine les axes au lieu de les traiter un par un — c'est dans les combinaisons que vivaient tous les défauts trouvés. Il couvre aussi la **couche hybride** : des parties conservées, des relations à cible absolue et d'autres externes, et des références `r:id` à restaurer. Un échec nomme la graine, donc il est reproductible | CI, 3 OS |
| **Matrice relue ailleurs** | `tools/xlsx-verify/verify_matrix.py` : les huit classeurs de la matrice de référence, **écrits par l'application**, sont relus par openpyxl — 184 attentes sur les valeurs, les erreurs, les deux époques de dates, les formules, les axes de style, la structure, la visibilité, l'onglet actif, les noms définis et les éléments conservés. Un cas négatif vérifie qu'une matrice volontairement dépouillée est **rejetée**, en nommant ce qui manque | Poste avec `pnpm setup:verify` |
| **Fichier étranger enregistré par nous** | Le geste réel le plus courant : un fichier écrit ailleurs, ouvert, modifié, enregistré. Les fixtures d'openpyxl passent les trois tours du harnais de corpus sans perte non annoncée — c'est cette vérification qui a trouvé une cible de relation absolue mal résolue (un commentaire conservé mais nommé par rien) et une couleur d'onglet réécrite pour rien | Poste avec `pnpm setup:verify` |
| **Écrivain étranger** | `tools/xlsx-verify/make_openpyxl_fixtures.py` + `test/foreign-writer.test.ts` : **openpyxl écrit**, notre lecteur lit, et les attentes portent sur ce qu'il a trouvé — valeurs, erreurs, dates, formules, toute la matrice de styles (bordures dont la diagonale, motifs, polices, alignements exotiques, rotation, retrait), structure, réglages de vue et de mise en page, attributs de vue sans nom, position du curseur, visibilité, onglet actif, noms définis, et les éléments conservés tels quels (validation, MFC, protection, commentaires). C'est la seule vérification qui parte d'un fichier que **nous n'avons pas écrit** | Poste avec `pnpm setup:verify` |
| **Vérificateur de paquet** | `tools/xlsx-verify/verify_package.py` : 10 attentes sur les trois conditions d'une partie conservée — présente, déclarée dans les types de contenu, nommée par une relation — au niveau de la feuille **et** du classeur, avec `zipfile` et `ElementTree` seuls | Poste avec `pnpm setup:verify` |
| **Récupération après plantage** | `pnpm --filter @cellforge/desktop smoke:recovery` : deux lancements sur le même profil. Le premier modifie son document et laisse le **minuteur d'autosave** écrire la copie (intervalle raccourci à 500 ms le temps du contrôle) — elle doit apparaître sur le disque avec son manifeste ; le second doit la retrouver et annoncer le même nombre de feuilles et de cellules. Le script ne pose rien lui-même : il lance, attend, lit, compare. Trois mutations le font échouer en nommant la cause : minuteur qui ne copie jamais, modification jamais signalée par la grille, copie qui ne contient pas le document mesuré | CI, 3 OS |
| **Comparaison du corpus** | `tools/corpus/test/compare.test.ts` : un axe cassé à la fois dans une copie, et la comparaison doit le nommer — sinon un « aucune différence » ne voudrait rien dire | CI, 3 OS |
| **Matrice de référence** | `tools/corpus/test/matrix.test.ts` : huit classeurs, un par axe de la matrice N1 (valeurs, deux époques de dates, formules, styles, structure, feuilles et noms, éléments conservés), chacun devant survivre à trois tours **sans différence et sans avertissement** | CI, 3 OS |
| **Récupération (journal)** | `apps/desktop/test/recovery.test.ts`, sur un dossier temporaire : relecture, manifeste corrompu, journal disparu, une seule copie conservée | CI, 3 OS |
| **Écriture des fichiers** | `apps/desktop/test/files.test.ts` : écrire ne laisse jamais de fichier à moitié écrit (écriture directe, nom temporaire partagé, deux écritures simultanées), le document précédent survit à une écriture impossible, un petit fichier relu ne ramène pas les octets voisins, et le CSV est relu avec ses accents (marque UTF-8, repli code page) | CI, 3 OS |
| **Couverture de la comparaison** | `tools/corpus/test/coverage.test.ts` : pour **chaque champ** de la feuille et du classeur, une copie du classeur de référence est cassée d'une seule manière, et la comparaison doit le dire. Les listes sont typées `Record<Exclude<keyof SheetModel, …>, …>` : un champ ajouté au modèle doit être cassable ou explicitement listé comme non comparé, avec sa raison — l'oublier est une erreur de compilation. Deux champs seulement sont hors comparaison : les identifiants, qu'un lecteur redistribue |
| **Champs du modèle à travers la grille** | `packages/grid-ui/test/carried-fields.test.ts` : un classeur qui énonce **chaque champ** de la feuille et du classeur, comparé champ par champ avant et après la grille. La liste des champs est vérifiée **à la compilation** : ajouter un champ au modèle sans dire ce que la grille en fait casse le typecheck. Ce filet manquait — deux champs étaient perdus (relations conservées, filtre automatique) — et une dimension qui passe par les pixels y est comparée dans la **moitié de pixel** que la conversion coûte au plus, borne partagée avec la comparaison du harnais et vérifiée contre les conversions elles-mêmes (`model-digest.test.ts`) | CI, 3 OS |
| **Menu et raccourcis** | `apps/desktop/test/menu.test.ts` : chaque accélérateur de `SHORTCUTS.md` est déclaré et envoie la commande annoncée, aucun n'est déclaré deux fois, l'ensemble des commandes offertes est celui qu'attend l'interface, et le sous-menu des fichiers récents porte le chemin complet en infobulle | CI, 3 OS |
| **Le paquet, audité de l'extérieur** | `tools/xlsx-verify/verify_corpus.py` : chaque classeur réel est écrit par l'application, puis parcouru par `zipfile`, `ElementTree` et `openpyxl` — aucun de ces trois ne partage une ligne de code avec l'écrivain. Il exige que chaque partie soit **déclarée**, que chaque déclaration nomme une partie **présente**, que chaque relation **résolve**, et qu'openpyxl lise le fichier (comparé à l'original, parce qu'openpyxl refuse trois des fichiers du corpus **avant** comme après). Son `--self-test` construit un paquet déclarant une partie absente et exige qu'il soit refusé. **Il a trouvé quatre défauts** que la comparaison des modèles ne pouvait pas voir : une déclaration orpheline laissée par la chaîne de calcul, un préfixe non déclaré dans `xl/workbook.xml` (`xr2:uid`, qui rendait le fichier invalide), le même défaut dans un contrôle de formulaire conservé, et un `xmlns:r` en double sur un classeur strict | Poste, avec `fixtures/private/` |
| **La grille, sur les fichiers réels** | `pnpm --filter @cellforge/desktop smoke:corpus` : chaque classeur de `fixtures/private/` est ouvert dans l'application, monté dans la grille, relu et comparé champ par champ au document chargé. Les 21 fichiers passent — c'est le seul contrôle qui dise ce qu'Univer, qui dessine moins que le modèle ne porte, fait d'un classeur qu'Excel a écrit. Une mutation qui fait perdre une couleur d'onglet à l'adaptateur le fait échouer en la nommant | Poste, avec `fixtures/private/` |
| **Corpus privé** | `tools/corpus/` : chaque classeur de `fixtures/private/` est réenregistré trois fois, et un fichier dont le rapport n'annonce aucune perte ne doit pas changer. Le dossier est ignoré par Git et absent en CI : la suite se saute au lieu d'échouer. **21 classeurs réels** y sont passés — tableaux croisés, MFC, validation, protection, graphiques, images, commentaires, types de données — et **13 d'entre eux ont d'abord été refusés**, ce qui a produit cinq corrections décrites dans `tools/corpus/README.md` | Poste, avec `fixtures/private/` |
| Échange avec Excel | `tools/excel/*` : Excel écrit un classeur de référence, l'application le modifie, Excel le rouvre et le compare. Deux scripts jumeaux, PowerShell/**COM (Windows uniquement — COM n'existe pas sur Mac)** et AppleScript pour macOS. **La première moitié a tourné le 11/10 sur macOS : Excel a écrit `source.xlsx`, et les quatre attentes passent.** La seconde moitié — Excel rouvre ce que nous avons écrit — **n'a pas pu tourner ici** : Excel est sandboxé | Poste Windows (COM) ou macOS (AppleScript) avec Excel ; seconde moitié à reprendre hors bac à sable |
| LibreOffice headless | `tools/libreoffice/` : `soffice --headless --convert-to xlsx`, comparaison de valeurs (1e-9) sur matrice + `fixtures/private/`. Localisateur : `CELLFORGE_SOFFICE`, `~/Applications` / `/Applications` (macOS), `PATH`. Écarts LO documentés dans `tools/libreoffice/README.md`. Pas de CI distante | Poste avec LibreOffice, ou `CELLFORGE_SOFFICE` |

La colonne « CI, 3 OS » désigne les tests que `.github/workflows/ci.yml` exécute
sur les trois systèmes. Ce workflow est écrit, et ses commandes sont exactement
celles qui tournent sur ce poste — mais il **n'a pas encore été exécuté** : le
dépôt n'a pas de remote GitHub. Tant qu'il n'a pas tourné, ces lignes disent où
le test *doit* tourner, pas où il a tourné.

Le harnais d'échange est le début du différentiel décrit en phase 3 : il prouve
aujourd'hui qu'un classeur écrit par l'application s'ouvre dans Excel sans
réparation, que le gras, l'italique, le souligné, le barré, les remplissages, les
alignements, les formats numériques, les fusions, les volets figés, une cellule
vide mise en forme et un texte accentué avec tabulation y survivent, et que le
presse-papiers de l'application se colle dans Excel en conservant les nombres.

Le lecteur indépendant comble la limite de ce harnais : il tourne partout où
Python est disponible, et il ne partage aucun code avec `xlsx-format`, dont le
lecteur et l'écrivain descendent tous deux de SheetJS. Deux implémentations qui
se trompent de la même façon ne se contredisent pas ; une troisième, si.

Les runners GitHub n'ont pas Excel : le différentiel contre le vrai Excel tourne
donc en local, et la CI assure le reste. Le contrôle croisé indépendant
(LibreOffice headless) vit dans `tools/libreoffice/` et tourne localement dès que
`soffice` est installé (exécuté le 13 octobre 2026 sur matrice + corpus privé).

## Presse-papiers

Le collage depuis Excel est un chemin à part, qui ne passe pas par un fichier.
Deux représentations sont écrites et lues, comme Excel le fait lui-même :

| Sens | Représentation | Ce qui est conservé |
| --- | --- | --- |
| Copie | `text/plain` (TSV) et `text/html` (`<table>`) | Valeurs ; les nombres sont marqués `x:num` |
| Collage | `text/html` d'abord, `text/plain` ensuite | Nombres, booléens, erreurs, formules (`x:fmla`), texte |

Les nombres sont écrits en clair dans l'attribut `x:num` et affichés selon la
locale du lecteur : c'est ce qui fait qu'un `1250,5` français et un `1250.5`
anglais se collent tous deux comme des nombres, dans Excel comme ici.

## Ce que veut dire « compatible » ici

1. Toute perte est **détectée avant l'enregistrement** et listée à l'utilisateur.
2. L'original n'est jamais écrasé en silence : l'avertissement propose
   « Enregistrer sous ».
3. Toute affirmation de ce document doit être adossée à un test du dépôt, ou
   disparaître du document.
