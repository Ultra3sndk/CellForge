# Feuille de route

Périmètre visé : **N1** étendu — fichiers `.xlsx` du quotidien, mono-utilisateur,
trois OS, plus la parité Excel/LibreOffice hors macros VBA (lots ci-dessous).
L'**édition collaborative en temps réel** est hors périmètre (documentée seulement).
Les macros VBA restent exclues par décision.

## Paliers de parité Excel livrés (10/12/2026)

- [x] **Palier 1 — Excel du quotidien (`c131e18`)** : tri multicolonne et filtre automatique interactif (`Cmd/Ctrl+Shift+F`), mise en forme conditionnelle (12 types dont barres de données et nuances de couleurs) + validation des données (listes déroulantes en cellule, contrôles de saisie) avec aller-retour OOXML estampillé (`verify_rules.py`), rechercher et remplacer (`Cmd/Ctrl+H`), collage spécial (`Cmd/Ctrl+Shift+V`, 9 modes), liens hypertexte (`Cmd/Ctrl+K`), gestionnaire de noms (`Cmd/Ctrl+F3`), suppression de doublons, texte en colonnes et volets figés.
- [x] **Palier 2 — Objets visuels, TCD & Reporting Pro (`e0ae2c1`)** : sparklines en cellule (`x14:sparklineGroups`, `verify_sparklines.py`), graphiques combinés (colonnes + ligne à axe secondaire) et personnalisation des axes (titres, bornes, échelle log), calques interactifs de formes/images et notes de cellule, volet latéral TCD avec filtres par valeurs et regroupements numériques / année-mois, aperçu avant impression paginé, impression système directe et export PDF vectoriel enrichi (MFC, sparklines, formes, images JPEG `/DCTDecode`).
- [x] **Palier 3 — Puissance analytique, texte riche & automatisation (`b876fc3`)** : +80 fonctions Excel natives dans `@cellforge/engine`, audit de formules (flèches SVG antécédents/dépendants + évaluation pas à pas, `Cmd/Ctrl+Shift+A`) et affichage des formules (`` Cmd/Ctrl+` ``), texte riche multi-segments `<si><r>` sans dégradation pour les segments standards (`verify_palier3.py`), remplissage instantané Flash Fill (`Cmd/Ctrl+E`), requêtes HTML + colonnes calculées/groupements/fusion/ajout + aperçu, persistance du Solveur (`solver_*`) et feuille de rapport de réponse/sensibilité, scripts d'automatisation JavaScript isolés (`customXml`).
- [x] **Palier 4 — Excel Pro (sécurité, PDF PNG, TCD avancés, MFC & 275 fonctions)** : export PDF 1.4 enrichi avec décodeur PNG natif pur TypeScript (`/FlateDecode` + couche alpha `/SMask`) et jeux d'icônes vectoriels ; protection de feuille interactive (`SheetProtectionDialog`, verrouillage des cellules dans la grille, hachage XOR Excel 16 bits, estampille `PROTECTION_EXT_URI`) et ouverture/enregistrement de classeurs `.xlsx` chiffrés **ECMA-376 Agile AES-256-CBC + SHA-512** (et déchiffrement Standard AES-128-ECB) sans aucun import `node:*` ; segments interactifs de TCD (`SlicerLayer`, `customXml` `urn:cellforge:slicers:1`), champs calculés de TCD (`<cacheField formula>`) et exploration *drill-down* vers une feuille de détail ; jeux d'icônes de mise en forme conditionnelle (`iconSet`, 6 familles SVG) et commentaires en fil modernes (`xl/threadedComments/` + `xl/persons/person.xml`) ; références 3D multi-feuilles (`Jan:Mar!A1`), colonnes/lignes entières (`A:A`, `1:1`), formes dynamiques (`INDIRECT`, `OFFSET`, `ROW`, `COLUMN`, `AREAS`, `ISREF`, `FORMULATEXT`, `ISFORMULA`) et **+143 fonctions Excel natives** (**275 fonctions natives au total** dans `@cellforge/engine`), validé de façon indépendante par `verify_palier4.py` (`openpyxl` + cas négatif obligatoire).

## Parité Excel / LibreOffice (hors VBA)

- [x] **Lot 1 — Tableaux croisés dynamiques** : création depuis une plage, champs
      lignes / colonnes / valeurs / filtres, agrégations, actualisation, I/O
      `pivotTable` / `pivotCache` relue par Excel, LibreOffice et openpyxl.
      Première version utile : modèle + I/O + refresh ; pas encore de boîte de
      dialogue dédiée dans l'UI (les pivots traversent la grille). Reste :
      filtres page avec items sélectionnés, UI d'insertion, caches partagés
      multi-TCD plus riches.
- [x] **Lot 2 — Tableaux structurés** : `TableModel` sur `SheetModel.tables`, création
      depuis une plage (`createTable` / `insertTable`), noms validés et uniques,
      colonnes, style intégré, ligne de total (`SUBTOTAL` en A1), redimensionnement,
      résolution des références structurées (`Table1[Col]`, `[#Headers]`, `[@Col]`)
      en A1, I/O `xl/tables/tableN.xml` relue par openpyxl. Seuls les tableaux
      estampillés CellForge **et** réécrits à l'identique sont remontés dans le
      modèle ; ceux d'Excel / LibreOffice restent recopiés à l'octet près. Reste :
      rendu du style de tableau dans la grille, UI d'insertion, extension
      automatique à la saisie, colonnes calculées, noms de colonnes dans le moteur
      de formules (l'expansion existe côté modèle, pas encore branchée), tableaux
      importés listés dans le modèle (nécessaire pour détecter un chevauchement
      avant l'écriture).
- [x] **Lot 3 — Commentaires et notes** : `CommentModel` sur `SheetModel.comments`,
      helpers CRUD (`createComment`, `setComment`, `getComment`, `listComments`,
      `updateComment`, `moveComment`, `removeComment[At]`), écriture de
      `commentsN.xml` + dessin VML + `<legacyDrawing>` relue par openpyxl. Mêmes
      règles de fidélité que les tableaux : seules les notes estampillées
      CellForge, dont le dessin ne contient que des notes et se resérialise à
      l'identique, sont remontées ; les commentaires d'Excel (texte riche, fils de
      discussion `threadedComments`) restent recopiés à l'octet près, et une note
      ajoutée sur une feuille qui en porte déjà est **fusionnée** dans la partie
      conservée (une feuille n'a qu'une partie de commentaires). Reste : affichage
      et édition dans la grille (infobulle, indicateur de coin), texte riche,
      fils de discussion modernes éditables, commentaires conservés listés dans le
      modèle (pour pouvoir les modifier ou les supprimer), déplacement des notes
      quand des lignes sont insérées.
- [x] **Lot 4 — Images et formes** : `DrawingObjectModel` sur `SheetModel.drawings`
      (image PNG/JPEG/GIF/BMP reconnue à ses octets, ou forme prédéfinie avec fond,
      contour et texte), fonctions `createImage`, `createShape`, `addDrawing`,
      `moveDrawing`, `resizeDrawing`, `restyleDrawing`, `updateDrawing`,
      `removeDrawing`, `listDrawings`. Les objets sont ajoutés à la partie
      `drawingN.xml` de la feuille **après** les graphiques (qui la créent ou la
      partagent) : ids `cNvPr` uniques, médias `xl/media/imageN.ext` dédupliqués,
      un seul `<drawing>` à sa place du schéma. Même règle de fidélité que les
      lots 2 et 3 : seul un ancrage estampillé CellForge et réécrit à l'identique
      est remonté ; les dessins d'un autre outil restent recopiés ancrage par
      ancrage, avec leurs médias, et nos objets s'ajoutent à la suite sans les
      toucher. Vérifié par openpyxl (Pillow installé : images relues). Reste :
      affichage, sélection, glisser-déposer et poignées dans la grille ; rotation,
      recadrage, groupes, connecteurs, zones de texte riches, SVG ; ancrage
      « déplacer et dimensionner avec les cellules » (`editAs`) ; objets d'un autre
      outil listés dans le modèle ; taille d'un ancrage à deux cellules en
      unités de cellule (le redimensionnement passe en ancrage à une cellule).
- [x] **Lot 5 — Graphiques radar, bulles, surface, rendu 3D** : `ChartType` gagne
      `radar`, `bubble` (`ChartSeriesModel.sizes`) et `surface` ; `ChartModel.view3D`
      (`ChartView3DModel`) rend 3D les colonnes, barres, lignes, aires, secteurs et
      surfaces (`bar3DChart`, `line3DChart`, `area3DChart`, `pie3DChart`,
      `surface3DChart` + `<c:view3D>` + `serAx`), `radarFilled` pour le radar
      rempli. Lecture et écriture dans `packages/xlsx-io/src/charts.ts`, tracé SVG
      dans la grille (`chart-geometry.ts`, `chart-svg.tsx`), boîte de dialogue avec
      les trois types, la case « Rendu 3D » et « Radar rempli ». Un graphique qui
      mêle plusieurs éléments de tracé (combiné) ou un type exotique (boursier,
      secteur de secteur) reste **brut** : plus de séries perdues en silence.
      Vérifié par openpyxl (les 15 graphiques relus avec leur classe) ; le test
      LibreOffice est écrit mais saute sans `soffice` (absent ici). Reste : histogramme
      empilé / 100 %, barres groupées 3D (`standard`), `wireframe`, `bubble3D`,
      `bubbleScale`, `sizeRepresents`, axes (titres, bornes, échelle log), étiquettes
      de données, courbes de tendance, styles `c14/c16`, caméra 3D tournante
      interactive (le rendu ignore `rotY`), édition de la caméra dans la boîte de
      dialogue, vérification dans Excel lui-même.
- [x] **Lot 6 — Mise en forme** : dégradés, double soulignement, exposant, indice,
      couleurs de thème. Portés par le modèle (`ThemeColorModel`, `GradientFillModel`,
      `FontModel.underlineStyle` / `vertAlign`, `WorkbookModel.themePalette`), lus et
      écrits par `ooxml.ts` (qui écrit aussi `<vertAlign>` à sa place dans le schéma),
      conservés à l'aller-retour — la couleur de thème est gardée **comme référence**
      (numéro + teinte) à côté de sa valeur résolue contre le thème du fichier. Les
      couleurs indexées sont résolues vers leur valeur. Grille : exposant, indice et
      double soulignement s'affichent ; le dégradé s'affiche en aplat (première
      couleur), et la référence de thème, le dégradé, le motif et le soulignement
      comptable sont **restitués** tant que la couleur ou le trait que la grille sait
      montrer n'a pas changé (recolorier une cellule abandonne la référence).
      Mesuré par `theme-styles.test.ts`, `degradations.test.ts`, `theme-colors.test.ts`,
      `style-round-trip.test.ts`, `verify_styles.py` (openpyxl) et le harnais
      d'écrivain étranger. Reste : sélecteur de couleur de thème et de dégradé dans
      l'interface (le modèle les édite par `themeFill`, `gradientFill`, `patchStyle`),
      rendu réel du dégradé dans la grille, dégradés sur les formats différentiels
      (mise en forme conditionnelle), thèmes à `sysClr` exotiques, effets de police
      `outline` / `shadow` / `condense` / `extend` (toujours signalés), recalcul des
      teintes à l'entier près d'Excel (écart d'un cran sur certaines teintes).
- [x] **Lot 7 — Fonctions de tableaux dynamiques** (FILTRE, TRIER, UNIQUE, SEQUENCE,
      XLOOKUP, LET, LAMBDA) + débordement.
      **Dans la grille** : Univer 1.6.2 calcule déjà les sept (vérifié en le faisant
      tourner sans interface : `SEQUENCE`, `SORT`, `UNIQUE`, `FILTER`, `XLOOKUP`, `LET`,
      `LAMBDA(x,x+1)(4)`, avec `#SPILL!` quand une cellule gêne). Il garde le résultat
      d'un débordement dans ses données de formule, **pas dans l'instantané** : une
      formule saisie dans la grille revenait donc sans `D`, sans plage et sans les
      cellules remplies — et Excel ouvre une telle formule avec l'intersection
      implicite. `univer-adapter.ts` relève maintenant le débordement
      (`SpillSource`, passé par `CellForgeGrid.readWorkbook`) : ancre marquée `D`, plage
      dans `F`, valeurs des cellules remplies, restes d'un ancien débordement retirés.
      **Dans `packages/engine`** : `FormulaEngine` (port `IEnginePort`) évalue en
      JavaScript pur `SEQUENCE`, `SORT`, `SORTBY`, `UNIQUE`, `FILTER`, `XLOOKUP`
      (mode de correspondance, de recherche, jokers, valeurs multiples), `LET`,
      `LAMBDA` et `MAP` / `REDUCE` / `SCAN` / `BYROW` / `BYCOL` / `MAKEARRAY`, plus de
      quoi les composer (`IF`, `SUM`, `INDEX`, `HSTACK`, `A1#`…). Le débordement est
      calculé (`#SPILL!` si un contenu, une formule, un autre débordement ou le bord de
      la feuille gêne) et reporté dans le modèle par `applyCalculation`. **À
      l'écriture** : `xlsx-io` ajoute les préfixes que le fichier exige
      (`_xlfn._xlws.SORT`, `_xlfn.UNIQUE`, `_xlpm.x` pour les noms de `LET` et
      `LAMBDA`, `_xlfn.ANCHORARRAY` pour `A1#`) et les retire à la lecture — sans eux,
      Excel affichait `#NAME?`. Mesuré par `packages/engine/test/formula-*.test.ts`,
      `packages/grid-ui/test/spill.test.ts`, `packages/xlsx-io/test/dynamic-arrays.test.ts`
      et `formula-names.test.ts`, et `verify_dynamic_arrays.py` (openpyxl). Reste :
      Univer ne calcule pas un `LAMBDA` rangé dans un nom de `LET` (`LET(f,LAMBDA(…),f(1))`
      donne `#NAME?` dans la grille, alors que `FormulaEngine` le calcule) et ne connaît
      pas `A1#` (la forme `ANCHORARRAY(A1)` qu'un fichier contient, si) ; l'évaluateur
      n'est pas branché sur la grille (il ne remplace pas Univer) et ne couvre qu'une
      partie des fonctions (pas de `TAKE`, `DROP`, `TOCOL`, `RANDARRAY`, `XMATCH`,
      références de colonnes entières, noms définis, références structurées) ;
      `@` (intersection implicite) et `_xlfn.SINGLE` ; vérification dans Excel
      lui-même.
- [x] **Lot 8 — Liaisons vers d'autres classeurs** : `ExternalLinkModel` sur
      `WorkbookModel.externalLinks` (cible, noms de feuilles, cellules en cache typées,
      noms définis du classeur lié). `packages/model/src/external-links.ts` :
      `createExternalLink`, `addExternalLink`, `setExternalLinkTarget`,
      `removeExternalLink` (les références deviennent `#REF!`, les liens suivants sont
      renumérotés), `findExternalReferences` / `rewriteExternalReferences` (`[1]Feuil1!A1`,
      `'[2]Deux mots'!A1:B2`, `[1]!Nom`, sans se laisser prendre par une chaîne ou une
      référence structurée), `refreshExternalLink` (ne relit que les cellules que les
      formules nomment, plus celles déjà en cache ; une formule qui n'est qu'une
      référence reçoit la valeur). `packages/xlsx-io` : `xl/externalLinks/externalLinkN.xml`
      + relation `externalLinkPath` + `<externalReferences>` à sa place du schéma, relus
      par openpyxl (`verify_links.py`, dans les deux sens : un lien écrit par openpyxl est
      remonté, actualisé, réécrit). Fidélité : tous les liens sont remontés ou aucun (une
      formule désigne un lien par son rang) ; un lien non modifié est réécrit **tel que
      le fichier le portait** (`ExternalLinkModel.source`, valable tant que l'empreinte
      des champs ne change pas). `refreshExternalLinks(model, { resolve })` : l'hôte dit
      comment aller chercher une cible (chemin local, `file:///`, relatif au classeur, URL),
      une cible indisponible laisse le cache intact. Reste : branchement dans l'application
      (commande « Modifier les liens » et lecture disque côté Electron — `resolve` n'a pas
      encore d'implémentation hôte), recalcul des formules composées (seule la référence
      seule est mise à jour ; Excel recalcule à l'ouverture, `fullCalcOnLoad`), prise en
      charge des références de la grille Univer (`[1]Feuil1!A1` n'y est pas évalué), liens
      DDE / OLE (restent recopiés), `refreshError` par feuille en lecture seule, cibles
      relatives à d'autres systèmes (UNC), sécurité d'une actualisation automatique à
      l'ouverture (désactivée : aucune lecture de fichier sans demande).
- [x] **Lot 9 — Solveur et valeur cible** : `packages/engine/src/solver/`, sans état
      ni dépendance autre que le modèle.
      **Valeur cible** — `goalSeek(f, { target, guess, min, max, method })` : Newton
      (pente par différence centrée, bornée à l'intervalle permis), puis, si Newton
      s'écarte, recherche d'un changement de signe autour de l'hypothèse et bissection ;
      résultat `converged` / `reason` (`no-root`, `max-evaluations`, `invalid-function`),
      jamais une approximation présentée comme une réponse. `goalSeekWorkbook(workbook,
      { target, value, changing })` l'applique à un classeur : copie privée, recalcul par
      `FormulaEngine`, écriture de la réponse seulement avec `apply` et seulement si elle
      converge (les dépendantes sont recalculées).
      **Solveur** — `solveLinearProgram` (simplexe en deux phases, règle de Bland qui ne
      boucle pas, bornes, variables libres, `<=` `>=` `=`, entières et binaires par
      séparation-évaluation) et `solveNonlinear` (Lagrangien augmenté sur Nelder–Mead,
      sans dérivées, multi-départs déterministes : optimum **local**). `solveWorkbook` lit
      un modèle `{ objectif, max | min | valeur, variables, contraintes, entier | binaire }`
      sur des cellules, **mesure** s'il est linéaire (origine, vecteurs unités, quelques points
      de contrôle) et choisit le simplexe (exact) ou la recherche non linéaire ; le résultat
      dit laquelle a tourné, l'état de chaque contrainte (écart) et ne touche le classeur
      qu'avec `apply`. `FormulaEngine` gagne `SUMPRODUCT`, qu'un modèle linéaire utilise
      presque toujours. Mesuré par `goal-seek.test.ts`, `solver.test.ts` et
      `formula-functions.test.ts`. Reste : boîtes de dialogue « Valeur cible » et « Solveur »
      dans le bureau (aucune commande de menu n'appelle encore ces fonctions), sauvegarde
      d'un modèle de Solveur dans le classeur (Excel le range dans des noms `solver_*`),
      GRG / évolutionnaire d'Excel (la recherche non linéaire est plus lente et moins
      robuste), entiers avec modèle non linéaire, rapports de sensibilité et de limites,
      rapidité sur un gros classeur (chaque évaluation recalcule tout le classeur),
      fonctions que `FormulaEngine` ne connaît pas encore (une cellule en `#NAME?` rend le
      modèle inutilisable) — la grille Univer n'est pas utilisée pour chercher.
- [x] **Lot 10 — Import type Power Query** : requêtes d'import enregistrées dans le classeur.
      **Modèle** (`packages/model/src/queries.ts`) : `QueryModel { name, source, steps,
      load, loaded? }` sur `WorkbookModel.queries` ; source `file` ou `web`, format `csv`
      ou `json`, délimiteur, chemin JSON (`data.items`, `results[0].rows`), en-têtes ;
      étapes `selectColumns`, `removeColumns`, `renameColumns`, `filterRows` (égal,
      différent, comparaisons, contient, commence / finit par, vide, non vide ; nombres
      comparés comme des nombres, texte sans la casse sauf demande), `sortRows` (vides en
      dernier, stable), `keepRows`, `skipRows`, `changeType` (nombre, texte, booléen : une
      valeur qui ne convertit pas est une erreur qui la nomme), `removeDuplicates`. Une
      étape impossible (colonne absente, doublon de nom) est une `QueryError` qui nomme
      l'étape et les colonnes qui existent. `loadQueryTable` écrit le résultat à l'ancre
      voulue, efface ce que **le chargement précédent** avait écrit et rien d'autre,
      garde le style des cellules qu'il réécrit, crée la feuille si besoin.
      **Fichier** (`packages/xlsx-io`) : `csvToTable` (mêmes règles de typage prudent que
      l'import CSV), `jsonToTable` (objets aplatis en `a.b`, listes gardées en JSON,
      tableaux de tableaux, JSON Lines, unique liste d'un document), `runQuery`,
      `refreshQuery`, `refreshQueries` : l'hôte dit comment lire un fichier (`readText`) et
      une page (`fetchText`) ; `createWebFetcher` fournit un `fetchText` (http / https
      seulement, pas d'identifiants dans l'adresse, taille et durée bornées, statut non
      réussi = erreur). Une actualisation échoue **entière** : la feuille n'est pas
      touchée. **Persistance** : la définition (et ce que le dernier chargement a écrit)
      est écrite dans `customXml/itemN.xml` (espace de noms `urn:cellforge:queries:1`,
      avec `itemPropsN.xml`, relations et type de contenu) ; la partie `DataMashup` d'Excel
      reste recopiée telle quelle, jamais confondue avec la nôtre. Mesuré par
      `packages/model/test/queries.test.ts`, `packages/xlsx-io/test/queries.test.ts`
      (fixtures locales dans `test/fixtures/queries/`, serveur HTTP local) et
      `tools/xlsx-verify/verify_queries.py`. Reste : aucune commande ni boîte de dialogue
      dans l'application (pas d'`readText` / `fetchText` côté Electron, donc rien n'est
      actualisé tout seul) ; les requêtes Power Query d'Excel (`DataMashup`, langage M)
      ne sont ni lues ni exécutées ; pas d'authentification web (en-têtes, jetons), de
      pagination, d'XML / HTML / Excel comme source, de fusion ou d'ajout de requêtes, de
      colonnes calculées, de dates typées (une date CSV reste du texte), ni de chargement
      en tableau structuré ; une feuille renommée n'est pas suivie (le chargement suivant
      en créerait une) ; pas d'actualisation à l'ouverture, ni périodique.
- [x] **Lot 11 — Mise en page et impression** : mise en page dans le modèle, pages
      calculées pour l'aperçu, export PDF.
      **Modèle** (`packages/model/src/print.ts`) : `SheetModel.pageSetup` (`PageSetupModel` :
      orientation, code papier, échelle, ajustement `fitToPage` / `fitToWidth` /
      `fitToHeight`, numéro de première page, ordre des pages, noir et blanc, brouillon,
      marges en pouces, quadrillage, en-têtes de lignes et colonnes, centrage, en-têtes et
      pieds, sauts manuels de ligne et de colonne). `setPageSetup` applique un correctif et
      valide le **résultat entier** (échelle 10–400, marges, sauts strictement croissants,
      255 caractères par texte) avant de toucher la feuille ; `applyMarginPreset`,
      `insertPageBreak`, `removePageBreak`. La **zone d'impression** et les **titres à
      répéter** restent des noms définis de la feuille (`_xlnm.Print_Area`,
      `_xlnm.Print_Titles`), comme Excel les écrit : `getPrintArea` / `setPrintArea` /
      `getPrintTitles` / `setPrintTitles`, et `renameSheet` les suit. `parseHeaderFooter` /
      `renderHeaderFooter` résolvent `&P`, `&N`, `&A`, `&F`, `&D`, `&T`, `&&`, `&P+n` et
      ignorent les codes de style ; `headerFooterFor` choisit première page, page paire ou
      impaire. **Aperçu** (`print-layout.ts`) : `computePrintLayout(workbook, sheet)`
      renvoie le papier, l'échelle retenue, et pour chaque page sa plage de cellules, ses
      titres répétés, son numéro, son en-tête et son pied déjà résolus, plus des
      avertissements nommés (feuille vide, papier inconnu, colonne ou ligne plus grande que
      la page, ajustement impossible) ; l'ajustement cherche le plus grand pourcentage qui
      tient, sans jamais agrandir ; les sauts manuels sont ignorés quand la feuille est
      ajustée, comme dans Excel. **Fichier** (`packages/xlsx-io/src/page-setup.ts`) : les six
      éléments `printOptions`, `pageMargins`, `pageSetup`, `headerFooter`, `rowBreaks`,
      `colBreaks` et `pageSetUpPr` sont remontés dans le modèle **tout ou rien** (un seul
      élément illisible laisse tout le groupe recopié tel quel), puis réécrits depuis lui,
      dans l'ordre du schéma ; ce que le modèle n'a pas (résolution d'imprimante, copies,
      relation `printerSettings`) est gardé par nom ; une relation d'imprimante absente est
      retirée de `pageSetup` plutôt que de faire disparaître le papier et l'orientation.
      Les écrivains qui énoncent des textes vides (`<evenHeader />`) ou 16383 pour un saut
      de colonne (openpyxl) sont lus. **PDF** (`packages/xlsx-io/src/pdf.ts`) :
      `workbookToPdf(model, { sheets, fileName, now })`, sans dépendance, isomorphe : une
      page par page imprimée, taille du papier, échelle, titres répétés, en-têtes et pieds,
      quadrillage, en-têtes de lignes et de colonnes, remplissages unis, cellules fusionnées,
      alignement, retour à la ligne, gras, italique, souligné, taille et couleur ; un nombre
      qui ne tient pas devient `####` comme à l'écran. Mesuré par
      `packages/model/test/print.test.ts`, `packages/xlsx-io/test/page-setup.test.ts`,
      `packages/xlsx-io/test/pdf.test.ts` (table de références croisées relue, flux
      décompressés) et `tools/xlsx-verify/verify_print.py` (openpyxl relit la mise en page
      écrite, relit celle d'un fichier qu'il a écrit après un aller-retour, et le moteur de
      rendu de macOS ouvre le PDF). Reste : aucune boîte de dialogue de mise en page, aucun
      panneau d'aperçu, aucune commande « Imprimer » ni « Exporter en PDF » dans Electron ;
      le PDF n'emploie que Helvetica (aucune police du classeur), WinAnsi / Latin-1 seulement,
      sans bordures, images, formes ni graphiques, et il écrit le texte mis en cache (le
      format numérique n'est pas rappliqué) ; les coupures de page approchent celles d'Excel
      sans les reproduire au pixel (les polices diffèrent) ; une cellule fusionnée qui
      traverse une page est dessinée en partie ; en-têtes et pieds sans image ni style
      (`legacyDrawingHF` reste recopié) ; un papier personnalisé retombe sur A4 ; la zone
      d'impression ne suit pas les insertions de lignes ou de colonnes.

## Phase 0 — Socle ✅

Livré : espace de travail pnpm, modèle documentaire testé, aller-retour `.xlsx`,
grille Univer câblée, coque Electron sandboxée, menus, ouverture/enregistrement,
test de démarrage.

Preuves : 73 tests verts, `typecheck` vert sur les 5 paquets, `smoke` qui imprime
`CELLFORGE_SMOKE_OK`, bundle renderer de 1,9 Mo compressés.

## Phase 1 — Premier truc utilisable ✅

Livré : barre d'outils de mise en forme (gras, italique, souligné, barré,
alignements, formats numériques, fusion, bordures, couleurs), poignée de recopie,
presse-papiers interne et compatible Excel (TSV + HTML), annuler/rétablir, import
et export CSV, et écriture du `<calcPr fullCalcOnLoad="1"/>` qui empêche un
résultat de formule périmé d'être affiché.

Preuves : 121 tests verts ; `typecheck` vert sur les 5 paquets ; `smoke` qui
imprime `CELLFORGE_SMOKE_OK` ; et un échange réel avec Excel
(`tools/excel/`) où un classeur écrit par Excel, modifié par l'application, est
rouvert par Excel sans réparation et sans perte de valeurs, de styles, de
fusions, de volets figés ni de cellules vides mises en forme.

Deux points à savoir : le presse-papiers est câblé par l'application et non par
la grille, dont le chemin de collage n'est pas atteignable depuis l'offre
open-source ; et la couche `ooxml.ts` réécrit une partie du zip après coup, ce qui
coûte une décompression par enregistrement.

## Phase 2 — Styles et structure ✅

La couche OOXML maison, qui lève les limites de `xlsx-format` :

- [x] **`styles.xml` complet** : bordures de tous les styles de trait, bordure
      diagonale et ses deux sens, remplissages à motif avec leurs deux couleurs,
      alignements exotiques, `textRotation`, `indent`, `shrinkToFit`,
      `readingOrder`. L'italique, le souligné et le barré étaient déjà là.
      Les remplissages dégradés, les soulignements doubles, l'exposant, l'indice et
      les couleurs de thème, d'abord **signalés** comme dégradés, sont désormais
      portés par le modèle (lot 6).
- [x] **Regroupements de lignes et de colonnes** : `outlineLevel` sur les lignes
      et les colonnes, y compris une ligne groupée qui ne porte aucune cellule et
      qui doit donc être insérée dans `sheetData`, et les totaux
      `outlineLevelRow`/`outlineLevelCol` du `sheetFormatPr`.
- [x] **Mise en forme conditionnelle, validation de données et protection** :
      reprises telles quelles, non éditables dans l'interface — avec les
      **formats différentiels** (`<dxfs>`) qu'une règle nomme, sans lesquels la
      règle conservée serait cassée plutôt que réduite.

- [x] **Réglages de vue de la feuille** (défaut trouvé en mesurant) :
      `<sheetViews>` est écrit par la bibliothèque, et le modèle n'en portait
      rien : un fichier ouvert avec le quadrillage masqué, un zoom de 150 % ou un
      sens droite-gauche revenait avec les trois réglages remis à neuf, sans que
      le rapport puisse en dire un mot — il ne les connaissait pas. Ils sont
      maintenant dans le modèle, lus dans le XML et réécrits attribut par
      attribut, `<sheetView>` étant patché plutôt que remplacé pour ne pas perdre
      `workbookViewId` et `tabSelected`. La grille les transporte dans les deux
      sens, en distinguant « le fichier l'a dit » de « personne n'a rien dit » :
      un instantané d'Univer affirme toujours ces trois champs. Le même lot a
      fermé la famille : **afficher les zéros, les formules, les en-têtes, le mode
      d'affichage** (`normal`, `pageLayout`, `pageBreakPreview`), le **zoom
      normal**, puis, du côté de `<sheetFormatPr>`, la **largeur de base** des
      colonnes, les **lignes masquées par défaut**, la **hauteur posée à la
      main** et les **bords épais**. Et surtout, ce qu'aucun champ ne nomme est
      désormais **conservé par nom et par valeur** : le format compte plus
      d'attributs de vue qu'aucune application n'en modélise, et Excel en ajoute
      — un champ par attribut est une course perdue. Vérifié par
      `sheet-views.test.ts` (14 tests) côté fichier, 11 tests côté adaptateur,
      170 attentes d'openpyxl sur un classeur écrit par l'application, le sens
      inverse (openpyxl écrit, nous lisons) et la matrice de référence. Deux
      silences restent, mesurés et écrits dans `COMPATIBILITY.md` plutôt que tus :
      **la position du curseur** et **le format par défaut d'une ligne ou d'une
      colonne** (dont l'index de style doit passer par la réindexation des
      cellules — un travail à part).

- [x] **Position du curseur et sélection** : un classeur dit, sur chaque feuille,
      où le curseur se trouvait et quelles zones étaient sélectionnées. Le modèle
      n'en portait rien : le fichier rouvert repartait de A1. Les sélections sont
      maintenant lues, une par volet, et réécrites **telles que le fichier les
      énonce** — l'élément est reconstruit plutôt que complété, parce que la
      bibliothèque écrit sa propre sélection vide et que deux sélections pour un
      volet laisseraient un lecteur deviner. Une sélection qui n'énonce ni curseur
      ni zone ne compte pour rien. Vérifié par `selections.test.ts` (8 tests),
      6 tests de l'adaptateur sur le document entier, 174 attentes d'openpyxl
      dans les deux sens, le tirage au hasard et l'aller-retour de l'application.
      **Ce qui n'est pas fait, et pourquoi** : l'application ne consigne pas son
      *propre* curseur, seulement celui du fichier ; et le **format par défaut
      d'une ligne ou d'une colonne** reste perdu, parce que son index de style
      doit passer par les deux passes de réindexation — mesuré, écrit, à faire.

- [x] **Un défaut trouvé par ce lot** : la première version lisait les attributs
      de **tout** l'élément `<sheetView>`, enfants compris, et recopiait donc sur
      la vue ceux du volet (`state="frozen"`, `activePane`, `ySplit`) — une
      partie qu'Excel n'aurait pas dû avoir à interpréter. C'est la comparaison
      *modèle construit → modèle relu* de la matrice qui l'a nommé, en montrant
      huit attributs de volet là où deux attributs de vue étaient attendus.

Sortie : un classeur de référence contenant ces fonctions survit à quelques
aller-retours consécutifs sans dérive. La condition est tenue pour les styles
(`style-extras.test.ts`), les regroupements (`grouping.test.ts`) et les éléments
conservés tels quels (`preserved-parts.test.ts`).

Trois pertes silencieuses sans rapport avec la bibliothèque ont été trouvées et
corrigées en chemin : le **filtre automatique** était lu dans le modèle et jamais
réécrit, la **couleur d'onglet**, que l'interface permet de choisir, n'était ni
lue ni écrite, et les **réglages de vue** ci-dessus, que le modèle ignorait
entièrement.

## Phase 3 — Compatibilité mesurée (en cours)

- [x] **Graphiques DrawingML** : création et édition depuis une plage (histogramme,
      barres, lignes, secteurs, anneau, aires, nuage de points, radar, bulles,
      surface, variantes 3D) — commande
      Insertion ▸ Graphique… / barre d'outils, objet déplaçable et redimensionnable
      dans la grille, mise à jour quand les données changent, écriture en vrais
      graphiques Excel (`xl/charts/` + drawing). Les types non supportés d'un
      fichier importé restent recopiés à l'octet près. Mesuré par
      `packages/xlsx-io/test/charts.test.ts`, `verify_charts.py` (openpyxl) et
      `tools/libreoffice/test/charts.test.ts`.
- [x] **Lecteur indépendant** : `tools/xlsx-verify/` fait relire un classeur écrit
      par l'application par **openpyxl**, une implémentation Python sans lien avec
      SheetJS. 69 propriétés vérifiées, plus un test négatif qui prouve que le
      vérificateur détecte une perte. C'est ce qui manquait aux tests unitaires :
      un lecteur et un écrivain issus du même code peuvent se tromper ensemble.
- [x] **Matrice relue ailleurs** : les huit classeurs de la matrice de référence,
      écrits par l'application, sont relus par openpyxl — 154 attentes, plus un
      cas négatif qui exige le rejet d'une matrice dépouillée.
- [x] **Écrivain étranger** : le même openpyxl **écrit** désormais les fichiers, et
      notre lecteur doit y trouver la matrice N1 — valeurs, erreurs, dates,
      formules, styles, structure, visibilité, onglet actif, noms définis,
      éléments conservés. C'est la seule entrée qui ne vient pas de nous, et elle
      vise exactement le maillon faible : les quatre derniers défauts trouvés
      étaient des défauts de **lecture**, que des fixtures écrites par notre
      propre bibliothèque ne pouvaient pas révéler.
- [x] **Harnais différentiel Excel — base livrée ; COM Windows seulement** :
      `tools/excel/` (PowerShell/COM + AppleScript). La première moitié a tourné
      sur macOS (fixture Excel → application). **Excel COM est impossible sur
      Mac** (pas d'API COM) ; la seconde moitié (Excel rouvre nos fichiers) reste
      bloquée ici par le bac à sable Excel, à reprendre sur un poste Windows ou
      un Mac qui peut ouvrir le fichier. Comparaison : tolérance 1e-9, égalité
      stricte texte/erreurs — voir aussi LibreOffice ci-dessous.
- [x] **Contrôle croisé LibreOffice headless (local)** : `tools/libreoffice/`
      (`soffice --headless --convert-to xlsx`, comparaison de valeurs 1e-9).
      Localisateur : `CELLFORGE_SOFFICE`, puis `~/Applications/...` et
      `/Applications/LibreOffice.app/...`, puis `PATH`. Pas de CI distante
      (décision du 13 octobre 2026). **Exécuté le 13 octobre 2026** sur la
      matrice (8) + `fixtures/private/` (21) avec LibreOffice 26.8.1.1 : 29
      classeurs, ~191k cellules, 903 écarts CF↔LO (recalcul/pivots LO), 8
      `loRoundtrip` (fichier 13, libellés pivot) ; bug CellForge CRLF→`_x000d_`
      corrigé — détail dans `AUDITS/finish-2026-10-13.md` et
      `tools/libreoffice/README.md`.
- [x] **Harnais de corpus** (`tools/corpus/`) : prend un classeur, le réenregistre
      **trois fois**, et exige qu'un fichier dont le rapport n'annonçait aucune
      perte n'ait pas changé d'un iota. Les différences qu'aucun avertissement ne
      couvre sont des pertes silencieuses, et le message d'échec nomme la cellule
      ou la structure. La comparaison est testée en cassant un axe à la fois, pour
      qu'un « aucune différence » veuille dire quelque chose.
- [x] **Matrice de référence** : huit classeurs, un par axe de la matrice N1 —
      valeurs et tous les types de cellules, les deux époques de dates, formules
      (dont matricielles et dynamiques), matrice de styles, structure de feuille,
      feuilles et noms définis, éléments conservés tels quels. Chacun doit
      survivre à trois tours **sans différence et sans avertissement**, et ils
      sont écrits en code plutôt que livrés en binaires.
- [x] **Classeurs tirés au hasard** : `tools/corpus/fuzz.ts` en tire quatre-vingts
      d'une graine, sur trois tours chacun. La matrice couvre un axe à la fois ;
      le tirage les combine — et c'est dans les combinaisons que vivaient tous les
      défauts trouvés. Reproductible par construction : un échec nomme la graine.
      En ajoutant les réglages de vue au tirage, le test qui vérifie que « la même
      graine donne le même classeur » s'est mis à échouer : il comparait les
      **identifiants** de feuille, aléatoires par construction et que la graine ne
      tire pas. Il compare maintenant le périmètre d'un nom — la position de la
      feuille qu'il nomme — et non l'identifiant qui la désigne.
- [x] **Corpus réel** : **21** classeurs `.xlsx` fournis par l'utilisateur et
      conservés hors dépôt (`fixtures/private/`) — décision du 13 octobre 2026.
      L'objectif « 10 à 20 fichiers réels » est tenu et dépassé ; le harnais, la
      matrice et le tirage les exercent. (Une cible plus large « 60 classeurs »
      n'est plus l'entrée bloquante.)
- Sortie : zéro divergence sur la matrice N1, et un rapport de compatibilité
  affiché pour chaque fichier ouvert.

Ce que le harnais a trouvé avant même d'avoir un corpus réel — **six** pertes
silencieuses, dont quatre en comparant le modèle construit à celui qui revient
(les trois tours partent d'un fichier, donc ils ne peuvent pas voir ce que
l'écriture oublie) :

1. la ligne insérée pour une ligne groupée vide était auto-fermante, et un
   lecteur qui découpe `sheetData` sur `</row>` lisait la ligne suivante comme la
   sienne : sa hauteur disparaissait ;
2. un nom défini scopé à une feuille revenait scopé au classeur, parce que
   l'indice de feuille du fichier était relu comme un nom de feuille ;
3. une feuille masquée redevenait visible — le drapeau était dans le fichier,
   le lecteur ne le lisait pas, et l'enregistrement suivant le détruisait ;
4. la feuille active n'était ni écrite ni lue : un classeur rouvert s'ouvrait
   toujours sur le premier onglet ;
5. les dimensions par défaut d'une feuille étaient ignorées dans les deux sens,
   alors que l'interface permet de les changer ;
6. le drapeau de tableau dynamique était perdu à la lecture, alors que le
   fichier écrit était correct : la formule revenait ordinaire et
   l'enregistrement suivant la dégradait pour de bon ;
7. une cible de relation **absolue** (`/xl/comments/comment1.xml`, ce qu'openpyxl
   écrit) était résolue comme si elle était relative, si bien que la relation
   n'était jamais restaurée et que l'élément qui la nomme était supprimé — le
   commentaire restait dans le paquet, nommé par rien. Trouvé en faisant passer un
   fichier étranger par **notre** enregistrement, ce qu'aucun harnais ne faisait ;
8. `<sheetPr>` était conservé tel quel puis sa couleur d'onglet resérialisée à
   l'identique, pour un octet de différence et aucune raison.

Et une réduction qui n'était pas signalée l'est maintenant : une **couleur de
thème** utilisée par une cellule, sans faire crier l'avertissement sur
`theme="1"`, que presque tous les classeurs portent.

Et un avertissement qui n'avait pas lieu d'être : les erreurs modernes
(`#SPILL!`) étaient annoncées comme dégradées alors qu'elles s'écrivent et se
relisent exactement — Excel les stocke lui aussi en texte dans une cellule de
type `e`. Un avertissement qui se déclenche sur un fichier intact apprend à
ignorer les avertissements.

## Phase 4 — Fidélité hybride ✅

Réécriture du zip qui **recopie à l'octet près** les parties inconnues au lieu de
les abandonner ; seules les parties maîtrisées (`workbook.xml`, `sheetN.xml`,
`styles.xml`, `sharedStrings.xml`, `docProps`) sont régénérées.

- [x] **Recopie des parties inconnues** : tout ce que l'écrivain ne produit pas —
      graphiques, images, dessins, tableaux structurés, commentaires, caches de
      TCD, liaisons externes — est copié octet pour octet.
- [x] **Types de contenu fusionnés** : une partie recopiée n'est atteignable que
      si le paquet déclare son type ; les `Default` et `Override` du fichier
      d'origine sont ajoutés à ceux de l'écrivain, sans doublon.
- [x] **Références de feuille restaurées** : un dessin est nommé par une
      *relation*, pas par un nom. Les éléments qui portent la référence
      (`<drawing>`, `<legacyDrawing>`, `<tableParts>`, `<hyperlinks>`, …) sont
      conservés tels quels, et les relations correspondantes réécrites sous un
      identifiant propre (`cfp1`, `cfp2`, …).
- [x] **Références de classeur restaurées** : `<pivotCaches>` et
      `<externalReferences>` vivent dans `workbook.xml`, la seule partie que
      l'écrivain régénère et qui les nomme. Ils y sont replacés, dans l'ordre que
      `CT_Workbook` déclare, avec leurs relations (`cfw1`, `cfw2`, …).
- [x] **Référence pendante supprimée plutôt qu'écrite** : si la partie nommée
      n'est pas transportée, l'élément qui la nomme disparaît aussi. Un fichier
      qui nomme ce qui n'existe pas est un fichier qu'un lecteur peut refuser.
- [x] **Thème du fichier conservé** au lieu du thème synthétique de la
      bibliothèque : c'est celui contre lequel ses couleurs ont été écrites.
- [x] **Exclusions assumées et documentées** : `calcChain.xml` (cache que toute
      édition invalide), `metadata.xml` (réécrit par la bibliothèque, qui le
      nomme), et `vbaProject.bin` (un projet de macros n'a de sens que dans un
      classeur déclaré « macro-enabled », ce que cette version n'écrit pas).

Sortie : un classeur de référence écrit par Excel, contenant un graphique, une
image et un tableau structuré, survit à trois aller-retours et se rouvre sans
réparation. La condition est tenue pour un graphique, une image, un tableau
croisé dynamique et une liaison externe, à chaque fois avec la chaîne complète —
partie présente, type déclaré, relation résolue — vérifiée indépendamment. Elle
reste à établir dans le vrai Excel, absent de ce poste.

Un coût assumé : les parties transportées vivent en mémoire tant que le document
est ouvert. L'écrivain ne peut pas recopier ce qu'on ne lui a pas donné.

## Phase 5 — Desktop et distribution (en cours)

- [x] **Autosave et journal de récupération après plantage** : tant que le
      document a des modifications non enregistrées, une copie est écrite toutes
      les 20 secondes dans le dossier de l'application ; au lancement suivant,
      elle est restaurée comme travail non enregistré, avec un message qui le
      dit. Enregistrer ou renoncer efface la copie. Le journal s'écrit en deux
      temps — les octets, puis le manifeste qui les nomme — jamais l'inverse :
      un plantage entre les deux laisse au pire un fichier non référencé, jamais
      un manifeste qui décrit un fichier inexistant.
- [x] **Fichiers récents** : ils étaient déjà mémorisés par les préférences mais
      n'apparaissaient nulle part. Ils sont maintenant dans Fichier ▸ Ouvrir un
      fichier récent, avec le chemin complet en infobulle (deux classeurs peuvent
      partager un nom), et le menu est reconstruit chaque fois que la liste
      change — un menu est un instantané.
- [x] **Raccourcis clavier documentés** : `docs/SHORTCUTS.md`, qui distingue ce
      que déclare l'application de ce que fournit la grille.
- [x] **Le trajet complet vérifié** : `smoke:roundtrip` fait construire un
      document par l'interface, l'enregistre par le pont et le processus
      principal, le relit, et vérifie ce qui revient. C'est le seul test qui
      exerce la fenêtre, le pont, le disque et l'écrivain ensemble. Il exige
      aussi d'échouer quand le chemin est impossible — un contrôle qui ne peut pas
      échouer ne certifie rien.
- [x] **Le plantage joué en entier** : `smoke:recovery` était deux moitiés
      vérifiées séparément — le module de journal d'un côté, la relecture d'un
      journal posé à la main de l'autre — et deux moitiés ne disent rien de la
      promesse qu'elles composent. Le premier lancement modifie son document,
      exige que la grille le **signale** comme modifié (c'est ce signal qui
      décide si le minuteur copie jamais quelque chose), demande la copie, et le
      journal doit exister sur le disque avec son manifeste et la date qu'il
      porte ; le second lancement, sur le même profil, doit retrouver ces octets
      et annoncer le même nombre de feuilles et de cellules que celui mesuré à
      l'écriture. Trois mutations — le minuteur qui ne copie jamais, une
      modification que la grille ne signale pas, une copie qui ne contient pas le
      document mesuré — montrent que le harnais échoue, et nomment la différence.
      Une leçon est venue du harnais lui-même : un échec laissait l'application
      vivante, ses sorties héritées gardaient le tuyau ouvert, et l'appelant
      attendait dix minutes. Un harnais qui échoue doit rendre la main.
- [x] **Rechercher dans le classeur** : la commande de menu existait depuis la
      phase 1 et se contentait d'annoncer qu'elle arriverait. Elle ouvre
      maintenant un champ de recherche (`Ctrl+F`), cherche onglet par onglet dans
      le **texte affiché** — donc le résultat d'une formule, pas la formule — et
      amène la sélection sur chaque trouvaille, en repartant du début après la
      dernière et en le disant. La feuille masquée est laissée de côté : y amener
      la sélection ne montrerait rien. La recherche est un module pur
      (`packages/grid-ui/src/search.ts`, 19 tests) et la moitié qui a besoin d'une
      grille est vérifiée par `smoke:find`, qui exige que la **cellule active**
      contienne la trouvaille après chaque pas.
- [x] **Ce que la grille appelle une édition** (défaut trouvé par `smoke:find`) :
      Univer signale toutes ses commandes, y compris celles qui ne déplacent que
      le point de vue. Elles étaient toutes comptées comme des éditions, donc un
      document devenait « modifié » dès qu'on le **cliquait**, qu'on y cherchait
      — et même dès qu'on l'**ouvrait** : la commande de sélection part au
      chargement. Le point du titre, le minuteur d'autosave et la question à la
      fermeture mentaient donc ensemble, et une copie de secours d'un document
      jamais touché s'écrivait toutes les vingt secondes. La liste des commandes
      sans effet est maintenant explicite (`packages/grid-ui/src/commands.ts`,
      5 tests) et tout ce qui n'y figure pas compte comme une édition — demander
      d'enregistrer un document inchangé est un moindre mal que d'en perdre un
      qui a changé. Le contrôle du minuteur y a gagné d'être à double sens : il
      exige maintenant qu'un document fraîchement chargé **ne soit pas** modifié,
      sans quoi il passait sans rien prouver.
- [x] **Ce qui touche aux documents est testé sans fenêtre** : le processus
      principal était le parent pauvre — `files.ts`, qui écrit les classeurs de
      l'utilisateur, n'avait **aucun** test, alors que c'est le seul endroit du
      projet où une erreur détruit du travail au lieu de l'afficher de travers.
      16 tests couvrent maintenant l'écriture atomique (jamais de fichier à
      moitié écrit, y compris sous deux écritures simultanées ; le document
      précédent survit à une écriture impossible), la lecture (un petit fichier ne
      ramène pas les octets voisins du tampon) et l'encodage du CSV (marque
      UTF-8, repli code page). 7 tests couvrent la description du menu, qui est ce
      que `SHORTCUTS.md` promet : chaque accélérateur documenté est déclaré et
      envoie la commande annoncée. Ce découpage a aussi montré qu'une ligne de
      `readTextFile` — celle qui retirait la marque UTF-8 — **ne servait à rien**,
      le décodeur la retirant déjà : elle est supprimée, et un test épingle
      désormais le comportement qu'elle prétendait fournir.

- [x] **La comparaison de corpus resserrée, et ce qu'elle a trouvé** : le harnais
      qui compare le modèle **construit** à celui qui revient excusait d'avance
      toute différence de style, ainsi que les propriétés du document et les
      parties conservées. Autrement dit, une perte dans ces trois familles était
      invisible par construction. La comparaison normalise maintenant ce que le
      format rend explicite (police par défaut, couleur de texte, `General`) et ne
      compare les parties que dans le sens de la perte ; il ne reste qu'une
      asymétrie excusée, un lien hypertexte promu du XML brut au modèle — un gain.
      Le resserrage a immédiatement nommé deux choses : un `<sheetPr>` redondant
      que le lecteur conservait alors que la couleur d'onglet est un champ du
      modèle, et **une perte silencieuse réelle** — `creator`, `description` et
      `lastModifiedBy` étaient écrits par le modèle, jamais par le fichier, et le
      rapport n'en disait rien. Ils sont maintenant écrits dans
      `docProps/core.xml` (dans l'ordre du schéma, valeurs échappées, champs
      inconnus intacts) et relus, vérifiés par 7 tests et par openpyxl dans les
      deux sens. La leçon est écrite dans `ARCHITECTURE.md` : **une excuse large
      est un angle mort**, et deux mutations le prouvent — un gras perdu et une
      partie de graphique disparue sont désormais nommés, là où ils passaient.

- [x] **Le tirage au hasard comparé dans les deux sens** : les quatre-vingts
      classeurs tirés d'une graine n'étaient comparés que de relecture à
      relecture, ce qui ne peut pas voir ce que l'**écriture** oublie. La
      comparaison exacte du tour précédent leur est maintenant appliquée, et elle
      a trouvé trois défauts d'un coup — dont deux pertes silencieuses réelles :
      le **format de nombre de la cellule** (`z`) perdu quand son style en
      énonçait un autre, la bibliothèque faisant gagner le style (le format de la
      cellule est maintenant écrit en patchant le format qu'elle désigne, avec un
      identifiant au-dessus des 164 réservés) ; la **bordure diagonale sans
      direction**, qu'Excel ne dessine pas mais qu'un modèle peut porter et que la
      bibliothèque abandonnait ; et un **onglet actif désignant une feuille
      masquée**, état impossible qu'aucun lecteur ne peut montrer — l'écrivain
      écrit désormais la première feuille visible, et l'invariant est écrit dans
      le modèle. Vérifié par `number-format-precedence.test.ts` (6 tests),
      `active-sheet.test.ts` (3 tests), un test de bordure, et surtout par le
      harnais lui-même : remettre l'un des deux correctifs fait échouer le tirage
      au hasard en nommant la graine et la cellule.

- [x] **Ce que la grille fait d'un style** : la couche fichier transportait tout
      ce que le modèle porte, mais la **grille** ne l'affichait pas — et un
      enregistrement repart de ce qu'elle rend. Mesure : un motif de remplissage
      et sa couleur de fond, une bordure **diagonale**, et six propriétés
      d'alignement (retrait, ordre de lecture, ajustement, rotation, texte
      empilé, justification) étaient aplatis dès qu'une valeur était tapée dans la
      cellule. Correction en deux règles : ce qu'Univer sait afficher est
      transporté dans les deux sens (diagonale nommée `tl_br`/`bl_tr`, ajustement
      `stf`, rotation du quart de tour), et ce qu'il ignore garde
      l'enregistrement **du modèle** quand la grille rend le style qu'elle a
      reçu — ré-interné dans la table en cours de construction, jamais désigné par
      son ancien index. Un style que l'utilisateur change réellement gagne.
      Vérifié par `style-round-trip.test.ts` (11 tests) dans les deux directions,
      et par quatre mutations : retirer la diagonale, retirer la conservation,
      conserver même quand l'utilisateur change, réutiliser l'ancien index — les
      quatre échouent. Le surcoût de la comparaison est mesuré et écrit
      (≈ un cinquième sur cinq mille cellules stylées).

- [x] **Chaque champ du modèle, à travers la grille** : le tour précédent avait
      corrigé les styles ; restait à savoir ce que la grille fait du **reste**.
      Un test systématique — un classeur qui énonce chaque champ de la feuille et
      du classeur, comparé champ par champ avant et après la grille — a été écrit
      plutôt qu'un test par champ, et la liste des champs est vérifiée **à la
      compilation** : ajouter un champ au modèle sans dire ce que la grille en
      fait fait échouer le typecheck (vérifié en ajoutant un champ imaginaire).
      Il a trouvé deux pertes silencieuses : les **relations conservées** — la
      référence restaurée qui rend un dessin ou un graphique atteignable, sans
      laquelle l'écrivain abandonne l'élément et le dessin disparaît du fichier —
      et le **filtre automatique**, que l'interface ne montre pas. Les dimensions
      passent par les pixels et sont comparées dans l'arrondi documenté, pas au
      pixel près — une borne d'abord écrite « à 0,5 près », remplacée depuis par
      la moitié de pixel mesurée contre les conversions (voir plus bas). Vérifié
      par 47 tests et quatre mutations.

- [x] **La comparaison de corpus couvre-t-elle tous les champs ?** Le harnais de
      corpus n'est jamais meilleur que sa comparaison, et ses tests cassaient un
      *axe* à la fois — ce qui ne dit rien des champs oubliés. Un test casse
      maintenant **un champ à la fois** (43 tests) dans un classeur qui les énonce
      tous, et la liste est typée : `Record<Exclude<keyof SheetModel, …>, …>`, si
      bien qu'un champ ajouté au modèle sans être ni cassable ni listé comme non
      comparé **échoue au typecheck**. Trois champs manquaient, tous au niveau du
      classeur et tous de la préservation hybride : les **éléments conservés**
      (`<pivotCaches>`, `<externalReferences>` — ce qui rend un cache ou un lien
      externe atteignable), leurs **relations**, et les **déclarations de type**
      dont une partie recopiée a besoin pour exister. Ils sont comparés
      maintenant, et en **perte seule** : un modèle construit ne porte rien de
      tout cela tandis que le fichier qu'il produit contient ce que l'écrivain
      copie de lui-même, et exiger l'égalité dans les deux sens rapportait un gain
      comme une différence. Les déclarations se comparent par attributs, pas au
      texte : deux écrivains ne les espacent pas pareil, et la version littérale
      criait sur chaque fichier écrit par openpyxl. Trois mutations vérifient que
      les nouvelles comparaisons mordent.

- [x] **Menu localisé** : les libellés du menu étaient français quels que soient
      la locale et la langue de l'interface — un utilisateur anglophone avait une
      fenêtre en anglais et un menu en français. Les libellés vivent maintenant
      dans deux dictionnaires (`fr`, `en`), la locale est lue **une fois** au
      démarrage par `app.getLocale()` — l'équivalent système de ce que la fenêtre
      lit dans `navigator.languages`, avec le même défaut de français — et le menu
      est reconstruit avec elle. L'invariante qui compte est testée : **les deux
      menus ne diffèrent que par leurs mots** — même forme, mêmes commandes, mêmes
      accélérateurs, mêmes rôles — et un dictionnaire non traduit échoue (les deux
      langues doivent dire des choses différentes). 10 tests, trois mutations, et
      un démarrage vérifié en `--lang=en-US`.

- [x] **Dialogues natifs localisés** : le menu l'était depuis le tour précédent,
      mais les boîtes système — « Ouvrir un classeur », « Enregistrer le
      classeur », l'import et l'export CSV, et la confirmation des modifications
      non enregistrées — restaient en français quels que soient la locale et la
      langue de l'interface : mêmes titres, mêmes filtres, mêmes **boutons**. Les
      chaînes vivent maintenant dans un dictionnaire par locale
      (`dialog-copy.ts`, sans Electron, donc testable), et l'ordre des boutons est
      traité comme le contrat qu'il est : Electron répond par l'**index** du bouton
      pressé, donc les libellés et la lecture de la réponse viennent de la même
      liste (`DISCARD_CHOICES`), au lieu d'être écrits deux fois. Une réponse hors
      liste — la boîte fermée, `-1` — garde le document au lieu de le jeter. 5
      tests, trois mutations : un libellé non traduit, des boutons réordonnés, une
      réponse hors liste non traitée. Deux démarrages vérifiés, en français et en
      `--lang=en-US`.

- [x] **Le rapport de compatibilité parle la langue de la fenêtre** : ses phrases
      étaient écrites dans la couche fichier, en français, et affichées telles
      quelles — un lecteur anglophone était averti **en français** de ce qu'un
      enregistrement allait perdre. Le rapport est maintenant de la **donnée** : il
      nomme les fonctions (`ReportFeature`, une union de 25 identifiants), et
      l'interface les dit dans sa langue (`app-copy.ts`, dictionnaires fr/en). Le
      type `Record<ReportFeature, string>` fait qu'une fonction signalée sans
      phrase à dire **ne compile pas** — c'est la même garantie que pour le menu et
      les dialogues, appliquée à ce que l'utilisateur lit vraiment. Deux
      `window.alert` en français qui traînaient dans l'interface ont été remplacés
      par l'avis de l'application, localisé. Et un test **balaie les sources du
      produit** pour refuser toute phrase accentuée hors dictionnaire : c'est lui
      qui a trouvé le rapport, et il attrapera la prochaine (vérifié par mutation).
      10 tests ajoutés, dont la couverture des fonctions réellement produites par
      un rapport construit sur un vrai fichier.

- [x] **Volets fractionnés** : la dernière perte de vue mesurée. Une feuille se
      divise de deux façons — un volet **figé** garde des lignes ou des colonnes à
      l'écran, un volet **fractionné** place une barre là où l'utilisateur l'a
      tirée — et la bibliothèque ne connaît que la première : un fractionnement
      disparaissait à l'enregistrement, sans que le modèle sache même que le
      fichier en avait eu un. Il est lu dans `<pane state="split">`, porté par le
      modèle (position en vingtièmes de point, cellule de départ, volet actif),
      réécrit **à la place** du volet de la bibliothèque — une feuille n'a qu'un
      volet, et les deux se distinguent par un seul attribut — et gardé tel quel
      par la grille, qui n'en dessine aucun. Vérifié par `split-panes.test.ts`
      (7 tests), 184 attentes d'openpyxl dans les deux sens, le tirage au hasard
      qui en produit désormais, et trois mutations. Un bogue de ma part au
      passage : la première version retirait le volet de la bibliothèque **même
      quand le modèle n'énonçait pas de fractionnement**, ce qui dégelait des
      lignes sans que personne le demande — c'est la matrice qui l'a dit.

- [x] **Le format par défaut d'une ligne ou d'une colonne, signalé** : c'était le
      dernier silence mesuré. Le transporter proprement demande d'apparier les
      formats **par contenu** entre la table du modèle et celle du fichier — la
      mesure du tour 20 a montré que la seconde est réordonnée et dédupliquée par
      la bibliothèque, si bien qu'un index recopié désignerait un autre format —
      et ce travail reste à faire. Mais le **taire** n'était pas une option : le
      rapport le dit maintenant à la lecture (`defaultFormats`), et la fenêtre
      garde l'avertissement tant que le document est ouvert, sans quoi il
      disparaîtrait au premier enregistrement, c'est-à-dire au moment où la perte
      devient réelle. Le test qui décrit la perte la décrit *vraiment* : le jour
      où quelqu'un transporte ces index, il échoue et l'avertissement doit partir
      avec. 5 tests, deux mutations, et un faux positif de ma part attrapé par le
      harnais : je lisais les attributs de l'élément `<row>` **entier**, donc le
      `s` des cellules qu'il contient.

- [x] **L'application empaquetée ne contient que ce dont elle a besoin** (défaut
      trouvé en mesurant l'artefact) : l'archive de l'application pesait **182 Mo**
      et **4 657 fichiers** — l'arbre de dépendances entier (115 Mo d'Univer,
      react-dom, protobufjs…), les **sources** de nos propres paquets, et
      **37 Mo de cartes sources** qui portent en plus les sources d'origine —,
      alors que la configuration affirmait qu'aucun arbre de dépendances n'était
      livré. Deux causes : les paquets de l'espace de travail étaient déclarés en
      `dependencies` d'un paquet dont l'interface est assemblée par Vite et le
      processus principal par esbuild (donc aucune dépendance à l'exécution), et
      electron-builder embarque `node_modules` **par défaut**, quoi que dise
      `dependencies`. Les deux sont corrigés, et l'empaquetage **audite** désormais
      l'archive : cartes sources, sources TypeScript et `node_modules` le font
      échouer. Résultat mesuré : **11,9 Mo et 90 fichiers** au lieu de 182 Mo et
      4 657, une image de **230,6 Mo** au lieu de 263,6, et l'application
      empaquetée vérifiée après coup — elle démarre, elle cherche, elle écrit un
      classeur et le relit. Cet audit a d'ailleurs refusé la première
      reconstruction : retirer `dependencies` n'avait rien changé.

- [x] **L'artefact est ce qu'on dit qu'il est** : l'audit de l'archive a révélé
      qu'elle pesait 182 Mo, puis la version de l'application était écrite **deux
      fois** — dans le manifeste qui nomme l'installeur et dans l'interface qui
      l'affiche — donc libre de diverger. Elle est maintenant **injectée à la
      construction** depuis le manifeste (`__CELLFORGE_VERSION__`), et deux tests
      refusent qu'on la réécrive à la main, d'un côté ou de l'autre. Vérifié aussi
      sur l'artefact : l'image disque se monte, contient l'application et le lien
      vers `/Applications`, et son archive a **le même SHA-256** que celle qui
      vient d'être construite ; le `Info.plist` déclare le nom, l'identifiant, la
      version du manifeste, la catégorie et la version minimale de macOS. Ce qui
      reste absent est une **décision reportée** (13 octobre 2026), pas un
      oubli : icône produit et signature.

- [x] **Un document riche à travers la vraie grille** : les tests de conversion
      tournent sur l'adaptateur seul, **sans Univer** — rapides, et aveugles à ce
      que la grille fait de ce qu'on lui remet. Les règles du tour 24 (« ce que la
      grille ne peut pas montrer, elle ne doit pas l'effacer ») reposent pourtant
      sur une affirmation qui porte sur Univer : qu'il rende le style qu'il a reçu.
      Un nouveau contrôle de fumée (`smoke:model`) monte donc un document qui
      contient une de chaque chose dans une vraie grille, le relit, et compare
      **40 champs** avant/après en nommant le premier qui a bougé — 50 depuis que
      les tailles y sont entrées (voir plus bas). Il a trouvé un
      défaut du premier coup : l'**onglet actif** était perdu — `activeSheet : 1 → 0`
      — parce que l'instantané dont Univer crée un classeur n'a pas de champ pour
      lui, si bien qu'un fichier ouvert sur le troisième onglet revenait sur le
      premier, et que l'enregistrement suivant inscrivait celui-là. La grille active
      maintenant la feuille du document au montage, et la commande qui la montre ne
      compte pas comme une édition (règle du tour 17). Le contrôle va plus loin
      qu'un chargement : il **modifie** ensuite une cellule qui porte un style que
      la grille ne sait pas montrer en entier — le cas ordinaire, et celui pour
      lequel la règle de conservation existe — et exige que tout le reste survive.
      Il vérifie au passage que monter un document ne le marque pas comme modifié,
      et cette assertion a été **prouvée capable d'échouer** (en rendant toute
      commande « éditrice »). Quatre mutations, dont trois attrapées : la
      conservation du style, l'onglet actif, et la règle d'édition. La quatrième —
      retirer la commande d'activation de la liste des commandes sans effet — ne
      fait rien échouer, et c'est un résultat : cette liste est plus large que ce
      chemin n'en a besoin, pas plus étroite.

- [x] **Un guide de distribution** : `docs/DISTRIBUTION.md` rassemble ce qui était
      dispersé — ce qui se construit et sur quelle plateforme, ce que le paquet
      contient (et l'audit qui le vérifie), ce que l'utilisateur reçoit, où
      l'application écrit, et comment rejouer les vérifications. Il distingue
      **ce qui a été mesuré** de **ce qui est seulement configuré** : macOS est
      construit et vérifié ici, Windows et Linux sont déclarés et rien de plus, et
      la CI distante est abandonnée pour l'instant. Icône et signature y sont
      écrites comme **reportées** (décisions du 13 octobre 2026).

- [x] **Les chiffres des documents, vérifiés** : le tableau « comment c'est
      mesuré » annonçait un compte de tests par harnais, et **sept** de ces comptes
      avaient dérivé — vingt pour vingt-et-un, vingt-trois pour dix-huit,
      trente-deux pour vingt-trois, sept pour dix — sans que rien ne le signale.
      Les chiffres de la couche hybride du tirage au hasard avaient dérivé aussi
      (209 parties annoncées, 201 mesurées ; 258 relations, 257 ; 191 références
      `r:id`, 195). C'est exactement ce que la doctrine du dépôt prédit : **une
      affirmation que rien ne vérifie dérive**. Le tableau cite maintenant le
      **fichier** qui porte la vérification — le fichier ne ment pas — et les
      comptes par harnais ont disparu ; ceux qui restent sont la **sortie des
      outils** (les attentes d'openpyxl), pas une transcription à la main.

- [x] **Les tailles comparées, et l'angle mort qu'elles cachaient** : le contrôle
      `smoke:model` annonçait « une de chaque chose », mais ses deux documents
      n'énonçaient aucune hauteur de ligne ni largeur de colonne — et la
      comparaison les laissait de côté, au motif que la grille les compte en
      pixels entiers. Deux affirmations non vérifiées, donc : le document n'était
      pas complet, et rien ne mesurait l'arrondi que le commentaire invoquait.
      Le document porte maintenant des tailles choisies pour que l'arrondi morde,
      et la comparaison les vérifie **dans la moitié de pixel** que la conversion
      coûte au plus : 50 champs comparés au lieu de 40. La borne est **mesurée**
      contre les conversions elles-mêmes, sur une plage de valeurs, et non
      réaffirmée depuis le commentaire qui la définit — c'est ce test qui a montré
      qu'un caractère pile à la moitié d'un pixel atteint exactement la borne, à
      un cheveu près d'arithmétique flottante, d'où la marge relative minuscule
      qui distingue une égalité d'une perte. La même borne remplace le
      `toBeCloseTo(x, 0)` du test des champs, qui tolérait 0,5 **caractère** —
      trois pixels et demi : une largeur de 12,5 pouvait revenir à 12,1 sans que
      rien ne proteste. Le contrôle échoue désormais sur une hauteur de
      ligne perdue et sur une largeur de colonne perdue — deux mutations le
      prouvent, chacune nommant les trois champs disparus — là où il ne voyait
      rien auparavant. L'occasion a servi d'audit : les sept comptes de tests par
      fichier tenus à la main dans ce document ont été mesurés contre la sortie
      du lanceur, et **un seul** avait dérivé (les champs du modèle à travers la
      grille, 46 annoncés pour 47 mesurés) — corrigé ici. Le total du `README`,
      lui, n'était vérifié par rien et dérivait de douze : il n'y est plus, la
      commande le dit.

- [x] **L'artefact livré, vérifié** : `DISTRIBUTION.md` affirmait que
      l'application **empaquetée** démarre, cherche, et écrit un classeur qu'elle
      relit. C'était vrai — cela avait été fait à la main, une fois — et rien ne
      le vérifiait plus : les cinq contrôles de fumée rebâtissent les sources
      avant de lancer, donc aucun ne dit quoi que ce soit du binaire qui part chez
      l'utilisateur. Un contrôle les rejoue maintenant contre l'application
      empaquetée (`smoke:packaged`), sans réécrire une seule assertion : les
      scripts lisent `CELLFORGE_SMOKE_APP` et lancent ce binaire au lieu
      d'Electron, ce qui a demandé d'extraire la construction et le lancement dans
      `scripts/application.mjs` plutôt que de les recopier une sixième fois. Le
      contrôle refuse deux situations qui rendraient son vert mensonger : pas
      d'artefact du tout, et un artefact **plus vieux que les sources** qu'il
      certifierait. Quatre mutations le prouvent : un exécutable nommé qui
      n'existe pas (échec immédiat, **sans repli sur les sources** — ce repli
      serait le pire des verts, un contrôle d'artefact qui teste autre chose), un
      paquet absent, un paquet périmé après un `touch` d'un fichier source, et une
      archive `app.asar` retirée de l'application — les cinq contrôles échouent
      alors, ce qui prouve qu'ils lancent bien l'artefact. Le paquet a été
      reconstruit pour l'occasion (édition universelle, `app.asar` inchangé à
      90 fichiers et 11,9 Mo, l'audit de l'archive toujours vert), et le workflow
      de CI lance le contrôle après la construction, sur le tag ; sur Windows et
      Linux, cette étape est configurée, pas mesurée.

- [x] **Le premier fichier réel, et ce qu'il a trouvé** : le corpus privé n'était
      pas vide d'arguments mais de fichiers, et c'est le harnais lui-même qui
      l'annonçait à chaque exécution. Un classeur réel — quatre feuilles, 14
      parties, 1 084 cellules, des styles, des largeurs de colonne, deux
      sélections, un thème, des propriétés de document — a été déposé dans
      `fixtures/private/`. Premier verdict : **refusé**, une relation vers
      `xl/calcChain.xml` revenait absente sans qu'aucun avertissement ne
      l'explique. C'est le neuvième défaut trouvé par ce harnais, et le seul
      qu'aucune fixture ne pouvait montrer, aucune n'étant écrite par Excel :
      `calcChain.xml` est abandonné à dessein — cache que toute édition invalide
      et qu'Excel reconstruit — mais la **relation** qui le nomme partait avec lui
      en silence, alors que la table des exclusions de `COMPATIBILITY.md`
      annonçait déjà cette partie comme signalée. Le rapport la signale donc
      désormais (`ReportFeature: calcChain`, copie fr/en), et l'écart entre la
      documentation et le code est fermé dans le sens que la documentation
      promettait. Le jugement du harnais a été resserré au même moment : une
      partie manquante était excusée par une liste plate de warnings — `macros`
      excusait n'importe quelle partie disparue, si bien qu'un graphique perdu
      aurait pu se cacher derrière un avertissement sur les macros — elle ne l'est
      plus que par **le nom de la partie que le warning abandonne**. Le fichier
      passe maintenant les trois tours avec **une** différence, annoncée : la
      chaîne de calcul. Ce que la mesure dit de lui est écrit dans le compte rendu
      du tour ; ce qu'elle ne dit pas encore, c'est ce qu'un corpus d'un seul
      fichier ne peut pas dire.

- [x] **Vingt classeurs réels, treize refus, cinq corrections** : le corpus privé
      est passé de un à vingt et un fichiers — tableaux croisés (dont un OLAP),
      MFC sous toutes ses formes, validation, protection, graphiques, images,
      commentaires, formulaires, types de données, dessins, budgets. **Treize ont
      été refusés** au premier passage, ce qu'aucune fixture n'avait jamais fait
      voir, et les corrections sont toutes du même genre : une déclaration prise
      pour une autre, une construction que la bibliothèque ne sait pas lire, un
      silence du modèle pris pour une négation.

      La plus large : la fusion des types de contenu sautait la déclaration d'un
      fichier dès que l'extension était déjà nommée, et `xlsx-format` nomme
      `bin` comme le type du classeur **binaire** — onze fichiers avaient donc
      leurs réglages d'impression recopiés sous le type d'un `.xlsb`. La règle
      est désormais par partie : recopiée, la déclaration du fichier gagne.
      Ensuite : deux fichiers **impossibles à ouvrir** (une ligne auto-fermante,
      que le découpage de `<sheetData>` sur `</row>` colle à la suivante ; un
      `<charset>` dans un run de texte enrichi, que la bibliothèque refuse) —
      ouverts par une passe de réparation appliquée aux octets remis à la
      bibliothèque, jamais au document ; une couleur d'onglet prise dans le
      thème, effacée parce que le modèle se taisait ; un `<extLst>` imbriqué
      dans une MFC, conservé deux fois donc écrit deux fois ; et la mise en forme
      **à l'intérieur** d'une cellule, qui n'était annoncée nulle part alors
      qu'aucune comparaison de modèles ne peut la voir — un `ReportFeature` de
      plus, dans les deux langues.

      Les vingt et un fichiers passent maintenant les trois tours. Chacune des
      cinq corrections a son test de régression, écrit à partir de la fixture la
      plus petite qui reproduit le défaut.

- [ ] **L'icône — reportée** (décision du 13 octobre 2026) : une icône produit
      dédiée viendra plus tard. Le dépôt peut déjà porter un PNG / `.icns` de
      chantier et l'audit de paquet vérifier qu'une icône déclarée est bien
      présente ; ce n'est pas une icône de produit tranchée. Tant qu'elle n'est
      pas fournie, le Dock et l'image disque restent acceptables tels quels.

- [x] **Excel, première moitié** : le harnais d'échange existait depuis la phase 1
      et **n'avait jamais tourné** — ses quatre attentes étaient écrites à
      l'aveugle, sur un poste Windows qui n'a jamais été là. Excel est installé
      ici, et le chemin macOS est désormais écrit : `make-fixture.applescript`
      produit le classeur de référence par AppleScript, et **les quatre attentes
      passent** — valeurs, types, formules, erreurs, styles (gras, italique,
      souligné, barré, remplissages, alignement), fusions, volets figés, largeur,
      hauteur, et la réécriture des modifications. Deux attentes étaient fausses :
      le format de nombre (une Excel français écrit `#\ ##,000`, pas ce que la
      macro demandait) et une largeur de colonne. Elles disent maintenant ce qui
      est mesuré, et le fixture **vérifie qu'il a écrit un fichier** au lieu de
      l'annoncer — il l'a annoncé une fois alors que le dossier était vide.

      La seconde moitié — Excel rouvre ce que nous écrivons — **n'a pas pu être
      mesurée** : Excel est sandboxé et n'ouvre aucun document hors de son
      conteneur. Trois voies essayées, trois échecs différents, décrits dans
      `DISTRIBUTION.md` ; la boîte de dialogue qu'il ouvre à la place n'expose
      aucun contrôle et bloque les commandes suivantes. Le script de vérification
      est écrit, son en-tête dit qu'il n'est pas exécutable ici, et c'est le
      prochain point à reprendre sur un poste qui peut ouvrir le fichier.

      Deux limites de plateforme mesurées au passage, écrites dans les scripts :
      le dictionnaire AppleScript d'Excel n'expose **aucune bordure de plage**
      (seulement sur les formes et les graphiques), et sa propriété de format de
      nombre attend la forme invariante là où COM attend la forme localisée.

- [x] **Le classeur macro n'est plus écrasé** : en relisant le chemin
      d'enregistrement pour répondre à une question, un défaut est apparu —
      ⌘S sur un `.xlsm` **remplaçait le fichier** par un `.xlsx`, donc les macros
      disparaissaient pour de bon, et l'avertissement qui le disait arrivait
      *après* l'écriture. L'enregistrement écrit maintenant une copie `.xlsx`,
      laisse le fichier d'origine intact, et le dit avant. Le nom proposé par
      « Enregistrer sous » ne double plus l'extension (`budget.xlsm` était offert
      comme `budget.xlsm.xlsx`). Trois décisions pures extraites dans
      `save-path.ts` — le fichier porte-t-il des macros, peut-on écrire dedans,
      quel nom proposer — avec leurs tests ; le filet de typage a attrapé au
      passage une phrase que j'avais rangée dans le dictionnaire du rapport au
      lieu de celui de la fenêtre.

- [x] **La grille sur les fichiers réels** : le dernier étage que rien ne
      mesurait. `tools/corpus` mesure la couche fichier sur les classeurs réels,
      `smoke:model` mesure la grille sur un document **écrit pour l'occasion** —
      et personne ne mesurait ce qu'Univer, qui dessine moins que le modèle ne
      porte, fait d'un classeur qu'Excel a écrit. Un contrôle de plus
      (`smoke:corpus`) ouvre chaque fichier de `fixtures/private/` comme un
      utilisateur l'ouvre, le monte dans une vraie grille, le relit et le compare
      champ par champ : **les 21 passent**, en trente secondes. Une mutation —
      l'adaptateur qui cesse de reporter la couleur d'onglet — les fait échouer
      en nommant la feuille et les deux valeurs
      (`WiZ_Performance.tabColor: "FFFFFF00" → absent`), ce qui est la seule
      preuve qui compte pour un harnais.

- [x] **Le paquet, audité de l'extérieur — quatre défauts de plus** : la
      comparaison du corpus compare deux **documents** ; le paquet autour n'en est
      pas un, et rien ne le regardait. Un audit indépendant
      (`tools/xlsx-verify/verify_corpus.py`, avec `zipfile`, `ElementTree` et
      `openpyxl`) prend les vingt et un classeurs réels, les écrit, et exige de
      chaque paquet qu'il soit bien formé : partie déclarée, déclaration nommant
      une partie présente, relation résolue, fichier lisible. Il a trouvé
      **quatre défauts** en une exécution, dont un grave — `xl/workbook.xml`
      écrivait `xr2:uid` **sans déclarer le préfixe**, ce qui n'est pas une
      perte de détail mais un fichier qui n'est plus du XML. Les autres : une
      déclaration orpheline laissée par la chaîne de calcul abandonnée, le même
      préfixe non déclaré dans un contrôle de formulaire conservé, et un
      `xmlns:r` en double sur un classeur au format **strict**. Les quatre sont
      corrigés — les déclarations des racines de classeur et de feuille voyagent
      maintenant dans le modèle, une déclaration dont la partie n'existe plus est
      retirée, et un classeur strict est **signalé** : il revient au format de
      transition, ce qui est une conversion et se dit.

      Au passage, deux filets qui ne servaient à rien : le typecheck ne couvrait
      **pas `tools/`**, donc le filet de compilation du corpus ne s'exécutait
      nulle part — il tourne maintenant, et il a immédiatement exigé une décision
      pour chaque champ ajouté ; et l'audit lui-même a d'abord signalé quelques
      fichiers pour un `..` non normalisé et deux refus d'openpyxl qui venaient
      d'openpyxl, pas de nous — il compare désormais avec l'original.

- [x] **Le calcul, mesuré au lieu d'être supposé** : à la question « comment on
      additionne les chiffres ? », la réponse écrite dans les documents était
      fausse — « l'application n'a pas de moteur de formules ». Elle en a un :
      Univer embarque `engine-formula`, et la mesure le montre. Avec 1, 2, 3 en
      A1:A3 et `=SUM(A1:A3)` en A4, une formule **tapée** ici est calculée
      (`=1+1` donne 2 après un instant), et **modifier une entrée recalcule la
      somme** : A4 passe de 999 (valeur en cache du fichier) à 15 quand A1 passe
      à 10. Ce qui reste vrai : l'**ouverture** ne recalcule rien, elle affiche
      les valeurs en cache et demande à Excel un recalcul complet.

      Le contrôle `smoke:model` le vérifie désormais à chaque exécution : une
      feuille portant `SUM(A1:A3)` sans valeur en cache doit donner 5 (le texte
      est ignoré), puis 15 après écriture — et il **attend que la somme bouge**,
      parce qu'attendre « un nombre » rendait la main sur la valeur périmée et
      déclarait un recalcul qui n'avait pas eu lieu. Deux fixtures mentaient au
      passage : `setCellValue(sheet, 'C2', '=A2*2')` écrit une **chaîne**, pas une
      formule — le document riche du contrôle prétendait donc couvrir une formule
      qu'il ne contenait pas.

- [x] **Installeurs non signés, buildables localement** : NSIS + portable
      (Windows), dmg (macOS), AppImage + deb (Linux), déclarés dans
      `electron-builder.config.mjs`. `scripts/package.mjs` refuse un cross-build
      par défaut et refuse d'armer la signature sans `CELLFORGE_ALLOW_SIGNING=1`.
      Le `.dmg` **se construit** sur ce poste (`CellForge-0.1.0-universal.dmg`,
      **230 Mo**, x64 + arm64) et l'application **empaquetée démarre**. Windows et
      Linux se construisent sur leur OS (`pnpm package:win` / `package:linux`).
      Checksums : `pnpm checksum:release` → `release/SHA256SUMS.txt` (canal privé
      sans certificat).
- [x] **Vérifications locales (CI GitHub abandonnée)** : décision du
      13 octobre 2026 — **pas de dépôt GitHub ni de CI distante**. Les
      vérifications restent sur ce poste (`pnpm test`, `typecheck`, fumées,
      corpus, empaquetage). `.github/workflows/ci.yml` peut subsister comme
      liste ordonnée des commandes à rejouer à la main ; il n'est pas une
      preuve distante, et « la CI le vérifie » n'est plus un objectif pour
      l'instant.
- [ ] **Signature — reportée** (décision du 13 octobre 2026) : Windows
      Authenticode et notarisation macOS demandent un certificat et un compte
      Apple Developer. Pour l'instant : pas de signature ; les installeurs se
      construisent et fonctionnent, mais SmartScreen et Gatekeeper avertissent.

Une correction de fond trouvée en chemin : **« Nouveau » ne demandait rien**. Il
remplaçait le document en cours sans confirmation, alors qu'« Ouvrir » la
demandait depuis toujours. Les deux passent désormais par la même question, et
la copie de secours suit la réponse.

## Décisions du propriétaire (2026-10-13)

Les cinq points ci-dessous étaient en attente ; le propriétaire a tranché le
13 octobre 2026. Le détail côté distribution est dans
[`docs/DISTRIBUTION.md`](DISTRIBUTION.md).

1. **Le nom** : **CellForge** est conservé. Aucun renommage.
2. **Le corpus réel** : **fourni** — `fixtures/private/` contient **21**
   classeurs `.xlsx` réels (hors dépôt). C'est ce corpus qui définit
   « compatible » pour ce projet ; la case Corpus de la phase 3 est cochée en
   conséquence.
3. **La signature** : **reportée**. Pas de compte Apple Developer ni de
   certificat Authenticode pour l'instant ; les installeurs se construisent et
   avertissent (Gatekeeper / SmartScreen).
4. **La CI** : **pas de dépôt GitHub ni de CI distante**. La CI GitHub est
   abandonnée pour l'instant ; les vérifications restent locales.
5. **L'icône** : **reportée** à plus tard. Une icône produit dédiée n'est pas
   exigée pour l'instant.

### Audit du 13 octobre 2026

Un audit qualité et sécurité a été déposé dans [`AUDITS/`](../AUDITS/)
([`audit-cellforge-2026-10-13.md`](../AUDITS/audit-cellforge-2026-10-13.md)) ;
les correctifs associés sont consignés dans
[`AUDITS/fixes-2026-10-13.md`](../AUDITS/fixes-2026-10-13.md).
Le finish de roadmap, dont le **différentiel LibreOffice exécuté** sur le corpus
privé, est dans [`AUDITS/finish-2026-10-13.md`](../AUDITS/finish-2026-10-13.md).
