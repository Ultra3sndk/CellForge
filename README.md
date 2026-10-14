# CellForge

Tableur desktop pour **Windows 11, macOS et Linux**, avec import/export `.xlsx`
fidèle et un **rapport de compatibilité** qui dit la vérité sur ce qui est perdu.

> État : **phases 2 et 4 livrées, phase 3 en cours** — parité Excel/LibreOffice
> hors macros VBA, par lots. L'application démarre, ouvre, édite et réenregistre
> des `.xlsx` avec sa barre d'outils de mise en forme, sa poignée de recopie et
> son presse-papiers compatible Excel ; elle importe et exporte aussi des CSV.
> Les styles que `xlsx-format` refuse — bordures de tous les traits, bordure
> diagonale, remplissages à motif **et dégradés**, alignements exotiques, rotation de texte,
> **soulignements doubles, exposant, indice, couleurs de thème** — les
> regroupements de lignes et de colonnes, la mise en forme conditionnelle, la
> validation de données et la protection sont écrits et relus par une couche
> OOXML maison. Les **graphiques** (histogramme, barres, lignes, secteurs, anneau,
> aires, nuage de points, **radar**, **bulles**, **surface**, et la variante
> **3D** des colonnes, barres, lignes, aires, secteurs et surfaces) et les **tableaux croisés dynamiques** (création depuis
> une plage, champs lignes/colonnes/valeurs/filtres, agrégations, actualisation)
> se créent et s'enregistrent en vrais parties Excel ; les TCD importés non
> remodelables restent recopiés à l'octet près. Les **tableaux structurés** se
> créent depuis une plage (en-têtes, ligne de total, style, références
> `Table1[Col]` résolues en A1) et s'écrivent en `xl/tables` ; seuls ceux que
> CellForge a écrits (estampillés, réécrits à l'identique) sont remontés dans le
> modèle, les autres restent recopiés à l'octet près. Les **tableaux dynamiques**
> (`FILTER`, `SORT`, `UNIQUE`, `SEQUENCE`, `XLOOKUP`, `LET`, `LAMBDA`) sont calculés par
> la grille, leur débordement est relevé dans le modèle (`D`, plage dans `F`, cellules
> remplies) et enregistré avec les préfixes `_xlfn.` qu'Excel attend. Les **notes** (commentaires
> classiques) se créent, se modifient et se suppriment par cellule et s'écrivent
> en `comments` + dessin VML, avec la même règle de fidélité ; une note ajoutée
> sur une feuille qui porte déjà des commentaires d'un autre outil est fusionnée
> dans leur partie. Les **images** (PNG, JPEG, GIF, BMP, reconnues à leur contenu)
> et les **formes simples** (rectangle, ellipse, flèches, étoile…, avec fond,
> contour et texte) s'insèrent, se déplacent, se redimensionnent et se suppriment
> par des fonctions du modèle, et s'écrivent dans la partie dessin de la feuille,
> à côté des graphiques ; tout dessin d'un autre outil (formes groupées,
> connecteurs, SmartArt, images retouchées) reste recopié à l'octet près avec ses
> médias. Les **liaisons vers d'autres classeurs** (`[1]Feuil1!A1`) sont lues dans
> `WorkbookModel.externalLinks` (cible, noms de feuilles, valeurs en cache) et
> réécrites en `xl/externalLinks` ; on peut les repointer, les supprimer en
> renumérotant les formules, et **actualiser leurs valeurs** quand le fichier cible
> est disponible (`refreshExternalLinks`). Un lien que CellForge ne sait pas
> régénérer (DDE, OLE) laisse tous les liens recopiés à l'octet près.
> `packages/engine` porte aussi la **valeur cible** (`goalSeek`,
> `goalSeekWorkbook` : Newton puis bissection, borné, qui dit « pas de racine » plutôt que
> d'inventer) et un **solveur** (`solveWorkbook` : simplexe en deux phases avec variables
> entières par séparation-évaluation pour un modèle mesuré linéaire, recherche non
> linéaire locale sinon) ; ce sont des fonctions, sans boîte de dialogue pour l'instant.
> Les **requêtes d'import** de type Power Query (`WorkbookModel.queries`) lisent un
> CSV, un JSON (ou JSON Lines) local ou une page web, appliquent des étapes simples
> (colonnes à garder, retirer ou renommer, filtre, tri, lignes à garder ou à sauter,
> changement de type, doublons) et **chargent le résultat dans une feuille**
> (`refreshQuery`) ; leur définition est enregistrée dans le fichier (partie XML
> personnalisée), à côté du `DataMashup` d'Excel qui, lui, reste recopié tel quel.
> La **mise en page** (`SheetModel.pageSetup` : papier, orientation, échelle ou
> ajustement en pages, marges, en-têtes et pieds, sauts de page ; zone d'impression et
> titres à répéter dans les noms définis) est lue, éditable et réécrite à partir du
> modèle ; `computePrintLayout` donne les pages d'une feuille (données d'aperçu) et
> `workbookToPdf` en tire un **PDF** sans dépendance (Helvetica, texte, remplissages,
> quadrillage), sans boîte de dialogue pour l'instant.
> L'édition collaborative temps réel est **hors périmètre** (documentée seulement) et
> les macros VBA restent exclues. Le tout est vérifié par openpyxl et le harnais
> LibreOffice. Voir `docs/ROADMAP.md`.

## Pourquoi ce projet n'est pas « Excel à 100 % »

Personne ne l'est, pas même LibreOffice après vingt-cinq ans. « Compatible » n'est
pas une affirmation mais une **mesure** : ce dépôt produit cette mesure
(`@cellforge/xlsx-io` renvoie un `CompatibilityReport` à chaque lecture et à
chaque écriture) au lieu de la promettre. Le périmètre visé est le **niveau N1**
étendu aux graphiques courants : valeurs, formules usuelles, formats numériques,
mise en forme, fusions, volets figés, noms définis, graphiques DrawingML
éditables — sans macros ni tableaux croisés.

## Démarrer

```bash
pnpm install
pnpm dev              # lance l'application avec rechargement du renderer
pnpm test             # la suite complète : modèle, dates, styles, regroupements, paquet, récupération, recherche, écriture des fichiers, menu, xlsx, CSV
pnpm typecheck        # tous les paquets, TypeScript strict
pnpm --filter @cellforge/desktop smoke   # prouve que l'application démarre
pnpm --filter @cellforge/desktop smoke:recovery   # joue le plantage : écriture de la copie de secours, puis reprise au lancement suivant
pnpm --filter @cellforge/desktop smoke:roundtrip   # prouve qu'un document va sur le disque et revient
pnpm --filter @cellforge/desktop smoke:find   # prouve qu'une recherche amène vraiment la sélection sur ses trouvailles
pnpm --filter @cellforge/desktop smoke:model   # prouve qu'un document riche survit à la vraie grille, chargé puis modifié, champ par champ
pnpm --filter @cellforge/desktop smoke:packaged   # rejoue les cinq contrôles contre le binaire empaqueté (après pnpm package:mac)
pnpm --filter @cellforge/desktop smoke:corpus     # ouvre vos classeurs de fixtures/private/ et vérifie que la grille les rend tels quels
pnpm package:win      # installeur NSIS + portable (idem mac / linux) ; voir docs/DISTRIBUTION.md
```

Quatre harnais tournent sans Excel et sans Windows : le lecteur indépendant, la
**matrice relue ailleurs** (les huit classeurs de référence écrits par
l'application, vérifiés par 184 attentes d'openpyxl), l'**écrivain étranger**
(openpyxl écrit, notre lecteur lit), et le harnais de corpus — qui prend un classeur, le réenregistre trois fois, et exige
qu'un fichier dont le rapport n'annonçait aucune perte n'ait pas changé. Il
mesure déjà huit classeurs de référence couvrant la matrice N1, plus quatre-vingts
classeurs tirés au hasard qui en combinent les axes, et mesure les tiens dès que
tu les déposes.

```bash
pnpm setup:verify     # crée .cache/venv et installe openpyxl
pnpm verify:xlsx      # écrit un classeur de référence et le fait relire

mkdir -p fixtures/private && cp ~/mes-classeurs/*.xlsx fixtures/private/
pnpm test             # le corpus privé est mesuré ; sans lui, la suite se saute
```

Le contrôle d'échange avec le vrai Excel demande Excel installé. Les deux étapes
sont les mêmes sur les deux plateformes :

```powershell
powershell -File tools/excel/make-fixture.ps1 -Path .cache/e2e/source.xlsx    # Windows
```
```bash
osascript tools/excel/make-fixture.applescript "$PWD/.cache/e2e/source.xlsx"  # macOS
```
```bash
pnpm vitest run tools/excel/test/exchange.test.ts     # lit, modifie, écrit
```

Sur macOS, **la première moitié a tourné** : Excel a écrit le classeur de
référence et les quatre attentes passent. La seconde — Excel rouvre ce que nous
avons écrit — reste à faire : Excel est sandboxé et n'ouvre aucun document hors
de son conteneur. `docs/DISTRIBUTION.md` détaille les trois voies essayées.

Si le téléchargement du binaire Electron est bloqué par une politique locale,
place le cache dans le dépôt : `electron_config_cache=.cache/electron`.

## Structure

| Paquet | Rôle |
| --- | --- |
| `@cellforge/model` | Modèle documentaire : adresses A1, cellules creuses, feuilles, styles, dates 1900/1904. Aucune dépendance, ni DOM ni Node. |
| `@cellforge/xlsx-io` | Lecture, écriture et rapport de compatibilité. Isomorphe : tourne dans un worker du renderer comme sous Node. |
| `@cellforge/grid-ui` | La surface tableur : grille Univer, barre de formule, barre d'état, thème clair/sombre, i18n fr/en. |
| `@cellforge/engine` | Contrat du moteur de calcul (`IEnginePort`), protocole du worker, et un évaluateur de formules en JavaScript pur (`FormulaEngine`) : `FILTER`, `SORT`, `SORTBY`, `UNIQUE`, `SEQUENCE`, `XLOOKUP`, `LET`, `LAMBDA` et débordement (`D` / `F`). |
| `@cellforge/desktop` | Processus principal Electron, pont preload, renderer, scripts de build et de packaging. |

## Décisions techniques (et pourquoi)

| Sujet | Choix | Raison |
| --- | --- | --- |
| Coque | **Electron 44** | Un seul moteur de rendu sur les trois OS : l'identité visuelle devient une propriété testable au lieu d'une matrice par plateforme. Tauri embarque WebView2, WKWebView **et** WebKitGTK, dont les divergences (polices, canvas, performances) se paient en permanence. |
| Grille | **Univer 1.0 OSS** (Apache-2.0) | Rendu canvas conçu pour de grandes surfaces, barre de formule et onglets déjà présents, mode headless pour les tests. Sa limite est assumée : l'import/export `.xlsx` est dans l'offre Pro, donc **nous l'écrivons nous-mêmes**. |
| `.xlsx` | **`xlsx-format` 2.4.5** (Apache-2.0, zéro dépendance) | Écrit les styles (polices, remplissages, bordures, alignements), les formats numériques et les volets figés — ce que SheetJS CE réserve à sa version Pro. |
| Écartés | SheetJS CE (registre npm figé, styles payants), ExcelJS (non maintenu depuis 2023), HyperFormula (GPLv3 ou licence commerciale), Glide Data Grid (dernière version en février 2024, React ≤ 18) | Voir `docs/LICENSING.md`. |

## Documentation

- [`docs/ARCHITECTURE.md`](docs/ARCHITECTURE.md) — couches, flux de données, règles de propriété, pièges Electron rencontrés.
- [`docs/COMPATIBILITY.md`](docs/COMPATIBILITY.md) — ce qui est préservé, dégradé, perdu, et comment c'est mesuré.
- [`docs/SHORTCUTS.md`](docs/SHORTCUTS.md) — raccourcis de l'application, presse-papiers, et ce qui appartient à la grille.
- [`docs/LICENSING.md`](docs/LICENSING.md) — licences de toutes les dépendances.
- [`docs/ROADMAP.md`](docs/ROADMAP.md) — phases, critères de sortie, budget.
- [`tools/corpus/README.md`](tools/corpus/README.md) — la matrice, le tirage au hasard, et comment alimenter le corpus privé.
- [`tools/xlsx-verify/README.md`](tools/xlsx-verify/README.md) — les harnais de vérification indépendante, et la règle du cas négatif.

## Ce qu'il reste à faire (extrait)

1. **Installeurs Windows et Linux** : le `.dmg` macOS se construit sur un poste
   macOS (non signé), mais NSIS, AppImage et deb demandent leur système, ou une
   matrice CI qui n'existe pas encore.
2. **Signature** : certificat Authenticode et compte Apple Developer — décision
   du propriétaire du produit.
3. **Macros VBA** : seul élément de fichier encore perdu, et par décision. Un
   projet de macros n'a de sens que dans un classeur qui se déclare
   « macro-enabled », donc dans un `.xlsm`.
4. **Harnais différentiel Excel** : `tools/excel/` compare déjà un aller-retour
   réel ; il reste à automatiser `CalculateFullRebuild()` et la comparaison
   cellule à cellule sur un corpus. Les deux lecteurs indépendants
   (`tools/xlsx-verify/`) couvrent une partie du besoin partout où Excel n'est pas
   installé, sans le remplacer.
5. **Corpus réel** : 10 à 20 `.xlsx` du quotidien, conservés hors dépôt. Sans eux,
   « compatible » reste une définition théorique.
