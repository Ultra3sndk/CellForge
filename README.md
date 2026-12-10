# CellForge

> Version `1.1.1` (build `3`) — mis à jour le 10/12/2026.

Tableur desktop pour **Windows 11, macOS et Linux**, avec import/export `.xlsx`
fidèle et un **rapport de compatibilité** qui dit la vérité sur ce qui est perdu.

> État : **phases 2 à 5 et Paliers 1, 2, 3 et 4 de parité Excel livrés** (hors
> macros VBA et collaboration temps réel). L'application démarre, ouvre, édite et
> réenregistre des `.xlsx` (y compris les classeurs **chiffrés par mot de passe
> ECMA-376 Agile AES-256 / Standard AES-128**) avec la grille Univer `1.6.2` OSS, son interface
> harmonisée Forge Suite (thème clair/sombre, palette de commandes `Cmd/Ctrl+Shift+P`,
> guide des raccourcis `Cmd/Ctrl+/`, 24 raccourcis natifs), sa recherche et
> remplacement, sa reprise après arrêt brutal et son presse-papiers compatible
> Excel ; elle importe et exporte aussi CSV et PDF vectoriel (images JPEG & PNG avec `/SMask` + jeux d'icônes).
> La couche OOXML maison préserve et réécrit styles étendus, texte riche
> multi-segments, mise en forme conditionnelle (13 types dont jeux d'icônes), validation des données,
> protection de feuille interactive, sparklines `x14`, graphiques 2D/3D et combinés, tableaux croisés dynamiques
> (volet latéral interactif, champs calculés, segments *slicers* et *drill-down*), tableaux structurés, tableaux dynamiques
> (`_xlfn.` / débordement), notes, commentaires en fil modernes (`xl/threadedComments/`), images/formes simples, liaisons externes,
> requêtes d'import (CSV/JSON/HTML + transformations avancées), modèles Solveur
> (`solver_*`), scripts d'automatisation isolés (`customXml`) et mise en page,
> tout en recopiant à l'octet près les objets d'un autre outil qu'elle ne
> remodèle pas. Voir [`docs/ROADMAP.md`](docs/ROADMAP.md).

## Pourquoi ce projet n'est pas « Excel à 100 % »

Personne ne l'est, pas même LibreOffice après vingt-cinq ans. « Compatible » n'est
pas une affirmation mais une **mesure** : ce dépôt produit cette mesure
(`@cellforge/xlsx-io` renvoie un `CompatibilityReport` à chaque lecture et à
chaque écriture) au lieu de la promettre. Le périmètre couvre les classeurs
`.xlsx` modernes (valeurs, formules et tableaux dynamiques, formats numériques,
styles complets, fusions, volets figés/fractionnés, noms définis, graphiques
DrawingML éditables, TCD, tableaux structurés, notes, images/formes, liaisons
externes, mise en page) — **sans macros VBA** (un `.xlsm` ouvert s'enregistre en
copie `.xlsx` sans écraser l'original).

## Démarrage rapide

Prérequis : **Node.js `>= 22.19`** et **pnpm `11+`** (`packageManager: pnpm@11.7.0`).

```bash
pnpm install
pnpm dev              # lance l'application avec rechargement du renderer
pnpm lint             # garde-fous locaux (empaquetage non signé, CSP, harnais)
pnpm typecheck        # tous les paquets + tools/, TypeScript strict
pnpm test             # suite complète : modèle, xlsx-io, engine, grid-ui, desktop, corpus, vérificateurs
```

Contrôles de fumée Electron et empaquetage (voir [`docs/EXPLOITATION.md`](docs/EXPLOITATION.md) et [`docs/DISTRIBUTION.md`](docs/DISTRIBUTION.md)) :

```bash
pnpm --filter @cellforge/desktop smoke             # prouve que l'application démarre
pnpm --filter @cellforge/desktop smoke:recovery    # joue le plantage : copie de secours, puis reprise au lancement suivant
pnpm --filter @cellforge/desktop smoke:roundtrip   # prouve qu'un document va sur le disque et revient
pnpm --filter @cellforge/desktop smoke:find        # prouve qu'une recherche amène vraiment la sélection sur ses trouvailles
pnpm --filter @cellforge/desktop smoke:model       # prouve qu'un document riche survit à la vraie grille et recalcule
pnpm --filter @cellforge/desktop smoke:packaged    # rejoue les cinq contrôles contre le binaire empaqueté
pnpm --filter @cellforge/desktop smoke:corpus      # ouvre vos classeurs de fixtures/private/ dans la grille
pnpm package:mac                                   # image disque universelle macOS (non signée par défaut ; idem package:win / package:linux)
./scripts/distribute.sh                            # macOS : signature Developer ID + notarisation Apple + DMG + latest.json
./scripts/publish.sh                               # publication Git + latest.json + tag vX.Y.Z vers GitHub (Ultra3sndk/CellForge)
pnpm checksum:release                              # écrit apps/desktop/release/SHA256SUMS.txt
```

Harnais indépendants (sans Excel ni Windows requis) :

```bash
pnpm setup:verify         # crée .cache/venv et installe openpyxl + pillow
pnpm verify:xlsx          # relit les classeurs écrits par CellForge avec openpyxl et audite le paquet
pnpm verify:libreoffice   # différentiel LibreOffice headless (sauté si soffice est absent)

mkdir -p fixtures/private && cp ~/mes-classeurs/*.xlsx fixtures/private/
pnpm test                 # le corpus privé est mesuré ; sans lui, la suite se saute
```

Si le téléchargement du binaire Electron est bloqué par une politique locale,
utiliser le cache dans le dépôt : `electron_config_cache=.cache/electron`.

## Fonctionnalités

### Interface desktop (`@cellforge/desktop` + `@cellforge/grid-ui`)

- **Édition tableur complète et confort Forge Suite** : grille canvas Univer `1.6.2` OSS, barre de formule (`fx`), poignée de recopie, onglets de feuilles, barre d'état (`Nombre`, `Somme`, `Moyenne`), thème Système/Clair/Sombre, palette de commandes (`Cmd/Ctrl+Shift+P`), guide des raccourcis (`Cmd/Ctrl+/`), i18n `fr` / `en`.
- **Ouverture et enregistrement sécurisés hors thread UI** : sérialisation `.xlsx`/CSV/PDF et calcul solveur déportés dans un Web Worker (`io-worker.ts`), écriture atomique (`writeFileAtomic`), liste blanche de chemins IPC (`workbook`/`csv`/`pdf`), liste des 10 fichiers récents, copie de secours automatique toutes les 20 s dans `<userData>/recovery/`, protection contre l'écrasement des classeurs à macros (`.xlsm`, `.xlsb`, `.xltm`, `.xlam`).
- **Productivité Excel quotidienne (Palier 1)** : tri multicolonne et filtre automatique interactif en en-tête (`Cmd/Ctrl+Shift+F`), mise en forme conditionnelle (12 types dont barres de données et nuances de couleurs), validation des données avec listes déroulantes en cellule, rechercher et remplacer (`Cmd/Ctrl+H`), collage spécial (`Cmd/Ctrl+Shift+V`, 9 modes), liens hypertexte (`Cmd/Ctrl+K`), gestionnaire de noms (`Cmd/Ctrl+F3`), suppression de doublons, texte en colonnes et volets figés.
- **Objets visuels, TCD et reporting Pro (Palier 2)** : sparklines en cellule (`line`, `column`, `winLoss`), graphiques 2D/3D et **combinés** (colonnes + ligne à axe secondaire, titres/bornes/échelle log des axes), calques interactifs d'images/formes et de notes de cellule, **volet latéral TCD** (filtres de valeurs et regroupements numériques ou année/mois), **aperçu visuel paginé**, impression directe et export **PDF 1.4 vectoriel** (bordures, MFC, sparklines, formes, images JPEG `/DCTDecode` et graphiques).
- **Analytique, texte riche et automatisation (Palier 3)** : **audit de formules** avec flèches SVG antécédents/dépendants et évaluation pas à pas (`Cmd/Ctrl+Shift+A`), bascule « Afficher les formules » (`` Cmd/Ctrl+` ``), **texte riche multi-segments** en cellule, **remplissage instantané Flash Fill** (`Cmd/Ctrl+E`), requêtes d'import CSV/JSON/**tables HTML** (colonnes calculées, groupements, fusion/ajout, aperçu), persistance du Solveur (`solver_*`) avec **rapport de réponse et sensibilité**, et **scripts d'automatisation JavaScript** isolés (`customXml`).
- **Excel Pro : sécurité, PDF PNG, TCD avancés, MFC & 275 fonctions (Palier 4)** : **export PDF Pro** (décodeur PNG natif `/FlateDecode` + transparence `/SMask` aux côtés du JPEG, et jeux d'icônes vectoriels), **protection de feuille interactive** (`Outils ▸ Protéger la feuille…`, verrouillage dans la grille, hachage XOR Excel 16 bits, estampille `PROTECTION_EXT_URI`), **chiffrement `.xlsx` par mot de passe** (`Fichier ▸ Enregistrer avec mot de passe…`, ouverture & écriture **ECMA-376 Agile AES-256-CBC + SHA-512** et lecture Standard AES-128-ECB, zéro `node:*`), **segments interactifs de TCD** (`SlicerLayer`), **champs calculés** et **drill-down** vers feuille de détail, **jeux d'icônes MFC** (`iconSet`, 6 familles SVG), **commentaires en fil modernes** (`xl/threadedComments/` + `xl/persons/person.xml`), références 3D multi-feuilles (`Jan:Mar!A1`), plages colonnes/lignes entières (`A:A`, `1:1`), formes dynamiques (`INDIRECT`, `OFFSET`, `ROW`, `COLUMN`, `FORMULATEXT`…) et **275 fonctions Excel natives** dans `@cellforge/engine`.
- **Presse-papiers & CSV** : copier/couper/coller compatible Excel en double représentation `text/html` (`x:num`, `x:fmla`) + `text/plain` (TSV) ; import CSV avec détection de dialecte (`,`, `;`, `\t`, `|`, `sep=`, UTF-8 / Windows-1252) et export UTF-8 avec BOM.
- **Mise à jour automatique 1-clic (style SwissNews)** : vérification toutes les 6 h sur le manifeste public `latest.json` (`Ultra3sndk/CellForge`), pastille interactive dans l'en-tête (`v1.1.1` / `À jour` / `MAJ v…`) et raccourci `Cmd/Ctrl+U` ; sous macOS, téléchargement du DMG universel notarisé, vérification SHA-256 + `codesign --verify --deep --strict` + `Identifier=com.cellforge.app` + `TeamIdentifier=27UVP5RX47`, remplacement atomique et relance automatique.
- **Rapport de compatibilité** : bandeau d'avertissement traduit (`fr`/`en`) listant toute dégradation ou perte avant enregistrement.

### Couche OOXML, modèle et moteur (`@cellforge/model`, `@cellforge/xlsx-io`, `@cellforge/engine`)

- **Styles étendus, texte riche et structure** : italique, soulignements (simple, double, comptable), barré, exposant/indice, texte riche multi-segments (`<si><r>`), couleurs de thème + teintes, remplissages à motif et dégradés, toutes bordures dont diagonales, alignements exotiques, rotation/retrait, protection de cellule (`locked`/`hidden`), formats par défaut de lignes/colonnes (`rowStyles`/`colStyles`), regroupements, couleur d'onglet, filtre automatique, réglages de vue, sélections, volets figés et fractionnés.
- **Fidélité hybride modulaire (`ooxml-{shared,props,styles,structure,preserved}.ts`, `rules.ts`, `sparklines.ts`, `rich-text.ts`, `scripts.ts`, `protection.ts`, `threaded-comments.ts`, `slicers.ts`, `encryption.ts`, `hash.ts`)** : estampillage sélectif (`urn:cellforge:stamp:1` & `PROTECTION_EXT_URI`) pour MFC/jeux d'icônes, validation, protection, sparklines `x14`, tableaux, commentaires, commentaires en fil, dessins ; chiffrement ECMA-376 Agile AES-256 / Standard AES-128 pur TS + WebCrypto (zéro `node:*`) ; recopie à l'octet près de toute partie étrangère (`DataMashup`, commentaires/fils tiers, TCD importés non remodelables, protection étrangère, etc.).
- **Moteur headless étendu (275 fonctions natives) et calcul incrémental** : `FormulaEngine` (tableaux dynamiques, références 3D `Jan:Mar!A1`, colonnes/lignes entières `A:A`/`1:1`, formes dynamiques `INDIRECT`/`OFFSET`/`ROW`/`COLUMN`/`AREAS`/`ISREF`/`FORMULATEXT`/`ISFORMULA`, `GROUPBY`/`PIVOTBY`, `IFS`/`SWITCH`/`CHOOSE`, `*IF`/`*IFS`, probabilités & stats avancées, `VLOOKUP`/`HLOOKUP`/`MATCH`/`XLOOKUP`, `TAKE`/`DROP`/`TOCOL`/`TOROW`/`CHOOSECOLS`/`CHOOSEROWS`/`EXPAND`/`WRAPROWS`/`WRAPCOLS`, texte/regex, ingénierie/bitwise, dates sérielles, finance avancée `XIRR`/`XNPV`/`RATE`/`MIRR`), graphe de dépendances AST (`IncrementalWorkbookCalculator`), audit de formules (`auditCellFormula`), valeur cible, solveur Simplexe / entier / non linéaire avec persistance `solver_*` et rapport, exécuteur isolé de scripts (`runWorkbookScript`), et export PDF 1.4 vectoriel (`workbookToPdf`, JPEG + PNG `/SMask` + icônes MFC).

## Aperçu

![Aperçu visuel et architecture — cellforge](docs/apercu.png)

> *Fiche visuelle générée depuis la documentation vérifiée (remplaçable par une capture d'écran native lors d'un lancement interactif).*

## Documentation

### Les sept documents obligatoires

| Document | Contenu |
| --- | --- |
| [`README.md`](README.md) | Objet, démarrage rapide, fonctionnalités, index documentaire, structure et validation (ce fichier). |
| [`AGENTS.md`](AGENTS.md) | Guide pour agents IA : stack, commandes, structure, conventions, pièges/invariants, points d'extension et état au 10/12/2026. |
| [`docs/ARCHITECTURE.md`](docs/ARCHITECTURE.md) | Couches, flux principal, schéma Mermaid, modèle de données, couche OOXML hybride, processus Electron, décisions et limites. |
| [`docs/EXPLOITATION.md`](docs/EXPLOITATION.md) | Prérequis, ports (`PORTS.md`), démarrage/arrêt, vérification, données `<userData>`, dépannage, sécurité et mises à jour. |
| [`docs/UTILISATION.md`](docs/UTILISATION.md) | Guide utilisateur pas à pas : interface, édition, graphiques, CSV, compatibilité, reprise après crash, erreurs fréquentes et FAQ. |
| [`docs/FORMAT-DONNEES.md`](docs/FORMAT-DONNEES.md) | Contrat réel `.xlsx`/OOXML, estampille CellForge, `WorkbookModel`, `CompatibilityReport`, CSV, presse-papiers, `preferences.json`, `recovery.json`, IPC et plafonds. |
| [`docs/TESTS.md`](docs/TESTS.md) | Stratégie de test, environnement du 10/12/2026, commandes, couverture mesurée, limites, recette manuelle et checklist. |

### Documentation complémentaire

- [`docs/COMPATIBILITY.md`](docs/COMPATIBILITY.md) — inventaire détaillé de ce qui est préservé, dégradé, perdu, et fichiers de test associés.
- [`docs/SHORTCUTS.md`](docs/SHORTCUTS.md) — raccourcis clavier de l'application, recherche, presse-papiers et grille.
- [`docs/DISTRIBUTION.md`](docs/DISTRIBUTION.md) — installeurs, audit d'archive `app.asar`, modèle de menace privé et état Excel/macOS.
- [`docs/LICENSING.md`](docs/LICENSING.md) — licences permissives de toutes les dépendances et choix écartés.
- [`docs/ROADMAP.md`](docs/ROADMAP.md) — phases, critères de sortie et historique des livraisons.
- [`tools/corpus/README.md`](tools/corpus/README.md) — matrice N1, fuzzing reproductible et corpus privé.
- [`tools/xlsx-verify/README.md`](tools/xlsx-verify/README.md) — harnais indépendants Python/openpyxl et règle du cas négatif.
- [`tools/libreoffice/README.md`](tools/libreoffice/README.md) — harnais différentiel LibreOffice headless et écarts documentés.

## Structure

| Paquet | Rôle |
| --- | --- |
| `@cellforge/model` | Modèle documentaire : adresses A1, cellules creuses, feuilles, styles, dates 1900/1904, objets OOXML. Aucune dépendance, ni DOM ni Node. |
| `@cellforge/xlsx-io` | Lecture, écriture hybride, rapport de compatibilité, CSV, PDF 1.4, requêtes. Isomorphe : tourne dans le renderer comme sous Node. |
| `@cellforge/grid-ui` | Surface tableur : grille Univer, barre de formule, calque graphiques, recherche, presse-papiers, barre d'état, thème clair/sombre, i18n `fr`/`en`. |
| `@cellforge/engine` | Contrat du moteur (`IEnginePort`), protocole worker, `FormulaEngine` (tableaux dynamiques), valeur cible et solveur. |
| `@cellforge/desktop` | Processus principal Electron, pont preload CJS sandboxé, renderer React, scripts de build, smokes et packaging. |

```text
cellforge/
├── README.md
├── AGENTS.md
├── package.json
├── pnpm-workspace.yaml
├── vitest.config.ts
├── apps/desktop/          # Electron main (ESM), preload (CJS), renderer (Vite/React), scripts smoke & package
├── packages/
│   ├── model/             # Modèle pur WorkbookModel sans dépendance
│   ├── xlsx-io/           # Couche OOXML hybride, CSV, PDF, compatibilité
│   ├── grid-ui/           # Intégration Univer 1.6.2 OSS, AppShell, calques et dialogues Paliers 1–4
│   └── engine/            # IEnginePort, FormulaEngine (275 fonctions), audit, solveur, scripts isolés
├── tools/
│   ├── corpus/            # Matrice N1, fuzzing, échelle, corpus privé
│   ├── xlsx-verify/       # Vérificateurs Python (openpyxl, zipfile, ElementTree, Pillow)
│   ├── libreoffice/       # Harnais différentiel soffice --headless
│   └── excel/             # Scripts PowerShell COM (Windows) et AppleScript (macOS)
├── scripts/               # lint.mjs, checksum-release.mjs
└── docs/                  # Documentation obligatoire et complémentaire
```

## Décisions techniques (et pourquoi)

| Sujet | Choix | Raison |
| --- | --- | --- |
| Coque | **Electron 45** | Un seul moteur de rendu sur les trois OS : l'identité visuelle devient une propriété testable au lieu d'une matrice par plateforme. |
| Grille | **Univer 1.6.2 OSS** (Apache-2.0) | Rendu canvas conçu pour de grandes surfaces, barre de formule et onglets intégrés ; la couche `.xlsx` (hors OSS) est implémentée dans `@cellforge/xlsx-io`. |
| `.xlsx` | **`xlsx-format` 2.4.6** + couche OOXML maison (Apache-2.0 / MIT) | Base légère sans dépendance complétée par des modules isolés et testés pour tous les manques OOXML et la recopie à l'octet près. |
| Écartés | SheetJS CE (styles payants, registre figé), ExcelJS (non maintenu), HyperFormula (GPLv3/commercial), Glide Data Grid (React ≤ 18) | Voir [`docs/LICENSING.md`](docs/LICENSING.md). |

## Validation

Contrôles vérifiés sur macOS (`arm64`, Node `v22.23.4`, pnpm `11.7.0`) le **10/12/2026** (détail dans [`docs/TESTS.md`](docs/TESTS.md)) :

- `pnpm audit` : **0 vulnérabilité** ;
- `pnpm lint` : **OK** (`cellforge lint ok`) ;
- `pnpm typecheck` : **OK** (5 paquets workspace + `tools/tsconfig.json`, TypeScript `7.0.2` strict) ;
- Suite complète + corpus + harnais (`pnpm test:coverage`) : **134 fichiers / 1 453 tests réussis** (20 tests de repli « outil absent » ignorés car `.cache/venv` et `soffice` sont actifs ; 21 classeurs privés, 80 graines de fuzzing, 17 suites `openpyxl 3.1.5` + `Pillow 11.3.0` dont `verify_palier4.py`, 7 suites LibreOffice headless `26.8.1.1`, `excel-parity.test.ts` ; tous les seuils bloquants V8 passés : `82,12 %` lignes global, `91,16 %` modèle, `89,23 %` xlsx-io, `93,65–100 %` moteur) ;
- Smokes Electron (`45.6.0` + Univer `1.6.2`) : **6/6 smokes sources passés** (`smoke`, `find`, `roundtrip`, `model` **85 champs**, `recovery`, `corpus` **21/21 fichiers réels** en 21,3 s) et **`smoke:packaged` 5/5 réussis** contre `CellForge.app` universel reconstruit ;
- Distribution macOS signée & notarisée (`BUILD=3 ./scripts/distribute.sh`) : `apps/desktop/release/CellForge-1.1.1-universal.dmg` (**239 Mo**, x64 + arm64, icône émeraude & or, signé **Developer ID `27UVP5RX47` + Hardened Runtime**, **notarisé et agrafé par Apple**, `spctl -a -vvv` : `accepted`, `source=Notarized Developer ID`, `SHA256SUMS.txt` et `latest.json` à jour) ;
- Capture d'écran UI : `docs/apercu.png` en place, brochure `docs/CAPACITES.html` / `docs/CellForge-capacites.pdf` régénérée et `check_docs.py --strict` renvoie `[OK]` (0 erreur).

## Ce qu'il reste à faire (extrait)

1. **Installeurs Windows et Linux** : `CellForge-1.1.1-universal.dmg` est signé, notarisé Apple et vérifié sur macOS, mais NSIS/portable (Authenticode) et AppImage/deb demandent leur système hôte.
2. **Macros VBA** : exclues par décision (exigeraient l'écriture `.xlsm`).
3. **Seconde moitié Excel macOS** : Excel macOS est sandboxé et bloque la réouverture automatisée de `.cache/e2e/roundtrip.xlsx` ; le cycle complet fonctionne sous Windows via `tools/excel/verify-roundtrip.ps1`.
