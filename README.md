# CellForge

> Version `0.1.0` — mis à jour le 03/12/2026.

Tableur desktop pour **Windows 11, macOS et Linux**, avec import/export `.xlsx`
fidèle et un **rapport de compatibilité** qui dit la vérité sur ce qui est perdu.

> État : **phases 2 et 4 livrées, phase 3 par lots** — parité Excel/LibreOffice
> hors macros VBA. L'application démarre, ouvre, édite et réenregistre des
> `.xlsx` avec sa barre d'outils de mise en forme, sa poignée de recopie, sa
> recherche multi-onglets, sa reprise après arrêt brutal et son presse-papiers
> compatible Excel ; elle importe et exporte aussi des CSV.
> La couche OOXML maison préserve et réécrit les styles étendus, graphiques
> 2D/3D, tableaux croisés dynamiques, tableaux structurés, tableaux dynamiques
> (`_xlfn.` / débordement), notes, images/formes simples, liaisons externes,
> requêtes d'import et mise en page, tout en recopiant à l'octet près les objets
> d'un autre outil qu'elle ne remodèle pas. L'édition collaborative temps réel
> est **hors périmètre** et les macros VBA restent exclues. Voir
> [`docs/ROADMAP.md`](docs/ROADMAP.md).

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
pnpm package:mac                                   # image disque universelle macOS (idem package:win / package:linux sur leur OS)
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

- **Édition tableur complète** : grille canvas Univer 1.6.2 OSS, barre de formule (`fx`), poignée de recopie, onglets de feuilles, barre d'état (`Nombre`, `Somme`, `Moyenne`), thème clair/sombre adapté au système, i18n `fr` / `en`.
- **Ouverture et enregistrement sécurisés hors thread UI** : sérialisation `.xlsx`/CSV/PDF et calcul solveur déportés dans un Web Worker (`io-worker.ts`), écriture atomique (`writeFileAtomic`), liste blanche de chemins IPC (`workbook`/`csv`/`pdf`), liste des 10 fichiers récents, copie de secours automatique toutes les 20 s dans `<userData>/recovery/`, protection contre l'écrasement des classeurs à macros (`.xlsm`, `.xlsb`, `.xltm`, `.xlam`).
- **Graphiques interactifs** : insertion et édition (`Cmd+Shift+G` / `Ctrl+Shift+G`) des 10 types DrawingML (histogramme/colonnes, barres, lignes, secteurs, anneau, aires, nuage de points, radar simple ou rempli, bulles, surface), empilement (`clustered`/`stacked`/`percentStacked`), étiquettes de données, courbe de tendance linéaire OLS et 6 variantes 3D ; déplacement, redimensionnement et conservation à l'octet près des graphiques non supportés (combinés, boursiers).
- **Dialogues Phase 5 intégrés** : mise en page et export PDF vectoriel (`Cmd/Ctrl+P`, avec bordures, remplissages et graphiques), tableaux structurés (`Cmd/Ctrl+T`), tableaux croisés dynamiques, notes de cellule, formes vectorielles et images locales, requêtes d'import CSV/JSON/Web (protégées contre le SSRF par `safe-fetch.ts`), liaisons externes, valeur cible et solveur (`Outils`).
- **Recherche et presse-papiers** : recherche multi-onglets insensible à la casse sur les valeurs affichées (`Cmd+F` / `Ctrl+F`) ; copier/couper/coller compatible Excel en double représentation `text/html` (`x:num`, `x:fmla`) + `text/plain` (TSV).
- **CSV** : import avec détection de dialecte (`,`, `;`, `\t`, `|`, directive `sep=`, décodage UTF-8 / repli Windows-1252) et export UTF-8 avec BOM de la feuille active.
- **Rapport de compatibilité** : bandeau d'avertissement traduit (`fr`/`en`) listant toute dégradation ou perte avant enregistrement.

### Couche OOXML, modèle et moteur (`@cellforge/model`, `@cellforge/xlsx-io`, `@cellforge/engine`)

- **Styles étendus et structure** : italique, soulignements (simple, double, comptable), barré, exposant/indice, couleurs de thème + teintes, remplissages à motif et dégradés, toutes bordures dont diagonales, alignements exotiques, rotation/retrait, protection de cellule (`locked`/`hidden`), formats par défaut de lignes/colonnes (`rowStyles`/`colStyles`), regroupements de lignes/colonnes, couleur d'onglet, filtre automatique, réglages de vue, sélections, volets figés et fractionnés.
- **Fidélité hybride modulaire (`ooxml-{shared,props,styles,structure,preserved}.ts`)** : recopie à l'octet près des parties tierces (MFC, validation, protection, `<dxfs>`, dessins/formes/images d'autres outils, commentaires tiers, TCD importés non remodelables, tableaux tiers, `DataMashup`).
- **Moteur headless et calcul incrémental** : évaluation dans la grille et dans `FormulaEngine` (`FILTER`, `SORT`, `SORTBY`, `UNIQUE`, `SEQUENCE`, `XLOOKUP`, `LET`, `LAMBDA`, `SUBTOTAL`, noms définis, références structurées de tableaux), graphe de dépendances statique AST (`IncrementalWorkbookCalculator`), valeur cible (`goalSeekWorkbook`), solveur Simplexe / entier / non linéaire (`solveWorkbook`) et export PDF 1.4 vectoriel (`workbookToPdf`).

## Aperçu

![Aperçu visuel et architecture — cellforge](docs/apercu.png)

> *Fiche visuelle générée depuis la documentation vérifiée (remplaçable par une capture d'écran native lors d'un lancement interactif).*

## Documentation

### Les sept documents obligatoires

| Document | Contenu |
| --- | --- |
| [`README.md`](README.md) | Objet, démarrage rapide, fonctionnalités, index documentaire, structure et validation (ce fichier). |
| [`AGENTS.md`](AGENTS.md) | Guide pour agents IA : stack, commandes, structure, conventions, pièges/invariants, points d'extension et état au 01/12/2026. |
| [`docs/ARCHITECTURE.md`](docs/ARCHITECTURE.md) | Couches, flux principal, schéma Mermaid, modèle de données, couche OOXML hybride, processus Electron, décisions et limites. |
| [`docs/EXPLOITATION.md`](docs/EXPLOITATION.md) | Prérequis, ports (`PORTS.md`), démarrage/arrêt, vérification, données `<userData>`, dépannage, sécurité et mises à jour. |
| [`docs/UTILISATION.md`](docs/UTILISATION.md) | Guide utilisateur pas à pas : interface, édition, graphiques, CSV, compatibilité, reprise après crash, erreurs fréquentes et FAQ. |
| [`docs/FORMAT-DONNEES.md`](docs/FORMAT-DONNEES.md) | Contrat réel `.xlsx`/OOXML, estampille CellForge, `WorkbookModel`, `CompatibilityReport`, CSV, presse-papiers, `preferences.json`, `recovery.json`, IPC et plafonds. |
| [`docs/TESTS.md`](docs/TESTS.md) | Stratégie de test, environnement du 01/12/2026, commandes, couverture mesurée, limites, recette manuelle et checklist. |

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
│   ├── grid-ui/           # Intégration Univer 1.0 OSS, AppShell, ChartLayer
│   └── engine/            # IEnginePort, FormulaEngine, valeur cible, solveur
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

Contrôles vérifiés sur macOS (`arm64`, Node `v22.23.4`, pnpm `11.7.0`) le **03/12/2026** (détail dans [`docs/TESTS.md`](docs/TESTS.md)) :

- `pnpm audit` : **0 vulnérabilité** ;
- `pnpm lint` : **OK** (`cellforge lint ok`) ;
- `pnpm typecheck` : **OK** (5 paquets workspace + `tools/tsconfig.json`, TypeScript `7.0.2` strict) ;
- `pnpm test:coverage` : **113 fichiers / 1 355 tests passés** (dont 4 suites DOM React `jsdom`, les 21 classeurs de `fixtures/private/`, 80 graines de fuzzing Phase 5, `openpyxl 3.1.5` + `Pillow 11.3.0`, LibreOffice headless `26.8.1.1` et les 4 tests sur `.cache/e2e/source.xlsx` ; 16 tests de repli « outil absent » ignorés) ;
- Couverture V8 (`vitest.config.ts`) : **93,59 %** lignes sur `model`, **89,88 %** sur `xlsx-io`, **96,58 % / 92,61 % / 88,38 %** sur `engine`, **72,36 %** sur `grid-ui`, **54,44 %** sur `desktop/main`, **35,58 %** sur `desktop/renderer`, **79,91 %** instructions / **83,50 %** lignes au global ;
- Smokes Electron (`45.6.0` + Univer `1.6.2`) : `smoke`, `smoke:find`, `smoke:roundtrip`, `smoke:model`, `smoke:recovery` (**5/5 passés** sur les sources **et 5/5 sur `smoke:packaged`**) ;
- Empaquetage macOS universel : `apps/desktop/release/CellForge-0.1.0-universal.dmg` (**214 Mo**, `app.asar` **28 fichiers / 8,6 Mo** avec `dist/THIRD-PARTY-NOTICES.txt`, empreinte dans `SHA256SUMS.txt`) ;
- Capture d'écran UI : `docs/apercu.png` en place et `check_docs.py --strict` renvoie `[OK]` (0 erreur).

## Ce qu'il reste à faire (extrait)

1. **Installeurs Windows et Linux** : `CellForge-0.1.0-universal.dmg` est construit et vérifié sur macOS (non signé), mais NSIS/portable et AppImage/deb demandent leur système hôte.
2. **Signature et icône finale** : certificat Authenticode, identité Apple Developer / notarisation et icône définitive — reportés par décision du propriétaire (13/10/2026).
3. **Macros VBA** : exclues par décision (exigeraient l'écriture `.xlsm`).
4. **Seconde moitié Excel macOS** : Excel macOS est sandboxé et bloque la réouverture automatisée de `.cache/e2e/roundtrip.xlsx` ; le cycle complet fonctionne sous Windows via `tools/excel/verify-roundtrip.ps1`.
