# Notes pour les agents IA — CellForge

> Mis à jour le 10/12/2026. Lire d'abord [`README.md`](README.md),
> [`docs/ARCHITECTURE.md`](docs/ARCHITECTURE.md), [`docs/EXPLOITATION.md`](docs/EXPLOITATION.md),
> [`docs/UTILISATION.md`](docs/UTILISATION.md), [`docs/FORMAT-DONNEES.md`](docs/FORMAT-DONNEES.md)
> et [`docs/TESTS.md`](docs/TESTS.md).
> Documents complémentaires : [`docs/COMPATIBILITY.md`](docs/COMPATIBILITY.md),
> [`docs/DISTRIBUTION.md`](docs/DISTRIBUTION.md), [`docs/SHORTCUTS.md`](docs/SHORTCUTS.md),
> [`docs/LICENSING.md`](docs/LICENSING.md), [`docs/ROADMAP.md`](docs/ROADMAP.md).

## Ce que fait l'application et comment elle fonctionne

CellForge est un tableur desktop multi-OS (Windows 11, macOS, Linux) centré sur l'aller-retour `.xlsx` fidèle et transparent.

- **Flux cœur** : `.xlsx` → `readWorkbook` (`@cellforge/xlsx-io`) → `WorkbookModel` (`@cellforge/model`, unique source de vérité) → `toUniverWorkbook` → grille canvas Univer (`@cellforge/grid-ui`) → édition/recalcul → `fromUniverWorkbook` (fusion conservatrice avec le modèle précédent) → `writeWorkbook` (couche OOXML hybride) → écriture atomique par le processus principal Electron (`@cellforge/desktop`).
- **Isolation** : le processus principal Electron (ESM) gère les fenêtres, menus, dialogues natifs, écritures atomiques (`writeFileAtomic`) et copies de secours (`<userData>/recovery/`). Le renderer est strictement sandboxé sans Node et ne communique que via le pont CommonJS `window.cellforge` (`preload.cts` regroupé en un seul fichier `dist/preload/preload.cjs`).
- **Rapport de compatibilité** : toute dégradation ou perte est exprimée comme données (`ReportFeature`) et affichée dans la langue de l'utilisateur (`fr`/`en`).

## Stack

- **Langage et workspace** : TypeScript `7.0.2` (mode strict + `noUnusedLocals` / `noUnusedParameters`), monorepo `pnpm` (`pnpm-workspace.yaml`, `packageManager: pnpm@11.7.0`, Node.js `>= 22.19`).
- **Application desktop (`apps/desktop`)** : Electron `45.6.0`, React `19.3.1` / React DOM `19.3.1`, Vite `8.4.1`, esbuild `0.28.2`, electron-builder `26.18.0`.
- **Grille (`packages/grid-ui`)** : Univer `1.6.2` OSS (`@univerjs/core`, `@univerjs/presets`, `@univerjs/preset-sheets-core`, `@univerjs/sheets`, Apache-2.0).
- **Couche `.xlsx` (`packages/xlsx-io`)** : `xlsx-format 2.4.6` (Apache-2.0) + `fflate 0.8.2` (MIT) + couche OOXML maison.
- **Tests et vérification** : Vitest `5.1.2`, `@vitest/coverage-v8 5.1.2` ; hors application dans `.cache/venv` : Python `openpyxl 3.1.5` et `Pillow 11.3.0` ; harnais local LibreOffice (`soffice --headless`) et scripts Excel (`tools/excel/`). Workflow de référence locale dans `.github/workflows/ci.yml` (pas de CI distante active).

## Commandes

```bash
# Installation et développement
pnpm install
pnpm dev                                       # compile main + démarre Vite + lance Electron
pnpm build                                     # nettoie dist/, compile main, bundle preload CJS, build Vite

# Qualité et tests
pnpm lint                                      # vérifie electron-builder non signé, CSP prod, harnais
pnpm typecheck                                 # tsc strict sur les 5 paquets + tools/tsconfig.json
pnpm test                                      # toutes les suites Vitest (packages, desktop, tools)
pnpm test:coverage                             # couverture V8 + seuils vitest.config.ts
pnpm vitest run packages/ apps/desktop/test    # suites unitaires rapides uniquement
pnpm vitest run tools/corpus/test              # matrice N1, fuzzing (80 graines), échelle, corpus privé

# Vérifications indépendantes
pnpm setup:verify                              # crée .cache/venv avec openpyxl + pillow
pnpm verify:xlsx                               # 17 suites openpyxl + audit paquet
pnpm verify:libreoffice                        # différentiel LibreOffice headless

# Contrôles de fumée Electron (préfixer `xvfb-run -a` sous Linux sans écran)
pnpm --filter @cellforge/desktop smoke
pnpm --filter @cellforge/desktop smoke:recovery
pnpm --filter @cellforge/desktop smoke:roundtrip
pnpm --filter @cellforge/desktop smoke:find
pnpm --filter @cellforge/desktop smoke:model
pnpm --filter @cellforge/desktop smoke:corpus
pnpm --filter @cellforge/desktop smoke:packaged

# Empaquetage, signature/notarisation macOS et publication GitHub
pnpm package:mac                               # macOS universal .dmg non signé par défaut (idem package:win / package:linux)
./scripts/distribute.sh                        # macOS : signature Developer ID + notarisation Apple + DMG + latest.json
./scripts/publish.sh                           # push branche + latest.json + tag vX.Y.Z vers remote github (Ultra3sndk/CellForge)
pnpm checksum:release                          # écrit apps/desktop/release/SHA256SUMS.txt

# Contrôle documentaire du workspace
python3 /Volumes/X/work/_standards/check_docs.py --project "/Volumes/X/work/cellforge" --strict
```

## Structure

- `apps/desktop/src/main/` : processus principal ESM (`main.ts`, `files.ts`, `recovery.ts`, `preferences.ts`, `preferences-store.ts`, `allowed-paths.ts`, `ipc-limits.ts`, `external-url.ts`, `safe-fetch.ts`, `menu-template.ts`, `menu.ts`, `dialog-copy.ts`, `auto-update.ts`).
- `apps/desktop/src/preload/preload.cts` et `apps/desktop/src/shared/ipc.cts` : pont sandboxé CJS et contrat IPC partagé.
- `apps/desktop/src/renderer/` : interface React (`App.tsx`, `app-copy.ts`, `save-path.ts`, `io-worker.ts`, `io-worker-client.ts`, `index.html`, `main.tsx`).
- `apps/desktop/scripts/` : `dev.mjs`, `build.mjs`, `generate-notices.mjs`, `package.mjs` (avec audit `app.asar` + `THIRD-PARTY-NOTICES.txt`), `print-pdf.mjs` (HTML → PDF pour docs), `application.mjs` et les 7 scripts `*-smoke.mjs`.
- `packages/model/src/` : modèle pur sans dépendance (`types.ts`, `workbook.ts`, `address.ts`, `date.ts`, `styles.ts`, `theme-colors.ts`, `values.ts`, `rules.ts`, `data-ops.ts`, `sparklines.ts`, `rich-text.ts`, `flash-fill.ts`, `scripts.ts`, `protection.ts`, `threaded-comments.ts`, `slicers.ts`, `pivot-drilldown.ts`, `charts.ts`, `pivots.ts`, `tables.ts`, `comments.ts`, `drawings.ts`, `external-links.ts`, `queries.ts`, `print.ts`, `print-layout.ts`).
- `packages/xlsx-io/src/` : `read.ts`, `write.ts`, `hash.ts`, `encryption.ts`, `ooxml.ts`, `ooxml-{shared,props,styles,structure,preserved}.ts`, `package-parts.ts`, `archive.ts`, `xml-text.ts`, `library-repairs.ts`, `report.ts`, `errors.ts`, `formula-names.ts`, `csv.ts`, `pdf.ts`, `page-setup.ts`, `rules.ts`, `sparklines.ts`, `rich-text.ts`, `scripts.ts`, `protection.ts`, `threaded-comments.ts`, `slicers.ts`, `charts.ts`, `drawings.ts`, `pivots.ts`, `tables.ts`, `comments.ts`, `external-links.ts`, `external-refresh.ts`, `queries.ts`, `query-source.ts`.
- `packages/grid-ui/src/` : `AppShell.tsx`, `CellForgeGrid.tsx`, `univer-adapter.ts`, `ChartLayer.tsx`, `ChartDialog.tsx`, `DrawingLayer.tsx`, `CommentsSparklinesLayer.tsx`, `SheetRulesLayer.tsx`, `SlicerLayer.tsx`, `AuditLayer.tsx`, `PivotSidePanel.tsx`, `PageSetupPdfDialog.tsx`, `AnalysisDialogs.tsx`, `SheetObjectsDialogs.tsx`, `DataDialogs.tsx`, `Palier1Dialogs.tsx`, `Palier3Dialogs.tsx`, `Palier4Dialogs.tsx`, `SparklineDialog.tsx`, `CommandPalette.tsx`, `chart-{data,geometry,layout,svg}.ts*`, `clipboard.ts`, `search.ts`, `commands.ts`, `model-digest.ts`, `sizes.ts`, `i18n.ts`, `styles.css`.
- `packages/engine/src/` : `ports.ts`, `worker-protocol.ts`, `worker-bridge.ts`, `null-engine.ts`, `cached-engine.ts`, `formula-engine.ts`, `formula/*` (dont `functions-extra.ts`, `functions-palier4.ts`, `audit.ts` — 275 fonctions natives), `scripts/runner.ts`, `solver/*` (`goal-seek.ts`, `simplex.ts`, `nonlinear.ts`, `workbook-solver.ts`).
- `tools/` : `corpus/` (matrice, fuzz, échelle, comparateur), `xlsx-verify/` (Python openpyxl), `libreoffice/` (`soffice` headless), `excel/` (PowerShell COM / AppleScript).
- `scripts/` : `lint.mjs`, `checksum-release.mjs`, `distribute.sh` (signature `@electron/osx-sign` par empreinte SHA-1 + notarisation/agrafage Apple + DMG + `latest.json`), `publish.sh` (publication GitHub).
- `docs/` : les 5 documents obligatoires de `docs/` + `COMPATIBILITY.md`, `DISTRIBUTION.md`, `LICENSING.md`, `ROADMAP.md`, `SHORTCUTS.md`, `CAPACITES.html`, `CellForge-capacites.pdf`.

## Conventions

- **Langue** : interface par défaut et toute la documentation en **français** ; noms de fichiers en majuscules dans `docs/`.
- **Traductions strictement typées** : i18n `fr`/`en` dans `packages/grid-ui/src/i18n.ts`, `apps/desktop/src/renderer/app-copy.ts`, `apps/desktop/src/main/menu-template.ts` et `apps/desktop/src/main/dialog-copy.ts`. Les tests (`copy.test.ts`, `app-copy.test.ts`) refusent les phrases accentuées hors dictionnaires et imposent une entrée par `ReportFeature`.
- **Manques de `xlsx-format`** : chaque manque est comblé dans un module isolé, testé et documenté dans `docs/ARCHITECTURE.md` et `docs/COMPATIBILITY.md`.
- **Cas négatif obligatoire** : tout nouveau harnais ou contrôle de compatibilité doit comporter un cas négatif prouvant qu'il échoue quand la propriété surveillée est cassée.
- **Secrets** : aucun secret, certificat ou fichier `.env` dans le dépôt.

## Pièges et invariants (ne pas casser)

1. **Source de vérité et couverture des champs** : `WorkbookModel` possède tout ce que la grille n'affiche pas. Ajouter un champ à `SheetModel` ou `WorkbookModel` sans le déclarer dans `packages/grid-ui/test/carried-fields.test.ts` et `tools/corpus/test/coverage.test.ts` casse intentionnellement la compilation TypeScript.
2. **Zéro `Date` JavaScript dans le modèle** : toujours stocker les dates comme numéros de série + `dateSystem` (`'1900' | '1904'`), en conservant `serialToParts(60) → 1900-02-29`.
3. **Erreurs Excel** : traduction des codes numériques centralisée uniquement dans `packages/xlsx-io/src/errors.ts`.
4. **Isolation des paquets** : `@cellforge/model` n'importe ni DOM ni Node ; `@cellforge/xlsx-io` n'importe aucun module `node:*` et n'accède pas au disque (vérifié par `packages/xlsx-io/test/portability.test.ts`).
5. **Pièges Electron** : ne jamais placer `await app.whenReady()` au niveau racine du main ESM (interblocage) ; garder `preload.cts` bundlé en un seul fichier CJS (`dist/preload/preload.cjs`) et `shared/ipc.cts` en CommonJS ; ne jamais hard-coder `localhost` dans la CSP de `apps/desktop/src/renderer/index.html` (`pnpm lint` et `csp.test.ts`).
6. **Sécurité IPC, ZIP et récupération** : préserver `allowed-paths.ts`, `ipc-limits.ts` (`MAX_IPC_BYTES = 100 Mio`), `safeUnzip` (`archive.ts`), `assertXmlBudget` (`xml-text.ts`), `allowedExternalUrl` (`external-url.ts`), et `confinedRecoveryPath` (`recovery.ts`).
7. **Fidélité par estampillage** : ne jamais remonter dans le modèle une partie tierce (table, commentaire, dessin) sans vérifier l'estampille `{43656C6C-466F-7267-6500-000000000001}` **et** sa resérialisation à l'octet près.
8. **Rapport honnête** : toute perte ou dégradation doit apparaître dans `CompatibilityReport` (aucune perte silencieuse) ; un classeur `.xlsm` ne doit jamais être écrasé sur place (`save-path.ts`).
9. **Licences et versions Univer** : aucune dépendance GPL/copyleft/commerciale (voir `docs/LICENSING.md`). Tous les paquets `@univerjs/*` doivent rester synchronisés sur la même version (`1.6.2`).
10. **Ports (`/Volumes/X/work/_standards/PORTS.md`)** : aucun port TCP d'écoute en production (`CellForge.app`). En dev, `scripts/dev.mjs` utilise le serveur Vite par défaut (`5173`, `strictPort: true` — attention au conflit avec `jev-lab`). Ne jamais utiliser les ports réservés `4002`, `7462`, `8788`, `8789`, `8799`.

## Points d'extension

- **Nouveau type d'objet OOXML** : types dans `packages/model/src/types.ts`, helpers dans `packages/model/src/`, lecture/écriture dans `packages/xlsx-io/src/` via `package-parts.ts`, mise à jour de `carried-fields.test.ts` et `coverage.test.ts`, plus script `tools/xlsx-verify/verify_*.py`.
- **Exposition dans l'interface graphique** : brancher les dialogues React dans `packages/grid-ui/src/`, ajouter la commande dans `apps/desktop/src/shared/ipc.cts`, `menu-template.ts`, `App.tsx`, mettre à jour les dictionnaires `fr`/`en` et `docs/SHORTCUTS.md` (vérifié par `menu.test.ts`).
- **Moteur de calcul** : implémenter `IEnginePort` (`packages/engine/src/ports.ts`) et le protocole `worker-protocol.ts` pour déporter le recalcul hors thread UI.
- **Signature et auto-update** : signature et notarisation macOS assurées via `./scripts/distribute.sh` (`@electron/osx-sign` + `notarytool`/`stapler` + `apps/desktop/build/entitlements.mac.plist`, `electron-builder.config.mjs` conservant `forceCodeSigning: false` / `notarize: false` pour les builds locaux) ; auto-updater 1-clic style SwissNews dans `apps/desktop/src/main/auto-update.ts` (`latest.json`, SHA-256, `codesign`, `Identifier=com.cellforge.app`, `TeamIdentifier=27UVP5RX47`).

## Ne pas toucher

- `fixtures/private/` : classeurs personnels hors Git (jamais lus en clair dans les logs ni commités).
- Fichiers `.env*`, clés privées, certificats ou secrets (absents du dépôt, ne jamais en lire ni en introduire).
- `AUDITS/` : archives historiques d'audit et journaux.
- Pas de `git push` vers GitHub (`git@github.com:Ultra3sndk/CellForge.git`) sans demande explicite ou `./scripts/publish.sh` (le miroir local est `/Volumes/X/repos/cellforge.git`). Ne jamais committer `build/notary.env` ni aucune clé `.p8`.
- Ne pas fermer Microsoft Excel globalement dans les scripts ou tests (fermer uniquement les documents ouverts par le test).

## État au 10/12/2026

- **Version** : `1.1.1` (build `3`, branche `master`, phases 2 à 5 + **Paliers 1, 2, 3 et 4 de parité Excel** + correctifs de parité Excel 99,9–100 % + icône émeraude/or + auto-updater 1-clic style SwissNews + signature Developer ID & notarisation Apple livrés).
- **Vérifications exécutées le 10/12/2026** :
  - `pnpm audit` : **0 vulnérabilité** (override transitif `glob@<=14.0.5` dans `pnpm-workspace.yaml`) ;
  - `pnpm lint` : OK (`cellforge lint ok`) ;
  - `pnpm typecheck` : OK (5 paquets + `tools/`, TypeScript `7.0.2` avec `noUnusedLocals` & `noUnusedParameters`) ;
  - Vitest complet avec couverture V8 (`pnpm test:coverage`) : **134 fichiers / 1 453 tests réussis** (20 tests de repli « outil absent » ignorés car `.cache/venv` et `soffice` sont actifs ; tous les seuils bloquants V8 passés : `91,16 %` lignes modèle, `89,23 %` lignes `xlsx-io`, `93,65–100 %` lignes moteur, `82,12 %` global ; `verify_palier4.py` + `excel-parity.test.ts` inclus) ;
  - Smokes Electron (`45.6.0` + Univer `1.6.2`) : **6/6 smokes sources passés** (`smoke`, `find`, `roundtrip`, `model` **85 champs**, `recovery`, `corpus` **21/21 fichiers réels** en 21,3 s) et **`smoke:packaged` 5/5 réussis** contre le binaire `CellForge.app` universel fraîchement empaqueté.
- **Distribution macOS signée & notarisée (`BUILD=3 ./scripts/distribute.sh`)** : `apps/desktop/release/CellForge-1.1.1-universal.dmg` (**239 Mo**, x64 + arm64, `CellForge.app` et DMG acceptés par Gatekeeper `spctl -a -vvv` : `source=Notarized Developer ID`, `TeamIdentifier=27UVP5RX47`, `CFBundleShortVersionString=1.1.1`, `CFBundleVersion=3`, `latest.json` et `SHA256SUMS.txt` à jour, raccourci Bureau `/Users/electrolyse/Desktop/CellForge.app`).
- **Documentation** : `README.md`, `docs/*`, `docs/CAPACITES.html` + `docs/CellForge-capacites.pdf` à jour, `docs/apercu.png` en place, et `check_docs.py --strict` renvoie `[OK]` (0 erreur).
