# Tests — CellForge

> Mis à jour le 10/12/2026. Voir [README](../README.md), [ARCHITECTURE](ARCHITECTURE.md),
> [COMPATIBILITY](COMPATIBILITY.md), [EXPLOITATION](EXPLOITATION.md),
> [FORMAT-DONNEES](FORMAT-DONNEES.md) et [DISTRIBUTION](DISTRIBUTION.md).

## Principe

La stratégie de test de CellForge repose sur une pyramide à cinq niveaux et sur une règle stricte : **un harnais qui ne peut pas échouer ne certifie rien** (chaque vérificateur possède son cas négatif ou sa mutation de contrôle).

1. **Garde-fous statiques** : `pnpm lint` (configuration d'empaquetage non signée, CSP de production sans `localhost`, présence des scripts des harnais) et `pnpm typecheck` (TypeScript strict sur les 5 paquets du workspace et `tools/tsconfig.json`).
2. **Tests unitaires, d'intégration et de sécurité (`Vitest`)** : exécutés dans Node sur les 4 paquets bibliothèque (`model`, `xlsx-io`, `engine`, `grid-ui`) et sur les modules purs du shell `desktop` (écriture atomique, récupération, liste blanche de chemins, limites IPC, CSP, URL externes, menus et dictionnaires `fr`/`en`).
3. **Harnais de corpus, fuzzing et montée en charge (`tools/corpus/`)** : vérifie qu'un classeur réenregistré trois fois ne subit aucune perte silencieuse — 8 classeurs de la matrice N1, 80 classeurs aléatoires reproductibles par graine (incluant la couche hybride), un test d'échelle jusqu'à 160 000 cellules et le corpus privé `fixtures/private/`.
4. **Vérification indépendante multi-implémentations** :
   - **Python `openpyxl` + `zipfile`/`ElementTree` + `Pillow`** (`tools/xlsx-verify/`) : relit ce que CellForge écrit, génère des fichiers étrangers lus par CellForge, et audite la validité structurelle des paquets du corpus privé ;
   - **LibreOffice headless** (`tools/libreoffice/`) : recalcule et réenregistre via `soffice --headless --convert-to xlsx` puis compare les valeurs (tolérance `1e-9`) ;
   - **Microsoft Excel** (`tools/excel/`) : scripts PowerShell/COM (Windows) et AppleScript (macOS).
5. **Contrôles de fumée Electron réels (`apps/desktop/scripts/*-smoke.mjs`)** : exécutent l'application complète contre les sources puis contre le binaire empaqueté (`smoke:packaged`), en vérifiant le démarrage, la recherche, l'aller-retour disque, l'intégrité du modèle et du recalcul dans la vraie grille Univer, la reprise après arrêt brutal et l'ouverture des 21 classeurs du corpus privé.

## Environnement de recette

| Élément | Valeur vérifiée le 10/12/2026 |
| --- | --- |
| Date | `10/12/2026` |
| Système | macOS `27.2.1` (build `26B131`), architecture `arm64` |
| Version du projet | `cellforge` `1.1.1` (build `3`, branche `master`, remotes `origin` `/Volumes/X/repos/cellforge.git` et `github` `Ultra3sndk/CellForge`) |
| Runtime et gestionnaire | Node.js `v22.23.4` (requis `>= 22.19`), `pnpm 11.7.0` (`packageManager: pnpm@11.7.0`) |
| Outils de test | TypeScript `7.0.2`, Vitest `5.1.2`, `@vitest/coverage-v8 5.1.2`, `jsdom 31.0.1`, `@testing-library/react 16.3.3`, Electron `45.6.0`, Univer `1.6.2` |
| Environnement Python vérificateur | Python `3.9.6`, `.cache/venv` avec `openpyxl 3.1.5` et `Pillow 11.3.0` |
| LibreOffice local | `LibreOffice 26.8.1.1` (`~/Applications/LibreOffice.app`) |
| Corpus privé et artefacts locaux | `fixtures/private/` (`21` classeurs `.xlsx`), `.cache/e2e/source.xlsx`, `apps/desktop/release/CellForge-1.1.1-universal.dmg` (`239 Mo`, signé Developer ID `27UVP5RX47` et notarisé Apple, `spctl` accepté) |

## Commandes

```bash
# Garde-fous statiques
pnpm lint
pnpm typecheck

# Suites Vitest
pnpm test                                        # toutes les suites (packages, desktop, corpus, xlsx-verify, libreoffice, excel)
pnpm test:watch                                  # mode interactif
pnpm test:coverage                               # mesure et seuils V8 (coverage/lcov-report/)
pnpm vitest run packages/ apps/desktop/test      # suites unitaires rapides uniquement
pnpm vitest run tools/corpus/test                # matrice, fuzzing, échelle et corpus privé

# Vérification indépendante (Python / openpyxl)
pnpm setup:verify                                # crée .cache/venv et installe openpyxl + pillow
pnpm verify:xlsx                                 # 17 suites outils Python / openpyxl
.cache/venv/bin/python tools/xlsx-verify/verify_corpus.py .cache/verify/corpus fixtures/private --self-test

# Harnais différentiel LibreOffice (local)
pnpm verify:libreoffice

# Contrôle d'échange avec Microsoft Excel (local)
osascript tools/excel/make-fixture.applescript "$PWD/.cache/e2e/source.xlsx"   # macOS
pnpm vitest run tools/excel/test/exchange.test.ts

# Contrôles de fumée Electron (préfixer par `xvfb-run -a` sous Linux sans écran)
pnpm --filter @cellforge/desktop smoke
pnpm --filter @cellforge/desktop smoke:recovery
pnpm --filter @cellforge/desktop smoke:roundtrip
pnpm --filter @cellforge/desktop smoke:find
pnpm --filter @cellforge/desktop smoke:model
pnpm --filter @cellforge/desktop smoke:corpus
pnpm --filter @cellforge/desktop smoke:packaged

# Contrôle documentaire du workspace
python3 /Volumes/X/work/_standards/check_docs.py --project "/Volumes/X/work/cellforge" --strict
```

## Couverture et résultats mesurés

### Suites automatisées (inventaire réel : 134 fichiers `*.test.{ts,tsx}`, 1 453 tests réussis)

| # | Groupe | Fichiers | Contrôles clés | Résultat vérifié le 10/12/2026 |
| --- | --- | --- | --- | --- |
| 1 | Sécurité, lint & typage | `pnpm audit`, `scripts/lint.mjs`, 6 `tsconfig` | 0 CVE (`pnpm audit`), CSP stricte sans `localhost` (`worker-src 'self' blob:`), cibles non signées, TypeScript `7.0.2` strict + `noUnusedLocals`/`noUnusedParameters` | **Passé** (`0 vulnérabilité`, `cellforge lint ok`, 0 erreur `tsc`) |
| 2 | `@cellforge/model` | 20 | Adresses A1, dates 1900/1904 (`serial 60`), valeurs, styles + protection, thèmes, MFC (dont jeux d'icônes `iconSet`)/validation (`rules`), protection de feuille (`protection.ts`), commentaires en fil (`threaded-comments.ts`), tri/filtre/doublons/collage spécial (`data-ops`), sparklines, graphiques combinés/axes, TCD (filtres, groupements, champs calculés, segments `slicers.ts`, drill-down `pivot-drilldown.ts`), tableaux, notes, dessins, liens externes, requêtes avancées, texte riche, Flash Fill, scripts, impression, portabilité sans DOM/Node (`palier4.test.ts`) | **Passé** (inclus dans les 133 fichiers / 1 447 tests) |
| 3 | `@cellforge/xlsx-io` | 38 | Aller-retour, styles étendus + `colStyles`/`rowStyles` + protection + `font[0]` par défaut, thèmes/dégradés + couleurs système `65/80/81`, regroupements, volets `frozenSplit`/`topLeftCell`, hyperliens multi-cellules, `<v xml:space="preserve">`, `<v></v>` sans `NaN`, parties conservées, plafonds `safeUnzip`/`xml-text`, non-régressions d'audit (`excel-parity.test.ts`), isomorphisme (`portability` : zéro `node:*`), chiffrement ECMA-376 Agile AES-256-CBC + SHA-512 / Standard AES-128-ECB + CFB v3/v4 (`hash.ts`, `encryption.ts`), CSV, PDF vectoriel enrichi (MFC + jeux d'icônes, sparklines, formes, JPEG `/DCTDecode` + PNG `/FlateDecode` & `/SMask`, graphiques, Unicode), tableaux dynamiques, graphiques combinés, TCD ECMA-376 + champs calculés + segments `customXml`, tableaux, notes, commentaires en fil `xl/threadedComments/`, protection estampillée, dessins, liens, requêtes, règles MFC/validation, sparklines `x14`, texte riche `<si><r>` (`indexed`/`theme`), scripts `customXml`, mise en page (`palier4.test.ts`) | **Passé** (inclus dans les 134 fichiers / 1 453 tests) |
| 4 | `@cellforge/engine` | 10 | `NullEngine`, `CachedEngine`, parseur de formules (références 3D `Jan:Mar!A1`, colonnes/lignes entières `A:A`/`1:1`), `FormulaEngine` (**275 fonctions Excel natives** dont tableaux dynamiques, formes dynamiques `INDIRECT`/`OFFSET`/`ROW`/`COLUMN`/`AREAS`/`ISREF`/`FORMULATEXT`/`ISFORMULA`, `GROUPBY`/`PIVOTBY`, probabilités/stats, finance avancée `XIRR`/`XNPV`/`RATE`/`MIRR`, math/trig/ingénierie/bitwise, texte/regex, dates sérielles), graphe AST incrémental, audit de formules (`audit.ts`), valeur cible, solveur + persistance `solver_*` + feuille de rapport, runner de scripts isolé (`palier4.test.ts`) | **Passé** (inclus dans les 133 fichiers / 1 447 tests) |
| 5 | `@cellforge/grid-ui` | 19 | Adaptateur Univer `1.6.2`, `carried-fields` (tous champs dont `protection`/`threadedComments`/`slicers` vérifiés à la compilation), `model-digest`, recherche/remplacer, presse-papiers, commandes, vues, spill, géométrie/SVG graphiques + **7 suites DOM React `jsdom`** (`AppShell`, `ChartDialog`/`ChartLayer`, dialogues Phase 5, Paliers 1, 2, 3 et `Palier4.dom.test.tsx`) | **Passé** (inclus dans les 133 fichiers / 1 447 tests) |
| 6 | `@cellforge/desktop` | 16 | Écriture atomique, encodage CSV, récupération, préférences JSON, `allowed-paths` (`workbook`/`csv`/`pdf`), `ipc-limits`, `external-url`, `safe-fetch` SSRF IP/DNS, CSP, menus (`MenuCommand` 48 commandes, 24 raccourcis synchronisés avec `SHORTCUTS.md`), dictionnaires `fr`/`en`, `save-path`, `auto-update`, audit `package` + **suite DOM React `App.dom.test.tsx`** | **Passé** (inclus dans les 133 fichiers / 1 447 tests) |
| 7 | `tools/corpus` | 6 | Comparateur (mutations + empreinte FNV-1a), couverture exhaustive des champs (incluant `protection`/`threadedComments`/`slicers`), matrice N1 (8 classeurs), fuzzing (80 graines), échelle (160 000 cellules), 21 classeurs `fixtures/private/` (3 tours) | **Passé** (inclus dans les 133 fichiers / 1 447 tests) |
| 8 | `tools/xlsx-verify` | 17 | Relecture `openpyxl` (classeur, matrice 184 attentes, graphiques, TCD ECMA-376, tableaux, notes, dessins, liens, requêtes, impression/PDF, styles, tableaux dynamiques, MFC/validation `verify_rules.py`, sparklines/combinés `verify_sparklines.py`, texte riche/scripts/`solver_*` `verify_palier3.py`, Palier 4 `verify_palier4.py` : protection + hachage XOR, jeux d'icônes, commentaires en fil, segments, champs calculés TCD), écrivain étranger, audit paquet des 21 fichiers réels (tous avec cas négatifs obligatoires) | **Passé** (13 tests de repli « openpyxl absent » ignorés car `.cache/venv` est actif) |
| 9 | `tools/excel` | 1 | Lecture, modification et réécriture de `.cache/e2e/source.xlsx` (4 tests) | **Passé** (4/4 tests réussis sur la fixture Excel macOS) |
| 10 | `tools/libreoffice` | 7 | Comparaison différentielle headless (`charts`, `comments`, `corpus`, `drawings`, `harness`, `pivots`, `tables`) | **Passé** avec `LibreOffice 26.8.1.1` (7 tests de repli « soffice absent » ignorés) |
| 11 | Smokes Electron (`apps/desktop/scripts`) | 7 scripts | `smoke`, `smoke:recovery`, `smoke:roundtrip`, `smoke:find`, `smoke:model` (**85 champs**), `smoke:corpus` (21 classeurs réels en 21,3 s), `smoke:packaged` | **6/6 smokes sources ET 5/5 `smoke:packaged` passés** sur Electron `45.6.0` + Univer `1.6.2` (`CellForge.app` universel + `SHA256SUMS.txt`) |

### Couverture de code V8 (`vitest.config.ts` et `coverage/lcov-report/`)

Seuils bloquants configurés dans `vitest.config.ts` :

- `packages/model/src/**/*.ts` : **80 %** (lignes, fonctions, instructions)
- `packages/xlsx-io/src/**/*.ts` : **75 %** (lignes, fonctions, instructions)
- `packages/engine/src/**/*.ts` : **80 %** (lignes, fonctions, instructions)

Mesure issue de `pnpm test:coverage` exécuté le `10/12/2026` sur l'ensemble des 5 paquets (tous les seuils bloquants passés) :

| Périmètre | Instructions | Branches | Fonctions | Lignes |
| --- | --- | --- | --- | --- |
| `packages/engine/src` | 91,85 % | 74,71 % | 93,75 % | 96,58 % |
| `packages/engine/src/formula` | 78,96 % | 66,43 % | 94,22 % | 93,65 % |
| `packages/engine/src/scripts` | 92,03 % | 77,41 % | 100,00 % | 100,00 % |
| `packages/engine/src/solver` | 86,42 % | 75,59 % | 95,38 % | 89,25 % |
| `packages/model/src` | 86,38 % | 77,08 % | 92,73 % | 91,16 % |
| `packages/xlsx-io/src` | 85,08 % | 75,04 % | 93,96 % | 89,23 % |
| `packages/grid-ui/src` | 63,43 % | 54,08 % | 57,81 % | 66,09 % |
| `apps/desktop/src/main` | 49,45 % | 49,22 % | 59,38 % | 51,41 % |
| `apps/desktop/src/renderer` | 26,41 % | 23,05 % | 25,00 % | 27,70 % |
| **Total (5 paquets)** | **76,62 %** | **67,57 %** | **77,16 %** | **82,12 %** |

## Ce qui n'est pas couvert

- **Seconde moitié du harnais Excel sur macOS** : Excel macOS est sandboxé et refuse d'ouvrir `.cache/e2e/roundtrip.xlsx` via AppleScript sans intervention manuelle (voir [DISTRIBUTION.md](DISTRIBUTION.md)). Le cycle complet automatisé (`make-fixture.ps1` + `exchange.test.ts` + `verify-roundtrip.ps1`) exige un poste Windows avec Microsoft Excel.
- **CI distante** : `.github/workflows/ci.yml` décrit la matrice 3 OS (`ubuntu-latest`, `macos-latest`, `windows-latest`) mais n'a jamais tourné sur GitHub (décision du 13/10/2026 : dépôt local uniquement).
- **Empaquetage et `smoke:packaged` Windows et Linux** : configurés, non exécutés sur ce poste macOS.
- **Rendu visuel PDF dans `verify_print.py`** : utilise `sips` + `Pillow` (contrôle de présence d'encre exécuté uniquement sur macOS).
- **Canvas Univer sous `jsdom`** : les composants React (`AppShell`, `ChartDialog`, `ChartLayer`, les 8 dialogues Phase 5 et `App`) sont testés sous `jsdom` + `@testing-library/react` en doublant uniquement `CellForgeGrid`, tandis que le rendu réel du canvas Univer et du Web Worker est vérifié par les 5 smokes Electron (`smoke`, `smoke:find`, `smoke:roundtrip`, `smoke:model`, `smoke:recovery` et `smoke:packaged`).
- **Macros VBA** : explicitement exclues du périmètre.

## Rejouer la recette manuellement

1. Lancer l'application : `pnpm dev` (ou ouvrir `apps/desktop/release/mac-universal/CellForge.app`).
2. Vérifier le titre (`Sans titre — CellForge`), la barre de formule, la grille et la langue (`fr` ou `en` selon le système).
3. Saisir `10` en `A1`, `25` en `A2` et `=SUM(A1:A2)` en `A3` ; vérifier que `A3` calcule `35` et que la barre d'état affiche `Nombre`, `Somme` et `Moyenne` sur `A1:A3`.
4. Sélectionner `A1:A3`, appuyer sur `Cmd+Shift+G` (`Ctrl+Shift+G`), insérer un histogramme avec titre et légende, déplacer le graphique, puis double-cliquer pour le modifier.
5. Appuyer sur `Cmd+F` (`Ctrl+F`), rechercher `35`, vérifier que la sélection se déplace sur `A3` et que le document ne change pas d'état modifié à cause de la recherche.
6. Copier `A1:A3`, coller en `C1`, vérifier les valeurs ; enregistrer le classeur en `.xlsx`, fermer puis rouvrir le fichier et vérifier que valeurs, formule et graphique reviennent intacts.
7. Ouvrir un classeur `.xlsm` (ou un classeur complexe de `fixtures/private/`), vérifier l'affichage du bandeau **Compatibilité** et vérifier que `Enregistrer` sur un `.xlsm` propose une copie `.xlsx` sans écraser l'original.
8. Importer un fichier `.csv` accentué, vérifier les accents et le nom de feuille, puis exporter la feuille active en CSV et contrôler l'encodage UTF-8 avec BOM.
9. Modifier une cellule, attendre plus de 20 secondes, tuer le processus, puis relancer CellForge : vérifier la restauration automatique de la copie de secours avec bandeau horodaté.

## Checklist de non-régression

- [ ] `pnpm lint` renvoie `cellforge lint ok`.
- [ ] `pnpm typecheck` passe sans erreur sur les 5 paquets et `tools/`.
- [ ] `pnpm vitest run packages/ apps/desktop/test` passe à 100 %.
- [ ] `pnpm vitest run tools/corpus/test` passe sans perte silencieuse sur la matrice N1, les 80 graines de fuzzing et les classeurs de `fixtures/private/`.
- [ ] `pnpm verify:xlsx` passe avec `.cache/venv` actif (openpyxl + audit paquet).
- [ ] `pnpm verify:libreoffice` passe lorsque `soffice` est installé (aucun nouvel écart hors liste documentée dans `tools/libreoffice/README.md`).
- [ ] Les cinq smokes Electron (`smoke`, `smoke:recovery`, `smoke:roundtrip`, `smoke:find`, `smoke:model`) passent contre les sources.
- [ ] Après `pnpm package:mac`, `pnpm checksum:release` et `pnpm --filter @cellforge/desktop smoke:packaged` passent sans artefact périmé ni fuite de `node_modules`/`.map`.
- [ ] `python3 /Volumes/X/work/_standards/check_docs.py --project "/Volumes/X/work/cellforge" --strict` ne signale aucune erreur Markdown, lien cassé, JSON invalide ou bloc Mermaid manquant.

## Références

- [Architecture](ARCHITECTURE.md)
- [Compatibilité](COMPATIBILITY.md)
- [Format des données](FORMAT-DONNEES.md)
- [Exploitation](EXPLOITATION.md)
- [Distribution](DISTRIBUTION.md)
- [Harnais de corpus](../tools/corpus/README.md)
- [Vérification indépendante](../tools/xlsx-verify/README.md)
- [Harnais LibreOffice](../tools/libreoffice/README.md)
