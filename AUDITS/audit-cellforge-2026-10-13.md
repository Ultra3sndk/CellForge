# Audit CellForge — qualité logicielle & sécurité applicative

| | |
| --- | --- |
| **Projet** | CellForge (monorepo TypeScript pnpm) |
| **Date** | 2026-10-13 |
| **Périmètre** | Lecture seule du dépôt ; rapports dans `AUDITS/` uniquement |
| **Hors périmètre** | Contenu de `fixtures/private/` (dossier noté comme présent, non lu) |
| **Outils** | Revue manuelle, `pnpm test`, `pnpm typecheck`, `pnpm audit` |

---

## Résumé exécutif

CellForge est un tableur desktop Electron bien architecturé : couches claires (`model` → `xlsx-io` → `grid-ui` → `desktop`), TypeScript strict, écriture atomique, recovery soigné, et une culture de tests rare (585 tests verts, corpus, fuzz, lecteurs indépendants). Le durcissement Electron de base est en place (`contextIsolation`, `sandbox`, `nodeIntegration: false`, preload via `contextBridge`, navigation bloquée, CSP).

Les écarts principaux côté **sécurité** sont un IPC fichier trop permissif (lecture/écriture de chemins arbitraires depuis le renderer), l’absence de bornes face aux archives `.xlsx` hostiles (zip bomb / mémoire), l’absence de signature et de mises à jour auto (choix documentés), et quelques détails de durcissement (CSP, validation des manifests de recovery). Côté **qualité**, la dette se concentre dans `ooxml.ts` (~3 600 lignes), le paquet `engine` encore squelettique, et l’absence de mesure de couverture.

| Dimension | Note | Verdict |
| --- | --- | --- |
| **Qualité du code** | **8,0 / 10** | Solide, mature pour un 0.1.0 ; dette localisée |
| **Sécurité** | **6,5 / 10** | Bases Electron correctes ; surfaces document / IPC à fermer |

---

## 1. Note code — 8,0 / 10

### Justification

**Points forts**

- **Architecture** : découpage conforme à `docs/ARCHITECTURE.md` — modèle pur sans DOM/Node, `xlsx-io` isomorphe, `grid-ui` sans disque, `desktop` seul propriétaire FS/IPC. Règles de propriété du modèle documentées et testées.
- **Typage** : `tsconfig.base.json` en `strict`, `noUncheckedIndexedAccess`, `noImplicitOverride`, `verbatimModuleSyntax`. `pnpm typecheck` OK sur tous les paquets.
- **Tests** : `pnpm test` → **49 fichiers, 585 tests, 100 % verts** (Vitest 5). Couverture fonctionnelle large (round-trip, styles, CSV, menu, recovery, fuzz 80 classeurs, vérif openpyxl). Harnais négatifs (mutations) — bonne hygiène.
- **Erreurs / fidélité** : `CompatibilityReport` (préservé / dégradé / abandonné) plutôt que pertes silencieuses ; écriture atomique (`writeFileAtomic`) ; journal de recovery en deux temps (octets puis manifeste).
- **Dépendances runtime applicatives** : surface limitée (`fflate`, `xlsx-format`, Univer) ; packaging sans `node_modules` ni source maps (audit post-build).

**Points faibles**

- **`packages/xlsx-io/src/ooxml.ts` (~3 629 lignes)** : couche hybride patch/ZIP dense, difficile à reviewing ; dette assumée (roadmap phase 4) mais coût de maintenance élevé.
- **`@cellforge/engine`** : port/protocole seulement ; calcul réel via Univer côté renderer — découpage incomplet.
- **Pas de rapport de couverture** (pas de seuil Istanbul/v8 dans Vitest) : pertinence élevée, mesure absente.
- **`App.tsx` (~930 lignes)** : shell UI/orchestration concentré.
- **Parsing XML via regex** (`xlsx-format` + patches maison) : fragile (déjà documenté dans `library-limits.test.ts`).

### Dette & dépendances (qualité)

| Élément | Observation |
| --- | --- |
| `xlsx-format` | Limites connues (styles, regex XML) compensées par `ooxml.ts` |
| Univer 1.0.3 | Bundle renderer lourd (~7,6 Mo) — documenté |
| electron-builder 26 / Electron 44 | Chaîne de packaging moderne |
| `fixtures/private/` | Présent ; contenu **non audité** (données privées) |

---

## 2. Note sécurité — 6,5 / 10

### Justification

**Points forts**

- Fenêtre : `contextIsolation: true`, `nodeIntegration: false`, `sandbox: true` (`main.ts` ~382–386).
- Preload minimal exposant `window.cellforge` via `contextBridge` (`preload.cts`).
- Navigation interne refusée ; `setWindowOpenHandler` refuse l’ouverture in-app et n’appelle `shell.openExternal` que pour `http://` / `https://`.
- CSP déclarée dans `index.html`.
- Pas de secrets / clés / tokens dans le code source audité.
- Macros VBA volontairement non recopiées ; bon réflexe face aux menaces macro.
- `pnpm audit` : **2 vulnérabilités** (1 low esbuild, 1 moderate sprintf-js), **dev/outil uniquement**, aucune high/critical runtime.

**Points faibles**

- IPC `openPath` / `saveFile` / `exportCsv` : chemins fournis par le renderer **sans allowlist** ni validation — compromission renderer ⇒ lecture/écriture FS utilisateur.
- Décompression ZIP (`unzipSync` fflate) **sans plafond** de taille / ratio / nombre d’entrées — zip bomb / DoS mémoire.
- Pas de limite de taille sur octets IPC (open/save/autosave).
- Binaires **non signés** (décision explicite) ; **pas de mise à jour auto**.
- Manifeste recovery : `entry.file` joint sans forcer un basename → risque path traversal si `userData` est altéré.
- CSP : `style-src 'unsafe-inline'` ; `connect-src` localhost même en build prod (HTML unique).
- `webSecurity` non fixé explicitement (défaut `true` — OK, mais à documenter/forcer).

---

## 3. Tableau des constats (par sévérité)

| ID | Sévérité | Fichier:ligne | Constat | Correctif recommandé |
| --- | --- | --- | --- | --- |
| S1 | **Élevée** | `apps/desktop/src/main/main.ts:240` ; `242–258` ; `307–321` ; `preload.cts:47–50` | `openPath(path)` lit **tout** chemin demandé par le renderer ; `saveFile` / `exportCsv` écrivent sur `request.path` sans contrôle. Un XSS / bug dans le renderer (Univer, HTML collé, etc.) devient une primitive FS. | Allowlist : chemins issus du dialogue natif, de la liste « récents », ou d’arguments OS validés ; refuser sinon. Option : handle opaque côté main (id → path). Valider types runtime (`typeof path === 'string'`, `path.isAbsolute`). |
| S2 | **Élevée** | `packages/xlsx-io/src/ooxml.ts:1550–1553` ; `1627` ; `3571` ; `report.ts:97,187` | `unzipSync(bytes)` charge et décompresse **tout** le paquet en mémoire, parfois plusieurs fois à l’ouverture. Aucune borne taille compressée / décompressée / entrées. | Avant unzip : plafond sur `bytes.length` ; options fflate / passe streaming avec cumuls ; abandon si ratio ou taille totale dépassée ; message d’erreur utilisateur. |
| S3 | **Moyenne** | `apps/desktop/src/main/main.ts:242–258` ; `263–270` ; `App.tsx:351` | Pas de limite sur la taille des `Uint8Array` IPC (save / autosave). Un renderer malveillant peut saturer disque/mémoire via recovery. | Plafonds (ex. N Mo) côté main avant `writeFileAtomic` / `writeRecovery` ; rejet explicite. |
| S4 | **Moyenne** | `apps/desktop/src/main/recovery.ts:152` ; `168` | `path.join(directory, entry.file)` sans vérifier que `entry.file` est un simple nom de fichier. Un manifeste altéré (`../…`) peut lire/supprimer hors du dossier recovery. | `path.basename(entry.file)` + résoudre et vérifier `resolved.startsWith(directory + sep)`. |
| S5 | **Moyenne** | `docs/DISTRIBUTION.md:153–157` ; `electron-builder.config.mjs:16–19` | Signature / notarisation **refusées** : Gatekeeper / SmartScreen avertissent ; pas d’intégrité cryptographique de la chaîne de distribution. | Si diffusion hors cercle de confiance : certificat Apple + notarisation, Authenticode Windows ; sinon documenter le modèle de menace « distribution privée ». |
| S6 | **Moyenne** | *(absent)* | Aucun `electron-updater` / canal de MAJ : correctifs de sécu Electron/deps non poussés aux installs. | Canal de mises à jour signées (ou process manuel versionné + vérification checksum) dès qu’il y a des utilisateurs externes. |
| S7 | **Moyenne** | `apps/desktop/src/renderer/index.html:7–8` | CSP : `style-src 'unsafe-inline'` ; `connect-src` autorise `ws://localhost:*` et `http://localhost:*` aussi en prod. | CSP prod stricte (pas de localhost) ; styles hash/nonce ou CSS bundlé ; séparer HTML dev/prod. |
| S8 | **Moyenne** | `apps/desktop/src/main/main.ts:423–424` | `shell.openExternal(url)` pour toute URL `http(s):` issue du handler de fenêtres. Si la grille ouvre des hyperliens de classeurs non fiables, risque d’hameçonnage / scheme rare. | Allowlist de schémas ; bloquer IP locales / `file:` via redirection ; confirmer l’utilisateur pour domaines inconnus ; ne jamais passer d’URL non normalisée. |
| S9 | **Faible** | `apps/desktop/src/main/main.ts:381–387` | `webSecurity` non explicite (défaut true). | Forcer `webSecurity: true` pour figer l’intention. |
| S10 | **Faible** | `pnpm audit` (esbuild, sprintf-js) | 1 low (esbuild, serveur dev Windows) + 1 moderate (sprintf-js transitif electron-builder). Pas de CVE high runtime. | Mettre à jour esbuild ≥ 0.28.1 / Vite ; surveiller electron-builder ; ré-auditer avant release. |
| S11 | **Faible** | `packages/xlsx-io` + `xlsx-format` | XML via regex, pas de parseur DOM ; XXE classique peu probable, mais ReDoS / parsing incorrect sur XML hostile possible. | Bornes de taille déjà (S2) ; à terme parseur XML sans entités externes ; garder les tests `library-limits`. |
| C1 | **Moyenne** *(qualité)* | `packages/xlsx-io/src/ooxml.ts` (fichier entier, ~3629 L) | Monolithe de chirurgie OOXML : risque de régression, revue difficile. | Découper (styles, views, preserved parts, relationships) ; poursuivre la phase 4 roadmap. |
| C2 | **Faible** *(qualité)* | `packages/engine/src/index.ts:1–23` | Moteur de calcul non implémenté dans le paquet dédié. | Finaliser `IEnginePort` / worker ; isoler Univer formula. |
| C3 | **Faible** *(qualité)* | `vitest.config.ts:27–31` | Pas de `coverage` configuré ni seuil CI. | Activer couverture V8 ; seuils sur `model` / `xlsx-io` critiques. |

---

## 4. Plan d’action priorisé

### Quick wins (1–3 jours)

1. **Valider / restreindre les chemins IPC** (`openPath`, `saveFile`, `exportCsv`) — S1.
2. **Sécuriser `entry.file` du recovery** (basename + confinement) — S4.
3. **Plafonds de taille** fichier ouvert, save et autosave — S2 (partiel) + S3.
4. **CSP prod** sans localhost ; `webSecurity: true` explicite — S7, S9.
5. **Bump** esbuild/Vite pour fermer l’avis low — S10.

### Chantiers (1–4 semaines)

1. **Anti zip-bomb** dans `xlsx-io` (limites + tests adverses) — S2.
2. **Découpage de `ooxml.ts`** + tests de non-régression ciblés — C1.
3. **Politique hyperliens** (confirmation / allowlist) — S8.
4. **Stratégie signature + MAJ** si diffusion élargie — S5, S6.
5. **Couverture de code** + seuils ; avancer `@cellforge/engine` — C2, C3.

---

## 5. Preuves d’exécution (audit)

```text
pnpm test
  Test Files  49 passed (49)
  Tests       585 passed (585)

pnpm typecheck
  packages/* + apps/desktop + tools : OK

pnpm audit
  2 vulnerabilities: 1 low (esbuild), 1 moderate (sprintf-js)
  0 high / 0 critical

fixtures/private/
  Dossier présent — contenu non lu (données privées)
```

---

## 6. Méthodologie

- Revue architecture (`docs/ARCHITECTURE.md`, `DISTRIBUTION.md`) et code critique Electron / IPC / xlsx.
- Exécution locale des suites et de l’audit dépendances (dépendances déjà présentes dans le monorepo).
- Aucune modification de sources applicatifs ; aucun commit / push ; aucune installation globale.
- Livrables : ce Markdown + PDF homonyme dans `AUDITS/`.

---

*Auditeur : revue senior qualité + AppSec — CellForge 0.1.0 — 2026-10-13*
