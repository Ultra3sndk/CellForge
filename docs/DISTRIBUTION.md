# Distribution

Ce document dit **ce qui est construit**, **ce que l'application installée
contient**, et **ce qui a été décidé ou reporté** — en distinguant ce qui a
été vérifié sur un poste de ce qui est seulement configuré. Les commandes
citées sont celles qui tournent ; les chiffres sont ceux qui ont été mesurés.

## Ce qui est construit

```bash
pnpm package:win      # NSIS + portable (x64) — hôte Windows requis
pnpm package:mac      # image disque universelle (x64 + arm64, non signée par défaut) — hôte macOS
./scripts/distribute.sh # macOS : signature Developer ID + notarisation Apple + DMG + latest.json
./scripts/publish.sh  # pousse le code + latest.json + tag vX.Y.Z vers GitHub (Ultra3sndk/CellForge)
pnpm package:linux    # AppImage + deb (x64) — hôte Linux requis
pnpm checksum:release # SHA-256 des artefacts dans release/
```

Chaque plateforme se construit **sur sa propre plateforme** : `scripts/package.mjs`
refuse un cross-build par défaut (override `CELLFORGE_FORCE_PACKAGE=1`). Les
builds locaux `pnpm package:*` restent non signés par défaut ; sous **macOS**,
la distribution officielle `./scripts/distribute.sh` signe l'application et le
DMG avec le certificat **Developer ID (`27UVP5RX47`) + Hardened Runtime**
(`apps/desktop/build/entitlements.mac.plist`), les fait **notariser et agrafer
par Apple** (`xcrun notarytool` + `xcrun stapler`), vérifie Gatekeeper (`spctl`)
et produit `latest.json` ainsi que `apps/desktop/release/SHA256SUMS.txt`.

| Plateforme | Cible | État |
| --- | --- | --- |
| macOS | `dmg`, universel | **Construit, signé Developer ID (`27UVP5RX47`), notarisé Apple et vérifié** (`spctl` + `smoke:packaged` 5/5) |
| Windows | `nsis`, `portable` | **Construit et vérifié sur Windows 11 (`x64`)** (`CellForge-1.1.1-x64-Setup.exe` 117,7 Mo, `CellForge-1.1.1-x64-Portable.exe` 107,0 Mo, `app.asar` 28 fichiers / 9,1 Mo, `smoke:packaged` 5/5, `SHA256SUMS.txt`) ; non signé |
| Linux | `AppImage`, `deb` | Configuré, buildable sur Linux (`pnpm package:linux`) ; non signé |

Pour macOS, la distribution v1.1.1 (build `3`) a produit `CellForge-1.1.1-universal.dmg`
(**239 Mo**, x64 + arm64, notarisé et agrafé par Apple). L'application **empaquetée** est lancée par un
contrôle dédié, `smoke:packaged` : les **cinq** vérifications de fumée sont
rejouées contre le binaire livré, chacune lisant `CELLFORGE_SMOKE_APP` — elle
démarre, cherche, écrit un classeur qu'elle relit, monte un document riche dans
la vraie grille, et joue le plantage. Aucune n'est réécrite pour l'occasion :
c'est le même code d'assertion que sur les sources, seule l'application lancée
change — sinon la vérification de l'artefact pourrait passer en testant autre
chose. Le contrôle **refuse de tourner** si le paquet est plus vieux que les
sources qu'il certifierait (l'horodatage de `app.asar` contre le fichier source
le plus récent), et il dit la commande qui reconstruit. Les deux autres
plateformes sont déclarées dans `apps/desktop/electron-builder.config.mjs` et
dans la CI, mais rien ici ne prouve qu'elles se construisent : ce document ne le
prétend pas.

## Ce que le paquet contient

L'application est **entièrement assemblée à la construction** : l'interface par
Vite, le processus principal et le preload par esbuild. Elle n'a donc **aucune
dépendance à l'exécution**, et les paquets dont elle est bâtie sont déclarés comme
entrées de construction.

L'archive qui en résulte a été mesurée : **11,9 Mo et 90 fichiers**, contre
**182 Mo et 4 657** avant que ce ne soit corrigé. Ce qu'elle contenait alors —
l'arbre de dépendances entier, les sources de nos propres paquets, et 37 Mo de
cartes sources qui portent en plus les sources d'origine — n'avait rien à y faire.

`scripts/package.mjs` **audite l'archive après chaque empaquetage** et fait
échouer la construction si une carte source, un fichier TypeScript ou un
`node_modules` réapparaît. C'est ce contrôle qui a montré qu'une première
correction ne suffisait pas : `electron-builder` embarque `node_modules` par
défaut, quoi que dise le manifeste.

## Ce que l'utilisateur reçoit

L'image disque se monte et contient l'application, un lien vers `/Applications`,
et un fond. L'archive de l'application dans l'image a **le même SHA-256** que
celle qui vient d'être construite : ce qui est distribué est ce qui a été bâti.

Le paquet macOS déclare, dans son `Info.plist` :

| Champ | Valeur |
| --- | --- |
| `CFBundleName` | `CellForge` |
| `CFBundleIdentifier` | `com.cellforge.app` |
| `CFBundleShortVersionString` | la version du manifeste, injectée aussi dans l'interface |
| `LSApplicationCategoryType` | `public.app-category.productivity` |
| `LSMinimumSystemVersion` | 13.0 |

## Décisions du propriétaire (2026-10-13)

Le propriétaire a tranché le 13 octobre 2026 (voir aussi
[`docs/ROADMAP.md`](ROADMAP.md)) :

| Point | Décision |
| --- | --- |
| Nom | **CellForge** conservé |
| Corpus réel | **21** `.xlsx` déjà dans `fixtures/private/` (hors dépôt) |
| Signature | **Reportée** — pas de notarisation / Authenticode pour l'instant |
| CI | **Pas de dépôt GitHub ni de CI distante** ; vérifications locales |
| Icône | **Reportée** à plus tard |

Un audit qualité et sécurité du même jour est dans [`AUDITS/`](../AUDITS/)
([`audit-cellforge-2026-10-13.md`](../AUDITS/audit-cellforge-2026-10-13.md)) ;
les correctifs sont dans
[`AUDITS/fixes-2026-10-13.md`](../AUDITS/fixes-2026-10-13.md).

## Ce qui reste ouvert côté distribution

Une entrée est encore une **mesure qui n'a pas eu lieu**, et non un réglage :
sans elle, une partie de ce que ce dépôt affirme reste vraie « en principe ». Ce
document la liste ici, avec les commandes, pour qu'elle ne se perde pas dans un
README. Le corpus, lui, est arrivé et tranché.

**Le corpus réel — décidé et fourni (21 fichiers).** Des `.xlsx`
représentatifs de ce que vous ouvrez vraiment — c'est l'entrée la plus
déterminante du projet, parce que c'est elle qui définit « compatible ». Ils
vivent dans `fixtures/private/`, que Git ignore :

```bash
mkdir -p fixtures/private && cp ~/mes-classeurs/*.xlsx fixtures/private/
pnpm test
```

Chaque classeur est réenregistré trois fois, et un fichier dont le rapport
n'annonce aucune perte ne doit pas changer d'un octet. Tant que le dossier est
vide, ces tests **se sautent** : `pnpm test` reste vert alors que la seule mesure
qui porte sur vos fichiers n'a pas eu lieu.

**Vingt et un fichiers sont présents** (comptage des `.xlsx` du dossier, sans
lecture du contenu) — tableaux croisés, MFC, validation, protection, graphiques,
images, commentaires, types de données, dessins. Treize ont fait **refuser** le
harnais au premier essai, et les cinq corrections qu'ils ont produites sont
décrites dans `tools/corpus/README.md` : le corpus a fait en une heure ce
qu'aucune fixture n'avait fait en trente tours. Les vingt et un passent
maintenant les trois tours.

**LibreOffice headless (contrôle différentiel local).** `tools/libreoffice/`
réenregistre un classeur via `soffice --headless --convert-to xlsx` et compare
les valeurs (tolérance `1e-9`), y compris sur `fixtures/private/`. Localisateur :
`CELLFORGE_SOFFICE`, puis `~/Applications` / `/Applications` (macOS), puis
`PATH`. Sans binaire, le passage se saute ; avec LibreOffice,
`pnpm verify:libreoffice` l'exerce. Ce n'est **pas** de la CI distante.

**Le contrôle avec le vrai Excel.** openpyxl n'est pas Excel. Le harnais existe
(`tools/excel/`) avec deux scripts jumeaux — PowerShell/COM pour Windows,
AppleScript pour macOS. **Excel COM est impossible sur macOS** : l'API
Automation COM n'existe que sous Windows ; sur Mac le chemin est AppleScript, et
la seconde moitié (Excel rouvre ce que nous écrivons) reste bloquée par le bac à
sable Excel (voir plus bas).

```powershell
powershell -File tools/excel/make-fixture.ps1 -Path .cache/e2e/source.xlsx
```

```bash
osascript tools/excel/make-fixture.applescript "$PWD/.cache/e2e/source.xlsx"
```

```bash
pnpm vitest run tools/excel/test/exchange.test.ts     # lit, modifie, écrit
```

**La première moitié a tourné** (11/10, macOS, Excel 16.113.4) : Excel a écrit le
classeur de référence, et **les quatre attentes passent** — valeurs, types,
formules, styles, structure, et la réécriture des modifications. Deux d'entre
elles étaient fausses, écrites sans jamais avoir tourné : le format de nombre
attendu (une Excel français écrit `#\ ##,000` pour ce que la macro demandait) et
la largeur de colonne. Elles disent maintenant ce qui est mesuré.

**La seconde moitié n'a pas pu tourner ici** : Excel rouvre-t-il ce que nous
avons écrit ? Excel est **sandboxé** et n'ouvre aucun document hors de son
conteneur — trois voies essayées, trois échecs différents :

| Voie | Ce qui se passe |
| --- | --- |
| `open workbook workbook file name <HFS>` | ouvre la boîte « Ouvrir » et attend un clic |
| `open (POSIX file …)` | la même boîte, et la fenêtre qu'elle laisse bloque toutes les commandes suivantes |
| `open -a "Microsoft Excel" <chemin>` | ne fait rien du tout, sans erreur |

Cette boîte n'expose aucun contrôle : ni bouton, ni feuille, ni groupe. Le
vérificateur AppleScript est écrit, sa lecture est le jumeau du script Windows,
et son ouverture **ne fonctionne pas sur ce poste** — c'est écrit dans son
en-tête. Sur un poste Windows, `verify-roundtrip.ps1` fait les deux moitiés.
Sans le fichier que produit la première commande, les quatre tests s'ignorent.
C'est le sens des `4 skipped` que `pnpm test` annonce aujourd'hui — le corpus
privé n'est plus l'un des endroits où la suite est verte **par absence**, puisque
son premier fichier est arrivé ; celui-ci l'est encore, et c'est écrit ici pour
que ce vert ne soit pas pris pour une preuve.

**Icône produit et signature macOS — livrées en v1.0.0 (09/12/2026).**
L'icône définitive émeraude & or (`apps/desktop/build/icon.icns` / `icon.png`) est embarquée dans le bundle et auditée par `scripts/package.mjs`. Sous macOS, `./scripts/distribute.sh` signe `CellForge.app` via `@electron/osx-sign` (empreinte SHA-1 Developer ID `27UVP5RX47` + Hardened Runtime `entitlements.mac.plist`), notarise et agrafe le `.app` puis le `.dmg` auprès d'Apple (`xcrun notarytool` + `xcrun stapler`), et valide Gatekeeper (`spctl -a -vvv` : `accepted`, `source=Notarized Developer ID`).

### Modèle de menace et auto-updater 1-clic (style SwissNews)

CellForge `v1.0.0` intègre un mécanisme de mise à jour 1-clic dans `apps/desktop/src/main/auto-update.ts` (vérification automatique toutes les 6 h sur le manifeste public HTTPS `latest.json` de `Ultra3sndk/CellForge`, pastille interactive dans l'en-tête et commande `Cmd/Ctrl+U`) :

| Risque | Traitement en v1.0.0 |
| --- | --- |
| Usurpation du binaire macOS | Le manifeste `latest.json` doit provenir d'une URL `https://` valide ; le DMG téléchargé est contrôlé par **SHA-256**, puis le `.app` monté est vérifié par `codesign --verify --deep --strict` avec exigence stricte `Identifier=com.cellforge.app` et `TeamIdentifier=27UVP5RX47` avant remplacement. |
| Gatekeeper macOS | **Aucun avertissement** : `CellForge.app` et `CellForge-1.1.1-universal.dmg` sont signés Developer ID et notarisés/agrafés par Apple. |
| Plateformes sans certificat (Windows / Linux) | Aucun remplacement automatique : le dialogue ouvre la page de téléchargement GitHub Releases. `electron-builder.config.mjs` conserve `forceCodeSigning: false` et `notarize: false` pour les builds locaux. |

**La CI — abandonnée pour l'instant ; tout reste local** (décision du
13 octobre 2026). Pas de dépôt GitHub ni de CI distante : `.github/workflows/ci.yml`
ne sera pas une preuve distante, et les installeurs Windows et Linux ne seront
pas construits par lui. Ce qui reste vrai est ce qui a été mesuré ici, sur
macOS, et ce document ne prétend rien d'autre. Le workflow peut être conservé
comme la liste ordonnée des commandes à rejouer à la main (typage, suite
entière, fumées, `pnpm verify:xlsx`, empaquetage, `smoke:packaged`) ; il n'a
**jamais tourné** à distance, et ce n'est plus un objectif. Sur Windows et
Linux, `smoke:packaged` n'a pas été exécuté ici — configuré, pas mesuré.

## Où l'application écrit

Tout vit dans le dossier de données de l'utilisateur (`app.getPath('userData')`) :

| Chemin | Contenu |
| --- | --- |
| `preferences.json` | fichiers récents (dix au plus) et géométrie de la fenêtre |
| `recovery/` | le journal de secours : la copie du document, puis le manifeste `recovery.json` qui la nomme — jamais l'inverse |

Deux variables d'environnement servent aux essais et sont documentées ici parce
que les scripts s'en servent : `CELLFORGE_USER_DATA` redirige le dossier de
données, et `CELLFORGE_SMOKE_LOG` reçoit le journal des contrôles de fumée. Une
troisième, `CELLFORGE_SMOKE_APP`, nomme une application empaquetée : les cinq
contrôles la lancent alors au lieu d'Electron et des sources, sans reconstruire
quoi que ce soit — c'est le mécanisme de `smoke:packaged`.

## Rejouer les vérifications

```bash
pnpm lint                     # garde-fous locaux (installeurs, CSP, harnais)
pnpm typecheck                # les cinq paquets, TypeScript strict
pnpm test                     # la suite entière : unitaires, corpus, matrice, tirage au hasard

pnpm --filter @cellforge/desktop smoke          # l'application démarre
pnpm --filter @cellforge/desktop smoke:recovery # le travail non enregistré survit à un plantage
pnpm --filter @cellforge/desktop smoke:roundtrip# un document va sur le disque et revient
pnpm --filter @cellforge/desktop smoke:find     # une recherche amène la sélection sur ses trouvailles
pnpm --filter @cellforge/desktop smoke:model    # un document riche survit à la vraie grille

pnpm setup:verify             # crée l'environnement Python d'openpyxl
pnpm verify:xlsx              # le lecteur indépendant relit un classeur écrit ici
pnpm verify:libreoffice       # différentiel LibreOffice headless (skip si soffice absent)
pnpm package:mac              # construit l'image disque non signée, puis audite le paquet
pnpm checksum:release         # SHA-256 des artefacts (canal privé)
pnpm --filter @cellforge/desktop smoke:packaged   # les cinq contrôles contre le binaire livré
pnpm --filter @cellforge/desktop smoke:corpus     # les classeurs réels, ouverts dans la grille et relus
.cache/venv/bin/python tools/xlsx-verify/verify_corpus.py .cache/verify/corpus fixtures/private --self-test   # le paquet, audité de l'extérieur
```
