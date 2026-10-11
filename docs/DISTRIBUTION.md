# Distribution

Ce document dit **ce qui est construit**, **ce que l'application installée
contient**, et **ce qui reste à décider** — en distinguant ce qui a été vérifié
sur un poste de ce qui est seulement configuré. Les commandes citées sont celles
qui tournent ; les chiffres sont ceux qui ont été mesurés.

## Ce qui est construit

```bash
pnpm package:win      # NSIS + portable (x64)
pnpm package:mac      # image disque universelle (x64 + arm64)
pnpm package:linux    # AppImage + deb (x64)
```

Chaque plateforme se construit **sur sa propre plateforme** : la signature et la
notarisation dépendent de l'hôte, et une image macOS construite ailleurs ne peut
pas être signée. Les fichiers atterrissent dans `apps/desktop/release/`.

| Plateforme | Cible | État |
| --- | --- | --- |
| macOS | `dmg`, universel | **Construit et vérifié** sur ce poste |
| Windows | `nsis`, `portable` | Configuré, jamais construit ici |
| Linux | `AppImage`, `deb` | Configuré, jamais construit ici |

Pour macOS, la construction a produit `CellForge-0.1.0-universal.dmg`
(**230 Mo**, x64 + arm64). L'application **empaquetée** est lancée par un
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

## Ce qui reste à décider

Deux entrées sont des **mesures qui n'ont pas eu lieu**, et non des réglages :
sans elles, une partie de ce que ce dépôt affirme reste vraie « en principe ». Ce
document les liste ici, avec les commandes, pour qu'elles ne se perdent pas dans
un README.

**Le corpus réel.** Dix à vingt `.xlsx` représentatifs de ce que vous ouvrez
vraiment — c'est l'entrée la plus déterminante du projet, parce que c'est elle qui
définit « compatible ». Déposez-les dans `fixtures/private/`, que Git ignore :

```bash
mkdir -p fixtures/private && cp ~/mes-classeurs/*.xlsx fixtures/private/
pnpm test
```

Chaque classeur est réenregistré trois fois, et un fichier dont le rapport
n'annonce aucune perte ne doit pas changer d'un octet. Tant que le dossier est
vide, ces tests **se sautent** : `pnpm test` reste vert alors que la seule mesure
qui porte sur vos fichiers n'a pas eu lieu.

**Un premier fichier est arrivé** (quatre feuilles, 1 084 cellules) : il a fait
refuser le harnais au premier essai — une relation vers `xl/calcChain.xml`
revenait absente sans avertissement — ce qui est corrigé, et il passe désormais
les trois tours avec une différence annoncée. Un fichier ne définit pas
« compatible » : la mesure qui compte sera celle des dix à vingt.

**Le contrôle avec le vrai Excel.** openpyxl n'est pas Excel. Le harnais existe
(`tools/excel/`) et attend un poste Windows avec Excel installé :

```powershell
powershell -File tools/excel/make-fixture.ps1 -Path .cache/e2e/source.xlsx
pnpm vitest run tools/excel/test/exchange.test.ts
powershell -File tools/excel/verify-roundtrip.ps1 -Path .cache/e2e/roundtrip.xlsx
```

Sans le fichier que produit la première commande, les quatre tests s'ignorent.
C'est le sens des `4 skipped` que `pnpm test` annonce aujourd'hui — le corpus
privé n'est plus l'un des endroits où la suite est verte **par absence**, puisque
son premier fichier est arrivé ; celui-ci l'est encore, et c'est écrit ici pour
que ce vert ne soit pas pris pour une preuve.

**Les icônes.** L'application porte celle d'Electron (`CFBundleIconFile` →
`electron.icns`) : il n'y a pas de dossier `build/`, où `electron-builder` les
chercherait (`build/icon.icns`, `build/icon.ico`, `build/icon.png`). Une icône
est une décision de produit, pas un réglage technique.

**La signature.** macOS demande un compte Apple Developer et une notarisation ;
Windows, un certificat Authenticode. Sans eux, les installeurs se construisent et
fonctionnent, mais Gatekeeper et SmartScreen avertissent au premier lancement. La
configuration n'en invente aucun.

**La CI.** `.github/workflows/ci.yml` rejoue sur les trois systèmes exactement les
commandes vérifiées ici — typage, suite entière (qui relit déjà la matrice avec
openpyxl et les fichiers écrits ailleurs), les cinq contrôles de fumée, puis
`pnpm verify:xlsx` — et, sur un tag, construit les trois installeurs,
**rejoue `smoke:packaged` contre l'installeur qui vient d'être produit**, puis
téléverse celui-ci comme artefact : ce qui est publié est alors le binaire qui a
été vérifié, pas seulement un binaire bâti du même commit. Ce workflow **n'a
jamais tourné** : le dépôt n'a pas de dépôt distant. Ses étapes sont celles qui
tournent une par une sur ce poste, à une exception près, écrite comme telle dans
le workflow : sur Windows et Linux, `smoke:packaged` n'a pas été exécuté ici — il
est configuré, pas mesuré.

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
pnpm test                     # la suite entière : unitaires, corpus, matrice, tirage au hasard
pnpm typecheck                # les cinq paquets, TypeScript strict

pnpm --filter @cellforge/desktop smoke          # l'application démarre
pnpm --filter @cellforge/desktop smoke:recovery # le travail non enregistré survit à un plantage
pnpm --filter @cellforge/desktop smoke:roundtrip# un document va sur le disque et revient
pnpm --filter @cellforge/desktop smoke:find     # une recherche amène la sélection sur ses trouvailles
pnpm --filter @cellforge/desktop smoke:model    # un document riche survit à la vraie grille

pnpm setup:verify             # crée l'environnement Python d'openpyxl
pnpm verify:xlsx              # le lecteur indépendant relit un classeur écrit ici
pnpm package:mac              # construit l'image disque, puis audite le paquet
pnpm --filter @cellforge/desktop smoke:packaged   # les cinq contrôles contre le binaire livré
```
