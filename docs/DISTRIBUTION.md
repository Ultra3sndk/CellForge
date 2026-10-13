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

Une entrée est encore une **mesure qui n'a pas eu lieu**, et non un réglage :
sans elle, une partie de ce que ce dépôt affirme reste vraie « en principe ». Ce
document la liste ici, avec les commandes, pour qu'elle ne se perde pas dans un
README. Le corpus, lui, est arrivé.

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

**Vingt et un fichiers sont arrivés** — tableaux croisés, MFC, validation,
protection, graphiques, images, commentaires, types de données, dessins. Treize
ont fait **refuser** le harnais au premier essai, et les cinq corrections qu'ils
ont produites sont décrites dans `tools/corpus/README.md` : le corpus a fait en
une heure ce qu'aucune fixture n'avait fait en trente tours. Les vingt et un
passent maintenant les trois tours.

**Le contrôle avec le vrai Excel.** openpyxl n'est pas Excel. Le harnais existe
(`tools/excel/`) avec deux scripts jumeaux — PowerShell/COM pour Windows,
AppleScript pour macOS :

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

**Les icônes — décidé et fait.** `apps/desktop/build/` porte `icon.png`
(1024×1024, avec transparence) et l'`icon.icns` dérivé ; `electron-builder` en
dérive l'`.ico` de Windows. Le paquet macOS déclare `icon.icns` et le porte :
`scripts/package.mjs` le vérifie après chaque empaquetage. L'image fournie est
une **icône de dossier bleue** générique — elle fonctionne, elle n'évoque pas un
tableur, et la remplacer ne demande que de déposer un autre PNG au même endroit.

**La signature — décision prise : non.** macOS demande un compte Apple Developer
et une notarisation, Windows un certificat Authenticode. Le propriétaire a
répondu non : les installeurs se construisent et fonctionnent, mais Gatekeeper et
SmartScreen avertissent au premier lancement. La configuration n'invente aucune
identité, et c'est un choix écrit plutôt qu'un oubli.

### Modèle de menace — distribution privée

CellForge est prévu pour un cercle de confiance (poste local, partage interne).
Dans ce modèle :

| Risque | Traitement actuel |
| --- | --- |
| Usurpation de l'installeur | Hors périmètre : le destinataire obtient le binaire par un canal déjà de confiance (copie directe, partage authentifié). Aucune signature cryptographique n'est produite. |
| Gatekeeper / SmartScreen | Avertissement attendu au premier lancement ; documenté, pas contourné. |
| Mises à jour silencieuses | Absentes. Les correctifs se déploient en redistribuant une nouvelle version versionnée, avec vérification manuelle (checksum) si le canal l'exige. |

La configuration `electron-builder` est **préparée et désactivée** :

- `forceCodeSigning: false`, `mac.identity: null`, `mac.notarize: false` — aucun certificat n'est inventé dans le dépôt.
- `publish: null` — aucun flux de mise à jour.
- Activation future **hors git** : `CELLFORGE_CSC_NAME` (identité de signature), variables Authenticode / notaire Apple fournies par l'environnement, `CELLFORGE_UPDATE_URL` (feed generic), dépendance `electron-updater`, et `CELLFORGE_AUTO_UPDATE=1` pour armier le module `auto-update.ts` (aujourd'hui un no-op explicite).

Tant que les binaires restent non signés, activer l'auto-update serait dangereux : un feed non authentifié pourrait pousser un binaire de remplacement. La préparation existe pour ne pas avoir à redécouvrir les points d'extension ; elle ne doit pas être armée sans signature.

**La CI — décision prise : tout reste local.** Aucun dépôt distant ne sera créé,
donc `.github/workflows/ci.yml` ne tournera jamais et les installeurs Windows et
Linux ne seront pas construits par lui. Ce qui reste vrai est ce qui a été
mesuré ici, sur macOS, et ce document ne prétend rien d'autre. Le workflow est
conservé comme la liste ordonnée des commandes à rejouer si un dépôt distant
existait un jour. Il rejoue sur les trois systèmes exactement les commandes
vérifiées ici — typage, suite entière (qui relit déjà la matrice avec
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
pnpm --filter @cellforge/desktop smoke:corpus     # les classeurs réels, ouverts dans la grille et relus
.cache/venv/bin/python tools/xlsx-verify/verify_corpus.py .cache/verify/corpus fixtures/private --self-test   # le paquet, audité de l'extérieur
```
