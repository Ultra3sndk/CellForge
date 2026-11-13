# Architecture

## Couches

```
.xlsx ──readWorkbook──▶ WorkbookModel ──toUniverWorkbook──▶ grille (canvas)
                            ▲   (source de vérité)              │
                            └────── fromUniverWorkbook ◀────────┘
WorkbookModel ──writeWorkbook──▶ .xlsx
```

| Couche | Paquet | Responsabilité | Interdits |
| --- | --- | --- | --- |
| Modèle | `@cellforge/model` | Adresses A1, cellules creuses, feuilles, styles internés, dates sérialisées | DOM, Node, dépendance externe |
| Fichiers | `@cellforge/xlsx-io` | Lire, écrire, mesurer la compatibilité, CSV | Accès disque, `node:*` (test automatisé) |
| Vue | `@cellforge/grid-ui` | Rendre, éditer, thème, i18n, presse-papiers | Connaître le disque ou Electron |
| Calcul | `@cellforge/engine` | `IEnginePort` et protocole worker | Connaître la vue |
| Coque | `@cellforge/desktop` | Fenêtre, menus, disque, IPC | Décider du contenu du classeur |

**Règle de propriété.** Le modèle possède tout ce que la grille ne représente pas.
Lire la grille (`fromUniverWorkbook`) met à jour les cellules, styles, fusions et
dimensions ; les noms définis, propriétés de document et futur contenu non exposé
restent tels qu'ils ont été lus. Une édition dans la grille ne peut donc pas
effacer un champ qu'elle n'affiche jamais.

**Règle des dates.** Aucun `Date` JavaScript ne circule dans le modèle : les dates
sont des numéros de série plus un drapeau 1900/1904. C'est la seule façon d'éviter
les décalages de fuseau et le bug du 29 février 1900, que le modèle reproduit
fidèlement (`serialToParts(60) → 1900-02-29`).

**Règle des erreurs.** Les fichiers stockent une erreur Excel comme un petit
entier (`#DIV/0!` = 7). La traduction est isolée dans `errors.ts` ; sans elle, une
erreur devient silencieusement un nombre — un défaut qui a réellement été trouvé
par les tests d'aller-retour de ce dépôt.

## Ce que la bibliothèque ne fait pas, et qui est fait ici

`xlsx-format` couvre les valeurs, les formules, les formats numériques et une
partie des styles. Ses refus ne sont pas seulement des types étroits : son
lecteur jette ce qu'il ne comprend pas (`parseBorderSide` n'accepte que `thin` et
`medium`, `parseFills` que `solid`, l'alignement que ses six valeurs), et son
écrivain réduit le reste sans le dire. Ces manques sont comblés à côté d'elle,
chacun dans un module isolé et testé :

| Manque | Module | Moyen |
| --- | --- | --- |
| Italique, souligné, barré : ni lus ni écrits | `xlsx-io/src/ooxml.ts` | Après écriture, l'archive est rouverte, `<fonts>` et `<cellXfs>` reçoivent une police et un format par combinaison décorée, et seules les cellules concernées sont repointées. À la lecture, les mêmes attributs sont relus dans le XML brut. |
| Remplissages à motif, bordures autres que fin et moyen, bordure diagonale, alignements exotiques, `textRotation`, `indent`, `shrinkToFit`, `readingOrder` | `xlsx-io/src/ooxml.ts` | Même mécanisme, un axe à la fois : `styleExtrasPlan` ne retient que ce que la bibliothèque réduirait, `applyStyleExtras` ajoute un `<fill>`, un `<border>` ou un `<alignment>` et un format par combinaison, et ne repointe que les cellules concernées. À la lecture, `mergeStyleExtras` relit ces mêmes parties dans le XML brut et les fusionne sur la cellule. |
| Recalcul à l'ouverture | `xlsx-io/src/ooxml.ts` | `<calcPr calcId="0" fullCalcOnLoad="1"/>` est inséré dans `workbook.xml` : le modèle conserve les valeurs mises en cache, donc un lecteur qui les croirait afficherait un résultat périmé après une modification. |
| Regroupements de lignes et de colonnes : `outlineLevel` n'est ni lu ni écrit | `xlsx-io/src/ooxml.ts` | Le niveau est ajouté à chaque `<row>`, et une ligne groupée qui ne porte ni cellule, ni hauteur, ni masque — donc absente du fichier écrit — est insérée à sa place dans l'ordre. `<cols>` est réécrit en entier pour un feuille groupée, parce qu'un niveau ne s'attache qu'à une colonne alors que la bibliothèque fusionne les plages. |
| Mise en forme conditionnelle, validation de données, protection, formats différentiels (`<dxfs>`) | `xlsx-io/src/ooxml.ts` | Le modèle n'interprète aucun de ces éléments : il n'y a donc rien à traduire, et le fragment que le fichier portait est celui qui repart, à l'octet près. Chaque fragment est replacé selon la séquence déclarée par `CT_Worksheet` (resp. `CT_Styles`) — un fragment au mauvais endroit produit un fichier qu'Excel peut refuser, ce qui est pire que la perte qu'on évite. Les `<dxfs>` sont conservés **parce que** les règles les nomment : garder la règle sans le format donnerait un fichier cassé. |
| Couleur d'onglet | `xlsx-io/src/ooxml.ts` | `<sheetPr><tabColor/></sheetPr>` en tête de partie : `sheetPr` est le premier enfant que `CT_Worksheet` déclare, et `tabColor` son premier enfant. La bibliothèque n'en a aucune notion, alors que l'interface permet de la choisir. |
| Cellules vides mises en forme | `xlsx-io/src/read.ts` et `xlsx-io/src/write.ts` | `sheetStubs` est activé à la lecture. À l'écriture, une cellule que la bibliothèque ne saurait pas exprimer reçoit un « porteur » minimal (`styleCarrier`), sans quoi elle ne serait pas écrite du tout et le patch n'aurait rien à corriger. |
| Champs de feuille oubliés à l'écriture | `xlsx-io/src/write.ts` | `toWorksheet` reçoit la feuille entière et non une liste de ses parties : une énumération des champs à ne pas oublier est une énumération qu'on finit par oublier — un filtre automatique l'a été, en silence, exactement comme ça. |
| Collage : le chemin de la grille n'est pas atteignable depuis l'offre open-source | `grid-ui/src/clipboard.ts` et `CellForgeGrid.tsx` | Les événements `copy`, `cut` et `paste` sont traités par l'application, en TSV et en HTML. `Ctrl+C`/`Ctrl+X` sont convertis en `execCommand('copy'|'cut')`, parce que Chromium n'émet ces événements que pour une sélection de texte. |
| CSV | `xlsx-io/src/csv.ts` | Analyse et sérialisation complètes, dialecte détecté (virgule, point-virgule, tabulation, barre verticale), directive `sep=` d'Excel, conversion vers et depuis le modèle. |

**Règle du patch.** Rien n'est réécrit qui ne doive l'être : le patch n'ajoute des
entrées qu'à la fin de `<fills>`, `<borders>` et `<cellXfs>`, et repointe les
cellules concernées. Les indices que la bibliothèque a attribués gardent donc
leur sens, et les parties qui ne portent aucun des axes corrigés sont recopiées
octet pour octet — un test le vérifie.

**Règle de la correspondance feuille ⇄ partie.** Le patch doit savoir quel
`sheetN.xml` porte quelle feuille. `sheet1.xml` n'est pas nécessairement le
premier onglet : Excel numérote les parties dans l'ordre de création et liste ses
feuilles dans l'ordre des onglets. La correspondance se lit donc dans
`xl/_rels/workbook.xml.rels`, avec un repli sur la numérotation quand les
relations manquent. Se tromper de partie appliquerait un correctif à la mauvaise
feuille — pire que de ne rien appliquer.

La couche OOXML réécrit une partie du zip après coup. C'est assumé pour
l'instant : la phase 4 remplacera l'écriture entière par une couche qui recopie à
l'octet près ce qu'elle ne comprend pas, et ce coût disparaîtra avec elle. Le
découpage a commencé :

| Module | Rôle |
| --- | --- |
| `xlsx-io/src/archive.ts` | Décompression ZIP bornée (`safeUnzip`) |
| `xlsx-io/src/library-repairs.ts` | Contournements pré-lecture pour les regex de `xlsx-format` |
| `xlsx-io/src/xml-text.ts` | Scanners XML partagés, plafond de taille par partie, lecture d'attributs linéaire (S11) |
| `xlsx-io/src/ooxml.ts` | Styles, structure/vues, parties préservées, relations, patch |

Les extractions suivantes (styles / structure / preserved / relationships) restent
sur la piste phase 4 ; la surface publique de `@cellforge/xlsx-io` ne change pas.

`@cellforge/engine` expose désormais, outre `NullEngine`, un `CachedEngine` (réponses
connues pour les tests Node) et `dispatchEngineRequest` (routage du protocole
worker en processus). Le calcul réel de l'application reste Univer dans le
renderer.

## Vérification

Trois harnais répondent à trois questions différentes :

| Question | Harnais | Ce qu'il couvre |
| --- | --- | --- |
| Le fichier est-il valide pour un autre programme ? | `tools/xlsx-verify/` | Un classeur écrit par l'application est relu par **openpyxl**, une implémentation Python sans lien avec SheetJS (69 attentes), et le paquet lui-même est parcouru avec `zipfile` et `ElementTree` seuls (10 attentes : partie présente, type déclaré, relation résolue). Deux tests négatifs prouvent que les vérificateurs détectent une perte. |
| Excel rouvre-t-il le fichier sans réparation ? | `tools/excel/` | Un classeur écrit par Excel, modifié par l'application, rouvert par Excel. Demande Windows et une licence Excel. |
| Les axes tiennent-ils **ensemble** ? | `tools/corpus/fuzz.ts` | Quatre-vingts classeurs tirés d'une graine, chacun sur trois tours **et dans les deux sens** : le tirage est aussi comparé au modèle qui revient, ce qui étend la comparaison exacte aux combinaisons que personne n'a écrites. La matrice traite un axe à la fois ; le tirage les combine, et c'est là que vivaient tous les défauts trouvés. Il couvre aussi la couche hybride — parties conservées, relations à cible absolue ou externe, renommage d'identifiants, déclarations de type — qui est la plus risquée du projet. Un échec nomme la graine, donc il est reproductible plutôt que seulement signalé. |
| Un fichier étranger survit-il à notre enregistrement ? | `tools/corpus/` sur les fixtures d'openpyxl | Ouvrir, modifier, enregistrer : le geste le plus courant, et celui qu'aucun autre harnais ne vérifiait. Il a trouvé une cible de relation absolue mal résolue — un commentaire conservé dans le paquet mais nommé par rien. |
| Ce que nous écrivons est-il compris ailleurs ? | `tools/xlsx-verify/verify_matrix.py` | Les huit classeurs de la matrice, écrits par l'application, sont relus par **openpyxl** : 184 attentes couvrant valeurs, erreurs, dates, formules, styles, structure, visibilité, onglet actif, noms définis, éléments conservés. Un cas négatif exige qu'une matrice dépouillée soit rejetée en nommant ce qui manque — sans lui, « 184 attentes » ne voudrait dire que « 184 comparaisons ont eu lieu ». |
| Notre lecteur comprend-il un fichier écrit ailleurs ? | `tools/xlsx-verify/`, harnais « écrivain étranger » | **openpyxl** écrit les fichiers, notre lecteur les lit, et les attentes sont déclarées de ce côté-ci : le générateur dit ce que le fichier contient, le test dit ce que le modèle doit y trouver. C'est la seule vérification dont l'entrée ne vient pas de nous — et les quatre derniers défauts trouvés étaient tous des défauts de lecture, invisibles pour des fixtures écrites par la bibliothèque sur laquelle le lecteur est bâti. |
| Un document fait-il l'aller-retour par l'application elle-même ? | `smoke:roundtrip` | L'interface construit un document, le pont le confie au processus principal, celui-ci l'écrit sur le disque, le relit, et l'interface vérifie ce qui est revenu. C'est le seul test qui exerce la fenêtre, le pont, le disque et l'écrivain **ensemble** — et le seul qui exige aussi d'**échouer** : une seconde exécution demande un fichier dans un chemin impossible, et l'interface doit le signaler. |
| Le travail non enregistré survit-il à un arrêt brutal ? | `smoke:recovery` | Le plantage est joué en entier, pas en deux moitiés : un premier lancement charge un document et exige qu'il **ne soit pas** compté comme modifié, puis le modifie et exige que la grille le **signale** — sans ces deux sens, le contrôle passerait sans rien prouver —, demande une copie de secours, et le journal doit exister sur le disque ; un second lancement, sur le même profil, doit retrouver ces octets et annoncer **le même nombre de feuilles et de cellules** que celui mesuré à l'écriture. Rien n'est posé à la main : ce que le second lit est ce que le premier a écrit. Trois mutations — le minuteur qui ne copie jamais, une modification que la grille ne signale pas, une copie qui ne contient pas le document mesuré — prouvent que le harnais échoue, et nomment la différence. Une seule chose y est raccourcie : le contrôle demande un intervalle de 500 ms au lieu des 20 secondes de production, sinon le scénario durerait une minute ; le chemin de code, lui, est le même. |
| Une recherche amène-t-elle vraiment la sélection sur ses trouvailles ? | `smoke:find` | La recherche elle-même est un module pur, testé sans navigateur ; ce harnais vérifie la moitié qui a besoin d'une grille. La recherche est pilotée par la même poignée que le shell, et après chaque pas c'est la **cellule active** qui doit contenir la trouvaille : une recherche juste dont la sélection ne bouge pas est un message, pas un résultat. La suite est imposée — avant, avant, retour au début, avant — parce que l'ordre est ce qui casse : oublier où l'on en était échoue au deuxième pas, ne jamais boucler échoue au troisième. Trois mutations le font échouer, dont celle qui a trouvé le défaut : une sélection qui compte comme une édition. |
| Ce qu'Univer fait de ce qu'on lui remet est-il ce qu'on croit ? | `smoke:model` | Les tests de conversion tournent sur l'adaptateur seul, sans Univer : ils ne peuvent pas dire ce que la grille fait de l'instantané qu'elle reçoit, alors que c'est de là que dépend la règle « ce que la grille ne peut pas montrer, elle ne doit pas l'effacer ». Ce contrôle monte un document qui contient une de chaque chose dans une **vraie** grille, le relit, puis **tape** dans une cellule qui porte un motif, une diagonale et un retrait, et compare **50 champs** avant et après en nommant le premier qui a bougé. La comparaison vit dans `packages/grid-ui/src/model-digest.ts` : un champ par ligne et par colonne plutôt qu'une carte rendue en bloc, et les tailles comparées **dans la moitié de pixel** que la conversion coûte au plus — les ignorer serait plus simple et cacherait exactement la perte que ce filet existe pour trouver. Deux mutations font disparaître les hauteurs de lignes puis les largeurs de colonnes de la lecture : le contrôle les nomme, une par une. Il vérifie aussi ce qu'une comparaison de documents ne peut pas prouver — **qu'une somme est calculée** : une feuille portant `SUM(A1:A3)` sans valeur en cache est montée, la somme doit apparaître (**5**, le texte étant ignoré), puis un nombre est écrit dans la plage et la somme doit **changer** (**15**). Le calcul est asynchrone : le contrôle attend qu'elle bouge, parce qu'attendre « un nombre » rendrait la main sur la valeur périmée et déclarerait un recalcul qui n'a pas eu lieu. |
| Le paquet autour du document est-il bien formé ? | `tools/xlsx-verify/verify_corpus.py` | Le harnais de corpus compare deux **documents** ; le paquet n'en est pas un. Cet audit prend les classeurs réels, les écrit, et les parcourt avec `zipfile`, `ElementTree` et `openpyxl` : partie déclarée, déclaration vivante, relation résolue, fichier lisible. Il a trouvé quatre défauts invisibles à la comparaison — dont un `xl/workbook.xml` avec un préfixe non déclaré, c'est-à-dire un fichier qui n'est plus du XML. `--self-test` prouve qu'il sait refuser. |
| La grille abîme-t-elle les fichiers réels ? | `smoke:corpus` | Deux étages étaient mesurés et aucun ne voyait celui-là : `tools/corpus` mesure la couche fichier sur les classeurs réels, et `smoke:model` mesure la grille sur un document **écrit pour l'occasion**. Ce contrôle ouvre chaque classeur de `fixtures/private/` comme un utilisateur l'ouvre, le monte dans la grille, le relit et le compare champ par champ au document chargé. Les **21 fichiers réels** passent — 30 secondes pour les vingt et un. Une mutation — l'adaptateur qui cesse de reporter la couleur d'onglet — les fait échouer en nommant la feuille et les deux valeurs (`WiZ_Performance.tabColor: "FFFFFF00" → absent`). Sans corpus, il le dit et réussit, comme la suite de corpus se saute | Poste, avec `fixtures/private/` |
| Ce qui est livré est-il ce qui a été vérifié ? | `smoke:packaged` | Les cinq contrôles ci-dessus rejouent les sources : ils rebâtissent avant de lancer, donc aucun ne dit quoi que ce soit du binaire qui part chez l'utilisateur. Ce contrôle les rejoue **contre l'application empaquetée**, en nommant son exécutable par `CELLFORGE_SMOKE_APP` — les assertions ne sont pas réécrites, seule l'application lancée change, sinon la vérification de l'artefact pourrait passer en testant autre chose. Il refuse deux situations qui rendraient son vert mensonger : pas d'artefact du tout, et un artefact **plus vieux que les sources** qu'il certifierait (horodatage d'`app.asar` contre le fichier source le plus récent). Quatre mutations : un exécutable nommé qui n'existe pas (échec immédiat, pas de repli sur les sources — c'est le repli qui serait le pire des verts), un paquet absent, un paquet périmé, et une archive `app.asar` retirée de l'application (les contrôles échouent, ce qui prouve qu'ils lancent bien l'artefact). Seule la plateforme macOS a été mesurée ici. |
| Un fichier réel survit-il à trois enregistrements ? | `tools/corpus/` | Deux questions, parce que l'une ne voit pas ce que voit l'autre. **Trois tours** : chaque classeur de `fixtures/private/` est réenregistré trois fois, et un fichier dont le rapport n'annonçait aucune perte ne doit pas changer. **Sens inverse** : la matrice de référence compare le modèle *construit* à celui qui revient, seule façon de voir ce que l'écriture oublie — c'est ainsi qu'ont été trouvés la visibilité d'une feuille masquée, la feuille active, les dimensions par défaut et le drapeau de tableau dynamique. |

Le premier tourne partout où Python est disponible (`pnpm setup:verify`) ; le
second seulement sur un poste Windows ; le troisième partout où Electron peut
s'ouvrir une fenêtre. Le premier ne remplace pas le second : openpyxl n'est pas
Excel. Mais il couvre le cas que les tests unitaires ne peuvent pas couvrir — un
lecteur et un écrivain issus du même code peuvent se tromper ensemble.

Deux règles valent pour tous ces harnais, et toutes deux se sont payées. **Un
harnais qui ne peut pas échouer ne certifie rien** : chacun a son cas négatif, et
les vérifications nouvelles s'écrivent en cassant exprès ce qu'elles surveillent,
pour voir le message qu'elles produisent. **Un harnais qui échoue doit rendre la
main** : une application laissée vivante garde les tuyaux du script, et l'appelant
attend un délai qui ne finit plus — c'est ainsi qu'un échec du scénario de
plantage a bloqué la construction dix minutes au lieu d'une seconde. Chaque
lancement est donc attendu jusqu'à sa mort, sur tous les chemins, y compris ceux
qui échouent.

## Fidélité hybride du paquet

Le modèle décrit des cellules, des styles et de la mise en page ; il ne sait rien
d'un graphique, d'une image, d'un cache de tableau croisé dynamique. Régénérer le
paquet à partir de lui **supprime** tout le reste. La couche hybride recopie donc
ce qu'elle ne comprend pas, et rétablit ce qui le rend atteignable :

| Étape | Où | Ce qu'elle règle |
| --- | --- | --- |
| Propriétés du document | `ooxml.ts`, `applyCoreProperties` | La partie est **patchée**, jamais reconstruite : les huit champs que le modèle porte sont écrits dans l'ordre du schéma, avec les valeurs échappées, et ce que le modèle ne nomme pas — une catégorie, une révision — reste tel quel. Côté lecture, la couche brute relit les champs que la bibliothèque ignore |
| Réglages de vue | `ooxml.ts`, `applySheetViews` | `<sheetView>` est **patché** et non remplacé : la bibliothèque y écrit `workbookViewId` et `tabSelected`, qui ne sont pas à nous. Le quadrillage, le zoom, le sens de lecture, l'affichage des zéros, des formules et des en-têtes, le mode d'affichage viennent du modèle, et un réglage que le fichier n'a jamais énoncé n'est pas inventé — sinon chaque enregistrement réécrirait une vue que personne n'a choisie. Les autres attributs sont conservés par nom et par valeur, parce qu'un champ par attribut est une course qu'aucune application ne gagne. Côté grille, `univer-adapter.ts` distingue « le fichier l'a dit » de « personne n'a rien dit » en comparant l'instantané à ce qu'il a reçu, parce qu'un instantané d'Univer affirme toujours ces champs |
| Curseur et sélection | `ooxml.ts`, `applySheetSelections` | `<selection>` est **reconstruit** et non complété : la bibliothèque écrit sa propre sélection vide, et deux sélections pour un volet laisseraient un lecteur deviner. Une sélection qui n'énonce ni curseur ni zone est ignorée — la confondre avec une affirmation donnerait un curseur à des documents où personne n'en a placé. L'application conserve la position **du fichier**, pas la sienne : la grille ne donne pas son curseur dans son instantané (`univer-adapter.ts` la reporte du modèle précédent) |
| Réglages de mise en page | `ooxml.ts`, `applySheetFormat` | Même règle sur `<sheetFormatPr>` : largeur de base, lignes masquées par défaut, hauteur posée à la main, bords épais |
| Recopie des parties inconnues | `ooxml.ts`, `applyPreservedParts` | Tout ce que l'écrivain ne produit pas est copié octet pour octet. `calcChain.xml` est abandonné à dessein : c'est un cache que toute édition invalide, et Excel le reconstruit. `metadata.xml` aussi, parce que la bibliothèque écrit le sien et le nomme depuis sa propre partie `workbook.xml`. |
| Fusion des types de contenu | `ooxml.ts`, `mergeContentTypes` | Une partie recopiée n'existe pour un lecteur que si le paquet déclare son type. Les `Default` et `Override` du fichier sont ajoutés à ceux de l'écrivain, dédoublonnés par extension et par nom de partie. |
| Éléments de référence conservés | `PRESERVED_ELEMENTS` | Un dessin n'est pas nommé depuis la feuille, il est nommé **par une relation**. `<drawing r:id="rId1"/>` doit donc survivre, comme `<legacyDrawing>`, `<tableParts>`, `<hyperlinks>`, et tous les autres enfants de `CT_Worksheet` que l'écrivain ne produit pas. |
| Relations restaurées | `ooxml.ts`, `planRelationships` | Les relations dont la cible est une partie transportée sont réécrites sous un identifiant propre — `cfp1` pour une feuille, `cfw1` pour le classeur — parce que l'écrivain attribue `rId1` et suivants aux siennes : une collision pointerait silencieusement le dessin vers autre chose. Une relation vers une partie que l'écrivain référence déjà, comme le thème, n'est pas restaurée : elle nommerait la même partie deux fois, et chaque aller-retour en ajouterait une. |
| Références de classeur restaurées | `ooxml.ts`, `applyWorkbookParts` | `<pivotCaches>` et `<externalReferences>` sont les seuls éléments qui nomment un cache de TCD ou une liaison externe, et ils vivent dans la partie que l'écrivain régénère. Ils y sont replacés selon `CT_Workbook` — `<externalReferences>` avant `calcPr`, `<pivotCaches>` après — donc après `forceFullCalculation`, qui insère `calcPr`. |
| Référence pendante supprimée | `ooxml.ts`, `referencesOnlyRestoredIds` | Un élément qui nomme une relation non restaurée ferait nommer au fichier ce qui n'existe pas. Perdre le dessin vaut mieux que casser le classeur : l'élément disparaît avec la partie. |

Ce que la couche ne fait pas, et pourquoi : le projet de macros VBA n'est pas
recopié. Un `.xlsx` dont le type de contenu dit « sans macros » ne peut pas en
porter utilement ; il faudrait écrire un `.xlsm`. Les autres exclusions sont des
caches — `calcChain.xml`, `metadata.xml` — que l'écrivain reconstruit ou
reformule, et dont une copie périmée ferait plus de mal que de bien.

## Processus

```
Electron main (ESM)          preload (CJS, sandboxé)        renderer (sandboxé)
  fenêtre, menus       ◀────  window.cellforge   ─────▶      React + Univer
  dialogue fichiers            (contextBridge)               modèle + xlsx-io
  écriture atomique
```

- `contextIsolation: true`, `sandbox: true`, `nodeIntegration: false` : le
  renderer ne voit ni Node ni le disque.
- La navigation est bloquée et tout lien externe part vers le navigateur du
  système.
- **Le preload doit être CommonJS et regroupé en un seul fichier.** Un preload
  sandboxé ne peut pas charger un fichier voisin : esbuild l'inline donc dans
  `dist/preload/preload.cjs`, sinon `window.cellforge` est absent.
- Le module partagé `shared/ipc.cts` est CommonJS pour la même raison : un module
  CommonJS ne peut pas importer un module ES.

## Sauvegarde

`writeFileAtomic` écrit dans un fichier temporaire du même dossier, force le
vidage sur disque, puis remplace la cible par un `rename`. Un plantage ou un
disque plein laisse donc toujours soit l'ancien fichier, soit le nouveau — jamais
un fichier tronqué. Les préférences suivent le même chemin et **n'échouent jamais
l'application** : un profil non inscriptible est journalisé et ignoré.

### Journal de récupération

Le renderer possède le document — le modèle vit chez lui, et l'écrivain aussi —
donc le processus principal ne peut pas sauvegarder tout seul : il ne peut
stocker que les octets qu'on lui donne. Le renderer envoie donc une copie toutes
les 20 secondes tant que le document est modifié, et le processus principal
l'écrit dans `<userData>/recovery/`.

L'écriture se fait en **deux temps** : les octets, puis le manifeste qui les
nomme. L'ordre inverse laisserait un plantage produire un manifeste décrivant un
fichier jamais écrit — une récupération qui ment. Cet ordre-ci ne peut laisser
qu'un fichier non référencé, que l'écriture suivante ramasse. Chaque copie porte
un nom qui lui est propre pour que l'ancienne reste lisible jusqu'à ce que la
nouvelle soit complète.

La copie est restaurée au lancement suivant comme travail **non enregistré** :
l'utilisateur est prévenu, et enregistrer ou renoncer passe par les chemins qui
existent déjà. Le module [`recovery.ts`](../apps/desktop/src/main/recovery.ts)
ne connaît pas Electron — le dossier est un paramètre — ce qui permet de le
tester avec un dossier temporaire.

## Pièges Electron rencontrés (et ce qui les détecte)

| Piège | Symptôme | Détection |
| --- | --- | --- |
| `await app.whenReady()` au niveau racine d'un main ESM | Interblocage : la fenêtre n'apparaît jamais, `whenReady` ne se résout pas | `pnpm --filter @cellforge/desktop smoke` |
| Preload sandboxé important un fichier voisin | `Unable to load preload script`, pont absent | Le renderer signale explicitement l'absence du pont |
| Sortie console invisible sous Windows (binaire GUI) | Aucune trace exploitable | `CELLFORGE_SMOKE_LOG` écrit les étapes dans un fichier |

Le test de démarrage imprime chaque étape (`main module loaded` → `window
created` → `CELLFORGE_SMOKE_OK`) : quand il échoue, la dernière étape affichée
désigne la couche fautive.

## Performance

Le renderer est un bundle unique de 7,6 Mo (1,9 Mo compressés) : Univer embarque
toutes ses traductions en morceaux séparés, chargés à la demande.

Le coût de l'aller-retour de fichiers est désormais **mesuré**, et non plus
supposé. La couche hybride ouvre tout le paquet — elle décompresse une partie
qu'elle ne fera que recopier — ce qui peut transformer un travail linéaire en
travail quadratique sans jamais produire un résultat faux. D'où une mesure :

| Cellules | Écriture | Relecture |
| --- | --- | --- |
| 16 000 | 78 ms | 81 ms |
| 80 000 | 199 ms | 296 ms |
| 160 000 | 361 ms | 633 ms |

La croissance est linéaire. `tools/corpus/test/scale.test.ts` en fait un
garde-fou : quatre fois plus de cellules ne doivent pas coûter douze fois plus de
temps, et le contenu doit revenir intact — une réponse fausse rendue vite n'est
pas une réussite.

Deux étapes d'optimisation restent prévues : réduire les locales importées
d'Univer, et sortir `xlsx-io` et le recalcul dans un worker pour que le rendu ne
se bloque pas sur un gros fichier.

## Schéma d'ensemble (Mermaid)

> Section ajoutée le 13 nov 2026 lors de l'audit de documentation ; elle reprend les couches et processus décrits plus haut.

```mermaid
flowchart LR
  subgraph Desktop["@cellforge/desktop (Electron 44)"]
    MAIN["main (ESM)<br/>fenêtre, menus, dialogues, writeFileAtomic,<br/>recovery/ toutes les 20 s"] <-->|IPC window.cellforge| PRE["preload (CJS, sandboxé)"]
    PRE <--> REN["renderer (sandboxé)<br/>React + Univer"]
  end
  REN --> GRID["@cellforge/grid-ui<br/>grille Univer, barre de formule, i18n fr/en"]
  REN --> IO["@cellforge/xlsx-io<br/>readWorkbook / writeWorkbook, CSV,<br/>rapport de compatibilité, couche OOXML maison"]
  REN --> ENG["@cellforge/engine<br/>IEnginePort, worker, FormulaEngine"]
  IO --> MODEL["@cellforge/model<br/>WorkbookModel (source de vérité)"]
  GRID <-->|toUniverWorkbook / fromUniverWorkbook| MODEL
  IO <--> XLSX[".xlsx / .csv sur disque (via main)"]
  MAIN --> UD["userData : preferences.json, recovery/"]
  TOOLS["tools/ : xlsx-verify (openpyxl), corpus, libreoffice, excel"] -.->|vérifient| IO
```
