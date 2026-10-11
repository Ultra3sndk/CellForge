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
partie des styles. Trois manques ont été comblés à côté d'elle, chacun dans un
module isolé et testé :

| Manque | Module | Moyen |
| --- | --- | --- |
| Italique, souligné, barré : ni lus ni écrits | `xlsx-io/src/ooxml.ts` | Après écriture, l'archive est rouverte, `<fonts>` et `<cellXfs>` reçoivent une police et un format par combinaison décorée, et seules les cellules concernées sont repointées. À la lecture, les mêmes attributs sont relus dans le XML brut. |
| Recalcul à l'ouverture | `xlsx-io/src/ooxml.ts` | `<calcPr calcId="0" fullCalcOnLoad="1"/>` est inséré dans `workbook.xml` : le modèle conserve les valeurs mises en cache, donc un lecteur qui les croirait afficherait un résultat périmé après une modification. |
| Cellules vides mises en forme | `xlsx-io/src/read.ts` | `sheetStubs` est activé à la lecture : sans lui, `<c r="A1" s="3"/>` disparaît et la mise en forme avec. |
| Collage : le chemin de la grille n'est pas atteignable depuis l'offre open-source | `grid-ui/src/clipboard.ts` et `CellForgeGrid.tsx` | Les événements `copy`, `cut` et `paste` sont traités par l'application, en TSV et en HTML. `Ctrl+C`/`Ctrl+X` sont convertis en `execCommand('copy'|'cut')`, parce que Chromium n'émet ces événements que pour une sélection de texte. |
| CSV | `xlsx-io/src/csv.ts` | Analyse et sérialisation complètes, dialecte détecté (virgule, point-virgule, tabulation, barre verticale), directive `sep=` d'Excel, conversion vers et depuis le modèle. |

La couche `ooxml.ts` réécrit une partie du zip après coup. C'est assumé pour
l'instant : la phase 4 remplacera l'écriture entière par une couche qui recopie à
l'octet près ce qu'elle ne comprend pas, et ce coût disparaîtra avec elle.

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
toutes ses traductions en morceaux séparés, chargés à la demande. Les étapes
d'optimisation prévues sont, dans l'ordre : réduire les locales importées,
sortir `xlsx-io` et le recalcul dans un worker, puis mesurer le temps d'ouverture
d'un classeur de 100 000 lignes.
