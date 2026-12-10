# Guide utilisateur — CellForge

> Mis à jour le 10/12/2026. Voir [README](../README.md), [FORMAT-DONNEES](FORMAT-DONNEES.md),
> [SHORTCUTS](SHORTCUTS.md), [COMPATIBILITY](COMPATIBILITY.md) et [EXPLOITATION](EXPLOITATION.md).

## Ouvrir l'application

CellForge s'utilise comme application desktop autonome sur Windows 11, macOS et Linux.

- **Depuis l'application empaquetée (macOS signée et notarisée)** : monter l'image disque `apps/desktop/release/CellForge-1.0.0-universal.dmg` (ou la télécharger depuis GitHub Releases `Ultra3sndk/CellForge`), glisser **CellForge.app** dans `/Applications` puis l'ouvrir directement sans avertissement Gatekeeper (signé Developer ID `27UVP5RX47` et notarisé par Apple). L'application vérifie ensuite automatiquement les mises à jour (pastille `v1.0.0` / `MAJ v…` dans l'en-tête et raccourci `Cmd+U`).
- **Depuis les sources (développement)** :
  ```bash
  pnpm install
  pnpm dev
  ```
- **Ouvrir directement un fichier** : passer le chemin d'un fichier `.xlsx` ou `.xlsm` en argument au lancement ou l'ouvrir via le système. CellForge utilise un verrou d'instance unique : une seconde invocation ramène la fenêtre déjà ouverte au premier plan et y charge le classeur demandé.

La langue des menus, des boîtes de dialogue et de la grille suit automatiquement la langue du système (**français** par défaut, **anglais** si la langue système commence par `en`). L'enveloppe s'adapte également au thème clair ou sombre du système (`prefers-color-scheme`).

## Découvrir l'écran principal

La fenêtre principale s'organise de haut en bas en six zones :

1. **Barre de menus native** : `Fichier`, `Édition`, `Insertion`, `Données`, `Outils`, `Affichage` et `Fenêtre` (tous les raccourcis sont détaillés dans [SHORTCUTS.md](SHORTCUTS.md)).
2. **Barre d'en-tête** : logo `CF`, nom du classeur actif (accompagné d'une pastille orange lorsque des modifications ne sont pas encore enregistrées), et boutons d'action rapide : `Nouveau`, `Ouvrir`, `Enregistrer`, `Enregistrer sous`, `Importer un CSV`, `Exporter en CSV`, `PDF`, `Insérer un graphique`.
3. **Bandeaux contextuels** (affichés à la demande) :
   - **Champ de recherche** (`Ctrl+F` / `Cmd+F`) : recherche dans tout le classeur ;
   - **Bandeau d'information** : confirmations d'import/export CSV, restauration après arrêt brutal ou messages d'erreur (fermable par `×`) ;
   - **Bandeau de compatibilité** : liste les fonctionnalités du fichier qui seraient dégradées ou perdues à l'enregistrement.
4. **Barre de formule** : référence de la sélection active (`A1` ou `A1:C4`), icône `fx` et champ d'édition directe d'une valeur ou formule (`Entrée` pour valider, `Échap` pour rétablir le contenu précédent).
5. **Grille tableur (Univer 1.6.2 OSS)** : barre d'outils de mise en forme, grille canvas, poignée de recopie (carré en bas à droite de la sélection), onglets de feuilles, zoom en pied de grille et calques interactifs (`ChartLayer`, `DrawingLayer`, `CommentsSparklinesLayer`, `SheetRulesLayer`, `SlicerLayer`, `AuditLayer`).
6. **Barre d'état** : état courant (`Prêt`) et statistiques instantanées de la sélection (`Nombre`, `Somme`, `Moyenne` dès qu'au moins une cellule numérique est sélectionnée, jusqu'à 200 000 cellules).

## Utilisation pas à pas

### 1. Créer, ouvrir et enregistrer un classeur `.xlsx`

1. **Créer** : cliquer sur `Nouveau` ou appuyer sur `Ctrl+N` (`Cmd+N` sur macOS). Un classeur vierge s'ouvre avec une feuille nommée `Feuille1` (ou `Sheet1` en anglais).
2. **Ouvrir** : cliquer sur `Ouvrir` (`Ctrl+O` / `Cmd+O`) et choisir un classeur `.xlsx` ou `.xlsm`. Les 10 derniers fichiers ouverts encore présents sur le disque sont accessibles dans `Fichier ▸ Ouvrir un fichier récent` (le chemin complet apparaît en infobulle pour distinguer deux fichiers homonymes).
3. **Vérifier le bandeau de compatibilité** : à l'ouverture, CellForge inventorie l'archive. Si un élément est dégradé ou non pris en charge (par exemple des macros VBA, du texte enrichi multi-styles dans une même cellule ou un format par défaut de ligne/colonne), le bandeau jaune **Compatibilité** l'indique immédiatement.
4. **Enregistrer** : cliquer sur `Enregistrer` (`Ctrl+S` / `Cmd+S`) ou `Enregistrer sous` (`Ctrl+Shift+S` / `Cmd+Shift+S`). L'écriture est atomique (fichier temporaire + synchronisation disque + renommage) afin d'éviter tout fichier tronqué en cas de coupure.
5. **Cas des classeurs avec macros (`.xlsm`, `.xlsb`, `.xltm`, `.xlam`)** : CellForge ne conserve pas les macros VBA. Appuyer sur `Enregistrer` n'écrase jamais le fichier d'origine : l'application affiche un avertissement et ouvre le dialogue d'enregistrement pour créer une copie `.xlsx` séparée.

### 2. Saisir, calculer et mettre en forme

1. Cliquer sur une cellule et saisir une valeur (nombre, texte, booléen) ou une formule commençant par `=`. Les modifications peuvent aussi être saisies dans la barre de formule (`fx`) puis validées par `Entrée`.
2. Les formules courantes et les tableaux dynamiques (`FILTER`, `SORT`, `SORTBY`, `UNIQUE`, `SEQUENCE`, `XLOOKUP`, `LET`, `LAMBDA`…) sont recalculés par la grille. Lors de l'enregistrement, CellForge inscrit `<calcPr calcId="0" fullCalcOnLoad="1"/>` ainsi que les préfixes `_xlfn.` attendus par Excel.
3. Utiliser la barre d'outils de la grille pour appliquer polices, gras, italique, souligné, barré, couleurs, remplissages, bordures, alignements, renvoi à la ligne, fusions et formats numériques.
4. Utiliser la poignée de recopie pour étendre une série ou recopier une formule, et `Ctrl+Z` / `Ctrl+Y` (`Cmd+Z` / `Cmd+Shift+Z` sur macOS) pour annuler ou rétablir.
5. Les attributs de style ou de feuille que la grille ne dessine pas (motifs de remplissage, dégradés, retraits, regroupements de lignes/colonnes, volets fractionnés, mise en forme conditionnelle, validation de données, protection) sont préservés en mémoire tant que vous ne les écrasez pas, puis réécrits tels quels dans le `.xlsx`.

### 3. Copier et coller avec Excel ou d'autres applications

- `Ctrl+C`, `Ctrl+X` et `Ctrl+V` (`Cmd+C`, `Cmd+X`, `Cmd+V` sur macOS) sont gérés par CellForge avec une double représentation `text/html` (`<table>` avec attribut `x:num` pour les nombres) et `text/plain` (TSV).
- Au collage depuis Excel, CellForge lit d'abord le tableau HTML (conservant nombres, booléens, erreurs et formules `x:fmla`), puis se replie sur le texte tabulé. Un nombre copié depuis une locale française (`1250,5`) ou anglaise (`1250.5`) est conservé comme nombre.

### 4. Rechercher et remplacer dans le classeur

1. Appuyer sur `Ctrl+F` (`Cmd+F` sur macOS) pour rechercher, ou `Ctrl+H` (`Cmd+H`) pour ouvrir directement le mode **Rechercher et remplacer**.
2. Saisir le texte recherché puis appuyer sur `Entrée` (ou cliquer sur `Suivant`). Les options `Respecter la casse`, `Cellule entière` et `Dans les formules` permettent d'affiner la portée.
3. En mode remplacement, saisir le texte de substitution puis cliquer sur `Remplacer` ou `Tout remplacer`.
4. La barre indique la feuille, l'adresse A1, le rang (`Feuille1!C3 (1/2)`) ou le nombre de remplacements effectués. Appuyer sur `Échap` pour fermer le champ. Rechercher seul ne marque pas le classeur comme modifié.

### 5. Insérer et modifier un graphique

1. Sélectionner la plage de données dans la grille (par exemple `A1:C6`).
2. Cliquer sur `Insérer un graphique` dans la barre d'en-tête, ou utiliser `Insertion ▸ Graphique…` (`Ctrl+Shift+G` / `Cmd+Shift+G`).
3. Dans la boîte de dialogue, choisir :
   - **Type** : Histogramme (colonnes), Barres, Lignes, Secteurs, Anneau, Aires, Nuage de points, Radar (avec option `Radar rempli`), Bulles ou Surface ;
   - **Empilement** (`Groupé`, `Empilé`, `Empilé 100 %` pour colonnes, barres, lignes et aires), **Étiquettes de données** et **Courbe de tendance linéaire** ;
   - **Rendu 3D** : disponible pour Histogramme, Barres, Lignes, Aires, Secteurs et Surface ;
   - **Titre**, **Plage de données**, **Afficher la légende** et **Position de la légende** (`Droite`, `Haut droite`, `Gauche`, `Haut`, `Bas`).
4. Valider pour afficher le graphique en surcouche sur la feuille.
5. **Déplacer / redimensionner / éditer** : cliquer-glisser le graphique pour le déplacer, tirer la poignée en bas à droite lorsqu'il est sélectionné pour le redimensionner, ou double-cliquer dessus pour rouvrir le dialogue de modification. Les graphiques importés d'un type non éditable (graphiques combinés, boursiers…) restent affichés en lecture seule et sont réécrits à l'octet près.

### 6. Importer et exporter des fichiers CSV

- **Importer un CSV** : cliquer sur `Importer un CSV` ou `Fichier ▸ Importer un CSV…` (extensions `.csv`, `.txt`, `.tsv`). CellForge décode en UTF-8 strict avec repli automatique en Windows-1252, reconnaît la directive `sep=` d'Excel et détecte automatiquement le séparateur parmi `,`, `;`, tabulation et `|`. Le résultat ouvre un nouveau classeur « Sans titre » afin de ne jamais écraser le CSV source.
- **Exporter en CSV** : cliquer sur `Exporter en CSV` ou `Fichier ▸ Exporter en CSV…`. Seule la **feuille active** est exportée, en UTF-8 avec marque d'ordre des octets (BOM) pour préserver les accents dans Excel. Si la feuille contient des formules sans valeur calculée, le bandeau d'information signale leurs références (exportées vides).

### 7. Reprise après arrêt brutal et fermeture protégée

- Tant que le document comporte des modifications non enregistrées, CellForge écrit automatiquement une copie de secours dans `<userData>/recovery/` toutes les **20 secondes**.
- En cas d'arrêt brutal, le lancement suivant charge automatiquement la copie de secours en tant que document non enregistré et affiche un bandeau précisant le nom du classeur et l'horodatage de la sauvegarde. Enregistrer le classeur (ou choisir `Ne pas enregistrer` à la fermeture) efface la copie de secours.
- Avant toute action remplaçant le document courant (`Nouveau`, `Ouvrir`, `Importer un CSV`, fermeture de fenêtre), une boîte de confirmation s'affiche si le classeur est modifié.

### 8. Mise en page PDF, objets structurés, données et analyse

Les fonctionnalités avancées de la phase 5 sont directement accessibles depuis les menus et raccourcis :

- **Mise en page, aperçu visuel, impression et export PDF** (`Fichier ▸ Mise en page et PDF…`, `Cmd+P` / `Ctrl+P`, ou bouton `PDF`) : choix de l'orientation, du format de papier, de l'échelle ou de l'ajustement aux pages, des marges, du quadrillage, des en-têtes/pieds de page avec **aperçu visuel paginé** interactif, impression système directe (`Imprimer…`), enregistrement de la mise en page sur la feuille et export en PDF vectoriel (bordures, remplissages, MFC/barres de données/**jeux d'icônes**, sparklines, formes, images **JPEG et PNG avec transparence `/SMask`** et graphiques inclus).
- **Tableaux structurés** (`Insertion ▸ Tableau structuré…`, `Cmd+T` / `Ctrl+T`) : création depuis la sélection, choix du style, ligne d'en-tête, bascule de la ligne de totaux (`SOUS.TOTAL`) et suppression.
- **Tableaux croisés dynamiques, segments (slicers), champs calculés et drill-down** (`Insertion ▸ Tableau croisé dynamique…`, `Insertion ▸ Segment de TCD…` et `Affichage ▸ Volet Tableau croisé…`) : création rapide puis pilotage en temps réel depuis le volet droit (Lignes / Colonnes / Valeurs / Filtres, sélection de valeurs, regroupement numérique ou année/mois, **champs calculés** par formule de groupe, **segments interactifs** flottants cliquables sur la feuille et bouton **Explorer les détails (drill-down)** qui extrait les lignes sources dans une nouvelle feuille).
- **Notes, commentaires en fil modernes, sparklines, formes et images sur la grille** (`Insertion ▸ Note de cellule…`, `Commentaires en fil…`, `Graphique sparkline…`, `Forme ou image…`) : notes classiques (triangles rouges), **fils de discussion modernes** (indicateur violet, réponses horodatées, résolution/réouverture), mini-graphiques en cellule (courbe, histogramme, positif/négatif), et images/formes déplaçables et redimensionnables directement sur la feuille.
- **Protection de feuille et chiffrement par mot de passe (ECMA-376 AES-256)** (`Outils ▸ Protéger la feuille…` et `Fichier ▸ Enregistrer avec mot de passe…`) : verrouillage interactif des cellules protégées dans la grille avec permissions fines (tri, filtre, mise en forme, insertion/suppression…) et hachage compatible Excel ; ouverture automatique des `.xlsx` chiffrés par mot de passe (Agile AES-256 / Standard AES-128) via dialogue dédié, et enregistrement chiffré AES-256-CBC compatible Excel.
- **Requêtes d'import et liaisons externes** (`Données ▸ Requêtes d’import…` et `Données ▸ Liaisons externes…`) : création et actualisation de requêtes CSV, JSON ou tables HTML locales/web (protégées contre le SSRF), colonnes calculées, groupements, fusion/ajout de requêtes, aperçu des données chargées, et actualisation manuelle du cache des liaisons externes.
- **Valeur cible, Solveur, persistance et rapport de réponse** (`Outils ▸ Valeur cible…` et `Outils ▸ Solveur…`) : recherche de valeur cible avec bornes optionnelles, optimisation linéaire (Simplexe / entiers) ou non linéaire avec contraintes dynamiques, enregistrement/rechargement du modèle dans le classeur (`solver_*`) et génération d'une feuille **Rapport de réponse et sensibilité**.
- **Audit de formules, références 3D et 275 fonctions Excel natives** (`Outils ▸ Audit de formules…`, `Cmd/Ctrl+Shift+A` et `Affichage ▸ Afficher les formules`, `` Cmd/Ctrl+` ``) : flèches graphiques d'antécédents (bleu) et de dépendants (vert) sur la grille, évaluation pas à pas, prise en charge des références 3D multi-feuilles (`Jan:Mar!A1`), plages de colonnes/lignes entières (`A:A`, `1:1`), formes dynamiques (`INDIRECT`, `OFFSET`, `ROW`, `COLUMN`, `FORMULATEXT`…) et 275 fonctions natives dans `@cellforge/engine`.
- **Remplissage instantané (Flash Fill), texte riche et scripts d'automatisation** : `Données ▸ Remplissage instantané` (`Cmd/Ctrl+E`) pour compléter une colonne par l'exemple, `Édition ▸ Texte riche de la cellule…` pour formater plusieurs segments dans une même cellule avec aller-retour `.xlsx`, et `Outils ▸ Scripts d’automatisation…` pour écrire et exécuter des scripts JavaScript isolés (API `cf`) enregistrés dans le classeur.
- **Tri multicolonne et filtre automatique** (`Données ▸ Trier et filtrer…`, `Cmd/Ctrl+Shift+F`) : tri à plusieurs niveaux (croissant/décroissant, avec ou sans en-tête) et boutons de filtre interactifs directement sur la ligne d'en-tête dans la grille.
- **Mise en forme conditionnelle (13 types dont jeux d'icônes) et validation des données** (`Données ▸ Mise en forme conditionnelle…` / `Validation des données…`) : règles colorées, barres de données, nuances de couleurs et **jeux d'icônes** (`3TrafficLights1`, `3Arrows`, `3Flags`, `3Stars`, `4Arrows`, `5Rating`) évalués en direct sur la grille, listes déroulantes cliquables en cellule, info-bulles d'aide et contrôle de saisie.
- **Collage spécial, liens hypertexte, gestionnaire de noms, doublons, texte en colonnes et volets figés** : accessibles dans `Édition ▸ Collage spécial…` (`Cmd/Ctrl+Shift+V`), `Insertion ▸ Lien hypertexte…` (`Cmd/Ctrl+K`), `Données ▸ Gestionnaire de noms…` (`Cmd/Ctrl+F3`), `Supprimer les doublons…`, `Convertir (texte en colonnes)…` et `Affichage ▸ Figer / Libérer les volets`.

## Erreurs fréquentes

| Message ou situation | Cause | Solution |
| --- | --- | --- |
| `Ce fichier n'a pas pu être ouvert` | Fichier corrompu, non-ZIP, format binaire `.xls`/`.xlsb` non pris en charge, ou dépassement d'un plafond de sécurité (`80 Mio` compressé, `200 Mio` décompressé, `100 Mio` IPC). | Vérifier que le fichier est bien un `.xlsx`/`.xlsm` valide et de taille inférieure aux limites ; réenregistrer en `.xlsx` depuis Excel ou LibreOffice si nécessaire. |
| `L'accès aux fichiers n'est disponible que dans l'application.` | Interface ouverte directement dans un navigateur web via l'URL Vite, sans pont preload Electron. | Lancer l'application via `pnpm dev` ou via le binaire `CellForge.app`. |
| `Cette feuille est vide : il n'y a rien à exporter.` | Tentative d'export CSV sur une feuille active ne contenant aucune cellule. | Sélectionner l'onglet contenant les données avant de lancer `Exporter en CSV`. |
| `Formules sans résultat calculé, exportées vides` | La feuille active contenait des formules sans valeur en cache au moment de l'export CSV. | Laisser la grille recalculer la feuille ou recalculer dans Excel avant l'export CSV. |
| `Ce classeur contient des macros, que cette version ne sait pas écrire...` | Tentative d'enregistrement d'un `.xlsm` (ou `.xlsb`/`.xltm`/`.xlam`). | Comportement de protection normal : valider l'enregistrement en copie `.xlsx` ; le classeur original avec macros reste intact. |
| `Ce type de graphique est conservé tel quel et ne peut pas être modifié.` | Graphique importé d'un type non éditable (ex. combiné, boursier). | Le graphique est conservé à l'octet près à l'enregistrement mais ne peut être modifié que dans Excel ou LibreOffice. |
| `Aucun résultat` dans la recherche | Texte absent des feuilles visibles (ou présent uniquement dans une formule et non dans son résultat affiché, ou dans une feuille masquée). | Vérifier l'orthographe et noter que la recherche porte sur les valeurs affichées des feuilles visibles. |

## Bonnes pratiques

- Consulter systématiquement le bandeau **Compatibilité** à l'ouverture d'un classeur métier avant de l'enregistrer sur place ; utiliser `Enregistrer sous` en cas de doute.
- Privilégier le format `.xlsx` pour travailler : l'export CSV ne conserve qu'une seule feuille et ses valeurs affichées (ni formules, ni styles, ni graphiques).
- Ne pas supprimer manuellement les fichiers dans `<userData>/recovery/` pendant que CellForge est ouvert ; laisser l'application gérer le cycle de récupération.

## FAQ

**Pourquoi mes macros VBA ne sont-elles pas conservées ?**
CellForge écrit uniquement des classeurs `.xlsx` (sans macros). Un projet VBA (`xl/vbaProject.bin`) exige un classeur macro-enabled `.xlsm`. Pour éviter toute perte définitive, CellForge refuse d'écraser le fichier `.xlsm` d'origine et propose une copie `.xlsx`.

**Pourquoi un classeur contenant une mise en forme conditionnelle, des listes déroulantes ou des commentaires Excel reste-t-il intact après enregistrement ?**
CellForge utilise une couche OOXML hybride : tout élément ou partie d'archive qu'il ne sait pas éditer dans son interface est transporté tel quel en mémoire (`preservedParts` / `preservedElements`) et réécrit à l'octet près avec ses relations et types de contenu.

**Pourquoi la position de mon curseur dans un fichier rouvert correspond-elle à celle du fichier d'origine ?**
La grille Univer ne fournit pas la sélection dans son instantané d'enregistrement ; CellForge reporte donc délibérément les `<selection>` d'origine du fichier afin de ne pas réinitialiser la vue d'un classeur existant.

**Comment changer la langue ou le thème ?**
Il n'y a pas d'écran de réglages interne : la langue (`fr` ou `en`) suit celle du système d'exploitation et le thème clair/sombre de l'enveloppe suit l'apparence système.

**CellForge propose-t-il une édition collaborative en temps réel ?**
Non. L'édition collaborative temps réel est explicitement hors périmètre : CellForge est un tableur local mono-utilisateur.

## Capture

![Aperçu visuel et architecture — cellforge](apercu.png)

> *Fiche visuelle générée depuis la documentation vérifiée (remplaçable par une capture d'écran native lors d'un lancement interactif).*

