# Raccourcis clavier

Deux couches se partagent le clavier : **l'application**, qui déclare ses
raccourcis dans le menu ([`apps/desktop/src/main/menu.ts`](../apps/desktop/src/main/menu.ts)),
et **la grille**, qui gère la navigation et l'édition dans la feuille. Ce
document dit laquelle fait quoi, parce qu'un raccourci documenté au mauvais
endroit est un raccourci qu'on ne retrouve pas.

## Application

Ces raccourcis sont déclarés dans le menu ; ils fonctionnent donc même quand le
focus est dans la feuille. Les libellés du menu suivent la locale du système
(`fr` ou `en`, français par défaut) ; **les touches, elles, ne changent pas** :
`apps/desktop/test/menu.test.ts` compare les deux menus et exige qu'ils ne
diffèrent que par leurs mots.

| Raccourci | macOS | Action |
| --- | --- | --- |
| `Ctrl+N` | `Cmd+N` | Nouveau classeur |
| `Ctrl+O` | `Cmd+O` | Ouvrir un classeur |
| `Ctrl+S` | `Cmd+S` | Enregistrer |
| `Ctrl+Shift+S` | `Cmd+Shift+S` | Enregistrer sous |
| `Ctrl+P` | `Cmd+P` | Mise en page et export PDF (Fichier ▸ Mise en page et PDF…) |
| `Ctrl+U` | `Cmd+U` | Vérifier les mises à jour (Fichier ▸ Vérifier les mises à jour…) |
| `Ctrl+Z` | `Cmd+Z` | Annuler |
| `Ctrl+Y` | `Cmd+Shift+Z` | Rétablir |
| `Ctrl+Shift+V` | `Cmd+Shift+V` | Collage spécial (Édition ▸ Collage spécial…) |
| `Ctrl+F` | `Cmd+F` | Ouvrir le champ de recherche |
| `Ctrl+H` | `Cmd+H` | Rechercher et remplacer (Édition ▸ Rechercher et remplacer…) |
| `Ctrl+Shift+G` | `Cmd+Shift+G` | Insérer un graphique (Insertion ▸ Graphique…) |
| `Ctrl+T` | `Cmd+T` | Tableaux structurés (Insertion ▸ Tableau structuré…) |
| `Ctrl+Shift+D` | `Cmd+Shift+D` | Tableau croisé dynamique (Insertion ▸ Tableau croisé dynamique…) |
| `Ctrl+Shift+M` | `Cmd+Shift+M` | Note de cellule (Insertion ▸ Note de cellule…) |
| `Ctrl+K` | `Cmd+K` | Lien hypertexte (Insertion ▸ Lien hypertexte…) |
| `Ctrl+Shift+F` | `Cmd+Shift+F` | Trier et filtrer (Données ▸ Trier et filtrer…) |
| `Ctrl+E` | `Cmd+E` | Remplissage instantané — Flash Fill (Données ▸ Remplissage instantané) |
| `Ctrl+F3` | `Cmd+F3` | Gestionnaire de noms (Données ▸ Gestionnaire de noms…) |
| `Ctrl+Shift+K` | `Cmd+Shift+K` | Valeur cible (Outils ▸ Valeur cible…) |
| `Ctrl+Shift+L` | `Cmd+Shift+L` | Solveur d'optimisation (Outils ▸ Solveur…) |
| `Ctrl+Shift+A` | `Cmd+Shift+A` | Audit de formules : antécédents, dépendants et pas à pas (Outils ▸ Audit de formules…) |
| `` Ctrl+` `` | `` Cmd+` `` | Afficher / masquer les formules sur la feuille (Affichage ▸ Afficher les formules) |
| `Ctrl+Shift+P` | `Cmd+Shift+P` | Palette de commandes (Affichage ▸ Palette de commandes…) |
| `Ctrl+/` | `Cmd+/` | Guide des raccourcis clavier (Affichage ▸ Raccourcis clavier…) |
| `Ctrl+X` / `Ctrl+C` / `Ctrl+V` | `Cmd+X` / `Cmd+C` / `Cmd+V` | Couper, copier, coller |
| `Ctrl+A` | `Cmd+A` | Tout sélectionner |
| `Ctrl+=` / `Ctrl+-` / `Ctrl+0` | `Cmd+=` / `Cmd+-` / `Cmd+0` | Agrandir, réduire, taille réelle |
| `F11` | `Ctrl+Cmd+F` | Plein écran |
| `Ctrl+R` | `Cmd+R` | Recharger la fenêtre |
| `Ctrl+Q` | `Cmd+Q` | Quitter — sur macOS, « Fermer la fenêtre » est dans le menu Fichier |

L'import et l'export CSV ainsi que l'enregistrement chiffré (`Fichier ▸ Enregistrer avec mot de passe…`) n'ont pas de raccourci : ce sont des commandes de menu
(`Fichier ▸ Importer un CSV…` / `Exporter en CSV…` / `Enregistrer avec mot de passe…`), également accessibles depuis la
palette de commandes (`Ctrl+Shift+P` / `Cmd+Shift+P`). Il en va de même pour
`Insertion ▸ Forme ou image…`, `Insertion ▸ Graphique sparkline…`, `Insertion ▸ Segment de TCD…`, `Insertion ▸ Commentaires en fil…`, `Édition ▸ Texte riche de la cellule…`, les commandes sans raccourci du menu `Données`
(`Mise en forme conditionnelle…`, `Validation des données…`,
`Supprimer les doublons…`, `Convertir (texte en colonnes)…`,
`Requêtes d’import…`, `Liaisons externes…`), `Outils ▸ Protéger la feuille…`, `Outils ▸ Scripts d’automatisation…` et les actions `Affichage ▸ Figer / Libérer les volets` et `Affichage ▸ Volet Tableau croisé…`.

## Recherche

Le champ de recherche s'ouvre par `Ctrl+F` / `Cmd+F`, ou par Édition ▸
Rechercher… Il cherche dans le **classeur**, onglet par onglet, et la feuille
masquée est laissée de côté : y amener la sélection ne montrerait rien.

| Touche | Action |
| --- | --- |
| `Entrée` | Trouvaille suivante, en repartant du début après la dernière |
| `Échap` | Fermer le champ |

La recherche suit les conventions d'Excel : le **texte affiché** d'une cellule
est ce qui est cherché — donc le résultat d'une formule, pas la formule — et la
casse est ignorée. Il n'y a pas de `Maj+Entrée` pour remonter : la recherche va
toujours vers l'avant, et le message dit quand elle est repartie du début. La
recherche elle-même est un module pur
([`packages/grid-ui/src/search.ts`](../packages/grid-ui/src/search.ts)), testé
sans navigateur.

## Presse-papiers

Le presse-papiers est câblé par **l'application**, pas par la grille : le chemin
de collage de l'offre open-source d'Univer n'est pas atteignable. Deux
représentations sont écrites et lues, comme Excel le fait lui-même.

| Sens | Ce qui circule | Ce qui est conservé |
| --- | --- | --- |
| Copie | `text/plain` (TSV) et `text/html` (`<table>`) | Valeurs ; les nombres sont marqués `x:num` |
| Collage | `text/html` d'abord, `text/plain` ensuite | Nombres, booléens, erreurs, formules (`x:fmla`), texte |

`Ctrl+C` et `Ctrl+X` sont convertis en `document.execCommand('copy'|'cut')`
parce que Chromium n'émet ces événements que pour une sélection de texte : sans
cette conversion, copier une cellule ne ferait rien. Le collage passe par
l'événement `paste`.

Les nombres sont écrits en clair dans `x:num` et affichés selon la locale du
lecteur : c'est ce qui fait qu'un `1250,5` français et un `1250.5` anglais se
collent tous deux comme des nombres.

## Feuille

La navigation et l'édition dans les cellules sont fournies par **la grille**
(Univer) et non redéfinies ici. Les touches attendues d'un tableur s'y
appliquent — flèches, `Tab`, `Entrée`, `F2`, `Échap`, `Suppr`, `Origine`,
`Fin`, `Page suivante`/`Page précédente`, et les combinaisons avec `Ctrl`/`Cmd`
et `Maj` pour étendre une sélection.

La poignée de recopie — le petit carré en bas à droite de la sélection — est
également fournie par la grille.

Ce document ne recopie pas la liste complète des raccourcis d'Univer, qui
appartient à sa documentation et changerait ici sans que rien ne le signale.
Les raccourcis listés plus haut sont ceux que ce dépôt déclare : le menu est
décrit dans [`menu-template.ts`](../apps/desktop/src/main/menu-template.ts), et
`apps/desktop/test/menu.test.ts` vérifie, accélérateur par accélérateur, que ce
tableau et le menu disent la même chose — un document que rien ne contrôle est un
document qui dérive.

## Récupération après un arrêt brutal

Il n'y a pas de raccourci : la copie de secours est écrite automatiquement
toutes les 20 secondes tant que le document a des modifications non
enregistrées, et restaurée au lancement suivant avec un message qui le dit.
Enregistrer le document — ou choisir de perdre les modifications — efface la
copie.
