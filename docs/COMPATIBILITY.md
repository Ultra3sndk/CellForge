# Compatibilité

Ce document décrit **ce qui est mesuré**, pas ce qui est espéré. Chaque lecture et
chaque écriture produit un `CompatibilityReport` (`preserved`, `degraded`,
`dropped`, `parts`), affiché dans l'application avant tout enregistrement qui
perdrait quelque chose.

## Aujourd'hui (phase 1)

### Préservé à l'aller-retour

| Élément | Vérification |
| --- | --- |
| Nombres, textes, booléens | Test d'aller-retour, types conservés |
| Erreurs (`#DIV/0!`, `#N/A`, …) | Codes BIFF ⇄ littéraux testés |
| Formules, formules matricielles | `f`, `F`, drapeau de tableau dynamique |
| Valeurs de formule sans cache | Une cellule à formule peut n'avoir aucune valeur calculée |
| Recalcul à l'ouverture | `fullCalcOnLoad` écrit dans `workbook.xml` : un résultat périmé n'est jamais affiché |
| Formats numériques (standard et personnalisé) | `z` par cellule, `numFmt` par style |
| Polices : nom, taille, gras, couleur | Test de style |
| Italique, souligné, barré | Lus et écrits par la couche OOXML maison (`ooxml.ts`) |
| Remplissages unis | Test de style |
| Bordures (quatre côtés) | Test de style |
| Alignement horizontal, vertical, renvoi à la ligne | Test de style |
| Fusions | Test d'aller-retour |
| Largeurs de colonnes, hauteurs de lignes | Arrondi pixel ⇄ caractère/point assumé ; mesuré contre Excel |
| Lignes et colonnes masquées | Test d'aller-retour |
| Volets figés | Test d'aller-retour |
| Cellules vides mises en forme | Conservées : une cellule colorée sans contenu reste colorée |
| Plusieurs feuilles, ordre, noms | Test d'aller-retour |
| Noms définis, propriétés de document | Lus et réécrits |
| Système de dates 1900 / 1904 | Séries vérifiées contre les valeurs publiées |

### Dégradé (signalé dans le rapport)

| Élément | Réduction |
| --- | --- |
| Bordures autres que fin et moyen | Ramenées à un trait fin |
| Remplissages à motif | Ramenés à un aplat |
| Alignements exotiques (justifié, distribué) | Ramenés à l'alignement par défaut |
| Regroupements de lignes/colonnes | Aplatis |
| Erreurs modernes (`#SPILL!`, `#CALC!`) | Écrites comme du texte : aucun code ne les représente dans le format |

### Perdu (détecté et signalé, jamais silencieux)

Graphiques, images, formes, tableaux structurés, tableaux croisés dynamiques,
macros VBA, commentaires, liaisons externes, mise en forme conditionnelle,
validation de données, protection de feuille.

La détection combine deux sources : l'inventaire des parties du zip (graphiques,
`pivotCache`, `vbaProject.bin`, médias) et une lecture ciblée du XML des feuilles
pour ce qu'Excel y stocke en ligne (`<conditionalFormatting>`,
`<dataValidation>`, `<sheetProtection>`).

## Comment c'est mesuré

| Niveau | Outil | Où |
| --- | --- | --- |
| Aller-retour | 11 tests `xlsx-io` sur un classeur de synthèse | CI, 3 OS |
| Polices décorées | 8 tests sur l'archive produite (XML lu, indice de style réutilisé) | CI, 3 OS |
| CSV | 21 tests sur l'analyse, la sérialisation et les dialectes | CI, 3 OS |
| Presse-papiers | 13 tests sur les conversions TSV et HTML | CI, 3 OS |
| Types et invariants | 45 tests `model` (adresses, dates, styles, structure) | CI, 3 OS |
| Isomorphisme | Test qui interdit `node:*` dans `xlsx-io/src` | CI |
| Démarrage réel | `smoke` : construit puis lance Electron et attend `CELLFORGE_SMOKE_OK` | CI, 3 OS |
| **Échange avec Excel** | `tools/excel/*` : Excel écrit un classeur de référence, l'application le modifie, Excel le rouvre et le compare | Poste Windows, avec Excel |

Le harnais d'échange est le début du différentiel décrit en phase 3 : il prouve
aujourd'hui qu'un classeur écrit par l'application s'ouvre dans Excel sans
réparation, que le gras, l'italique, le souligné, le barré, les remplissages, les
alignements, les formats numériques, les fusions, les volets figés, une cellule
vide mise en forme et un texte accentué avec tabulation y survivent, et que le
presse-papiers de l'application se colle dans Excel en conservant les nombres.

Les runners GitHub n'ont pas Excel : le différentiel contre le vrai Excel tourne
donc en local, et la CI assure le reste. Le contrôle croisé indépendant
(LibreOffice headless) est prévu dans la même étape.

## Presse-papiers

Le collage depuis Excel est un chemin à part, qui ne passe pas par un fichier.
Deux représentations sont écrites et lues, comme Excel le fait lui-même :

| Sens | Représentation | Ce qui est conservé |
| --- | --- | --- |
| Copie | `text/plain` (TSV) et `text/html` (`<table>`) | Valeurs ; les nombres sont marqués `x:num` |
| Collage | `text/html` d'abord, `text/plain` ensuite | Nombres, booléens, erreurs, formules (`x:fmla`), texte |

Les nombres sont écrits en clair dans l'attribut `x:num` et affichés selon la
locale du lecteur : c'est ce qui fait qu'un `1250,5` français et un `1250.5`
anglais se collent tous deux comme des nombres, dans Excel comme ici.

## Ce que veut dire « compatible » ici

1. Toute perte est **détectée avant l'enregistrement** et listée à l'utilisateur.
2. L'original n'est jamais écrasé en silence : l'avertissement propose
   « Enregistrer sous ».
3. Toute affirmation de ce document doit être adossée à un test du dépôt, ou
   disparaître du document.
