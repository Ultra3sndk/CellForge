# Harnais de corpus

## À quoi il sert

« Compatible » n'est pas une affirmation mais une mesure, et la seule mesure qui
compte est celle faite sur **tes** fichiers. Ce harnais prend un classeur, le
réenregistre trois fois, et répond à une question :

> Un fichier dont le rapport de compatibilité n'annonçait aucune perte
> a-t-il changé ?

S'il a changé, c'est une perte silencieuse — la seule chose que ce projet refuse.
S'il n'a pas changé, le rapport a dit la vérité sur ce fichier, et la mesure est
celle qu'on peut citer.

Trois tours et non un seul : un tour unique cache une dérive qui s'annule, et le
format offre au writer mille occasions d'osciller — styles internés, plages
fusionnées, chaînes partagées.

## Comment l'alimenter

### La matrice de référence (déjà là)

`matrix.ts` construit **huit classeurs**, un par axe de la matrice N1 : valeurs et
tous les types de cellules, les deux époques de dates, formules (dont matricielles
et dynamiques), la matrice de styles, la structure de feuille, les feuilles et
noms définis, et les éléments conservés tels quels. Chacun doit survivre à trois
tours **sans une seule différence et sans un seul avertissement**.

La seconde moitié de cette règle compte autant que la première : un classeur qui
se met à avertir cache une perte silencieuse derrière une perte annoncée, et un
avertissement qui se déclenche sur un fichier qui n'a rien perdu est un
avertissement qu'on apprend à ignorer. Ces classeurs sont écrits en code plutôt
que livrés en binaires : un désaccord sur ce qu'ils contiennent se règle en
relecture, pas en dézippant.

### Les classeurs tirés au hasard (déjà là)

`fuzz.ts` tire des classeurs d'une **graine** : feuilles, cellules, styles, forme,
noms, éléments conservés. Chaque tirage passe les trois tours, et un échec nomme
la graine — `randomWorkbook(seed)` redonne exactement le même document.

C'est la réponse à la limite de la matrice : celle-ci traite un axe à la fois,
alors que **tous** les défauts trouvés vivaient dans une combinaison d'axes — une
hauteur de ligne avalée par la ligne insérée juste avant, un nom qui perdait son
périmètre, une feuille masquée qui revenait visible.

Ce que quatre-vingts tirages produisent, mesuré et non supposé :

| | |
| --- | --- |
| Cellules et styles | ~1 500 cellules, dont 250 bordures diagonales, 940 remplissages, 971 alignements, 645 formats |
| Forme | 70 feuilles, 132 niveaux de regroupement, 55 fusions, 30 onglets colorés, 14 feuilles masquées |
| Document | 34 noms définis, 53 éléments conservés |
| **Couche hybride** | **209 parties conservées, 258 relations — dont 114 à cible absolue et 49 externes — et 191 références `r:id`** |

La dernière ligne est celle qui compte le plus : c'est la couche la plus risquée
du projet (une partie copiée dans le paquet mais nommée par rien est ignorée de
tout lecteur), et c'est exactement là que vivait le défaut de la cible absolue.
Le tirage la combine désormais avec le renommage d'identifiants, les relations
externes, les déclarations de type et plusieurs références dans une même feuille.

### Le corpus privé (à toi)

Le corpus réel vit dans `fixtures/private/`, **hors dépôt** (voir `.gitignore`) :
ce sont tes documents, ils n'ont rien à faire dans un historique Git.

```bash
mkdir -p fixtures/private
cp ~/Documents/mes-classeurs/*.xlsx fixtures/private/
pnpm test            # ou : pnpm vitest run tools/corpus
```

Le harnais découvre les fichiers récursivement, à n'importe quelle profondeur.
Sans corpus, la suite **se saute** au lieu d'échouer : `pnpm test` doit rester
exécutable sur une machine neuve.

Dis-moi lesquels tu déposes : c'est ce corpus qui définit « compatible » pour ce
projet, et il est l'entrée la plus déterminante du dépôt.

## Ce qu'il mesure, et ce qu'il ne mesure pas

Il compare les **modèles** : ce que l'application a lu, puis relu. Il voit donc
tout ce qui touche aux données — valeurs, types, formules, formats numériques,
styles résolus, fusions, largeurs, hauteurs, masques, regroupements, volets,
filtres, couleur d'onglet, noms définis, propriétés, éléments conservés tels
quels, parties d'archive transportées.

Il ne voit **pas** les réductions qui vivent dans le fichier sans passer par le
modèle : un soulignement double qui revient simple ne produit aucune différence,
parce que le modèle n'a jamais porté la variante. C'est le rôle du rapport de
compatibilité, pas le sien — et c'est exactement pourquoi les deux existent.

## Les deux sens de la mesure

Le harnais pose **deux questions**, parce qu'une seule laisse un angle mort :

1. **Un fichier lu puis réenregistré trois fois change-t-il ?** C'est la mesure
   qui compte pour un document qu'on ouvre. Elle part d'un fichier.
2. **Ce que le modèle construit donne-t-il, une fois écrit puis relu, le même
   modèle ?** Cette seconde question est la seule à voir ce que l'**écriture**
   oublie : dès qu'un fichier est lu, ce qui manquait a déjà disparu. La matrice
   de référence est comparée ainsi, et la liste des asymétries structurelles
   assumées est écrite noir sur blanc dans `test/matrix.test.ts` — pour qu'une
   nouvelle excuse ne puisse pas être ajoutée en silence.

Un harnais qui ne verrait qu'un sens certifierait des fichiers que personne n'a
vérifiés.

## Ce qu'il a déjà trouvé

Huit défauts, avant même d'avoir un corpus réel :

1. **La ligne insérée qui avalait la suivante.** Le patch de regroupement
   écrivait la ligne d'une ligne groupée vide en forme auto-fermante
   (`<row r="4" .../>`). Un lecteur découpe le contenu de `sheetData` sur
   `</row>` : la ligne insérée restait collée à la suite, dont les attributs
   étaient lus comme les siens. La hauteur de cette ligne disparaissait, sans un
   mot dans le rapport.
2. **Le périmètre perdu d'un nom défini.** Un fichier scope un nom de feuille par
   un **indice** de feuille ; le modèle le scope par l'**identifiant** de la
   feuille. La lecture rendait l'indice sous forme de nom, si bien que le
   périmètre ne correspondait plus jamais et que le nom redevenait global au
   classeur, en silence.

3. **Une feuille masquée redevenait visible.** Le fichier le déclarait, le
   lecteur ne lisait pas le drapeau — et l'enregistrement suivant écrivait
   « visible » pour de bon.
4. **La feuille active n'était ni écrite ni lue.** Un classeur rouvert s'ouvrait
   toujours sur le premier onglet.
5. **Les dimensions par défaut** (largeur de colonne, hauteur de ligne) étaient
   ignorées dans les deux sens, alors que l'interface permet de les changer.
6. **Le drapeau de tableau dynamique était perdu à la lecture.** Le fichier écrit
   était correct — `cm="1"` et la partie `xl/metadata.xml` — mais la lecture ne
   résolvait pas la référence, si bien que la formule revenait ordinaire, et
   l'enregistrement suivant la dégradait pour de bon.

7. **Une cible de relation absolue mal résolue.** openpyxl écrit
   `Target="/xl/comments/comment1.xml"` ; le résolveur préfixait le dossier de la
   feuille, si bien que la relation n'était jamais restaurée et que l'élément qui
   la nomme était supprimé. Le commentaire restait dans le paquet, nommé par
   rien : exactement le mode de défaillance que la couche hybride existe pour
   éviter. Trouvé en faisant passer un fichier étranger par **notre**
   enregistrement, ce qu'aucun autre harnais ne faisait.
8. **Une couleur d'onglet réécrite pour rien.** `<sheetPr>` était conservé tel
   quel, puis sa couleur d'onglet était resérialisée à l'identique — un octet de
   différence pour aucune raison. Le patch ne touche plus l'élément quand le
   fichier dit déjà la même chose.

9. **La chaîne de calcul abandonnée sans un mot — trouvé par le premier fichier
   réel.** Des neuf, c'est le seul qu'aucune fixture ne pouvait montrer, parce
   qu'aucune n'est écrite par Excel : `xl/calcChain.xml` est abandonné à dessein
   (cache que toute édition invalide, et qu'Excel reconstruit), mais le lecteur
   gardait la **relation** qui le nomme. Le document changeait donc — une relation
   en moins — alors que le rapport n'annonçait rien, et la règle du harnais a
   refusé ce vert. La partie est désormais annoncée par un `ReportFeature` que
   l'interface sait dire, dans les deux langues.

   Le jugement a été resserré au passage : une partie manquante était excusée par
   une liste plate de warnings — `macros` excusait n'importe quelle partie
   disparue, donc une légende perdue pouvait se cacher derrière un avertissement
   sur les macros. Elle n'est plus excusée que par **le nom de la partie que le
   warning abandonne**.

10. **Une partie recopiée déclarée avec le type d'un autre format.** La fusion
    des types de contenu sautait une déclaration du fichier dès que son extension
    était déjà nommée — or `xlsx-format` écrit `Default Extension="bin"` comme le
    type du **classeur binaire** (`.xlsb`). Les réglages d'impression recopiés se
    retrouvaient donc déclarés comme un classeur `.xlsb` entier. **Onze fichiers
    sur vingt et un** échouaient là-dessus : c'est la correction la plus large du
    corpus. La règle est maintenant par partie — recopiée, la déclaration du
    fichier gagne ; produite par l'écrivain, la sienne gagne.

11. **Deux constructions que la bibliothèque refuse de lire.** Le corpus a donné
    deux fichiers **impossibles à ouvrir** : l'un à cause d'une ligne écrite sous
    forme auto-fermante (`<row r="4"/>`), que le découpage de `<sheetData>` sur
    `</row>` colle à la ligne suivante — d'où « row does not match containing
    row » ; l'autre à cause d'un `<charset>` dans les propriétés d'un run de texte
    enrichi, que le lecteur de la bibliothèque ne connaît pas. Excel tolère les
    deux. Une passe de réparation, appliquée aux octets remis à la bibliothèque et
    jamais au document, les ouvre.

12. **Une couleur d'onglet effacée parce que le modèle se taisait.** Une couleur
    prise dans le thème n'a pas de valeur hexadécimale : le modèle n'en porte
    donc aucune, et l'écrivain lisait ce silence comme « pas de couleur » avant de
    supprimer l'élément du fichier. Les onglets colorés revenaient sans couleur.
    Un modèle qui ne dit rien ne dit pas « rien ».

13. **Un élément imbriqué écrit deux fois.** L'extraction des éléments conservés
    cherche par nom local, sur tout le document : l'`<extLst>` qu'Excel imbrique
    dans un `<conditionalFormatting>` (barres de données) était donc conservé en
    plus de celui de la feuille, et réécrit deux fois — une fois dans son parent,
    une fois au niveau de la feuille.

Les treize sont corrigés, et chacun a son test de régression.

## Fichiers

| Fichier | Rôle |
| --- | --- |
| `compare.ts` | Compare deux modèles et rend la liste des différences. Toutes les comparaisons sont relatives à la tolérance du projet (1e-9 sur les flottants) et comparent les styles **résolus**, jamais leurs indices. |
| `roundtrip.ts` | Fait les trois tours et juge les différences : ce qu'aucun avertissement ne couvre est une perte silencieuse. |
| `matrix.ts` | Les huit classeurs de référence, écrits en code. |
| `test/compare.test.ts` | Casse une chose à la fois dans une copie et exige que la comparaison la nomme. Un harnais qui ne voit rien certifie des fichiers que personne n'a vérifiés. |
| `test/matrix.test.ts` | Les huit classeurs : trois tours, aucune différence, aucun avertissement. |
| `test/corpus.test.ts` | La politique de jugement, et le corpus privé. |
