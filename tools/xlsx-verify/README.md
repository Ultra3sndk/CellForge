# Vérification indépendante

## Pourquoi ces harnais existent

Les tests unitaires de `packages/` prouvent que **l'écrivain et le lecteur de ce
dépôt s'accordent**. C'est nécessaire et insuffisant : les deux moitiés viennent
du même code, et douze des seize pertes silencieuses trouvées dans ce projet
étaient des défauts de **lecture** — un drapeau que le fichier portait
correctement et que nous ne relisions pas. Des fixtures écrites par notre propre
bibliothèque ne pouvaient pas les révéler.

Ces harnais confrontent donc le projet à un code qui n'est pas le sien, dans les
deux sens : ce que nous écrivons est relu ailleurs, et ce qui est écrit ailleurs
est relu par nous.

## Les harnais

| Harnais | Question | Entrée | Sortie |
| --- | --- | --- | --- |
| `verify_workbook.py` | Ce que nous écrivons est-il compris par un autre lecteur ? | Un classeur écrit par l'application | 69 attentes relues par **openpyxl** |
| `verify_matrix.py` | Les huit axes de la matrice N1 tiennent-ils, relus ailleurs ? | Les 8 classeurs de `tools/corpus/matrix.ts` | 150 attentes relues par **openpyxl** |
| `verify_package.py` | Une partie conservée est-elle **présente, déclarée et nommée** ? | Un paquet écrit par l'application | 10 attentes, avec `zipfile` et `ElementTree` seuls |
| `test/foreign-writer.test.ts` | Notre lecteur comprend-il un fichier écrit ailleurs ? | 4 classeurs écrits par **openpyxl** | 24 attentes, dont « il écrit → nous enregistrons » |
| `test/matrix-reader.test.ts` | La matrice relue ailleurs, et le refus d'une matrice dépouillée | Les 8 classeurs écrits par nous | 2 attentes, dont un **cas négatif** |
| `tools/corpus/` | Un fichier change-t-il sans que le rapport l'ait annoncé ? | La matrice, 80 classeurs tirés au hasard, ton corpus privé | Aucune différence non annoncée |

Les trois scripts Python s'exécutent depuis un environnement privé
(`.cache/venv`, ignoré par Git) :

```bash
pnpm setup:verify                                   # crée l'environnement
.cache/venv/bin/python tools/xlsx-verify/verify_matrix.py .cache/verify/matrix
```

Les tests `tools/**/test/*.test.ts` s'exécutent avec `pnpm test` et **se
sautent** quand l'environnement est absent : la suite doit rester exécutable sur
une machine neuve.

## La règle

> Aucun harnais ne vaut sans son **cas négatif**.

Un vérificateur qui ne peut pas échouer certifie des fichiers que personne n'a
vérifiés. Chacun en a donc un :

- `verify_workbook.py` est confronté à un fichier dont les styles ont été réduits ;
- `verify_matrix.py` à une matrice dont la structure a été dépouillée — et il doit
  **nommer** ce qui manque ;
- `test/matrix-reader.test.ts` exige ce rejet ;
- `tools/corpus/test/compare.test.ts` casse un axe à la fois dans une copie et
  exige que la comparaison le nomme ;
- `smoke:roundtrip` demande un fichier dans un chemin impossible et exige l'échec.

## Ce qui n'est pas couvert ici

- **Le vrai Excel.** Il rouvre les fichiers sans réparation, et rien sur cette
  machine ne peut le remplacer : `tools/excel/` le fait sur un poste Windows.
- **Le corpus réel.** Il définit ce que « compatible » veut dire pour ce projet ;
  `tools/corpus/README.md` explique comment le déposer.
