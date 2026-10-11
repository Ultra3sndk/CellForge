# Feuille de route

Périmètre visé : **N1** — fichiers `.xlsx` du quotidien, mono-utilisateur, trois OS.
Les niveaux supérieurs (N2 : tableaux dynamiques et pivots éditables ; N3 :
macros et rendu identique) sont hors de cette trajectoire.

## Phase 0 — Socle ✅

Livré : espace de travail pnpm, modèle documentaire testé, aller-retour `.xlsx`,
grille Univer câblée, coque Electron sandboxée, menus, ouverture/enregistrement,
test de démarrage.

Preuves : 73 tests verts, `typecheck` vert sur les 5 paquets, `smoke` qui imprime
`CELLFORGE_SMOKE_OK`, bundle renderer de 1,9 Mo compressés.

## Phase 1 — Premier truc utilisable ✅

Livré : barre d'outils de mise en forme (gras, italique, souligné, barré,
alignements, formats numériques, fusion, bordures, couleurs), poignée de recopie,
presse-papiers interne et compatible Excel (TSV + HTML), annuler/rétablir, import
et export CSV, et écriture du `<calcPr fullCalcOnLoad="1"/>` qui empêche un
résultat de formule périmé d'être affiché.

Preuves : 121 tests verts ; `typecheck` vert sur les 5 paquets ; `smoke` qui
imprime `CELLFORGE_SMOKE_OK` ; et un échange réel avec Excel
(`tools/excel/`) où un classeur écrit par Excel, modifié par l'application, est
rouvert par Excel sans réparation et sans perte de valeurs, de styles, de
fusions, de volets figés ni de cellules vides mises en forme.

Deux points à savoir : le presse-papiers est câblé par l'application et non par
la grille, dont le chemin de collage n'est pas atteignable depuis l'offre
open-source ; et la couche `ooxml.ts` réécrit une partie du zip après coup, ce qui
coûte une décompression par enregistrement.

## Phase 2 — Styles et structure (2 à 3 semaines)

La couche OOXML maison, qui lève les limites de `xlsx-format` :

- `styles.xml` complet : bordures autres que fin et moyen, remplissages à motif,
  alignements exotiques. L'italique, le souligné et le barré sont déjà écrits et
  lus par `ooxml.ts` (phase 1) ; le reste le rejoint.
- Mise en forme conditionnelle, validation de données et protection : lues,
  conservées, réécrites à l'identique (non éditables dans l'interface).
- Regroupements de lignes et de colonnes.

Sortie : un classeur de référence contenant ces fonctions survit à trois
aller-retours consécutifs sans dérive.

## Phase 3 — Compatibilité mesurée (1 semaine)

- Harnais différentiel Excel : automatisation COM, `CalculateFullRebuild()`,
  comparaison cellule à cellule (tolérance 1e-9 sur les flottants, égalité stricte
  sur le texte et les erreurs). `tools/excel/` en fournit la base : génération
  d'un classeur de référence par Excel, modification par l'application, relecture
  par Excel.
- Contrôle croisé LibreOffice headless en CI.
- Corpus : 60 classeurs, dont **10 à 20 fichiers réels** fournis par l'utilisateur
  et conservés hors dépôt (`fixtures/private/`).
- Sortie : zéro divergence sur la matrice N1, et un rapport de compatibilité
  affiché pour chaque fichier ouvert.

## Phase 4 — Fidélité hybride (2 à 3 semaines)

Réécriture du zip qui **recopie à l'octet près** les parties inconnues
(`charts/`, `media/`, `pivotCache/`, `drawings/`) au lieu de les abandonner ; seules
les parties maîtrisées (`workbook.xml`, `sheetN.xml`, `styles.xml`,
`sharedStrings.xml`, `docProps`) sont régénérées.

C'est la phase la plus risquée du projet : chaque partie préservée doit être
validée par une ouverture dans le vrai Excel. Repli assumé : mode propre plus
avertissement.

## Phase 5 — Desktop et distribution (1 semaine)

- Autosave et journal de récupération après plantage.
- Raccourcis clavier documentés (`docs/SHORTCUTS.md`), fichiers récents.
- Installeurs : NSIS + portable (Windows), dmg (macOS), AppImage + deb (Linux),
  produits par une matrice CI sur les trois systèmes.
- Signature : Windows Authenticode et notarisation macOS demandent un certificat
  et un compte Apple Developer. Sans eux, les installeurs se construisent et
  fonctionnent, mais SmartScreen et Gatekeeper avertissent.

## Décisions en attente de l'utilisateur

1. **Le nom** : le projet s'appelle `cellforge` ; le renommer ne coûte qu'une
   commande tant que rien n'est publié.
2. **Le corpus réel** : 10 à 20 `.xlsx` représentatifs. C'est l'entrée la plus
   déterminante — c'est ce corpus qui définit « compatible » pour ce projet.
3. **La signature** : compte Apple Developer (99 $/an) et certificat Windows, oui
   ou non.
4. **La CI** : `gh` n'est pas authentifié sur ce poste. Sans dépôt GitHub, seuls
   les installeurs Windows peuvent être produits localement ; macOS et Linux
   exigent une machine ou un runner.
