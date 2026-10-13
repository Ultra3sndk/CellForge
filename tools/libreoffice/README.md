# Harnais différentiel LibreOffice (headless)

Contrôle croisé local : CellForge écrit un `.xlsx`, LibreOffice le **recalcule /
réenregistre** en mode headless, et les valeurs sont comparées (tolérance
flottante `1e-9`, égalité stricte sur le texte et les erreurs).

Ce n’est **pas** Excel COM. Sur macOS, l’automation COM n’existe pas ; le chemin
Excel reste AppleScript / PowerShell (voir `tools/excel/` et
`docs/DISTRIBUTION.md`). LibreOffice fournit ici le lecteur/écrivain étranger
automatisable sur les trois OS.

## Prérequis

Installer LibreOffice, **ou** pointer `CELLFORGE_SOFFICE` vers le binaire
`soffice` :

| OS | Emplacement typique |
| --- | --- |
| macOS | `~/Applications/LibreOffice.app/Contents/MacOS/soffice` ou `/Applications/LibreOffice.app/...` |
| Linux | `/usr/bin/soffice` ou `/usr/bin/libreoffice` |
| Windows | `C:\Program Files\LibreOffice\program\soffice.exe` |

Le localisateur honore `CELLFORGE_SOFFICE`, puis ces chemins, puis `PATH`.
Sans binaire, la suite saute le passage différentiel et documente l’absence.
Avec LibreOffice, `pnpm verify:libreoffice` exerce le harnais unitaire **et** le
corpus (`fixtures/private/` + matrice), en ne journalisant que noms de fichiers
et classes d’écarts (pas le contenu des classeurs privés).

```bash
# macOS (Homebrew cask)
brew install --cask libreoffice

# Debian / Ubuntu
sudo apt install libreoffice-calc
```

## Exécution

```bash
pnpm verify:libreoffice
# ou, avec un binaire hors chemin :
CELLFORGE_SOFFICE=/chemin/vers/soffice pnpm verify:libreoffice
```

La suite principale (`pnpm test`) inclut ce harnais : vert avec skip si
LibreOffice manque, vert avec comparaison réelle sinon. Le passage corpus peut
prendre plusieurs minutes (un `soffice --convert-to` par classeur, parfois deux).

## Deux comparaisons

1. **CF-écrit vs LO** (`writeVsLo`) : valeurs du modèle après enregistrement
   CellForge, contre le même fichier relu après `soffice --convert-to xlsx`.
2. **LO(original) vs LO(CF)** (`loRoundtrip`) : LibreOffice recalcule l’original
   et le round-trip CellForge ; un écart ici signifie que l’écriture a changé
   quelque chose que LO voit (candidat bug CellForge).

Les cellules vides ajoutées ou retirées par LO sont filtrées. Le journal corpus
n’émet que des **noms de fichiers** et des **classes** d’écarts (jamais le
contenu des classeurs privés).

## Différences LibreOffice documentées (pas des bugs CellForge)

| Symptôme | Cause |
| --- | --- |
| Erreurs Excel modernes (`#SPILL!`, `#CALC!`, …) → `#NAME?` / `#VALUE!` | Calc ne les connaît pas ; il réécrit la cellule. |
| Formule sans valeur cache → nombre/texte après LO | LO calcule ; le modèle n’avait pas de `v`. |
| Spill matriciel (`C1:C3`) rempli par LO | LO matérialise le débordement. |
| Libellés de tableau croisé (`(blank)`→`(empty)`, `Grand Total`→`Total Result`, …) | LO rafraîchit le pivot (`fullCalcOnLoad`) avec ses propres chaînes. |
| Types intermittents sur cellules de pivot (`z`↔`n`, fichier `01-…`) | Même XML pivot conservé ; LO ne matérialise pas toujours les mêmes cellules vides/nombres d’un run à l’autre. |
| Compte de feuilles / types pivot divergents sur certains classeurs | Recalcul / cache pivot LO, parties pivot pourtant conservées à l’octet. |

## Ce que le harnais ne fait pas

- Pas de CI distante (décision du 13 octobre 2026).
- Pas de remplacement d’Excel : openpyxl + corpus + Excel (quand disponible)
  restent les autres axes.
- Pas de comparaison de styles / structure (déjà couverts ailleurs).
