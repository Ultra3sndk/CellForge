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
| macOS | `/Applications/LibreOffice.app/Contents/MacOS/soffice` |
| Linux | `/usr/bin/soffice` ou `/usr/bin/libreoffice` |
| Windows | `C:\Program Files\LibreOffice\program\soffice.exe` |

Sur ce poste (macOS, octobre 2026) LibreOffice **n’était pas installé** : la
suite saute le contrôle différentiel et garde un test qui documente l’absence.
Dès que `soffice` est disponible, le même fichier de test l’exerce sans autre
changement.

```bash
# macOS (Homebrew cask)
brew install --cask libreoffice

# Debian / Ubuntu
sudo apt install libreoffice-calc
```

## Exécution

```bash
pnpm vitest run tools/libreoffice/test/harness.test.ts
# ou, avec un binaire hors chemin :
CELLFORGE_SOFFICE=/chemin/vers/soffice pnpm vitest run tools/libreoffice/test/harness.test.ts
```

La suite principale (`pnpm test`) inclut ce harnais : vert avec skip si
LibreOffice manque, vert avec comparaison réelle sinon.

## Ce que le harnais ne fait pas

- Pas de CI distante (décision du 13 octobre 2026).
- Pas de remplacement d’Excel : openpyxl + corpus + Excel (quand disponible)
  restent les autres axes.
- Pas de comparaison de styles / structure (déjà couverts ailleurs).
