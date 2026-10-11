# CellForge

Tableur desktop pour **Windows 11, macOS et Linux**, avec import/export `.xlsx`
fidèle et un **rapport de compatibilité** qui dit la vérité sur ce qui est perdu.

> État : **phase 1 terminée**. L'application démarre, ouvre, édite et réenregistre
> des `.xlsx` avec sa barre d'outils de mise en forme, sa poignée de recopie et
> son presse-papiers compatible Excel ; elle importe et exporte aussi des CSV. Les
> phases suivantes (styles avancés, fidélité hybride, packaging) sont décrites
> dans `docs/ROADMAP.md`.

## Pourquoi ce projet n'est pas « Excel à 100 % »

Personne ne l'est, pas même LibreOffice après vingt-cinq ans. « Compatible » n'est
pas une affirmation mais une **mesure** : ce dépôt produit cette mesure
(`@cellforge/xlsx-io` renvoie un `CompatibilityReport` à chaque lecture et à
chaque écriture) au lieu de la promettre. Le périmètre visé est le **niveau N1** :
fichiers `.xlsx` du quotidien — valeurs, formules usuelles, formats numériques,
mise en forme, fusions, volets figés, noms définis — sans macros, tableaux croisés
ni graphiques ; ces derniers sont **détectés et signalés** plutôt que perdus en
silence.

## Démarrer

```bash
pnpm install
pnpm dev              # lance l'application avec rechargement du renderer
pnpm test             # 121 tests : modèle, dates, styles, aller-retour xlsx, CSV, presse-papiers
pnpm typecheck        # tous les paquets, TypeScript strict
pnpm --filter @cellforge/desktop smoke   # prouve que l'application démarre
pnpm package:win      # installeur NSIS + portable (idem mac / linux)
```

Le contrôle d'échange avec le vrai Excel demande Excel installé sur un poste
Windows :

```powershell
powershell -File tools/excel/make-fixture.ps1 -Path .cache/e2e/source.xlsx
pnpm vitest run tools/excel/test/exchange.test.ts     # lit, modifie, écrit
powershell -File tools/excel/verify-roundtrip.ps1 -Path .cache/e2e/roundtrip.xlsx
```

Si le téléchargement du binaire Electron est bloqué par une politique locale,
place le cache dans le dépôt : `electron_config_cache=.cache/electron`.

## Structure

| Paquet | Rôle |
| --- | --- |
| `@cellforge/model` | Modèle documentaire : adresses A1, cellules creuses, feuilles, styles, dates 1900/1904. Aucune dépendance, ni DOM ni Node. |
| `@cellforge/xlsx-io` | Lecture, écriture et rapport de compatibilité. Isomorphe : tourne dans un worker du renderer comme sous Node. |
| `@cellforge/grid-ui` | La surface tableur : grille Univer, barre de formule, barre d'état, thème clair/sombre, i18n fr/en. |
| `@cellforge/engine` | Contrat du moteur de calcul (`IEnginePort`) et protocole du worker. |
| `@cellforge/desktop` | Processus principal Electron, pont preload, renderer, scripts de build et de packaging. |

## Décisions techniques (et pourquoi)

| Sujet | Choix | Raison |
| --- | --- | --- |
| Coque | **Electron 44** | Un seul moteur de rendu sur les trois OS : l'identité visuelle devient une propriété testable au lieu d'une matrice par plateforme. Tauri embarque WebView2, WKWebView **et** WebKitGTK, dont les divergences (polices, canvas, performances) se paient en permanence. |
| Grille | **Univer 1.0 OSS** (Apache-2.0) | Rendu canvas conçu pour de grandes surfaces, barre de formule et onglets déjà présents, mode headless pour les tests. Sa limite est assumée : l'import/export `.xlsx` est dans l'offre Pro, donc **nous l'écrivons nous-mêmes**. |
| `.xlsx` | **`xlsx-format` 2.4.5** (Apache-2.0, zéro dépendance) | Écrit les styles (polices, remplissages, bordures, alignements), les formats numériques et les volets figés — ce que SheetJS CE réserve à sa version Pro. |
| Écartés | SheetJS CE (registre npm figé, styles payants), ExcelJS (non maintenu depuis 2023), HyperFormula (GPLv3 ou licence commerciale), Glide Data Grid (dernière version en février 2024, React ≤ 18) | Voir `docs/LICENSING.md`. |

## Documentation

- [`docs/ARCHITECTURE.md`](docs/ARCHITECTURE.md) — couches, flux de données, règles de propriété, pièges Electron rencontrés.
- [`docs/COMPATIBILITY.md`](docs/COMPATIBILITY.md) — ce qui est préservé, dégradé, perdu, et comment c'est mesuré.
- [`docs/LICENSING.md`](docs/LICENSING.md) — licences de toutes les dépendances.
- [`docs/ROADMAP.md`](docs/ROADMAP.md) — phases, critères de sortie, budget.

## Ce qu'il reste à faire (extrait)

1. **Styles fins** : bordures autres que fin et moyen, remplissages à motif et
   alignements exotiques sont encore ramenés à ce que `xlsx-format` accepte. La
   couche OOXML maison (`packages/xlsx-io/src/ooxml.ts`) traite déjà l'italique,
   le souligné et le barré ; c'est elle qui s'étendra à ces cas en phase 2.
2. **Fidélité hybride** : réécrire le zip en préservant à l'octet près les parties
   inconnues (graphiques, images, caches de tableaux croisés) au lieu de les
   abandonner.
3. **Harnais différentiel Excel** : `tools/excel/` compare déjà un aller-retour
   réel ; il reste à automatiser `CalculateFullRebuild()` et la comparaison
   cellule à cellule sur un corpus.
4. **Packaging signé** : les installeurs se construisent sans signature. Windows
   demande un certificat Authenticode, macOS un compte Apple Developer (99 $/an)
   pour la notarisation. Sans eux, Gatekeeper et SmartScreen avertissent.
