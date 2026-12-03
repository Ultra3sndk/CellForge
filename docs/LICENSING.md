# Licences

Toutes les dépendances du projet sont sous licence permissive : **aucune
contrainte copyleft** ne pèse sur la distribution de l'application, y compris si
elle reste propriétaire.

| Composant | Version | Licence | Usage |
| --- | --- | --- | --- |
| Electron | 45.6.0 | MIT | Coque desktop |
| React / React DOM | 19.3.1 | MIT | Interface |
| Univer (`@univerjs/*`) | 1.6.2 | Apache-2.0 | Grille, moteur de formules, barre de formule, onglets |
| `xlsx-format` | 2.4.6 | Apache-2.0 | Lecture et écriture `.xlsx` |
| `fflate` | 0.8.2 | MIT | Inventaire des parties du zip |
| Vite | 8.4.1 | MIT | Bundle du renderer |
| esbuild | 0.28.2 | MIT | Bundle du preload |
| TypeScript | 7.0.2 | Apache-2.0 | Compilation |
| Vitest | 5.1.2 | MIT | Tests |
| `jsdom` / `@testing-library/react` | 31.0.1 / 16.3.3 | MIT | Tests DOM React (développement uniquement) |
| electron-builder | 26.18.0 | MIT | Installeurs |

### Outils de vérification, hors application

Ces deux-là ne sont **pas** des dépendances de l'application : ils servent au
harnais qui relit les fichiers avec une implémentation indépendante, dans un
environnement Python privé (`.cache/venv`, ignoré par Git). Aucun n'est
distribué, et ils n'imposent donc rien au produit.

| Composant | Version | Licence | Usage |
| --- | --- | --- | --- |
| openpyxl | 3.1.5 | MIT | Relire — et écrire — les classeurs sans partager une ligne de code avec le projet |
| PyYAML | 6.x | MIT | Vérifier que le fichier de workflow de CI est un YAML valide (usage ponctuel) |

## Dépendances écartées, et pourquoi

| Candidat | Licence | Motif du rejet |
| --- | --- | --- |
| SheetJS CE (`xlsx`) | Apache-2.0 | Registre npm figé à 0.18.5 ; **l'écriture des styles est une fonction Pro**, incompatible avec l'exigence d'aller-retour fidèle |
| ExcelJS | MIT | Dernière publication en octobre 2023, 21 Mo, 9 dépendances transitives |
| HyperFormula | **GPLv3** ou commercial | La licence libre contamine l'application ; la licence commerciale est payante |
| Glide Data Grid | MIT | Dernière publication en février 2024, pair `react` limité à ≤ 18, aucune affordance tableur |
| Univer Pro | Commercial | Non nécessaire : le cœur OSS suffit, l'écriture `.xlsx` est la nôtre |
| IronCalc | MIT / Apache-2.0 | Conservé comme piste pour un futur moteur de recalcul headless, pas en dépendance initiale (projet en cours de développement) |

## Conséquences pratiques

- Les paquets `@univerjs/*` sont épinglés à la ligne de version `1.6.2` : c'est
  une **ligne de publication coordonnée**, où tous les paquets doivent avancer
  ensemble.
- Aucune dépendance n'exige de publier le code source de cette application.
- Les licences Apache-2.0 et MIT des dépendances embarquées (Univer, `xlsx-format`, `fflate`, React, Electron) sont agrégées automatiquement dans `dist/THIRD-PARTY-NOTICES.txt` à chaque build (`apps/desktop/scripts/generate-notices.mjs`) et vérifiées dans `app.asar` par `apps/desktop/scripts/package.mjs`.
