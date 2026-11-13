# Notes pour les agents IA — CellForge

> Ajouté le 13 nov 2026. À lire avec [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) (règles de propriété, dates, erreurs, pièges Electron), [docs/COMPATIBILITY.md](docs/COMPATIBILITY.md), [docs/EXPLOITATION.md](docs/EXPLOITATION.md).

## Stack

TypeScript strict, monorepo pnpm : `apps/desktop` (Electron 44, React, Vite, esbuild, electron-builder) ; `packages/{model,xlsx-io,grid-ui,engine}` ; grille Univer 1.0 OSS ; `xlsx-format` 2.4.5 ; tests vitest ; CI GitHub `.github/workflows/ci.yml`.

## Commandes

```bash
pnpm lint && pnpm typecheck && pnpm test
pnpm --filter @cellforge/desktop smoke
pnpm verify:xlsx            # après pnpm setup:verify
```

## Règles d'architecture (ne pas casser)

- `WorkbookModel` est la source de vérité ; la grille ne doit jamais effacer un champ qu'elle n'affiche pas.
- Pas de `Date` JavaScript dans le modèle : numéros de série + drapeau 1900/1904.
- Erreurs Excel traduites uniquement dans `errors.ts`.
- `@cellforge/model` : ni DOM ni Node ; `@cellforge/xlsx-io` : pas d'accès disque ni `node:*`.
- Renderer sandboxé : pas de Node ; preload CJS en un seul fichier.
- Toute perte doit apparaître dans le rapport de compatibilité (pas de faux « préservé »).
- Licences : pas de dépendance GPL/commerciale (voir `docs/LICENSING.md`).

## Conventions

UI et docs en français ; i18n fr/en dans `grid-ui`. Chaque nouveau manque de `xlsx-format` comblé dans un module isolé et testé.

## Ne pas toucher

- `fixtures/private/` (classeurs personnels).
- Pas de push vers GitHub sans demande (dépôt local `/Volumes/X/repos/cellforge.git`).
- Ne pas fermer Excel globalement dans les tests (fermer seulement les documents du test).
