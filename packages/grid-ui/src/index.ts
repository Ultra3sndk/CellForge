/**
 * `@cellforge/grid-ui` — the spreadsheet surface.
 *
 * Exposes the shell and the grid handle; nothing else in the application needs
 * to know that the grid is currently rendered by Univer.
 */

export { AppShell, type AppShellProps } from './AppShell.js';
export { editsDocument } from './commands.js';
export { CellForgeGrid, type CellForgeGridProps, type GridHandle, type SelectionSummary } from './CellForgeGrid.js';
export { copyFor, localeFromLanguages, type GridCopy, type GridLocale } from './i18n.js';
export {
  differences,
  digestOf,
  digestSheet,
  short,
  type Digest,
  type DigestEntry,
} from './model-digest.js';
export {
  displayTextOf,
  findAll,
  findNext,
  type FindMatch,
  type FindOptions,
  type FindPosition,
  type FindResult,
} from './search.js';
export {
  charactersToPixels,
  pixelsToCharacters,
  pixelsToPoints,
  pointsToPixels,
  roundingFor,
  SIZE_ROUNDING_CHARACTERS,
  SIZE_ROUNDING_POINTS,
  withinRounding,
  type SizeUnit,
} from './sizes.js';
export {
  argbToHex,
  fromUniverWorkbook,
  hexToArgb,
  toUniverWorkbook,
} from './univer-adapter.js';
