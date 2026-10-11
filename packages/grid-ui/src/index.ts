/**
 * `@cellforge/grid-ui` — the spreadsheet surface.
 *
 * Exposes the shell and the grid handle; nothing else in the application needs
 * to know that the grid is currently rendered by Univer.
 */

export { AppShell, type AppShellProps } from './AppShell.js';
export { CellForgeGrid, type CellForgeGridProps, type GridHandle, type SelectionSummary } from './CellForgeGrid.js';
export { copyFor, localeFromLanguages, type GridCopy, type GridLocale } from './i18n.js';
export {
  argbToHex,
  charactersToPixels,
  fromUniverWorkbook,
  hexToArgb,
  pixelsToCharacters,
  pixelsToPoints,
  pointsToPixels,
  toUniverWorkbook,
} from './univer-adapter.js';
