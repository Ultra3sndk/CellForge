/**
 * Which commands change the document.
 *
 * Univer reports every command it executes, and most of them do change the
 * document: a value, a style, a row height, an inserted sheet. A few of them only
 * move the point of view — the selection, the scroll position, the sheet on
 * screen — and treating those as edits has visible consequences: a document
 * becomes "modified" the moment it is clicked or searched, the title shows a dot
 * nobody earned, the autosave timer starts writing recovery copies of work
 * nobody did, and closing asks whether to save a file nobody touched.
 *
 * The list below is the reviewed one, by command identifier. Anything not on it
 * counts as an edit, deliberately: a command this application does not know is
 * far more likely to change the document than to be harmless, and asking to save
 * a document that did not change is a smaller failure than losing one that did.
 */

/**
 * Commands that only move the point of view.
 *
 * Kept as identifiers rather than as imported operations because Univer's
 * operations live in packages the grid does not otherwise depend on; the trade is
 * that a renamed identifier in a future Univer would silently stop being ignored,
 * which is why {@link editsDocument} is tested and why the search smoke test
 * fails when a selection marks the document as modified.
 */
const VIEW_ONLY_COMMANDS: readonly string[] = [
  // Selecting cells, dragging a selection, and taking a whole row or column.
  'sheet.operation.set-selections',
  'sheet.command.select-range',
  'sheet.command.clear-selection-all',
  'sheet.command.move-selection',
  'sheet.command.move-selection-enter-tab',
  'sheet.command.expand-selection',
  'sheet.command.select-all',
  // Bringing a cell into view, which the user does by scrolling.
  'sheet.operation.scroll-to-cell',
  'sheet.operation.scroll-to-range',
  'sheet.operation.set-scroll',
  'sheet.command.scroll-view',
  'sheet.command.scroll-view-reset',
  'sheet.command.set-scroll-relative',
  'sheet.command.scroll-to-cell',
  // Reading from the grid or opening/closing the cell editor without committing.
  'sheet.command.copy',
  'sheet.operation.set-cell-edit-visible',
  'sheet.operation.set-activate-cell-edit',
  // Showing another sheet. Excel does not consider this a modification either.
  'sheet.operation.set-worksheet-active',
  'sheet.command.set-worksheet-activate',
];

/**
 * Reports whether a command changes the document.
 *
 * @param commandId Identifier of the command Univer executed.
 * @returns `true` when the document must be treated as modified.
 */
export function editsDocument(commandId: string): boolean {
  return !VIEW_ONLY_COMMANDS.includes(commandId);
}
