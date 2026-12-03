/**
 * Tests for the rule that decides whether the document has been modified.
 *
 * The rule exists because a selection is not an edit, and it is tested from both
 * sides: the commands known to be view-only, and the default for everything else,
 * which has to be "an edit" — losing work is worse than asking to save.
 */

import { describe, expect, it } from 'vitest';

import { editsDocument } from '../src/commands.js';

describe('editsDocument', () => {
  it('does not count selecting cells as an edit', () => {
    expect(editsDocument('sheet.operation.set-selections')).toBe(false);
    expect(editsDocument('sheet.command.select-range')).toBe(false);
    expect(editsDocument('sheet.command.clear-selection-all')).toBe(false);
  });

  it('does not count scrolling or switching sheets as an edit', () => {
    expect(editsDocument('sheet.operation.scroll-to-cell')).toBe(false);
    expect(editsDocument('sheet.operation.scroll-to-range')).toBe(false);
    expect(editsDocument('sheet.operation.set-scroll')).toBe(false);
    expect(editsDocument('sheet.command.scroll-view')).toBe(false);
    expect(editsDocument('sheet.command.scroll-view-reset')).toBe(false);
    expect(editsDocument('sheet.command.set-scroll-relative')).toBe(false);
    expect(editsDocument('sheet.command.scroll-to-cell')).toBe(false);
    expect(editsDocument('sheet.operation.set-worksheet-active')).toBe(false);
    expect(editsDocument('sheet.command.set-worksheet-activate')).toBe(false);
  });

  it('does not count navigation, select-all, copy, or opening the editor as an edit', () => {
    expect(editsDocument('sheet.command.move-selection')).toBe(false);
    expect(editsDocument('sheet.command.move-selection-enter-tab')).toBe(false);
    expect(editsDocument('sheet.command.expand-selection')).toBe(false);
    expect(editsDocument('sheet.command.select-all')).toBe(false);
    expect(editsDocument('sheet.command.copy')).toBe(false);
    expect(editsDocument('sheet.operation.set-cell-edit-visible')).toBe(false);
    expect(editsDocument('sheet.operation.set-activate-cell-edit')).toBe(false);
  });

  it('counts writing a value, a style or a formula as an edit', () => {
    expect(editsDocument('sheet.command.set-range-values')).toBe(true);
    expect(editsDocument('sheet.command.set-style')).toBe(true);
    expect(editsDocument('sheet.command.set-bold')).toBe(true);
  });

  it('counts structure changes as edits', () => {
    expect(editsDocument('sheet.command.insert-row-before')).toBe(true);
    expect(editsDocument('sheet.command.remove-sheet')).toBe(true);
    expect(editsDocument('sheet.command.set-worksheet-hidden')).toBe(true);
    expect(editsDocument('sheet.command.set-col-hidden')).toBe(true);
  });

  it('treats a command it has never heard of as an edit', () => {
    // Fail-safe: a future Univer command is far more likely to change the
    // document than to be invisible, and a needless save prompt is cheaper than
    // a lost one.
    expect(editsDocument('sheet.command.something-invented-later')).toBe(true);
    expect(editsDocument('')).toBe(true);
  });
});
