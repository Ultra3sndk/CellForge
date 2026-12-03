/**
 * Comment helpers: create, find, replace, move, remove.
 */

import { describe, expect, it } from 'vitest';

import {
  addComment,
  cloneWorkbook,
  createComment,
  createEmptyWorkbook,
  getComment,
  listComments,
  moveComment,
  removeComment,
  removeCommentAt,
  setComment,
  updateComment,
} from '../src/index.js';

function sheetOf() {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
  return { workbook, sheet: workbook.sheets[0]! };
}

describe('createComment', () => {
  it('canonicalizes the cell, drops empty options and normalizes line breaks', () => {
    const comment = createComment({ ref: '$b$2', text: 'a\r\nb\rc', author: '' });
    expect(comment).toMatchObject({ ref: 'B2', text: 'a\nb\nc' });
    expect(comment.author).toBeUndefined();
    expect(comment.visible).toBeUndefined();
  });

  it('rejects an address that is not a cell and a size that is not positive', () => {
    expect(() => createComment({ ref: 'zz', text: 'x' })).toThrow(/Invalid cell address/);
    expect(() => createComment({ ref: 'A1', text: 'x', width: 0 })).toThrow(/positive/);
  });
});

describe('comment CRUD', () => {
  it('adds one note per cell, canonicalizes ref, validates size, and finds it by any spelling of the address', () => {
    const { sheet } = sheetOf();
    const raw = { id: 'c1', ref: '$b$2', text: 'un' };
    addComment(sheet, raw);
    expect(raw.ref).toBe('B2');
    expect(() => addComment(sheet, createComment({ ref: 'b2', text: 'deux' }))).toThrow(/already has a comment/);
    expect(() => addComment(sheet, { id: 'c2', ref: 'C3', text: 'bad', width: -10 })).toThrow(/positive/);
    expect(() => addComment(sheet, { id: 'c2', ref: 'C3', text: 'bad', height: Number.NaN })).toThrow(/positive/);
    expect(getComment(sheet, '$B$2')?.text).toBe('un');
    expect(getComment(sheet, 'C3')).toBeUndefined();
  });

  it('setComment creates, validates sizes, then edits in place', () => {
    const { sheet } = sheetOf();
    const created = setComment(sheet, 'A1', 'premier', { author: 'Moi' });
    expect(() => setComment(sheet, 'A1', 'should-not-apply', { width: 0 })).toThrow(/positive/);
    expect(created.text).toBe('premier');
    const edited = setComment(sheet, 'A1', 'second', { visible: true, width: 200 });
    expect(edited).toBe(created);
    expect(sheet.comments).toHaveLength(1);
    expect(edited).toMatchObject({ text: 'second', author: 'Moi', visible: true, width: 200 });
    setComment(sheet, 'A1', 'second', { author: '', visible: false });
    expect(edited.author).toBeUndefined();
    expect(edited.visible).toBeUndefined();
  });

  it('lists in reading order', () => {
    const { sheet } = sheetOf();
    setComment(sheet, 'C1', 'c');
    setComment(sheet, 'A2', 'b');
    setComment(sheet, 'A1', 'a');
    expect(listComments(sheet).map((comment) => comment.ref)).toEqual(['A1', 'C1', 'A2']);
  });

  it('updates and moves, refusing to land on another note', () => {
    const { sheet } = sheetOf();
    const first = setComment(sheet, 'A1', 'a');
    setComment(sheet, 'B1', 'b');
    expect(moveComment(sheet, first.id, 'D4')).toBe(true);
    expect(sheet.comments?.[0]?.ref).toBe('D4');
    expect(() => moveComment(sheet, first.id, 'B1')).toThrow(/already has a comment/);
    expect(updateComment(sheet, { ...sheet.comments![0]!, text: 'x\r\ny', author: '', visible: false })).toBe(true);
    expect(sheet.comments?.[0]?.text).toBe('x\ny');
    expect(sheet.comments?.[0]?.author).toBeUndefined();
    expect(sheet.comments?.[0]?.visible).toBeUndefined();
    expect(() => updateComment(sheet, { ...sheet.comments![0]!, height: -5 })).toThrow(/positive/);
    expect(moveComment(sheet, 'absent', 'A1')).toBe(false);
    expect(updateComment(sheet, { id: 'absent', ref: 'A1', text: '' })).toBe(false);
  });

  it('removes by id and by cell, clearing the field when empty', () => {
    const { sheet } = sheetOf();
    const first = setComment(sheet, 'A1', 'a');
    setComment(sheet, 'B1', 'b');
    expect(removeComment(sheet, first.id)).toBe(true);
    expect(removeComment(sheet, first.id)).toBe(false);
    expect(removeCommentAt(sheet, 'B1')).toBe(true);
    expect(removeCommentAt(sheet, 'B1')).toBe(false);
    expect(sheet.comments).toBeUndefined();
  });

  it('is copied by cloneWorkbook', () => {
    const { workbook, sheet } = sheetOf();
    setComment(sheet, 'A1', 'a');
    const copy = cloneWorkbook(workbook);
    copy.sheets[0]!.comments![0]!.text = 'changé';
    expect(sheet.comments?.[0]?.text).toBe('a');
  });
});
