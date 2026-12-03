/**
 * Comment (note) helpers that do not depend on OOXML.
 *
 * Creating, finding, editing and removing the notes of a sheet. One note per
 * cell, as in Excel: setting a note on a cell that has one replaces it.
 */

import { parseCellKey, toCellKey } from './address.js';
import type { CommentModel, SheetModel } from './types.js';

let commentIdCounter = 0;

/** Default size of a note box in points, as Excel draws a new one. */
export const DEFAULT_COMMENT_SIZE = { width: 108, height: 59.25 };

/**
 * Allocates a comment identifier unique for this process.
 *
 * @returns A fresh id.
 */
export function nextCommentId(): string {
  commentIdCounter += 1;
  return `comment-${commentIdCounter.toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
}

/**
 * Copies a comment so later edits cannot reach the original.
 *
 * @param comment Comment to copy.
 * @returns An independent copy.
 */
export function cloneComment(comment: CommentModel): CommentModel {
  return { ...comment };
}

/**
 * Normalizes the text of a note: line breaks become `\n`, as XML parsers do.
 *
 * @param text Raw text.
 * @returns Text that survives a write and a read unchanged.
 */
function normalizeText(text: string): string {
  return text.replace(/\r\n?/g, '\n');
}

/**
 * Normalizes a cell reference to the canonical key.
 *
 * @param ref Cell reference, with or without `$`.
 * @returns The key, such as `B2`.
 * @throws Error when it is not a cell address.
 */
function canonicalRef(ref: string): string {
  const parsed = parseCellKey(ref);
  if (parsed === undefined) throw new Error(`Invalid cell address: ${ref}`);
  return toCellKey(parsed);
}

function assertCommentSize(width: number | undefined, height: number | undefined): void {
  for (const [name, value] of [
    ['width', width],
    ['height', height],
  ] as const) {
    if (value !== undefined && (!Number.isFinite(value) || value <= 0)) {
      throw new Error(`A comment ${name} must be a positive number of points`);
    }
  }
}

/**
 * Builds a note ready to add to a sheet.
 *
 * @param options Cell, text, and optional author, visibility and box size.
 * @returns The new comment model.
 * @throws Error when the cell address or box size is invalid.
 */
export function createComment(options: {
  ref: string;
  text: string;
  author?: string;
  visible?: boolean;
  width?: number;
  height?: number;
}): CommentModel {
  assertCommentSize(options.width, options.height);
  return {
    id: nextCommentId(),
    ref: canonicalRef(options.ref),
    ...(options.author === undefined || options.author === '' ? {} : { author: options.author }),
    text: normalizeText(options.text),
    ...(options.visible === true ? { visible: true } : {}),
    ...(options.width === undefined ? {} : { width: options.width }),
    ...(options.height === undefined ? {} : { height: options.height }),
  };
}

/**
 * Finds the note on a cell.
 *
 * @param sheet Worksheet to search.
 * @param ref Cell address.
 * @returns The comment, or `undefined`.
 */
export function getComment(sheet: SheetModel, ref: string): CommentModel | undefined {
  const key = canonicalRef(ref);
  return sheet.comments?.find((comment) => comment.ref === key);
}

/**
 * Lists the notes of a sheet in reading order (rows, then columns).
 *
 * @param sheet Worksheet to read.
 * @returns A sorted copy of the list.
 */
export function listComments(sheet: SheetModel): CommentModel[] {
  return [...(sheet.comments ?? [])].sort((left, right) => {
    const a = parseCellKey(left.ref)!;
    const b = parseCellKey(right.ref)!;
    return a.row - b.row || a.col - b.col;
  });
}

/**
 * Adds a note to a worksheet.
 *
 * @param sheet Worksheet to edit.
 * @param comment Note to append.
 * @throws Error when the cell already has a note; use {@link setComment} to replace it.
 */
export function addComment(sheet: SheetModel, comment: CommentModel): void {
  assertCommentSize(comment.width, comment.height);
  const key = canonicalRef(comment.ref);
  if (sheet.comments?.some((entry) => entry.ref === key)) {
    throw new Error(`Cell ${key} already has a comment`);
  }
  comment.ref = key;
  if (sheet.comments === undefined) sheet.comments = [];
  sheet.comments.push(comment);
}

/**
 * Sets the note of a cell, creating it or replacing the text of the existing one.
 *
 * @param sheet Worksheet to edit.
 * @param ref Cell address.
 * @param text New text.
 * @param options Author, visibility and size to set; omitted ones keep their value.
 * @returns The note now on the cell.
 */
export function setComment(
  sheet: SheetModel,
  ref: string,
  text: string,
  options: { author?: string; visible?: boolean; width?: number; height?: number } = {},
): CommentModel {
  const existing = getComment(sheet, ref);
  if (existing === undefined) {
    const created = createComment({ ref, text, ...options });
    addComment(sheet, created);
    return created;
  }
  assertCommentSize(options.width, options.height);
  existing.text = normalizeText(text);
  if (options.author !== undefined) {
    if (options.author === '') delete existing.author;
    else existing.author = options.author;
  }
  if (options.visible !== undefined) {
    if (options.visible) existing.visible = true;
    else delete existing.visible;
  }
  if (options.width !== undefined) existing.width = options.width;
  if (options.height !== undefined) existing.height = options.height;
  return existing;
}

/**
 * Replaces a note by id.
 *
 * @param sheet Worksheet to edit.
 * @param comment Note that replaces the one with the same id.
 * @returns `true` when a note was replaced.
 * @throws Error when the new cell already holds another note or the box size is invalid.
 */
export function updateComment(sheet: SheetModel, comment: CommentModel): boolean {
  if (sheet.comments === undefined) return false;
  const index = sheet.comments.findIndex((entry) => entry.id === comment.id);
  if (index < 0) return false;
  assertCommentSize(comment.width, comment.height);
  const key = canonicalRef(comment.ref);
  if (sheet.comments.some((entry) => entry.id !== comment.id && entry.ref === key)) {
    throw new Error(`Cell ${key} already has a comment`);
  }
  const next: CommentModel = { ...comment, ref: key, text: normalizeText(comment.text) };
  if (next.author === '') delete next.author;
  if (next.visible !== true) delete next.visible;
  sheet.comments[index] = next;
  return true;
}

/**
 * Moves a note to another cell.
 *
 * @param sheet Worksheet to edit.
 * @param commentId Identity of the note.
 * @param ref Target cell.
 * @returns `true` when the note moved.
 * @throws Error when the target already holds a note.
 */
export function moveComment(sheet: SheetModel, commentId: string, ref: string): boolean {
  const comment = sheet.comments?.find((entry) => entry.id === commentId);
  if (comment === undefined) return false;
  return updateComment(sheet, { ...comment, ref });
}

/**
 * Removes a note by id.
 *
 * @param sheet Worksheet to edit.
 * @param commentId Identity of the note.
 * @returns `true` when a note was removed.
 */
export function removeComment(sheet: SheetModel, commentId: string): boolean {
  if (sheet.comments === undefined) return false;
  const next = sheet.comments.filter((entry) => entry.id !== commentId);
  if (next.length === sheet.comments.length) return false;
  sheet.comments = next.length === 0 ? undefined : next;
  return true;
}

/**
 * Removes the note on a cell.
 *
 * @param sheet Worksheet to edit.
 * @param ref Cell address.
 * @returns `true` when a note was removed.
 */
export function removeCommentAt(sheet: SheetModel, ref: string): boolean {
  const comment = getComment(sheet, ref);
  return comment === undefined ? false : removeComment(sheet, comment.id);
}
