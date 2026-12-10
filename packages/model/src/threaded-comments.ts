/**
 * Modern threaded comments (`SheetModel.threadedComments`) CRUD helpers.
 *
 * Pure domain module (zero DOM / Node imports) shared by the grid UI,
 * `xl/threadedComments/` OOXML reader/writer, and tests.
 */

import { parseCellKey, toCellKey, type CellKey } from './address.js';
import type { SheetModel, ThreadedCommentModel, ThreadedCommentReplyModel } from './types.js';

let threadedCounter = 0;

/** Allocates a GUID-shaped identifier compatible with OOXML `threadedComment/@id`. */
export function nextThreadedCommentId(): string {
  threadedCounter += 1;
  const hex = (n: number, len: number): string => (n >>> 0).toString(16).toUpperCase().padStart(len, '0').slice(-len);
  const randA = Math.floor(Math.random() * 0xffffffff);
  const randB = Math.floor(Math.random() * 0xffff);
  return `{${hex(threadedCounter, 8)}-${hex(randB, 4)}-4${hex(randA, 3)}-8${hex(randA >>> 12, 3)}-${hex(randA ^ threadedCounter, 8)}${hex(randB, 4)}}`;
}

/** Deep-clones a threaded comment conversation. */
export function cloneThreadedComment(comment: ThreadedCommentModel): ThreadedCommentModel {
  return {
    ...comment,
    replies: comment.replies.map((reply) => ({ ...reply })),
  };
}

/** Creates a normalized threaded comment root entry. */
export function createThreadedComment(input: {
  cell: CellKey;
  author: string;
  text: string;
  timestamp?: string;
  resolved?: boolean;
  id?: string;
}): ThreadedCommentModel {
  const parsed = parseCellKey(input.cell);
  if (parsed === undefined) throw new Error(`Invalid cell reference for threaded comment: ${input.cell}`);
  const author = input.author.trim();
  if (author === '') throw new Error('Threaded comment author cannot be empty');
  const text = input.text.trim();
  if (text === '') throw new Error('Threaded comment text cannot be empty');
  return {
    id: input.id ?? nextThreadedCommentId(),
    cell: toCellKey(parsed),
    author,
    text,
    timestamp: input.timestamp ?? new Date().toISOString(),
    ...(input.resolved === true ? { resolved: true } : {}),
    replies: [],
  };
}

/** Appends a threaded comment to `sheet`. */
export function addThreadedComment(sheet: SheetModel, comment: ThreadedCommentModel): ThreadedCommentModel {
  const copy = cloneThreadedComment(comment);
  sheet.threadedComments = [...(sheet.threadedComments ?? []), copy];
  return copy;
}

/** Appends a reply to an existing threaded comment by id. */
export function replyToThreadedComment(
  sheet: SheetModel,
  commentId: string,
  input: { author: string; text: string; timestamp?: string; id?: string },
): ThreadedCommentReplyModel | undefined {
  const target = (sheet.threadedComments ?? []).find((entry) => entry.id === commentId);
  if (target === undefined) return undefined;
  const author = input.author.trim();
  const text = input.text.trim();
  if (author === '' || text === '') throw new Error('Reply author and text cannot be empty');
  const reply: ThreadedCommentReplyModel = {
    id: input.id ?? nextThreadedCommentId(),
    author,
    text,
    timestamp: input.timestamp ?? new Date().toISOString(),
  };
  target.replies = [...target.replies, reply];
  return reply;
}

/** Marks a threaded comment conversation as resolved or active again. */
export function setThreadedCommentResolved(sheet: SheetModel, commentId: string, resolved: boolean): boolean {
  const target = (sheet.threadedComments ?? []).find((entry) => entry.id === commentId);
  if (target === undefined) return false;
  if (resolved) target.resolved = true;
  else delete target.resolved;
  return true;
}

/** Removes a threaded comment conversation by id. */
export function removeThreadedComment(sheet: SheetModel, commentId: string): boolean {
  const list = sheet.threadedComments ?? [];
  const next = list.filter((entry) => entry.id !== commentId);
  if (next.length === list.length) return false;
  sheet.threadedComments = next.length === 0 ? undefined : next;
  return true;
}

/** Lists all threaded comment threads attached to `cell`. */
export function threadedCommentsAt(sheet: SheetModel, cell: CellKey): ThreadedCommentModel[] {
  const parsed = parseCellKey(cell);
  if (parsed === undefined) return [];
  const normalized = toCellKey(parsed);
  return (sheet.threadedComments ?? []).filter((entry) => entry.cell === normalized);
}
