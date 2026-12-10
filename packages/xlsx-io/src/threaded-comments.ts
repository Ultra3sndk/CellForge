/**
 * Modern threaded comments (`xl/threadedComments/threadedCommentN.xml` +
 * `xl/persons/person.xml`) OOXML serialization and extraction.
 *
 * Fidelity rule (Invariant #7):
 * - Foreign Excel threaded comments (without `CELLFORGE_EXT_URI`) remain
 *   byte-for-byte untouched in `WorkbookModel.preservedParts`.
 * - CellForge-authored threaded comments carry `mainStamp()` and round-trip
 *   through `SheetModel.threadedComments` in standard Microsoft Excel 365
 *   threaded comments XML (`http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments`).
 */

import { strFromU8, strToU8 } from 'fflate';
import {
  nextThreadedCommentId,
  type ThreadedCommentModel,
  type ThreadedCommentReplyModel,
  type WorkbookModel,
} from '@cellforge/model';

import {
  addRelationship,
  ensureContentType,
  escapeAttr,
  escapeBody,
  freeRelationshipId,
  hasStamp,
  mainStamp,
  nextIndex,
  readRelationships,
  relativeTarget,
  sheetPartPaths,
  stripContentType,
} from './package-parts.js';
import { attributeOf, childElement, childElements, decodeText, findElement } from './xml-text.js';

export const NS_THREADED_COMMENTS = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';
export const REL_THREADED_COMMENTS = 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment';
export const REL_PERSONS = 'http://schemas.microsoft.com/office/2017/10/relationships/person';
export const CT_THREADED_COMMENTS = 'application/vnd.ms-excel.threadedcomments+xml';
export const CT_PERSONS = 'application/vnd.ms-excel.person+xml';

const THREADED_PART_PATTERN = /^xl\/threadedComments\/threadedComment(\d+)\.xml$/;

/** Reports whether any sheet in `model` carries modelled threaded comments. */
export function workbookHasThreadedComments(model: WorkbookModel): boolean {
  return model.sheets.some((sheet) => (sheet.threadedComments?.length ?? 0) > 0);
}

/** Deterministic GUID per author display name so `person.xml` stays compact and stable. */
function personGuidFor(name: string): string {
  let h1 = 0x811c9dc5;
  let h2 = 0x9e3779b9;
  for (let i = 0; i < name.length; i += 1) {
    const ch = name.charCodeAt(i);
    h1 = Math.imul(h1 ^ ch, 0x01000193) >>> 0;
    h2 = Math.imul(h2 ^ (ch + i), 0x85ebca6b) >>> 0;
  }
  const p1 = h1.toString(16).toUpperCase().padStart(8, '0');
  const p2 = (h2 >>> 16).toString(16).toUpperCase().padStart(4, '0');
  const p3 = (0x4000 | (h2 & 0x0fff)).toString(16).toUpperCase().padStart(4, '0');
  const p4 = (0x8000 | ((h1 ^ h2) & 0x3fff)).toString(16).toUpperCase().padStart(4, '0');
  const p5 = `${p1}${p2}`;
  return `{${p1}-${p2}-${p3}-${p4}-${p5}}`;
}

function parsePersonsXml(xml: string): Map<string, string> {
  const map = new Map<string, string>();
  for (const el of childElements(xml, 'person')) {
    const id = attributeOf(el, 'id');
    const displayName = attributeOf(el, 'displayName');
    if (id !== undefined && displayName !== undefined) {
      map.set(id.toUpperCase(), decodeText(displayName));
    }
  }
  return map;
}

/** Parses a CellForge-stamped `xl/threadedComments/threadedCommentN.xml` part. */
export function parseThreadedCommentsXml(
  xml: string,
  persons: ReadonlyMap<string, string>,
): ThreadedCommentModel[] {
  const rootsById = new Map<string, ThreadedCommentModel>();
  const orderedRoots: ThreadedCommentModel[] = [];
  const pendingReplies: Array<{ parentId: string; reply: ThreadedCommentReplyModel }> = [];

  for (const el of childElements(xml, 'threadedComment')) {
    const ref = attributeOf(el, 'ref');
    const id = attributeOf(el, 'id') ?? nextThreadedCommentId();
    const personId = attributeOf(el, 'personId')?.toUpperCase();
    const author = (personId !== undefined ? persons.get(personId) : undefined) ?? 'User';
    const timestamp = attributeOf(el, 'dT') ?? '2026-01-01T00:00:00Z';
    const parentId = attributeOf(el, 'parentId');
    const done = attributeOf(el, 'done') === '1' || attributeOf(el, 'done') === 'true';
    const textEl = childElement(el, 'text');
    const text = textEl === undefined ? '' : decodeText(findElement(textEl, 'text')?.body ?? '');

    if (parentId !== undefined && parentId !== '') {
      pendingReplies.push({
        parentId: parentId.toUpperCase(),
        reply: { id, author, text, timestamp },
      });
    } else if (ref !== undefined && ref !== '') {
      const thread: ThreadedCommentModel = {
        id,
        cell: ref.toUpperCase(),
        author,
        text,
        timestamp,
        ...(done ? { resolved: true } : {}),
        replies: [],
      };
      rootsById.set(id.toUpperCase(), thread);
      orderedRoots.push(thread);
    }
  }

  for (const item of pendingReplies) {
    const parent = rootsById.get(item.parentId);
    if (parent !== undefined) parent.replies.push(item.reply);
  }
  return orderedRoots;
}

/** Serializes `threads` into an OOXML `threadedCommentN.xml` part carrying the CellForge stamp. */
export function serializeThreadedCommentsXml(
  threads: readonly ThreadedCommentModel[],
  personIds: ReadonlyMap<string, string>,
): string {
  const items: string[] = [];
  for (const thread of threads) {
    const pid = personIds.get(thread.author) ?? personGuidFor(thread.author);
    const doneAttr = thread.resolved === true ? ' done="1"' : '';
    items.push(
      `<threadedComment ref="${escapeAttr(thread.cell)}" dT="${escapeAttr(thread.timestamp)}" ` +
        `personId="${escapeAttr(pid)}" id="${escapeAttr(thread.id)}"${doneAttr}>` +
        `<text>${escapeBody(thread.text)}</text></threadedComment>`,
    );
    for (const reply of thread.replies) {
      const rpid = personIds.get(reply.author) ?? personGuidFor(reply.author);
      items.push(
        `<threadedComment ref="${escapeAttr(thread.cell)}" dT="${escapeAttr(reply.timestamp)}" ` +
          `personId="${escapeAttr(rpid)}" id="${escapeAttr(reply.id)}" parentId="${escapeAttr(thread.id)}">` +
          `<text>${escapeBody(reply.text)}</text></threadedComment>`,
      );
    }
  }
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<ThreadedComments xmlns="${NS_THREADED_COMMENTS}">${items.join('')}${mainStamp()}</ThreadedComments>`
  );
}

/** Lifts CellForge-stamped threaded comment parts into `SheetModel.threadedComments`. */
export function extractThreadedComments(model: WorkbookModel): void {
  const personBytes = model.preservedParts.get('xl/persons/person.xml');
  const persons = personBytes === undefined ? new Map<string, string>() : parsePersonsXml(strFromU8(personBytes));
  let liftedAny = false;
  let foreignThreadedRemaining = false;

  for (const sheet of model.sheets) {
    const rels = sheet.preservedRelationships ?? [];
    const keptRels: typeof rels = [];
    for (const rel of rels) {
      const part = rel.partName;
      const isThreaded =
        !rel.external &&
        part !== undefined &&
        (THREADED_PART_PATTERN.test(part) || attributeOf(rel.element, 'Type') === REL_THREADED_COMMENTS);
      if (!isThreaded || part === undefined) {
        keptRels.push(rel);
        continue;
      }
      const bytes = model.preservedParts.get(part);
      if (bytes === undefined) {
        keptRels.push(rel);
        continue;
      }
      const xml = strFromU8(bytes);
      if (!hasStamp(xml)) {
        foreignThreadedRemaining = true;
        keptRels.push(rel);
        continue;
      }
      const parsed = parseThreadedCommentsXml(xml, persons);
      if (parsed.length > 0) {
        sheet.threadedComments = [...(sheet.threadedComments ?? []), ...parsed];
      }
      liftedAny = true;
      model.preservedParts.delete(part);
      stripContentType(model, part);
    }
    sheet.preservedRelationships = keptRels.length === 0 ? undefined : keptRels;
  }

  // Only remove our `xl/persons/person.xml` if no foreign threaded comments still depend on it.
  if (liftedAny && !foreignThreadedRemaining && personBytes !== undefined && hasStamp(strFromU8(personBytes))) {
    model.preservedParts.delete('xl/persons/person.xml');
    stripContentType(model, 'xl/persons/person.xml');
    if (model.preservedWorkbookRelationships !== undefined) {
      const keptWb = model.preservedWorkbookRelationships.filter(
        (entry) => entry.partName !== 'xl/persons/person.xml',
      );
      model.preservedWorkbookRelationships = keptWb.length === 0 ? undefined : keptWb;
    }
  }
}

/** Writes modelled threaded comments into an already-decompressed OOXML archive. */
export function applyThreadedCommentsArchive(archive: Record<string, Uint8Array>, model: WorkbookModel): boolean {
  if (!workbookHasThreadedComments(model)) return false;
  const paths = sheetPartPaths(archive);

  // Collect all unique authors across modelled threaded comments (and any existing foreign person.xml).
  const personIds = new Map<string, string>();
  const existingPersonXml =
    archive['xl/persons/person.xml'] === undefined ? undefined : strFromU8(archive['xl/persons/person.xml']!);
  const existingPersonEls: string[] = [];
  if (existingPersonXml !== undefined) {
    for (const el of childElements(existingPersonXml, 'person')) {
      existingPersonEls.push(el);
      const id = attributeOf(el, 'id');
      const name = attributeOf(el, 'displayName');
      if (id !== undefined && name !== undefined) {
        personIds.set(decodeText(name), id);
      }
    }
  }

  const newPersonEls: string[] = [];
  for (const sheet of model.sheets) {
    for (const thread of sheet.threadedComments ?? []) {
      const authors = [thread.author, ...thread.replies.map((r) => r.author)];
      for (const author of authors) {
        if (personIds.has(author)) continue;
        const id = personGuidFor(author);
        personIds.set(author, id);
        newPersonEls.push(
          `<person displayName="${escapeAttr(author)}" id="${escapeAttr(id)}" userId="${escapeAttr(author)}" providerId="None"/>`,
        );
      }
    }
  }

  const allPersonsXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<personList xmlns="${NS_THREADED_COMMENTS}">${[...existingPersonEls, ...newPersonEls].join('')}` +
    `${existingPersonXml === undefined || hasStamp(existingPersonXml) ? mainStamp() : ''}</personList>`;
  archive['xl/persons/person.xml'] = strToU8(allPersonsXml);
  ensureContentType(archive, 'xl/persons/person.xml', CT_PERSONS);

  const wbRels = readRelationships(archive, 'xl/workbook.xml');
  if (!wbRels.some((rel) => rel.part === 'xl/persons/person.xml')) {
    const id = freeRelationshipId(wbRels, 'cfp');
    addRelationship(archive, 'xl/workbook.xml', {
      id,
      type: REL_PERSONS,
      target: 'persons/person.xml',
    });
  }

  let partIndex = nextIndex([...Object.keys(archive), ...model.preservedParts.keys()], THREADED_PART_PATTERN);
  let changed = false;

  model.sheets.forEach((sheet, index) => {
    const threads = sheet.threadedComments ?? [];
    if (threads.length === 0) return;
    const sheetPath = paths[index];
    if (sheetPath === undefined) return;
    const partPath = `xl/threadedComments/threadedComment${partIndex}.xml`;
    partIndex += 1;

    archive[partPath] = strToU8(serializeThreadedCommentsXml(threads, personIds));
    ensureContentType(archive, partPath, CT_THREADED_COMMENTS);

    const sheetRels = readRelationships(archive, sheetPath);
    const relId = freeRelationshipId(sheetRels, 'cftc');
    addRelationship(archive, sheetPath, {
      id: relId,
      type: REL_THREADED_COMMENTS,
      target: relativeTarget(sheetPath, partPath),
    });
    changed = true;
  });

  return changed;
}
