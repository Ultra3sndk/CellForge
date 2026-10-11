/**
 * Minimal OOXML surgery for what `xlsx-format` does not carry.
 *
 * The library reads and writes bold, size, colour, fills, borders, alignments,
 * and number formats, but italic, underline, and strikethrough fall out of both
 * directions: its style reader only picks `b` out of a `<font>`, and its style
 * writer emits only `<b/>`. Dropping three attributes that the toolbar offers
 * would break the promise the project is built on, so this module patches the
 * two parts involved — `xl/styles.xml` and the worksheet parts — and leaves every
 * other entry of the archive untouched.
 *
 * Writing appends one font and one cell format per decorated combination and
 * repoints only the cells that ask for them, so the indices the library assigned
 * keep their meaning. Reading recovers the same three attributes off the raw XML.
 *
 * This is the seed of the home-made OOXML layer described in the roadmap; it is
 * deliberately narrow, and it never rewrites a part it does not have to touch.
 */

import { resolveStyle, cloneStyle, internStyle, type WorkbookModel } from '@cellforge/model';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

/** Italic, underline, and strikethrough of a single cell. */
export interface FontDecorations {
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
}

/** Decorations of one worksheet, keyed by A1 reference. */
export type SheetDecorations = Map<string, FontDecorations>;

/** Decorations of a whole workbook, keyed by worksheet index. */
export type WorkbookDecorations = Map<number, SheetDecorations>;

/** Edits {@link patchWorkbookArchive} can apply to a written archive. */
export interface ArchivePatches {
  /** Decorations to add, from {@link decorationPlan}. */
  decorations?: WorkbookDecorations;
  /** Ask readers to recompute every formula on open. */
  fullRecalculation?: boolean;
}

/** Namespace prefixes Excel and the writer may use are both accepted. */
const PREFIX = '(?:\\w+:)?';

/** One `<c …>` element, empty or holding a value, in any namespace. */
const CELL_ELEMENT = new RegExp(
  `<${PREFIX}c\\b[^>]*/>|<${PREFIX}c\\b[^>]*>[\\s\\S]*?</${PREFIX}c\\s*>`,
  'g',
);

/** Child elements of a font, used to rebuild one in schema order. */
const FONT_CHILD = new RegExp(
  `<${PREFIX}[a-zA-Z]+\\b[^>]*/>|<${PREFIX}[a-zA-Z]+\\b[^>]*>[\\s\\S]*?</${PREFIX}[a-zA-Z]+\\s*>`,
  'g',
);

/**
 * Order `CT_Font` declares its children in.
 *
 * A `<font>` is a sequence, not a bag: Excel accepts a tolerant order, but a
 * rebuilt font is written in the declared one so the file stays valid for
 * stricter readers as well.
 */
const FONT_CHILD_ORDER = ['vertAlign', 'sz', 'color', 'name', 'family', 'charset', 'scheme'];

/** Attributes that say "explicitly absent", which Excel writes as `val="0"`. */
const FALSY_VALUES = new Set(['0', 'false', 'none']);

/**
 * Locates one element and returns its bounds, attributes, and body.
 *
 * @param xml Document to search.
 * @param tag Local name of the element, without its namespace prefix.
 * @returns The element description, or `undefined` when it is absent.
 */
function findElement(
  xml: string,
  tag: string,
): { start: number; end: number; attributes: string; body: string } | undefined {
  const opening = new RegExp(`<${PREFIX}${tag}\\b([^>]*?)(/?)>`, 'g').exec(xml);
  if (opening === null) return undefined;
  const afterOpening = opening.index + opening[0].length;
  if (opening[2] === '/') {
    return { start: opening.index, end: afterOpening, attributes: opening[1] ?? '', body: '' };
  }
  const closing = new RegExp(`</${PREFIX}${tag}\\s*>`, 'g');
  closing.lastIndex = afterOpening;
  const close = closing.exec(xml);
  if (close === null) return undefined;
  return {
    start: opening.index,
    end: close.index + close[0].length,
    attributes: opening[1] ?? '',
    body: xml.slice(afterOpening, close.index),
  };
}

/**
 * Lists the child elements of a body.
 *
 * @param body XML to scan for direct and nested children alike.
 * @param tag Local name of the children to collect.
 * @returns The raw XML of each child, in document order.
 */
function childElements(body: string, tag: string): string[] {
  return (
    body.match(
      new RegExp(
        `<${PREFIX}${tag}\\b[^>]*/>|<${PREFIX}${tag}\\b[^>]*>[\\s\\S]*?</${PREFIX}${tag}\\s*>`,
        'g',
      ),
    ) ?? []
  );
}

/**
 * Reads one XML attribute.
 *
 * @param xml Element to read.
 * @param name Attribute name.
 * @returns The value, or `undefined` when the attribute is absent.
 */
function attributeOf(xml: string, name: string): string | undefined {
  return new RegExp(`\\b${name}="([^"]*)"`).exec(xml)?.[1];
}

/**
 * Adds or replaces an XML attribute on the opening tag of an element.
 *
 * @param xml Element to edit.
 * @param name Attribute name.
 * @param value Attribute value.
 * @returns The edited element.
 */
function withAttribute(xml: string, name: string, value: string): string {
  const existing = new RegExp(`\\b${name}="[^"]*"`);
  if (existing.test(xml)) return xml.replace(existing, `${name}="${value}"`);
  return xml.replace(new RegExp(`^<${PREFIX}[a-zA-Z]+`), (tag) => `${tag} ${name}="${value}"`);
}

/**
 * Reads the decorations out of one `<font>` element.
 *
 * @param fontXml Raw font element.
 * @returns The decorations it sets, empty when it sets none.
 */
function decorationsOfFont(fontXml: string): FontDecorations {
  const decorations: FontDecorations = {};
  const sets = (tag: string): boolean => {
    const element = new RegExp(`<${PREFIX}${tag}\\b[^>]*/?>`).exec(fontXml)?.[0];
    if (element === undefined) return false;
    const value = attributeOf(element, 'val');
    return value === undefined || !FALSY_VALUES.has(value.toLowerCase());
  };
  if (sets('i')) decorations.italic = true;
  if (sets('u')) decorations.underline = true;
  if (sets('strike')) decorations.strike = true;
  return decorations;
}

/**
 * Rebuilds a font element with the requested decorations.
 *
 * @param fontXml Source font element.
 * @param decorations Decorations to add.
 * @returns A font element in `CT_Font` order.
 */
function decorateFont(fontXml: string, decorations: FontDecorations): string {
  const opening = new RegExp(`^<${PREFIX}font\\b[^>]*>`).exec(fontXml)?.[0] ?? '<font>';
  const inner = fontXml
    .replace(new RegExp(`^<${PREFIX}font\\b[^>]*>`), '')
    .replace(new RegExp(`</${PREFIX}font\\s*>$`), '');

  const children = inner.match(FONT_CHILD) ?? [];
  const nameOf = (child: string): string =>
    new RegExp(`^<${PREFIX}([a-zA-Z]+)`).exec(child)?.[1]?.toLowerCase() ?? '';
  const bold = children.filter((child) => nameOf(child) === 'b');
  const kept = children
    .filter((child) => !['b', 'i', 'u', 'strike'].includes(nameOf(child)))
    .map((child, index) => ({ child, index }))
    .sort((left, right) => {
      const rank = (name: string): number => {
        const position = FONT_CHILD_ORDER.indexOf(name);
        return position < 0 ? FONT_CHILD_ORDER.length : position;
      };
      return rank(nameOf(left.child)) - rank(nameOf(right.child)) || left.index - right.index;
    })
    .map((entry) => entry.child);

  const marks: string[] = [];
  if (decorations.italic === true) marks.push('<i/>');
  if (decorations.strike === true) marks.push('<strike/>');
  if (decorations.underline === true) marks.push('<u/>');

  return `${opening}${[...bold, ...marks, ...kept].join('')}</font>`;
}

/**
 * Turns a decoration set into a stable key.
 *
 * @param decorations Decorations to key.
 * @returns A short key such as `iu`.
 */
function decorationKey(decorations: FontDecorations): string {
  return `${decorations.italic === true ? 'i' : ''}${decorations.underline === true ? 'u' : ''}${
    decorations.strike === true ? 's' : ''
  }`;
}

/**
 * Collects the decorations the model asks for, worksheet by worksheet.
 *
 * @param model Workbook about to be written.
 * @returns The plan, empty when no cell is decorated.
 */
export function decorationPlan(model: WorkbookModel): WorkbookDecorations {
  const plan: WorkbookDecorations = new Map();
  model.sheets.forEach((sheet, index) => {
    const cells: SheetDecorations = new Map();
    for (const [key, cell] of sheet.cells) {
      const font = resolveStyle(model, cell.s).font;
      if (font === undefined) continue;
      const decorations: FontDecorations = {};
      if (font.italic === true) decorations.italic = true;
      if (font.underline === true) decorations.underline = true;
      if (font.strike === true) decorations.strike = true;
      if (Object.keys(decorations).length > 0) cells.set(key, decorations);
    }
    if (cells.size > 0) plan.set(index, cells);
  });
  return plan;
}

/**
 * Adds the decorations a written workbook is missing.
 *
 * @param archive Decompressed archive, edited in place.
 * @param plan Decorations to add, from {@link decorationPlan}.
 * @returns `true` when the archive was changed.
 */
function applyDecorations(archive: Record<string, Uint8Array>, plan: WorkbookDecorations): boolean {
  const stylesPart = archive['xl/styles.xml'];
  if (stylesPart === undefined) return false;
  const styles = strFromU8(stylesPart);
  const fonts = findElement(styles, 'fonts');
  const cellXfs = findElement(styles, 'cellXfs');
  if (fonts === undefined || cellXfs === undefined) return false;

  const fontList = childElements(fonts.body, 'font');
  const xfList = childElements(cellXfs.body, 'xf');
  if (fontList.length === 0 || xfList.length === 0) return false;

  const addedFonts = new Map<string, number>();
  const addedXfs = new Map<string, number>();
  const newFonts: string[] = [];
  const newXfs: string[] = [];
  let patched = false;

  /** Interns the font and format a decorated cell needs. */
  const targetXf = (sourceId: number, decorations: FontDecorations): number | undefined => {
    const sourceXf = xfList[sourceId];
    if (sourceXf === undefined) return undefined;
    const sourceFontId = attributeOf(sourceXf, 'fontId');
    if (sourceFontId === undefined) return undefined;
    const sourceFont = fontList[Number(sourceFontId)];
    if (sourceFont === undefined) return undefined;

    const marks = decorationKey(decorations);
    const fontKey = `${sourceFontId}|${marks}`;
    let fontId = addedFonts.get(fontKey);
    if (fontId === undefined) {
      fontId = fontList.length + newFonts.length;
      newFonts.push(decorateFont(sourceFont, decorations));
      addedFonts.set(fontKey, fontId);
    }

    const xfKey = `${sourceId}|${marks}`;
    const known = addedXfs.get(xfKey);
    if (known !== undefined) return known;

    const decorated = withAttribute(
      withAttribute(sourceXf, 'fontId', String(fontId)),
      'applyFont',
      '1',
    );
    const id = xfList.length + newXfs.length;
    newXfs.push(decorated);
    addedXfs.set(xfKey, id);
    return id;
  };

  for (const [sheetIndex, cells] of [...plan.entries()].sort((left, right) => left[0] - right[0])) {
    const partName = `xl/worksheets/sheet${sheetIndex + 1}.xml`;
    const part = archive[partName];
    if (part === undefined) continue;

    let changed = false;
    const xml = strFromU8(part).replace(CELL_ELEMENT, (element) => {
      const openingEnd = element.indexOf('>');
      if (openingEnd < 0) return element;
      const opening = element.slice(0, openingEnd + 1);
      const reference = attributeOf(opening, 'r');
      if (reference === undefined) return element;
      const decorations = cells.get(reference.toUpperCase());
      if (decorations === undefined) return element;

      // A cell the writer left unstyled refers to the default format, index 0.
      const current = attributeOf(opening, 's');
      const id = targetXf(current === undefined ? 0 : Number(current), decorations);
      if (id === undefined) return element;

      changed = true;
      const replaced =
        current === undefined
          ? withAttribute(opening, 's', String(id))
          : opening.replace(/\bs="\d+"/, `s="${id}"`);
      return replaced + element.slice(openingEnd + 1);
    });

    if (changed) {
      archive[partName] = strToU8(xml);
      patched = true;
    }
  }

  if (!patched) return false;

  // `cellXfs` follows `fonts` in the part, so the later element is replaced first
  // and the earlier offsets stay valid.
  const withXfs = replaceElement(
    styles,
    cellXfs,
    `<cellXfs count="${xfList.length + newXfs.length}">${[...xfList, ...newXfs].join('')}</cellXfs>`,
  );
  archive['xl/styles.xml'] = strToU8(
    replaceElement(
      withXfs,
      fonts,
      `<fonts count="${fontList.length + newFonts.length}">${[...fontList, ...newFonts].join('')}</fonts>`,
    ),
  );
  return true;
}

/**
 * Asks every reader to recompute the formulas when it opens the file.
 *
 * The model keeps the values a file carried, and the engine that would refresh
 * them is not wired into saving yet, so a formula whose inputs were edited would
 * otherwise be shown with its previous result by any reader that trusts the
 * cached values. `fullCalcOnLoad` is the format's own way of saying "do not".
 *
 * @param archive Decompressed archive, edited in place.
 * @returns `true` when the archive was changed.
 */
function forceFullCalculation(archive: Record<string, Uint8Array>): boolean {
  const part = archive['xl/workbook.xml'];
  if (part === undefined) return false;
  const xml = strFromU8(part);
  // A file that states its own calculation properties is left as it is.
  if (xml.includes('<calcPr')) return false;

  const closing = xml.lastIndexOf('</workbook>');
  if (closing < 0) return false;
  archive['xl/workbook.xml'] = strToU8(
    `${xml.slice(0, closing)}<calcPr calcId="0" fullCalcOnLoad="1"/>${xml.slice(closing)}`,
  );
  return true;
}

/**
 * Edits a written archive in place.
 *
 * Every other byte is preserved: only the parts a patch actually concerns are
 * rewritten, and the archive is rebuilt once for all of them.
 *
 * @param bytes Archive produced by the writer.
 * @param patches Edits to apply.
 * @returns The patched archive, or `undefined` when nothing could be applied.
 */
export function patchWorkbookArchive(bytes: Uint8Array, patches: ArchivePatches): Uint8Array | undefined {
  const decorations = patches.decorations;
  const hasDecorations = decorations !== undefined && decorations.size > 0;
  if (!hasDecorations && patches.fullRecalculation !== true) return undefined;

  let archive: Record<string, Uint8Array>;
  try {
    archive = unzipSync(bytes);
  } catch {
    return undefined;
  }

  let changed = false;
  if (hasDecorations) changed = applyDecorations(archive, decorations) || changed;
  if (patches.fullRecalculation === true) changed = forceFullCalculation(archive) || changed;
  if (!changed) return undefined;

  return zipSync(archive, { level: 6 });
}

/**
 * Replaces an element located in a document.
 *
 * @param xml Document to edit.
 * @param element Element bounds returned by {@link findElement}.
 * @param replacement XML to put in its place.
 * @returns The edited document.
 */
function replaceElement(
  xml: string,
  element: { start: number; end: number },
  replacement: string,
): string {
  return `${xml.slice(0, element.start)}${replacement}${xml.slice(element.end)}`;
}

/**
 * Collects the decorations a file carries.
 *
 * @param bytes Content of an `.xlsx` file.
 * @returns Decorations per worksheet index, empty when the file has none.
 */
export function readFontDecorations(bytes: Uint8Array): WorkbookDecorations {
  const plan: WorkbookDecorations = new Map();

  let archive: Record<string, Uint8Array>;
  try {
    archive = unzipSync(bytes, {
      filter: (file) =>
        file.name === 'xl/styles.xml' || /^xl\/worksheets\/sheet\d+\.xml$/.test(file.name),
    });
  } catch {
    return plan;
  }

  const stylesPart = archive['xl/styles.xml'];
  if (stylesPart === undefined) return plan;
  const styles = strFromU8(stylesPart);
  const fonts = findElement(styles, 'fonts');
  const cellXfs = findElement(styles, 'cellXfs');
  if (fonts === undefined || cellXfs === undefined) return plan;

  const decorationsByFont = childElements(fonts.body, 'font').map(decorationsOfFont);
  const fontByStyle = childElements(cellXfs.body, 'xf').map((xf) => attributeOf(xf, 'fontId'));

  for (const [name, part] of Object.entries(archive)) {
    const match = /^xl\/worksheets\/sheet(\d+)\.xml$/.exec(name);
    if (match === null) continue;
    const cells: SheetDecorations = new Map();
    for (const element of strFromU8(part).match(CELL_ELEMENT) ?? []) {
      const openingEnd = element.indexOf('>');
      if (openingEnd < 0) continue;
      const opening = element.slice(0, openingEnd + 1);
      const reference = attributeOf(opening, 'r');
      const styleIndex = attributeOf(opening, 's');
      if (reference === undefined || styleIndex === undefined) continue;

      const fontId = fontByStyle[Number(styleIndex)];
      if (fontId === undefined) continue;
      const decorations = decorationsByFont[Number(fontId)];
      if (decorations === undefined) continue;
      if (Object.keys(decorations).length > 0) cells.set(reference.toUpperCase(), decorations);
    }
    if (cells.size > 0) plan.set(Number(match[1]) - 1, cells);
  }

  return plan;
}

/**
 * Merges the decorations a file carries into a model read from it.
 *
 * `xlsx-format` drops the three attributes from its own style records, so each
 * affected cell is given an interned style that adds them back.
 *
 * @param model Workbook being built from the file.
 * @param bytes Content the model was read from.
 */
export function mergeFontDecorations(model: WorkbookModel, bytes: Uint8Array): void {
  const plan = readFontDecorations(bytes);
  for (const [sheetIndex, cells] of plan) {
    const sheet = model.sheets[sheetIndex];
    if (sheet === undefined) continue;
    for (const [key, decorations] of cells) {
      const cell = sheet.cells.get(key);
      if (cell === undefined) continue;
      const base = resolveStyle(model, cell.s);
      const font = { ...(base.font ?? {}) };
      if (decorations.italic === true) font.italic = true;
      if (decorations.underline === true) font.underline = true;
      if (decorations.strike === true) font.strike = true;
      cell.s = internStyle(model.styles, { ...cloneStyle(base), font });
    }
  }
}
