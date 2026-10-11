/**
 * Clipboard exchange with other applications.
 *
 * Excel puts two representations on the clipboard at once: tab-separated text,
 * and an HTML table that also states which cells hold numbers and which hold
 * formulas. Reading both is what makes a paste keep what the source meant, and
 * writing both is what makes the reverse trip work — Excel understands our TSV,
 * and an HTML table is what carries types back into the grid.
 *
 * The conversion is pure and lives apart from the grid so it can be tested
 * without a browser: only the event plumbing needs a DOM.
 */

/** Value a clipboard cell carries; an absent value is an empty cell. */
export type ClipboardValue = string | number | boolean | null | undefined;

/** One cell, with the formula the source carried when it had one. */
export interface ClipboardCell {
  value: ClipboardValue;
  /** Formula text including its leading `=`, when the source stated one. */
  formula?: string;
}

/** A rectangular block of cells, as the clipboard carries it. */
export type ClipboardTable = ClipboardCell[][];

/** A number both Excel and this application read the same way. */
const PLAIN_NUMBER = /^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$/;

/** Named character references Excel uses in its HTML flavour. */
const ENTITIES: Record<string, string> = {
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
  nbsp: '\u00a0',
};

/**
 * Replaces the character references an HTML table may contain.
 *
 * @param text Text to unescape.
 * @returns The text with its references resolved.
 */
function decodeEntities(text: string): string {
  return text.replace(/&(#x?[0-9a-fA-F]+|[a-zA-Z]+);/g, (match, reference: string) => {
    if (reference.startsWith('#')) {
      const code = reference.startsWith('#x') || reference.startsWith('#X')
        ? Number.parseInt(reference.slice(2), 16)
        : Number.parseInt(reference.slice(1), 10);
      return Number.isFinite(code) ? String.fromCodePoint(code) : match;
    }
    return ENTITIES[reference.toLowerCase()] ?? match;
  });
}

/**
 * Turns the markup inside a table cell into plain text.
 *
 * @param html Inner HTML of the cell.
 * @returns The text Excel would show, with line breaks kept.
 */
function textFromCell(html: string): string {
  return decodeEntities(
    html
      .replace(/<br\s*\/?>/gi, '\n')
      .replace(/<\/(p|div)>/gi, '\n')
      .replace(/<[^>]*>/g, ''),
  ).replace(/\n$/, '');
}

/**
 * Types one value the way a paste should store it.
 *
 * A field only becomes a number when its text is unambiguous: a CSV or a
 * clipboard carries no types, and guessing wrong is worse than keeping text.
 *
 * @param text Field text.
 * @returns The value to store.
 */
function valueOf(text: string): ClipboardValue {
  if (text === '') return null;
  if (PLAIN_NUMBER.test(text)) return Number(text);
  return text;
}

/**
 * Splits one tab-separated record, honouring Excel's quoting.
 *
 * @param record Record to split, without its line break.
 * @returns The fields, unquoted.
 */
function splitRecord(record: string): string[] {
  const fields: string[] = [];
  let field = '';
  let quoted = false;

  for (let index = 0; index < record.length; index += 1) {
    const character = record[index]!;
    if (quoted) {
      if (character !== '"') {
        field += character;
        continue;
      }
      if (record[index + 1] === '"') {
        field += '"';
        index += 1;
        continue;
      }
      quoted = false;
      continue;
    }
    if (character === '"' && field === '') {
      quoted = true;
      continue;
    }
    if (character === '\t') {
      fields.push(field);
      field = '';
      continue;
    }
    field += character;
  }

  fields.push(field);
  return fields;
}

/**
 * Splits tab-separated text into records, keeping quoted line breaks.
 *
 * @param text Text to split.
 * @returns One entry per record, without its line break.
 */
function splitRecords(text: string): string[] {
  const records: string[] = [];
  let record = '';
  let quoted = false;

  for (let index = 0; index < text.length; index += 1) {
    const character = text[index]!;
    if (character === '"') {
      quoted = !quoted;
      record += character;
      continue;
    }
    if (!quoted && (character === '\n' || character === '\r')) {
      if (character === '\r' && text[index + 1] === '\n') index += 1;
      records.push(record);
      record = '';
      continue;
    }
    record += character;
  }

  if (record !== '' || records.length === 0) records.push(record);
  return records;
}

/**
 * Parses the tab-separated text Excel puts on the clipboard.
 *
 * @param text Clipboard text.
 * @returns The cells it describes; empty when there is nothing to paste.
 */
export function parseClipboardText(text: string): ClipboardTable {
  if (text === '') return [];
  return splitRecords(text).map((record) =>
    splitRecord(record).map((field) => ({ value: valueOf(field) })),
  );
}

/**
 * Reads a number the way the locale that wrote it would.
 *
 * Excel marks numeric cells in its HTML, but writes their text through its own
 * locale: `1 250,5` on a French system, `1,250.5` on an English one. Only the
 * simple shapes are recognized, because a clipboard carries no locale of its own.
 *
 * @param text Text of a cell the source declared numeric.
 * @returns The number, or `undefined` when the text is not one.
 */
function localizedNumber(text: string): number | undefined {
  const trimmed = text.trim();
  const withoutSpaces = trimmed.replace(/[\s\u00a0\u202f]/g, '');
  if (PLAIN_NUMBER.test(withoutSpaces)) return Number(withoutSpaces);
  if (/^[+-]?\d+,\d+$/.test(withoutSpaces)) return Number(withoutSpaces.replace(',', '.'));
  return undefined;
}

/**
 * Renders a number for a reader that applies its own locale.
 *
 * The decimal mark is localized but grouping is left out on purpose: a separator
 * that a reader does not recognize would turn the number into text, which is
 * exactly the failure this avoids.
 *
 * @param value Number to render.
 * @returns The text form.
 */
function localizedText(value: number): string {
  return new Intl.NumberFormat(undefined, { useGrouping: false }).format(value);
}

/**
 * Parses the first HTML table a clipboard payload carries.
 *
 * @param html Clipboard HTML.
 * @returns The cells it describes, or `undefined` when it holds no table.
 */
export function parseClipboardHtml(html: string): ClipboardTable | undefined {
  const table = /<table[^>]*>([\s\S]*?)<\/table>/i.exec(html)?.[1];
  if (table === undefined) return undefined;

  const rows: ClipboardTable = [];
  for (const row of table.match(/<tr[^>]*>[\s\S]*?<\/tr>/gi) ?? []) {
    const cells: ClipboardCell[] = [];
    for (const match of row.matchAll(/<(td|th)([^>]*)>([\s\S]*?)<\/\1>/gi)) {
      const attributes = match[2] ?? '';
      const text = textFromCell(match[3] ?? '');
      const formula = /\bx:fmla="([^"]*)"/i.exec(attributes)?.[1];
      if (formula !== undefined) {
        cells.push({ value: valueOf(text), formula: formula.startsWith('=') ? formula : `=${formula}` });
        continue;
      }
      // Excel marks the numeric cells, which is the only type information a
      // clipboard table carries. The marked value wins over the displayed text,
      // and the text is read with the locale that wrote it as a fallback.
      const marked = /\bx:num(?:="([^"]*)")?/i.exec(attributes);
      if (marked !== null) {
        const declared = marked[1] === undefined || marked[1] === '' ? undefined : Number(marked[1]);
        cells.push({ value: declared !== undefined && Number.isFinite(declared) ? declared : (localizedNumber(text) ?? text) });
        continue;
      }
      cells.push({ value: valueOf(text) });
    }
    rows.push(cells);
  }

  return rows.length === 0 ? undefined : rows;
}

/**
 * Picks the richest representation a clipboard payload carries.
 *
 * HTML wins when it holds a table, because it states which cells are numbers;
 * the plain-text flavour is the fallback that always exists.
 *
 * @param data Clipboard payload.
 * @returns The table to paste, or `undefined` when there is nothing to paste.
 */
export function tableFromClipboard(data: { html?: string | undefined; text?: string | undefined }): ClipboardTable | undefined {
  const fromHtml = data.html === undefined || data.html === '' ? undefined : parseClipboardHtml(data.html);
  if (fromHtml !== undefined) return fromHtml;
  const fromText = data.text === undefined ? [] : parseClipboardText(data.text);
  return fromText.length === 0 ? undefined : fromText;
}

/**
 * Renders a value the way a spreadsheet writes it to text.
 *
 * @param value Value to render.
 * @returns The text form.
 */
function textOf(value: ClipboardValue): string {
  if (value === null || value === undefined) return '';
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  return String(value);
}

/**
 * Serializes cells as the tab-separated text Excel reads.
 *
 * @param rows Row-major values.
 * @returns The clipboard text.
 */
export function serializeClipboardText(rows: readonly (readonly ClipboardValue[])[]): string {
  return rows
    .map((row) =>
      row
        .map((value) => {
          const text = textOf(value);
          const needsQuotes = text.includes('\t') || text.includes('\n') || text.includes('\r') || text.includes('"');
          return needsQuotes ? `"${text.replace(/"/g, '""')}"` : text;
        })
        .join('\t'),
    )
    .join('\r\n');
}

/**
 * Serializes cells as an HTML table Excel and browsers both understand.
 *
 * A number is marked with `x:num`, which is how Excel states a numeric cell in
 * its own HTML flavour, and the value is repeated in the attribute so a reader
 * does not have to re-parse the displayed text with its own locale rules.
 *
 * @param rows Row-major values.
 * @returns The clipboard HTML.
 */
export function serializeClipboardHtml(rows: readonly (readonly ClipboardValue[])[]): string {
  const body = rows
    .map((row) => {
      const cells = row
        .map((value) => {
          // A number is shown the way the reader's own locale expects it, and
          // its invariant value is repeated in the attribute, where no locale
          // applies.
          const shown = typeof value === 'number' ? localizedText(value) : textOf(value);
          const text = shown
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;');
          const numeric = typeof value === 'number' ? ` x:num="${String(value)}"` : '';
          return `<td${numeric}>${text}</td>`;
        })
        .join('');
      return `<tr>${cells}</tr>`;
    })
    .join('');
  return `<table>${body}</table>`;
}
