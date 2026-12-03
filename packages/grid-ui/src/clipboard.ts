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
  return text.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z]+);/gi, (match, reference: string) => {
    if (reference.startsWith('#')) {
      const code =
        reference[1] === 'x' || reference[1] === 'X'
          ? Number.parseInt(reference.slice(2), 16)
          : Number.parseInt(reference.slice(1), 10);
      if (
        Number.isInteger(code) &&
        code >= 0 &&
        code <= 0x10ffff &&
        !(code >= 0xd800 && code <= 0xdfff)
      ) {
        return String.fromCodePoint(code);
      }
      return match;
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
  // Closing block tags separate paragraphs; a final closing tag wraps the cell
  // rather than adding a trailing newline, whereas an explicit `<br>` does.
  const withBlocks = html
    .replace(/<\/(p|div)>\s*$/i, '')
    .replace(/<\/(p|div)>/gi, '\n');
  return decodeEntities(
    withBlocks
      .replace(/\r\n?/g, '\n')
      .replace(/<br\s*\/?>/gi, '\n')
      .replace(/<[^>]*>/g, ''),
  );
}

/**
 * Types one value the way a paste should store it.
 *
 * A field only becomes a number or boolean when its text is unambiguous: a CSV
 * or a clipboard carries no types, and guessing wrong is worse than keeping text.
 *
 * @param text Field text.
 * @returns The value to store.
 */
function valueOf(text: string): ClipboardValue {
  if (text === '') return null;
  if (text === 'TRUE') return true;
  if (text === 'FALSE') return false;
  if (PLAIN_NUMBER.test(text)) {
    const parsed = Number(text);
    if (Number.isFinite(parsed)) return parsed;
  }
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
  let fieldStart = true;

  for (let index = 0; index < text.length; index += 1) {
    const character = text[index]!;
    if (quoted) {
      record += character;
      if (character === '"') {
        if (text[index + 1] === '"') {
          record += '"';
          index += 1;
        } else {
          quoted = false;
        }
      }
      continue;
    }
    if (character === '"' && fieldStart) {
      quoted = true;
      fieldStart = false;
      record += character;
      continue;
    }
    if (character === '\t') {
      fieldStart = true;
      record += character;
      continue;
    }
    if (character === '\n' || character === '\r') {
      if (character === '\r' && text[index + 1] === '\n') index += 1;
      records.push(record);
      record = '';
      fieldStart = true;
      continue;
    }
    fieldStart = false;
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
  const finite = (raw: string): number | undefined => {
    const parsed = Number(raw);
    return Number.isFinite(parsed) ? parsed : undefined;
  };
  if (PLAIN_NUMBER.test(withoutSpaces)) return finite(withoutSpaces);
  // English thousands with decimal point (`1,250.5`, `1,250,000.50`) or multiple
  // thousands groups (`1,250,000`).
  if (/^[+-]?\d{1,3}(,\d{3})+\.\d*$/.test(withoutSpaces) || /^[+-]?\d{1,3}(,\d{3}){2,}$/.test(withoutSpaces)) {
    return finite(withoutSpaces.replace(/,/g, ''));
  }
  // European thousands with comma decimal (`1.250,5`).
  if (/^[+-]?\d{1,3}(\.\d{3})+,\d+$/.test(withoutSpaces)) {
    return finite(withoutSpaces.replace(/\./g, '').replace(',', '.'));
  }
  if (/^[+-]?\d+,\d+$/.test(withoutSpaces)) return finite(withoutSpaces.replace(',', '.'));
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
      const forcedString = /\bx:str(?:="([^"]*)")?/i.exec(attributes);
      const markedNum = /\bx:num(?:="([^"]*)")?/i.exec(attributes);

      const resolvedValue = (): ClipboardValue => {
        if (forcedString !== null) {
          const declared = forcedString[1] !== undefined && forcedString[1] !== '' ? decodeEntities(forcedString[1]) : undefined;
          return declared ?? text;
        }
        if (markedNum !== null) {
          const declared = markedNum[1] === undefined || markedNum[1] === '' ? undefined : Number(markedNum[1]);
          return declared !== undefined && Number.isFinite(declared) ? declared : (localizedNumber(text) ?? text);
        }
        return valueOf(text);
      };

      const rawFormula = /\bx:fmla="([^"]*)"/i.exec(attributes)?.[1];
      if (rawFormula !== undefined) {
        const formula = decodeEntities(rawFormula);
        cells.push({ value: resolvedValue(), formula: formula.startsWith('=') ? formula : `=${formula}` });
        continue;
      }
      cells.push({ value: resolvedValue() });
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

function escapeHtmlAttribute(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/"/g, '&quot;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

/**
 * Serializes cells as an HTML table Excel and browsers both understand.
 *
 * A number is marked with `x:num`, which is how Excel states a numeric cell in
 * its own HTML flavour, and the value is repeated in the attribute so a reader
 * does not have to re-parse the displayed text with its own locale rules.
 *
 * @param rows Row-major values.
 * @param formulas Optional parallel matrix of formulas (with or without `=`).
 * @returns The clipboard HTML.
 */
export function serializeClipboardHtml(
  rows: readonly (readonly ClipboardValue[])[],
  formulas?: readonly (readonly (string | null | undefined)[])[],
): string {
  const body = rows
    .map((row, rowIndex) => {
      const cells = row
        .map((value, colIndex) => {
          // A number is shown the way the reader's own locale expects it, and
          // its invariant value is repeated in the attribute, where no locale
          // applies.
          const shown = typeof value === 'number' ? localizedText(value) : textOf(value);
          const text = shown
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/\r\n|\r|\n/g, '<br>');
          const attrs: string[] = [];
          if (typeof value === 'number') {
            attrs.push(`x:num="${String(value)}"`);
          } else if (
            typeof value === 'string' &&
            (PLAIN_NUMBER.test(value) || value === 'TRUE' || value === 'FALSE')
          ) {
            attrs.push('x:str');
          }
          const rawFormula = formulas?.[rowIndex]?.[colIndex];
          if (typeof rawFormula === 'string' && rawFormula !== '') {
            const formula = rawFormula.startsWith('=') ? rawFormula : `=${rawFormula}`;
            attrs.push(`x:fmla="${escapeHtmlAttribute(formula)}"`);
          }
          const attrText = attrs.length === 0 ? '' : ` ${attrs.join(' ')}`;
          return `<td${attrText}>${text}</td>`;
        })
        .join('');
      return `<tr>${cells}</tr>`;
    })
    .join('');
  return `<table>${body}</table>`;
}
