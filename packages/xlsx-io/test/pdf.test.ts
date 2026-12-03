/**
 * PDF export: the document is well formed (cross-reference table, page tree),
 * and what is on the pages is what the print layout says should be there.
 */

import { strFromU8, unzlibSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
  applyStyleToRange,
  createChart,
  createEmptyWorkbook,
  parseRange,
  setCellValue,
  setPageSetup,
  setPrintArea,
  type WorkbookModel,
} from '@cellforge/model';
import { PdfExportError, workbookToPdf } from '@cellforge/xlsx-io';

const NOW = new Date(2026, 1, 3, 4, 5, 6);

/** Decodes bytes one to one, which is how PDF structure is read. */
const latin1 = (bytes: Uint8Array): string => Array.from(bytes, (byte) => String.fromCharCode(byte)).join('');

/** A small PDF reader: the objects the cross-reference table points at. */
function readPdf(bytes: Uint8Array): { objects: Map<number, { dictionary: string; stream?: Uint8Array }>; trailer: string; text: string } {
  const text = latin1(bytes);
  expect(text.startsWith('%PDF-1.4\n')).toBe(true);
  expect(text.endsWith('%%EOF\n')).toBe(true);
  const start = Number(/startxref\n(\d+)\n%%EOF\n$/.exec(text)![1]);
  expect(text.slice(start, start + 5)).toBe('xref\n');
  const header = /xref\n0 (\d+)\n/.exec(text.slice(start))!;
  const count = Number(header[1]);
  const lines = text.slice(start + header[0].length).split('\n');
  expect(lines[0]).toBe('0000000000 65535 f ');
  const objects = new Map<number, { dictionary: string; stream?: Uint8Array }>();
  for (let id = 1; id < count; id += 1) {
    const entry = /^(\d{10}) 00000 n $/.exec(lines[id]!);
    expect(entry, `xref entry ${id}`).not.toBeNull();
    const offset = Number(entry![1]);
    const marker = `${id} 0 obj\n`;
    expect(text.slice(offset, offset + marker.length)).toBe(marker);
    const end = text.indexOf('\nendobj\n', offset);
    const body = text.slice(offset + marker.length, end);
    const streamAt = body.indexOf('\nstream\n');
    if (streamAt < 0) {
      objects.set(id, { dictionary: body });
      continue;
    }
    const from = offset + marker.length + streamAt + '\nstream\n'.length;
    const to = text.indexOf('\nendstream', from);
    const length = Number(/\/Length (\d+)/.exec(body)![1]);
    expect(to - from).toBe(length);
    objects.set(id, { dictionary: body.slice(0, streamAt), stream: bytes.slice(from, to) });
  }
  const trailer = /trailer\n(.*)\n/.exec(text)![1]!;
  expect(trailer).toContain(`/Size ${count}`);
  return { objects, trailer, text };
}

/** The decoded content stream of each page, in page order. */
function pagesOf(bytes: Uint8Array): { box: number[]; content: string }[] {
  const { objects } = readPdf(bytes);
  const pages: { box: number[]; content: string }[] = [];
  for (const { dictionary } of objects.values()) {
    if (!dictionary.includes('/Type /Page ')) continue;
    const box = /\/MediaBox \[0 0 ([\d.]+) ([\d.]+)\]/.exec(dictionary)!.slice(1).map(Number);
    const contents = Number(/\/Contents (\d+) 0 R/.exec(dictionary)![1]);
    pages.push({ box, content: strFromU8(unzlibSync(objects.get(contents)!.stream!)) });
  }
  return pages;
}

/** The strings drawn on a page, with the escapes undone. */
function drawn(content: string): string[] {
  return [...content.matchAll(/\(((?:\\.|[^\\)])*)\) Tj/g)].map((match) =>
    match[1]!
      .replace(/\\([0-7]{3})/g, (_, octal: string) => String.fromCharCode(parseInt(octal, 8)))
      .replace(/\\(.)/g, '$1'),
  );
}

function workbook(rows: number, columns: number): WorkbookModel {
  const model = createEmptyWorkbook({ firstSheetName: 'Ventes' });
  const sheet = model.sheets[0]!;
  sheet.defaultColWidth = 10;
  sheet.defaultRowHeight = 20;
  for (let row = 0; row < rows; row += 1) {
    for (let column = 0; column < columns; column += 1) {
      setCellValue(sheet, `${String.fromCharCode(65 + column)}${row + 1}`, column === 0 ? `ligne ${row + 1}` : row * 10 + column);
    }
  }
  return model;
}

describe('workbookToPdf', () => {
  it('writes a well formed document with one page per printed page', () => {
    const result = workbookToPdf(workbook(100, 3), { fileName: 'budget.xlsx', now: NOW });
    const { objects, trailer, text } = readPdf(result.bytes);
    expect(result.pageCount).toBe(3);
    expect(result.sheets).toEqual([{ name: 'Ventes', pages: 3, scale: 100 }]);
    expect(result.warnings).toEqual([]);

    const root = /\/Root (\d+) 0 R/.exec(trailer)![1]!;
    expect(objects.get(Number(root))!.dictionary).toMatch(/^<< \/Type \/Catalog \/Pages \d+ 0 R >>$/);
    const tree = [...objects.values()].find((object) => object.dictionary.includes('/Type /Pages'))!;
    expect(tree.dictionary).toContain('/Count 3');
    expect(text).toContain('/BaseFont /Helvetica-BoldOblique');
    const stamp = NOW.toISOString().replace(/\D/g, '').slice(0, 14);
    expect(text).toContain(`/Producer (CellForge) /CreationDate (D:${stamp}Z) /Title (budget.xlsx)`);

    const pages = pagesOf(result.bytes);
    expect(pages).toHaveLength(3);
    expect(pages[0]!.box.map(Math.round)).toEqual([595, 842]);
  });

  it('puts the text of the cells on the page they belong to', () => {
    const { bytes } = workbookToPdf(workbook(100, 3), { now: NOW });
    const [first, second, third] = pagesOf(bytes).map((page) => drawn(page.content));
    expect(first).toContain('ligne 1');
    expect(first).toContain('ligne 36');
    expect(first).not.toContain('ligne 37');
    expect(second).toContain('ligne 37');
    expect(third).toContain('ligne 100');
    expect(first).toContain('1'); // a number drawn as it displays
  });

  it('draws accents, parentheses and backslashes without breaking the string', () => {
    const model = createEmptyWorkbook();
    setCellValue(model.sheets[0]!, 'A1', 'Café (été) \\ « ok »');
    const { bytes } = workbookToPdf(model, { now: NOW });
    expect(drawn(pagesOf(bytes)[0]!.content)).toContain('Café (été) \\ « ok »');
  });

  it('draws the headers and footers with the codes resolved', () => {
    const model = workbook(100, 3);
    setPageSetup(model.sheets[0]!, { headerFooter: { oddHeader: '&C&A', oddFooter: '&LPage &P sur &N&R&F' } });
    const { bytes } = workbookToPdf(model, { fileName: 'budget.xlsx', now: NOW });
    const pages = pagesOf(bytes).map((page) => drawn(page.content));
    expect(pages[0]).toContain('Ventes');
    expect(pages[0]).toContain('Page 1 sur 3');
    expect(pages[0]).toContain('budget.xlsx');
    expect(pages[2]).toContain('Page 3 sur 3');
  });

  it('follows the page setup: paper, orientation, print area and fitting', () => {
    const model = workbook(100, 3);
    const sheet = model.sheets[0]!;
    setPageSetup(sheet, { paperSize: 1, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 1 });
    const fitted = workbookToPdf(model, { now: NOW });
    expect(fitted.pageCount).toBe(1);
    expect(pagesOf(fitted.bytes)[0]!.box).toEqual([792, 612]);
    expect(fitted.sheets[0]!.scale).toBeLessThan(100);

    setPageSetup(sheet, { fitToPage: undefined, orientation: undefined, paperSize: undefined });
    setPrintArea(model, sheet, [parseRange('A1:A2')!]);
    const area = workbookToPdf(model, { now: NOW });
    expect(area.pageCount).toBe(1);
    const strings = drawn(pagesOf(area.bytes)[0]!.content);
    expect(strings).toContain('ligne 2');
    expect(strings).not.toContain('ligne 3');
  });

  it('prints the active sheet, all of them, or the ones asked for', () => {
    const model = workbook(2, 2);
    const second = { ...model.sheets[0]!, id: 'two', name: 'Autre', cells: new Map(model.sheets[0]!.cells) };
    model.sheets.push(second);
    model.activeSheet = 0;
    expect(workbookToPdf(model, { now: NOW }).sheets.map((sheet) => sheet.name)).toEqual(['Ventes']);
    expect(workbookToPdf(model, { now: NOW, sheets: 'all' }).sheets.map((sheet) => sheet.name)).toEqual(['Ventes', 'Autre']);
    expect(workbookToPdf(model, { now: NOW, sheets: [1] }).sheets.map((sheet) => sheet.name)).toEqual(['Autre']);
  });

  it('is deterministic for a given time', () => {
    const model = workbook(40, 4);
    const once = workbookToPdf(model, { now: NOW, fileName: 'a.xlsx' }).bytes;
    const twice = workbookToPdf(model, { now: NOW, fileName: 'a.xlsx' }).bytes;
    expect(Buffer.from(once).equals(Buffer.from(twice))).toBe(true);
  });

  it('reports what the layout warned about', () => {
    const model = workbook(3, 3);
    model.sheets[0]!.colWidths.set(1, 200);
    expect(workbookToPdf(model, { now: NOW }).warnings.map((entry) => [entry.sheet, entry.warning.code])).toEqual([['Ventes', 'oversizedColumn']]);
  });

  it('refuses to write a document with no page', () => {
    const empty = createEmptyWorkbook();
    expect(() => workbookToPdf(empty)).toThrow(PdfExportError);
    expect(() => workbookToPdf(empty)).toThrow(/nothing to print/);
    expect(() => workbookToPdf(workbook(2, 2), { sheets: [] })).toThrow(/no sheet/);
    expect(() => workbookToPdf(workbook(2, 2), { sheets: [9] })).toThrow(/no sheet/);
  });

  it('draws cell borders (thin, dashed, double, colored), vector charts, and transliterated Unicode', () => {
    const model = createEmptyWorkbook({ firstSheetName: 'Synthese' });
    const sheet = model.sheets[0]!;
    setCellValue(sheet, 'A1', 'Trimestre');
    setCellValue(sheet, 'B1', 'CA ≤ 1\u202F000 € → Č');
    setCellValue(sheet, 'A2', 'T1');
    setCellValue(sheet, 'B2', 120);
    setCellValue(sheet, 'A3', 'T2');
    setCellValue(sheet, 'B3', 250);

    applyStyleToRange(model, sheet, parseRange('A1:B1')!, {
      border: {
        top: { style: 'thick', color: 'FF1F4E79' },
        bottom: { style: 'double', color: 'FF000000' },
        left: { style: 'dashed', color: 'FFCC0000' },
        right: { style: 'dotted' },
      },
    });

    sheet.charts = [
      createChart(sheet, {
        type: 'col',
        grouping: 'stacked',
        showDataLabels: true,
        title: 'Ventes trimestrielles',
        dataRange: 'A1:B3',
        anchor: {
          kind: 'oneCell',
          from: { col: 0, row: 4, colOff: 0, rowOff: 0 },
          ext: { cx: 3_600_000, cy: 1_800_000 },
        },
      }),
    ];

    const result = workbookToPdf(model, { now: NOW });
    const [page] = pagesOf(result.bytes);
    expect(page).toBeDefined();
    // Dashed/dotted border dash operators & chart title/palette fill must appear in the vector stream.
    expect(page!.content).toContain('[3 2] 0 d');
    expect(page!.content).toContain('[1 1.5] 0 d');
    expect(page!.content).toContain('0.298 0.471 0.659 rg');
    const strings = drawn(page!.content);
    expect(strings).toContain('Ventes trimestrielles');
    expect(strings).toContain('120');
    expect(strings).toContain('250');
    // Narrow no-break space, ≤, →, and Č transliterate cleanly instead of becoming `?`.
    expect(strings.some((text) => text.includes('CA <= 1 000') && text.includes('-> C'))).toBe(true);
  });
});
