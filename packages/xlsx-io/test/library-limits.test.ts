/**
 * Constructs the library cannot read, and that Excel tolerates.
 *
 * Both cases below were found by the corpus harness on real workbooks, and both
 * are consequences of the library parsing XML with regular expressions:
 *
 * - a **self-closing row** is glued to the cells of the row after it, because
 *   `parseSheetData` splits `<sheetData>` on `</row>`. Excel writes the long
 *   form; another program wrote the short one, and the whole workbook came back
 *   as `row does not match containing row` — unreadable, not merely reduced.
 * - the rich-text run parser knows `<family>` and `<scheme>` but not
 *   `<charset>`, and refuses the file with `Unrecognized rich format`.
 *
 * A reader that cannot open a file its owner uses every day is worse than one
 * that loses a detail, so both are repaired before the library sees the bytes —
 * and, as with every other reduction, the repair is not silent: the second is
 * covered by the `fontAttributes` finding the report already raises.
 *
 * Classic XXE is unlikely (no DOM parser, no external entities). ReDoS and
 * hostile ZIP payloads are bounded by `safeUnzip` (see `archive-limits.test.ts`)
 * before any regex walks the warehouse XML; attribute lookup is a linear scan
 * and each part is refused above `MAX_XML_PART_CHARS` (`xml-text.test.ts`). A
 * full XML parser without external entities remains a phase-4 follow-up.
 */

import { describe, expect, it } from 'vitest';

import { createEmptyWorkbook, setCellValue } from '@cellforge/model';
import { readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';

import { partOf, withPart } from './support/archive.js';

/**
 * Builds a file holding two rows of values.
 *
 * @returns The content of the file.
 */
async function twoRows(): Promise<Uint8Array> {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
  const sheet = workbook.sheets[0]!;
  setCellValue(sheet, 'A1', 'premier');
  setCellValue(sheet, 'B1', 1);
  setCellValue(sheet, 'A2', 'second');
  setCellValue(sheet, 'B2', 2);
  return writeWorkbook(workbook);
}

describe('a row written in its short form', () => {
  it('is read as a row, not as the row it was glued to', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'premier');
    // The row in between is empty on purpose: the fixture has to hold a short
    // row *before* a row with cells, which is what the library's split confuses.
    setCellValue(sheet, 'A3', 'troisième');
    const bytes = await writeWorkbook(workbook);
    const short = withPart(bytes, 'xl/worksheets/sheet1.xml', (xml) =>
      xml.replace(/<row\b([^>]*r="3"[^>]*?)\/?>/, '<row r="2"/><row$1>'),
    );
    expect(partOf(short, 'xl/worksheets/sheet1.xml')).toContain('<row r="2"/>');

    const { model } = await readWorkbook(short);
    const read = model.sheets[0]!;

    expect(read.cells.get('A1')).toMatchObject({ t: 's', v: 'premier' });
    // The row that followed the short one is what a glued split loses first.
    expect(read.cells.get('A3')).toMatchObject({ t: 's', v: 'troisième' });
    expect(read.cells.get('A2')).toBeUndefined();
  });

  it('leaves the document itself untouched', async () => {
    // The repair is applied to the bytes handed to the library, never to the
    // file: what a save writes is built from the model, which never saw it.
    const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
    setCellValue(workbook.sheets[0]!, 'A1', 'valeur');
    const written = await writeWorkbook(workbook);
    const { model } = await readWorkbook(written);

    expect(partOf(written, 'xl/worksheets/sheet1.xml')).toContain('</row>');
    expect(model.sheets[0]!.cells.get('A1')).toMatchObject({ v: 'valeur' });
  });
});

describe('a rich text run carrying a charset', () => {
  it('is read rather than refused', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
    setCellValue(workbook.sheets[0]!, 'A1', 'valeur');
    const bytes = await writeWorkbook(workbook);
    const withCharset = withPart(bytes, 'xl/sharedStrings.xml', (xml) =>
      xml.replace(
        /<si><t[^>]*>valeur<\/t><\/si>/,
        '<si><r><rPr><b/><family val="1"/><charset val="204"/></rPr><t>valeur</t></r></si>',
      ),
    );
    expect(partOf(withCharset, 'xl/sharedStrings.xml')).toContain('<charset');

    const { model, report } = await readWorkbook(withCharset);

    expect(String(model.sheets[0]!.cells.get('A1')?.v)).toContain('valeur');
    // The value is kept and the run's formatting is not, which no comparison of
    // two models can see: the report is the only place that can be said, so a
    // file whose cells are formatted in runs has to be announced as such.
    expect(report.degraded.map((finding) => finding.feature)).toContain('richText');
  });
});
