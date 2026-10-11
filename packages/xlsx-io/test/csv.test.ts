import { describe, expect, it } from 'vitest';

import { createEmptyWorkbook, getCellValue, setCellValue } from '@cellforge/model';
import {
  csvToWorkbook,
  detectDelimiter,
  parseCsv,
  serializeCsv,
  sheetNameFrom,
  workbookToCsv,
} from '@cellforge/xlsx-io';

describe('csv parsing', () => {
  it('splits records and fields', () => {
    expect(parseCsv('a,b\r\n1,2\r\n')).toEqual([
      ['a', 'b'],
      ['1', '2'],
    ]);
  });

  it('unquotes fields and doubled quotes', () => {
    expect(parseCsv('"a,b","il a dit ""bonjour""",c')).toEqual([['a,b', 'il a dit "bonjour"', 'c']]);
  });

  it('keeps a line break that sits inside quotes', () => {
    expect(parseCsv('"première\nseconde",x')).toEqual([['première\nseconde', 'x']]);
  });

  it('does not add a record for a trailing line break', () => {
    expect(parseCsv('a\n')).toHaveLength(1);
    expect(parseCsv('a\n\n')).toHaveLength(2);
  });

  it('reads an empty file as no record at all', () => {
    expect(parseCsv('')).toEqual([]);
    expect(parseCsv('\uFEFF')).toEqual([]);
  });

  it('ignores a byte-order mark', () => {
    expect(parseCsv('\uFEFFa,b')).toEqual([['a', 'b']]);
  });

  it('honours the directive Excel writes', () => {
    expect(parseCsv('sep=;\r\na;b\r\n1;2\r\n')).toEqual([
      ['a', 'b'],
      ['1', '2'],
    ]);
  });

  it('detects the delimiter of each dialect', () => {
    expect(detectDelimiter('a;b;c\n1;2;3\n')).toBe(';');
    expect(detectDelimiter('a\tb\tc\n1\t2\t3\n')).toBe('\t');
    expect(detectDelimiter('a,b,c\n1,2,3\n')).toBe(',');
    expect(detectDelimiter('sep=;\na;b\n')).toBe(';');
  });

  it('prefers a delimiter that splits every line the same way', () => {
    expect(detectDelimiter('Poste,Montant\n"Loyer, charges",340\n')).toBe(',');
  });

  it('falls back to a comma on a single column', () => {
    expect(detectDelimiter('a\n1\n')).toBe(',');
  });
});

describe('csv to model', () => {
  it('types unambiguous fields and keeps the rest as text', () => {
    const workbook = csvToWorkbook('42;3,5;vrai;FAUX;#DIV/0!;01/02/2024;12 rue\ntexte;1 250;faux;VRAI;ok;x;y', {
      sheetName: 'Import',
    });
    const sheet = workbook.sheets[0]!;

    expect(sheet.name).toBe('Import');
    expect(sheet.cells.get('A1')).toMatchObject({ t: 'n', v: 42 });
    expect(sheet.cells.get('B1')).toMatchObject({ t: 'n', v: 3.5 });
    expect(sheet.cells.get('C1')).toMatchObject({ t: 'b', v: true });
    expect(sheet.cells.get('D1')).toMatchObject({ t: 'b', v: false });
    expect(sheet.cells.get('E1')).toMatchObject({ t: 'e', v: '#DIV/0!' });
    expect(sheet.cells.get('F1')).toMatchObject({ t: 's', v: '01/02/2024' });
    expect(sheet.cells.get('B2')).toMatchObject({ t: 's', v: '1 250' });
  });

  it('keeps a decimal comma only when the comma is not the delimiter', () => {
    expect(csvToWorkbook('1,5', { delimiter: ';' }).sheets[0]!.cells.get('A1')).toMatchObject({ t: 'n', v: 1.5 });
    expect(csvToWorkbook('1,5', { delimiter: ',' }).sheets[0]!.cells.get('A2')).toBeUndefined();
  });

  it('leaves an empty field without a cell', () => {
    const sheet = csvToWorkbook('a;;c').sheets[0]!;
    expect(sheet.cells.has('B1')).toBe(false);
    expect(sheet.cells.get('C1')).toMatchObject({ t: 's', v: 'c' });
  });

  it('names the worksheet after the file', () => {
    expect(csvToWorkbook('a', { sheetName: 'Budget 2024' }).sheets[0]!.name).toBe('Budget 2024');
  });
});

describe('worksheet names', () => {
  it('repairs what Excel refuses', () => {
    expect(sheetNameFrom('a/b:c')).toBe('a b c');
    expect(sheetNameFrom('x'.repeat(40))).toHaveLength(31);
    expect(sheetNameFrom('   ')).toBe('Sheet1');
  });
});

describe('model to csv', () => {
  it('writes values rather than formulas, and reports what it could not resolve', () => {
    const workbook = createEmptyWorkbook();
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'Poste');
    setCellValue(sheet, 'A2', 'Loyer');
    setCellValue(sheet, 'B2', 1250.5);
    sheet.cells.set('B3', { t: 'n', f: 'SUM(B2:B2)' });

    const exported = workbookToCsv(workbook);
    expect(exported.text).toBe('Poste,\r\nLoyer,1250.5\r\n,\r\n');
    expect(exported.unresolved).toEqual(['B3']);
  });

  it('quotes what a reader could not split back', () => {
    const workbook = createEmptyWorkbook();
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'a,b');
    setCellValue(sheet, 'B1', 'il a dit "bonjour"');
    setCellValue(sheet, 'C1', 'ligne\nsuivante');
    setCellValue(sheet, 'D1', ' espaces ');

    expect(workbookToCsv(workbook).text).toBe('"a,b","il a dit ""bonjour""","ligne\nsuivante"," espaces "\r\n');
  });

  it('exports booleans and errors the way Excel spells them', () => {
    const workbook = createEmptyWorkbook();
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', true);
    setCellValue(sheet, 'B1', false);
    setCellValue(sheet, 'C1', '#N/A');

    expect(workbookToCsv(workbook).text).toBe('TRUE,FALSE,#N/A\r\n');
  });

  it('exports an empty worksheet as an empty file', () => {
    expect(workbookToCsv(createEmptyWorkbook()).text).toBe('');
  });

  it('round-trips through the model', () => {
    const workbook = createEmptyWorkbook();
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'Poste');
    setCellValue(sheet, 'B1', 42);
    setCellValue(sheet, 'A2', 'Loyer, charges');
    setCellValue(sheet, 'B2', 1250.5);

    const reloaded = csvToWorkbook(workbookToCsv(workbook).text);
    expect(getCellValue(reloaded.sheets[0]!, 'A2')).toBe('Loyer, charges');
    expect(getCellValue(reloaded.sheets[0]!, 'B2')).toBe(1250.5);
    expect(workbookToCsv(reloaded).text).toBe(workbookToCsv(workbook).text);
  });
});

describe('plain serialization', () => {
  it('joins rows with the requested dialect', () => {
    expect(serializeCsv([['a', 'b'], ['1', '2']], { delimiter: ';' })).toBe('a;b\r\n1;2');
  });
});
