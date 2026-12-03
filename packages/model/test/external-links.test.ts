/**
 * Links to other workbooks: references in formulas, the link list, and refresh.
 */

import { describe, expect, it } from 'vitest';

import {
  DATE_SYSTEM_OFFSET_DAYS,
  addChart,
  addExternalLink,
  addPivot,
  cloneWorkbook,
  createChart,
  createEmptyWorkbook,
  createExternalLink,
  createPivotTable,
  externalLinkFingerprint,
  externalReferenceText,
  findExternalReferences,
  getExternalCell,
  getExternalLink,
  refreshExternalLink,
  removeExternalLink,
  setCell,
  setCellValue,
  setExternalCell,
  setExternalLinkTarget,
  setFormula,
  type WorkbookModel,
} from '../src/index.js';

function target(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Prix' });
  const sheet = workbook.sheets[0]!;
  setCellValue(sheet, 'B2', 25);
  setCellValue(sheet, 'B3', 'abc');
  setCellValue(sheet, 'B4', true);
  sheet.cells.set('B5', { t: 'e', v: '#DIV/0!' });
  setCellValue(sheet, 'C2', 1);
  setCellValue(sheet, 'C3', 2);
  return workbook;
}

describe('findExternalReferences', () => {
  it('finds plain, quoted, range and name references', () => {
    const found = findExternalReferences("[1]Prix!$B$2*2+SUM('[2]Autre feuille'!A1:B3)+[1]!Taux");
    expect(found.map((reference) => [reference.link, reference.sheet, reference.ref, reference.text])).toEqual([
      [1, 'Prix', 'B2', '$B$2'],
      [2, 'Autre feuille', 'A1:B3', 'A1:B3'],
      [1, undefined, undefined, 'Taux'],
    ]);
  });

  it('ignores string literals, structured references and internal references', () => {
    expect(findExternalReferences('"[1]Prix!A1"&Table1[1]&Feuil1!A1&Table2[Col]')).toEqual([]);
  });

  it('un-doubles apostrophes in a quoted sheet name', () => {
    const [reference] = findExternalReferences("'[1]L''an 2'!A1");
    expect(reference?.sheet).toBe("L'an 2");
    expect(externalReferenceText(1, "L'an 2", 'A1')).toBe("'[1]L''an 2'!A1");
  });

  it('finds sheet-scoped defined names, whole column/row ranges, unquoted Unicode sheets, and quotes inside sheet names', () => {
    const found = findExternalReferences(
      `[1]Sheet1!TaxRate+SUM([1]Données!A:B)+SUM([2]Prix!$1:$5)+'[1]Sheet "A"'!C3+"[2]Ignored!D4"`,
    );
    expect(found.map((r) => [r.link, r.sheet, r.ref, r.text])).toEqual([
      [1, 'Sheet1', undefined, 'TaxRate'],
      [1, 'Données', 'A:B', 'A:B'],
      [2, 'Prix', '1:5', '$1:$5'],
      [1, 'Sheet "A"', 'C3', 'C3'],
    ]);
  });
});

describe('the link list', () => {
  it('adds, finds and retargets a link without touching its cache', () => {
    const workbook = createEmptyWorkbook();
    const link = createExternalLink({ target: ' ../data/prix.xlsx ', sheetNames: ['Prix'] });
    expect(addExternalLink(workbook, link)).toBe(1);
    setExternalCell(link, 'Prix', 'b2', 10);
    expect(getExternalLink(workbook, 1)).toBe(link);
    expect(getExternalLink(workbook, link.id)).toBe(link);
    expect(getExternalLink(workbook, '../data/prix.xlsx')).toBe(link);
    setExternalLinkTarget(workbook, 1, 'autre.xlsx');
    expect(link.target).toBe('autre.xlsx');
    expect(getExternalCell(link, 'PRIX', '$B$2')?.v).toBe(10);
    expect(() => createExternalLink({ target: '  ' })).toThrow(/path or URL/);
    expect(() => setExternalLinkTarget(workbook, 9, 'x.xlsx')).toThrow(/No external link/);
  });

  it('caches typed values and forgets them', () => {
    const link = createExternalLink({ target: 'a.xlsx' });
    setExternalCell(link, 'S', 'A1', 'texte');
    setExternalCell(link, 'S', 'A2', true);
    setExternalCell(link, 'S', 'A3', { error: '#REF!' });
    expect(link.sheetNames).toEqual(['S']);
    expect(link.cache[0]!.cells.map((cell) => cell.t)).toEqual(['s', 'b', 'e']);
    setExternalCell(link, 'S', 'A1', undefined);
    expect(getExternalCell(link, 'S', 'A1')).toBeUndefined();
    expect(() => setExternalCell(link, 'S', 'ZZZ', 1)).toThrow(/Invalid cell/);
    expect(() => setExternalCell(link, 'S', 'A4', { error: 'boom' })).toThrow(TypeError);
    expect(() => setExternalCell(link, 'S', 'A4', Number.NaN)).toThrow(TypeError);
    expect(() => setExternalCell(link, 'S', 'A4', Number.POSITIVE_INFINITY)).toThrow(TypeError);
    expect(getExternalCell(link, 'S', 'A4')).toBeUndefined();
  });

  it('survives a clone as an independent copy', () => {
    const workbook = createEmptyWorkbook();
    const link = createExternalLink({ target: 'a.xlsx', sheetNames: ['S'] });
    setExternalCell(link, 'S', 'A1', 1);
    addExternalLink(workbook, link);
    const copy = cloneWorkbook(workbook);
    expect(copy.externalLinks).toEqual(workbook.externalLinks);
    setExternalCell(copy.externalLinks![0]!, 'S', 'A1', 2);
    expect(getExternalCell(link, 'S', 'A1')?.v).toBe(1);
  });
});

describe('removeExternalLink', () => {
  it('turns its references into #REF!, renumbers later links, updates charts/pivots, drops stale cache, and leaves lower links verbatim', () => {
    const workbook = createEmptyWorkbook();
    const sheet = workbook.sheets[0]!;
    for (const name of ['un.xlsx', 'deux.xlsx', 'trois.xlsx']) addExternalLink(workbook, createExternalLink({ target: name }));
    setCell(sheet, 'A1', { t: 'n', v: 42, w: '42', f: "[1]S!A1+[2]S!A1+'[3]Deux mots'!B2" });
    setCell(sheet, 'A2', { t: 'n', v: 5, f: "'[1]S'!A1" });
    workbook.definedNames.push({ name: 'Taux', refersTo: '[2]!Taux' });

    setCellValue(sheet, 'C1', 'K');
    setCellValue(sheet, 'D1', 'V');
    setCellValue(sheet, 'C2', 'x');
    setCellValue(sheet, 'D2', 1);
    const chart = createChart(sheet, { type: 'col', dataRange: 'C1:D2' });
    chart.series[0]!.values = '[3]Prix!$B$2:$B$5';
    addChart(sheet, chart);
    const pivot = createPivotTable(workbook, sheet, { sourceRange: 'C1:D2', rowFields: ['K'], dataFields: ['V'] });
    pivot.sourceRef = '[2]Prix!$A$1:$B$5';
    addPivot(sheet, pivot);

    const { removed, formulasRewritten } = removeExternalLink(workbook, 2);

    expect(removed.target).toBe('deux.xlsx');
    expect(formulasRewritten).toBe(4);
    expect(sheet.cells.get('A1')!.f).toBe("[1]S!A1+#REF!+'[2]Deux mots'!B2");
    expect(sheet.cells.get('A1')!.v).toBeUndefined();
    expect(sheet.cells.get('A1')!.w).toBeUndefined();
    // Link 1 was not touched or unnecessarily reformatted.
    expect(sheet.cells.get('A2')!.f).toBe("'[1]S'!A1");
    expect(chart.series[0]!.values).toBe('[2]Prix!$B$2:$B$5');
    expect(pivot.sourceRef).toBe('#REF!');
    expect(workbook.definedNames[0]!.refersTo).toBe('#REF!');
    expect(workbook.externalLinks!.map((link) => link.target)).toEqual(['un.xlsx', 'trois.xlsx']);
    removeExternalLink(workbook, 1);
    removeExternalLink(workbook, 1);
    expect(workbook.externalLinks).toBeUndefined();
  });
});

describe('refreshExternalLink', () => {
  function linked(): { workbook: WorkbookModel; number: number } {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = workbook.sheets[0]!;
    const link = createExternalLink({ target: 'prix.xlsx', sheetNames: ['Prix'] });
    setExternalCell(link, 'Prix', 'B2', 10);
    const number = addExternalLink(workbook, link);
    sheet.cells.set('A1', { t: 'n', v: 10, f: '[1]Prix!B2' });
    sheet.cells.set('A2', { t: 'n', v: 20, f: '[1]Prix!B2*2' });
    sheet.cells.set('A3', { t: 's', v: 'old', f: '[1]Prix!B3' });
    sheet.cells.set('A4', { t: 'n', v: 0, f: 'SUM([1]Prix!C2:C3)' });
    return { workbook, number };
  }

  it('re-reads the cells the formulas name, and only those', () => {
    const { workbook } = linked();
    const result = refreshExternalLink(workbook, 1, target());
    const link = workbook.externalLinks![0]!;

    expect(getExternalCell(link, 'Prix', 'B2')).toEqual({ ref: 'B2', t: 'n', v: 25 });
    expect(getExternalCell(link, 'Prix', 'B3')).toEqual({ ref: 'B3', t: 's', v: 'abc' });
    expect(getExternalCell(link, 'Prix', 'C2')?.v).toBe(1);
    expect(getExternalCell(link, 'Prix', 'C3')?.v).toBe(2);
    expect(getExternalCell(link, 'Prix', 'B4')).toBeUndefined();
    expect(link.sheetNames).toEqual(['Prix']);
    expect(result).toMatchObject({ cachedCells: 4, updatedFormulas: 2, staleFormulas: 2, missingSheets: [] });
    expect(result.changedCells).toBe(4);
  });

  it('gives a formula that is one reference the new value', () => {
    const { workbook } = linked();
    refreshExternalLink(workbook, 1, target());
    const sheet = workbook.sheets[0]!;
    expect(sheet.cells.get('A1')).toMatchObject({ t: 'n', v: 25 });
    expect(sheet.cells.get('A3')).toMatchObject({ t: 's', v: 'abc' });
    // Not a bare reference: its stored result is left for the recalculation on open.
    expect(sheet.cells.get('A2')).toMatchObject({ v: 20 });
  });

  it('reports a missing sheet, keeps its old values flagged, and does not clobber referencing cells with 0', () => {
    const { workbook } = linked();
    const source = target();
    source.sheets[0]!.name = 'Renommee';
    const result = refreshExternalLink(workbook, 1, source);
    const link = workbook.externalLinks![0]!;
    expect(result.missingSheets).toEqual(['Prix']);
    expect(result.updatedFormulas).toBe(0);
    expect(result.staleFormulas).toBe(4);
    expect(link.cache[0]).toMatchObject({ sheet: 'Prix', refreshError: true });
    expect(getExternalCell(link, 'Prix', 'B2')?.v).toBe(10);
    expect(workbook.sheets[0]!.cells.get('A3')).toMatchObject({ t: 's', v: 'old' });
    expect(link.sheetNames).toEqual(['Renommee']);
  });

  it('compensates DATE_SYSTEM_OFFSET_DAYS on date cells when dateSystem differs between workbooks', () => {
    const source1904 = createEmptyWorkbook({ firstSheetName: 'Dates', dateSystem: '1904' });
    setCell(source1904.sheets[0]!, 'A1', { t: 'd', v: 43_830 });
    const dest1900 = createEmptyWorkbook({ firstSheetName: 'Main', dateSystem: '1900' });
    addExternalLink(dest1900, createExternalLink({ target: 'dates.xlsx', sheetNames: ['Dates'] }));
    setFormula(dest1900.sheets[0]!, 'A1', '[1]Dates!A1');
    refreshExternalLink(dest1900, 1, source1904);
    expect(dest1900.sheets[0]!.cells.get('A1')?.v).toBe(43_830 + DATE_SYSTEM_OFFSET_DAYS);

    const source1900 = createEmptyWorkbook({ firstSheetName: 'Dates', dateSystem: '1900' });
    setCell(source1900.sheets[0]!, 'A1', { t: 'd', v: 45_292 });
    const dest1904 = createEmptyWorkbook({ firstSheetName: 'Main', dateSystem: '1904' });
    addExternalLink(dest1904, createExternalLink({ target: 'dates.xlsx', sheetNames: ['Dates'] }));
    setFormula(dest1904.sheets[0]!, 'A1', '[1]Dates!A1');
    refreshExternalLink(dest1904, 1, source1900);
    expect(dest1904.sheets[0]!.cells.get('A1')?.v).toBe(45_292 - DATE_SYSTEM_OFFSET_DAYS);
  });

  it('counts nothing as changed when the source still says the same', () => {
    const { workbook } = linked();
    refreshExternalLink(workbook, 1, target());
    expect(refreshExternalLink(workbook, 1, target()).changedCells).toBe(0);
  });

  it('changes the fingerprint when values change', () => {
    const { workbook } = linked();
    const before = externalLinkFingerprint(workbook.externalLinks![0]!);
    refreshExternalLink(workbook, 1, target());
    expect(externalLinkFingerprint(workbook.externalLinks![0]!)).not.toBe(before);
  });
});
