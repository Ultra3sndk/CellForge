/**
 * Links to other workbooks: references in formulas, the link list, and refresh.
 */

import { describe, expect, it } from 'vitest';

import {
  addExternalLink,
  cloneWorkbook,
  createEmptyWorkbook,
  createExternalLink,
  externalLinkFingerprint,
  externalReferenceText,
  findExternalReferences,
  getExternalCell,
  getExternalLink,
  refreshExternalLink,
  removeExternalLink,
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
  it('turns its references into #REF! and renumbers the later links', () => {
    const workbook = createEmptyWorkbook();
    const sheet = workbook.sheets[0]!;
    for (const name of ['un.xlsx', 'deux.xlsx', 'trois.xlsx']) addExternalLink(workbook, createExternalLink({ target: name }));
    setFormula(sheet, 'A1', '[1]S!A1+[2]S!A1+\'[3]Deux mots\'!B2');
    workbook.definedNames.push({ name: 'Taux', refersTo: '[2]!Taux' });

    const { removed, formulasRewritten } = removeExternalLink(workbook, 2);

    expect(removed.target).toBe('deux.xlsx');
    expect(formulasRewritten).toBe(2);
    expect(sheet.cells.get('A1')!.f).toBe("[1]S!A1+#REF!+'[2]Deux mots'!B2");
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

  it('reports a missing sheet and keeps its old values, flagged', () => {
    const { workbook } = linked();
    const source = target();
    source.sheets[0]!.name = 'Renommee';
    const result = refreshExternalLink(workbook, 1, source);
    const link = workbook.externalLinks![0]!;
    expect(result.missingSheets).toEqual(['Prix']);
    expect(link.cache[0]).toMatchObject({ sheet: 'Prix', refreshError: true });
    expect(getExternalCell(link, 'Prix', 'B2')?.v).toBe(10);
    expect(link.sheetNames).toEqual(['Renommee']);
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
