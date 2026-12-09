import { describe, expect, it } from 'vitest';

import {
  addQuery,
  appendQueryTables,
  applyFlashFill,
  applyQuerySteps,
  clearCellRichText,
  cloneWorkbook,
  createEmptyWorkbook,
  createQuery,
  createScript,
  inferFlashFill,
  mergeQueryTables,
  normalizeRichTextRuns,
  plainTextFromRuns,
  removeScript,
  setCellRichText,
  setCellValue,
  upsertScript,
  validateScript,
  type QueryTable,
} from '../src/index.js';

describe('Palier 3 — Rich Text runs in @cellforge/model', () => {
  it('merges adjacent identical runs, updates plain cell value, clones, and clears cleanly', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Notes' });
    const sheet = wb.sheets[0]!;

    const normalized = normalizeRichTextRuns([
      { text: 'Urgent', bold: true, color: '#DC2626' },
      { text: ' !', bold: true, color: '#DC2626' },
      { text: '', italic: true },
      { text: ' review now' },
    ]);
    expect(normalized).toEqual([
      { text: 'Urgent !', bold: true, color: '#DC2626' },
      { text: ' review now' },
    ]);
    expect(plainTextFromRuns(normalized)).toBe('Urgent ! review now');

    setCellRichText(sheet, 'A1', normalized);
    expect(sheet.cells.get('A1')?.v).toBe('Urgent ! review now');
    expect(sheet.cells.get('A1')?.richText).toHaveLength(2);

    const copy = cloneWorkbook(wb);
    copy.sheets[0]!.cells.get('A1')!.richText![0]!.text = 'Changed';
    expect(sheet.cells.get('A1')?.richText?.[0]?.text).toBe('Urgent !');

    clearCellRichText(sheet, 'A1');
    expect(sheet.cells.get('A1')?.richText).toBeUndefined();
    expect(sheet.cells.get('A1')?.v).toBe('Urgent ! review now');
  });
});

describe('Palier 3 — Flash Fill synthesis', () => {
  it('infers uppercase, initials, delimiter extraction, digits, and two-column concatenation', () => {
    expect(
      inferFlashFill(
        [{ inputs: ['alice dupont'], output: 'ALICE DUPONT' }],
        [['bob martin'], ['claire leroy']],
      ),
    ).toEqual(['BOB MARTIN', 'CLAIRE LEROY']);

    expect(
      inferFlashFill(
        [{ inputs: ['Jean-Luc Picard'], output: 'J.L.P.' }],
        [['Marie Curie']],
      ),
    ).toEqual(['M.C.']);

    expect(
      inferFlashFill(
        [{ inputs: ['alice@acme.org'], output: 'acme.org' }],
        [['bob@cellforge.dev']],
      ),
    ).toEqual(['cellforge.dev']);

    expect(
      inferFlashFill(
        [{ inputs: ['INV-2026-042'], output: '2026042' }],
        [['INV-2026-999']],
      ),
    ).toEqual(['2026999']);

    expect(
      inferFlashFill(
        [{ inputs: ['Alice', 'Dupont'], output: 'Dupont, Alice' }],
        [['Bob', 'Martin']],
      ),
    ).toEqual(['Martin, Bob']);
  });

  it('fills empty target cells on a worksheet from source columns to the left', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Contacts' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 'Prenom');
    setCellValue(sheet, 'B1', 'Nom');
    setCellValue(sheet, 'C1', 'Complet');
    setCellValue(sheet, 'A2', 'Ada');
    setCellValue(sheet, 'B2', 'Lovelace');
    setCellValue(sheet, 'C2', 'Ada Lovelace');
    setCellValue(sheet, 'A3', 'Grace');
    setCellValue(sheet, 'B3', 'Hopper');
    setCellValue(sheet, 'A4', 'Alan');
    setCellValue(sheet, 'B4', 'Turing');

    const res = applyFlashFill(sheet, { start: { row: 1, col: 2 }, end: { row: 1, col: 2 } });
    expect(res.filledCount).toBe(2);
    expect(sheet.cells.get('C3')?.v).toBe('Grace Hopper');
    expect(sheet.cells.get('C4')?.v).toBe('Alan Turing');
  });
});

describe('Palier 3 — Advanced Power Query steps (addColumn, groupBy, mergeQuery, appendQuery)', () => {
  it('evaluates calculated columns and grouped aggregations', () => {
    const sales: QueryTable = {
      columns: ['Region', 'Price', 'Qty'],
      rows: [
        ['North', 10, 3],
        ['North', 20, 2],
        ['South', 15, 4],
      ],
    };

    const result = applyQuerySteps(sales, [
      { kind: 'addColumn', name: 'Total', expression: '[Price] * [Qty]' },
      {
        kind: 'groupBy',
        groupColumns: ['Region'],
        aggregations: [
          { column: 'Total', op: 'sum', as: 'Revenue' },
          { column: 'Qty', op: 'count', as: 'Orders' },
        ],
      },
    ]);

    expect(result.columns).toEqual(['Region', 'Revenue', 'Orders']);
    expect(result.rows).toEqual([
      ['North', 70, 2],
      ['South', 60, 1],
    ]);
  });

  it('merges and appends sibling query tables and accepts html source format', () => {
    const left: QueryTable = {
      columns: ['Id', 'Name'],
      rows: [
        [1, 'Alpha'],
        [2, 'Beta'],
      ],
    };
    const right: QueryTable = {
      columns: ['Id', 'Score'],
      rows: [[1, 95]],
    };
    const extra: QueryTable = {
      columns: ['Id', 'Name'],
      rows: [[3, 'Gamma']],
    };

    const leftJoined = mergeQueryTables(left, right, { leftKey: 'Id', rightKey: 'Id', joinKind: 'left' });
    expect(leftJoined.columns).toEqual(['Id', 'Name', 'Score']);
    expect(leftJoined.rows).toEqual([
      [1, 'Alpha', 95],
      [2, 'Beta', null],
    ]);

    const innerJoined = mergeQueryTables(left, right, { leftKey: 'Id', rightKey: 'Id', joinKind: 'inner' });
    expect(innerJoined.rows).toEqual([[1, 'Alpha', 95]]);

    const appended = appendQueryTables(left, extra);
    expect(appended.rows).toHaveLength(3);

    const related = new Map<string, QueryTable>([
      ['Scores', right],
      ['More', extra],
    ]);
    const pipeline = applyQuerySteps(
      left,
      [
        { kind: 'appendQuery', otherQuery: 'More' },
        { kind: 'mergeQuery', otherQuery: 'Scores', leftKey: 'Id', rightKey: 'Id', joinKind: 'left' },
      ],
      related,
    );
    expect(pipeline.rows).toHaveLength(3);
    expect(pipeline.rows[0]).toEqual([1, 'Alpha', 95]);

    const wb = createEmptyWorkbook();
    const q = createQuery({
      name: 'WebTable',
      source: { kind: 'web', location: 'https://example.com/data.html', format: 'html' },
      steps: [],
      load: { sheet: 'Web' },
    });
    addQuery(wb, q);
    expect(wb.queries?.[0]?.source.format).toBe('html');
  });
});

describe('Palier 3 — Automation scripts CRUD', () => {
  it('creates, validates, upserts, clones, and removes workbook scripts', () => {
    const wb = createEmptyWorkbook();
    const s = createScript({ name: 'Format', code: 'cf.log("ok");', description: 'Demo' });
    expect(validateScript(s)).toEqual([]);
    upsertScript(wb, s);
    expect(wb.scripts).toHaveLength(1);

    const updated = { ...s, code: 'cf.log("v2");' };
    upsertScript(wb, updated);
    expect(wb.scripts).toHaveLength(1);
    expect(wb.scripts?.[0]?.code).toBe('cf.log("v2");');

    const copy = cloneWorkbook(wb);
    removeScript(copy, s.id);
    expect(copy.scripts).toBeUndefined();
    expect(wb.scripts).toHaveLength(1);
  });
});
