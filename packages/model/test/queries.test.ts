/**
 * Saved imports: the steps, the load into a worksheet, and the list on the workbook.
 */

import { describe, expect, it } from 'vitest';

import {
  QueryError,
  addQuery,
  applyQuerySteps,
  cloneQuery,
  cloneWorkbook,
  createEmptyWorkbook,
  createQuery,
  getQuery,
  listQueries,
  loadQueryTable,
  readLoadedTable,
  removeQuery,
  replaceQuery,
  sheetByName,
  uniqueQueryColumnNames,
  validateQuery,
  type QueryFilterOperator,
  type QueryModel,
  type QueryStepModel,
  type QueryTable,
  type QueryValue,
} from '../src/index.js';

const SALES: QueryTable = {
  columns: ['Region', 'Product', 'Qty', 'Price'],
  rows: [
    ['North', 'Coffee', 12, 3.5],
    ['South', 'Tea', 5, 2.25],
    ['North', 'Chocolate', 7, 4],
    ['East', 'Coffee', null, 3.5],
    ['South', 'coffee', 20, 3.4],
  ],
};

const run = (...steps: QueryStepModel[]): QueryTable => applyQuerySteps(SALES, steps);

function definition(overrides: Partial<QueryModel> = {}): QueryModel {
  return createQuery({
    name: 'Ventes',
    source: { kind: 'file', location: 'ventes.csv', format: 'csv' },
    steps: [],
    load: { sheet: 'Import' },
    ...overrides,
  });
}

describe('column steps', () => {
  it('selects columns in the order given', () => {
    expect(run({ kind: 'selectColumns', columns: ['Qty', 'Region'] })).toEqual({
      columns: ['Qty', 'Region'],
      rows: [[12, 'North'], [5, 'South'], [7, 'North'], [null, 'East'], [20, 'South']],
    });
  });

  it('removes columns and renames them, all at once', () => {
    expect(run({ kind: 'removeColumns', columns: ['Qty', 'Price'] }).columns).toEqual(['Region', 'Product']);
    const swapped = run({
      kind: 'renameColumns',
      renames: [
        { from: 'Region', to: 'Product' },
        { from: 'Product', to: 'Region' },
      ],
    });
    expect(swapped.columns).toEqual(['Product', 'Region', 'Qty', 'Price']);
    expect(swapped.rows[0]).toEqual(['North', 'Coffee', 12, 3.5]);
  });

  it('names the step and the columns that exist when a column is missing', () => {
    expect(() => run({ kind: 'selectColumns', columns: ['Region'] }, { kind: 'removeColumns', columns: ['Nope'] })).toThrow(
      /Step 2: there is no column "Nope" \(columns: "Region"\)/,
    );
    try {
      run({ kind: 'sortRows', column: 'Nope' });
    } catch (error) {
      expect(error).toBeInstanceOf(QueryError);
      expect((error as QueryError).step).toBe(0);
    }
  });

  it('refuses a selection that lists a column twice and a rename that collides', () => {
    expect(() => run({ kind: 'selectColumns', columns: ['Qty', 'Qty'] })).toThrow(/listed twice/);
    expect(() => run({ kind: 'renameColumns', renames: [{ from: 'Qty', to: 'Price' }] })).toThrow(/two columns would be named "Price"/);
  });
});

describe('filterRows', () => {
  const keep = (column: string, op: QueryFilterOperator, value?: QueryValue, caseSensitive?: boolean): unknown[] =>
    run({
      kind: 'filterRows',
      column,
      op,
      ...(value === undefined ? {} : { value }),
      ...(caseSensitive === undefined ? {} : { caseSensitive }),
    }).rows.map((row) => row[1]);

  it('compares numbers as numbers, even against text that is a number', () => {
    expect(keep('Qty', 'gt', 6)).toEqual(['Coffee', 'Chocolate', 'coffee']);
    expect(keep('Qty', 'ge', '7')).toEqual(['Coffee', 'Chocolate', 'coffee']);
    expect(keep('Qty', 'lt', 7)).toEqual(['Tea']);
    expect(keep('Qty', 'eq', '5')).toEqual(['Tea']);
    expect(keep('Qty', 'le', 5)).toEqual(['Tea']);
  });

  it('treats an empty cell as no number and as equal only to empty', () => {
    expect(keep('Qty', 'ne', 12)).toEqual(['Tea', 'Chocolate', 'Coffee', 'coffee']);
    expect(keep('Qty', 'isEmpty')).toEqual(['Coffee']);
    expect(keep('Qty', 'notEmpty')).toHaveLength(4);
    expect(keep('Qty', 'lt', 100)).toHaveLength(4);
  });

  it('compares text without case unless asked', () => {
    expect(keep('Product', 'eq', 'COFFEE')).toEqual(['Coffee', 'Coffee', 'coffee']);
    expect(keep('Product', 'eq', 'coffee', true)).toEqual(['coffee']);
    expect(keep('Product', 'contains', 'OC')).toEqual(['Chocolate']);
    expect(keep('Region', 'startsWith', 'no')).toEqual(['Coffee', 'Chocolate']);
    expect(keep('Product', 'endsWith', 'ea')).toEqual(['Tea']);
    expect(keep('Region', 'gt', 'M')).toEqual(['Coffee', 'Tea', 'Chocolate', 'coffee']);
  });

  it('refuses a comparison with nothing to compare to', () => {
    expect(() => run({ kind: 'filterRows', column: 'Qty', op: 'gt' })).toThrow(/needs a value/);
  });

  it('keeps eq and ge/le consistent on numeric strings', () => {
    const table: QueryTable = { columns: ['Code'], rows: [['010'], ['10']] };
    const eq = applyQuerySteps(table, [{ kind: 'filterRows', column: 'Code', op: 'eq', value: '10' }]).rows;
    const ge = applyQuerySteps(table, [{ kind: 'filterRows', column: 'Code', op: 'ge', value: '10' }]).rows;
    const le = applyQuerySteps(table, [{ kind: 'filterRows', column: 'Code', op: 'le', value: '10' }]).rows;
    expect(eq).toEqual([['10']]);
    expect(ge).toEqual([['10']]);
    expect(le).toEqual([['010'], ['10']]);
  });
});

describe('row steps', () => {
  it('sorts stably, empty cells last in both directions', () => {
    expect(run({ kind: 'sortRows', column: 'Qty' }).rows.map((row) => row[2])).toEqual([5, 7, 12, 20, null]);
    expect(run({ kind: 'sortRows', column: 'Qty', descending: true }).rows.map((row) => row[2])).toEqual([20, 12, 7, 5, null]);
    // Text: case-insensitive, ties keep their input order ('Coffee' came before 'coffee').
    expect(run({ kind: 'sortRows', column: 'Product' }).rows.map((row) => row[1])).toEqual(['Chocolate', 'Coffee', 'Coffee', 'coffee', 'Tea']);
  });

  it('keeps or skips rows', () => {
    expect(run({ kind: 'skipRows', count: 3 }).rows).toHaveLength(2);
    expect(run({ kind: 'keepRows', count: 2 }).rows.map((row) => row[0])).toEqual(['North', 'South']);
    expect(run({ kind: 'skipRows', count: 1 }, { kind: 'keepRows', count: 1 }).rows).toEqual([['South', 'Tea', 5, 2.25]]);
    expect(() => run({ kind: 'keepRows', count: -1 })).toThrow(/whole number/);
  });

  it('removes duplicates on all columns or on some', () => {
    const table: QueryTable = { columns: ['A', 'B'], rows: [[1, 'x'], [1, 'x'], [1, 'y'], [2, 'x'], [null, null], [null, null]] };
    expect(applyQuerySteps(table, [{ kind: 'removeDuplicates' }]).rows).toHaveLength(4);
    expect(applyQuerySteps(table, [{ kind: 'removeDuplicates', columns: ['A'] }]).rows).toEqual([[1, 'x'], [2, 'x'], [null, null]]);
  });
});

describe('changeType', () => {
  const table: QueryTable = { columns: ['v'], rows: [['12'], ['3,5'], [null], [true], [' 7 ']] };

  it('converts to number, leaving empty cells empty', () => {
    expect(applyQuerySteps(table, [{ kind: 'changeType', column: 'v', to: 'number' }]).rows).toEqual([[12], [3.5], [null], [1], [7]]);
  });

  it('converts to text and to boolean', () => {
    expect(applyQuerySteps({ columns: ['v'], rows: [[1.5], [true], [null]] }, [{ kind: 'changeType', column: 'v', to: 'text' }]).rows).toEqual([
      ['1.5'],
      ['TRUE'],
      [null],
    ]);
    expect(
      applyQuerySteps({ columns: ['v'], rows: [['vrai'], ['no'], [1], [0], [true]] }, [{ kind: 'changeType', column: 'v', to: 'boolean' }]).rows,
    ).toEqual([[true], [false], [true], [false], [true]]);
  });

  it('refuses non-finite numbers and ambiguous comma thousands, handles blanks and empty strings', () => {
    expect(() => applyQuerySteps({ columns: ['v'], rows: [['1'], ['abc']] }, [{ kind: 'changeType', column: 'v', to: 'number' }])).toThrow(
      /Step 1: "abc" in column "v" \(row 2\) is not a number/,
    );
    expect(() => applyQuerySteps({ columns: ['v'], rows: [['1e500']] }, [{ kind: 'changeType', column: 'v', to: 'number' }])).toThrow(
      /is not a number/,
    );
    expect(() => applyQuerySteps({ columns: ['v'], rows: [['1,000']] }, [{ kind: 'changeType', column: 'v', to: 'number' }])).toThrow(
      /is not a number/,
    );
    expect(
      applyQuerySteps({ columns: ['v'], rows: [['   '], [''], ['0,125']] }, [{ kind: 'changeType', column: 'v', to: 'number' }]).rows,
    ).toEqual([[null], [null], [0.125]]);
    expect(
      applyQuerySteps({ columns: ['v'], rows: [['   '], ['']] }, [{ kind: 'changeType', column: 'v', to: 'boolean' }]).rows,
    ).toEqual([[null], [null]]);
    expect(
      applyQuerySteps({ columns: ['v'], rows: [[''], ['   '], [null]] }, [{ kind: 'changeType', column: 'v', to: 'text' }]).rows,
    ).toEqual([[''], ['   '], [null]]);
  });
});

describe('applyQuerySteps', () => {
  it('does not modify its input and chains the steps in order', () => {
    const before = JSON.stringify(SALES);
    const result = run(
      { kind: 'filterRows', column: 'Region', op: 'eq', value: 'North' },
      { kind: 'selectColumns', columns: ['Product', 'Qty'] },
      { kind: 'renameColumns', renames: [{ from: 'Qty', to: 'Quantité' }] },
    );
    expect(result).toEqual({ columns: ['Product', 'Quantité'], rows: [['Coffee', 12], ['Chocolate', 7]] });
    expect(JSON.stringify(SALES)).toBe(before);
  });

  it('refuses a step that is not well formed instead of guessing', () => {
    expect(() => run({ kind: 'nope' } as never)).toThrow(/Step 1: unknown step "nope"/);
    expect(() => run({ kind: 'filterRows', column: 'Qty', op: 'near' as never, value: 1 })).toThrow(/unknown comparison/);
  });
});

describe('uniqueQueryColumnNames', () => {
  it('names empty columns and numbers duplicates', () => {
    expect(uniqueQueryColumnNames(['A', '', 'A', ' ', 'A'])).toEqual(['A', 'Column2', 'A.1', 'Column4', 'A.2']);
  });
});

describe('the list of queries', () => {
  it('adds, finds without regard to case, replaces and removes', () => {
    const workbook = createEmptyWorkbook();
    expect(listQueries(workbook)).toEqual([]);
    addQuery(workbook, definition());
    expect(getQuery(workbook, 'VENTES')?.name).toBe('Ventes');
    expect(() => addQuery(workbook, definition({ name: 'ventes' }))).toThrow(/already exists/);

    addQuery(workbook, definition({ name: 'Autre' }));
    replaceQuery(workbook, 'ventes', definition({ steps: [{ kind: 'keepRows', count: 1 }] }));
    expect(listQueries(workbook).map((query) => query.name)).toEqual(['Ventes', 'Autre']);
    expect(getQuery(workbook, 'Ventes')?.steps).toHaveLength(1);
    expect(() => replaceQuery(workbook, 'Ventes', definition({ name: 'Autre' }))).toThrow(/already exists/);
    expect(() => replaceQuery(workbook, 'Rien', definition())).toThrow(/no query named/);

    removeQuery(workbook, 'Autre');
    removeQuery(workbook, 'Ventes');
    expect(workbook.queries).toBeUndefined();
    expect(() => removeQuery(workbook, 'Ventes')).toThrow(QueryError);
  });

  it('keeps what the last load wrote unless the destination moved', () => {
    const workbook = createEmptyWorkbook();
    const query = addQuery(workbook, definition());
    loadQueryTable(workbook, query, SALES);
    replaceQuery(workbook, 'Ventes', definition({ steps: [{ kind: 'keepRows', count: 1 }] }));
    expect(getQuery(workbook, 'Ventes')?.loaded?.range).toBe('A1:D6');

    replaceQuery(workbook, 'Ventes', definition({ load: { sheet: 'Import', anchor: 'B2' } }));
    expect(getQuery(workbook, 'Ventes')?.loaded).toBeUndefined();

    const moved = getQuery(workbook, 'Ventes')!;
    loadQueryTable(workbook, moved, SALES);
    expect(moved.loaded?.range).toBe('B2:E7');
    replaceQuery(workbook, 'Ventes', { ...cloneQuery(moved), load: { sheet: 'Autre', anchor: 'B2' } });
    expect(getQuery(workbook, 'Ventes')?.loaded).toBeUndefined();
  });

  it('stores a copy and clones with the workbook', () => {
    const workbook = createEmptyWorkbook();
    const original = definition({ steps: [{ kind: 'selectColumns', columns: ['A'] }] });
    const stored = addQuery(workbook, original);
    (original.steps[0] as { columns: string[] }).columns.push('B');
    expect(stored.steps).toEqual([{ kind: 'selectColumns', columns: ['A'] }]);

    const clone = cloneWorkbook(workbook);
    expect(clone.queries).toEqual(workbook.queries);
    (clone.queries![0]!.steps[0] as { columns: string[] }).columns.push('C');
    expect((stored.steps[0] as { columns: string[] }).columns).toEqual(['A']);
    expect(cloneQuery(stored)).toEqual(stored);
  });
});

describe('validateQuery', () => {
  it('names what is wrong with a definition that came from a file', () => {
    const bad = {
      name: ' ',
      source: { kind: 'web', location: 'ftp://x/y.csv', format: 'xml' },
      steps: [{ kind: 'keepRows', count: 1.5 }],
      load: { sheet: 'a/b', anchor: 'ZZZZ' },
    } as unknown as QueryModel;
    const problems = validateQuery(bad);
    expect(problems.join('\n')).toMatch(/no name/);
    expect(problems.join('\n')).toMatch(/http:\/\/ or https:\/\//);
    expect(problems.join('\n')).toMatch(/neither CSV nor JSON/);
    expect(problems.join('\n')).toMatch(/Step 1/);
    expect(problems.join('\n')).toMatch(/valid worksheet name/);
    expect(problems.join('\n')).toMatch(/anchor/);
    expect(() => createQuery({ name: 'x', source: bad.source })).toThrow(QueryError);

    // Malformed null/non-string JSON fields never crash validation.
    const malformed = {
      name: 'Bad',
      source: { kind: 'web', location: '  https://example.com/data.csv  ', format: 'csv', delimiter: null },
      steps: [{ kind: 'renameColumns', renames: [null] }],
      load: { sheet: 'Import', anchor: 123 },
    } as unknown as QueryModel;
    const malformedProblems = validateQuery(malformed);
    expect(malformedProblems.join('\n')).toMatch(/delimiter/);
    expect(malformedProblems.join('\n')).toMatch(/Step 1/);
    expect(malformedProblems.join('\n')).toMatch(/anchor/);
    expect(malformedProblems.join('\n')).not.toMatch(/http:\/\//);
  });

  it('defaults the destination to a sheet named like the query', () => {
    const query = createQuery({ name: 'Ventes 2026', source: { kind: 'file', location: 'a.csv', format: 'csv' } });
    expect(query.load).toEqual({ sheet: 'Ventes 2026' });
    expect(validateQuery(query)).toEqual([]);
  });
});

describe('loadQueryTable', () => {
  it('creates the destination sheet and writes header and rows with their types', () => {
    const workbook = createEmptyWorkbook();
    const query = addQuery(workbook, definition({ load: { sheet: 'Import', anchor: 'B2' } }));
    const loaded = loadQueryTable(workbook, query, SALES, { refreshedAt: '2026-01-01T00:00:00Z' });

    expect(loaded).toEqual({ sheet: 'Import', range: 'B2:E7', refreshedAt: '2026-01-01T00:00:00Z' });
    expect(query.loaded).toEqual(loaded);
    const sheet = sheetByName(workbook, 'Import')!;
    expect(sheet.cells.get('B2')).toEqual({ t: 's', v: 'Region' });
    expect(sheet.cells.get('D3')).toEqual({ t: 'n', v: 12 });
    expect(sheet.cells.has('D6')).toBe(false); // the empty quantity stays an empty cell
    expect(sheet.cells.get('E7')).toEqual({ t: 'n', v: 3.4 });
    expect(readLoadedTable(workbook, query)).toEqual(SALES);
  });

  it('can leave the header out, and clears everything when reloading 0 rows without header', () => {
    const workbook = createEmptyWorkbook();
    const query = addQuery(workbook, definition({ load: { sheet: 'Import', header: false } }));
    expect(loadQueryTable(workbook, query, SALES).range).toBe('A1:D5');
    expect(sheetByName(workbook, 'Import')!.cells.get('A1')).toEqual({ t: 's', v: 'North' });
    expect(readLoadedTable(workbook, query)?.columns).toEqual(['Column1', 'Column2', 'Column3', 'Column4']);

    const empty = loadQueryTable(workbook, query, { columns: SALES.columns, rows: [] });
    expect(empty.range).toBe('');
    expect(sheetByName(workbook, 'Import')!.cells.size).toBe(0);
    expect(readLoadedTable(workbook, query)).toEqual({ columns: [], rows: [] });
  });

  it('clears what the previous load wrote and no more, and keeps styles it overwrites', () => {
    const workbook = createEmptyWorkbook();
    const query = addQuery(workbook, definition());
    loadQueryTable(workbook, query, SALES);
    const sheet = sheetByName(workbook, 'Import')!;
    sheet.cells.set('A2', { t: 's', v: 'North', s: 3 });
    sheet.cells.set('H1', { t: 's', v: 'mine' }); // outside the result: not the query's
    sheet.cells.set('D8', { t: 'n', v: 99 }); // just below it: not the query's either

    loadQueryTable(workbook, query, { columns: ['Region'], rows: [['West']] });

    expect(query.loaded?.range).toBe('A1:A2');
    expect(sheet.cells.get('A2')).toEqual({ t: 's', v: 'West', s: 3 });
    expect([...sheet.cells.keys()].sort()).toEqual(['A1', 'A2', 'D8', 'H1']);
  });

  it('keeps the style of a cell that becomes empty', () => {
    const workbook = createEmptyWorkbook();
    const query = addQuery(workbook, definition());
    loadQueryTable(workbook, query, { columns: ['A'], rows: [['x']] });
    const sheet = sheetByName(workbook, 'Import')!;
    sheet.cells.set('A2', { t: 's', v: 'x', s: 5 });
    loadQueryTable(workbook, query, { columns: ['A'], rows: [[null]] });
    expect(sheet.cells.get('A2')).toEqual({ t: 'z', s: 5 });
  });

  it('refuses an empty result and a result that cannot fit', () => {
    const workbook = createEmptyWorkbook();
    const query = addQuery(workbook, definition({ load: { sheet: 'Import', anchor: 'XFD1048576' } }));
    expect(() => loadQueryTable(workbook, query, { columns: [], rows: [] })).toThrow(/no columns/);
    expect(() => loadQueryTable(workbook, query, { columns: ['A'], rows: [['x']] })).toThrow(/does not fit/);
    expect(sheetByName(workbook, 'Import')).toBeUndefined();
  });
});
