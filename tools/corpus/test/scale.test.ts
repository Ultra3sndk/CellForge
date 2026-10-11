/**
 * What a round trip costs.
 *
 * Every other harness asks whether a file is *right*. This one asks what it
 * costs, because the preserving layer opens the whole package — it decompresses
 * every part, including a chart or an image it will only copy back — and a layer
 * like that can turn a linear job into a quadratic one while still producing a
 * perfectly correct answer.
 *
 * The bound is deliberately loose, and the *shape* matters more than the number:
 * four times the cells must not cost twelve times the time. A machine twice as
 * slow moves every figure together, and the ratio does not move at all — which is
 * what makes this a check rather than a benchmark.
 *
 * Measured on the development machine: 80 000 cells write in about 200 ms and
 * read back in about 300 ms; 160 000 in about 360 ms and 630 ms.
 */

import { createEmptyWorkbook, setCellValue } from '@cellforge/model';
import { readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';
import { describe, expect, it } from 'vitest';

/** Rows in the smaller sheet. */
const SMALL_ROWS = 5_000;

/** Rows in the larger one, four times as many cells. */
const LARGE_ROWS = 20_000;

/** Columns in both, so only the row count changes. */
const COLUMNS = 8;

/**
 * Times a write and a read of one sheet, and checks the content came back.
 *
 * @param rows Number of rows to fill.
 * @returns The time taken, the cells written, and whether the content survived.
 */
async function timeRoundTrip(rows: number): Promise<{ ms: number; cells: number; intact: boolean }> {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Grand' });
  const sheet = workbook.sheets[0]!;
  for (let row = 1; row <= rows; row += 1) {
    for (let column = 0; column < COLUMNS; column += 1) {
      setCellValue(sheet, `${String.fromCharCode(65 + column)}${row}`, row * column);
    }
  }

  const started = Date.now();
  const written = await writeWorkbook(workbook);
  const back = (await readWorkbook(written)).model;
  const ms = Date.now() - started;

  const sheetBack = back.sheets[0]!;
  const intact =
    sheetBack.cells.size === rows * COLUMNS &&
    sheetBack.cells.get('A1')?.v === 0 &&
    sheetBack.cells.get(`H${rows}`)?.v === rows * 7 &&
    sheetBack.cells.get(`D${Math.floor(rows / 2)}`)?.v === Math.floor(rows / 2) * 3;

  return { ms, cells: rows * COLUMNS, intact };
}

describe('what a round trip costs', () => {
  it('grows with the number of cells rather than faster', async () => {
    const small = await timeRoundTrip(SMALL_ROWS);
    const large = await timeRoundTrip(LARGE_ROWS);

    // A wrong answer at speed is not a pass: the values have to survive too.
    expect(small.intact).toBe(true);
    expect(large.intact).toBe(true);
    expect(large.cells).toBe(small.cells * 4);

    // Four times the cells, at most twelve times the time; and a floor, so that a
    // very fast machine cannot turn a rounding difference into a failure.
    expect(large.ms).toBeLessThan(Math.max(2_000, small.ms * 12));
  }, 120_000);
});
