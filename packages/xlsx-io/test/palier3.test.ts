import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
  addQuery,
  createEmptyWorkbook,
  createQuery,
  createScript,
  setCellRichText,
  setCellValue,
  upsertScript,
} from '@cellforge/model';
import {
  htmlToTable,
  querySourceFor,
  readWorkbook,
  refreshQueries,
  writeWorkbook,
} from '../src/index.js';

describe('Palier 3 — OOXML 3-pass round-trip for rich text and automation scripts', () => {
  it('round-trips multi-run rich text across 3 passes with zero richText degradation', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Rich' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 'Plain');
    setCellRichText(sheet, 'B1', [
      { text: 'Alert: ', bold: true, color: '#DC2626', fontSize: 13 },
      { text: 'budget ', italic: true, underline: true },
      { text: 'closed', strike: true, fontName: 'Georgia' },
    ]);

    let bytes = await writeWorkbook(wb);
    let current = wb;
    for (let pass = 0; pass < 3; pass += 1) {
      const { model, report } = await readWorkbook(bytes);
      expect(report.degraded.map((f) => f.feature)).not.toContain('richText');
      const cell = model.sheets[0]!.cells.get('B1');
      expect(cell?.v).toBe('Alert: budget closed');
      expect(cell?.richText).toEqual([
        { text: 'Alert: ', bold: true, color: '#DC2626', fontSize: 13 },
        { text: 'budget ', italic: true, underline: true },
        { text: 'closed', strike: true, fontName: 'Georgia' },
      ]);
      current = model;
      bytes = await writeWorkbook(current);
    }

    const archive = unzipSync(bytes);
    const sstXml = strFromU8(archive['xl/sharedStrings.xml']!);
    expect(sstXml).toContain('<rPr><b/><sz val="13"/><color rgb="FFDC2626"/></rPr>');
    expect(sstXml).toContain('<rFont val="Georgia"/>');
  });

  it('round-trips workbook automation scripts in customXml while keeping foreign customXml untouched', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Auto' });
    const script = createScript({
      name: 'Totals',
      description: 'Computes totals',
      code: 'cf.setFormula("B5", "SUM(B2:B4)");',
    });
    upsertScript(wb, script);

    let bytes = await writeWorkbook(wb);
    // Inject a foreign customXml part alongside ours to verify non-interference.
    const raw = unzipSync(bytes);
    raw['customXml/item9.xml'] = strToU8('<foreign xmlns="urn:other:test">keep-me</foreign>');
    bytes = zipSync(raw);

    for (let pass = 0; pass < 3; pass += 1) {
      const { model } = await readWorkbook(bytes);
      expect(model.scripts).toHaveLength(1);
      expect(model.scripts?.[0]?.name).toBe('Totals');
      expect(model.scripts?.[0]?.code).toBe('cf.setFormula("B5", "SUM(B2:B4)");');
      expect(strFromU8(model.preservedParts.get('customXml/item9.xml')!)).toContain('keep-me');
      bytes = await writeWorkbook(model);
    }
  });
});

describe('Palier 3 — HTML table query connector & sibling merge/append refresh', () => {
  it('parses HTML tables with entity decoding and runs chained merge/append queries', async () => {
    const src = querySourceFor('https://example.com/rates.html');
    expect(src.format).toBe('html');

    const html = `
      <html><head><style>td{color:red}</style><script>const x = "<table></table>";</script></head>
      <body>
        <table>
          <tr><th>Code</th><th>Rate &amp; Fee</th></tr>
          <tr><td>USD</td><td>1.08</td></tr>
          <tr><td>GBP</td><td>0.85</td></tr>
        </table>
      </body></html>
    `;
    const table = htmlToTable(html);
    expect(table.columns).toEqual(['Code', 'Rate & Fee']);
    expect(table.rows).toEqual([
      ['USD', 1.08],
      ['GBP', 0.85],
    ]);

    const wb = createEmptyWorkbook({ firstSheetName: 'Home' });
    addQuery(
      wb,
      createQuery({
        name: 'Rates',
        source: { kind: 'web', location: 'https://example.com/rates.html', format: 'html' },
        steps: [],
        load: { sheet: 'Rates' },
      }),
    );
    addQuery(
      wb,
      createQuery({
        name: 'Orders',
        source: { kind: 'file', location: '/orders.csv', format: 'csv' },
        steps: [
          { kind: 'mergeQuery', otherQuery: 'Rates', leftKey: 'Currency', rightKey: 'Code', joinKind: 'left' },
          { kind: 'addColumn', name: 'Converted', expression: '[Amount] * [Rate & Fee]' },
        ],
        load: { sheet: 'Orders' },
      }),
    );

    const results = await refreshQueries(wb, {
      fetchText: () => html,
      readText: () => 'Order,Currency,Amount\nO1,USD,100\nO2,GBP,200\n',
    });

    expect(results.every((r) => r.status === 'refreshed')).toBe(true);
    const ordersSheet = wb.sheets.find((s) => s.name === 'Orders')!;
    expect(ordersSheet.cells.get('E1')?.v).toBe('Converted');
    expect(Number(ordersSheet.cells.get('E2')?.v)).toBeCloseTo(108, 6);
    expect(Number(ordersSheet.cells.get('E3')?.v)).toBeCloseTo(170, 6);
  });
});
