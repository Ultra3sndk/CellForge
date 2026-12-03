/**
 * Saved imports: reading CSV and JSON into tables, running steps, loading a
 * result into a worksheet, the web fetcher, and the definition's trip through a
 * file. The data is the small local fixtures next to this test.
 */

import { createServer, type Server } from 'node:http';
import { readFileSync } from 'node:fs';
import type { AddressInfo } from 'node:net';
import { fileURLToPath } from 'node:url';

import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import {
  addQuery,
  createEmptyWorkbook,
  createQuery,
  getQuery,
  sheetByName,
  type QueryModel,
  type WorkbookModel,
} from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import { csvToTable } from '../src/csv.js';
import { parseQueries, serializeQueries } from '../src/queries.js';
import {
  createWebFetcher,
  jsonToTable,
  querySourceFor,
  refreshQueries,
  refreshQuery,
  runQuery,
  type QueryHost,
} from '../src/query-source.js';
import { readWorkbook } from '../src/read.js';
import { writeWorkbook } from '../src/write.js';

const fixture = (name: string): string => readFileSync(fileURLToPath(new URL(`./fixtures/queries/${name}`, import.meta.url)), 'utf8');

/** A host that serves the fixtures by file name, the way the application would serve a path. */
const fixtureHost: QueryHost = {
  readText: (location) => {
    const name = location.split('/').pop()!;
    return fixture(name);
  },
};

describe('csvToTable', () => {
  it('types the fields, detects the delimiter and reads decimal commas', () => {
    const table = csvToTable(fixture('ventes.csv'));
    expect(table.columns).toEqual(['Région', 'Produit', 'Quantité', 'Prix', 'Actif']);
    expect(table.rows[0]).toEqual(['Nord', 'Café', 12, 3.5, true]);
    expect(table.rows[1]).toEqual(['Sud', 'Thé', 5, 2.25, false]);
    expect(table.rows[3]).toEqual(['Est', 'Café', null, 3.5, true]);
    expect(table.rows).toHaveLength(5);
  });

  it('pads short records, names unnamed and repeated columns, drops blank lines', () => {
    const table = csvToTable('a,a,\n1,2,3\n\n4\n');
    expect(table.columns).toEqual(['a', 'a.1', 'Column3']);
    expect(table.rows).toEqual([[1, 2, 3], [4, null, null]]);
  });

  it('can treat the first record as data and honours a delimiter override', () => {
    expect(csvToTable('1|2\n3|4', { headers: false, delimiter: '|' })).toEqual({
      columns: ['Column1', 'Column2'],
      rows: [[1, 2], [3, 4]],
    });
    expect(csvToTable('')).toEqual({ columns: [], rows: [] });
  });
});

describe('jsonToTable', () => {
  it('uses the only list of a document, flattens records and keeps arrays as text', () => {
    const table = jsonToTable(fixture('commandes.json'));
    expect(table.columns).toEqual(['id', 'client.name', 'client.city', 'amount', 'paid', 'tags', 'note']);
    expect(table.rows[0]).toEqual([1, 'Alice', 'Lyon', 120.5, true, '["a","b"]', null]);
    expect(table.rows[2]).toEqual([3, 'Chloé', 'Lyon', 45.25, true, null, 'à rappeler']);
    expect(table.rows[3]).toEqual([4, 'Dan', 'Lille', null, false, null, null]);
  });

  it('reads JSON Lines and skips blank lines', () => {
    expect(jsonToTable(fixture('mesures.ndjson'))).toEqual({
      columns: ['sensor', 'value'],
      rows: [['a', 1.5], ['b', 2], ['a', 3.25]],
    });
  });

  it('follows a path and reads arrays of arrays, the first naming the columns', () => {
    const text = fixture('grille.json');
    // No list at the top: the document is one record, nested parts flattened.
    expect(jsonToTable(text).columns).toEqual(['meta.rows', 'data.items', 'data.other']);
    expect(() => jsonToTable('{"a":[1],"b":[2]}')).toThrow(/several lists \(a, b\); state which one with a path/);
    expect(jsonToTable(text, { path: 'data.items' })).toEqual({ columns: ['id', 'label'], rows: [[1, 'un'], [2, 'deux']] });
    expect(jsonToTable(text, { path: '$.data.items', headers: false }).rows).toHaveLength(3);
    expect(jsonToTable(text, { path: 'data.items[1]' })).toEqual({ columns: ['Value'], rows: [[1], ['un']] });
    expect(jsonToTable(text, { path: 'data.other' })).toEqual({ columns: ['Value'], rows: [[1]] });
  });

  it('takes a lone object as one row and a list of plain values as one column', () => {
    expect(jsonToTable('{"a":1,"b":{"c":2}}')).toEqual({ columns: ['a', 'b.c'], rows: [[1, 2]] });
    expect(jsonToTable('[1,"x",null]')).toEqual({ columns: ['Value'], rows: [[1], ['x'], [null]] });
    expect(jsonToTable('[]')).toEqual({ columns: [], rows: [] });
    expect(jsonToTable('\uFEFF[{"a":1}]').rows).toEqual([[1]]);
  });

  it('refuses what is not JSON, a path that leads nowhere and a mixed list', () => {
    expect(() => jsonToTable('not json')).toThrow(/not valid JSON/);
    expect(() => jsonToTable('{"a":[1]}', { path: 'b' })).toThrow(/has no "b"/);
    expect(() => jsonToTable('{"a":[1]}', { path: 'a[3]' })).toThrow(/no element \[3\]/);
    expect(() => jsonToTable('[{"a":1},[2]]')).toThrow(/mixes/);
  });

  it('is not fooled by a key named like a prototype member', () => {
    const table = jsonToTable('[{"__proto__":1,"constructor":2}]');
    expect(table.columns).toEqual(['__proto__', 'constructor']);
    expect(table.rows).toEqual([[1, 2]]);
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();
  });
});

describe('querySourceFor', () => {
  it('tells a file from a web page and guesses the format from the extension', () => {
    expect(querySourceFor('C:\\données\\ventes.csv')).toEqual({ kind: 'file', location: 'C:\\données\\ventes.csv', format: 'csv' });
    expect(querySourceFor('https://exemple.test/api/items.json?page=2')).toEqual({
      kind: 'web',
      location: 'https://exemple.test/api/items.json?page=2',
      format: 'json',
    });
    expect(querySourceFor('mesures.ndjson').format).toBe('json');
    expect(querySourceFor('https://exemple.test/export', { format: 'csv', delimiter: ';' })).toMatchObject({ kind: 'web', format: 'csv', delimiter: ';' });
    expect(() => querySourceFor('https://exemple.test/export')).toThrow(/state the format/);
  });
});

describe('running a query', () => {
  const sales = (steps: QueryModel['steps'] = []): QueryModel =>
    createQuery({ name: 'Ventes', source: querySourceFor('ventes.csv'), steps, load: { sheet: 'Import' } });

  it('reads the source and applies the steps', async () => {
    const table = await runQuery(
      sales([
        { kind: 'filterRows', column: 'Région', op: 'eq', value: 'nord' },
        { kind: 'selectColumns', columns: ['Produit', 'Quantité'] },
        { kind: 'renameColumns', renames: [{ from: 'Quantité', to: 'Qté' }] },
        { kind: 'sortRows', column: 'Qté', descending: true },
      ]),
      fixtureHost,
    );
    expect(table).toEqual({ columns: ['Produit', 'Qté'], rows: [['Café', 12], ['Chocolat', 7]] });
  });

  it('runs a JSON query with a path', async () => {
    const query = createQuery({
      name: 'Commandes',
      source: querySourceFor('commandes.json', { path: 'orders' }),
      steps: [
        { kind: 'filterRows', column: 'paid', op: 'eq', value: true },
        { kind: 'selectColumns', columns: ['client.name', 'amount'] },
      ],
    });
    expect((await runQuery(query, fixtureHost)).rows).toEqual([['Alice', 120.5], ['Chloé', 45.25]]);
  });

  it('says so when the host cannot read, rather than guessing', async () => {
    await expect(runQuery(sales(), {})).rejects.toThrow(/cannot read local files/);
    const web = createQuery({ name: 'W', source: querySourceFor('https://exemple.test/a.csv') });
    await expect(runQuery(web, { readText: () => '' })).rejects.toThrow(/cannot fetch web pages/);
    await expect(runQuery(sales(), { readText: () => Promise.reject(new Error('disque absent')) })).rejects.toThrow(
      /Cannot read "ventes.csv": disque absent/,
    );
  });
});

describe('refreshing', () => {
  function workbookWith(...queries: QueryModel[]): WorkbookModel {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Résumé' });
    for (const query of queries) addQuery(workbook, query);
    return workbook;
  }

  const sales = createQuery({
    name: 'Ventes',
    source: querySourceFor('ventes.csv'),
    steps: [{ kind: 'selectColumns', columns: ['Région', 'Quantité'] }, { kind: 'filterRows', column: 'Quantité', op: 'gt', value: 6 }],
    load: { sheet: 'Import', anchor: 'B2' },
  });

  it('loads the result into its sheet and says where', async () => {
    const workbook = workbookWith(sales);
    const result = await refreshQuery(workbook, 'ventes', fixtureHost, { refreshedAt: '2026-02-03T04:05:06Z' });
    expect(result).toEqual({ name: 'Ventes', status: 'refreshed', rows: 3, columns: 2, range: 'Import!B2:C5' });
    const sheet = sheetByName(workbook, 'Import')!;
    expect(sheet.cells.get('B2')).toEqual({ t: 's', v: 'Région' });
    expect(sheet.cells.get('C3')).toEqual({ t: 'n', v: 12 });
    expect(getQuery(workbook, 'Ventes')?.loaded).toEqual({ sheet: 'Import', range: 'B2:C5', refreshedAt: '2026-02-03T04:05:06Z' });
  });

  it('leaves the sheet untouched when anything fails', async () => {
    const workbook = workbookWith(sales);
    await refreshQuery(workbook, 'Ventes', fixtureHost);
    const before = JSON.stringify([...sheetByName(workbook, 'Import')!.cells]);
    const loadedBefore = JSON.stringify(getQuery(workbook, 'Ventes')!.loaded);

    const unreadable = await refreshQuery(workbook, 'Ventes', { readText: () => { throw new Error('verrouillé'); } });
    expect(unreadable).toMatchObject({ status: 'failed', rows: 0, error: expect.stringContaining('verrouillé') });

    const badStep = createQuery({
      name: 'Cassée',
      source: querySourceFor('ventes.csv'),
      steps: [{ kind: 'changeType', column: 'Produit', to: 'number' }],
      load: { sheet: 'Import', anchor: 'B2' },
    });
    addQuery(workbook, badStep);
    const failed = await refreshQuery(workbook, 'Cassée', fixtureHost);
    expect(failed.status).toBe('failed');
    expect(failed.error).toMatch(/Step 1: "Café" in column "Produit" \(row 1\) is not a number/);
    expect(getQuery(workbook, 'Cassée')?.loaded).toBeUndefined();

    expect(JSON.stringify([...sheetByName(workbook, 'Import')!.cells])).toBe(before);
    expect(JSON.stringify(getQuery(workbook, 'Ventes')!.loaded)).toBe(loadedBefore);
    expect((await refreshQuery(workbook, 'Rien', fixtureHost)).error).toMatch(/no query named/);
  });

  it('shrinks the result away when the source has fewer rows now', async () => {
    const workbook = workbookWith(sales);
    await refreshQuery(workbook, 'Ventes', fixtureHost);
    const smaller: QueryHost = { readText: () => 'Région;Quantité\nNord;100\n' };
    expect((await refreshQuery(workbook, 'Ventes', smaller)).range).toBe('Import!B2:C3');
    const sheet = sheetByName(workbook, 'Import')!;
    expect([...sheet.cells.keys()].sort()).toEqual(['B2', 'B3', 'C2', 'C3']);
  });

  it('refreshes every query, or the ones named', async () => {
    const workbook = workbookWith(
      sales,
      createQuery({ name: 'Commandes', source: querySourceFor('commandes.json'), load: { sheet: 'Commandes' } }),
    );
    const all = await refreshQueries(workbook, fixtureHost);
    expect(all.map((result) => [result.name, result.status, result.rows])).toEqual([['Ventes', 'refreshed', 3], ['Commandes', 'refreshed', 4]]);
    expect(sheetByName(workbook, 'Commandes')!.cells.get('B2')).toEqual({ t: 's', v: 'Alice' });
    const some = await refreshQueries(workbook, fixtureHost, { only: ['COMMANDES'] });
    expect(some.map((result) => result.name)).toEqual(['Commandes']);
  });
});

describe('web fetching', () => {
  async function serve(handler: Parameters<typeof createServer>[1]): Promise<{ url: string; close: () => Promise<void> }> {
    const server: Server = createServer(handler);
    await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
    const { port } = server.address() as AddressInfo;
    return { url: `http://127.0.0.1:${port}`, close: () => new Promise((resolve) => server.close(() => resolve())) };
  }

  it('fetches a local server and loads it like a file', async () => {
    const served: string[] = [];
    const site = await serve((request, response) => {
      served.push(`${request.url}|${request.headers.accept}`);
      if (request.url === '/orders.json') {
        response.setHeader('content-type', 'application/json');
        response.end(fixture('commandes.json'));
      } else if (request.url === '/missing') {
        response.statusCode = 404;
        response.end('nope');
      } else {
        response.end('');
      }
    });
    try {
      const host: QueryHost = { fetchText: createWebFetcher({ allowPrivateHosts: true }) };
      const workbook = createEmptyWorkbook();
      addQuery(
        workbook,
        createQuery({
          name: 'Web',
          source: querySourceFor(`${site.url}/orders.json`),
          steps: [{ kind: 'selectColumns', columns: ['id', 'client.city'] }, { kind: 'removeDuplicates', columns: ['client.city'] }],
          load: { sheet: 'Web' },
        }),
      );
      const result = await refreshQuery(workbook, 'Web', host);
      expect(result).toMatchObject({ status: 'refreshed', rows: 3, range: 'Web!A1:B4' });
      expect(sheetByName(workbook, 'Web')!.cells.get('B3')).toEqual({ t: 's', v: 'Nantes' });
      expect(served[0]).toContain('/orders.json|');

      await expect(createWebFetcher({ allowPrivateHosts: true })(`${site.url}/missing`)).rejects.toThrow(/answered 404/);
    } finally {
      await site.close();
    }
  });

  it('refuses other schemes, credentials, private hosts, and bodies over the limit, and times out', async () => {
    const fetcher = createWebFetcher();
    await expect(fetcher('file:///etc/passwd')).rejects.toThrow(/only http and https/);
    await expect(fetcher('ftp://exemple.test/a.csv')).rejects.toThrow(/only http and https/);
    await expect(fetcher('http://user:pw@exemple.test/')).rejects.toThrow(/user name or password/);
    await expect(fetcher('pas une adresse')).rejects.toThrow(/not a valid address/);
    await expect(fetcher('http://127.0.0.1/data.csv')).rejects.toThrow(/private or local/);
    await expect(fetcher('http://localhost/data.csv')).rejects.toThrow(/private or local/);
    await expect(fetcher('http://169.254.169.254/latest/meta-data/')).rejects.toThrow(/private or local/);
    await expect(fetcher('http://[::1]/data.csv')).rejects.toThrow(/private or local/);
    await expect(fetcher('http://[::ffff:127.0.0.1]/data.csv')).rejects.toThrow(/private or local/);
    await expect(
      createWebFetcher({
        fetch: (async () =>
          new Response(null, { status: 302, headers: { location: 'http://127.0.0.1/secret' } })) as unknown as typeof fetch,
      })('https://exemple.test/redirect'),
    ).rejects.toThrow(/private or local/);

    const site = await serve((_request, response) => {
      response.write('x'.repeat(5000));
      response.write('y'.repeat(5000));
      response.end();
    });
    try {
      await expect(createWebFetcher({ allowPrivateHosts: true, maxCharacters: 6000 })(site.url)).rejects.toThrow(
        /larger than the limit/,
      );
      expect((await createWebFetcher({ allowPrivateHosts: true, maxCharacters: 20_000 })(site.url)).length).toBe(10_000);
    } finally {
      await site.close();
    }

    const slow = await serve(() => {
      // Never answers.
    });
    try {
      await expect(createWebFetcher({ allowPrivateHosts: true, timeoutMs: 50 })(slow.url)).rejects.toThrow(/timed out/);
    } finally {
      slow.close().catch(() => undefined);
    }
  });

  it('uses the fetch it is given', async () => {
    const calls: string[] = [];
    const fetcher = createWebFetcher({
      fetch: ((input: string) => {
        calls.push(input);
        return Promise.resolve(new Response('a,b\n1,2\n'));
      }) as unknown as typeof fetch,
    });
    expect(await fetcher('https://exemple.test/data.csv')).toBe('a,b\n1,2\n');
    expect(calls).toEqual(['https://exemple.test/data.csv']);
  });
});

describe('the definition in the file', () => {
  const query = createQuery({
    name: 'Ventes « été » & <co>',
    source: querySourceFor('C:\\données\\ventes.csv', { delimiter: ';' }),
    steps: [
      { kind: 'filterRows', column: 'Région', op: 'eq', value: 'Nord & <Sud>' },
      { kind: 'renameColumns', renames: [{ from: 'Prix', to: 'Prix "net"' }] },
    ],
    load: { sheet: 'Import', anchor: 'B2' },
  });

  it('serializes and parses back exactly', () => {
    const xml = serializeQueries([query]);
    expect(xml).toContain('xmlns="urn:cellforge:queries:1"');
    expect(parseQueries(xml)).toEqual([query]);
    expect(parseQueries('<other xmlns="urn:cellforge:queries:1">[]</other>')).toBeUndefined();
    expect(parseQueries(xml.replace('urn:cellforge:queries:1', 'urn:autre'))).toBeUndefined();
    expect(parseQueries(xml.replace('"kind":"file"', '"kind":"ftp"'))).toBeUndefined();
    expect(parseQueries(xml.replace(/>\[.*\]</, '>not json<'))).toBeUndefined();
    expect(parseQueries(serializeQueries([query, query]))).toBeUndefined(); // two queries, one name
  });

  async function savedWorkbook(): Promise<{ model: WorkbookModel; bytes: Uint8Array }> {
    const model = createEmptyWorkbook({ firstSheetName: 'Résumé' });
    addQuery(model, query);
    addQuery(model, createQuery({ name: 'Commandes', source: querySourceFor('commandes.json'), load: { sheet: 'Commandes' } }));
    await refreshQuery(model, 'Commandes', fixtureHost, { refreshedAt: '2026-02-03T04:05:06Z' });
    return { model, bytes: await writeWorkbook(model) };
  }

  it('writes a custom XML part that Excel can ignore, with its properties and relationships', async () => {
    const { bytes } = await savedWorkbook();
    const files = unzipSync(bytes);
    expect(Object.keys(files)).toEqual(expect.arrayContaining([
      'customXml/item1.xml',
      'customXml/itemProps1.xml',
      'customXml/_rels/item1.xml.rels',
    ]));
    const types = strFromU8(files['[Content_Types].xml']!);
    expect(types).toContain('PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"');
    expect(types).toMatch(/<Default Extension="xml"/);
    expect(strFromU8(files['xl/_rels/workbook.xml.rels']!)).toMatch(
      /Type="http:\/\/schemas.openxmlformats.org\/officeDocument\/2006\/relationships\/customXml" Target="..\/customXml\/item1.xml"/,
    );
    expect(strFromU8(files['customXml/_rels/item1.xml.rels']!)).toContain('Target="itemProps1.xml"');
    expect(strFromU8(files['customXml/itemProps1.xml']!)).toContain('ds:uri="urn:cellforge:queries:1"');
  });

  it('reads it back with what the last refresh wrote, and is stable over another trip', async () => {
    const { model, bytes } = await savedWorkbook();
    const read = await readWorkbook(bytes);
    expect(read.model.queries).toEqual(model.queries);
    expect(getQuery(read.model, 'Commandes')?.loaded).toEqual({ sheet: 'Commandes', range: 'A1:G5', refreshedAt: '2026-02-03T04:05:06Z' });
    expect(sheetByName(read.model, 'Commandes')!.cells.get('B3')?.v).toBe('Bob');

    // Lifted into the model, so no longer carried: nothing is written twice.
    expect([...read.model.preservedParts.keys()].filter((name) => name.startsWith('customXml/'))).toEqual([]);
    expect((read.model.preservedWorkbookRelationships ?? []).filter((entry) => entry.element.includes('customXml'))).toEqual([]);

    const again = unzipSync(await writeWorkbook(read.model));
    expect(Object.keys(again).filter((name) => name.startsWith('customXml/')).sort()).toEqual([
      'customXml/_rels/item1.xml.rels',
      'customXml/item1.xml',
      'customXml/itemProps1.xml',
    ]);
    expect((await readWorkbook(zipSync(again))).model.queries).toEqual(model.queries);
  });

  it('keeps Excel’s own Power Query part untouched beside it', async () => {
    const { bytes } = await savedWorkbook();
    const files = unzipSync(bytes);
    // Put an Excel-style DataMashup where Excel puts it, as item1, and let the file be read as Excel's.
    const mashup = '<?xml version="1.0" encoding="UTF-8"?><DataMashup xmlns="http://schemas.microsoft.com/DataMashup">UEsDBBQAAAAIAA==</DataMashup>';
    const ours = strFromU8(files['customXml/item1.xml']!);
    files['customXml/item1.xml'] = strToU8(mashup);
    files['customXml/item2.xml'] = strToU8(ours);
    files['customXml/_rels/item2.xml.rels'] = files['customXml/_rels/item1.xml.rels']!;
    files['customXml/itemProps2.xml'] = files['customXml/itemProps1.xml']!;
    files['customXml/_rels/item2.xml.rels'] = strToU8(strFromU8(files['customXml/_rels/item1.xml.rels']!).replace('itemProps1', 'itemProps2'));
    files['xl/_rels/workbook.xml.rels'] = strToU8(
      strFromU8(files['xl/_rels/workbook.xml.rels']!).replace(
        '</Relationships>',
        '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item2.xml"/></Relationships>',
      ),
    );
    files['[Content_Types].xml'] = strToU8(
      strFromU8(files['[Content_Types].xml']!).replace(
        '</Types>',
        '<Override PartName="/customXml/itemProps2.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/></Types>',
      ),
    );

    const read = await readWorkbook(zipSync(files));
    // Ours (item2) is lifted; the DataMashup is carried, as it always was.
    expect(read.model.queries?.map((entry) => entry.name)).toEqual([query.name, 'Commandes']);
    expect([...read.model.preservedParts.keys()].filter((name) => name.startsWith('customXml/')).sort()).toContain('customXml/item1.xml');
    expect([...read.model.preservedParts.keys()]).not.toContain('customXml/item2.xml');

    const written = unzipSync(await writeWorkbook(read.model));
    expect(strFromU8(written['customXml/item1.xml']!)).toBe(mashup);
    const queryPart = Object.entries(written).find(([name, data]) => /^customXml\/item\d+\.xml$/.test(name) && strFromU8(data).includes('urn:cellforge:queries:1'));
    expect(queryPart).toBeDefined();
    expect(queryPart![0]).not.toBe('customXml/item1.xml');
    expect(parseQueries(strFromU8(queryPart![1]))?.map((entry) => entry.name)).toEqual([query.name, 'Commandes']);
  });

  it('leaves a part with our namespace but a broken definition carried, not lifted', async () => {
    const { bytes } = await savedWorkbook();
    const files = unzipSync(bytes);
    files['customXml/item1.xml'] = strToU8(strFromU8(files['customXml/item1.xml']!).replace('"kind":"file"', '"kind":"ftp"'));
    const read = await readWorkbook(zipSync(files));
    expect(read.model.queries).toBeUndefined();
    expect([...read.model.preservedParts.keys()]).toContain('customXml/item1.xml');
  });
});
