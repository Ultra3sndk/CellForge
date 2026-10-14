/**
 * Links to other workbooks: lifted from the package, written back, refreshed.
 */

import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import {
  addExternalLink,
  createEmptyWorkbook,
  createExternalLink,
  getExternalCell,
  setCellValue,
  setExternalCell,
  type WorkbookModel,
} from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import { readWorkbook } from '../src/read.js';
import { writeWorkbook } from '../src/write.js';
import {
  parseExternalLink,
  serializeExternalLink,
  serializeExternalLinkRelationships,
} from '../src/external-links.js';
import { refreshExternalLinks, resolveExternalTarget } from '../src/external-refresh.js';

function linkedWorkbook(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
  const sheet = workbook.sheets[0]!;
  const first = createExternalLink({ target: 'donnees.xlsx', sheetNames: ['Prix', 'Autre feuille'] });
  setExternalCell(first, 'Prix', 'B2', 10);
  setExternalCell(first, 'Prix', 'A1', 'Libellé & <tarif>');
  setExternalCell(first, 'Autre feuille', 'C3', true);
  setExternalCell(first, 'Autre feuille', 'D4', { error: '#REF!' });
  first.definedNames = [{ name: 'Taux', refersTo: 'Prix!$B$2', sheetId: 0 }];
  addExternalLink(workbook, first);
  addExternalLink(workbook, createExternalLink({ target: 'file:///C:/dossier/autre.xlsx', sheetNames: ['Feuil1'] }));
  setCellValue(sheet, 'A3', 5);
  sheet.cells.set('A1', { t: 'n', v: 10, f: '[1]Prix!B2*2' });
  sheet.cells.set('A2', { t: 's', v: 'x & y', f: "'[1]Autre feuille'!C3" });
  sheet.cells.set('A4', { t: 'n', v: 0, f: '[2]Feuil1!A1' });
  return workbook;
}

function archiveOf(bytes: Uint8Array): Record<string, Uint8Array> {
  return unzipSync(bytes);
}

function text(archive: Record<string, Uint8Array>, name: string): string {
  const bytes = archive[name];
  if (bytes === undefined) throw new Error(`missing part ${name}`);
  return strFromU8(bytes);
}

describe('link parts', () => {
  it('serialize and parse back to the same link', () => {
    const link = linkedWorkbook().externalLinks![0]!;
    const parsed = parseExternalLink(serializeExternalLink(link), serializeExternalLinkRelationships(link))!;
    expect(parsed.target).toBe(link.target);
    expect(parsed.sheetNames).toEqual(link.sheetNames);
    expect(parsed.cache).toEqual(link.cache);
    expect(parsed.definedNames).toEqual(link.definedNames);
  });

  it('refuse a DDE link, a second relationship and a cell they cannot read', () => {
    const link = linkedWorkbook().externalLinks![0]!;
    const xml = serializeExternalLink(link);
    const rels = serializeExternalLinkRelationships(link);
    expect(parseExternalLink(xml.replace('<externalBook', '<ddeLink/><externalBook'), rels)).toBeUndefined();
    expect(parseExternalLink(xml, rels.replace('</Relationships>', '<Relationship Id="rId2" Type="x" Target="y"/></Relationships>'))).toBeUndefined();
    expect(parseExternalLink(xml.replace('<v>10</v>', '<v>dix</v>'), rels)).toBeUndefined();
    expect(parseExternalLink(xml, rels.replace('externalLinkPath', 'oleObject'))).toBeUndefined();
  });
});

describe('writing links', () => {
  it('writes parts, relationships, content types and a numbered element', async () => {
    const archive = archiveOf(await writeWorkbook(linkedWorkbook()));
    const workbook = text(archive, 'xl/workbook.xml');
    expect(workbook).toMatch(/<\/sheets><externalReferences><externalReference r:id="cfxl1"\/><externalReference r:id="cfxl2"\/><\/externalReferences>/);
    const rels = text(archive, 'xl/_rels/workbook.xml.rels');
    expect(rels).toContain('Id="cfxl1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"');
    expect(text(archive, '[Content_Types].xml')).toContain('/xl/externalLinks/externalLink2.xml');
    expect(text(archive, 'xl/externalLinks/_rels/externalLink2.xml.rels')).toContain(
      'Target="file:///C:/dossier/autre.xlsx" TargetMode="External"',
    );
    const first = text(archive, 'xl/externalLinks/externalLink1.xml');
    expect(first).toContain('<sheetName val="Autre feuille"/>');
    expect(first).toContain('<cell r="A1" t="str"><v>Libellé &amp; &lt;tarif&gt;</v></cell>');
    expect(first).toContain('<cell r="C3" t="b"><v>1</v></cell>');
    expect(first).toContain('<cell r="D4" t="e"><v>#REF!</v></cell>');
    expect(first).toContain('<definedName name="Taux" refersTo="Prix!$B$2" sheetId="0"/>');
  });

  it('reads them back as the same links, in the same order', async () => {
    const original = linkedWorkbook();
    const { model } = await readWorkbook(await writeWorkbook(original));
    expect(model.externalLinks?.map((link) => ({ ...link, id: '', source: undefined }))).toEqual(
      original.externalLinks!.map((link) => ({ ...link, id: '', source: undefined })),
    );
    expect(model.sheets[0]!.cells.get('A1')!.f).toBe('[1]Prix!B2*2');
    // Lifted: nothing of them is carried any more, so nothing is written twice.
    expect([...model.preservedParts.keys()].filter((name) => name.includes('externalLink'))).toEqual([]);
    expect(model.preservedWorkbookElements.has('externalReferences')).toBe(false);
  });

  it('is stable: a second save writes the same link parts', async () => {
    const first = archiveOf(await writeWorkbook(linkedWorkbook()));
    const { model } = await readWorkbook(await writeWorkbook(linkedWorkbook()));
    const second = archiveOf(await writeWorkbook(model));
    for (const name of ['xl/externalLinks/externalLink1.xml', 'xl/externalLinks/externalLink2.xml']) {
      expect(text(second, name)).toBe(text(first, name));
    }
  });
});

describe('fidelity', () => {
  it('writes a lifted link back untouched while it is unchanged', async () => {
    const written = archiveOf(await writeWorkbook(linkedWorkbook()));
    // What Excel adds that we do not model: an extension list and a `vm` attribute.
    const decorated = text(written, 'xl/externalLinks/externalLink1.xml')
      .replace('</externalBook>', '<extLst><ext uri="{X}"/></extLst></externalBook>')
      .replace('<cell r="B2">', '<cell r="B2" vm="1">');
    written['xl/externalLinks/externalLink1.xml'] = strToU8(decorated);
    const { model } = await readWorkbook(zipSync(written));
    expect(model.externalLinks).toHaveLength(2);

    const unchanged = archiveOf(await writeWorkbook(model));
    expect(text(unchanged, 'xl/externalLinks/externalLink1.xml')).toBe(decorated);

    // A change regenerates the part: the cache is the model's.
    setExternalCell(model.externalLinks![0]!, 'Prix', 'B2', 11);
    const changed = archiveOf(await writeWorkbook(model));
    const regenerated = text(changed, 'xl/externalLinks/externalLink1.xml');
    expect(regenerated).not.toContain('extLst');
    expect(regenerated).toContain('<cell r="B2"><v>11</v></cell>');
    // The untouched link is still the file's own.
    expect(text(changed, 'xl/externalLinks/externalLink2.xml')).toBe(text(written, 'xl/externalLinks/externalLink2.xml'));
  });

  it('keeps every link carried when one of them cannot be lifted', async () => {
    const written = archiveOf(await writeWorkbook(linkedWorkbook()));
    written['xl/externalLinks/externalLink2.xml'] = strToU8(
      '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><oleLink r:id="rId1" progId="Excel.Sheet"/></externalLink>',
    );
    const { model } = await readWorkbook(zipSync(written));
    expect(model.externalLinks).toBeUndefined();
    expect(model.preservedParts.has('xl/externalLinks/externalLink1.xml')).toBe(true);
    expect(model.preservedParts.has('xl/externalLinks/externalLink2.xml')).toBe(true);
    expect(model.preservedWorkbookElements.get('externalReferences')?.[0]).toContain('<externalReference ');

    const rewritten = archiveOf(await writeWorkbook(model));
    expect(text(rewritten, 'xl/workbook.xml').match(/<externalReference\b/g)).toHaveLength(2);
    expect(text(rewritten, 'xl/externalLinks/externalLink2.xml')).toContain('oleLink');
  });

  it('refuses to number links twice and says so', async () => {
    const model = linkedWorkbook();
    model.preservedWorkbookElements.set('externalReferences', ['<externalReferences><externalReference r:id="rId9"/></externalReferences>']);
    model.preservedWorkbookRelationships = [
      {
        element:
          '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink9.xml"/>',
        partName: 'xl/externalLinks/externalLink9.xml',
        external: false,
      },
    ];
    model.preservedParts.set('xl/externalLinks/externalLink9.xml', strToU8('<externalLink/>'));
    // The carried element is restored by the writer; ours would be a second list.
    const report = { preserved: [], degraded: [], dropped: [], parts: [] };
    await writeWorkbook(model, { report });
    expect(report.degraded).toEqual([{ feature: 'externalLinks' }]);
  });
});

describe('resolveExternalTarget', () => {
  it('understands the forms Excel writes', () => {
    expect(resolveExternalTarget('file:///C:\\dir\\book.xlsx')).toEqual({ kind: 'path', path: 'C:\\dir\\book.xlsx' });
    expect(resolveExternalTarget('file:///Users/moi/a%20b.xlsx')).toEqual({ kind: 'path', path: '/Users/moi/a b.xlsx' });
    expect(resolveExternalTarget('https://exemple.test/x.xlsx')).toEqual({ kind: 'url', url: 'https://exemple.test/x.xlsx' });
    expect(resolveExternalTarget('/abs/x.xlsx', '/base')).toEqual({ kind: 'path', path: '/abs/x.xlsx' });
    expect(resolveExternalTarget('../data/x.xlsx', '/home/moi/docs')).toEqual({ kind: 'path', path: '/home/moi/data/x.xlsx' });
    expect(resolveExternalTarget('x.xlsx', 'C:\\Users\\moi')).toEqual({ kind: 'path', path: 'C:\\Users\\moi\\x.xlsx' });
    expect(resolveExternalTarget('x.xlsx')).toEqual({ kind: 'path', path: 'x.xlsx' });
  });
});

describe('refreshExternalLinks', () => {
  async function targetBytes(): Promise<Uint8Array> {
    const target = createEmptyWorkbook({ firstSheetName: 'Prix' });
    setCellValue(target.sheets[0]!, 'B2', 42);
    return writeWorkbook(target);
  }

  it('refreshes the links whose target is available and leaves the others alone', async () => {
    const { model } = await readWorkbook(await writeWorkbook(linkedWorkbook()));
    const asked: string[] = [];
    const outcomes = await refreshExternalLinks(model, {
      baseDirectory: '/home/moi',
      resolve: async (target, stated) => {
        asked.push(JSON.stringify(target));
        return stated === 'donnees.xlsx' ? targetBytes() : undefined;
      },
    });

    expect(asked).toEqual([
      JSON.stringify({ kind: 'path', path: '/home/moi/donnees.xlsx' }),
      JSON.stringify({ kind: 'path', path: 'C:/dossier/autre.xlsx' }),
    ]);
    expect(outcomes.map((outcome) => [outcome.number, outcome.status])).toEqual([
      [1, 'refreshed'],
      [2, 'unavailable'],
    ]);
    const link = model.externalLinks![0]!;
    expect(getExternalCell(link, 'Prix', 'B2')?.v).toBe(42);
    expect(model.sheets[0]!.cells.get('A1')).toMatchObject({ v: 10 }); // `[1]Prix!B2*2` waits for the recalculation
    expect(model.externalLinks![1]!.cache).toEqual([]);

    // And the refreshed cache is what gets written.
    const archive = archiveOf(await writeWorkbook(model));
    expect(text(archive, 'xl/externalLinks/externalLink1.xml')).toContain('<cell r="B2"><v>42</v></cell>');
  });

  it('treats a throwing resolver as unavailable and garbage as unreadable', async () => {
    const { model } = await readWorkbook(await writeWorkbook(linkedWorkbook()));
    const outcomes = await refreshExternalLinks(model, {
      resolve: (_target, stated) => {
        if (stated === 'donnees.xlsx') throw new Error('disque absent');
        return strToU8('pas un classeur');
      },
    });
    expect(outcomes.map((outcome) => outcome.status)).toEqual(['unavailable', 'unreadable']);
  });

  it('can be limited to some links', async () => {
    const { model } = await readWorkbook(await writeWorkbook(linkedWorkbook()));
    const outcomes = await refreshExternalLinks(model, { only: [2, 'inconnu'], resolve: () => undefined });
    expect(outcomes.map((outcome) => outcome.number)).toEqual([2]);
  });
});
