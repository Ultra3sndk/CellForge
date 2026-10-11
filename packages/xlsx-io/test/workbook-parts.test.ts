/**
 * The references that live in `workbook.xml`.
 *
 * A pivot cache, an external link, and a macro project are all named from the
 * workbook part rather than from a sheet. Copying the parts is therefore only
 * half the work: without the elements and relationships that name them, the
 * package holds parts every reader ignores. These tests hold the second half.
 *
 * Macros are the deliberate exception: carrying the project would leave a file
 * Excel either ignores or complains about, because this application writes
 * `.xlsx` and does not declare itself macro-enabled.
 */

import { strToU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { createEmptyWorkbook, setCellValue, type WorkbookModel } from '@cellforge/model';
import { readWorkbook, writeWorkbook, type CompatibilityReport } from '@cellforge/xlsx-io';

import { partOf, withEntries, withPart } from './support/archive.js';

/** A pivot cache, a pivot table, an external link, and a macro project. */
const PIVOT_CACHE = strToU8('<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>');
const PIVOT_TABLE = strToU8('<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>');
const EXTERNAL_LINK = strToU8('<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>');
const MACRO_PROJECT = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);

/** The workbook elements that name those parts. */
const EXTERNAL_REFERENCES = '<externalReferences><externalReference r:id="rId1"/></externalReferences>';
const PIVOT_CACHES = '<pivotCaches><pivotCache cacheId="1" r:id="rId2"/></pivotCaches>';

/**
 * Builds a workbook with a value.
 *
 * @returns A populated workbook.
 */
function plainWorkbook(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
  setCellValue(workbook.sheets[0]!, 'A1', 1);
  return workbook;
}

/**
 * Builds a file that holds a pivot table, an external link, and a macro project.
 *
 * @returns The content of a file a richer program would have written.
 */
async function linkedWorkbook(): Promise<Uint8Array> {
  const base = await writeWorkbook(plainWorkbook());
  const declared = withPart(base, '[Content_Types].xml', (types) =>
    types.replace(
      '</Types>',
      '<Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>' +
        '<Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/>' +
        '<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>' +
        '</Types>',
    ),
  );
  const named = withPart(declared, 'xl/workbook.xml', (workbook) =>
    workbook.replace('</workbook>', `${EXTERNAL_REFERENCES}${PIVOT_CACHES}</workbook>`),
  );
  const rels = withPart(named, 'xl/_rels/workbook.xml.rels', (relationships) =>
    relationships.replace(
      '</Relationships>',
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/>' +
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vbaProject" Target="vbaProject.bin"/>' +
        '</Relationships>',
    ),
  );
  return withEntries(rels, {
    'xl/pivotCache/pivotCacheDefinition1.xml': PIVOT_CACHE,
    'xl/pivotTables/pivotTable1.xml': PIVOT_TABLE,
    'xl/externalLinks/externalLink1.xml': EXTERNAL_LINK,
    'xl/vbaProject.bin': MACRO_PROJECT,
  });
}

/**
 * Reads a workbook element of a written archive.
 *
 * @param bytes Archive content.
 * @returns The workbook part.
 */
function workbookOf(bytes: Uint8Array): string {
  return partOf(bytes, 'xl/workbook.xml');
}

/**
 * Lists the features a report flags as lost or reduced.
 *
 * @param report Report to read.
 * @returns One identifier per finding.
 */
function flagged(report: CompatibilityReport): string[] {
  return [...report.degraded, ...report.dropped].map((finding) => finding.feature);
}

describe('a kept element whose prefixes the root declared', () => {
  it('finds them declared on the worksheet it goes back into', async () => {
    // A form control uses `xdr:col`, `xdr:row`… and Excel declares the prefix
    // once, on the worksheet root — a root this writer regenerates. Without the
    // declaration the written part is not XML at all, and openpyxl refuses the
    // whole workbook: the independent audit found it on a real file.
    const uri = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
    const base = await writeWorkbook(plainWorkbook());
    const controls = '<controls><control shapeId="1" name="Bouton"><controlPr macro="[0]!Bouton_Click">'
      + '<anchor><from><xdr:col>0</xdr:col><xdr:row>0</xdr:row></from></anchor></controlPr>'
      + '</control></controls>';
    const source = withPart(base, 'xl/worksheets/sheet1.xml', (xml) =>
      xml
        .replace(/(<worksheet\b[^>]*?)(>)/, `$1 xmlns:xdr="${uri}"$2`)
        .replace('</worksheet>', `${controls}</worksheet>`),
    );

    const { model } = await readWorkbook(source);
    expect(model.sheets[0]!.preservedSheetNamespaces).toMatchObject({ xdr: uri });

    const written = partOf(await writeWorkbook(model), 'xl/worksheets/sheet1.xml');

    expect(written).toContain(`xmlns:xdr="${uri}"`);
    expect(written.match(/xmlns:xdr=/g)).toHaveLength(1);
  });
});

describe('workbook-level references', () => {
  it('reads the elements that name the parts', async () => {
    const { model } = await readWorkbook(await linkedWorkbook());

    expect(model.preservedWorkbookElements.get('externalReferences')).toEqual([EXTERNAL_REFERENCES]);
    expect(model.preservedWorkbookElements.get('pivotCaches')).toEqual([PIVOT_CACHES]);
  });

  it('keeps the namespaces a preserved attribute needs', async () => {
    // Excel writes `xr2:uid` on `<workbookView>` for its revision tracking and
    // declares the prefix once, on the root — a root this writer regenerates.
    // Without carrying the declaration, the written part uses a prefix that is
    // declared nowhere: not a lost detail, an invalid document. The independent
    // audit found it by having openpyxl read what we wrote.
    const uri = 'http://schemas.microsoft.com/office/spreadsheetml/2015/revision2';
    const base = await writeWorkbook(plainWorkbook());
    const source = withPart(base, 'xl/workbook.xml', (xml) =>
      xml
        .replace(/(<workbook\b[^>]*?)(>)/, `$1 xmlns:xr2="${uri}"$2`)
        // A `<bookViews>` the writer does not produce of its own: it is carried
        // verbatim, which is exactly why the prefix has to be declared.
        .replace(
          '</workbook>',
          '<bookViews><workbookView xr2:uid="{00000000-0000-0000-0000-000000000001}"/></bookViews></workbook>',
        ),
    );

    const { model } = await readWorkbook(source);
    expect(model.preservedWorkbookNamespaces).toMatchObject({ xr2: uri });

    const written = partOf(await writeWorkbook(model), 'xl/workbook.xml');

    expect(written).toContain(`xmlns:xr2="${uri}"`);
    // Once is enough: a declaration repeated on the same element is a part
    // contradicting itself.
    expect(written.match(/xmlns:xr2=/g)).toHaveLength(1);
    expect(written).toContain('xr2:uid=');
  });

  it('reads the relationships that resolve them', async () => {
    const { model } = await readWorkbook(await linkedWorkbook());
    const resolved = model.preservedWorkbookRelationships?.map((entry) => entry.partName) ?? [];

    expect(resolved).toContain('xl/externalLinks/externalLink1.xml');
    expect(resolved).toContain('xl/pivotCache/pivotCacheDefinition1.xml');
    // The file named a macro project. The model records what the file said; the
    // plan is what leaves it out, because this writer does not declare itself
    // macro-enabled.
    expect(resolved).toContain('xl/vbaProject.bin');
  });

  it('restores them under ids of their own', async () => {
    const { model } = await readWorkbook(await linkedWorkbook());

    const workbook = workbookOf(await writeWorkbook(model));
    const rels = partOf(await writeWorkbook(model), 'xl/_rels/workbook.xml.rels');

    expect(workbook).toContain('<externalReference r:id="cfw1"/>');
    expect(workbook).toContain('<pivotCache cacheId="1" r:id="cfw2"/>');
    expect(rels).toContain('Id="cfw1"');
    expect(rels).toContain('Id="cfw2"');
    expect(rels).toContain('Target="pivotCache/pivotCacheDefinition1.xml"');
  });

  it('places each element where the schema declares it', async () => {
    const { model } = await readWorkbook(await linkedWorkbook());

    const workbook = workbookOf(await writeWorkbook(model));
    const sheets = workbook.indexOf('<sheets>');
    const external = workbook.indexOf('<externalReferences>');
    const calc = workbook.indexOf('<calcPr');
    const pivots = workbook.indexOf('<pivotCaches>');

    expect(external).toBeGreaterThan(sheets);
    expect(external).toBeLessThan(calc);
    // `pivotCaches` is declared after `calcPr`, not before it.
    expect(pivots).toBeGreaterThan(calc);
  });

  it('keeps the parts those references name, byte for byte', async () => {
    const { model } = await readWorkbook(await linkedWorkbook());

    const bytes = await writeWorkbook(model);
    const after = unzipSync(bytes);

    expect(after['xl/pivotCache/pivotCacheDefinition1.xml']).toEqual(PIVOT_CACHE);
    expect(after['xl/externalLinks/externalLink1.xml']).toEqual(EXTERNAL_LINK);
    expect(after['xl/pivotTables/pivotTable1.xml']).toEqual(PIVOT_TABLE);
    // A part named by the package but not typed by it is a part Excel refuses.
    expect(partOf(bytes, '[Content_Types].xml')).toContain('PartName="/xl/pivotCache/pivotCacheDefinition1.xml"');
  });

  it('reports them as preserved rather than as lost', async () => {
    const { report } = await readWorkbook(await linkedWorkbook());
    const preserved = report.preserved.map((finding) => finding.feature);

    expect(preserved).toContain('pivotTables');
    expect(preserved).toContain('externalLinks');
    expect(flagged(report)).not.toContain('pivotTables');
    expect(flagged(report)).not.toContain('externalLinks');
  });

  it('leaves the macro project out on purpose, and says so', async () => {
    const { model, report } = await readWorkbook(await linkedWorkbook());

    // The workbook would have to declare itself macro-enabled for the project to
    // mean anything, and this writer does not do that.
    expect(model.preservedParts.has('xl/vbaProject.bin')).toBe(false);
    expect(flagged(report)).toContain('macros');
    expect(unzipSync(await writeWorkbook(model))['xl/vbaProject.bin']).toBeUndefined();
    expect(workbookOf(await writeWorkbook(model))).not.toContain('cfw3');
  });

  it('drops the element when the part it names is gone', async () => {
    const { model } = await readWorkbook(await linkedWorkbook());
    model.preservedParts.delete('xl/pivotCache/pivotCacheDefinition1.xml');

    const bytes = await writeWorkbook(model);

    expect(workbookOf(bytes)).not.toContain('<pivotCaches>');
    expect(partOf(bytes, 'xl/_rels/workbook.xml.rels')).not.toContain('pivotCacheDefinition1.xml');
    // The external link is unaffected, which is the point of doing this per
    // element rather than per part.
    expect(workbookOf(bytes)).toContain('<externalReferences>');
  });

  it('plans nothing for a workbook that came from nowhere', () => {
    const workbook = createEmptyWorkbook();

    expect(workbook.preservedWorkbookElements.size).toBe(0);
    expect(workbook.preservedWorkbookRelationships).toBeUndefined();
  });

  it('survives three consecutive round trips without drift', async () => {
    let model = (await readWorkbook(await linkedWorkbook())).model;
    for (let round = 0; round < 3; round += 1) model = (await readWorkbook(await writeWorkbook(model))).model;

    const bytes = await writeWorkbook(model);
    const workbook = workbookOf(bytes);
    const rels = partOf(bytes, 'xl/_rels/workbook.xml.rels');

    expect(workbook).toContain('<pivotCache cacheId="1" r:id="cfw2"/>');
    expect(workbook).toContain('<externalReference r:id="cfw1"/>');
    expect(rels.match(/Id="cfw1"/g)).toHaveLength(1);
    expect(rels.match(/Id="cfw2"/g)).toHaveLength(1);
  });
});
