/**
 * Fidelity of the package itself.
 *
 * The writer builds a workbook out of the model, which knows about cells, styles,
 * and layout — and nothing about charts, images, pivot caches, or macros. A save
 * that regenerates the package from the model therefore deletes everything else
 * in the file. The hybrid layer copies those entries byte for byte instead, and
 * declares them in the package's content types, because a part Excel cannot type
 * is a part Excel refuses.
 *
 * The fixtures are built by putting entries into a written file: the writer
 * cannot produce a chart, which is exactly why they have to be carried.
 */

import { strFromU8, strToU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { cloneWorkbook, createEmptyWorkbook, setCellValue, type WorkbookModel } from '@cellforge/model';
import { readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';

import { partOf, withEntries, withPart } from './support/archive.js';

/** A chart as a package holds one, kept short but structurally plausible. */
const CHART = strToU8(
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>',
);

/** An image, which is binary and must come back bit for bit. */
const IMAGE = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0xff, 0x10, 0x7f]);

/** A theme with a colour the synthetic one does not carry. */
const THEME = strToU8(
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Original"/>',
);

/** Entries a file holds and the writer cannot produce. */
const UNKNOWN_ENTRIES: Record<string, Uint8Array> = {
  'xl/charts/chart1.xml': CHART,
  'xl/media/image1.png': IMAGE,
  'xl/pivotCache/pivotCacheDefinition1.xml': strToU8('<pivotCacheDefinition/>'),
  'xl/drawings/drawing1.xml': strToU8('<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>'),
  'xl/theme/theme1.xml': THEME,
};

/**
 * Builds a workbook with a value and one unknown entry of each kind.
 *
 * @returns A populated workbook.
 */
function plainWorkbook(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
  setCellValue(workbook.sheets[0]!, 'A1', 'titre');
  return workbook;
}

/**
 * Puts the unknown entries, and the content types that declare them, into a
 * written file.
 *
 * @returns The content of a file a richer program would have written.
 */
async function richFile(): Promise<Uint8Array> {
  const base = await writeWorkbook(plainWorkbook());
  const declared = withPart(base, '[Content_Types].xml', (types) =>
    types.replace(
      '</Types>',
      '<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>' +
        '<Override PartName="/xl/media/image1.png" ContentType="image/png"/></Types>',
    ),
  );
  return withEntries(declared, UNKNOWN_ENTRIES);
}

describe('preserving the package', () => {
  it('reads every entry the writer cannot produce', async () => {
    const { model } = await readWorkbook(await richFile());

    for (const name of Object.keys(UNKNOWN_ENTRIES)) {
      expect(model.preservedParts.get(name)).toEqual(UNKNOWN_ENTRIES[name]);
    }
  });

  it('leaves the entries the writer produces out of the plan', async () => {
    const { model } = await readWorkbook(await richFile());

    for (const name of [
      '[Content_Types].xml',
      'xl/workbook.xml',
      'xl/styles.xml',
      'xl/sharedStrings.xml',
      'xl/worksheets/sheet1.xml',
      'docProps/app.xml',
      'xl/metadata.xml',
    ]) {
      expect(model.preservedParts.has(name)).toBe(false);
    }
  });

  it('copies them back byte for byte', async () => {
    const { model } = await readWorkbook(await richFile());

    const after = unzipSync(await writeWorkbook(model));

    for (const [name, content] of Object.entries(UNKNOWN_ENTRIES)) {
      expect(after[name]).toEqual(content);
    }
  });

  it('keeps the document properties the file stated', async () => {
    // The library writes title, subject, and keywords and drops the rest, so a
    // creator, a description, and a last modifier disappeared from every file
    // that was saved. The file's own part is copied instead, and it is the
    // faithful one — the model never carried those fields to begin with.
    const core = strToU8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"' +
        ' xmlns:dc="http://purl.org/dc/elements/1.1/">' +
        '<dc:title>Budget</dc:title><dc:creator>Kenny</dc:creator>' +
        '<dc:description>Une description</dc:description>' +
        '<cp:lastModifiedBy>Kenny</cp:lastModifiedBy></cp:coreProperties>',
    );
    const source = withEntries(await writeWorkbook(plainWorkbook()), { 'docProps/core.xml': core });

    const { model } = await readWorkbook(source);
    const written = partOf(await writeWorkbook(model), 'docProps/core.xml');

    expect(written).toContain('<dc:creator>Kenny</dc:creator>');
    expect(written).toContain('<dc:description>Une description</dc:description>');
    expect(written).toContain('<cp:lastModifiedBy>Kenny</cp:lastModifiedBy>');
  });

  it('keeps the file own theme rather than the synthetic one', async () => {
    const { model } = await readWorkbook(await richFile());

    const theme = partOf(await writeWorkbook(model), 'xl/theme/theme1.xml');

    expect(theme).toContain('name="Original"');
  });

  it('declares the copied parts in the content types', async () => {
    const { model } = await readWorkbook(await richFile());

    const types = partOf(await writeWorkbook(model), '[Content_Types].xml');

    expect(types).toContain('PartName="/xl/charts/chart1.xml"');
    expect(types).toContain('drawingml.chart+xml');
  });

  it('adds no duplicate content type', async () => {
    const { model } = await readWorkbook(await richFile());

    const types = partOf(await writeWorkbook(model), '[Content_Types].xml');

    expect(types.match(/PartName="\/xl\/charts\/chart1\.xml"/g)).toHaveLength(1);
    // `xml` and `png` defaults are already declared by the writer.
    expect(types.match(/Extension="png"/gi)).toHaveLength(1);
  });

  it('drops the calculation chain rather than copying a stale one', async () => {
    // The part **and** the relationship that names it: a real workbook declares
    // the chain in `xl/_rels/workbook.xml.rels`, and the corpus harness found on
    // its first real file that dropping the pair changed the document while the
    // report said nothing about it.
    const withChain = withEntries(
      withPart(await writeWorkbook(plainWorkbook()), 'xl/_rels/workbook.xml.rels', (relationships) =>
        relationships.replace(
          '</Relationships>',
          '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>',
        ),
      ),
      { 'xl/calcChain.xml': strToU8('<calcChain/>') },
    );

    const { model, report } = await readWorkbook(withChain);
    expect(model.preservedParts.has('xl/calcChain.xml')).toBe(false);
    // What the reader keeps of the relationship is what makes the drop visible:
    // the writer has to abandon the reference with the part, or the package would
    // name something that is not in it.
    expect(model.preservedWorkbookRelationships?.map((entry) => entry.partName)).toContain('xl/calcChain.xml');
    // And the report has to say so, in a feature the interface has copy for: a
    // loss documented in a Markdown file but never announced to the reader is the
    // silent loss this project refuses.
    expect(report.dropped.map((finding) => finding.feature)).toContain('calcChain');

    const after = unzipSync(await writeWorkbook(model));
    expect(after['xl/calcChain.xml']).toBeUndefined();
    expect(strFromU8(after['xl/_rels/workbook.xml.rels']!)).not.toContain('calcChain.xml');
  });

  it('keeps the file’s own type for a part it copies', async () => {
    // `xlsx-format` states `Default Extension="bin"` as the binary **workbook**
    // type. Skipping the file's own declaration because the extension was
    // already named left a copied printer settings part declared as a whole
    // `.xlsb` workbook — a type Excel has every reason to refuse. Eleven of the
    // corpus files failed on this at once.
    const source = withEntries(
      withPart(await writeWorkbook(plainWorkbook()), '[Content_Types].xml', (types) =>
        types.replace(
          '</Types>',
          '<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"/></Types>',
        ),
      ),
      { 'xl/printerSettings/printerSettings1.bin': new Uint8Array([1, 2, 3, 4]) },
    );

    const { model } = await readWorkbook(source);
    const written = await writeWorkbook(model);
    const types = partOf(written, '[Content_Types].xml');

    expect(types).toContain('application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings');
    expect(types).not.toContain('sheet.binary.macroEnabled');
    // One declaration per extension: two entries would leave the package
    // contradicting itself.
    expect(types.match(/Extension="bin"/g)).toHaveLength(1);
    expect(unzipSync(written)['xl/printerSettings/printerSettings1.bin']).toBeDefined();
  });

  it('plans nothing for a workbook that came from nowhere', async () => {
    const workbook = createEmptyWorkbook();

    expect(workbook.preservedParts.size).toBe(0);
    expect(workbook.preservedContentTypes).toBeUndefined();

    const after = unzipSync(await writeWorkbook(workbook));
    expect(Object.keys(after)).not.toContain('xl/charts/chart1.xml');
  });

  it('keeps them across a clone', async () => {
    const { model } = await readWorkbook(await richFile());

    const clone = cloneWorkbook(model);

    expect(clone.preservedParts.get('xl/media/image1.png')).toEqual(IMAGE);
    expect(clone.preservedContentTypes).toBe(model.preservedContentTypes);
  });

  it('survives three consecutive round trips without drift', async () => {
    let model = (await readWorkbook(await richFile())).model;
    for (let round = 0; round < 3; round += 1) model = (await readWorkbook(await writeWorkbook(model))).model;

    for (const [name, content] of Object.entries(UNKNOWN_ENTRIES)) {
      expect(model.preservedParts.get(name)).toEqual(content);
    }
    expect(model.sheets[0]!.cells.get('A1')?.v).toBe('titre');
  });

  it('keeps the workbook readable while carrying them', async () => {
    const { model } = await readWorkbook(await richFile());

    const again = await readWorkbook(await writeWorkbook(model));

    expect(again.model.sheets[0]!.name).toBe('Feuille');
    expect(again.report.parts).toContain('xl/charts/chart1.xml');
  });

  it('reports a chart as preserved once its reference can be restored', async () => {
    // A file that holds a chart always holds the drawing and the relationships
    // that name it, which is what the linked fixture models. A chart part on its
    // own is not something a writer of files produces.
    const { report } = await readWorkbook(await linkedFile());
    const preserved = report.preserved.map((finding) => finding.feature);

    expect(preserved).toContain('charts');
    expect(preserved).toContain('drawings');
  });

  it('reports as preserved what the package can carry', async () => {
    const { report } = await readWorkbook(await richFile());
    const preserved = report.preserved.map((finding) => finding.feature);
    const dropped = report.dropped.map((finding) => finding.feature);

    // A chart, an image, and a pivot cache are carried with the package and
    // named by it, so the report says so instead of claiming a loss it no longer
    // suffers. What the writer genuinely cannot keep is still reported.
    expect(preserved).toContain('charts');
    expect(preserved).toContain('images');
    expect(preserved).toContain('pivotTables');
    expect(dropped).not.toContain('charts');
  });
});

/** A drawing part, which the sheet names by relationship. */
const DRAWING = strToU8(
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>',
);

/** A relationships part, as a file declares one. */
function relationships(entries: readonly string[]): Uint8Array {
  return strToU8(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      entries.join('') +
      '</Relationships>',
  );
}

/**
 * Builds a file whose sheet names a drawing, and whose relationships name the
 * drawing, a chart it cannot reach, and two entries that must not be restored.
 *
 * @returns The content of a file a richer program would have written.
 */
async function linkedFile(): Promise<Uint8Array> {
  const base = await writeWorkbook(plainWorkbook());
  const naming = withPart(base, 'xl/worksheets/sheet1.xml', (sheet) =>
    sheet.replace('</worksheet>', '<drawing r:id="rId1"/></worksheet>'),
  );
  const declared = withPart(naming, '[Content_Types].xml', (types) =>
    types.replace(
      '</Types>',
      '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' +
        '<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>' +
        '</Types>',
    ),
  );
  return withEntries(declared, {
    'xl/drawings/drawing1.xml': DRAWING,
    'xl/charts/chart1.xml': CHART,
    'xl/worksheets/_rels/sheet1.xml.rels': relationships([
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>',
      // An external link has no part to carry, and must survive all the same.
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/" TargetMode="External"/>',
      // A relationship to a part the writer produces again has nothing to add.
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="../styles.xml"/>',
    ]),
  });
}

/**
 * Reads a relationships part of a written archive.
 *
 * @param bytes Archive content.
 * @returns The entries, as raw elements.
 */
function relsOf(bytes: Uint8Array): string {
  const rels = unzipSync(bytes)['xl/worksheets/_rels/sheet1.xml.rels'];
  if (rels === undefined) throw new Error('Missing part: sheet relationships');
  return strFromU8(rels);
}

describe('restoring the references', () => {
  it('reads the elements and the relationships that carry them', async () => {
    const { model } = await readWorkbook(await linkedFile());
    const sheet = model.sheets[0]!;

    expect(sheet.preservedElements.get('drawing')).toEqual(['<drawing r:id="rId1"/>']);
    expect(sheet.preservedRelationships?.map((entry) => entry.partName)).toEqual([
      'xl/drawings/drawing1.xml',
      undefined,
      'xl/styles.xml',
    ]);
  });

  it('restores the reference under an id of its own', async () => {
    const { model } = await readWorkbook(await linkedFile());

    const sheet = partOf(await writeWorkbook(model), 'xl/worksheets/sheet1.xml');

    expect(sheet).toContain('<drawing r:id="cfp1"/>');
    // The writer assigns `rId1` and up to its own relationships, so a restored
    // one cannot use that namespace.
    expect(sheet).not.toContain('<drawing r:id="rId1"/>');
  });

  it('puts the reference back where the schema declares it', async () => {
    const { model } = await readWorkbook(await linkedFile());

    const sheet = partOf(await writeWorkbook(model), 'xl/worksheets/sheet1.xml');

    expect(sheet.indexOf('</sheetData>')).toBeLessThan(sheet.indexOf('<drawing'));
  });

  it('restates the relationship that the reference names', async () => {
    const { model } = await readWorkbook(await linkedFile());

    const rels = relsOf(await writeWorkbook(model));

    expect(rels).toContain('Id="cfp1"');
    expect(rels).toContain('Target="../drawings/drawing1.xml"');
    expect(rels).toContain('Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"');
  });

  it('keeps an external relationship, which has no part to carry', async () => {
    const { model } = await readWorkbook(await linkedFile());

    const rels = relsOf(await writeWorkbook(model));

    expect(rels).toContain('Target="https://example.invalid/"');
    expect(rels).toContain('TargetMode="External"');
  });

  it('drops a relationship to a part the writer produces again', async () => {
    const { model } = await readWorkbook(await linkedFile());

    const rels = relsOf(await writeWorkbook(model));

    expect(rels).not.toContain('Target="../styles.xml"');
  });

  it('keeps the part the reference names, byte for byte', async () => {
    const { model } = await readWorkbook(await linkedFile());

    const after = unzipSync(await writeWorkbook(model));

    expect(after['xl/drawings/drawing1.xml']).toEqual(DRAWING);
    expect(after['xl/charts/chart1.xml']).toEqual(CHART);
  });

  it('keeps the reference stable over three round trips', async () => {
    let model = (await readWorkbook(await linkedFile())).model;
    for (let round = 0; round < 3; round += 1) model = (await readWorkbook(await writeWorkbook(model))).model;

    const sheet = partOf(await writeWorkbook(model), 'xl/worksheets/sheet1.xml');
    const rels = relsOf(await writeWorkbook(model));

    expect(sheet).toContain('<drawing r:id="cfp1"/>');
    expect(rels).toContain('Id="cfp1"');
    expect(rels.match(/Id="cfp1"/g)).toHaveLength(1);
  });

  it('drops the reference when the part it names is gone', async () => {
    const source = await linkedFile();
    const { model } = await readWorkbook(source);
    model.preservedParts.clear();

    const bytes = await writeWorkbook(model);

    // A reference whose relationship is not restored would leave the sheet
    // naming something that does not exist, so the element goes with the part.
    expect(partOf(bytes, 'xl/worksheets/sheet1.xml')).not.toContain('<drawing');
    expect(relsOf(bytes)).not.toContain('drawing1.xml');
    // The external relationship has no part to lose and is still restored.
    expect(relsOf(bytes)).toContain('https://example.invalid/');
  });
});
