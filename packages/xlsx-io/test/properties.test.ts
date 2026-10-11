/**
 * The document properties.
 *
 * A workbook remembers who made it, when, and what it is about. The library this
 * project writes through knows three of those fields and reads four, so a
 * creator, a description, and a last modifier were dropped on every save — in
 * silence, because the report had nothing to say about a thing the model carried
 * and the writer never looked at.
 *
 * The part is patched rather than rebuilt: what this model has no name for — a
 * category, a revision — belongs to the file and stays as it was.
 */

import { describe, expect, it } from 'vitest';

import { createEmptyWorkbook, setCellValue, type DocumentPropsModel } from '@cellforge/model';
import { readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';

import { partOf, withPart } from './support/archive.js';

/** The properties the tests state, one of each kind. */
const PROPS: DocumentPropsModel = {
  title: 'Titre',
  subject: 'Sujet',
  creator: 'Créateur',
  lastModifiedBy: 'Dernier modificateur',
  created: '2023-03-15T10:00:00Z',
  modified: '2023-04-01T08:30:00Z',
  keywords: 'mots, clés',
  description: 'Une description',
};

/**
 * Builds a workbook that states every document property.
 *
 * @returns The workbook.
 */
function workbookWithProps(): ReturnType<typeof createEmptyWorkbook> {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
  setCellValue(workbook.sheets[0]!, 'A1', 'titre');
  workbook.props = { ...PROPS };
  return workbook;
}

describe('writing document properties', () => {
  it('states every field the model holds, not only the three the library knows', async () => {
    const core = partOf(await writeWorkbook(workbookWithProps()), 'docProps/core.xml');

    expect(core).toContain('<dc:creator>Créateur</dc:creator>');
    expect(core).toContain('<cp:lastModifiedBy>Dernier modificateur</cp:lastModifiedBy>');
    expect(core).toContain('<dc:description>Une description</dc:description>');
    expect(core).toContain('<dcterms:created xsi:type="dcterms:W3CDTF">2023-03-15T10:00:00Z</dcterms:created>');
    expect(core).toContain('<dcterms:modified xsi:type="dcterms:W3CDTF">2023-04-01T08:30:00Z</dcterms:modified>');
    expect(core).toContain('<dc:title>Titre</dc:title>');
  });

  it('puts the elements in the order the format declares', async () => {
    // `CT_CoreProperties` is a sequence, alphabetically by local name: a part
    // whose elements are elsewhere is a part a strict reader may refuse.
    const core = partOf(await writeWorkbook(workbookWithProps()), 'docProps/core.xml');
    const names = [...core.matchAll(/<(?:dc|cp|dcterms):([\w]+)[\s>]/g)].map((match) => match[1]!);

    expect(names).toEqual([...names].sort((left, right) => left.localeCompare(right)));
  });

  it('escapes a value a user could really have typed', async () => {
    const workbook = workbookWithProps();
    workbook.props = { creator: 'A & B <équipe> "été"', description: 'x < y' };
    const core = partOf(await writeWorkbook(workbook), 'docProps/core.xml');

    expect(core).toContain('<dc:creator>A &amp; B &lt;équipe&gt; "été"</dc:creator>');
    expect(core).toContain('<dc:description>x &lt; y</dc:description>');
  });

  it('leaves a property it has no name for exactly as the file held it', async () => {
    // A category, a revision, a content status: the model carries none of them,
    // so the part is patched rather than rebuilt.
    const written = await writeWorkbook(workbookWithProps());
    const withCategory = withPart(written, 'docProps/core.xml', (core) =>
      core.replace('</cp:coreProperties>', '<cp:category>Interne</cp:category><cp:revision>7</cp:revision></cp:coreProperties>'),
    );
    const { model } = await readWorkbook(withCategory);
    const again = partOf(await writeWorkbook(model), 'docProps/core.xml');

    expect(again).toContain('<cp:category>Interne</cp:category>');
    expect(again).toContain('<cp:revision>7</cp:revision>');
    expect(again).toContain('<dc:creator>Créateur</dc:creator>');
  });

  it('does not touch the part when the model states no property', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
    setCellValue(workbook.sheets[0]!, 'A1', 'titre');
    const alone = partOf(await writeWorkbook(workbook), 'docProps/core.xml');
    workbook.props = { ...PROPS };
    const withProps = partOf(await writeWorkbook(workbook), 'docProps/core.xml');

    expect(withProps.length).toBeGreaterThan(alone.length);
  });
});

describe('reading document properties back', () => {
  it('gives back every field the file states', async () => {
    const { model } = await readWorkbook(await writeWorkbook(workbookWithProps()));

    expect(model.props.title).toBe('Titre');
    expect(model.props.subject).toBe('Sujet');
    expect(model.props.creator).toBe('Créateur');
    expect(model.props.lastModifiedBy).toBe('Dernier modificateur');
    expect(model.props.keywords).toBe('mots, clés');
    expect(model.props.description).toBe('Une description');
  });

  it('survives three round trips unchanged', async () => {
    let bytes = await writeWorkbook(workbookWithProps());
    for (let turn = 0; turn < 3; turn += 1) {
      const { model } = await readWorkbook(bytes);
      bytes = await writeWorkbook(model);
    }
    const core = partOf(bytes, 'docProps/core.xml');

    expect(core).toContain('<dc:creator>Créateur</dc:creator>');
    expect(core).toContain('<dc:description>Une description</dc:description>');
    expect(core).toContain('<cp:lastModifiedBy>Dernier modificateur</cp:lastModifiedBy>');
  });
});
