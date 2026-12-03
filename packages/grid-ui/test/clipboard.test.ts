import { describe, expect, it } from 'vitest';

import {
  parseClipboardHtml,
  parseClipboardText,
  serializeClipboardHtml,
  serializeClipboardText,
  tableFromClipboard,
} from '../src/clipboard.js';

describe('tab-separated paste', () => {
  it('splits rows and columns', () => {
    expect(parseClipboardText('1\t2\r\n3\t4')).toEqual([
      [{ value: 1 }, { value: 2 }],
      [{ value: 3 }, { value: 4 }],
    ]);
  });

  it('types an unambiguous number and keeps the rest as text', () => {
    expect(parseClipboardText('1250.5\t42\tauto\t01/02/2024\t')).toEqual([
      [{ value: 1250.5 }, { value: 42 }, { value: 'auto' }, { value: '01/02/2024' }, { value: null }],
    ]);
  });

  it('unquotes a field holding a tab, a line break, or a quote', () => {
    expect(parseClipboardText('"a\tb"\t"ligne\nsuivante"\t"il a dit ""bonjour"""')).toEqual([
      [{ value: 'a\tb' }, { value: 'ligne\nsuivante' }, { value: 'il a dit "bonjour"' }],
    ]);
  });

  it('leaves a number written with a thousands separator as text', () => {
    expect(parseClipboardText('1 250,50')).toEqual([[{ value: '1 250,50' }]]);
  });

  it('reads an empty payload as nothing to paste', () => {
    expect(parseClipboardText('')).toEqual([]);
  });

  it('keeps mid-field quotes in unquoted TSV fields without merging subsequent rows', () => {
    expect(parseClipboardText('Ecran 24"\t100\nLigne 2\t200')).toEqual([
      [{ value: 'Ecran 24"' }, { value: 100 }],
      [{ value: 'Ligne 2' }, { value: 200 }],
    ]);
  });

  it('parses TRUE and FALSE booleans in TSV', () => {
    expect(parseClipboardText('TRUE\tFALSE\ttrue')).toEqual([
      [{ value: true }, { value: false }, { value: 'true' }],
    ]);
  });
});

describe('html paste', () => {
  it('reads an Excel table and its declared numbers', () => {
    const html =
      '<html><body><table><tr><td x:str>Poste</td><td x:num>1250.5</td></tr>' +
      '<tr><td>Loyer</td><td x:num>340</td></tr></table></body></html>';

    expect(parseClipboardHtml(html)).toEqual([
      [{ value: 'Poste' }, { value: 1250.5 }],
      [{ value: 'Loyer' }, { value: 340 }],
    ]);
  });

  it('keeps the formula a cell declares', () => {
    const html = '<table><tr><td x:fmla="=SUM(B2:B3)">1590.5</td></tr></table>';
    expect(parseClipboardHtml(html)).toEqual([[{ value: 1590.5, formula: '=SUM(B2:B3)' }]]);
  });

  it('decodes entities and turns line breaks into newlines', () => {
    const html = '<table><tr><td>a &amp; b</td><td>ligne<br>suivante</td></tr></table>';
    expect(parseClipboardHtml(html)).toEqual([[{ value: 'a & b' }, { value: 'ligne\nsuivante' }]]);
  });

  it('reports when there is no table', () => {
    expect(parseClipboardHtml('<b>texte</b>')).toBeUndefined();
    expect(parseClipboardHtml('<table></table>')).toBeUndefined();
  });

  it('prefers html over text, and falls back when there is none', () => {
    const both = tableFromClipboard({ html: '<table><tr><td x:num>1</td></tr></table>', text: 'une' });
    expect(both).toEqual([[{ value: 1 }]]);
    expect(tableFromClipboard({ text: 'une\tdeux' })).toEqual([[{ value: 'une' }, { value: 'deux' }]]);
    expect(tableFromClipboard({ html: '<b>rien</b>', text: '' })).toBeUndefined();
  });
});

describe('copy', () => {
  it('writes tab-separated text, quoting what needs it', () => {
    expect(serializeClipboardText([['a', 'b\tc'], [1, true]])).toBe('a\t"b\tc"\r\n1\tTRUE');
  });

  it('writes an html table Excel can read back', () => {
    // The number is shown the way the reader's locale writes it, and its
    // invariant value sits in the attribute.
    expect(serializeClipboardHtml([['a & b', 12]])).toBe(
      `<table><tr><td>a &amp; b</td><td x:num="12">${new Intl.NumberFormat(undefined, { useGrouping: false }).format(12)}</td></tr></table>`,
    );
  });

  it('reads a number Excel wrote in its own locale', () => {
    expect(parseClipboardHtml('<table><tr><td x:num>1 250,5</td></tr></table>')).toEqual([[{ value: 1250.5 }]]);
    expect(parseClipboardHtml('<table><tr><td x:num="1250.5">1 250,5</td></tr></table>')).toEqual([[{ value: 1250.5 }]]);
  });

  it('round-trips what it writes', () => {
    const rows = [
      ['Poste', 'Montant'],
      ['Loyer', 1250.5],
    ] as const;
    expect(tableFromClipboard({ text: serializeClipboardText(rows) })).toEqual([
      [{ value: 'Poste' }, { value: 'Montant' }],
      [{ value: 'Loyer' }, { value: 1250.5 }],
    ]);
    expect(tableFromClipboard({ html: serializeClipboardHtml(rows) })).toEqual([
      [{ value: 'Poste' }, { value: 'Montant' }],
      [{ value: 'Loyer' }, { value: 1250.5 }],
    ]);
  });

  it('handles out-of-range numeric entities, surrogates and malformed decimal entities without throwing', () => {
    const html = '<table><tr><td>&#9999999;</td><td>&#xD800;</td><td>&#12a;</td><td>&#x41;</td></tr></table>';
    expect(parseClipboardHtml(html)).toEqual([
      [{ value: '&#9999999;' }, { value: '&#xD800;' }, { value: '&#12a;' }, { value: 'A' }],
    ]);
  });

  it('decodes HTML entities inside x:fmla attributes', () => {
    const html = '<table><tr><td x:fmla="=IF(A1&gt;0,&quot;ok&quot;,&quot;no&quot;)">ok</td></tr></table>';
    expect(parseClipboardHtml(html)).toEqual([
      [{ value: 'ok', formula: '=IF(A1>0,"ok","no")' }],
    ]);
  });

  it('parses English thousands separators and keeps x:str numeric strings intact', () => {
    const html =
      '<table><tr><td x:num>1,250.5</td><td x:num>1,250,000</td><td x:str>00123</td></tr></table>';
    expect(parseClipboardHtml(html)).toEqual([
      [{ value: 1250.5 }, { value: 1250000 }, { value: '00123' }],
    ]);
  });

  it('preserves line breaks including trailing newlines and round-trips formulas and booleans via HTML', () => {
    const html = serializeClipboardHtml(
      [
        ['ligne1\nligne2\n', '00123', true, 15],
      ],
      [[undefined, undefined, undefined, '=IF(A1>0,15,0)']],
    );
    expect(html).toContain('ligne1<br>ligne2<br>');
    expect(html).toContain('x:str');
    expect(html).toContain('x:fmla="=IF(A1&gt;0,15,0)"');

    expect(parseClipboardHtml(html)).toEqual([
      [
        { value: 'ligne1\nligne2\n' },
        { value: '00123' },
        { value: true },
        { value: 15, formula: '=IF(A1>0,15,0)' },
      ],
    ]);
    // A wrapping paragraph tag still does not invent a trailing newline.
    expect(parseClipboardHtml('<table><tr><td><p>un</p><p>deux</p></td></tr></table>')).toEqual([
      [{ value: 'un\ndeux' }],
    ]);
  });
});
