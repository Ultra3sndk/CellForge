/**
 * Shared XML scanners and ReDoS mitigations (audit S11).
 */

import { describe, expect, it } from 'vitest';

import { ArchiveLimitError } from '../src/archive.js';
import {
  MAX_XML_PART_CHARS,
  assertXmlBudget,
  attributeOf,
  childElement,
  childElements,
  decodeText,
  escapeAttribute,
  escapeText,
  findElement,
  normalizeSpreadsheetNewlines,
  replaceElement,
  setAttribute,
  withAttribute,
} from '../src/xml-text.js';

describe('assertXmlBudget', () => {
  it('accepts a part under the ceiling', () => {
    expect(() => assertXmlBudget('a'.repeat(100))).not.toThrow();
  });

  it('refuses a part above the ceiling before any regex would run', () => {
    expect(() => assertXmlBudget('x'.repeat(MAX_XML_PART_CHARS + 1), 'styles.xml')).toThrow(
      ArchiveLimitError,
    );
  });
});

describe('attributeOf', () => {
  it('reads a simple attribute', () => {
    expect(attributeOf('<c r="A1" s="3"/>', 'r')).toBe('A1');
    expect(attributeOf('<c r="A1" s="3"/>', 's')).toBe('3');
  });

  it('reads a prefixed attribute without mistaking a longer name', () => {
    expect(attributeOf('<sheet r:id="rId1" id="own"/>', 'r:id')).toBe('rId1');
    expect(attributeOf('<sheet r:id="rId1" id="own"/>', 'id')).toBe('own');
  });

  it('returns undefined when the attribute is absent', () => {
    expect(attributeOf('<c r="A1"/>', 's')).toBeUndefined();
  });

  it('stays linear on a long attribute list that never matches', () => {
    // A capturing regex with nested quantifiers would thrash here; indexOf must not.
    const noise = Array.from({ length: 20_000 }, (_, i) => `x${String(i)}="v"`).join(' ');
    const started = performance.now();
    expect(attributeOf(`<c ${noise}/>`, 'missing')).toBeUndefined();
    expect(performance.now() - started).toBeLessThan(200);
  });
});

describe('withAttribute and setAttribute', () => {
  it('adds and replaces attributes', () => {
    expect(withAttribute('<c r="A1"/>', 's', '2')).toBe('<c s="2" r="A1"/>');
    expect(withAttribute('<c r="A1" s="1"/>', 's', '2')).toBe('<c r="A1" s="2"/>');
    expect(setAttribute(' r="A1"', 's', '3')).toBe(' r="A1" s="3"');
    expect(setAttribute(' r="A1" s="1"', 's', '3')).toBe(' r="A1" s="3"');
  });
});

describe('findElement and children', () => {
  it('finds an element with a body and a self-closing one', () => {
    const xml = '<root><sheetPr><tabColor rgb="FF00"/></sheetPr><pane/></root>';
    const sheetPr = findElement(xml, 'sheetPr');
    expect(sheetPr?.body).toContain('tabColor');
    expect(childElement(sheetPr!.body, 'tabColor')).toContain('rgb="FF00"');
    expect(childElements(xml, 'pane')).toHaveLength(1);
  });

  it('replaces an element in place', () => {
    const xml = '<a><b>old</b></a>';
    const b = findElement(xml, 'b')!;
    expect(replaceElement(xml, b, '<b>new</b>')).toBe('<a><b>new</b></a>');
  });
});

describe('escape and decode', () => {
  it('round-trips markup characters', () => {
    const raw = `A & B <C> "q"`;
    expect(decodeText(escapeText(raw).replace(/"/g, '&quot;'))).toBe('A & B <C> "q"');
    expect(escapeAttribute(`say "hi" & go`)).toBe('say &quot;hi&quot; &amp; go');
  });
});

describe('normalizeSpreadsheetNewlines', () => {
  it('collapses CRLF and bare CR to LF', () => {
    expect(normalizeSpreadsheetNewlines('a\r\nb\rc')).toBe('a\nb\nc');
    expect(normalizeSpreadsheetNewlines('only\nLF')).toBe('only\nLF');
  });
});
