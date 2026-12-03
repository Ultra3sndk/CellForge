/**
 * Page setup in the worksheet part: lifted from the carried elements into
 * `SheetModel.pageSetup` and written back from it.
 *
 * Six worksheet elements say how a sheet prints — `printOptions`, `pageMargins`,
 * `pageSetup`, `headerFooter`, `rowBreaks`, `colBreaks` — and `pageSetUpPr` of
 * `sheetPr` says whether it is fitted to a number of pages. Until a model for
 * them existed they travelled as carried XML. They are lifted only when every one
 * of them reads without remainder (a margin that is not a number, a break with an
 * extent this model cannot hold, a `headerFooter` with an extension all keep the
 * *whole* group carried), and what is lifted is regenerated: the model, not a
 * stale fragment, is what a save writes. The attributes of `pageSetup` the model
 * has no field for — printer resolution, copies, the printer-settings
 * relationship — are kept by name and written back as they were.
 *
 * A model-generated element replaces a carried one of the same name; a carried
 * element the model does not generate stays.
 */

import { MAX_COLUMN_INDEX, MAX_ROW_INDEX, type HeaderFooterModel, type PageSetupModel, type SheetModel } from '@cellforge/model';

import { escapeAttr, escapeBody } from './package-parts.js';
import { attributeOf, childElement, childElements, decodeText, findElement, replaceElement } from './xml-text.js';

/** Elements this module lifts, in the order `CT_Worksheet` declares them. */
export const PAGE_ELEMENTS = ['printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks'] as const;

/** `sheetPr` facts about page setup. */
export interface SheetPrFlags {
  fitToPage?: boolean;
  autoPageBreaks?: boolean;
}

/**
 * Lists the attributes of an element's opening tag.
 *
 * @param element Element XML.
 * @returns The attributes, in document order, entities decoded.
 */
function attributesOf(element: string): [string, string][] {
  let end = -1;
  let quote = '';
  for (let i = 0; i < element.length; i += 1) {
    const ch = element[i]!;
    if (quote !== '') {
      if (ch === quote) quote = '';
      continue;
    }
    if (ch === '"' || ch === "'") {
      quote = ch;
    } else if (ch === '>') {
      end = i;
      break;
    }
  }
  const opening = end < 0 ? element : element.slice(0, end);
  const result: [string, string][] = [];
  const pattern = /([A-Za-z_][\w.:-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  for (let match = pattern.exec(opening); match !== null; match = pattern.exec(opening)) {
    result.push([match[1]!, decodeText(match[2] ?? match[3] ?? '')]);
  }
  return result;
}

/**
 * Reads an XML boolean.
 *
 * @param value Attribute text.
 * @returns The value, or `undefined` when it is neither `1`/`true` nor `0`/`false`.
 */
function booleanOf(value: string | undefined): boolean | undefined {
  if (value === '1' || value === 'true') return true;
  if (value === '0' || value === 'false') return false;
  return undefined;
}

/**
 * Reads a whole number.
 *
 * @param value Attribute text.
 * @returns The integer, or `undefined`.
 */
function integerOf(value: string | undefined): number | undefined {
  return value !== undefined && /^-?\d+$/.test(value) ? Number(value) : undefined;
}

/**
 * Reads a decimal number.
 *
 * @param value Attribute text.
 * @returns The number, or `undefined`.
 */
function numberOf(value: string | undefined): number | undefined {
  if (value === undefined || value.trim() === '') return undefined;
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : undefined;
}

/**
 * Reads `printOptions`.
 *
 * @param element The element.
 * @returns The fields it states, or `undefined` when it holds something this model cannot.
 */
function parsePrintOptions(element: string): PageSetupModel | undefined {
  const setup: PageSetupModel = {};
  for (const [name, value] of attributesOf(element)) {
    const flag = booleanOf(value);
    if (flag === undefined) return undefined;
    if (name === 'horizontalCentered') setup.centerHorizontally = flag;
    else if (name === 'verticalCentered') setup.centerVertically = flag;
    else if (name === 'headings') setup.printHeadings = flag;
    else if (name === 'gridLines') setup.printGridlines = flag;
    // `gridLinesSet="0"` changes what `gridLines` means; it is not modelled.
    else if (name === 'gridLinesSet' && flag) continue;
    else return undefined;
  }
  return setup;
}

/**
 * Reads `pageMargins`.
 *
 * @param element The element.
 * @returns The margins, or `undefined` when one is missing or not a number.
 */
function parseMargins(element: string): PageSetupModel | undefined {
  const sides = ['left', 'right', 'top', 'bottom', 'header', 'footer'] as const;
  const known = new Set<string>(sides);
  const attributes = attributesOf(element);
  if (attributes.some(([name]) => !known.has(name))) return undefined;
  const values = sides.map((side) => numberOf(attributes.find(([name]) => name === side)?.[1]));
  if (values.some((value) => value === undefined || value < 0 || value > 50)) return undefined;
  const [left, right, top, bottom, header, footer] = values as number[];
  return { margins: { left: left!, right: right!, top: top!, bottom: bottom!, header: header!, footer: footer! } };
}

/**
 * Reads `pageSetup`, keeping the attributes the model has no field for.
 *
 * @param element The element.
 * @returns The fields it states.
 */
function parsePageSetup(element: string): PageSetupModel {
  const setup: PageSetupModel = {};
  const attributes = attributesOf(element);
  const used = booleanOf(attributes.find(([name]) => name === 'useFirstPageNumber')?.[1]) === true;
  const preserved: Record<string, string> = {};

  for (const [name, value] of attributes) {
    let taken = false;
    switch (name) {
      case 'orientation':
        if (value === 'portrait' || value === 'landscape') {
          setup.orientation = value;
          taken = true;
        }
        break;
      case 'pageOrder':
        if (value === 'downThenOver' || value === 'overThenDown') {
          setup.pageOrder = value;
          taken = true;
        }
        break;
      case 'paperSize':
      case 'scale':
      case 'fitToWidth':
      case 'fitToHeight': {
        const number = integerOf(value);
        const [low, high] = name === 'scale' ? [10, 400] : name === 'paperSize' ? [1, 32_767] : [0, 32_767];
        if (number !== undefined && number >= low && number <= high) {
          setup[name] = number;
          taken = true;
        }
        break;
      }
      case 'firstPageNumber': {
        const number = integerOf(value);
        if (number !== undefined && used && number >= -32_767 && number <= 32_767) {
          setup.firstPageNumber = number;
          taken = true;
        }
        break;
      }
      case 'useFirstPageNumber': {
        // Implied by `firstPageNumber` in the model; a flag with no number to use stays as it was.
        const number = integerOf(attributes.find(([other]) => other === 'firstPageNumber')?.[1]);
        taken = used && number !== undefined && number >= -32_767 && number <= 32_767;
        break;
      }
      case 'blackAndWhite':
      case 'draft': {
        const flag = booleanOf(value);
        if (flag !== undefined) {
          setup[name] = flag;
          taken = true;
        }
        break;
      }
      default:
        break;
    }
    if (!taken) preserved[name] = value;
  }
  if (Object.keys(preserved).length > 0) setup.preservedAttributes = preserved;
  return setup;
}

/** Child elements of `headerFooter`, in schema order. */
const HEADER_FOOTER_TEXTS = ['oddHeader', 'oddFooter', 'evenHeader', 'evenFooter', 'firstHeader', 'firstFooter'] as const;

/**
 * Reads `headerFooter`.
 *
 * @param element The element.
 * @returns The texts and flags, or `undefined` when it holds anything else (an extension).
 */
function parseHeaderFooterElement(element: string): PageSetupModel | undefined {
  const model: HeaderFooterModel = {};
  for (const [name, value] of attributesOf(element)) {
    const flag = booleanOf(value);
    if (flag === undefined) return undefined;
    if (name === 'differentOddEven' || name === 'differentFirst' || name === 'scaleWithDoc' || name === 'alignWithMargins') {
      model[name] = flag;
    } else {
      return undefined;
    }
  }
  const body = findElement(element, 'headerFooter')?.body ?? '';
  let rest = body;
  for (const name of HEADER_FOOTER_TEXTS) {
    for (const child of childElements(body, name)) {
      rest = rest.replace(child, '');
      // Some writers state every text, the empty ones as `<evenHeader />` or `<x:evenHeader/>`: nothing to keep.
      if (new RegExp(`^<(?:\\w+:)?${name}\\s*/>$`).test(child.trim())) continue;
      if (model[name] !== undefined) return undefined;
      const text = findElement(child, name);
      if (text === undefined) return undefined;
      model[name] = decodeText(text.body);
    }
  }
  if (rest.trim() !== '') return undefined;
  return { headerFooter: model };
}

/** Attributes modelled on `<rowBreaks>` / `<colBreaks>` containers. */
const ALLOWED_BREAKS_CONTAINER_ATTRS = new Set(['count', 'manualBreakCount']);

/** Attributes modelled on `<brk>` elements. */
const ALLOWED_BRK_ATTRS = new Set(['id', 'min', 'max', 'man', 'pt']);

/**
 * Reads `rowBreaks` or `colBreaks`.
 *
 * @param element The element.
 * @param tagName Local element name (`rowBreaks` or `colBreaks`).
 * @param max The `max` Excel writes for this axis; a break with another extent is not modelled.
 * @param idLimit Largest break position the axis has.
 * @returns The break positions, or `undefined` when a break is not a plain manual one.
 */
function parseBreaks(
  element: string,
  tagName: 'rowBreaks' | 'colBreaks',
  max: number,
  idLimit: number,
): number[] | undefined {
  for (const [name, value] of attributesOf(element)) {
    if (!ALLOWED_BREAKS_CONTAINER_ATTRS.has(name)) return undefined;
    if (integerOf(value) === undefined) return undefined;
  }
  const container = findElement(element, tagName);
  if (container === undefined) return undefined;
  const body = container.body;
  let rest = body;
  const breaks: number[] = [];
  for (const brk of childElements(body, 'brk')) {
    rest = rest.replace(brk, '');
    for (const [name] of attributesOf(brk)) {
      if (!ALLOWED_BRK_ATTRS.has(name)) return undefined;
    }
    const brkElement = findElement(brk, 'brk');
    if (brkElement === undefined || brkElement.body.trim() !== '') return undefined;
    const id = integerOf(attributeOf(brk, 'id'));
    if (id === undefined || id < 1 || id > idLimit) return undefined;
    if (booleanOf(attributeOf(brk, 'man')) !== true) return undefined;
    const pt = attributeOf(brk, 'pt');
    if (pt !== undefined && booleanOf(pt) !== false) return undefined;
    // Excel states the extent of the line, 16383 for a row break and 1048575 for a column
    // break; some writers state 16383 for both. Either way the break crosses the sheet.
    const limitAttr = attributeOf(brk, 'max');
    const limit = integerOf(limitAttr);
    if (limitAttr !== undefined && limit !== max && limit !== 0 && limit !== MAX_COLUMN_INDEX && limit !== MAX_ROW_INDEX) return undefined;
    const min = attributeOf(brk, 'min');
    if (min !== undefined && integerOf(min) !== 0) return undefined;
    breaks.push(id);
  }
  if (rest.trim() !== '') return undefined;
  const ascending = [...new Set(breaks)].sort((a, b) => a - b);
  return ascending.length === breaks.length && ascending.every((value, index) => value === breaks[index]) ? ascending : undefined;
}

/**
 * Lifts the page setup of a sheet out of its carried elements.
 *
 * Everything or nothing: when any of the present elements cannot be read in full,
 * all of them stay carried and only what `sheetPr` stated is lifted.
 *
 * @param sheet Worksheet being read; its `preservedElements` and `pageSetup` are edited.
 * @param flags What `sheetPr` stated about fitting and automatic breaks.
 */
export function liftPageSetup(sheet: SheetModel, flags: SheetPrFlags): void {
  const setup: PageSetupModel = {};
  const names = PAGE_ELEMENTS.filter((name) => (sheet.preservedElements.get(name) ?? []).length > 0);

  let liftable = true;
  const parsed: PageSetupModel[] = [];
  for (const name of names) {
    const fragments = sheet.preservedElements.get(name)!;
    const fragment = fragments[0]!;
    if (fragments.length !== 1) {
      liftable = false;
      break;
    }
    let result: PageSetupModel | undefined;
    switch (name) {
      case 'printOptions':
        result = parsePrintOptions(fragment);
        break;
      case 'pageMargins':
        result = parseMargins(fragment);
        break;
      case 'pageSetup':
        result = parsePageSetup(fragment);
        break;
      case 'headerFooter':
        result = parseHeaderFooterElement(fragment);
        break;
      case 'rowBreaks': {
        const breaks = parseBreaks(fragment, 'rowBreaks', MAX_COLUMN_INDEX, MAX_ROW_INDEX);
        result = breaks === undefined ? undefined : { rowBreaks: breaks };
        break;
      }
      case 'colBreaks': {
        const breaks = parseBreaks(fragment, 'colBreaks', MAX_ROW_INDEX, MAX_COLUMN_INDEX);
        result = breaks === undefined ? undefined : { colBreaks: breaks };
        break;
      }
    }
    if (result === undefined) {
      liftable = false;
      break;
    }
    parsed.push(result);
  }

  if (liftable) {
    for (const result of parsed) Object.assign(setup, result);
    for (const name of names) sheet.preservedElements.delete(name);
  }
  if (flags.fitToPage !== undefined) setup.fitToPage = flags.fitToPage;
  if (flags.autoPageBreaks !== undefined) setup.autoPageBreaks = flags.autoPageBreaks;
  if (Object.keys(setup).length > 0) sheet.pageSetup = setup;
}

/**
 * Takes `pageSetUpPr` out of a carried `sheetPr`.
 *
 * Lifted only when it states nothing but `fitToPage` and `autoPageBreaks`.
 *
 * @param fragment The `sheetPr` element as the file held it.
 * @returns What is left of the element (`undefined` when nothing is), and the flags lifted.
 */
export function splitPageSetUpPr(fragment: string): { fragment: string | undefined; flags: SheetPrFlags } {
  const sheetPr = findElement(fragment, 'sheetPr');
  if (sheetPr === undefined) return { fragment, flags: {} };
  const child = childElement(sheetPr.body, 'pageSetUpPr');
  if (child === undefined) return { fragment, flags: {} };

  const flags: SheetPrFlags = {};
  for (const [name, value] of attributesOf(child)) {
    const flag = booleanOf(value);
    if (flag === undefined || (name !== 'fitToPage' && name !== 'autoPageBreaks')) return { fragment, flags: {} };
    flags[name] = flag;
  }
  const body = sheetPr.body.replace(child, '');
  if (body.trim() === '' && sheetPr.attributes.trim() === '') return { fragment: undefined, flags };
  const tagName = /^<((?:\w+:)?sheetPr)\b/.exec(fragment.slice(sheetPr.start))?.[1] ?? 'sheetPr';
  return { fragment: replaceElement(fragment, sheetPr, `<${tagName}${sheetPr.attributes}>${body}</${tagName}>`), flags };
}

/**
 * Serializes the elements a page setup generates.
 *
 * @param setup The sheet's page setup.
 * @returns Element name to its XML, for the elements the setup has something to say in.
 */
export function pageSetupFragments(setup: PageSetupModel): Map<string, string[]> {
  const fragments = new Map<string, string[]>();
  const flag = (value: boolean): string => (value ? '1' : '0');

  const options: string[] = [];
  if (setup.centerHorizontally !== undefined) options.push(`horizontalCentered="${flag(setup.centerHorizontally)}"`);
  if (setup.centerVertically !== undefined) options.push(`verticalCentered="${flag(setup.centerVertically)}"`);
  if (setup.printHeadings !== undefined) options.push(`headings="${flag(setup.printHeadings)}"`);
  if (setup.printGridlines !== undefined) options.push(`gridLines="${flag(setup.printGridlines)}"`);
  if (options.length > 0) fragments.set('printOptions', [`<printOptions ${options.join(' ')}/>`]);

  if (setup.margins !== undefined) {
    const m = setup.margins;
    fragments.set('pageMargins', [
      `<pageMargins left="${m.left}" right="${m.right}" top="${m.top}" bottom="${m.bottom}" header="${m.header}" footer="${m.footer}"/>`,
    ]);
  }

  const attributes: string[] = [];
  if (setup.paperSize !== undefined) attributes.push(`paperSize="${setup.paperSize}"`);
  if (setup.scale !== undefined) attributes.push(`scale="${setup.scale}"`);
  if (setup.firstPageNumber !== undefined) attributes.push(`firstPageNumber="${setup.firstPageNumber}"`);
  if (setup.fitToWidth !== undefined) attributes.push(`fitToWidth="${setup.fitToWidth}"`);
  if (setup.fitToHeight !== undefined) attributes.push(`fitToHeight="${setup.fitToHeight}"`);
  if (setup.pageOrder !== undefined) attributes.push(`pageOrder="${setup.pageOrder}"`);
  if (setup.orientation !== undefined) attributes.push(`orientation="${setup.orientation}"`);
  if (setup.blackAndWhite !== undefined) attributes.push(`blackAndWhite="${flag(setup.blackAndWhite)}"`);
  if (setup.draft !== undefined) attributes.push(`draft="${flag(setup.draft)}"`);
  if (setup.firstPageNumber !== undefined) attributes.push('useFirstPageNumber="1"');
  const generated = new Set(attributes.map((entry) => entry.slice(0, entry.indexOf('='))));
  for (const [name, value] of Object.entries(setup.preservedAttributes ?? {})) {
    // A name that is not a plain XML name cannot be written safely; a modelled field already says it.
    if (!/^[A-Za-z_][\w.:-]*$/.test(name) || generated.has(name)) continue;
    attributes.push(`${name}="${escapeAttr(value)}"`);
  }
  if (attributes.length > 0) fragments.set('pageSetup', [`<pageSetup ${attributes.join(' ')}/>`]);

  if (setup.headerFooter !== undefined) {
    const h = setup.headerFooter;
    const flags: string[] = [];
    if (h.differentOddEven !== undefined) flags.push(`differentOddEven="${flag(h.differentOddEven)}"`);
    if (h.differentFirst !== undefined) flags.push(`differentFirst="${flag(h.differentFirst)}"`);
    if (h.scaleWithDoc !== undefined) flags.push(`scaleWithDoc="${flag(h.scaleWithDoc)}"`);
    if (h.alignWithMargins !== undefined) flags.push(`alignWithMargins="${flag(h.alignWithMargins)}"`);
    const children = HEADER_FOOTER_TEXTS.flatMap((name) => (h[name] === undefined ? [] : [`<${name}>${escapeBody(h[name]!)}</${name}>`]));
    if (flags.length > 0 || children.length > 0) {
      fragments.set('headerFooter', [`<headerFooter${flags.length === 0 ? '' : ` ${flags.join(' ')}`}>${children.join('')}</headerFooter>`]);
    }
  }

  const breaks = (name: 'rowBreaks' | 'colBreaks', list: number[] | undefined, max: number, idLimit: number): void => {
    if (list === undefined || list.length === 0) return;
    const valid = [...new Set(list.filter((id) => Number.isInteger(id) && id >= 1 && id <= idLimit))].sort((a, b) => a - b);
    if (valid.length === 0) return;
    const entries = valid.map((id) => `<brk id="${id}" max="${max}" man="1"/>`).join('');
    fragments.set(name, [`<${name} count="${valid.length}" manualBreakCount="${valid.length}">${entries}</${name}>`]);
  };
  breaks('rowBreaks', setup.rowBreaks, MAX_COLUMN_INDEX, MAX_ROW_INDEX);
  breaks('colBreaks', setup.colBreaks, MAX_ROW_INDEX, MAX_COLUMN_INDEX);
  return fragments;
}

/**
 * Writes the `sheetPr` flags of a page setup into a worksheet part.
 *
 * @param xml Worksheet part.
 * @param setup The sheet's page setup.
 * @returns The part with `pageSetUpPr` stated; unchanged when the setup states neither flag.
 */
export function withPageSetUpPr(xml: string, setup: PageSetupModel): string {
  if (setup.fitToPage === undefined && setup.autoPageBreaks === undefined) return xml;
  const attributes: string[] = [];
  if (setup.autoPageBreaks !== undefined) attributes.push(`autoPageBreaks="${setup.autoPageBreaks ? '1' : '0'}"`);
  if (setup.fitToPage !== undefined) attributes.push(`fitToPage="${setup.fitToPage ? '1' : '0'}"`);

  const sheetPr = findElement(xml, 'sheetPr');
  if (sheetPr !== undefined) {
    const prefix = /^<((?:\w+:)?)sheetPr\b/.exec(xml.slice(sheetPr.start))?.[1] ?? '';
    const element = `<${prefix}pageSetUpPr ${attributes.join(' ')}/>`;
    const existing = childElement(sheetPr.body, 'pageSetUpPr');
    // `pageSetUpPr` is the last child `CT_SheetPr` declares.
    const body = existing === undefined ? `${sheetPr.body}${element}` : sheetPr.body.replace(existing, element);
    return replaceElement(xml, sheetPr, `<${prefix}sheetPr${sheetPr.attributes}>${body}</${prefix}sheetPr>`);
  }
  const opening = /<((?:\w+:)?)worksheet\b([^>]*?)(\/?)>/.exec(xml);
  if (opening === null) return xml;
  const prefix = opening[1] ?? '';
  const attrs = opening[2] ?? '';
  const selfClosing = opening[3] === '/';
  const element = `<${prefix}pageSetUpPr ${attributes.join(' ')}/>`;
  const sheetPrXml = `<${prefix}sheetPr>${element}</${prefix}sheetPr>`;
  if (selfClosing) {
    return `${xml.slice(0, opening.index)}<${prefix}worksheet${attrs}>${sheetPrXml}</${prefix}worksheet>${xml.slice(opening.index + opening[0].length)}`;
  }
  const at = opening.index + opening[0].length;
  return `${xml.slice(0, at)}${sheetPrXml}${xml.slice(at)}`;
}
