/**
 * Style surgery for `xl/styles.xml`: font decorations, pattern/gradient fills,
 * extended borders, alignments, cell protection, theme palettes, preserved style
 * parts (`dxfs`/`tableStyles`), and full-style interning for row/column defaults.
 */

import {
  DEFAULT_INDEXED_COLORS,
  DEFAULT_THEME_PALETTE,
  normalizeThemeColor,
  resolveStyle,
  resolveThemeColor,
  type AlignmentModel,
  type BordersModel,
  type CellProtectionModel,
  type CellStyleModel,
  type FillModel,
  type FontModel,
  type GradientFillModel,
  type ThemeColorModel,
  type UnderlineStyle,
  type WorkbookModel,
} from '@cellforge/model';
import { strFromU8, strToU8 } from 'fflate';

import {
  BORDER_SIDES,
  FALSY_VALUES,
  FONT_CHILD_ORDER,
  LIBRARY_BORDER_STYLES,
  LIBRARY_HORIZONTAL,
  LIBRARY_VERTICAL,
  PREFIX,
  PRESERVED_STYLE_ELEMENTS,
  STYLES_SEQUENCE,
  booleanAttributeOf,
  insertionPoint,
  repointStyles,
} from './ooxml-shared.js';
import {
  attributeOf,
  childElement,
  childElements,
  decodeText,
  directChildren,
  escapeAttribute,
  findElement,
  replaceElement,
  setAttribute,
  withAttribute,
} from './xml-text.js';

/**
 * What the library drops from a cell's font: italic, underline, strikethrough,
 * the underline's line style, super- and subscript, and a theme colour.
 */
export interface FontDecorations {
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  /** `double` and the accounting underlines; only with `underline`. */
  underlineStyle?: UnderlineStyle;
  vertAlign?: 'superscript' | 'subscript';
  /** The theme slot the font colour comes from. */
  colorTheme?: ThemeColorModel;
  /** Clones the writer's base font (`Calibri 11`) when the workbook restores a non-Calibri `font[0]`. */
  preserveBaseFont?: boolean;
}

/** Decorations of one worksheet, keyed by A1 reference. */
export type SheetDecorations = Map<string, FontDecorations>;

/** Decorations of a whole workbook, keyed by worksheet index. */
export type WorkbookDecorations = Map<number, SheetDecorations>;

/** Style parts of a single cell that the library cannot carry. */
export interface StyleExtras {
  fill?: FillModel;
  border?: BordersModel;
  /** Number format the cell states where its style states another. */
  numFmt?: string;
  alignment?: AlignmentModel;
  protection?: CellProtectionModel;
}

/** Extra style parts of one worksheet, keyed by A1 reference. */
export type SheetStyleExtras = Map<string, StyleExtras>;

/** Extra style parts of a workbook, keyed by worksheet index. */
export type WorkbookStyleExtras = Map<number, SheetStyleExtras>;

/** Style parts kept verbatim, keyed by the local name of the element. */
export type WorkbookPreservedStyles = Map<string, string[]>;

/** A font as read from the file: decorations plus the value of a colour the library skips. */
export interface RawFont extends FontDecorations {
  color?: string;
}

/** Style records recovered from the raw parts of a file. */
export interface RawStyleParts {
  /** Decorations of each font, by font index. */
  decorationsByFont: RawFont[];
  /** What each format record refers to, resolved to what the library let go. */
  xfs: {
    decorations?: RawFont;
    fill?: FillModel;
    border?: BordersModel;
    alignment?: AlignmentModel;
    protection?: CellProtectionModel;
  }[];
  /** Full resolved `CellStyleModel` for each `<xf>`, used for row/column default styles. */
  fullStyles: CellStyleModel[];
  /** Whether a font sets something the model has no field for. */
  fontAttributes: boolean;
  /** Style parts kept verbatim, such as the differential formats a rule uses. */
  preservedStyles: Map<string, string[]>;
  /** Whether a gradient fill had no stop to read, so it cannot be rewritten. */
  gradientFill: boolean;
  /** Whether a colour named a theme slot or palette entry nothing resolves. */
  unresolvedColors: boolean;
}

/** Palette a file's colours resolve against. */
interface ColorContext {
  palette: readonly string[];
  indexed: readonly string[];
  unresolved: boolean;
}

/** A colour element, resolved. */
interface ReadColor {
  rgb?: string;
  theme?: ThemeColorModel;
  indexed?: boolean;
}

/** First identifier a part may use for a format of its own. */
const FIRST_CUSTOM_NUM_FMT_ID = 164;

/** Standard ECMA-376 built-in number format codes for resolving row/col default styles. */
const BUILTIN_NUM_FMTS: Readonly<Record<number, string>> = {
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  12: '# ?/?',
  13: '# ??/??',
  14: 'mm-dd-yy',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'm/d/yy h:mm',
  37: '#,##0 ;(#,##0)',
  38: '#,##0 ;[Red](#,##0)',
  39: '#,##0.00;(#,##0.00)',
  40: '#,##0.00;[Red](#,##0.00)',
  45: 'mm:ss',
  46: '[h]:mm:ss',
  47: 'mmss.0',
  48: '##0.0E+0',
  49: '@',
};

/** Reads a colour element and resolves it. */
function readColor(element: string | undefined, context: ColorContext): ReadColor | undefined {
  if (element === undefined) return undefined;
  const hex = attributeOf(element, 'rgb') ?? attributeOf(element, 'argb');
  if (hex !== undefined) return { rgb: hex.toUpperCase() };
  const slot = attributeOf(element, 'theme');
  if (slot !== undefined) {
    const tint = Number(attributeOf(element, 'tint') ?? '0');
    const theme = normalizeThemeColor({ theme: Number(slot), ...(Number.isFinite(tint) ? { tint } : {}) });
    const value = theme === undefined ? undefined : resolveThemeColor(theme, context.palette);
    if (theme === undefined || value === undefined) {
      context.unresolved = true;
      return undefined;
    }
    return { rgb: value, theme };
  }
  const index = attributeOf(element, 'indexed');
  if (index !== undefined) {
    const idx = Number(index);
    // 64 = system foreground (auto), 65 = system background (auto).
    if (idx === 64 || idx === 65) return undefined;
    // 80 = tooltip background, 81 = tooltip text (used by Excel comments/templates).
    if (idx === 80) return { rgb: 'FFFFFFE1', indexed: true };
    if (idx === 81) return { rgb: 'FF000000', indexed: true };
    const value = context.indexed[idx];
    if (value === undefined) context.unresolved = true;
    return value === undefined ? undefined : { rgb: value, indexed: true };
  }
  return undefined;
}

/** Tells whether a theme reference is the plain default text colour. */
function isDefaultTextTheme(color: ReadColor | undefined): boolean {
  return color?.theme !== undefined && color.theme.theme === 1 && color.theme.tint === undefined;
}

/** Lists the direct child elements of a `<font>`. */
function fontChildren(fontXml: string): string[] {
  return directChildren(fontXml).map((child) => fontXml.slice(child.start, child.end));
}

/** Reads the decorations out of one `<font>` element. */
function decorationsOfFont(fontXml: string, context: ColorContext): RawFont {
  const decorations: RawFont = {};
  const children = fontChildren(fontXml);
  const nameOf = (child: string): string =>
    new RegExp(`^<${PREFIX}([a-zA-Z]+)`).exec(child)?.[1]?.toLowerCase() ?? '';
  const sets = (tag: string): boolean => {
    const element = children.find((child) => nameOf(child) === tag);
    if (element === undefined) return false;
    const value = attributeOf(element, 'val');
    return value === undefined || !FALSY_VALUES.has(value.toLowerCase());
  };
  if (sets('i')) decorations.italic = true;
  if (sets('u')) {
    decorations.underline = true;
    const line = attributeOf(children.find((child) => nameOf(child) === 'u') ?? '', 'val')?.toLowerCase();
    if (line === 'double') decorations.underlineStyle = 'double';
    else if (line === 'singleaccounting') decorations.underlineStyle = 'singleAccounting';
    else if (line === 'doubleaccounting') decorations.underlineStyle = 'doubleAccounting';
  }
  if (sets('strike')) decorations.strike = true;
  const align = attributeOf(children.find((child) => nameOf(child) === 'vertalign') ?? '', 'val');
  if (align === 'superscript' || align === 'subscript') decorations.vertAlign = align;
  const color = readColor(children.find((child) => nameOf(child) === 'color'), context);
  if (color?.theme !== undefined && !isDefaultTextTheme(color)) {
    decorations.colorTheme = color.theme;
    if (color.rgb !== undefined) decorations.color = color.rgb;
  } else if (color?.indexed === true && color.rgb !== undefined) {
    decorations.color = color.rgb;
  }
  return decorations;
}

/** Reads a complete `FontModel` from a `<font>` element (for row/col default styles). */
function fullFontFromXml(fontXml: string, context: ColorContext): FontModel | undefined {
  const children = fontChildren(fontXml);
  const nameOf = (child: string): string =>
    new RegExp(`^<${PREFIX}([a-zA-Z]+)`).exec(child)?.[1]?.toLowerCase() ?? '';
  const sets = (tag: string): boolean => {
    const element = children.find((child) => nameOf(child) === tag);
    if (element === undefined) return false;
    const value = attributeOf(element, 'val');
    return value === undefined || !FALSY_VALUES.has(value.toLowerCase());
  };
  const font: FontModel = {};
  const nameEl = children.find((child) => nameOf(child) === 'name');
  const nameVal = nameEl === undefined ? undefined : attributeOf(nameEl, 'val');
  if (nameVal !== undefined && nameVal !== '') font.name = decodeText(nameVal);
  const sizeEl = children.find((child) => nameOf(child) === 'sz');
  const sizeVal = sizeEl === undefined ? undefined : Number(attributeOf(sizeEl, 'val'));
  if (sizeVal !== undefined && Number.isFinite(sizeVal) && sizeVal > 0) font.size = sizeVal;
  if (sets('b')) font.bold = true;
  if (sets('i')) font.italic = true;
  if (sets('u')) {
    font.underline = true;
    const line = attributeOf(children.find((child) => nameOf(child) === 'u') ?? '', 'val')?.toLowerCase();
    if (line === 'double') font.underlineStyle = 'double';
    else if (line === 'singleaccounting') font.underlineStyle = 'singleAccounting';
    else if (line === 'doubleaccounting') font.underlineStyle = 'doubleAccounting';
  }
  if (sets('strike')) font.strike = true;
  const align = attributeOf(children.find((child) => nameOf(child) === 'vertalign') ?? '', 'val');
  if (align === 'superscript' || align === 'subscript') font.vertAlign = align;
  const color = readColor(children.find((child) => nameOf(child) === 'color'), context);
  if (color?.rgb !== undefined) font.color = color.rgb;
  if (color?.theme !== undefined && !isDefaultTextTheme(color)) font.colorTheme = color.theme;
  return Object.keys(font).length === 0 ? undefined : font;
}

/** Rebuilds a font element with the requested decorations. */
function decorateFont(fontXml: string, decorations: FontDecorations): string {
  const openMatch = new RegExp(`^<((?:\\w+:)?font)\\b([^>]*?)(/?)>`).exec(fontXml);
  const tag = openMatch?.[1] ?? 'font';
  const attrs = openMatch?.[2] ?? '';
  const children = fontChildren(fontXml);
  const nameOf = (child: string): string =>
    new RegExp(`^<${PREFIX}([a-zA-Z]+)`).exec(child)?.[1]?.toLowerCase() ?? '';
  const bold = children.filter((child) => nameOf(child) === 'b');
  const replaced = ['b', 'i', 'u', 'strike'];
  if (decorations.vertAlign !== undefined) replaced.push('vertalign');
  if (decorations.colorTheme !== undefined) replaced.push('color');
  const kept = [
    ...children.filter((child) => !replaced.includes(nameOf(child))),
    ...(decorations.vertAlign === undefined ? [] : [`<vertAlign val="${decorations.vertAlign}"/>`]),
    ...(decorations.colorTheme === undefined ? [] : [colorElementXml('color', undefined, decorations.colorTheme)!]),
  ]
    .map((child, index) => ({ child, index }))
    .sort((left, right) => {
      const rank = (name: string): number => {
        const position = FONT_CHILD_ORDER.indexOf(name);
        return position < 0 ? FONT_CHILD_ORDER.length : position;
      };
      return rank(nameOf(left.child)) - rank(nameOf(right.child)) || left.index - right.index;
    })
    .map((entry) => entry.child);

  const marks: string[] = [];
  if (decorations.italic === true) marks.push('<i/>');
  if (decorations.strike === true) marks.push('<strike/>');
  if (decorations.underline === true) {
    marks.push(decorations.underlineStyle === undefined ? '<u/>' : `<u val="${decorations.underlineStyle}"/>`);
  }

  return `<${tag}${attrs}>${[...bold, ...marks, ...kept].join('')}</${tag}>`;
}

/** Turns a decoration set into a stable key. */
function decorationKey(decorations: FontDecorations): string {
  return `${decorations.italic === true ? 'i' : ''}${decorations.underline === true ? 'u' : ''}${
    decorations.strike === true ? 's' : ''
  }|${decorations.underlineStyle ?? ''}|${decorations.vertAlign ?? ''}|${
    decorations.colorTheme === undefined ? '' : `${decorations.colorTheme.theme}/${decorations.colorTheme.tint ?? 0}`
  }|${decorations.preserveBaseFont === true ? 'base' : ''}`;
}

/** Collects the decorations the model asks for, worksheet by worksheet. */
export function decorationPlan(model: WorkbookModel): WorkbookDecorations {
  const plan: WorkbookDecorations = new Map();
  const hasCustomDefaultFont = (model.styles.preservedElements.get('defaultFont')?.length ?? 0) > 0;
  model.sheets.forEach((sheet, index) => {
    const cells: SheetDecorations = new Map();
    for (const [key, cell] of sheet.cells) {
      const font = resolveStyle(model, cell.s).font;
      if (font === undefined) continue;
      const decorations: FontDecorations = {};
      if (font.italic === true) decorations.italic = true;
      if (font.underline === true) decorations.underline = true;
      if (font.strike === true) decorations.strike = true;
      if (font.underline === true && font.underlineStyle !== undefined) decorations.underlineStyle = font.underlineStyle;
      if (font.vertAlign !== undefined) decorations.vertAlign = font.vertAlign;
      if (font.colorTheme !== undefined) decorations.colorTheme = font.colorTheme;
      if (
        hasCustomDefaultFont &&
        Object.keys(decorations).length === 0 &&
        font.bold !== true &&
        font.color === undefined &&
        (font.name === undefined || font.name === 'Calibri') &&
        (font.size === undefined || font.size === 11)
      ) {
        decorations.preserveBaseFont = true;
      }
      if (Object.keys(decorations).length > 0) cells.set(key, decorations);
    }
    if (cells.size > 0) plan.set(index, cells);
  });
  return plan;
}

/** Adds the decorations a written workbook is missing. */
export function applyDecorations(
  archive: Record<string, Uint8Array>,
  plan: WorkbookDecorations,
  partPaths: readonly (string | undefined)[],
): boolean {
  const stylesPart = archive['xl/styles.xml'];
  if (stylesPart === undefined) return false;
  const styles = strFromU8(stylesPart);
  const fonts = findElement(styles, 'fonts');
  const cellXfs = findElement(styles, 'cellXfs');
  if (fonts === undefined || cellXfs === undefined) return false;

  const fontList = childElements(fonts.body, 'font');
  const xfList = childElements(cellXfs.body, 'xf');
  if (fontList.length === 0 || xfList.length === 0) return false;

  const addedFonts = new Map<string, number>();
  const addedXfs = new Map<string, number>();
  const newFonts: string[] = [];
  const newXfs: string[] = [];
  let patched = false;

  const targetXf = (sourceId: number, decorations: FontDecorations): number | undefined => {
    const sourceXf = xfList[sourceId];
    if (sourceXf === undefined) return undefined;
    const sourceFontId = attributeOf(sourceXf, 'fontId');
    if (sourceFontId === undefined) return undefined;
    const sourceFont = fontList[Number(sourceFontId)];
    if (sourceFont === undefined) return undefined;

    const marks = decorationKey(decorations);
    const fontKey = `${sourceFontId}|${marks}`;
    let fontId = addedFonts.get(fontKey);
    if (fontId === undefined) {
      fontId = fontList.length + newFonts.length;
      newFonts.push(decorateFont(sourceFont, decorations));
      addedFonts.set(fontKey, fontId);
    }

    const xfKey = `${sourceId}|${marks}`;
    const known = addedXfs.get(xfKey);
    if (known !== undefined) return known;

    const decorated = withAttribute(
      withAttribute(sourceXf, 'fontId', String(fontId)),
      'applyFont',
      '1',
    );
    const id = xfList.length + newXfs.length;
    newXfs.push(decorated);
    addedXfs.set(xfKey, id);
    return id;
  };

  for (const [sheetIndex, cells] of [...plan.entries()].sort((left, right) => left[0] - right[0])) {
    if (repointStyles(archive, partPaths[sheetIndex], cells, targetXf)) patched = true;
  }

  if (!patched) return false;

  const withXfs = replaceElement(
    styles,
    cellXfs,
    `<cellXfs count="${xfList.length + newXfs.length}">${[...xfList, ...newXfs].join('')}</cellXfs>`,
  );
  archive['xl/styles.xml'] = strToU8(
    replaceElement(
      withXfs,
      fonts,
      `<fonts count="${fontList.length + newFonts.length}">${[...fontList, ...newFonts].join('')}</fonts>`,
    ),
  );
  return true;
}

/** Converts a model vertical alignment into the file's spelling. */
function toFileVertical(vertical: string): string {
  return vertical === 'middle' ? 'center' : vertical;
}

/** Converts a file vertical alignment into the model's spelling. */
function fromFileVertical(vertical: string): string {
  return vertical === 'center' ? 'middle' : vertical;
}

/** Writes a colour element, as a theme reference when the model holds one. */
function colorElementXml(tag: string, rgb: string | undefined, theme: ThemeColorModel | undefined): string | undefined {
  if (theme !== undefined) {
    const tint = theme.tint === undefined || theme.tint === 0 ? '' : ` tint="${String(theme.tint)}"`;
    return `<${tag} theme="${String(theme.theme)}"${tint}/>`;
  }
  return rgb === undefined ? undefined : `<${tag} rgb="${escapeAttribute(rgb)}"/>`;
}

/** Builds a `<font>` element from a `FontModel` (in `CT_Font` sequence order). */
function fontElement(font: FontModel): string {
  const parts: string[] = [];
  if (font.bold === true) parts.push('<b/>');
  if (font.italic === true) parts.push('<i/>');
  if (font.strike === true) parts.push('<strike/>');
  if (font.underline === true) {
    parts.push(font.underlineStyle === undefined ? '<u/>' : `<u val="${font.underlineStyle}"/>`);
  }
  if (font.vertAlign !== undefined) parts.push(`<vertAlign val="${font.vertAlign}"/>`);
  parts.push(`<sz val="${String(font.size ?? 11)}"/>`);
  const color = colorElementXml('color', font.color, font.colorTheme);
  if (color !== undefined) parts.push(color);
  parts.push(`<name val="${escapeAttribute(font.name ?? 'Calibri')}"/>`);
  return `<font>${parts.join('')}</font>`;
}

/** Builds a `<gradientFill>` element from the model. */
function gradientFillElement(gradient: GradientFillModel): string {
  const attributes: string[] = [];
  if (gradient.type === 'path') attributes.push('type="path"');
  for (const key of ['degree', 'left', 'right', 'top', 'bottom'] as const) {
    const value = gradient[key];
    if (value !== undefined && Number.isFinite(value)) attributes.push(`${key}="${String(value)}"`);
  }
  const stops = gradient.stops
    .map(
      (stop) =>
        `<stop position="${String(stop.position)}">${colorElementXml('color', stop.color, stop.theme) ?? '<color auto="1"/>'}</stop>`,
    )
    .join('');
  return `<fill><gradientFill${attributes.length === 0 ? '' : ` ${attributes.join(' ')}`}>${stops}</gradientFill></fill>`;
}

/** Builds a `<fill>` element from the model. */
function fillElement(fill: FillModel): string {
  if (fill.gradient !== undefined && fill.gradient.stops.length > 0) return gradientFillElement(fill.gradient);
  const pattern = fill.pattern ?? 'solid';
  const children: string[] = [];
  const foreground = colorElementXml('fgColor', fill.fgColor, fill.fgTheme);
  if (foreground !== undefined) children.push(foreground);
  const background = colorElementXml('bgColor', fill.bgColor, fill.bgTheme);
  if (background !== undefined) children.push(background);
  else if (pattern === 'solid') children.push('<bgColor indexed="64"/>');
  return `<fill><patternFill patternType="${escapeAttribute(pattern)}">${children.join('')}</patternFill></fill>`;
}

/** Builds a `<border>` element from the model. */
function borderElement(border: BordersModel): string {
  const sides = BORDER_SIDES.map((side) => {
    const edge = border[side];
    if (edge?.style === undefined) return `<${side}/>`;
    const color = colorElementXml('color', edge.color, edge.colorTheme);
    if (color === undefined) return `<${side} style="${escapeAttribute(edge.style)}"/>`;
    return `<${side} style="${escapeAttribute(edge.style)}">${color}</${side}>`;
  }).join('');
  const directions = [
    border.diagonalUp === true ? 'diagonalUp="1"' : '',
    border.diagonalDown === true ? 'diagonalDown="1"' : '',
  ].filter((attribute) => attribute !== '');
  return `<border${directions.length === 0 ? '' : ` ${directions.join(' ')}`}>${sides}</border>`;
}

/** Builds an `<alignment>` element from the model. */
function alignmentElement(alignment: AlignmentModel): string {
  const attributes: string[] = [];
  if (alignment.horizontal !== undefined) attributes.push(`horizontal="${escapeAttribute(alignment.horizontal)}"`);
  if (alignment.vertical !== undefined) {
    attributes.push(`vertical="${escapeAttribute(toFileVertical(alignment.vertical))}"`);
  }
  if (alignment.textRotation !== undefined) attributes.push(`textRotation="${alignment.textRotation}"`);
  if (alignment.wrapText === true) attributes.push('wrapText="1"');
  if (alignment.indent !== undefined) attributes.push(`indent="${alignment.indent}"`);
  if (alignment.shrinkToFit === true) attributes.push('shrinkToFit="1"');
  if (alignment.readingOrder !== undefined) attributes.push(`readingOrder="${alignment.readingOrder}"`);
  return `<alignment${attributes.length === 0 ? '' : ` ${attributes.join(' ')}`}/>`;
}

/** Builds a `<protection>` element from the model. */
function protectionElement(protection: CellProtectionModel): string {
  const attributes: string[] = [];
  if (protection.locked === false) attributes.push('locked="0"');
  else if (protection.locked === true) attributes.push('locked="1"');
  if (protection.hidden === true) attributes.push('hidden="1"');
  return `<protection${attributes.length === 0 ? '' : ` ${attributes.join(' ')}`}/>`;
}

/** Reads a `<protection>` element into the model (omitting default locked=true, hidden=false). */
function protectionFromElement(element: string | undefined): CellProtectionModel | undefined {
  if (element === undefined) return undefined;
  const locked = booleanAttributeOf(element, 'locked');
  const hidden = booleanAttributeOf(element, 'hidden');
  const protection: CellProtectionModel = {};
  if (locked === false) protection.locked = false;
  if (hidden === true) protection.hidden = true;
  return Object.keys(protection).length === 0 ? undefined : protection;
}

/** Reports whether cell protection differs from Excel's default (`locked=true, hidden=false`). */
function protectionNeedsPatch(protection: CellProtectionModel | undefined): boolean {
  if (protection === undefined) return false;
  return protection.locked === false || protection.hidden === true;
}

/** Rebuilds a cell format with the references the model needs. */
function patchXfElement(
  sourceXf: string,
  patch: { fillId?: number; borderId?: number; numFmtId?: number; alignment?: string; protection?: string },
): string {
  const opening = new RegExp(`^<${PREFIX}xf\\b([^>]*?)(/?)>`).exec(sourceXf);
  if (opening === null) return sourceXf;
  let attributes = opening[1] ?? '';
  let body =
    opening[2] === '/'
      ? ''
      : sourceXf
          .slice(opening.index + opening[0].length)
          .replace(new RegExp(`</${PREFIX}xf\\s*>\\s*$`), '');

  if (patch.fillId !== undefined) {
    attributes = setAttribute(setAttribute(attributes, 'fillId', String(patch.fillId)), 'applyFill', '1');
  }
  if (patch.borderId !== undefined) {
    attributes = setAttribute(setAttribute(attributes, 'borderId', String(patch.borderId)), 'applyBorder', '1');
  }
  if (patch.numFmtId !== undefined) {
    attributes = setAttribute(setAttribute(attributes, 'numFmtId', String(patch.numFmtId)), 'applyNumberFormat', '1');
  }
  if (patch.alignment !== undefined) {
    body = body.replace(
      new RegExp(`<${PREFIX}alignment\\b[^>]*(?:/>|>[\\s\\S]*?</${PREFIX}alignment\\s*>)`),
      '',
    );
    attributes = setAttribute(attributes, 'applyAlignment', '1');
    const beforeChild = findElement(body, 'protection') ?? findElement(body, 'extLst');
    body =
      beforeChild === undefined
        ? `${body}${patch.alignment}`
        : `${body.slice(0, beforeChild.start)}${patch.alignment}${body.slice(beforeChild.start)}`;
  }
  if (patch.protection !== undefined) {
    body = body.replace(
      new RegExp(`<${PREFIX}protection\\b[^>]*(?:/>|>[\\s\\S]*?</${PREFIX}protection\\s*>)`),
      '',
    );
    attributes = setAttribute(attributes, 'applyProtection', '1');
    const beforeChild = findElement(body, 'extLst');
    body =
      beforeChild === undefined
        ? `${body}${patch.protection}`
        : `${body.slice(0, beforeChild.start)}${patch.protection}${body.slice(beforeChild.start)}`;
  }

  return body === '' ? `<xf${attributes}/>` : `<xf${attributes}>${body}</xf>`;
}

/** Reports whether a fill is one the library would reduce to a flat colour. */
function fillNeedsPatch(fill: FillModel | undefined): boolean {
  if (fill === undefined) return false;
  if (fill.gradient !== undefined || fill.fgTheme !== undefined || fill.bgTheme !== undefined) return true;
  if (fill.bgColor !== undefined) return true;
  return fill.pattern !== undefined && fill.pattern !== 'solid';
}

/** Reports whether a border holds something the library would drop. */
function borderNeedsPatch(border: BordersModel | undefined): boolean {
  if (border === undefined) return false;
  if (border.diagonalUp === true || border.diagonalDown === true) return true;
  if (border.diagonal !== undefined) return true;
  return BORDER_SIDES.some((side) => {
    const edge = border[side];
    if (edge?.colorTheme !== undefined) return true;
    const style = edge?.style;
    return style !== undefined && !LIBRARY_BORDER_STYLES.has(style);
  });
}

/** Reports whether an alignment holds attributes the library would drop. */
function alignmentNeedsPatch(alignment: AlignmentModel | undefined): boolean {
  if (alignment === undefined) return false;
  if (alignment.horizontal !== undefined && !LIBRARY_HORIZONTAL.has(alignment.horizontal)) return true;
  if (alignment.vertical !== undefined && !LIBRARY_VERTICAL.has(alignment.vertical)) return true;
  return (
    alignment.textRotation !== undefined ||
    alignment.indent !== undefined ||
    alignment.shrinkToFit === true ||
    alignment.readingOrder !== undefined
  );
}

/** Reports whether a style holds anything the library cannot express. */
export function needsStyleExtras(style: CellStyleModel): boolean {
  return (
    fillNeedsPatch(style.fill) ||
    borderNeedsPatch(style.border) ||
    alignmentNeedsPatch(style.alignment) ||
    protectionNeedsPatch(style.protection)
  );
}

/** Collects the style parts the library cannot carry, worksheet by worksheet. */
export function styleExtrasPlan(model: WorkbookModel): WorkbookStyleExtras {
  const plan: WorkbookStyleExtras = new Map();
  model.sheets.forEach((sheet, index) => {
    const cells: SheetStyleExtras = new Map();
    for (const [key, cell] of sheet.cells) {
      const style = resolveStyle(model, cell.s);
      const extras: StyleExtras = {};
      if (fillNeedsPatch(style.fill)) extras.fill = style.fill;
      if (borderNeedsPatch(style.border)) extras.border = style.border;
      if (alignmentNeedsPatch(style.alignment)) extras.alignment = style.alignment;
      if (protectionNeedsPatch(style.protection)) extras.protection = style.protection;
      if (cell.z !== undefined && cell.z !== '' && style.numFmt !== cell.z) extras.numFmt = cell.z;
      if (Object.keys(extras).length > 0) cells.set(key, extras);
    }
    if (cells.size > 0) plan.set(index, cells);
  });
  return plan;
}

/** Adds the fills, borders, alignments, and protection a written workbook is missing. */
export function applyStyleExtras(
  archive: Record<string, Uint8Array>,
  plan: WorkbookStyleExtras,
  partPaths: readonly (string | undefined)[],
): boolean {
  const stylesPart = archive['xl/styles.xml'];
  if (stylesPart === undefined) return false;
  const styles = strFromU8(stylesPart);
  const numFmts = findElement(styles, 'numFmts');
  const fills = findElement(styles, 'fills');
  const borders = findElement(styles, 'borders');
  const cellXfs = findElement(styles, 'cellXfs');
  if (fills === undefined || borders === undefined || cellXfs === undefined) return false;

  const fillList = childElements(fills.body, 'fill');
  const borderList = childElements(borders.body, 'border');
  const xfList = childElements(cellXfs.body, 'xf');
  if (xfList.length === 0) return false;

  const numFmtList = numFmts === undefined ? [] : childElements(numFmts.body, 'numFmt');
  const numFmtIds = new Map<string, number>();
  let highestNumFmtId = 0;
  for (const element of numFmtList) {
    const id = Number(attributeOf(element, 'numFmtId'));
    const code = attributeOf(element, 'formatCode');
    if (!Number.isFinite(id)) continue;
    highestNumFmtId = Math.max(highestNumFmtId, id);
    if (code !== undefined) numFmtIds.set(decodeText(code), id);
  }

  const newFills: string[] = [];
  const newBorders: string[] = [];
  const newNumFmts: string[] = [];
  const newXfs: string[] = [];
  const knownFills = new Map<string, number>();
  const knownBorders = new Map<string, number>();
  const knownXfs = new Map<string, number>();

  const intern = (xml: string, existing: string[], added: string[], known: Map<string, number>): number => {
    const present = existing.indexOf(xml);
    if (present >= 0) return present;
    const index = known.get(xml);
    if (index !== undefined) return index;
    const id = existing.length + added.length;
    added.push(xml);
    known.set(xml, id);
    return id;
  };

  const numberFormatId = (code: string): number => {
    const present = numFmtIds.get(code);
    if (present !== undefined) return present;
    const id = Math.max(highestNumFmtId, FIRST_CUSTOM_NUM_FMT_ID - 1) + 1;
    highestNumFmtId = id;
    newNumFmts.push(`<numFmt numFmtId="${String(id)}" formatCode="${escapeAttribute(code)}"/>`);
    numFmtIds.set(code, id);
    return id;
  };

  const targetXf = (sourceId: number, extras: StyleExtras): number | undefined => {
    const sourceXf = xfList[sourceId];
    if (sourceXf === undefined) return undefined;
    const fillId =
      extras.fill === undefined ? undefined : intern(fillElement(extras.fill), fillList, newFills, knownFills);
    const borderId =
      extras.border === undefined
        ? undefined
        : intern(borderElement(extras.border), borderList, newBorders, knownBorders);
    const numFmtId = extras.numFmt === undefined ? undefined : numberFormatId(extras.numFmt);
    const alignment = extras.alignment === undefined ? undefined : alignmentElement(extras.alignment);
    const protection = extras.protection === undefined ? undefined : protectionElement(extras.protection);
    return intern(
      patchXfElement(sourceXf, {
        ...(fillId === undefined ? {} : { fillId }),
        ...(borderId === undefined ? {} : { borderId }),
        ...(numFmtId === undefined ? {} : { numFmtId }),
        ...(alignment === undefined ? {} : { alignment }),
        ...(protection === undefined ? {} : { protection }),
      }),
      xfList,
      newXfs,
      knownXfs,
    );
  };

  let patched = false;
  for (const [sheetIndex, cells] of [...plan.entries()].sort((left, right) => left[0] - right[0])) {
    if (repointStyles(archive, partPaths[sheetIndex], cells, targetXf)) patched = true;
  }
  if (!patched) return false;

  let output = styles;
  if (newXfs.length > 0) {
    output = replaceElement(
      output,
      cellXfs,
      `<cellXfs count="${xfList.length + newXfs.length}">${[...xfList, ...newXfs].join('')}</cellXfs>`,
    );
  }
  if (newBorders.length > 0) {
    output = replaceElement(
      output,
      borders,
      `<borders count="${borderList.length + newBorders.length}">${[...borderList, ...newBorders].join('')}</borders>`,
    );
  }
  if (newFills.length > 0) {
    output = replaceElement(
      output,
      fills,
      `<fills count="${fillList.length + newFills.length}">${[...fillList, ...newFills].join('')}</fills>`,
    );
  }
  if (newNumFmts.length > 0) {
    const written = `<numFmts count="${numFmtList.length + newNumFmts.length}">${[...numFmtList, ...newNumFmts].join('')}</numFmts>`;
    if (numFmts === undefined) {
      const at = insertionPoint(output, 'numFmts', STYLES_SEQUENCE);
      output = `${output.slice(0, at)}${written}${output.slice(at)}`;
    } else {
      output = replaceElement(output, numFmts, written);
    }
  }
  archive['xl/styles.xml'] = strToU8(output);
  return true;
}

/** Session that interns arbitrary `CellStyleModel` objects directly into `xl/styles.xml` (for row/col default styles). */
export interface ArchiveStyleInterner {
  intern(style: CellStyleModel): number | undefined;
  flush(): boolean;
}

/**
 * Opens `xl/styles.xml` for appending full `CellStyleModel` records (fonts, fills,
 * borders, numFmts, alignments, protection, and `cellXfs`).
 */
export function createArchiveStyleInterner(archive: Record<string, Uint8Array>): ArchiveStyleInterner | undefined {
  const stylesPart = archive['xl/styles.xml'];
  if (stylesPart === undefined) return undefined;
  const styles = strFromU8(stylesPart);
  const numFmts = findElement(styles, 'numFmts');
  const fonts = findElement(styles, 'fonts');
  const fills = findElement(styles, 'fills');
  const borders = findElement(styles, 'borders');
  const cellXfs = findElement(styles, 'cellXfs');
  if (fonts === undefined || fills === undefined || borders === undefined || cellXfs === undefined) return undefined;

  const fontList = childElements(fonts.body, 'font');
  const fillList = childElements(fills.body, 'fill');
  const borderList = childElements(borders.body, 'border');
  const xfList = childElements(cellXfs.body, 'xf');
  const numFmtList = numFmts === undefined ? [] : childElements(numFmts.body, 'numFmt');

  const numFmtIds = new Map<string, number>();
  let highestNumFmtId = 0;
  for (const [idStr, code] of Object.entries(BUILTIN_NUM_FMTS)) {
    numFmtIds.set(code, Number(idStr));
  }
  for (const element of numFmtList) {
    const id = Number(attributeOf(element, 'numFmtId'));
    const code = attributeOf(element, 'formatCode');
    if (!Number.isFinite(id)) continue;
    highestNumFmtId = Math.max(highestNumFmtId, id);
    if (code !== undefined) numFmtIds.set(decodeText(code), id);
  }

  const newFonts: string[] = [];
  const newFills: string[] = [];
  const newBorders: string[] = [];
  const newNumFmts: string[] = [];
  const newXfs: string[] = [];
  const knownFonts = new Map<string, number>();
  const knownFills = new Map<string, number>();
  const knownBorders = new Map<string, number>();
  const knownXfs = new Map<string, number>();

  const internXml = (xml: string, existing: string[], added: string[], known: Map<string, number>): number => {
    const present = existing.indexOf(xml);
    if (present >= 0) return present;
    const index = known.get(xml);
    if (index !== undefined) return index;
    const id = existing.length + added.length;
    added.push(xml);
    known.set(xml, id);
    return id;
  };

  const numberFormatId = (code: string): number => {
    if (code === 'General') return 0;
    const present = numFmtIds.get(code);
    if (present !== undefined) return present;
    const id = Math.max(highestNumFmtId, FIRST_CUSTOM_NUM_FMT_ID - 1) + 1;
    highestNumFmtId = id;
    newNumFmts.push(`<numFmt numFmtId="${String(id)}" formatCode="${escapeAttribute(code)}"/>`);
    numFmtIds.set(code, id);
    return id;
  };

  return {
    intern(style: CellStyleModel): number | undefined {
      const hasFont = style.font !== undefined && Object.values(style.font).some((v) => v !== undefined);
      const hasFill = style.fill !== undefined && Object.values(style.fill).some((v) => v !== undefined);
      const hasBorder = style.border !== undefined && Object.values(style.border).some((v) => v !== undefined);
      const hasAlignment = style.alignment !== undefined && Object.values(style.alignment).some((v) => v !== undefined);
      const hasNumFmt = style.numFmt !== undefined && style.numFmt !== '' && style.numFmt !== 'General';
      const hasProtection = protectionNeedsPatch(style.protection);
      if (!hasFont && !hasFill && !hasBorder && !hasAlignment && !hasNumFmt && !hasProtection) {
        return 0;
      }

      const fontId = hasFont ? internXml(fontElement(style.font!), fontList, newFonts, knownFonts) : 0;
      const fillId = hasFill ? internXml(fillElement(style.fill!), fillList, newFills, knownFills) : 0;
      const borderId = hasBorder ? internXml(borderElement(style.border!), borderList, newBorders, knownBorders) : 0;
      const numFmtId = hasNumFmt ? numberFormatId(style.numFmt!) : 0;

      const attrs = [
        `numFmtId="${numFmtId}"`,
        `fontId="${fontId}"`,
        `fillId="${fillId}"`,
        `borderId="${borderId}"`,
        'xfId="0"',
      ];
      if (hasNumFmt) attrs.push('applyNumberFormat="1"');
      if (hasFont) attrs.push('applyFont="1"');
      if (hasFill) attrs.push('applyFill="1"');
      if (hasBorder) attrs.push('applyBorder="1"');
      if (hasAlignment) attrs.push('applyAlignment="1"');
      if (hasProtection) attrs.push('applyProtection="1"');

      const body =
        (hasAlignment ? alignmentElement(style.alignment!) : '') +
        (hasProtection ? protectionElement(style.protection!) : '');
      const xfXml = body === '' ? `<xf ${attrs.join(' ')}/>` : `<xf ${attrs.join(' ')}>${body}</xf>`;
      return internXml(xfXml, xfList, newXfs, knownXfs);
    },
    flush(): boolean {
      if (
        newXfs.length === 0 &&
        newBorders.length === 0 &&
        newFills.length === 0 &&
        newFonts.length === 0 &&
        newNumFmts.length === 0
      ) {
        return false;
      }
      // Replace from last element in `CT_Styles` backwards to preserve offsets.
      let output = styles;
      if (newXfs.length > 0) {
        output = replaceElement(
          output,
          cellXfs,
          `<cellXfs count="${xfList.length + newXfs.length}">${[...xfList, ...newXfs].join('')}</cellXfs>`,
        );
      }
      if (newBorders.length > 0) {
        output = replaceElement(
          output,
          borders,
          `<borders count="${borderList.length + newBorders.length}">${[...borderList, ...newBorders].join('')}</borders>`,
        );
      }
      if (newFills.length > 0) {
        output = replaceElement(
          output,
          fills,
          `<fills count="${fillList.length + newFills.length}">${[...fillList, ...newFills].join('')}</fills>`,
        );
      }
      if (newFonts.length > 0) {
        output = replaceElement(
          output,
          fonts,
          `<fonts count="${fontList.length + newFonts.length}">${[...fontList, ...newFonts].join('')}</fonts>`,
        );
      }
      if (newNumFmts.length > 0) {
        const written = `<numFmts count="${numFmtList.length + newNumFmts.length}">${[...numFmtList, ...newNumFmts].join('')}</numFmts>`;
        if (numFmts === undefined) {
          const at = insertionPoint(output, 'numFmts', STYLES_SEQUENCE);
          output = `${output.slice(0, at)}${written}${output.slice(at)}`;
        } else {
          output = replaceElement(output, numFmts, written);
        }
      }
      archive['xl/styles.xml'] = strToU8(output);
      return true;
    },
  };
}

/** Reads one colour element into the model's hex form. */
export function colorOfElement(element: string | undefined): string | undefined {
  if (element === undefined) return undefined;
  const hex = attributeOf(element, 'rgb') ?? attributeOf(element, 'argb');
  return hex === undefined ? undefined : hex.toUpperCase();
}

/** Reads an `<alignment>` element into the model. */
function alignmentFromElement(element: string | undefined): AlignmentModel | undefined {
  if (element === undefined) return undefined;
  const alignment: AlignmentModel = {};
  const horizontal = attributeOf(element, 'horizontal');
  if (horizontal !== undefined) alignment.horizontal = horizontal;
  const vertical = attributeOf(element, 'vertical');
  if (vertical !== undefined) alignment.vertical = fromFileVertical(vertical);
  const textRotation = attributeOf(element, 'textRotation');
  if (textRotation !== undefined) alignment.textRotation = Number(textRotation);
  if (booleanAttributeOf(element, 'wrapText') === true) alignment.wrapText = true;
  const indent = attributeOf(element, 'indent');
  if (indent !== undefined) alignment.indent = Number(indent);
  if (booleanAttributeOf(element, 'shrinkToFit') === true) alignment.shrinkToFit = true;
  const readingOrder = attributeOf(element, 'readingOrder');
  if (readingOrder !== undefined) alignment.readingOrder = Number(readingOrder);
  return Object.keys(alignment).length === 0 ? undefined : alignment;
}

/** Reports whether a font sets something the model still has no field for. */
function fontHoldsUnrepresentableAttributes(fontXml: string): boolean {
  for (const child of fontChildren(fontXml)) {
    const name = new RegExp(`^<${PREFIX}([a-zA-Z]+)`).exec(child)?.[1]?.toLowerCase() ?? '';
    if (['outline', 'shadow', 'condense', 'extend'].includes(name)) {
      const value = attributeOf(child, 'val');
      if (value === undefined || !FALSY_VALUES.has(value.toLowerCase())) return true;
    }
  }
  return false;
}

/** Reads a `<gradientFill>` element. */
function readGradientFill(fill: string, context: ColorContext): GradientFillModel | undefined {
  const element = findElement(fill, 'gradientFill');
  if (element === undefined) return undefined;
  const opening = `<gradientFill${element.attributes}>`;
  const number = (name: string): number | undefined => {
    const raw = attributeOf(opening, name);
    const value = raw === undefined ? NaN : Number(raw);
    return Number.isFinite(value) ? value : undefined;
  };
  const stops = childElements(element.body, 'stop').flatMap((stop) => {
    const position = Number(attributeOf(stop, 'position') ?? '0');
    const color = readColor(childElement(stop, 'color'), context);
    if (!Number.isFinite(position) || color === undefined) return [];
    return [
      {
        position,
        ...(color.rgb === undefined ? {} : { color: color.rgb }),
        ...(color.theme === undefined ? {} : { theme: color.theme }),
      },
    ];
  });
  if (stops.length === 0) return undefined;
  const type = attributeOf(opening, 'type');
  const degree = number('degree');
  const left = number('left');
  const right = number('right');
  const top = number('top');
  const bottom = number('bottom');
  return {
    ...(type === 'path' ? { type: 'path' as const } : {}),
    ...(degree === undefined ? {} : { degree }),
    ...(left === undefined ? {} : { left }),
    ...(right === undefined ? {} : { right }),
    ...(top === undefined ? {} : { top }),
    ...(bottom === undefined ? {} : { bottom }),
    stops,
  };
}

/** Reads the colour palette a file's styles override. */
export function readIndexedColors(xml: string): readonly string[] {
  const custom = childElements(findElement(xml, 'indexedColors')?.body ?? '', 'rgbColor').map((entry) =>
    (attributeOf(entry, 'rgb') ?? '').toUpperCase(),
  );
  return custom.length >= 56 && custom.every((value) => /^[0-9A-F]{8}$/.test(value))
    ? custom
    : DEFAULT_INDEXED_COLORS;
}

/** Reads the parts of `styles.xml` the library reduces, plus full `CellStyleModel` records per `<xf>`. */
export function readRawStyles(xml: string, palette: readonly string[] = DEFAULT_THEME_PALETTE): RawStyleParts {
  const parts: RawStyleParts = {
    decorationsByFont: [],
    xfs: [],
    fullStyles: [],
    fontAttributes: false,
    preservedStyles: new Map(),
    gradientFill: false,
    unresolvedColors: false,
  };
  const context: ColorContext = { palette, indexed: readIndexedColors(xml), unresolved: false };

  const preservedStyleSet = new Set<string>(PRESERVED_STYLE_ELEMENTS);
  for (const child of directChildren(xml)) {
    if (!preservedStyleSet.has(child.name)) continue;
    const fragment = xml.slice(child.start, child.end);
    const list = parts.preservedStyles.get(child.name);
    if (list === undefined) parts.preservedStyles.set(child.name, [fragment]);
    else list.push(fragment);
  }

  const numFmtMap = new Map<number, string>();
  for (const [idStr, code] of Object.entries(BUILTIN_NUM_FMTS)) {
    numFmtMap.set(Number(idStr), code);
  }
  for (const entry of childElements(findElement(xml, 'numFmts')?.body ?? '', 'numFmt')) {
    const id = Number(attributeOf(entry, 'numFmtId'));
    const code = attributeOf(entry, 'formatCode');
    if (Number.isFinite(id) && code !== undefined && code !== '') {
      numFmtMap.set(id, decodeText(code));
    }
  }

  const fontElements = childElements(findElement(xml, 'fonts')?.body ?? '', 'font');
  parts.decorationsByFont = fontElements.map((font) => decorationsOfFont(font, context));
  const fullFonts = fontElements.map((font) => fullFontFromXml(font, context));
  parts.fontAttributes = fontElements.some(fontHoldsUnrepresentableAttributes);
  const baseFontXml = fontElements[0];
  const baseFont = fullFonts[0];
  if (
    baseFontXml !== undefined &&
    baseFont !== undefined &&
    ((baseFont.name !== undefined && baseFont.name !== 'Calibri') ||
      (baseFont.size !== undefined && baseFont.size !== 11))
  ) {
    parts.preservedStyles.set('defaultFont', [baseFontXml]);
  }

  const deltaFills: (FillModel | undefined)[] = [];
  const fullFills: (FillModel | undefined)[] = [];
  for (const fill of childElements(findElement(xml, 'fills')?.body ?? '', 'fill')) {
    if (findElement(fill, 'gradientFill') !== undefined) {
      const gradient = readGradientFill(fill, context);
      if (gradient === undefined) {
        parts.gradientFill = true;
        deltaFills.push(undefined);
        fullFills.push(undefined);
      } else {
        const first = gradient.stops[0]!;
        const modelFill: FillModel = { gradient, ...(first.color === undefined ? {} : { fgColor: first.color }) };
        deltaFills.push(modelFill);
        fullFills.push(modelFill);
      }
      continue;
    }
    const patternFill = childElement(fill, 'patternFill');
    const pattern = patternFill === undefined ? undefined : attributeOf(patternFill, 'patternType');
    const foreground = readColor(childElement(patternFill ?? '', 'fgColor'), context);
    const background = readColor(childElement(patternFill ?? '', 'bgColor'), context);
    if (pattern === undefined || pattern === 'none') {
      deltaFills.push(undefined);
      fullFills.push(undefined);
      continue;
    }
    const completeFill: FillModel | undefined =
      pattern === 'solid' && foreground === undefined && background === undefined
        ? undefined
        : {
            pattern,
            ...(foreground?.rgb === undefined ? {} : { fgColor: foreground.rgb }),
            ...(foreground?.theme === undefined ? {} : { fgTheme: foreground.theme }),
            ...(background?.rgb === undefined ? {} : { bgColor: background.rgb }),
            ...(background?.theme === undefined ? {} : { bgTheme: background.theme }),
          };
    fullFills.push(completeFill);
    if (pattern === 'solid') {
      if (
        foreground !== undefined &&
        foreground.theme === undefined &&
        foreground.indexed !== true &&
        background?.rgb === undefined &&
        background?.theme === undefined
      ) {
        deltaFills.push(undefined);
        continue;
      }
      deltaFills.push(completeFill);
      continue;
    }
    deltaFills.push(completeFill);
  }

  const deltaBorders: (BordersModel | undefined)[] = [];
  const fullBorders: (BordersModel | undefined)[] = [];
  for (const border of childElements(findElement(xml, 'borders')?.body ?? '', 'border')) {
    const parsed: BordersModel = {};
    let recoversColor = false;
    for (const side of BORDER_SIDES) {
      const edge = childElement(border, side);
      const style = edge === undefined ? undefined : attributeOf(edge, 'style');
      if (edge === undefined || style === undefined) continue;
      const color = readColor(childElement(edge, 'color'), context);
      const themed = color?.theme !== undefined && !isDefaultTextTheme(color);
      if (themed || color?.indexed === true) recoversColor = true;
      parsed[side] = {
        style,
        ...(color?.rgb === undefined ? {} : { color: color.rgb }),
        ...(themed ? { colorTheme: color!.theme! } : {}),
      };
    }
    if (booleanAttributeOf(border, 'diagonalUp') === true) parsed.diagonalUp = true;
    if (booleanAttributeOf(border, 'diagonalDown') === true) parsed.diagonalDown = true;
    fullBorders.push(Object.keys(parsed).length > 0 ? parsed : undefined);
    deltaBorders.push(borderNeedsPatch(parsed) || recoversColor ? parsed : undefined);
  }

  for (const xf of childElements(findElement(xml, 'cellXfs')?.body ?? '', 'xf')) {
    const fontId = Number(attributeOf(xf, 'fontId') ?? '-1');
    const fillId = Number(attributeOf(xf, 'fillId') ?? '-1');
    const borderId = Number(attributeOf(xf, 'borderId') ?? '-1');
    const numFmtId = Number(attributeOf(xf, 'numFmtId') ?? '0');
    const applyFont = booleanAttributeOf(xf, 'applyFont');
    const applyFill = booleanAttributeOf(xf, 'applyFill');
    const applyBorder = booleanAttributeOf(xf, 'applyBorder');
    const applyProtection = booleanAttributeOf(xf, 'applyProtection');

    const decorations = parts.decorationsByFont[fontId];
    const fill = applyFill === false ? undefined : deltaFills[fillId];
    const border = deltaBorders[borderId];
    const alignment = alignmentFromElement(childElement(xf, 'alignment'));
    const protection = applyProtection === false ? undefined : protectionFromElement(childElement(xf, 'protection'));
    parts.xfs.push({
      ...(decorations === undefined || Object.keys(decorations).length === 0 ? {} : { decorations }),
      ...(fill === undefined ? {} : { fill }),
      ...(border === undefined ? {} : { border }),
      ...(alignment === undefined || !alignmentNeedsPatch(alignment) ? {} : { alignment }),
      ...(protection === undefined ? {} : { protection }),
    });

    const fullStyle: CellStyleModel = {};
    const fullFont = applyFont === false ? undefined : fullFonts[fontId];
    if (fullFont !== undefined) fullStyle.font = fullFont;
    // Standard fillId 1 (`gray125`) is ignored unless `applyFill="1"`.
    const fullFill = applyFill === false || (fillId === 1 && applyFill !== true) ? undefined : fullFills[fillId];
    if (fullFill !== undefined) fullStyle.fill = fullFill;
    const fullBorder = applyBorder === false ? undefined : fullBorders[borderId];
    if (fullBorder !== undefined) fullStyle.border = fullBorder;
    if (alignment !== undefined) fullStyle.alignment = alignment;
    if (numFmtId > 0) {
      const code = numFmtMap.get(numFmtId);
      if (code !== undefined && code !== 'General') fullStyle.numFmt = code;
    }
    if (protection !== undefined) fullStyle.protection = protection;
    parts.fullStyles.push(fullStyle);
  }
  parts.unresolvedColors = context.unresolved;

  return parts;
}

/** Reads the twelve colours of a theme part (`xl/theme/theme1.xml`). */
export function readThemePalette(xml: string): string[] | undefined {
  const scheme = findElement(xml, 'clrScheme');
  if (scheme === undefined) return undefined;
  const slot = (name: string): string | undefined => {
    const element = findElement(scheme.body, name);
    if (element === undefined) return undefined;
    const value =
      /<(?:\w+:)?srgbClr\b[^>]*\bval="([0-9A-Fa-f]{6})"/.exec(element.body)?.[1] ??
      /<(?:\w+:)?sysClr\b[^>]*\blastClr="([0-9A-Fa-f]{6})"/.exec(element.body)?.[1];
    return value === undefined ? undefined : `FF${value.toUpperCase()}`;
  };
  const order = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
  const colors = order.map(slot);
  return colors.every((color) => color !== undefined) ? (colors as string[]) : undefined;
}

/** Collects the style parts the model carries verbatim. */
export function preservedStylesPlan(model: WorkbookModel): WorkbookPreservedStyles {
  const plan: WorkbookPreservedStyles = new Map();
  for (const name of [...PRESERVED_STYLE_ELEMENTS, 'defaultFont']) {
    const fragments = (model.styles.preservedElements.get(name) ?? []).filter((fragment) => fragment.trim() !== '');
    if (fragments.length > 0) plan.set(name, fragments);
  }
  return plan;
}

/** Puts the style parts the model carries verbatim back into `styles.xml`. */
export function applyPreservedStyles(archive: Record<string, Uint8Array>, plan: WorkbookPreservedStyles): boolean {
  if (plan.size === 0) return false;
  const stylesPart = archive['xl/styles.xml'];
  if (stylesPart === undefined) return false;

  let xml = strFromU8(stylesPart);
  let changed = false;
  const existingChildren = new Set(directChildren(xml).map((child) => child.name));
  const byPosition = new Map<number, string[]>();
  for (const name of PRESERVED_STYLE_ELEMENTS) {
    const fragments = plan.get(name);
    if (fragments === undefined || fragments.length === 0) continue;
    if (existingChildren.has(name)) continue;

    const at = insertionPoint(xml, name, STYLES_SEQUENCE);
    byPosition.set(at, [...(byPosition.get(at) ?? []), ...fragments]);
  }
  if (byPosition.size > 0) {
    for (const at of [...byPosition.keys()].sort((left, right) => right - left)) {
      xml = `${xml.slice(0, at)}${byPosition.get(at)!.join('')}${xml.slice(at)}`;
    }
    changed = true;
  }

  const defaultFont = plan.get('defaultFont')?.[0];
  if (defaultFont !== undefined) {
    const fonts = findElement(xml, 'fonts');
    if (fonts !== undefined) {
      const fontList = childElements(fonts.body, 'font');
      if (fontList.length > 0 && fontList[0] !== defaultFont) {
        const updatedFonts = [defaultFont, ...fontList.slice(1)];
        xml = replaceElement(xml, fonts, `<fonts count="${updatedFonts.length}">${updatedFonts.join('')}</fonts>`);
        changed = true;
      }
    }
  }

  if (!changed) return false;
  archive['xl/styles.xml'] = strToU8(xml);
  return true;
}
