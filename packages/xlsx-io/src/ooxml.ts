/**
 * Minimal OOXML surgery for what `xlsx-format` does not carry.
 *
 * The library reads and writes bold, size, colour, fills, borders, alignments,
 * and number formats, but italic, underline, and strikethrough fall out of both
 * directions: its style reader only picks `b` out of a `<font>`, and its style
 * writer emits only `<b/>`. Dropping three attributes that the toolbar offers
 * would break the promise the project is built on, so this module patches the
 * two parts involved — `xl/styles.xml` and the worksheet parts — and leaves every
 * other entry of the archive untouched.
 *
 * Writing appends one font and one cell format per decorated combination and
 * repoints only the cells that ask for them, so the indices the library assigned
 * keep their meaning. Reading recovers the same three attributes off the raw XML.
 *
 * Split in progress (audit C1 / roadmap phase 4 / S11):
 * - `archive.ts` — bounded ZIP decompression
 * - `library-repairs.ts` — pre-read workarounds for `xlsx-format` regex gaps
 * - `xml-text.ts` — shared XML scanners, part-size budget, linear attribute lookup
 * - this file — styles, views/structure, preserved parts, relationships, patch
 *
 * Further extraction (styles / structure / preserved / relationships) stays on
 * the phase-4 track; the public surface is unchanged.
 */

import {
  DEFAULT_INDEXED_COLORS,
  DEFAULT_THEME_PALETTE,
  cloneStyle,
  internStyle,
  normalizeThemeColor,
  resolveStyle,
  resolveThemeColor,
  type AlignmentModel,
  type BordersModel,
  type CellStyleModel,
  type DocumentPropsModel,
  type FillModel,
  type GradientFillModel,
  type PageSetupModel,
  type PreservedRelationshipModel,
  type SelectionModel,
  type SplitPanesModel,
  type ThemeColorModel,
  type UnderlineStyle,
  type WorkbookModel,
  type SheetViewMode,
} from '@cellforge/model';
import { strFromU8, strToU8, zipSync } from 'fflate';

import { ArchiveLimitError, safeUnzip } from './archive.js';
import {
  liftPageSetup,
  pageSetupFragments,
  splitPageSetUpPr,
  withPageSetUpPr,
  type SheetPrFlags,
} from './page-setup.js';
import {
  XML_PREFIX,
  assertXmlBudget,
  attributeOf,
  childElement,
  childElements,
  decodeText,
  escapeAttribute,
  escapeText,
  findElement,
  replaceElement,
  setAttribute,
  withAttribute,
} from './xml-text.js';

export { readableArchive } from './library-repairs.js';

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
}

/** Decorations of one worksheet, keyed by A1 reference. */
export type SheetDecorations = Map<string, FontDecorations>;

/** Decorations of a whole workbook, keyed by worksheet index. */
export type WorkbookDecorations = Map<number, SheetDecorations>;

/** Edits {@link patchWorkbookArchive} can apply to a written archive. */
export interface ArchivePatches {
  /** Decorations to add, from {@link decorationPlan}. */
  decorations?: WorkbookDecorations;
  /** Pattern fills, borders, and alignments to add, from {@link styleExtrasPlan}. */
  styleExtras?: WorkbookStyleExtras;
  /** Columns, grouping, and default sizes to write, from {@link structurePlan}. */
  structure?: WorkbookStructure;
  /** Elements the model carries verbatim to restore, from {@link preservedPlan}. */
  preserved?: WorkbookPreserved;
  /** Tab colours to write, from {@link tabColorPlan}. */
  tabColors?: WorkbookTabColors;
  /** Whether each sheet is fitted to pages (`pageSetUpPr`), from {@link pageSetUpPrPlan}. */
  pageSetUpPr?: WorkbookPageSetUpPr;
  /** Namespace declarations to state on the worksheet roots, from the model. */
  sheetNamespaces?: WorkbookSheetNamespaces;
  /** Style parts to restore, from {@link preservedStylesPlan}. */
  preservedStyles?: WorkbookPreservedStyles;
  /** Archive entries to copy back, from `WorkbookModel.preservedParts`. */
  preservedParts?: PreservedParts;
  /** Content types the source file declared, merged into the written ones. */
  preservedContentTypes?: string;
  /** Relationships to restore, from {@link relationshipsPlan}. */
  relationships?: WorkbookRelationships;
  /** `workbook.xml` elements and relationships to restore, from {@link workbookPartsPlan}. */
  workbookParts?: WorkbookParts;
  /** Document properties to write into `docProps/core.xml`. */
  coreProperties?: DocumentPropsModel;
  /** Ask readers to recompute every formula on open. */
  fullRecalculation?: boolean;
}

/** Namespace prefixes Excel and the writer may use are both accepted. */
const PREFIX = XML_PREFIX;

/** One `<c …>` element, empty or holding a value, in any namespace. */
const CELL_ELEMENT = new RegExp(
  `<${PREFIX}c\\b[^>]*/>|<${PREFIX}c\\b[^>]*>[\\s\\S]*?</${PREFIX}c\\s*>`,
  'g',
);

/** One `<row>` element, empty or holding cells, in any namespace. */
const ROW_ELEMENT = new RegExp(
  `<${PREFIX}row\\b[^>]*/>|<${PREFIX}row\\b[^>]*>[\\s\\S]*?</${PREFIX}row\\s*>`,
  'g',
);

/** Child elements of a font, used to rebuild one in schema order. */
const FONT_CHILD = new RegExp(
  `<${PREFIX}[a-zA-Z]+\\b[^>]*/>|<${PREFIX}[a-zA-Z]+\\b[^>]*>[\\s\\S]*?</${PREFIX}[a-zA-Z]+\\s*>`,
  'g',
);

/**
 * Order `CT_Font` declares its children in.
 *
 * A `<font>` is a sequence, not a bag: Excel accepts a tolerant order, but a
 * rebuilt font is written in the declared one so the file stays valid for
 * stricter readers as well.
 */
const FONT_CHILD_ORDER = ['vertalign', 'sz', 'color', 'name', 'family', 'charset', 'scheme'];

/** Attributes that say "explicitly absent", which Excel writes as `val="0"`. */
const FALSY_VALUES = new Set(['0', 'false', 'none']);

/**
 * Attributes of `<sheetView>` this application writes from the model.
 *
 * `workbookViewId` and `tabSelected` are on the list although no field carries
 * them: the library writes them, from the workbook's own state, and a copy kept
 * from the file would contradict it.
 */
const NAMED_VIEW_ATTRIBUTES = new Set([
  'showGridLines',
  'zoomScale',
  'rightToLeft',
  'showZeros',
  'showFormulas',
  'showRowColHeaders',
  'view',
  'zoomScaleNormal',
  'workbookViewId',
  'tabSelected',
]);

/**
 * Reports whether an element says nothing but the tab colour the model carries.
 *
 * Keeping both would state the same thing twice: every file read would hand back
 * a fragment the writer already produces from the model, and comparing a built
 * model with a read one would report a difference that is not one.
 *
 * @param fragment Element kept verbatim.
 * @param name Local name of that element.
 * @param tabColor Tab colour the model holds, when it holds one.
 * @returns `true` when the fragment adds nothing.
 */
function repeatsTabColor(fragment: string, name: string, tabColor: string | undefined): boolean {
  if (name !== 'sheetPr' || tabColor === undefined) return false;
  const inner = fragment
    .replace(new RegExp(`^<${PREFIX}sheetPr\\b[^>]*>`), '')
    .replace(new RegExp(`</${PREFIX}sheetPr\\s*>$`), '')
    .trim();
  return inner === '' || /^<tabColor\b[^>]*\/?>$/.test(inner);
}


/**
 * Reads the document properties the library leaves behind.
 *
 * The library knows three of the eight fields this model carries — it reads four
 * and writes three — so a creator, a description, a last modifier, and the two
 * dates came back missing from every file that stated them.
 *
 * @param model Workbook being filled.
 * @param xml Core properties part.
 */
function readCoreProperties(model: WorkbookModel, xml: string): void {
  /**
   * Reads one property, leaving the model's value alone when the file is silent.
   *
   * @param field Property to fill.
   * @param local Local name of the element holding it.
   */
  const assign = (field: keyof DocumentPropsModel, local: string): void => {
    const element = new RegExp(`<${PREFIX}${local}\\b[^>]*>([\\s\\S]*?)</${PREFIX}${local}\\s*>`).exec(xml);
    const value = element?.[1];
    if (value !== undefined && value !== '') model.props[field] = decodeText(value);
  };
  assign('created', 'created');
  assign('creator', 'creator');
  assign('description', 'description');
  assign('keywords', 'keywords');
  assign('lastModifiedBy', 'lastModifiedBy');
  assign('modified', 'modified');
  assign('subject', 'subject');
  assign('title', 'title');
}

/**
 * Reads a boolean attribute, telling "absent" from "false".
 *
 * The distinction matters everywhere a default exists: a file that says nothing
 * and a file that says `0` do not mean the same thing, and a model that answered
 * `false` for both would hand every save a statement the file never made.
 *
 * @param xml Element to read.
 * @param name Attribute name.
 * @returns The value, or `undefined` when the attribute is not there.
 */
function booleanAttributeOf(xml: string, name: string): boolean | undefined {
  const value = attributeOf(xml, name);
  return value === undefined ? undefined : !FALSY_VALUES.has(value.toLowerCase());
}

/** Border sides in the order `CT_Border` declares them. */
const BORDER_SIDES = ['left', 'right', 'top', 'bottom', 'diagonal'] as const;

/** Border styles the library carries on its own. */
const LIBRARY_BORDER_STYLES = new Set(['thin', 'medium']);

/** Horizontal alignments the library carries on its own. */
const LIBRARY_HORIZONTAL = new Set(['left', 'center', 'right']);

/** Vertical alignments the library carries on its own. */
const LIBRARY_VERTICAL = new Set(['top', 'middle', 'bottom']);

/**
 * Worksheet elements this layer keeps verbatim.
 *
 * The model has no representation for any of them, so there is nothing to
 * interpret and nothing to translate: the fragment a file carried is the
 * fragment that goes back — and the reference it holds, such as `<drawing
 * r:id="rId1"/>`, is what makes the drawing part reachable at all.
 *
 * Elements the writer produces from the model are absent from this list:
 * `dimension`, `sheetViews`, `sheetFormatPr`, `cols`, `sheetData`, `mergeCells`
 * and `autoFilter`. They are declared in the order `CT_Worksheet` requires,
 * which is also the order they are written in.
 */
const PRESERVED_ELEMENTS = [
  'sheetPr',
  'sheetCalcPr',
  'sheetProtection',
  'protectedRanges',
  'scenarios',
  'sortState',
  'dataConsolidate',
  'customSheetViews',
  'phoneticPr',
  'conditionalFormatting',
  'dataValidations',
  'hyperlinks',
  'printOptions',
  'pageMargins',
  'pageSetup',
  'headerFooter',
  'rowBreaks',
  'colBreaks',
  'customProperties',
  'cellWatches',
  'ignoredErrors',
  'smartTags',
  'drawing',
  'legacyDrawing',
  'legacyDrawingHF',
  'picture',
  'oleObjects',
  'controls',
  'webPublishItems',
  'tableParts',
  'extLst',
] as const;

/**
 * Workbook elements this layer keeps verbatim.
 *
 * `<pivotCaches>` and `<externalReferences>` are why this exists: they are the
 * only things that name a pivot cache or an external link, and they live in the
 * one part the writer regenerates. The elements the writer produces — `sheets`,
 * `definedNames`, `calcPr`, `workbookPr` — are absent from this list.
 */
const PRESERVED_WORKBOOK_ELEMENTS = [
  'fileVersion',
  'fileSharing',
  'workbookProtection',
  'bookViews',
  'functionGroups',
  'externalReferences',
  'oleSize',
  'customWorkbookViews',
  'pivotCaches',
  'smartTagPr',
  'smartTagTypes',
  'webPublishing',
  'fileRecoveryPr',
  'webPublishObjects',
  'extLst',
] as const;

/** Child sequence of `CT_Workbook`, used to place a kept element back. */
const WORKBOOK_SEQUENCE = [
  'fileVersion',
  'fileSharing',
  'workbookPr',
  'workbookProtection',
  'bookViews',
  'sheets',
  'functionGroups',
  'externalReferences',
  'definedNames',
  'calcPr',
  'oleSize',
  'customWorkbookViews',
  'pivotCaches',
  'smartTagPr',
  'smartTagTypes',
  'webPublishing',
  'fileRecoveryPr',
  'webPublishObjects',
  'extLst',
];

/**
 * Style parts this layer keeps verbatim.
 *
 * The model interprets `cellXfs` and nothing else; a differential format has no
 * representation at all, and a conditional formatting rule cannot live without
 * the one it names.
 */
const PRESERVED_STYLE_ELEMENTS = ['dxfs', 'tableStyles'] as const;

/** Child sequence of `CT_Styles`, used to put a kept part back where it belongs. */
const STYLES_SEQUENCE = [
  'numFmts',
  'fonts',
  'fills',
  'borders',
  'cellStyleXfs',
  'cellXfs',
  'cellStyles',
  'dxfs',
  'tableStyles',
  'colors',
  'extLst',
];

/**
 * Child sequence of `CT_Worksheet`, used to put a preserved element back where
 * the schema declares it.
 *
 * Getting this wrong produces a file that Excel may refuse to open, which is a
 * worse outcome than the loss the layer exists to prevent.
 */
export const WORKSHEET_SEQUENCE = [
  'sheetPr',
  'dimension',
  'sheetViews',
  'sheetFormatPr',
  'cols',
  'sheetData',
  'sheetCalcPr',
  'sheetProtection',
  'protectedRanges',
  'scenarios',
  'autoFilter',
  'sortState',
  'dataConsolidate',
  'customSheetViews',
  'mergeCells',
  'phoneticPr',
  'conditionalFormatting',
  'dataValidations',
  'hyperlinks',
  'printOptions',
  'pageMargins',
  'pageSetup',
  'headerFooter',
  'rowBreaks',
  'colBreaks',
  'customProperties',
  'cellWatches',
  'ignoredErrors',
  'smartTags',
  'drawing',
  'legacyDrawing',
  'legacyDrawingHF',
  'picture',
  'oleObjects',
  'controls',
  'webPublishItems',
  'tableParts',
  'extLst',
];

/**
 * Reads the `Id → Target` pairs of a relationships part.
 *
 * @param xml Relationships document.
 * @returns The targets, keyed by relationship id.
 */
function relationshipsOf(xml: string): Map<string, string> {
  const targets = new Map<string, string>();
  for (const relationship of childElements(xml, 'Relationship')) {
    const id = attributeOf(relationship, 'Id');
    const target = attributeOf(relationship, 'Target');
    if (id !== undefined && target !== undefined) targets.set(id, target);
  }
  return targets;
}

/**
 * Normalizes a relationship target into an archive entry name.
 *
 * @param target Target as the relationship states it.
 * @returns The entry name.
 */
function partNameOf(target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  return target.startsWith('xl/') ? target : `xl/${target}`;
}

/**
 * Lists the worksheet parts in workbook order.
 *
 * `sheet1.xml` is not necessarily the first sheet: Excel numbers the parts in
 * creation order while the workbook lists its sheets in tab order. The
 * relationships file is what ties the two together, and getting it wrong would
 * apply a correction to the wrong worksheet — worse than not applying it.
 *
 * @param archive Decompressed archive.
 * @returns One part name per sheet, `undefined` where the part is missing.
 */
export function sheetPartPaths(archive: Record<string, Uint8Array>): (string | undefined)[] {
  const workbookPart = archive['xl/workbook.xml'];
  const relsPart = archive['xl/_rels/workbook.xml.rels'];
  const paths: (string | undefined)[] = [];

  if (workbookPart !== undefined && relsPart !== undefined) {
    const targets = relationshipsOf(strFromU8(relsPart));
    const sheets = findElement(strFromU8(workbookPart), 'sheets');
    for (const sheet of childElements(sheets?.body ?? '', 'sheet')) {
      const id = attributeOf(sheet, 'r:id') ?? attributeOf(sheet, 'id');
      const target = id === undefined ? undefined : targets.get(id);
      paths.push(target === undefined ? undefined : partNameOf(target));
    }
    if (paths.length > 0 && paths.every((path) => path !== undefined && archive[path] !== undefined)) {
      return paths;
    }
  }

  // A file whose relationships are missing or unusable falls back to numbering.
  return Object.keys(archive)
    .filter((name) => /^xl\/worksheets\/sheet\d+\.xml$/.test(name))
    .sort((left, right) => worksheetNumberOf(left) - worksheetNumberOf(right));
}

/**
 * Reads the number out of a `sheetN.xml` entry name.
 *
 * @param name Entry name.
 * @returns The number, or 0 when the name does not carry one.
 */
function worksheetNumberOf(name: string): number {
  const match = /sheet(\d+)\.xml$/.exec(name);
  return match === null ? 0 : Number(match[1]);
}


/** Palette a file's colours resolve against. */
interface ColorContext {
  /** The twelve theme colours, in the order styles index them. */
  palette: readonly string[];
  /** The 64 indexed colours, the file's own when it overrides them. */
  indexed: readonly string[];
  /** Set when a colour named a slot nothing could resolve. */
  unresolved: boolean;
}

/** Context for a file that states no theme and no custom palette. */
function defaultColorContext(): ColorContext {
  return { palette: DEFAULT_THEME_PALETTE, indexed: DEFAULT_INDEXED_COLORS, unresolved: false };
}

/** A colour element, resolved. */
interface ReadColor {
  /** ARGB value; absent when the element names nothing resolvable (automatic, system). */
  rgb?: string;
  /** Theme reference, when the colour comes from the theme. */
  theme?: ThemeColorModel;
  /** The colour was a legacy palette index, which is written back as a value. */
  indexed?: boolean;
}

/**
 * Reads a colour element and resolves it.
 *
 * An explicit value is taken as it is, a theme colour is resolved against the
 * file's palette *and* kept as a reference, and a legacy palette index is
 * resolved to its value. `auto` and the system colour (`indexed="64"`) name no
 * value, which is what the model also says by leaving the colour out.
 *
 * @param element Colour element, when present.
 * @param context Palette to resolve against; flagged when a colour is unresolvable.
 * @returns What the element states, or `undefined` when it states nothing.
 */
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
    const value = context.indexed[Number(index)];
    // 64 is the system foreground and has no value of its own.
    if (value === undefined && Number(index) !== 64) context.unresolved = true;
    return value === undefined ? undefined : { rgb: value, indexed: true };
  }
  return undefined;
}

/**
 * Tells whether a theme reference is the plain default text colour.
 *
 * Every default font and thin border in a file names `theme="1"`; recording it
 * would add a field to every style for nothing.
 *
 * @param color Colour read from a font or a border.
 * @returns `true` for the unmodified dark-1 slot.
 */
function isDefaultTextTheme(color: ReadColor | undefined): boolean {
  return color?.theme !== undefined && color.theme.theme === 1 && color.theme.tint === undefined;
}

/**
 * Reads the decorations out of one `<font>` element.
 *
 * @param fontXml Raw font element.
 * @param context Palette theme colours resolve against.
 * @returns The decorations it sets, plus the colour a theme or palette index
 *   resolves to (the library reads only explicit values); empty when it sets none.
 */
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

/** A font as read from the file: decorations plus the value of a colour the library skips. */
interface RawFont extends FontDecorations {
  color?: string;
}

/**
 * Lists the child elements of a `<font>`.
 *
 * The outer element has to be stripped first: a font is a sequence of child
 * elements, so the child pattern would otherwise match the whole font and every
 * child would be read as the font itself.
 *
 * @param fontXml Raw font element.
 * @returns The raw XML of each child, in document order.
 */
function fontChildren(fontXml: string): string[] {
  const inner = fontXml
    .replace(new RegExp(`^<${PREFIX}font\\b[^>]*>`), '')
    .replace(new RegExp(`</${PREFIX}font\\s*>$`), '');
  return inner.match(FONT_CHILD) ?? [];
}

/**
 * Rebuilds a font element with the requested decorations.
 *
 * @param fontXml Source font element.
 * @param decorations Decorations to add.
 * @returns A font element in `CT_Font` order.
 */
function decorateFont(fontXml: string, decorations: FontDecorations): string {
  const opening = new RegExp(`^<${PREFIX}font\\b[^>]*>`).exec(fontXml)?.[0] ?? '<font>';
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

  return `${opening}${[...bold, ...marks, ...kept].join('')}</font>`;
}

/**
 * Turns a decoration set into a stable key.
 *
 * @param decorations Decorations to key.
 * @returns A short key such as `iu`.
 */
function decorationKey(decorations: FontDecorations): string {
  return `${decorations.italic === true ? 'i' : ''}${decorations.underline === true ? 'u' : ''}${
    decorations.strike === true ? 's' : ''
  }|${decorations.underlineStyle ?? ''}|${decorations.vertAlign ?? ''}|${
    decorations.colorTheme === undefined ? '' : `${decorations.colorTheme.theme}/${decorations.colorTheme.tint ?? 0}`
  }`;
}

/**
 * Collects the decorations the model asks for, worksheet by worksheet.
 *
 * @param model Workbook about to be written.
 * @returns The plan, empty when no cell is decorated.
 */
export function decorationPlan(model: WorkbookModel): WorkbookDecorations {
  const plan: WorkbookDecorations = new Map();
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
      if (Object.keys(decorations).length > 0) cells.set(key, decorations);
    }
    if (cells.size > 0) plan.set(index, cells);
  });
  return plan;
}

/**
 * Rewrites the style reference of the cells a plan names.
 *
 * The style table only ever grows at the end, so a cell is repointed instead of
 * the format it used being edited: every cell that did not ask for the new
 * properties keeps the index the library gave it.
 *
 * @param archive Decompressed archive, edited in place.
 * @param partName Worksheet part to edit, when the plan has one.
 * @param cells Cell plan, keyed by A1 reference.
 * @param target Index the cell should point at, or `undefined` to leave it.
 * @returns `true` when the part changed.
 */
function repointStyles<T>(
  archive: Record<string, Uint8Array>,
  partName: string | undefined,
  cells: Map<string, T>,
  target: (styleIndex: number, value: T) => number | undefined,
): boolean {
  if (partName === undefined) return false;
  const part = archive[partName];
  if (part === undefined) return false;

  let changed = false;
  const xml = strFromU8(part).replace(CELL_ELEMENT, (element) => {
    const openingEnd = element.indexOf('>');
    if (openingEnd < 0) return element;
    const opening = element.slice(0, openingEnd + 1);
    const reference = attributeOf(opening, 'r');
    if (reference === undefined) return element;
    const value = cells.get(reference.toUpperCase());
    if (value === undefined) return element;

    // A cell the writer left unstyled refers to the default format, index 0.
    const current = attributeOf(opening, 's');
    const id = target(current === undefined ? 0 : Number(current), value);
    if (id === undefined) return element;

    changed = true;
    const replaced =
      current === undefined
        ? withAttribute(opening, 's', String(id))
        : opening.replace(/\bs="\d+"/, `s="${id}"`);
    return replaced + element.slice(openingEnd + 1);
  });

  if (!changed) return false;
  archive[partName] = strToU8(xml);
  return true;
}

/**
 * Adds the decorations a written workbook is missing.
 *
 * @param archive Decompressed archive, edited in place.
 * @param plan Decorations to add, from {@link decorationPlan}.
 * @param partPaths Worksheet part of each sheet, in workbook order.
 * @returns `true` when the archive was changed.
 */
function applyDecorations(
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

  /** Interns the font and format a decorated cell needs. */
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

  // `cellXfs` follows `fonts` in the part, so the later element is replaced first
  // and the earlier offsets stay valid.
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

/** First identifier a part may use for a format of its own. */
const FIRST_CUSTOM_NUM_FMT_ID = 164;

/** Style parts of a single cell that the library cannot carry. */
export interface StyleExtras {
  fill?: FillModel;
  border?: BordersModel;
  /** Number format the cell states where its style states another. */
  numFmt?: string;
  alignment?: AlignmentModel;
}

/** Extra style parts of one worksheet, keyed by A1 reference. */
export type SheetStyleExtras = Map<string, StyleExtras>;

/** Extra style parts of a workbook, keyed by worksheet index. */
export type WorkbookStyleExtras = Map<number, SheetStyleExtras>;

/** Style records recovered from the raw parts of a file. */
interface RawStyleParts {
  /** Decorations of each font, by font index. */
  decorationsByFont: RawFont[];
  /**
   * What each format record refers to, resolved to what the library let go.
   *
   * A field is absent when the format does not ask for it or when the library
   * already carries it, so merging an entry cannot duplicate what was read.
   */
  xfs: {
    decorations?: RawFont;
    fill?: FillModel;
    border?: BordersModel;
    alignment?: AlignmentModel;
  }[];
  /** Whether a font sets something the model has no field for. */
  fontAttributes: boolean;
  /** Style parts kept verbatim, such as the differential formats a rule uses. */
  preservedStyles: Map<string, string[]>;
  /** Whether a gradient fill had no stop to read, so it cannot be rewritten. */
  gradientFill: boolean;
  /** Whether a colour named a theme slot or palette entry nothing resolves. */
  unresolvedColors: boolean;
}

/** What a file holds and the model cannot carry. */
export interface RawArchiveFindings {
  /** A font sets something the model has no field for, such as `outline` or `shadow`. */
  fontAttributes: boolean;
  /** A colour names a theme slot or palette entry that cannot be resolved. */
  themeColors: boolean;
  /** A gradient fill has no usable stop, so it cannot be rewritten. */
  gradientFill: boolean;
  /** A row or a column states the format its unstyled cells are shown with. */
  defaultFormats: boolean;
  /**
   * A cell's text is formatted in runs, which the model holds as plain text.
   *
   * Excel writes runs when part of a cell is bold and part is not. The value
   * survives; the formatting inside the cell does not, and no model comparison
   * can see it — which is exactly why the report has to say it.
   */
  richText: boolean;
}


/**
 * Converts a model vertical alignment into the file's spelling.
 *
 * The model says `middle` where the file says `center`; the library translates
 * in both directions, so this layer has to agree with it.
 *
 * @param vertical Model value.
 * @returns The file value.
 */
function toFileVertical(vertical: string): string {
  return vertical === 'middle' ? 'center' : vertical;
}

/**
 * Converts a file vertical alignment into the model's spelling.
 *
 * @param vertical File value.
 * @returns The model value.
 */
function fromFileVertical(vertical: string): string {
  return vertical === 'center' ? 'middle' : vertical;
}

/**
 * Writes a colour element, as a theme reference when the model holds one.
 *
 * @param tag Element name (`color`, `fgColor`, `bgColor`).
 * @param rgb Explicit value.
 * @param theme Theme reference, which wins over the value it resolved to.
 * @returns The element, or `undefined` when there is neither.
 */
function colorElementXml(tag: string, rgb: string | undefined, theme: ThemeColorModel | undefined): string | undefined {
  if (theme !== undefined) {
    const tint = theme.tint === undefined || theme.tint === 0 ? '' : ` tint="${String(theme.tint)}"`;
    return `<${tag} theme="${String(theme.theme)}"${tint}/>`;
  }
  return rgb === undefined ? undefined : `<${tag} rgb="${escapeAttribute(rgb)}"/>`;
}

/**
 * Builds a `<gradientFill>` element from the model.
 *
 * @param gradient Gradient to write.
 * @returns The element.
 */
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

/**
 * Builds a `<fill>` element from the model.
 *
 * @param fill Fill to write.
 * @returns The element.
 */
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

/**
 * Builds a `<border>` element from the model.
 *
 * @param border Border to write.
 * @returns The element.
 */
function borderElement(border: BordersModel): string {
  const sides = BORDER_SIDES.map((side) => {
    const edge = border[side];
    if (edge?.style === undefined) return `<${side}/>`;
    // A side without a colour is written in the self-closing form Excel uses.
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

/**
 * Builds an `<alignment>` element from the model.
 *
 * @param alignment Alignment to write.
 * @returns The element.
 */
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

/**
 * Rebuilds a cell format with the references the model needs.
 *
 * @param sourceXf Source `<xf>` element.
 * @param patch References to set; each is left as it is when absent.
 * @returns The rebuilt element.
 */
function patchXfElement(
  sourceXf: string,
  patch: { fillId?: number; borderId?: number; numFmtId?: number; alignment?: string },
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
    body += patch.alignment;
  }

  return body === '' ? `<xf${attributes}/>` : `<xf${attributes}>${body}</xf>`;
}

/**
 * Reports whether a fill is one the library would reduce to a flat colour.
 *
 * @param fill Fill to test.
 * @returns `true` when this layer has to write it.
 */
function fillNeedsPatch(fill: FillModel | undefined): boolean {
  if (fill === undefined) return false;
  if (fill.gradient !== undefined || fill.fgTheme !== undefined || fill.bgTheme !== undefined) return true;
  return fill.pattern !== undefined && fill.pattern !== 'solid';
}

/**
 * Reports whether a border holds something the library would drop.
 *
 * @param border Border to test.
 * @returns `true` when this layer has to write it.
 */
function borderNeedsPatch(border: BordersModel | undefined): boolean {
  if (border === undefined) return false;
  if (border.diagonalUp === true || border.diagonalDown === true) return true;
  // Neither direction is set past this point, so a diagonal edge here is a
  // statement the library drops on the floor. It is written by this layer so that
  // the file keeps what the model says rather than losing it in silence.
  if (border.diagonal !== undefined) return true;
  return BORDER_SIDES.some((side) => {
    const edge = border[side];
    if (edge?.colorTheme !== undefined) return true;
    const style = edge?.style;
    return style !== undefined && !LIBRARY_BORDER_STYLES.has(style);
  });
}

/**
 * Reports whether an alignment holds attributes the library would drop.
 *
 * @param alignment Alignment to test.
 * @returns `true` when this layer has to write it.
 */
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

/**
 * Reports whether a style holds anything the library cannot express.
 *
 * A cell carrying only such a style would be dropped by the writer entirely, so
 * the caller uses this to give it something the library will keep.
 *
 * @param style Style to test.
 * @returns `true` when the style needs this layer.
 */
export function needsStyleExtras(style: CellStyleModel): boolean {
  return fillNeedsPatch(style.fill) || borderNeedsPatch(style.border) || alignmentNeedsPatch(style.alignment);
}

/**
 * Collects the style parts the library cannot carry, worksheet by worksheet.
 *
 * @param model Workbook about to be written.
 * @returns The plan, empty when every style is one the library carries.
 */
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
      // A cell's own number format is the more specific statement, and the
      // library writes the style's: without this, a cell whose format differs
      // from its style's displayed the style's format instead, in silence.
      if (cell.z !== undefined && cell.z !== '' && style.numFmt !== cell.z) extras.numFmt = cell.z;
      if (Object.keys(extras).length > 0) cells.set(key, extras);
    }
    if (cells.size > 0) plan.set(index, cells);
  });
  return plan;
}

/**
 * Adds the fills, borders, and alignments a written workbook is missing.
 *
 * @param archive Decompressed archive, edited in place.
 * @param plan Extras to add, from {@link styleExtrasPlan}.
 * @param partPaths Worksheet part of each sheet, in workbook order.
 * @returns `true` when the archive was changed.
 */
function applyStyleExtras(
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

  /**
   * Returns the index of an element, appending it when it is new.
   *
   * @param xml Element to intern.
   * @param existing Elements already in the part.
   * @param added Elements appended by this pass.
   * @param known Indices handed out by this pass.
   * @returns The index of the element.
   */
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

  /**
   * Returns the identifier of a number format, adding one when the part lacks it.
   *
   * The identifiers below 164 name the formats the format itself defines, so a
   * code the file does not already state is given one above them rather than
   * reusing an identifier that means something else.
   *
   * @param code Format code to write.
   * @returns Its identifier.
   */
  const numberFormatId = (code: string): number => {
    const present = numFmtIds.get(code);
    if (present !== undefined) return present;
    const id = Math.max(highestNumFmtId, FIRST_CUSTOM_NUM_FMT_ID - 1) + 1;
    highestNumFmtId = id;
    newNumFmts.push(`<numFmt numFmtId="${String(id)}" formatCode="${escapeAttribute(code)}"/>`);
    numFmtIds.set(code, id);
    return id;
  };

  /** Interns the fill, border, and format a cell with extras needs. */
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
    return intern(
      patchXfElement(sourceXf, {
        ...(fillId === undefined ? {} : { fillId }),
        ...(borderId === undefined ? {} : { borderId }),
        ...(numFmtId === undefined ? {} : { numFmtId }),
        ...(alignment === undefined ? {} : { alignment }),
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

  // `numFmts`, `fills`, `borders`, and `cellXfs` appear in that order, so the
  // parts are replaced from the last one backwards and the earlier offsets stay
  // valid. The number formats are first in the part and therefore replaced last.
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
    output =
      numFmts === undefined
        ? `${output.slice(0, insertionPoint(output, 'numFmts', STYLES_SEQUENCE))}${written}${output.slice(insertionPoint(output, 'numFmts', STYLES_SEQUENCE))}`
        : replaceElement(output, numFmts, written);
  }
  archive['xl/styles.xml'] = strToU8(output);
  return true;
}

/**
 * Reads one colour element into the model's hex form.
 *
 * Theme and indexed colours have no hex value in the file, so they are reported
 * as absent rather than guessed.
 *
 * @param element Colour element, when present.
 * @returns The hex colour, or `undefined`.
 */
function colorOfElement(element: string | undefined): string | undefined {
  if (element === undefined) return undefined;
  const hex = attributeOf(element, 'rgb') ?? attributeOf(element, 'argb');
  return hex === undefined ? undefined : hex.toUpperCase();
}

/**
 * Reads an `<alignment>` element into the model.
 *
 * @param element Alignment element, when present.
 * @returns The alignment, or `undefined` when the element sets nothing.
 */
function alignmentFromElement(element: string | undefined): AlignmentModel | undefined {
  if (element === undefined) return undefined;
  const alignment: AlignmentModel = {};
  const horizontal = attributeOf(element, 'horizontal');
  if (horizontal !== undefined) alignment.horizontal = horizontal;
  const vertical = attributeOf(element, 'vertical');
  if (vertical !== undefined) alignment.vertical = fromFileVertical(vertical);
  const textRotation = attributeOf(element, 'textRotation');
  if (textRotation !== undefined) alignment.textRotation = Number(textRotation);
  if (attributeOf(element, 'wrapText') === '1') alignment.wrapText = true;
  const indent = attributeOf(element, 'indent');
  if (indent !== undefined) alignment.indent = Number(indent);
  if (attributeOf(element, 'shrinkToFit') === '1') alignment.shrinkToFit = true;
  const readingOrder = attributeOf(element, 'readingOrder');
  if (readingOrder !== undefined) alignment.readingOrder = Number(readingOrder);
  return Object.keys(alignment).length === 0 ? undefined : alignment;
}

/**
 * Reports whether a font sets something the model still has no field for.
 *
 * Double and accounting underlines, super- and subscript, and theme colours are
 * carried now; what remains are the text effects of the oldest Excel fonts
 * (outline, shadow, condense, extend), which a save drops.
 *
 * @param fontXml Raw font element.
 * @returns `true` when the font carries an attribute the model cannot keep.
 */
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

/**
 * Reads the cell-metadata markers a file declares.
 *
 * A spilling formula is marked in the file by `cm="1"` on the cell, pointing at
 * a record in `xl/metadata.xml` whose type is `XLDAPR`. The library states both
 * when writing and resolves neither when reading, so a dynamic array came back
 * as a plain formula — and the next save wrote it as one.
 *
 * @param archive Decompressed archive.
 * @returns Cell references per worksheet part that carry the marker.
 */
function dynamicArrayCells(archive: Record<string, Uint8Array>): Map<string, Set<string>> {
  const marked = new Map<string, Set<string>>();
  const part = archive['xl/metadata.xml'];
  if (part === undefined) return marked;

  const xml = strFromU8(part);
  const types = childElements(findElement(xml, 'metadataTypes')?.body ?? '', 'metadataType').map(
    (entry) => attributeOf(entry, 'name') ?? '',
  );
  const records = childElements(findElement(xml, 'cellMetadata')?.body ?? '', 'bk').map((entry) => {
    const reference = childElement(entry, 'rc');
    const type = reference === undefined ? undefined : attributeOf(reference, 't');
    return type === undefined ? '' : (types[Number(type) - 1] ?? '');
  });
  if (records.length === 0) return marked;

  for (const [name, content] of Object.entries(archive)) {
    if (!/^xl\/worksheets\/sheet\d+\.xml$/.test(name)) continue;
    const references = new Set<string>();
    for (const element of strFromU8(content).match(CELL_ELEMENT) ?? []) {
      const openingEnd = element.indexOf('>');
      if (openingEnd < 0) continue;
      const opening = element.slice(0, openingEnd + 1);
      const marker = attributeOf(opening, 'cm');
      const reference = attributeOf(opening, 'r');
      if (marker === undefined || reference === undefined) continue;
      if (records[Number(marker) - 1] === 'XLDAPR') references.add(reference.toUpperCase());
    }
    if (references.size > 0) marked.set(name, references);
  }
  return marked;
}

/**
 * Reads a `<gradientFill>` element.
 *
 * @param fill Raw `<fill>` element holding the gradient.
 * @param context Palette theme colours resolve against.
 * @returns The gradient, or `undefined` when it has no stop to keep.
 */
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

/**
 * Reads the colour palette a file's styles override.
 *
 * @param xml Content of `xl/styles.xml`.
 * @returns The 64 indexed colours, the file's own when it states them.
 */
function readIndexedColors(xml: string): readonly string[] {
  const custom = childElements(findElement(xml, 'indexedColors')?.body ?? '', 'rgbColor').map((entry) =>
    (attributeOf(entry, 'rgb') ?? '').toUpperCase(),
  );
  return custom.length >= 56 && custom.every((value) => /^[0-9A-F]{8}$/.test(value))
    ? custom
    : DEFAULT_INDEXED_COLORS;
}

/**
 * Reads the parts of `styles.xml` the library reduces.
 *
 * Only the entries the library cannot carry are kept, so a caller can add them
 * back without duplicating what has already been read.
 *
 * @param xml Content of `xl/styles.xml`.
 * @param palette The file's theme colours, which theme references resolve to.
 * @returns The recovered style parts.
 */
function readRawStyles(xml: string, palette: readonly string[] = DEFAULT_THEME_PALETTE): RawStyleParts {
  const parts: RawStyleParts = {
    decorationsByFont: [],
    xfs: [],
    fontAttributes: false,
    preservedStyles: new Map(),
    gradientFill: false,
    unresolvedColors: false,
  };
  const context: ColorContext = { palette, indexed: readIndexedColors(xml), unresolved: false };

  // `<dxfs>` holds the differential formats a conditional formatting rule
  // points at; nothing else in this layer interprets it, so it is kept as is.
  for (const name of PRESERVED_STYLE_ELEMENTS) {
    const fragments = childElements(xml, name);
    if (fragments.length > 0) parts.preservedStyles.set(name, fragments);
  }

  const fontElements = childElements(findElement(xml, 'fonts')?.body ?? '', 'font');
  parts.decorationsByFont = fontElements.map((font) => decorationsOfFont(font, context));
  parts.fontAttributes = fontElements.some(fontHoldsUnrepresentableAttributes);

  const fills: (FillModel | undefined)[] = [];
  for (const fill of childElements(findElement(xml, 'fills')?.body ?? '', 'fill')) {
    if (fill.includes('<gradientFill')) {
      const gradient = readGradientFill(fill, context);
      if (gradient === undefined) {
        parts.gradientFill = true;
        fills.push(undefined);
      } else {
        // The first stop doubles as the flat colour a view without gradients draws.
        const first = gradient.stops[0]!;
        fills.push({ gradient, ...(first.color === undefined ? {} : { fgColor: first.color }) });
      }
      continue;
    }
    const patternFill = childElement(fill, 'patternFill');
    const pattern = patternFill === undefined ? undefined : attributeOf(patternFill, 'patternType');
    const foreground = readColor(childElement(patternFill ?? '', 'fgColor'), context);
    const background = readColor(childElement(patternFill ?? '', 'bgColor'), context);
    // `none` is the absence of a fill.
    if (pattern === undefined || pattern === 'none') {
      fills.push(undefined);
      continue;
    }
    if (pattern === 'solid') {
      // A flat explicit colour is what the library carries; one taken from the
      // theme or the legacy palette is not, and is recovered here.
      if (foreground === undefined || (foreground.theme === undefined && foreground.indexed !== true)) {
        fills.push(undefined);
        continue;
      }
      fills.push({
        pattern,
        ...(foreground.rgb === undefined ? {} : { fgColor: foreground.rgb }),
        ...(foreground.theme === undefined ? {} : { fgTheme: foreground.theme }),
        ...(background?.theme === undefined
          ? {}
          : { bgColor: background.rgb ?? '', bgTheme: background.theme }),
      });
      continue;
    }
    fills.push({
      pattern,
      ...(foreground?.rgb === undefined ? {} : { fgColor: foreground.rgb }),
      ...(background?.rgb === undefined ? {} : { bgColor: background.rgb }),
      ...(foreground?.theme === undefined ? {} : { fgTheme: foreground.theme }),
      ...(background?.theme === undefined ? {} : { bgTheme: background.theme }),
    });
  }

  const borders: (BordersModel | undefined)[] = [];
  for (const border of childElements(findElement(xml, 'borders')?.body ?? '', 'border')) {
    const parsed: BordersModel = {};
    let recoversColor = false;
    for (const side of BORDER_SIDES) {
      const edge = childElement(border, side);
      const style = edge === undefined ? undefined : attributeOf(edge, 'style');
      if (edge === undefined || style === undefined) continue;
      const color = readColor(childElement(edge, 'color'), context);
      const themed = color?.theme !== undefined && !isDefaultTextTheme(color);
      // A palette index is written back as its value, which the library never read.
      if (themed || color?.indexed === true) recoversColor = true;
      parsed[side] = {
        style,
        ...(color?.rgb === undefined ? {} : { color: color.rgb }),
        ...(themed ? { colorTheme: color!.theme! } : {}),
      };
    }
    if (attributeOf(border, 'diagonalUp') === '1') parsed.diagonalUp = true;
    if (attributeOf(border, 'diagonalDown') === '1') parsed.diagonalDown = true;
    borders.push(borderNeedsPatch(parsed) || recoversColor ? parsed : undefined);
  }

  for (const xf of childElements(findElement(xml, 'cellXfs')?.body ?? '', 'xf')) {
    const fontId = Number(attributeOf(xf, 'fontId') ?? '-1');
    const fillId = Number(attributeOf(xf, 'fillId') ?? '-1');
    const borderId = Number(attributeOf(xf, 'borderId') ?? '-1');
    const decorations = parts.decorationsByFont[fontId];
    const fill = fills[fillId];
    const border = borders[borderId];
    const alignment = alignmentFromElement(childElement(xf, 'alignment'));
    parts.xfs.push({
      ...(decorations === undefined || Object.keys(decorations).length === 0 ? {} : { decorations }),
      ...(fill === undefined ? {} : { fill }),
      ...(border === undefined ? {} : { border }),
      ...(alignment === undefined || !alignmentNeedsPatch(alignment) ? {} : { alignment }),
    });
  }
  parts.unresolvedColors = context.unresolved;

  return parts;
}

/**
 * Reads the twelve colours of a theme part.
 *
 * @param xml Content of `xl/theme/theme1.xml`.
 * @returns The colours in the order styles index them, or `undefined` when the part states no complete scheme.
 */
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
  // Styles index lt1 before dk1 and lt2 before dk2, unlike the scheme's own order.
  const order = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
  const colors = order.map(slot);
  return colors.every((color) => color !== undefined) ? (colors as string[]) : undefined;
}

/** Where a rich text run can live: shared strings, and inline strings. */
function RICH_TEXT_PARTS(archive: Record<string, Uint8Array>): string[] {
  return Object.keys(archive).filter(
    (name) => name === 'xl/sharedStrings.xml' || /^xl\/worksheets\/[^/]+\.xml$/.test(name),
  );
}

/** The opening tag of a run's properties. */
const RICH_RUN_OPENING = /<(?:\w+:)?rPr\b/;

/**
 * Merges everything the raw parts of a file hold and the library let go.
 *
 * `xlsx-format` drops italic, underline, and strikethrough from its font
 * records, refuses every border style other than thin and medium, reduces
 * pattern fills to a flat colour, keeps only three alignment attributes, and
 * knows nothing at all about row and column grouping. Every one of them is read
 * again from the archive and merged onto the model in a single pass, so opening
 * a file costs one decompression and no part is read twice.
 *
 * The same pass sets aside the archive entries the writer cannot produce, so a
 * chart or an image survives a save instead of disappearing from the package.
 *
 * @param model Workbook being built from the file.
 * @param bytes Content the model was read from.
 * @returns What the model cannot carry, for the report.
 */
export function mergeRawParts(model: WorkbookModel, bytes: Uint8Array): RawArchiveFindings {
  const findings: RawArchiveFindings = {
    fontAttributes: false,
    themeColors: false,
    gradientFill: false,
    defaultFormats: false,
    richText: false,
  };

  let archive: Record<string, Uint8Array>;
  try {
    // The whole package is opened, not just the parts this layer interprets:
    // what the writer cannot produce has to be carried, and it cannot carry what
    // it never decompressed.
    archive = safeUnzip(bytes);
  } catch (error) {
    if (error instanceof ArchiveLimitError) throw error;
    return findings;
  }

  // Entries the writer regenerates, and the content types that declare the ones
  // it does not, are set aside for `applyPreservedParts` to put back.
  for (const [name, part] of Object.entries(archive)) {
    if (name === '[Content_Types].xml') {
      model.preservedContentTypes = strFromU8(part);
      continue;
    }
    if (isRegeneratedPart(name) || DROPPED_PARTS.has(name)) continue;
    model.preservedParts.set(name, part);
  }

  // Runs are how a spreadsheet formats part of a cell. The model has one string
  // per cell, so the runs are flattened into it: the text is kept, the
  // formatting is not, and the report is the only place that can be said.
  for (const name of RICH_TEXT_PARTS(archive)) {
    const richXml = strFromU8(archive[name]!);
    assertXmlBudget(richXml, name);
    if (RICH_RUN_OPENING.test(richXml)) findings.richText = true;
  }

  // The workbook root's namespace declarations travel in the model: the root is
  // regenerated on save, and a preserved attribute can use a prefix only the file
  // declared — Excel writes `xr2:uid` on `<workbookView>` for its own revision
  // tracking. Not carrying them wrote an undeclared prefix, which is not a
  // reduction but an invalid document.
  const workbookRootPart = archive['xl/workbook.xml'];
  if (workbookRootPart !== undefined) {
    const namespaces = readWorkbookNamespaces(strFromU8(workbookRootPart));
    if (Object.keys(namespaces).length > 0) model.preservedWorkbookNamespaces = namespaces;
  }

  const stylesPart = archive['xl/styles.xml'];
  // The file's own theme: theme references are resolved against it, and the
  // palette travels in the model so an edit can resolve a new reference too.
  const themePart = archive['xl/theme/theme1.xml'];
  const themePalette = themePart === undefined ? undefined : readThemePalette(strFromU8(themePart));
  if (themePalette !== undefined) model.themePalette = themePalette;
  const raw: RawStyleParts =
    stylesPart === undefined
      ? {
          decorationsByFont: [],
          xfs: [],
          fontAttributes: false,
          preservedStyles: new Map(),
          gradientFill: false,
          unresolvedColors: false,
        }
      : readRawStyles(strFromU8(stylesPart), themePalette);
  findings.fontAttributes = raw.fontAttributes;
  findings.gradientFill = raw.gradientFill;
  findings.themeColors = raw.unresolvedColors;
  for (const [name, fragments] of raw.preservedStyles) model.styles.preservedElements.set(name, fragments);

  const partPaths = sheetPartPaths(archive);
  const dynamicArrays = dynamicArrayCells(archive);
  partPaths.forEach((partName, sheetIndex) => {
    const sheet = model.sheets[sheetIndex];
    if (sheet === undefined || partName === undefined) return;
    const part = archive[partName];
    if (part === undefined) return;
    const xml = strFromU8(part);

    for (const element of xml.match(CELL_ELEMENT) ?? []) {
      const openingEnd = element.indexOf('>');
      if (openingEnd < 0) continue;
      const opening = element.slice(0, openingEnd + 1);
      const reference = attributeOf(opening, 'r');
      const styleIndex = attributeOf(opening, 's');
      if (reference === undefined || styleIndex === undefined) continue;
      const cell = sheet.cells.get(reference.toUpperCase());
      if (cell === undefined) continue;

      const xf = raw.xfs[Number(styleIndex)];
      if (xf === undefined) continue;
      const hasExtras = xf.fill !== undefined || xf.border !== undefined || xf.alignment !== undefined;
      if (xf.decorations === undefined && !hasExtras) continue;

      const merged = cloneStyle(resolveStyle(model, cell.s));
      if (xf.decorations !== undefined) {
        merged.font = { ...merged.font };
        if (xf.decorations.italic === true) merged.font.italic = true;
        if (xf.decorations.underline === true) merged.font.underline = true;
        if (xf.decorations.strike === true) merged.font.strike = true;
        if (xf.decorations.underlineStyle !== undefined) merged.font.underlineStyle = xf.decorations.underlineStyle;
        if (xf.decorations.vertAlign !== undefined) merged.font.vertAlign = xf.decorations.vertAlign;
        if (xf.decorations.colorTheme !== undefined) merged.font.colorTheme = { ...xf.decorations.colorTheme };
        // A colour taken from the theme or the legacy palette is one the library
        // never read: the value it resolved to stands in for it.
        if (xf.decorations.color !== undefined) merged.font.color = xf.decorations.color;
      }
      if (xf.fill !== undefined) merged.fill = { ...xf.fill };
      // The raw parts carry every side the library kept as well, so merging the
      // two cannot lose a thin or medium edge the library read on its own.
      if (xf.border !== undefined) merged.border = { ...merged.border, ...xf.border };
      if (xf.alignment !== undefined) merged.alignment = { ...merged.alignment, ...xf.alignment };
      cell.s = internStyle(model.styles, merged);
    }

    // A default format for a whole row or column is a *style index* into the
    // file's own table, and that table is rebuilt on every save: carrying the
    // index would point at another format, which is worse than an absent one. It
    // is reported rather than dropped, because a file that formats a column and
    // relies on it for the cells nobody styled would otherwise quietly lose it.
    if (!findings.defaultFormats) {
      // The opening tag only: a `<row>` holds its cells, and every styled cell in
      // it carries an `s` of its own — reading the element as a whole found the
      // cells' formats and called the row styled.
      const openingOf = (element: string): string => {
        const end = element.indexOf('>');
        return end < 0 ? element : element.slice(0, end + 1);
      };
      const styled = childElements(findElement(xml, 'sheetData')?.body ?? '', 'row').some(
        (row) => attributeOf(openingOf(row), 's') !== undefined,
      );
      const styledColumn = childElements(findElement(xml, 'cols')?.body ?? '', 'col').some(
        (column) => attributeOf(openingOf(column), 'style') !== undefined,
      );
      if (styled || styledColumn) findings.defaultFormats = true;
    }

    // Grouping is the one finding that lives on the sheet rather than on a cell.
    for (const row of childElements(findElement(xml, 'sheetData')?.body ?? '', 'row')) {
      const reference = attributeOf(row, 'r');
      const level = Number(attributeOf(row, 'outlineLevel') ?? '0');
      if (reference === undefined || level <= 0) continue;
      const index = Number(reference) - 1;
      if (index >= 0) sheet.rowLevels.set(index, level);
    }
    for (const column of childElements(findElement(xml, 'cols')?.body ?? '', 'col')) {
      const level = Number(attributeOf(column, 'outlineLevel') ?? '0');
      if (level <= 0) continue;
      const min = Number(attributeOf(column, 'min') ?? '0');
      const max = Number(attributeOf(column, 'max') ?? '0');
      for (let index = Math.max(0, min - 1); index < max; index += 1) sheet.colLevels.set(index, level);
    }

    // The root's namespace declarations, kept for the fragments below: the root
    // is regenerated on save, and a preserved form control uses `xdr:`, a
    // revision identifier `xr2:` — prefixes only the file declared. Without them
    // the written part is not valid XML at all, which the independent audit found
    // by having openpyxl read what we wrote.
    const namespaces = readPartNamespaces(xml);
    if (Object.keys(namespaces).length > 0) sheet.preservedSheetNamespaces = namespaces;

    // The tab colour is a field of the model, not of the library.
    const sheetPr = findElement(xml, 'sheetPr');
    const tabColor = sheetPr === undefined ? undefined : colorOfElement(childElement(sheetPr.body, 'tabColor'));
    if (tabColor !== undefined) sheet.tabColor = tabColor;

    // Elements this model does not interpret are carried verbatim, so a save
    // can only put back exactly what the file held. The tab colour is read first
    // because it decides whether a `<sheetPr>` says anything the model does not
    // already carry.
    //
    // An element nested inside another one this list keeps is **not** kept on its
    // own: the extraction is a flat scan by local name, so the `<extLst>` inside
    // a `<conditionalFormatting>` is found as well as the one the sheet states,
    // and both were written back — the nested one twice, once inside its parent
    // and once at the worksheet level. Excel does that on data bars, and the
    // corpus harness found it on three files.
    const carried: { name: string; fragment: string }[] = [];
    let sheetPrFlags: SheetPrFlags = {};
    for (const name of PRESERVED_ELEMENTS) {
      for (const original of childElements(xml, name)) {
        // `pageSetUpPr` is a field of the page setup, not something the sheet carries.
        let fragment: string | undefined = original;
        if (name === 'sheetPr') {
          const split = splitPageSetUpPr(original);
          fragment = split.fragment;
          sheetPrFlags = { ...sheetPrFlags, ...split.flags };
        }
        if (fragment !== undefined && !repeatsTabColor(fragment, name, sheet.tabColor)) carried.push({ name, fragment });
      }
    }
    for (const { name, fragment } of carried) {
      const nested = carried.some((other) => other.fragment !== fragment && other.fragment.includes(fragment));
      if (nested) continue;
      const fragments = sheet.preservedElements.get(name);
      if (fragments === undefined) sheet.preservedElements.set(name, [fragment]);
      else fragments.push(fragment);
    }
    // How the sheet prints: lifted from what was just carried, all or nothing.
    liftPageSetup(sheet, sheetPrFlags);

    // The dynamic-array marker lives in the cell metadata, not in the cell, and
    // the library resolves neither the `cm` reference nor the record it names.
    const marked = partName === undefined ? undefined : dynamicArrays.get(partName);
    if (marked !== undefined) {
      for (const element of xml.match(CELL_ELEMENT) ?? []) {
        const openingEnd = element.indexOf('>');
        if (openingEnd < 0) continue;
        const reference = attributeOf(element.slice(0, openingEnd + 1), 'r');
        if (reference === undefined) continue;
        const cell = sheet.cells.get(reference.toUpperCase());
        if (cell !== undefined && marked.has(reference.toUpperCase())) cell.D = true;
      }
    }

    // The default dimensions are document properties the interface can change,
    // and the library states neither; the rest of what this element says — a base
    // width, rows hidden by default, a hand-set height, the thick edges — it
    // states nowhere at all.
    const format = findElement(xml, 'sheetFormatPr');
    if (format !== undefined) {
      const baseColWidth = Number(attributeOf(format.attributes, 'baseColWidth'));
      if (Number.isFinite(baseColWidth) && baseColWidth > 0) sheet.baseColWidth = baseColWidth;
      const zeroHeight = booleanAttributeOf(format.attributes, 'zeroHeight');
      if (zeroHeight !== undefined) sheet.zeroHeight = zeroHeight;
      const customHeight = booleanAttributeOf(format.attributes, 'customHeight');
      if (customHeight !== undefined) sheet.customHeight = customHeight;
      const thickTop = booleanAttributeOf(format.attributes, 'thickTop');
      if (thickTop !== undefined) sheet.thickTop = thickTop;
      const thickBottom = booleanAttributeOf(format.attributes, 'thickBottom');
      if (thickBottom !== undefined) sheet.thickBottom = thickBottom;
      const defaultColWidth = attributeOf(format.attributes, 'defaultColWidth');
      const defaultRowHeight = attributeOf(format.attributes, 'defaultRowHeight');
      if (defaultColWidth !== undefined && Number.isFinite(Number(defaultColWidth))) {
        sheet.defaultColWidth = Number(defaultColWidth);
      }
      if (defaultRowHeight !== undefined && Number.isFinite(Number(defaultRowHeight))) {
        sheet.defaultRowHeight = Number(defaultRowHeight);
      }
    }

    // View settings are fields of the model, not of the library: it writes the
    // `<sheetView>` element but states none of what a person sets there, so a
    // file that arrived with its gridlines hidden left with them shown.
    const views = findElement(xml, 'sheetViews');
    const view = views === undefined ? undefined : childElement(views.body, 'sheetView');
    if (view !== undefined) {
      const gridLines = attributeOf(view, 'showGridLines');
      if (gridLines !== undefined) sheet.showGridLines = !FALSY_VALUES.has(gridLines.toLowerCase());
      const zoom = Number(attributeOf(view, 'zoomScale'));
      if (Number.isFinite(zoom) && zoom > 0) sheet.zoomScale = zoom;
      const rightToLeft = attributeOf(view, 'rightToLeft');
      if (rightToLeft !== undefined) sheet.rightToLeft = !FALSY_VALUES.has(rightToLeft.toLowerCase());

      // The rest of what the view says. None of it is shown by the interface, so
      // none of it is read back from the grid: keeping it in the model is the only
      // thing that stops a save from putting the defaults back.
      const showZeros = booleanAttributeOf(view, 'showZeros');
      if (showZeros !== undefined) sheet.showZeros = showZeros;
      const showFormulas = booleanAttributeOf(view, 'showFormulas');
      if (showFormulas !== undefined) sheet.showFormulas = showFormulas;
      const showRowColHeaders = booleanAttributeOf(view, 'showRowColHeaders');
      if (showRowColHeaders !== undefined) sheet.showRowColHeaders = showRowColHeaders;
      const zoomScaleNormal = Number(attributeOf(view, 'zoomScaleNormal'));
      if (Number.isFinite(zoomScaleNormal) && zoomScaleNormal > 0) sheet.zoomScaleNormal = zoomScaleNormal;
      const viewMode = attributeOf(view, 'view');
      if (viewMode === 'normal' || viewMode === 'pageBreakPreview' || viewMode === 'pageLayout') {
        sheet.viewMode = viewMode;
      }

      // A split view is a pane the library neither reads nor writes: it states
      // where the user dragged a divider, in twentieths of a point, and the model
      // carries it as the file wrote it.
      const pane = childElement(view, 'pane');
      if (pane !== undefined && attributeOf(pane, 'state') === 'split') {
        const xSplit = Number(attributeOf(pane, 'xSplit'));
        const ySplit = Number(attributeOf(pane, 'ySplit'));
        const topLeftCell = attributeOf(pane, 'topLeftCell');
        const activePane = attributeOf(pane, 'activePane');
        sheet.splitPanes = {
          ...(Number.isFinite(xSplit) && xSplit > 0 ? { x: xSplit } : {}),
          ...(Number.isFinite(ySplit) && ySplit > 0 ? { y: ySplit } : {}),
          ...(topLeftCell === undefined ? {} : { topLeftCell }),
          ...(activePane === undefined ? {} : { activePane }),
        };
      }

      // The selections the view states, per pane. One that names neither a cursor
      // nor an area says nothing — the library writes such a selection on every
      // sheet — and taking it for a fact would give every document a selection
      // nobody chose.
      const selections = childElements(view, 'selection')
        .map((element) => ({
          ...(attributeOf(element, 'pane') === undefined ? {} : { pane: attributeOf(element, 'pane')! }),
          ...(attributeOf(element, 'activeCell') === undefined
            ? {}
            : { activeCell: attributeOf(element, 'activeCell')! }),
          ...(attributeOf(element, 'sqref') === undefined ? {} : { sqref: attributeOf(element, 'sqref')! }),
        }))
        .filter((selection) => selection.activeCell !== undefined || selection.sqref !== undefined);
      if (selections.length > 0) sheet.selections = selections;

      // What remains is carried rather than understood. The two names below are
      // on the list because the writer states them itself, from the model's own
      // fields: keeping the file's copy as well would give the part two
      // contradictory statements.
      // Only the opening tag: scanning the whole element would collect the
      // attributes of the children — the pane's `state`, its `activePane` — and
      // write them back onto the view, which is a part no reader should trust.
      const openingEnd = view.indexOf('>');
      const opening = openingEnd < 0 ? view : view.slice(0, openingEnd + 1);
      const preserved = new Map<string, string>();
      for (const [, name, value] of opening.matchAll(/([\w:.-]+)="([^"]*)"/g)) {
        if (name === undefined || value === undefined) continue;
        if (NAMED_VIEW_ATTRIBUTES.has(name)) continue;
        preserved.set(name, value);
      }
      if (preserved.size > 0) sheet.preservedViewAttributes = preserved;
    }

    // A drawing is named by a relationship, so the relationships are read too:
    // without them a copied part would be in the package and unreachable.
    const relsPart = archive[relationshipsPartOf(partName)];
    if (relsPart !== undefined) {
      const entries = relationshipsFrom(strFromU8(relsPart), partName);
      if (entries.length > 0) sheet.preservedRelationships = entries;
    }
  });

  // The workbook part names the pivot caches, the external links, and the macro
  // project; those elements are the only things that make the copied parts
  // reachable, so they are carried with their relationships.
  const workbookPart = archive['xl/workbook.xml'];
  if (workbookPart !== undefined) {
    const xml = strFromU8(workbookPart);
    for (const name of PRESERVED_WORKBOOK_ELEMENTS) {
      const fragments = childElements(xml, name);
      if (fragments.length > 0) model.preservedWorkbookElements.set(name, fragments);
    }
    // The tab a workbook opens on is a field of the model; the library only
    // states it in the part, and nothing else reads it back.
    const views = findElement(xml, 'bookViews');
    const view = views === undefined ? undefined : childElement(views.body, 'workbookView');
    const activeTab = view === undefined ? undefined : attributeOf(view, 'activeTab');
    if (activeTab !== undefined && Number.isFinite(Number(activeTab))) {
      model.activeSheet = Math.max(0, Number(activeTab));
    }
  }
  const coreProperties = archive['docProps/core.xml'];
  if (coreProperties !== undefined) readCoreProperties(model, strFromU8(coreProperties));

  const workbookRels = archive['xl/_rels/workbook.xml.rels'];
  if (workbookRels !== undefined) {
    const entries = relationshipsFrom(strFromU8(workbookRels), 'xl/workbook.xml');
    if (entries.length > 0) model.preservedWorkbookRelationships = entries;
  }

  return findings;
}

/** Column metadata `<cols>` has to state for a worksheet that has grouping. */
export interface ColumnOutline {
  /** Width in Excel character units, absent when the column keeps the default. */
  width?: number;
  hidden: boolean;
  /** Outline level, 0 for a column that is not grouped. */
  level: number;
}

/** The shape of one worksheet: its columns, its grouping, its default sizes. */
export interface SheetStructure {
  /** Row index to outline level; every level is 1 or more. */
  rowLevels: Map<number, number>;
  /** Column index to outline level; every level is 1 or more. */
  colLevels: Map<number, number>;
  /**
   * Every column the sheet describes, widths and hiding included.
   *
   * `<cols>` is rebuilt wholesale rather than left to the library. A grouping
   * level can only be attached to a single column while the library merges
   * ranges, and the library also states a width for every column it names —
   * which gave a hidden column a width the model never held.
   */
  columns: Map<number, ColumnOutline>;
  /** Whether the grid is drawn behind the cells; absent means the format default. */
  showGridLines?: boolean;
  /** Display zoom in percent, when the sheet states one. */
  zoomScale?: number;
  /** Whether the sheet runs right to left; absent means left to right. */
  rightToLeft?: boolean;
  /** Whether a cell holding zero shows it; absent means nothing was stated. */
  showZeros?: boolean;
  /** Whether cells show their formulas; absent means nothing was stated. */
  showFormulas?: boolean;
  /** Whether the row and column headers are drawn; absent means nothing was stated. */
  showRowColHeaders?: boolean;
  /** View the file was saved in; absent means nothing was stated. */
  viewMode?: SheetViewMode;
  /** Zoom of the ordinary grid view in percent; absent means nothing was stated. */
  zoomScaleNormal?: number;
  /** Whether every row starts hidden; absent means nothing was stated. */
  zeroHeight?: boolean;
  /** Characters a column of default width holds; absent means nothing was stated. */
  baseColWidth?: number;
  /** Whether the default row height was set by hand; absent means nothing was stated. */
  customHeight?: boolean;
  /** Whether the top edge carries the thick border; absent means nothing was stated. */
  thickTop?: boolean;
  /** Whether the bottom edge carries the thick border; absent means nothing was stated. */
  thickBottom?: boolean;
  /** Attributes of `<sheetView>` kept verbatim, by name. */
  preservedViewAttributes?: Map<string, string>;
  /** Selections the file stated, per pane. */
  selections?: SelectionModel[];
  /** Split view the model carries, when it carries one. */
  splitPanes?: SplitPanesModel;
  /** Default column width in character units, when the sheet states one. */
  defaultColWidth?: number;
  /** Default row height in points, when the sheet states one. */
  defaultRowHeight?: number;
}

/** The shape of a workbook, keyed by worksheet index. */
export type WorkbookStructure = Map<number, SheetStructure>;

/**
 * Reads the largest level of a grouping map.
 *
 * @param levels Levels to scan.
 * @returns The largest level, or 0 when the map is empty.
 */
function maximumLevel(levels: ReadonlyMap<number, number>): number {
  let maximum = 0;
  for (const level of levels.values()) maximum = Math.max(maximum, level);
  return maximum;
}

/**
 * Collects the shape the model asks for, worksheet by worksheet.
 *
 * Every sheet is listed, including those with nothing special about them: the
 * default dimensions are part of the document, and a sheet that states none has
 * to be able to say so.
 *
 * @param model Workbook about to be written.
 * @returns The plan.
 */
export function structurePlan(model: WorkbookModel): WorkbookStructure {
  const plan: WorkbookStructure = new Map();
  model.sheets.forEach((sheet, index) => {
    const rowLevels = new Map([...sheet.rowLevels].filter(([, level]) => level > 0));
    const colLevels = new Map([...sheet.colLevels].filter(([, level]) => level > 0));

    const columns = new Map<number, ColumnOutline>();
    for (const column of new Set([...sheet.colWidths.keys(), ...sheet.hiddenCols, ...colLevels.keys()])) {
      const width = sheet.colWidths.get(column);
      columns.set(column, {
        ...(width === undefined ? {} : { width }),
        hidden: sheet.hiddenCols.has(column),
        level: colLevels.get(column) ?? 0,
      });
    }

    plan.set(index, {
      rowLevels,
      colLevels,
      columns,
      defaultColWidth: sheet.defaultColWidth,
      defaultRowHeight: sheet.defaultRowHeight,
      ...(sheet.showGridLines === undefined ? {} : { showGridLines: sheet.showGridLines }),
      ...(sheet.zoomScale === undefined ? {} : { zoomScale: sheet.zoomScale }),
      ...(sheet.rightToLeft === undefined ? {} : { rightToLeft: sheet.rightToLeft }),
      ...(sheet.showZeros === undefined ? {} : { showZeros: sheet.showZeros }),
      ...(sheet.showFormulas === undefined ? {} : { showFormulas: sheet.showFormulas }),
      ...(sheet.showRowColHeaders === undefined ? {} : { showRowColHeaders: sheet.showRowColHeaders }),
      ...(sheet.viewMode === undefined ? {} : { viewMode: sheet.viewMode }),
      ...(sheet.zoomScaleNormal === undefined ? {} : { zoomScaleNormal: sheet.zoomScaleNormal }),
      ...(sheet.zeroHeight === undefined ? {} : { zeroHeight: sheet.zeroHeight }),
      ...(sheet.baseColWidth === undefined ? {} : { baseColWidth: sheet.baseColWidth }),
      ...(sheet.customHeight === undefined ? {} : { customHeight: sheet.customHeight }),
      ...(sheet.thickTop === undefined ? {} : { thickTop: sheet.thickTop }),
      ...(sheet.thickBottom === undefined ? {} : { thickBottom: sheet.thickBottom }),
      ...(sheet.preservedViewAttributes === undefined
        ? {}
        : { preservedViewAttributes: new Map(sheet.preservedViewAttributes) }),
      ...(sheet.selections === undefined || sheet.selections.length === 0
        ? {}
        : { selections: sheet.selections.map((selection) => ({ ...selection })) }),
      ...(sheet.splitPanes === undefined ? {} : { splitPanes: { ...sheet.splitPanes } }),
    });
  });
  return plan;
}

/**
 * Builds the `<col>` elements of a grouped worksheet.
 *
 * Consecutive columns that share every attribute are merged into one range, so
 * a group of ten columns costs one element rather than ten.
 *
 * @param columns Columns to write, keyed by index.
 * @returns One element per range.
 */
function columnElements(columns: ReadonlyMap<number, ColumnOutline>): string[] {
  const elements: string[] = [];
  let start: number | undefined;
  let end: number | undefined;
  let current: ColumnOutline | undefined;

  /** Emits the range being accumulated. */
  const flush = (): void => {
    if (current === undefined || start === undefined || end === undefined) return;
    const attributes = [`min="${start + 1}"`, `max="${end + 1}"`];
    // A width the model does not state is left out rather than filled with the
    // format's default: stating it would hand the column a width it never had.
    if (current.width !== undefined) attributes.push(`width="${current.width}"`, 'customWidth="1"');
    if (current.hidden) attributes.push('hidden="1"');
    if (current.level > 0) attributes.push(`outlineLevel="${current.level}"`);
    elements.push(`<col ${attributes.join(' ')}/>`);
  };

  for (const index of [...columns.keys()].sort((left, right) => left - right)) {
    const outline = columns.get(index)!;
    const continues =
      current !== undefined &&
      end === index - 1 &&
      current.width === outline.width &&
      current.hidden === outline.hidden &&
      current.level === outline.level;
    if (!continues) {
      flush();
      start = index;
      current = outline;
    }
    end = index;
  }
  flush();
  return elements;
}

/**
 * Rewrites the `<cols>` part of a worksheet with the model's grouping.
 *
 * @param xml Worksheet part.
 * @param columns Columns to state.
 * @returns The edited part, or `undefined` when it holds no sheet data.
 */
function replaceColumns(xml: string, columns: ReadonlyMap<number, ColumnOutline>): string | undefined {
  const cols = `<cols>${columnElements(columns).join('')}</cols>`;
  const existing = findElement(xml, 'cols');
  if (existing !== undefined) return replaceElement(xml, existing, cols);

  // `cols` is declared before `sheetData`, so it can only be inserted there.
  const sheetData = findElement(xml, 'sheetData');
  if (sheetData === undefined) return undefined;
  return `${xml.slice(0, sheetData.start)}${cols}${xml.slice(sheetData.start)}`;
}

/**
 * Adds the outline level of every grouped row.
 *
 * A grouped row that is neither hidden nor sized is one the library does not
 * write at all, so it is inserted in ascending position instead of being
 * amended — and a worksheet's rows must stay ordered by reference.
 *
 * @param xml Worksheet part.
 * @param levels Row index to outline level.
 * @returns The edited part, or `undefined` when nothing changed.
 */
function applyRowLevels(xml: string, levels: ReadonlyMap<number, number>): string | undefined {
  if (levels.size === 0) return undefined;
  const sheetData = findElement(xml, 'sheetData');
  if (sheetData === undefined) return undefined;

  const pending = new Map(levels);
  const output: string[] = [];
  let changed = false;

  /**
   * Emits the rows the sheet does not hold, in ascending order.
   *
   * The paired form is not a style preference: a reader splits the sheet data on
   * `</row>`, so a self-closing `<row/>` stays glued to the next row and its
   * attributes are read as that row's. The height of the row that follows a
   * grouped one used to disappear exactly that way.
   *
   * @param limit Index the emitted rows must stay below.
   */
  const insertBefore = (limit: number): void => {
    for (const index of [...pending.keys()].filter((candidate) => candidate < limit).sort((left, right) => left - right)) {
      output.push(`<row r="${index + 1}" outlineLevel="${pending.get(index)}"></row>`);
      pending.delete(index);
      changed = true;
    }
  };

  for (const element of sheetData.body.match(ROW_ELEMENT) ?? []) {
    const reference = attributeOf(element, 'r');
    if (reference === undefined) {
      output.push(element);
      continue;
    }
    const index = Number(reference) - 1;
    insertBefore(index);
    const level = pending.get(index);
    if (level === undefined) {
      output.push(element);
      continue;
    }
    pending.delete(index);
    output.push(withAttribute(element, 'outlineLevel', String(level)));
    changed = true;
  }
  insertBefore(Number.POSITIVE_INFINITY);

  if (!changed) return undefined;
  return replaceElement(xml, sheetData, `<sheetData${sheetData.attributes}>${output.join('')}</sheetData>`);
}

/**
 * States what a worksheet says about its own shape.
 *
 * Two things live on `sheetFormatPr`: the deepest outline level, which Excel
 * recomputes but which is part of what the file says about itself, and the
 * default column width and row height. The defaults are ordinary document
 * properties — the interface lets them be changed — and the library states
 * neither, so a sheet that departs from them lost that departure in silence.
 *
 * @param xml Worksheet part.
 * @param structure Shape of the worksheet.
 * @returns The edited part, or `undefined` when nothing changed.
 */
function applySheetFormat(xml: string, structure: SheetStructure): string | undefined {
  const sheetFormatPr = findElement(xml, 'sheetFormatPr');
  if (sheetFormatPr === undefined) return undefined;

  let attributes = sheetFormatPr.attributes;
  const rowLevel = maximumLevel(structure.rowLevels);
  const colLevel = maximumLevel(structure.colLevels);
  if (rowLevel > 0) attributes = setAttribute(attributes, 'outlineLevelRow', String(rowLevel));
  if (colLevel > 0) attributes = setAttribute(attributes, 'outlineLevelCol', String(colLevel));
  if (structure.defaultColWidth !== undefined) {
    attributes = setAttribute(attributes, 'defaultColWidth', String(structure.defaultColWidth));
  }
  if (structure.defaultRowHeight !== undefined) {
    attributes = setAttribute(attributes, 'defaultRowHeight', String(structure.defaultRowHeight));
  }
  if (structure.baseColWidth !== undefined) {
    attributes = setAttribute(attributes, 'baseColWidth', String(structure.baseColWidth));
  }
  for (const [name, value] of [
    ['zeroHeight', structure.zeroHeight],
    ['customHeight', structure.customHeight],
    ['thickTop', structure.thickTop],
    ['thickBottom', structure.thickBottom],
  ] as const) {
    if (value !== undefined) attributes = setAttribute(attributes, name, value ? '1' : '0');
  }
  if (attributes === sheetFormatPr.attributes) return undefined;
  return replaceElement(xml, sheetFormatPr, `<sheetFormatPr${attributes}/>`);
}

/**
 * Writes the view settings onto the worksheet's `<sheetView>` element.
 *
 * The element is patched rather than replaced, because the library writes it and
 * states things there that are not ours to drop: `workbookViewId`, and
 * `tabSelected` on the sheet the workbook opens on.
 *
 * @param xml Worksheet part being edited.
 * @param structure View settings the model carries.
 * @returns The edited part, or `undefined` when there is nothing to write.
 */
function applySheetViews(xml: string, structure: SheetStructure): string | undefined {
  const view = findElement(xml, 'sheetView');
  if (view === undefined) return undefined;

  let attributes = view.attributes;
  if (structure.showGridLines !== undefined) {
    attributes = setAttribute(attributes, 'showGridLines', structure.showGridLines ? '1' : '0');
  }
  if (structure.zoomScale !== undefined) {
    attributes = setAttribute(attributes, 'zoomScale', String(structure.zoomScale));
  }
  if (structure.rightToLeft !== undefined) {
    attributes = setAttribute(attributes, 'rightToLeft', structure.rightToLeft ? '1' : '0');
  }
  for (const [name, value] of [
    ['showZeros', structure.showZeros],
    ['showFormulas', structure.showFormulas],
    ['showRowColHeaders', structure.showRowColHeaders],
  ] as const) {
    if (value !== undefined) attributes = setAttribute(attributes, name, value ? '1' : '0');
  }
  if (structure.viewMode !== undefined) attributes = setAttribute(attributes, 'view', structure.viewMode);
  if (structure.zoomScaleNormal !== undefined) {
    attributes = setAttribute(attributes, 'zoomScaleNormal', String(structure.zoomScaleNormal));
  }
  // Carried last: a name the application understands is never overwritten by one
  // it merely remembers, which is why the named list is checked even though the
  // reader keeps such names out of the map.
  for (const [name, value] of structure.preservedViewAttributes ?? []) {
    if (NAMED_VIEW_ATTRIBUTES.has(name)) continue;
    attributes = setAttribute(attributes, name, value);
  }
  if (attributes === view.attributes) return undefined;

  // Only the opening tag is rewritten; a view that holds a pane or a selection
  // keeps them.
  const opening = `<sheetView${view.attributes}`;
  return xml.slice(0, view.start) + `<sheetView${attributes}` + xml.slice(view.start + opening.length);
}

/**
 * Writes what a view holds besides its own attributes: its pane, and the
 * selections inside it.
 *
 * The element is rebuilt rather than appended to: the library writes a pane and a
 * `<selection>` of its own on some sheets, and two panes or two selections for one
 * view would leave a reader to guess what the file meant. A sheet that states
 * neither keeps whatever the file already held.
 *
 * @param xml Worksheet part being edited.
 * @param structure Pane and selections the model carries.
 * @returns The edited part, or `undefined` when there is nothing to write.
 */
function applySheetViewChildren(xml: string, structure: SheetStructure): string | undefined {
  const selections = structure.selections ?? [];
  const pane = paneElement(structure.splitPanes);
  if (pane === '' && selections.length === 0) return undefined;
  const view = findElement(xml, 'sheetView');
  if (view === undefined) return undefined;

  const elements = selections.map((selection) => {
    const attributes = [
      ...(selection.pane === undefined ? [] : [`pane="${selection.pane}"`]),
      ...(selection.activeCell === undefined ? [] : [`activeCell="${selection.activeCell}"`]),
      ...(selection.sqref === undefined ? [] : [`sqref="${selection.sqref}"`]),
    ];
    return `<selection ${attributes.join(' ')}/>`;
  });

  // Selections follow the pane inside a view, so the view's own selections are
  // taken out and written again after it. A pane is only replaced when the model
  // states a split: the frozen pane the library wrote for a sheet this model does
  // not divide is the sheet's own view, and dropping it would unfreeze rows that
  // nobody asked to unfreeze.
  const withoutSelections = view.body.replace(/<selection\b[^>]*\/?>(?:<\/selection>)?/g, '');
  const body =
    pane === ''
      ? withoutSelections
      : withoutSelections.replace(new RegExp(`<${PREFIX}pane\\b[^>]*\\/>|<${PREFIX}pane\\b[^>]*>[\\s\\S]*?</${PREFIX}pane\\s*>`), '');
  return replaceElement(xml, view, `<sheetView${view.attributes}>${pane}${body}${elements.join('')}</sheetView>`);
}

/**
 * Renders a split view as the element the format uses for it.
 *
 * @param split Split the model carries, when it carries one.
 * @returns The element, or an empty string when there is nothing to write.
 */
function paneElement(split: SplitPanesModel | undefined): string {
  if (split === undefined) return '';
  const attributes = [
    ...(split.x === undefined ? [] : [`xSplit="${String(split.x)}"`]),
    ...(split.y === undefined ? [] : [`ySplit="${String(split.y)}"`]),
    ...(split.topLeftCell === undefined ? [] : [`topLeftCell="${escapeAttribute(split.topLeftCell)}"`]),
    ...(split.activePane === undefined ? [] : [`activePane="${escapeAttribute(split.activePane)}"`]),
    'state="split"',
  ];
  return `<pane ${attributes.join(' ')}/>`;
}

/**
 * Writes the shape of every worksheet: columns, grouping, and default sizes.
 *
 * @param archive Decompressed archive, edited in place.
 * @param plan Shape to write, from {@link structurePlan}.
 * @param partPaths Worksheet part of each sheet, in workbook order.
 * @returns `true` when the archive was changed.
 */
function applyStructure(
  archive: Record<string, Uint8Array>,
  plan: WorkbookStructure,
  partPaths: readonly (string | undefined)[],
): boolean {
  let patched = false;
  for (const [sheetIndex, structure] of [...plan.entries()].sort((left, right) => left[0] - right[0])) {
    const partName = partPaths[sheetIndex];
    if (partName === undefined) continue;
    const part = archive[partName];
    if (part === undefined) continue;

    let xml = strFromU8(part);
    let changed = false;
    if (structure.columns.size > 0) {
      const columns = replaceColumns(xml, structure.columns);
      if (columns !== undefined) {
        xml = columns;
        changed = true;
      }
    }
    const rows = applyRowLevels(xml, structure.rowLevels);
    if (rows !== undefined) {
      xml = rows;
      changed = true;
    }
    const format = applySheetFormat(xml, structure);
    if (format !== undefined) {
      xml = format;
      changed = true;
    }
    const views = applySheetViews(xml, structure);
    if (views !== undefined) {
      xml = views;
      changed = true;
    }
    const selections = applySheetViewChildren(xml, structure);
    if (selections !== undefined) {
      xml = selections;
      changed = true;
    }
    if (changed) {
      archive[partName] = strToU8(xml);
      patched = true;
    }
  }
  return patched;
}

/** Elements kept verbatim, per worksheet index then per element name. */
export type WorkbookPreserved = Map<number, Map<string, string[]>>;

/**
 * Collects the elements the model carries verbatim, worksheet by worksheet.
 *
 * @param model Workbook about to be written.
 * @returns The plan, empty when no worksheet holds such an element.
 */
export function preservedPlan(model: WorkbookModel): WorkbookPreserved {
  const plan: WorkbookPreserved = new Map();
  model.sheets.forEach((sheet, index) => {
    const entries = new Map<string, string[]>();
    for (const name of PRESERVED_ELEMENTS) {
      const fragments = (sheet.preservedElements.get(name) ?? []).filter((fragment) => fragment.trim() !== '');
      if (fragments.length > 0) entries.set(name, fragments);
    }
    // What the page setup says replaces a carried element of the same name.
    if (sheet.pageSetup !== undefined) {
      for (const [name, fragments] of pageSetupFragments(sheet.pageSetup)) entries.set(name, fragments);
    }
    if (entries.size > 0) plan.set(index, entries);
  });
  return plan;
}

/**
 * Finds where an element belongs among the children of a part.
 *
 * The file the layer patches is written by a library that does not follow the
 * declared order itself — it writes `mergeCells` before `sheetData` and
 * `autoFilter` after it — so the position is derived from the sequence rather
 * than assumed.
 *
 * @param xml Part being edited.
 * @param name Local name of the element to place.
 * @param sequence Child sequence the part follows.
 * @returns The offset it should be inserted at.
 */
function insertionPoint(xml: string, name: string, sequence: readonly string[]): number {
  const position = sequence.indexOf(name);
  for (const later of sequence.slice(position + 1)) {
    const element = findElement(xml, later);
    if (element !== undefined) return element.start;
  }
  const closing = xml.lastIndexOf('</');
  return closing < 0 ? xml.length : closing;
}

/**
 * Points a preserved fragment at the id its relationship is written under.
 *
 * @param fragment Element kept verbatim.
 * @param idMap Original relationship id to written id.
 * @returns The element with its references rewritten.
 */
function rewriteRelationshipIds(fragment: string, idMap: ReadonlyMap<string, string> | undefined): string {
  if (idMap === undefined || idMap.size === 0) return fragment;
  return fragment.replace(/\br:id="([^"]*)"/g, (match, id: string) => {
    const replacement = idMap.get(id);
    return replacement === undefined ? match : `r:id="${replacement}"`;
  });
}

/**
 * Reports whether every relationship an element names is being restored.
 *
 * An element that points at a relationship which is not restored would leave the
 * file naming something that does not exist. A reader that meets a dangling
 * reference may refuse the whole workbook, which is worse than the drawing it
 * carried: the element is dropped rather than the file broken.
 *
 * @param fragment Element kept verbatim.
 * @param idMap Original relationship id to written id.
 * @returns `true` when the element can be written.
 */
function referencesOnlyRestoredIds(fragment: string, idMap: ReadonlyMap<string, string> | undefined): boolean {
  const references = [...fragment.matchAll(/\br:id="([^"]*)"/g)].map((match) => match[1]!);
  if (references.length === 0) return true;
  return references.every((id) => idMap?.has(id) === true);
}

/**
 * Takes the printer-settings reference off a `pageSetup` whose relationship is gone.
 *
 * The reference is the one thing in `pageSetup` that points outside the part, and
 * it only names the printer's own settings. Dropping the whole element for it
 * would lose the paper, the orientation and the scale, which are what matter.
 *
 * @param fragment `pageSetup` element.
 * @param idMap Original relationship id to written id.
 * @returns The element, without an `r:id` that nothing answers.
 */
function withoutDanglingPrinterSettings(fragment: string, idMap: ReadonlyMap<string, string> | undefined): string {
  return fragment.replace(/\s+r:id="([^"]*)"/, (match, id: string) => (idMap?.has(id) === true ? match : ''));
}

/**
 * Puts the elements the model carries verbatim back into a written worksheet.
 *
 * @param archive Decompressed archive, edited in place.
 * @param plan Elements to restore, from {@link preservedPlan}.
 * @param partPaths Worksheet part of each sheet, in workbook order.
 * @param relationships Relationships being restored, so a reference follows its id.
 * @returns `true` when the archive was changed.
 */
function applyPreserved(
  archive: Record<string, Uint8Array>,
  plan: WorkbookPreserved,
  partPaths: readonly (string | undefined)[],
  relationships: WorkbookRelationships,
): boolean {
  let patched = false;
  for (const [sheetIndex, entries] of plan) {
    const partName = partPaths[sheetIndex];
    if (partName === undefined) continue;
    const part = archive[partName];
    if (part === undefined) continue;

    const updated = insertPreservedElements(
      strFromU8(part),
      entries,
      WORKSHEET_SEQUENCE,
      PRESERVED_ELEMENTS,
      relationships.get(sheetIndex)?.idMap,
    );
    if (updated === undefined) continue;
    archive[partName] = strToU8(updated);
    patched = true;
  }
  return patched;
}

/**
 * Inserts the elements a model carries verbatim into a part.
 *
 * Two elements can belong at the same offset — everything after `dataValidations`
 * in a worksheet is often absent — so the fragments are grouped by position and
 * joined in the declared order rather than inserted one by one.
 *
 * @param xml Part being edited.
 * @param entries Elements to insert, by local name.
 * @param sequence Child sequence the part follows.
 * @param names Element names the layer knows how to place, in declared order.
 * @param idMap Relationship id as the file stated it, to the id it is written under.
 * @returns The edited part, or `undefined` when nothing was inserted.
 */
function insertPreservedElements(
  xml: string,
  entries: ReadonlyMap<string, string[]>,
  sequence: readonly string[],
  names: readonly string[],
  idMap: ReadonlyMap<string, string> | undefined,
): string | undefined {
  const byPosition = new Map<number, string[]>();
  for (const name of names) {
    const fragments = entries.get(name);
    if (fragments === undefined || fragments.length === 0) continue;
    // A file the library already states itself is left as it is.
    if (findElement(xml, name) !== undefined) continue;
    const kept = fragments
      .map((fragment) => (name === 'pageSetup' ? withoutDanglingPrinterSettings(fragment, idMap) : fragment))
      .filter((fragment) => referencesOnlyRestoredIds(fragment, idMap));
    if (kept.length === 0) continue;
    const at = insertionPoint(xml, name, sequence);
    byPosition.set(at, [
      ...(byPosition.get(at) ?? []),
      ...kept.map((fragment) => rewriteRelationshipIds(fragment, idMap)),
    ]);
  }
  if (byPosition.size === 0) return undefined;

  // Inserting from the last offset backwards keeps the earlier ones valid.
  let output = xml;
  for (const at of [...byPosition.keys()].sort((left, right) => right - left)) {
    output = `${output.slice(0, at)}${byPosition.get(at)!.join('')}${output.slice(at)}`;
  }
  return output;
}

/** Tab colours to write, per worksheet index; `undefined` removes one. */
export type WorkbookTabColors = Map<number, string | undefined>;

/** Namespace declarations to state on each worksheet root, by sheet index. */
export type WorkbookSheetNamespaces = Map<number, Record<string, string>>;

/**
 * Collects the tab colour of every worksheet.
 *
 * Every sheet is listed, including those without a colour: a colour the file
 * carried and the model no longer states has to be removed, and leaving it in
 * place would show the user a tab colour they had cleared.
 *
 * @param model Workbook about to be written.
 * @returns The plan.
 */
/**
 * Collects the namespace declarations each worksheet root has to carry.
 *
 * @param model Workbook to plan for.
 * @returns Declarations by sheet index, empty sheets left out.
 */
export function sheetNamespacePlan(model: WorkbookModel): WorkbookSheetNamespaces {
  const plan: WorkbookSheetNamespaces = new Map();
  model.sheets.forEach((sheet, index) => {
    const namespaces = sheet.preservedSheetNamespaces;
    if (namespaces !== undefined && Object.keys(namespaces).length > 0) plan.set(index, namespaces);
  });
  return plan;
}

export function tabColorPlan(model: WorkbookModel): WorkbookTabColors {
  const plan: WorkbookTabColors = new Map();
  model.sheets.forEach((sheet, index) => {
    plan.set(index, sheet.tabColor === undefined || sheet.tabColor === '' ? undefined : sheet.tabColor);
  });
  return plan;
}

/**
 * Writes, replaces, or removes the tab colour of each worksheet.
 *
 * `sheetPr` is the first child `CT_Worksheet` declares and `tabColor` its first
 * child, so the colour goes at the very front of the part. When the file already
 * stated a `sheetPr`, that element wins over building a new one: it may carry an
 * `outlinePr` that decides which side the grouping buttons appear on.
 *
 * @param archive Decompressed archive, edited in place.
 * @param plan Colours to write, from {@link tabColorPlan}.
 * @param partPaths Worksheet part of each sheet, in workbook order.
 * @returns `true` when the archive was changed.
 */
/**
 * States, on each worksheet root, the namespaces its kept content uses.
 *
 * Only prefixes the root does not already declare, and only declarations the
 * file stated: this restores what the file carried, it does not invent a
 * namespace. Without it a preserved form control's `xdr:col` refers to a prefix
 * declared nowhere — the written part is not XML, and openpyxl refuses the whole
 * workbook.
 *
 * @param archive Decompressed archive, edited in place.
 * @param plan Declarations by sheet index.
 * @param partPaths Worksheet part of each sheet.
 * @returns `true` when a part was changed.
 */
function applySheetNamespaces(
  archive: Record<string, Uint8Array>,
  plan: WorkbookSheetNamespaces,
  partPaths: readonly (string | undefined)[],
): boolean {
  let patched = false;
  for (const [sheetIndex, namespaces] of plan) {
    const partName = partPaths[sheetIndex];
    if (partName === undefined) continue;
    const part = archive[partName];
    if (part === undefined) continue;

    const xml = strFromU8(part);
    const root = findElement(xml, 'worksheet');
    if (root === undefined) continue;
    const missing = Object.entries(namespaces).filter(
      ([prefix]) => !root.attributes.includes(`xmlns:${prefix}=`),
    );
    if (missing.length === 0) continue;

    const declarations = missing.map(([prefix, uri]) => ` xmlns:${prefix}="${escapeAttribute(uri)}"`).join('');
    archive[partName] = strToU8(
      replaceElement(xml, root, `<worksheet${root.attributes}${declarations}>${root.body}</worksheet>`),
    );
    patched = true;
  }
  return patched;
}

function applyTabColors(
  archive: Record<string, Uint8Array>,
  plan: WorkbookTabColors,
  partPaths: readonly (string | undefined)[],
): boolean {
  let patched = false;
  for (const [sheetIndex, color] of plan) {
    const partName = partPaths[sheetIndex];
    if (partName === undefined) continue;
    const part = archive[partName];
    if (part === undefined) continue;

    // A model that states no colour states nothing, it does not state « no
    // colour »: a sheet can carry a colour this model cannot hold — a theme
    // index has no hexadecimal value in the file — and clearing the element
    // because the model is silent is how a coloured tab came back uncoloured.
    // Removing a tab colour is not something the interface offers.
    if (color === undefined) continue;

    const xml = strFromU8(part);
    const sheetPr = findElement(xml, 'sheetPr');
    const existing = sheetPr === undefined ? undefined : childElement(sheetPr.body, 'tabColor');
    const tabColor = `<tabColor rgb="${escapeAttribute(color)}"/>`;
    if (existing === undefined && tabColor === '') continue;
    // Nothing to do when the file already states that colour: the element is
    // kept verbatim, and rewriting it to say the same thing would be a change
    // the user did not ask for.
    const stated = existing === undefined ? undefined : attributeOf(existing, 'rgb');
    if (color !== undefined && stated !== undefined && stated.toUpperCase() === color.toUpperCase()) continue;

    let updated: string;
    if (sheetPr !== undefined) {
      const body = existing === undefined ? `${tabColor}${sheetPr.body}` : sheetPr.body.replace(existing, tabColor);
      updated = replaceElement(xml, sheetPr, `<sheetPr${sheetPr.attributes}>${body}</sheetPr>`);
    } else {
      // The part opens with an XML declaration, so the root tag is not at the
      // start of the string and cannot be anchored there.
      const opening = new RegExp(`<${PREFIX}worksheet\\b[^>]*>`).exec(xml);
      if (opening === null) continue;
      const at = opening.index + opening[0].length;
      updated = `${xml.slice(0, at)}<sheetPr>${tabColor}</sheetPr>${xml.slice(at)}`;
    }
    if (updated === xml) continue;
    archive[partName] = strToU8(updated);
    patched = true;
  }
  return patched;
}

/** Page setups whose `sheetPr` facts (fit to page, automatic breaks) must be written, by sheet index. */
export type WorkbookPageSetUpPr = Map<number, PageSetupModel>;

/**
 * Collects the sheets whose page setup states `pageSetUpPr`.
 *
 * @param model Workbook about to be written.
 * @returns The plan, empty when no sheet states it.
 */
export function pageSetUpPrPlan(model: WorkbookModel): WorkbookPageSetUpPr {
  const plan: WorkbookPageSetUpPr = new Map();
  model.sheets.forEach((sheet, index) => {
    const setup = sheet.pageSetup;
    if (setup !== undefined && (setup.fitToPage !== undefined || setup.autoPageBreaks !== undefined)) plan.set(index, setup);
  });
  return plan;
}

/**
 * Writes `pageSetUpPr` into the worksheets that state it.
 *
 * @param archive Decompressed archive, edited in place.
 * @param plan Page setups to write, from {@link pageSetUpPrPlan}.
 * @param partPaths Worksheet part of each sheet, in workbook order.
 * @returns `true` when the archive was changed.
 */
function applyPageSetUpPr(
  archive: Record<string, Uint8Array>,
  plan: WorkbookPageSetUpPr,
  partPaths: readonly (string | undefined)[],
): boolean {
  let patched = false;
  for (const [sheetIndex, setup] of plan) {
    const partName = partPaths[sheetIndex];
    if (partName === undefined) continue;
    const part = archive[partName];
    if (part === undefined) continue;
    const xml = strFromU8(part);
    const updated = withPageSetUpPr(xml, setup);
    if (updated === xml) continue;
    archive[partName] = strToU8(updated);
    patched = true;
  }
  return patched;
}

/** Style parts kept verbatim, keyed by the local name of the element. */
export type WorkbookPreservedStyles = Map<string, string[]>;

/**
 * Collects the style parts the model carries verbatim.
 *
 * @param model Workbook about to be written.
 * @returns The plan, empty when the style table keeps nothing.
 */
export function preservedStylesPlan(model: WorkbookModel): WorkbookPreservedStyles {
  const plan: WorkbookPreservedStyles = new Map();
  for (const name of PRESERVED_STYLE_ELEMENTS) {
    const fragments = (model.styles.preservedElements.get(name) ?? []).filter((fragment) => fragment.trim() !== '');
    if (fragments.length > 0) plan.set(name, fragments);
  }
  return plan;
}

/**
 * Puts the style parts the model carries verbatim back into `styles.xml`.
 *
 * @param archive Decompressed archive, edited in place.
 * @param plan Parts to restore, from {@link preservedStylesPlan}.
 * @returns `true` when the archive was changed.
 */
function applyPreservedStyles(archive: Record<string, Uint8Array>, plan: WorkbookPreservedStyles): boolean {
  if (plan.size === 0) return false;
  const stylesPart = archive['xl/styles.xml'];
  if (stylesPart === undefined) return false;

  let xml = strFromU8(stylesPart);
  const byPosition = new Map<number, string[]>();
  for (const name of PRESERVED_STYLE_ELEMENTS) {
    const fragments = plan.get(name);
    if (fragments === undefined || fragments.length === 0) continue;
    if (findElement(xml, name) !== undefined) continue;

    let at: number | undefined;
    for (const later of STYLES_SEQUENCE.slice(STYLES_SEQUENCE.indexOf(name) + 1)) {
      const element = findElement(xml, later);
      if (element !== undefined) {
        at = element.start;
        break;
      }
    }
    if (at === undefined) {
      const closing = xml.lastIndexOf('</styleSheet>');
      at = closing < 0 ? xml.length : closing;
    }
    byPosition.set(at, [...(byPosition.get(at) ?? []), ...fragments]);
  }
  if (byPosition.size === 0) return false;

  for (const at of [...byPosition.keys()].sort((left, right) => right - left)) {
    xml = `${xml.slice(0, at)}${byPosition.get(at)!.join('')}${xml.slice(at)}`;
  }
  archive['xl/styles.xml'] = strToU8(xml);
  return true;
}

/** Archive entries kept byte for byte, keyed by entry name. */
export type PreservedParts = Map<string, Uint8Array>;

/**
 * Archive entries dropped on purpose rather than copied.
 *
 * `calcChain.xml` caches which cells hold formulas; any edit makes it wrong, and
 * Excel rebuilds it on load. Keeping a stale one is the kind of detail that makes
 * a reader demand a repair.
 *
 * `vbaProject.bin` needs the workbook to declare itself macro-enabled, which
 * this application does not do: it writes `.xlsx`, whose content type says the
 * opposite. Copying the project anyway would leave a part Excel either ignores
 * or complains about, which is worse than not carrying it.
 */
const DROPPED_PARTS = new Set(['xl/calcChain.xml', 'xl/vbaProject.bin']);

/**
 * Reports whether the writer produces an entry again.
 *
 * Everything it does not produce — charts, images, pivot caches, macros, tables,
 * comments, drawings, and the relationships that tie them together — is copied
 * byte for byte, because the writer cannot invent it.
 *
 * @param name Entry name.
 * @returns `true` when the entry is written from the model.
 */
function isRegeneratedPart(name: string): boolean {
  return (
    name === '[Content_Types].xml' ||
    name === '_rels/.rels' ||
    name === 'xl/workbook.xml' ||
    name === 'xl/_rels/workbook.xml.rels' ||
    name === 'xl/styles.xml' ||
    name === 'xl/sharedStrings.xml' ||
    // The library writes its own metadata part and references it from its own
    // workbook part, so the two have to stay a pair.
    name === 'xl/metadata.xml' ||
    name === 'docProps/app.xml' ||
    /^xl\/worksheets\/sheet\d+\.xml$/.test(name) ||
    /^xl\/worksheets\/_rels\/sheet\d+\.xml\.rels$/.test(name)
  );
}

/**
 * Merges the content types a file declared into the ones the writer produced.
 *
 * A copied part is only reachable when the package declares its type, and a
 * chart part needs its own: Excel refuses a package holding a part it cannot
 * type, so this is what makes the copy worth making.
 *
 * The rule is per part: **for a part that is copied, the file's declaration
 * wins; for a part the writer produces, the writer's does.** Skipping a
 * declaration only because its extension was already named produced a real
 * defect — `xlsx-format` states `Default Extension="bin"` as the *binary
 * workbook* type, so a copied `printerSettings1.bin` came back declared as a
 * whole `.xlsb` workbook, which is a type Excel has every reason to refuse. The
 * corpus harness found it on eleven of its files at once.
 *
 * @param written Content types the writer produced.
 * @param original Content types the file declared.
 * @param copied Names of the parts the writer did not produce.
 * @param present Names of every part in the package being written.
 * @returns The merged document.
 */
function mergeContentTypes(
  written: string,
  original: string,
  copied: ReadonlySet<string>,
  present: ReadonlySet<string>,
): string {
  const element = findElement(written, 'Types');
  if (element === undefined) return written;

  const copiedNames = new Set([...copied].map((name) => `/${name.replace(/^\/+/, '')}`));
  /**
   * Whether a copied part is stated with that extension.
   *
   * @param extension Extension to look for, without its dot.
   * @returns True when one of the copied parts ends with it.
   */
  const copiedExtension = (extension: string): boolean =>
    [...copiedNames].some((name) => name.toLowerCase().endsWith(`.${extension}`));

  const fileDefaults = childElements(original, 'Default');
  const keptDefaults: string[] = [];
  const replacements: string[] = [];
  for (const entry of childElements(element.body, 'Default')) {
    const extension = attributeOf(entry, 'Extension')?.toLowerCase();
    const contentType = attributeOf(entry, 'ContentType');
    if (extension === undefined) {
      keptDefaults.push(entry);
      continue;
    }
    // What the file states for that extension, when it states something else: a
    // declaration is replaced only by one that disagrees with it, so an
    // extension the file and the writer both call `application/xml` keeps the
    // writer's entry and no second one is added.
    const alternative = fileDefaults.find(
      (candidate) =>
        attributeOf(candidate, 'Extension')?.toLowerCase() === extension
        && attributeOf(candidate, 'ContentType') !== contentType,
    );
    if (alternative !== undefined && copiedExtension(extension)) {
      replacements.push(alternative);
      continue;
    }
    keptDefaults.push(entry);
  }
  /** Whether a declaration names a part the package actually holds. */
  const declaresAPart = (entry: string): boolean => {
    const partName = attributeOf(entry, 'PartName')?.replace(/^\/+/, '');
    return partName === undefined || present.has(partName);
  };
  const keptOverrides = childElements(element.body, 'Override').filter(
    (entry) => declaresAPart(entry) && !copiedNames.has(attributeOf(entry, 'PartName') ?? ''),
  );

  const declaredExtensions = new Set(
    [...keptDefaults, ...replacements]
      .map((entry) => attributeOf(entry, 'Extension')?.toLowerCase())
      .filter((extension): extension is string => extension !== undefined),
  );
  const declaredParts = new Set(
    keptOverrides
      .map((entry) => attributeOf(entry, 'PartName'))
      .filter((partName): partName is string => partName !== undefined),
  );

  const added: string[] = [...replacements];
  for (const entry of fileDefaults) {
    const extension = attributeOf(entry, 'Extension')?.toLowerCase();
    if (extension === undefined || declaredExtensions.has(extension)) continue;
    declaredExtensions.add(extension);
    added.push(entry);
  }
  for (const entry of childElements(original, 'Override')) {
    const partName = attributeOf(entry, 'PartName');
    // A declaration for a part this package does not hold is a package
    // contradicting itself — and it is what dropping the calculation chain left
    // behind: the part and its relationship went, its declaration stayed, and the
    // independent audit found it on four files.
    if (partName === undefined || declaredParts.has(partName) || !declaresAPart(entry)) continue;
    declaredParts.add(partName);
    added.push(entry);
  }

  const replaced =
    keptDefaults.length + replacements.length !== childElements(element.body, 'Default').length
    || keptOverrides.length !== childElements(element.body, 'Override').length;
  if (added.length === 0 && !replaced) return written;

  // The declarations are written in full rather than appended: two entries for
  // one extension would leave the package contradicting itself.
  return replaceElement(
    written,
    element,
    `<Types${element.attributes}>${keptDefaults.join('')}${added.join('')}${keptOverrides.join('')}</Types>`,
  );
}

/**
 * Copies back the entries the writer cannot produce.
 *
 * @param archive Decompressed archive, edited in place.
 * @param parts Entries to copy, from `WorkbookModel.preservedParts`.
 * @param contentTypes Content types the file declared, when it declared any.
 * @returns `true` when the archive was changed.
 */
function applyPreservedParts(
  archive: Record<string, Uint8Array>,
  parts: PreservedParts,
  contentTypes: string | undefined,
): boolean {
  let changed = false;
  const copied = new Set<string>();

  for (const [name, bytes] of parts) {
    if (DROPPED_PARTS.has(name) || isRegeneratedPart(name)) continue;
    copied.add(name);
    // A theme the writer also produces is overwritten on purpose: the file's own
    // theme is the one its colours were written against, and a synthetic one
    // resolves the same references to different colours.
    archive[name] = bytes;
    changed = true;
  }

  const written = archive['[Content_Types].xml'];
  if (contentTypes !== undefined && written !== undefined) {
    const current = strFromU8(written);
    const merged = mergeContentTypes(current, contentTypes, copied, new Set(Object.keys(archive)));
    if (merged !== current) {
      archive['[Content_Types].xml'] = strToU8(merged);
      changed = true;
    }
  }

  return changed;
}

/** Archive entry of the relationships part that belongs to a part. */
function relationshipsPartOf(partName: string): string {
  const slash = partName.lastIndexOf('/');
  return `${partName.slice(0, slash)}/_rels/${partName.slice(slash + 1)}.rels`;
}

/**
 * Resolves a relationship target against the package.
 *
 * @param fromPart Entry the relationship was declared by.
 * @param target Target as the file stated it.
 * @returns The entry it points at, or `undefined` for an external target.
 */
function resolveRelationshipTarget(fromPart: string, target: string): string | undefined {
  if (/^[a-zA-Z][a-zA-Z0-9+.-]*:/.test(target)) return undefined;
  // A target that starts with a slash is already package-absolute. Prefixing the
  // folder to it — which this used to do — resolved a comment part to
  // `xl/worksheets/xl/comments/comment1.xml`, so the relationship was never
  // restored and the element naming it was dropped: the comment stayed in the
  // package with nothing pointing at it.
  if (target.startsWith('/')) return target.replace(/^\/+/, '');
  const folder = fromPart.slice(0, fromPart.lastIndexOf('/'));
  const resolved: string[] = [];
  for (const segment of `${folder}/${target}`.split('/')) {
    if (segment === '' || segment === '.') continue;
    if (segment === '..') resolved.pop();
    else resolved.push(segment);
  }
  return resolved.join('/');
}

/** One relationship to restore, under the id it is written with. */
export interface RestoredRelationship {
  id: string;
  element: string;
}

/** Relationships to restore for one part. */
export interface SheetRelationships {
  restored: RestoredRelationship[];
  /** Relationship id as the file stated it, to the id it is written under. */
  idMap: Map<string, string>;
}

/** Relationships to restore, keyed by worksheet index. */
export type WorkbookRelationships = Map<number, SheetRelationships>;

/**
 * Reads the relationships a part declared.
 *
 * @param xml Content of a relationships part.
 * @param fromPart Part the relationships were declared by.
 * @returns One entry per relationship.
 */
function relationshipsFrom(xml: string, fromPart: string): PreservedRelationshipModel[] {
  return childElements(xml, 'Relationship').map((element) => {
    const target = attributeOf(element, 'Target');
    const external = attributeOf(element, 'TargetMode') === 'External';
    const resolved = external || target === undefined ? undefined : resolveRelationshipTarget(fromPart, target);
    return { element, ...(resolved === undefined ? {} : { partName: resolved }), external };
  });
}

/**
 * Parts the writer already declares a relationship to.
 *
 * A theme is carried because the file's own theme is the one its colours were
 * written against, but the writer states a relationship to it as well. Restoring
 * the file's relationship too would name the same part twice, and every
 * round trip would add another one.
 */
const WRITER_REFERENCED_PARTS = new Set([
  'xl/styles.xml',
  'xl/sharedStrings.xml',
  'xl/theme/theme1.xml',
  'xl/metadata.xml',
  'xl/workbook.xml',
]);

/**
 * Plans the relationships that keep a copied part reachable.
 *
 * Only the relationships whose target is a part this project carries are kept:
 * the others belong to parts the writer produces again, and restoring them would
 * point at two different things under one id.
 *
 * @param declared Relationships the file declared.
 * @param preservedParts Entries being carried.
 * @param prefix Prefix of the ids the restored relationships are written under.
 * @returns The plan, or `undefined` when nothing has to be restored.
 */
function planRelationships(
  declared: readonly PreservedRelationshipModel[] | undefined,
  preservedParts: PreservedParts,
  prefix: string,
): SheetRelationships | undefined {
  if (declared === undefined) return undefined;

  const restored: RestoredRelationship[] = [];
  const idMap = new Map<string, string>();
  for (const entry of declared) {
    const keepsTarget =
      entry.external ||
      (entry.partName !== undefined &&
        preservedParts.has(entry.partName) &&
        !WRITER_REFERENCED_PARTS.has(entry.partName));
    if (!keepsTarget) continue;
    const id = attributeOf(entry.element, 'Id');
    if (id === undefined) continue;
    // A fresh id, in a namespace the writer never uses: a collision would
    // silently point a restored element at one of the writer's relationships.
    const replacement = `${prefix}${restored.length + 1}`;
    idMap.set(id, replacement);
    restored.push({ id: replacement, element: withAttribute(entry.element, 'Id', replacement) });
  }
  return restored.length === 0 ? undefined : { restored, idMap };
}

/**
 * Collects the relationships a copied part needs to stay reachable.
 *
 * A sheet references its drawing by relationship id, not by name, so a copied
 * drawing is invisible until the relationship that names it is restored.
 *
 * @param model Workbook about to be written.
 * @returns The plan, empty when no copied part is referenced.
 */
export function relationshipsPlan(model: WorkbookModel): WorkbookRelationships {
  const plan: WorkbookRelationships = new Map();
  model.sheets.forEach((sheet, index) => {
    const planned = planRelationships(sheet.preservedRelationships, model.preservedParts, 'cfp');
    if (planned !== undefined) plan.set(index, planned);
  });
  return plan;
}

/** `workbook.xml` parts a model carries verbatim, and their relationships. */
export interface WorkbookParts {
  elements: Map<string, string[]>;
  relationships?: SheetRelationships;
  /**
   * `<bookViews>` as the file stated it.
   *
   * Kept for everything it says about the window — its size, its position — while
   * the sheet the workbook opens on is a field of the model, not a view detail.
   */
  bookViews?: string;
  /** Index of the worksheet the workbook should open on. */
  activeSheet: number;
  /** Namespace declarations the workbook root has to carry, by prefix. */
  namespaces?: Record<string, string>;
}

/**
 * Collects the `workbook.xml` elements and relationships a model carries.
 *
 * @param model Workbook about to be written.
 * @returns The plan, or `undefined` when the workbook part carries nothing extra.
 */
/**
 * Returns the sheet a workbook can open on.
 *
 * A hidden sheet cannot be the active one: no reader shows it, and a file that
 * stated both `activeTab` on a hidden sheet and `tabSelected` on a visible one
 * would be telling two different stories. The first visible sheet is what every
 * reader would show anyway.
 *
 * @param model Workbook about to be written.
 * @returns Index of a visible worksheet.
 */
function openableSheet(model: WorkbookModel): number {
  const active = model.sheets[model.activeSheet];
  if (active !== undefined && active.visibility === 'visible') return model.activeSheet;
  const first = model.sheets.findIndex((sheet) => sheet.visibility === 'visible');
  return first < 0 ? 0 : first;
}

export function workbookPartsPlan(model: WorkbookModel): WorkbookParts | undefined {
  const elements = new Map<string, string[]>();
  for (const name of PRESERVED_WORKBOOK_ELEMENTS) {
    // `<bookViews>` is not restored like the others: the sheet a workbook opens
    // on is a field of the model, so the element is rewritten around it.
    if (name === 'bookViews') continue;
    const fragments = (model.preservedWorkbookElements.get(name) ?? []).filter((fragment) => fragment.trim() !== '');
    if (fragments.length > 0) elements.set(name, fragments);
  }
  const relationships = planRelationships(model.preservedWorkbookRelationships, model.preservedParts, 'cfw');
  const bookViews = (model.preservedWorkbookElements.get('bookViews') ?? []).find((fragment) => fragment.trim() !== '');
  const activeSheet = openableSheet(model);
  const namespaces = model.preservedWorkbookNamespaces;
  const hasNamespaces = namespaces !== undefined && Object.keys(namespaces).length > 0;
  if (
    elements.size === 0 &&
    relationships === undefined &&
    bookViews === undefined &&
    activeSheet === 0 &&
    model.activeSheet === 0 &&
    !hasNamespaces
  ) {
    return undefined;
  }
  return {
    elements,
    activeSheet,
    ...(relationships === undefined ? {} : { relationships }),
    ...(bookViews === undefined ? {} : { bookViews }),
    ...(hasNamespaces ? { namespaces } : {}),
  };
}

/**
 * Puts the elements and relationships of `workbook.xml` back.
 *
 * This is what makes a pivot cache or an external link reachable: the cache part
 * was already copied, but nothing in the package named it. A macro project is
 * the same story, one relationship further out.
 *
 * @param archive Decompressed archive, edited in place.
 * @param plan Parts to restore, from {@link workbookPartsPlan}.
 * @returns `true` when the archive was changed.
 */
function applyWorkbookParts(archive: Record<string, Uint8Array>, plan: WorkbookParts): boolean {
  const part = archive['xl/workbook.xml'];
  if (part === undefined) return false;

  let changed = false;
  const updated = insertPreservedElements(
    strFromU8(part),
    plan.elements,
    WORKBOOK_SEQUENCE,
    PRESERVED_WORKBOOK_ELEMENTS,
    plan.relationships?.idMap,
  );
  if (updated !== undefined) {
    archive['xl/workbook.xml'] = strToU8(updated);
    changed = true;
  }

  const declared = applyWorkbookNamespaces(strFromU8(archive['xl/workbook.xml']!), plan.namespaces);
  if (declared !== undefined) {
    archive['xl/workbook.xml'] = strToU8(declared);
    changed = true;
  }

  const views = applyBookViews(strFromU8(archive['xl/workbook.xml']!), plan);
  if (views !== undefined) {
    archive['xl/workbook.xml'] = strToU8(views);
    changed = true;
  }

  if (plan.relationships !== undefined) {
    const relsName = 'xl/_rels/workbook.xml.rels';
    const written = archive[relsName];
    if (written === undefined) return changed;
    const added = plan.relationships.restored.map((entry) => entry.element).join('');
    const xml = strFromU8(written);
    const closing = xml.lastIndexOf('</Relationships>');
    if (closing >= 0) {
      archive[relsName] = strToU8(`${xml.slice(0, closing)}${added}${xml.slice(closing)}`);
      changed = true;
    }
  }
  return changed;
}

/**
 * States which worksheet a workbook opens on.
 *
 * The sheet is a field of the model — the interface changes it, and a reader that
 * opens the wrong tab has lost the user's place — while the rest of `<bookViews>`
 * is window geometry, kept as the file stated it.
 *
 * @param xml Content of `xl/workbook.xml`.
 * @param plan Views to write, from {@link workbookPartsPlan}.
 * @returns The edited part, or `undefined` when nothing changed.
 */
/**
 * Declares on the workbook root the namespaces the preserved content uses.
 *
 * The root is a part this writer regenerates, and the library writes it with the
 * two namespaces it needs of its own. Anything kept verbatim that uses another
 * prefix — Excel's `xr2:uid` on `<workbookView>`, a vendor extension in a
 * preserved element — then refers to a prefix that is declared nowhere, which is
 * not a reduction but invalid XML: openpyxl refuses the whole file, and Excel has
 * every reason to.
 *
 * Only missing prefixes are added, and only for declarations the file stated:
 * what this restores is what the file said, not a namespace invented here.
 *
 * @param xml Content of `xl/workbook.xml`.
 * @param namespaces Declarations the file carried, by prefix.
 * @returns The updated part, or `undefined` when nothing was missing.
 */
function applyWorkbookNamespaces(
  xml: string,
  namespaces: Record<string, string> | undefined,
): string | undefined {
  if (namespaces === undefined) return undefined;
  const root = findElement(xml, 'workbook');
  if (root === undefined) return undefined;

  // A prefix, not a declaration: an element cannot state the same prefix twice,
  // and a file written in the strict OOXML namespace declares `r` with another
  // URI than the one the library writes. Adding ours beside it produced
  // `xmlns:r` twice — a duplicate attribute, which is not XML. The library's
  // declaration is the one in force; a strict workbook is a flavour this writer
  // does not claim to produce.
  const missing = Object.entries(namespaces).filter(
    ([prefix]) => !root.attributes.includes(`xmlns:${prefix}=`),
  );
  if (missing.length === 0) return undefined;

  const declarations = missing.map(([prefix, uri]) => ` xmlns:${prefix}="${escapeAttribute(uri)}"`).join('');
  return replaceElement(xml, root, `<workbook${root.attributes}${declarations}>${root.body}</workbook>`);
}

/**
 * Reads the namespace declarations a part's root element carried.
 *
 * @param xml Content of the part.
 * @returns Declarations by prefix, the default namespace excluded.
 */
function readPartNamespaces(xml: string): Record<string, string> {
  // The declaration comes first in a part written by a spreadsheet program, and
  // a pattern anchored at the start of the string matched `<?xml` and gave up:
  // the declarations were then never found, and the fragments stayed unbound.
  const content = xml.replace(/^<\?xml[^>]*\?>\s*/, '');
  const opening = /^<([\w:.-]+)([^>]*)>/.exec(content);
  if (opening === null) return {};
  const found: Record<string, string> = {};
  for (const match of opening[2]!.matchAll(/xmlns:([\w.-]+)="([^"]*)"/g)) {
    found[match[1]!] = match[2]!;
  }
  return found;
}

/**
 * Reads the namespace declarations a workbook root carried.
 *
 * @param xml Content of `xl/workbook.xml`.
 * @returns Declarations by prefix, the default namespace excluded.
 */
function readWorkbookNamespaces(xml: string): Record<string, string> {
  const root = findElement(xml, 'workbook');
  if (root === undefined) return {};
  const found: Record<string, string> = {};
  for (const match of root.attributes.matchAll(/xmlns:([\w.-]+)="([^"]*)"/g)) {
    found[match[1]!] = match[2]!;
  }
  return found;
}

function applyBookViews(xml: string, plan: WorkbookParts): string | undefined {
  const existing = findElement(xml, 'bookViews');
  const source = plan.bookViews ?? (existing === undefined ? undefined : xml.slice(existing.start, existing.end));
  if (source === undefined && plan.activeSheet === 0) return undefined;

  const view = source === undefined ? undefined : childElement(source, 'workbookView');
  const bookViews =
    view === undefined
      ? `<bookViews><workbookView activeTab="${plan.activeSheet}"/></bookViews>`
      : source!.replace(view, withAttribute(view, 'activeTab', String(plan.activeSheet)));

  if (existing !== undefined) return replaceElement(xml, existing, bookViews);
  const at = insertionPoint(xml, 'bookViews', WORKBOOK_SEQUENCE);
  return `${xml.slice(0, at)}${bookViews}${xml.slice(at)}`;
}

/**
 * Restores the relationships of the worksheets that need them.
 *
 * The writer may have produced a relationships part of its own — for a cell
 * hyperlink, say — so the restored entries are appended to it rather than
 * replacing it.
 *
 * @param archive Decompressed archive, edited in place.
 * @param plan Relationships to restore, from {@link relationshipsPlan}.
 * @param partPaths Worksheet part of each sheet, in workbook order.
 * @returns `true` when the archive was changed.
 */
function applyRelationships(
  archive: Record<string, Uint8Array>,
  plan: WorkbookRelationships,
  partPaths: readonly (string | undefined)[],
): boolean {
  let patched = false;
  for (const [sheetIndex, relationships] of plan) {
    const sheetPart = partPaths[sheetIndex];
    if (sheetPart === undefined) continue;

    // The relationships part belongs beside the worksheet the writer produced,
    // which is not necessarily the part the file named.
    const relsName = relationshipsPartOf(sheetPart);
    const written = archive[relsName];
    const added = relationships.restored.map((entry) => entry.element).join('');
    if (written === undefined) {
      archive[relsName] = strToU8(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
          `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${added}</Relationships>`,
      );
    } else {
      const xml = strFromU8(written);
      const closing = xml.lastIndexOf('</Relationships>');
      if (closing < 0) continue;
      archive[relsName] = strToU8(`${xml.slice(0, closing)}${added}${xml.slice(closing)}`);
    }
    patched = true;
  }
  return patched;
}

/**
 * The elements the document properties live in, in the order the schema declares.
 *
 * `CT_CoreProperties` is a sequence, and the order below is the one the format
 * states — alphabetical by local name. A part whose elements are in another order
 * is a part a strict reader may refuse, which is why a property that is not
 * already there is inserted where it belongs rather than appended.
 */
const CORE_PROPERTY_ELEMENTS: readonly {
  field: keyof DocumentPropsModel;
  local: string;
  qualified: string;
  attributes?: string;
}[] = [
  { field: 'created', local: 'created', qualified: 'dcterms:created', attributes: ' xsi:type="dcterms:W3CDTF"' },
  { field: 'creator', local: 'creator', qualified: 'dc:creator' },
  { field: 'description', local: 'description', qualified: 'dc:description' },
  { field: 'keywords', local: 'keywords', qualified: 'cp:keywords' },
  { field: 'lastModifiedBy', local: 'lastModifiedBy', qualified: 'cp:lastModifiedBy' },
  { field: 'modified', local: 'modified', qualified: 'dcterms:modified', attributes: ' xsi:type="dcterms:W3CDTF"' },
  { field: 'subject', local: 'subject', qualified: 'dc:subject' },
  { field: 'title', local: 'title', qualified: 'dc:title' },
];

/**
 * Writes the document properties a model states.
 *
 * The library writes three of the eight — a title, a subject, and keywords — and
 * reads back four, so a creator, a description, and a last modifier were lost on
 * every save the application made, without a word in the report. The part is
 * patched rather than rebuilt: properties this model does not name, such as a
 * category or a revision, are left exactly as the file held them.
 *
 * @param archive Decompressed archive, edited in place.
 * @param props Properties the model states, when it states any.
 * @returns `true` when the archive was changed.
 */
function applyCoreProperties(
  archive: Record<string, Uint8Array>,
  props: DocumentPropsModel | undefined,
): boolean {
  if (props === undefined) return false;
  const part = archive['docProps/core.xml'];
  if (part === undefined) return false;

  const xml = strFromU8(part);
  const root = findElement(xml, 'coreProperties');
  if (root === undefined) return false;
  // The prefix belongs to the file: a part written by another tool may name the
  // namespace anything, and it is rewritten with the name it came with.
  const prefix = /<(\w+):coreProperties\b/.exec(xml)?.[1];
  const tag = prefix === undefined ? 'coreProperties' : `${prefix}:coreProperties`;

  // The children are edited, not the part: an empty `<cp:coreProperties/>` is a
  // single element with no body, and appending to the part would have put the
  // properties after it rather than inside it.
  let body = root.body;
  let changed = false;
  for (const { field, local, qualified, attributes } of CORE_PROPERTY_ELEMENTS) {
    const value = props[field];
    // A property the model does not state is left alone: erasing one would lose
    // what the file held, and this patch exists to lose nothing.
    if (value === undefined || value === '') continue;
    const element = `<${qualified}${attributes ?? ''}>${escapeText(value)}</${qualified}>`;
    const pattern = new RegExp(
      `<${PREFIX}${local}\\b[^>]*\\/>|<${PREFIX}${local}\\b[^>]*>[\\s\\S]*?</${PREFIX}${local}\\s*>`,
    );
    const existing = pattern.exec(body);
    if (existing !== null) {
      if (existing[0] === element) continue;
      body = `${body.slice(0, existing.index)}${element}${body.slice(existing.index + existing[0].length)}`;
      changed = true;
      continue;
    }
    const at = corePropertyInsertionPoint(body, local);
    body = `${body.slice(0, at)}${element}${body.slice(at)}`;
    changed = true;
  }

  if (!changed) return false;
  archive['docProps/core.xml'] = strToU8(replaceElement(xml, root, `<${tag}${root.attributes}>${body}</${tag}>`));
  return true;
}

/**
 * Finds where a property belongs among the ones a part already states.
 *
 * @param body Children of the core-properties element.
 * @param local Local name of the property to place.
 * @returns The offset it should be inserted at.
 */
function corePropertyInsertionPoint(body: string, local: string): number {
  for (const match of body.matchAll(new RegExp(`<${PREFIX}([\\w]+)[\\s/>]`, 'g'))) {
    const name = match[1];
    if (name !== undefined && name.localeCompare(local) > 0) return match.index;
  }
  return body.length;
}

/**
 * Asks every reader to recompute the formulas when it opens the file.
 *
 * The model keeps the values a file carried, and the engine that would refresh
 * them is not wired into saving yet, so a formula whose inputs were edited would
 * otherwise be shown with its previous result by any reader that trusts the
 * cached values. `fullCalcOnLoad` is the format's own way of saying "do not".
 *
 * @param archive Decompressed archive, edited in place.
 * @returns `true` when the archive was changed.
 */
function forceFullCalculation(archive: Record<string, Uint8Array>): boolean {
  const part = archive['xl/workbook.xml'];
  if (part === undefined) return false;
  const xml = strFromU8(part);
  // A file that states its own calculation properties is left as it is.
  if (xml.includes('<calcPr')) return false;

  const closing = xml.lastIndexOf('</workbook>');
  if (closing < 0) return false;
  archive['xl/workbook.xml'] = strToU8(
    `${xml.slice(0, closing)}<calcPr calcId="0" fullCalcOnLoad="1"/>${xml.slice(closing)}`,
  );
  return true;
}

/**
 * Edits a written archive in place.
 *
 * Every other byte is preserved: only the parts a patch actually concerns are
 * rewritten, and the archive is rebuilt once for all of them.
 *
 * @param bytes Archive produced by the writer.
 * @param patches Edits to apply.
 * @returns The patched archive, or `undefined` when nothing could be applied.
 */
export function patchWorkbookArchive(bytes: Uint8Array, patches: ArchivePatches): Uint8Array | undefined {
  const decorations = patches.decorations;
  const hasDecorations = decorations !== undefined && decorations.size > 0;
  const styleExtras = patches.styleExtras;
  const hasStyleExtras = styleExtras !== undefined && styleExtras.size > 0;
  const structure = patches.structure;
  const hasStructure = structure !== undefined && structure.size > 0;
  const preserved = patches.preserved;
  const hasPreserved = preserved !== undefined && preserved.size > 0;
  const tabColors = patches.tabColors;
  const hasTabColors = tabColors !== undefined && tabColors.size > 0;
  const pageSetUpPr = patches.pageSetUpPr;
  const hasPageSetUpPr = pageSetUpPr !== undefined && pageSetUpPr.size > 0;
  const sheetNamespaces = patches.sheetNamespaces;
  const preservedStyles = patches.preservedStyles;
  const hasPreservedStyles = preservedStyles !== undefined && preservedStyles.size > 0;
  const preservedParts = patches.preservedParts;
  const hasPreservedParts = (preservedParts !== undefined && preservedParts.size > 0) || patches.preservedContentTypes !== undefined;
  const relationships = patches.relationships ?? new Map();
  const hasRelationships = relationships.size > 0;
  const workbookParts = patches.workbookParts;
  const hasWorkbookParts = workbookParts !== undefined;
  if (
    !hasDecorations &&
    !hasStyleExtras &&
    !hasStructure &&
    !hasPreserved &&
    !hasTabColors &&
    !hasPageSetUpPr &&
    !hasPreservedStyles &&
    !hasPreservedParts &&
    !(sheetNamespaces !== undefined && sheetNamespaces.size > 0) &&
    !hasRelationships &&
    !hasWorkbookParts &&
    patches.fullRecalculation !== true
  ) {
    return undefined;
  }

  let archive: Record<string, Uint8Array>;
  try {
    archive = safeUnzip(bytes);
  } catch (error) {
    if (error instanceof ArchiveLimitError) throw error;
    return undefined;
  }

  // Every patch has to agree on which part is which sheet, and the answer is a
  // property of the archive, so it is computed once for all of them.
  const partPaths = sheetPartPaths(archive);

  let changed = false;
  // Decorations run first: a cell that also needs extras is then repointed at
  // the decorated format, which the extras patch clones and so keeps.
  if (hasDecorations) changed = applyDecorations(archive, decorations, partPaths) || changed;
  if (hasStyleExtras) changed = applyStyleExtras(archive, styleExtras, partPaths) || changed;
  if (hasStructure) changed = applyStructure(archive, structure, partPaths) || changed;
  // The elements go in before the relationships that name them, so that the ids
  // they carry are the ones the plan decided on.
  if (hasPreserved) changed = applyPreserved(archive, preserved, partPaths, relationships) || changed;
  if (hasRelationships) changed = applyRelationships(archive, relationships, partPaths) || changed;
  if (hasTabColors) changed = applyTabColors(archive, tabColors, partPaths) || changed;
  if (hasPageSetUpPr) changed = applyPageSetUpPr(archive, pageSetUpPr, partPaths) || changed;
  if (sheetNamespaces !== undefined && sheetNamespaces.size > 0) {
    changed = applySheetNamespaces(archive, sheetNamespaces, partPaths) || changed;
  }
  // Styles and parts run last: the patches above append to `styles.xml` and the
  // writer produced the whole package, so both have to be complete by now.
  if (hasPreservedStyles) changed = applyPreservedStyles(archive, preservedStyles) || changed;
  if (hasPreservedParts) {
    changed = applyPreservedParts(archive, preservedParts ?? new Map(), patches.preservedContentTypes) || changed;
  }
  // The document properties are written after the parts were copied back: a
  // preserved `docProps/core.xml` holds the file's own words, and the model's are
  // what the user's document says now.
  if (applyCoreProperties(archive, patches.coreProperties)) changed = true;
  if (patches.fullRecalculation === true) changed = forceFullCalculation(archive) || changed;
  // The workbook part is patched last: `forceFullCalculation` inserts `calcPr`
  // into it, and an element kept verbatim has to be placed around a `calcPr`
  // that is already there — `pivotCaches` is declared after it, not before.
  if (hasWorkbookParts) changed = applyWorkbookParts(archive, workbookParts) || changed;

  if (!changed) return undefined;

  return zipSync(archive, { level: 6 });
}

