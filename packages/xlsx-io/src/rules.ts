/**
 * Conditional formatting (`<conditionalFormatting>` + `<dxfs>`) and data
 * validation (`<dataValidations>`) OOXML serialization and extraction.
 *
 * Fidelity rule (CellForge Invariant #7):
 * - Foreign rules from Excel/openpyxl stay untouched in `preservedElements`
 *   (and their `<dxf>` entries stay at their original indices in `styles.xml`).
 * - CellForge-authored rules carry the CellForge stamp (`CELLFORGE_EXT_URI`)
 *   and re-serialize cleanly across round-trips while remaining standard
 *   ECMA-376 XML readable by Excel, LibreOffice, and openpyxl.
 */

import { strFromU8, strToU8 } from 'fflate';
import {
  iconSetCount,
  nextRuleId,
  normalizeRgbHex,
  type ConditionalFormatIconSet,
  type ConditionalFormatOperator,
  type ConditionalFormatRuleKind,
  type ConditionalFormatRuleModel,
  type ConditionalFormatStyleModel,
  type DataValidationModel,
  type DataValidationOperator,
  type DataValidationType,
  type SheetModel,
  type WorkbookModel,
} from '@cellforge/model';

import {
  CELLFORGE_EXT_URI,
  CELLFORGE_NS,
  escapeAttr,
  escapeBody,
  hasStamp,
  insertWorksheetChild,
  mainStamp,
  sheetPartPaths,
} from './package-parts.js';
import {
  attributeOf,
  childElement,
  childElements,
  decodeText,
  directChildren,
  findElement,
  replaceElement,
  setAttribute,
} from './xml-text.js';

const CF_KINDS = new Set<string>([
  'cellIs',
  'containsText',
  'notContainsText',
  'beginsWith',
  'endsWith',
  'duplicateValues',
  'uniqueValues',
  'top10',
  'aboveAverage',
  'dataBar',
  'colorScale',
  'iconSet',
  'expression',
]);

const CF_ICON_SETS = new Set<string>([
  '3TrafficLights1',
  '3Arrows',
  '3Flags',
  '3Stars',
  '4Arrows',
  '5Rating',
]);

const CF_OPERATORS = new Set<string>([
  'greaterThan',
  'lessThan',
  'greaterThanOrEqual',
  'lessThanOrEqual',
  'equal',
  'notEqual',
  'between',
  'notBetween',
]);

const DV_TYPES = new Set<string>(['list', 'whole', 'decimal', 'date', 'textLength', 'custom']);

const DV_OPERATORS = new Set<string>([
  'between',
  'notBetween',
  'equal',
  'notEqual',
  'greaterThan',
  'lessThan',
  'greaterThanOrEqual',
  'lessThanOrEqual',
]);

/** Reports whether the workbook carries any modelled conditional formatting or data validation rules. */
export function workbookHasSheetRules(model: WorkbookModel): boolean {
  return model.sheets.some(
    (sheet) => (sheet.conditionalFormats?.length ?? 0) > 0 || (sheet.dataValidations?.length ?? 0) > 0,
  );
}

// ---------------------------------------------------------------------------
// DXF (Differential Formats in xl/styles.xml)
// ---------------------------------------------------------------------------

function serializeDxf(style: ConditionalFormatStyleModel): string {
  const parts: string[] = [];
  const fontParts: string[] = [];
  if (style.bold === true) fontParts.push('<b/>');
  if (style.italic === true) fontParts.push('<i/>');
  if (style.underline === true) fontParts.push('<u/>');
  const fontHex = normalizeRgbHex(style.fontColor);
  if (fontHex !== undefined) fontParts.push(`<color rgb="FF${fontHex}"/>`);
  if (fontParts.length > 0) parts.push(`<font>${fontParts.join('')}</font>`);

  const fillHex = normalizeRgbHex(style.fillColor);
  if (fillHex !== undefined) {
    parts.push(`<fill><patternFill patternType="solid"><bgColor rgb="FF${fillHex}"/></patternFill></fill>`);
  }
  return `<dxf>${parts.join('')}</dxf>`;
}

function parseDxf(dxfXml: string): ConditionalFormatStyleModel | undefined {
  const style: ConditionalFormatStyleModel = {};
  const fontEl = childElement(dxfXml, 'font');
  if (fontEl !== undefined) {
    if (childElement(fontEl, 'b') !== undefined) style.bold = true;
    if (childElement(fontEl, 'i') !== undefined) style.italic = true;
    if (childElement(fontEl, 'u') !== undefined) style.underline = true;
    const colorEl = childElement(fontEl, 'color');
    const rgb = colorEl === undefined ? undefined : normalizeRgbHex(attributeOf(colorEl, 'rgb'));
    if (rgb !== undefined) style.fontColor = rgb;
  }
  const fillEl = childElement(dxfXml, 'fill');
  if (fillEl !== undefined) {
    const bgEl = childElement(fillEl, 'bgColor') ?? childElement(fillEl, 'fgColor');
    const rgb = bgEl === undefined ? undefined : normalizeRgbHex(attributeOf(bgEl, 'rgb'));
    if (rgb !== undefined) style.fillColor = rgb;
  }
  return Object.keys(style).length > 0 ? style : undefined;
}

function parseExistingDxfs(stylesXml: string): string[] {
  const dxfs = findElement(stylesXml, 'dxfs');
  if (dxfs === undefined || dxfs.body === '') return [];
  return childElements(dxfs.body, 'dxf');
}

function writeStylesWithAppendedDxfs(stylesXml: string, newDxfs: readonly string[]): string {
  if (newDxfs.length === 0) return stylesXml;
  const existing = parseExistingDxfs(stylesXml);
  const combined = [...existing, ...newDxfs];
  const block = `<dxfs count="${String(combined.length)}">${combined.join('')}</dxfs>`;
  const current = findElement(stylesXml, 'dxfs');
  if (current !== undefined) {
    return replaceElement(stylesXml, current, block);
  }
  const tableStyles = findElement(stylesXml, 'tableStyles');
  if (tableStyles !== undefined) {
    return `${stylesXml.slice(0, tableStyles.start)}${block}${stylesXml.slice(tableStyles.start)}`;
  }
  const extLst = findElement(stylesXml, 'extLst');
  if (extLst !== undefined) {
    return `${stylesXml.slice(0, extLst.start)}${block}${stylesXml.slice(extLst.start)}`;
  }
  const closeIdx = stylesXml.lastIndexOf('</styleSheet>');
  if (closeIdx < 0) return stylesXml;
  return `${stylesXml.slice(0, closeIdx)}${block}${stylesXml.slice(closeIdx)}`;
}

// ---------------------------------------------------------------------------
// Conditional Formatting Serialization & Parsing
// ---------------------------------------------------------------------------

function serializeConditionalFormatXml(rule: ConditionalFormatRuleModel, dxfId: number | undefined): string {
  const attrs: string[] = [`type="${escapeAttr(rule.kind)}"`, `priority="${String(rule.priority)}"`];
  if (dxfId !== undefined) attrs.push(`dxfId="${String(dxfId)}"`);
  if (rule.stopIfTrue === true) attrs.push('stopIfTrue="1"');
  if (rule.kind === 'cellIs' && rule.operator !== undefined) {
    attrs.push(`operator="${escapeAttr(rule.operator)}"`);
  }
  if (
    (rule.kind === 'containsText' ||
      rule.kind === 'notContainsText' ||
      rule.kind === 'beginsWith' ||
      rule.kind === 'endsWith') &&
    rule.text !== undefined
  ) {
    attrs.push(`operator="${escapeAttr(rule.kind)}"`, `text="${escapeAttr(rule.text)}"`);
  }
  if (rule.kind === 'top10') {
    if (rule.rank !== undefined) attrs.push(`rank="${String(rule.rank)}"`);
    if (rule.percent === true) attrs.push('percent="1"');
    if (rule.bottom === true) attrs.push('bottom="1"');
  }
  if (rule.kind === 'aboveAverage' && rule.aboveAverage === false) {
    attrs.push('aboveAverage="0"');
  }

  let body = '';
  if (rule.kind === 'dataBar') {
    const color = normalizeRgbHex(rule.dataBarColor) ?? '0B6E4F';
    body = `<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF${color}"/></dataBar>`;
  } else if (rule.kind === 'colorScale') {
    const colors = rule.colorScaleColors ?? ['F8696B', 'FFEB84', '63BE7B'];
    const cfvos =
      colors.length >= 3
        ? '<cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/>'
        : '<cfvo type="min"/><cfvo type="max"/>';
    const colorEls = colors.map((c) => `<color rgb="FF${normalizeRgbHex(c) ?? '63BE7B'}"/>`).join('');
    body = `<colorScale>${cfvos}${colorEls}</colorScale>`;
  } else if (rule.kind === 'iconSet') {
    const preset: ConditionalFormatIconSet = rule.iconSet ?? '3TrafficLights1';
    const count = iconSetCount(preset);
    const iconAttrs = [`iconSet="${escapeAttr(preset)}"`];
    if (rule.iconShowValue === false) iconAttrs.push('showValue="0"');
    if (rule.iconReverse === true) iconAttrs.push('reverse="1"');
    const thresholds =
      count === 5 ? [0, 20, 40, 60, 80] : count === 4 ? [0, 25, 50, 75] : [0, 33, 67];
    const cfvos = thresholds.map((v) => `<cfvo type="percent" val="${v}"/>`).join('');
    body = `<iconSet ${iconAttrs.join(' ')}>${cfvos}</iconSet>`;
  } else {
    if (rule.formula1 !== undefined && rule.formula1 !== '') {
      body += `<formula>${escapeBody(rule.formula1)}</formula>`;
    }
    if (rule.formula2 !== undefined && rule.formula2 !== '') {
      body += `<formula>${escapeBody(rule.formula2)}</formula>`;
    }
  }

  const cfRule = body === '' ? `<cfRule ${attrs.join(' ')}/>` : `<cfRule ${attrs.join(' ')}>${body}</cfRule>`;
  return `<conditionalFormatting sqref="${escapeAttr(rule.sqref)}">${cfRule}${mainStamp()}</conditionalFormatting>`;
}

function parseConditionalFormattingFragment(
  xml: string,
  dxfs: readonly string[],
): { rules: ConditionalFormatRuleModel[]; usedDxfIds: number[] } {
  const root = findElement(xml, 'conditionalFormatting');
  const sqref = root === undefined ? undefined : attributeOf(root.attributes, 'sqref');
  if (root === undefined || sqref === undefined || sqref.trim() === '') {
    return { rules: [], usedDxfIds: [] };
  }
  const rules: ConditionalFormatRuleModel[] = [];
  const usedDxfIds: number[] = [];

  for (const cfRuleXml of childElements(root.body, 'cfRule')) {
    const kind = attributeOf(cfRuleXml, 'type');
    if (kind === undefined || !CF_KINDS.has(kind)) continue;
    const priorityRaw = Number(attributeOf(cfRuleXml, 'priority') ?? '1');
    const priority = Number.isFinite(priorityRaw) && priorityRaw > 0 ? priorityRaw : rules.length + 1;
    const rule: ConditionalFormatRuleModel = {
      id: nextRuleId('cf'),
      sqref: sqref.trim(),
      kind: kind as ConditionalFormatRuleKind,
      priority,
    };
    if (attributeOf(cfRuleXml, 'stopIfTrue') === '1') rule.stopIfTrue = true;
    const op = attributeOf(cfRuleXml, 'operator');
    if (op !== undefined && CF_OPERATORS.has(op)) rule.operator = op as ConditionalFormatOperator;
    const textAttr = attributeOf(cfRuleXml, 'text');
    if (textAttr !== undefined) rule.text = decodeText(textAttr);
    const rankAttr = attributeOf(cfRuleXml, 'rank');
    if (rankAttr !== undefined && Number.isFinite(Number(rankAttr))) rule.rank = Number(rankAttr);
    if (attributeOf(cfRuleXml, 'percent') === '1') rule.percent = true;
    if (attributeOf(cfRuleXml, 'bottom') === '1') rule.bottom = true;
    if (attributeOf(cfRuleXml, 'aboveAverage') === '0') rule.aboveAverage = false;

    const dxfIdAttr = attributeOf(cfRuleXml, 'dxfId');
    if (dxfIdAttr !== undefined) {
      const idx = Number(dxfIdAttr);
      if (Number.isInteger(idx) && idx >= 0 && idx < dxfs.length) {
        usedDxfIds.push(idx);
        const parsedStyle = parseDxf(dxfs[idx]!);
        if (parsedStyle !== undefined) rule.style = parsedStyle;
      }
    }

    const formulas = childElements(cfRuleXml, 'formula').map((el) => {
      const found = findElement(el, 'formula');
      return found === undefined ? '' : decodeText(found.body);
    });
    if (formulas[0] !== undefined && formulas[0] !== '') rule.formula1 = formulas[0];
    if (formulas[1] !== undefined && formulas[1] !== '') rule.formula2 = formulas[1];

    const dataBarEl = childElement(cfRuleXml, 'dataBar');
    if (dataBarEl !== undefined) {
      const colorEl = childElement(dataBarEl, 'color');
      const rgb = colorEl === undefined ? undefined : normalizeRgbHex(attributeOf(colorEl, 'rgb'));
      if (rgb !== undefined) rule.dataBarColor = rgb;
    }

    const colorScaleEl = childElement(cfRuleXml, 'colorScale');
    if (colorScaleEl !== undefined) {
      const colors = childElements(colorScaleEl, 'color')
        .map((el) => normalizeRgbHex(attributeOf(el, 'rgb')))
        .filter((c): c is string => c !== undefined);
      if (colors.length >= 2) rule.colorScaleColors = colors.slice(0, 3);
    }

    const iconSetEl = childElement(cfRuleXml, 'iconSet');
    if (iconSetEl !== undefined) {
      const preset = attributeOf(iconSetEl, 'iconSet');
      rule.iconSet =
        preset !== undefined && CF_ICON_SETS.has(preset)
          ? (preset as ConditionalFormatIconSet)
          : '3TrafficLights1';
      if (attributeOf(iconSetEl, 'reverse') === '1') rule.iconReverse = true;
      if (attributeOf(iconSetEl, 'showValue') === '0') rule.iconShowValue = false;
    }

    rules.push(rule);
  }
  return { rules, usedDxfIds };
}

// ---------------------------------------------------------------------------
// Data Validation Serialization & Parsing
// ---------------------------------------------------------------------------

function serializeDataValidationXml(rule: DataValidationModel): string {
  const attrs: string[] = [`type="${escapeAttr(rule.type)}"`];
  if (rule.type !== 'list' && rule.type !== 'custom' && rule.operator !== undefined) {
    attrs.push(`operator="${escapeAttr(rule.operator)}"`);
  }
  attrs.push(rule.allowBlank === false ? 'allowBlank="0"' : 'allowBlank="1"');
  // ECMA-376 quirk: showDropDown="1" HIDES the in-cell arrow; omit it to show the dropdown.
  if (rule.type === 'list' && rule.showDropDown === false) {
    attrs.push('showDropDown="1"');
  }
  if (rule.promptTitle !== undefined || rule.prompt !== undefined) {
    attrs.push('showInputMessage="1"');
    if (rule.promptTitle !== undefined) attrs.push(`promptTitle="${escapeAttr(rule.promptTitle)}"`);
    if (rule.prompt !== undefined) attrs.push(`prompt="${escapeAttr(rule.prompt)}"`);
  }
  if (rule.errorTitle !== undefined || rule.error !== undefined || rule.errorStyle !== undefined) {
    attrs.push('showErrorMessage="1"');
    if (rule.errorStyle !== undefined && rule.errorStyle !== 'stop') {
      attrs.push(`errorStyle="${escapeAttr(rule.errorStyle)}"`);
    }
    if (rule.errorTitle !== undefined) attrs.push(`errorTitle="${escapeAttr(rule.errorTitle)}"`);
    if (rule.error !== undefined) attrs.push(`error="${escapeAttr(rule.error)}"`);
  }
  attrs.push(`sqref="${escapeAttr(rule.sqref)}"`);

  let body = `<formula1>${escapeBody(rule.formula1)}</formula1>`;
  if (rule.formula2 !== undefined && rule.formula2 !== '') {
    body += `<formula2>${escapeBody(rule.formula2)}</formula2>`;
  }
  return `<dataValidation ${attrs.join(' ')}>${body}</dataValidation>`;
}

function parseDataValidationElement(dvXml: string): DataValidationModel | undefined {
  const root = findElement(dvXml, 'dataValidation');
  if (root === undefined) return undefined;
  const type = attributeOf(root.attributes, 'type');
  const sqref = attributeOf(root.attributes, 'sqref');
  if (type === undefined || !DV_TYPES.has(type) || sqref === undefined || sqref.trim() === '') return undefined;
  const f1El = findElement(root.body, 'formula1');
  const formula1 = f1El === undefined ? '' : decodeText(f1El.body).trim();
  if (formula1 === '') return undefined;

  const rule: DataValidationModel = {
    id: nextRuleId('dv'),
    sqref: sqref.trim(),
    type: type as DataValidationType,
    formula1,
    allowBlank: attributeOf(root.attributes, 'allowBlank') === '1',
  };
  const op = attributeOf(root.attributes, 'operator');
  if (op !== undefined && DV_OPERATORS.has(op)) rule.operator = op as DataValidationOperator;
  const f2El = findElement(root.body, 'formula2');
  if (f2El !== undefined && decodeText(f2El.body).trim() !== '') {
    rule.formula2 = decodeText(f2El.body).trim();
  }
  if (type === 'list') {
    // ECMA-376: showDropDown="1" hides the dropdown; absent or "0" shows it.
    rule.showDropDown = attributeOf(root.attributes, 'showDropDown') !== '1';
  }
  const promptTitle = attributeOf(root.attributes, 'promptTitle');
  const prompt = attributeOf(root.attributes, 'prompt');
  const errorTitle = attributeOf(root.attributes, 'errorTitle');
  const error = attributeOf(root.attributes, 'error');
  const errorStyle = attributeOf(root.attributes, 'errorStyle');
  if (promptTitle !== undefined) rule.promptTitle = decodeText(promptTitle);
  if (prompt !== undefined) rule.prompt = decodeText(prompt);
  if (errorTitle !== undefined) rule.errorTitle = decodeText(errorTitle);
  if (error !== undefined) rule.error = decodeText(error);
  if (errorStyle === 'stop' || errorStyle === 'warning' || errorStyle === 'information') {
    rule.errorStyle = errorStyle;
  }
  return rule;
}

function mergeDataValidationsIntoSheet(sheetXml: string, newDvElements: readonly string[]): string {
  if (newDvElements.length === 0) return sheetXml;
  const existing = findElement(sheetXml, 'dataValidations');
  if (existing !== undefined) {
    const existingChildren = childElements(existing.body, 'dataValidation');
    const total = existingChildren.length + newDvElements.length;
    const updatedAttrs = setAttribute(existing.attributes, 'count', String(total));
    const replacement = `<dataValidations${updatedAttrs}>${existing.body}${newDvElements.join('')}</dataValidations>`;
    return replaceElement(sheetXml, existing, replacement);
  }
  const container = `<dataValidations count="${String(newDvElements.length)}">${newDvElements.join('')}</dataValidations>`;
  return insertWorksheetChild(sheetXml, 'dataValidations', container);
}

function dvFingerprint(rule: DataValidationModel): string {
  return `${rule.sqref}|${rule.type}|${rule.formula1}`;
}

function addDvStampExtension(sheetXml: string, rules: readonly DataValidationModel[]): string {
  const keys = rules.map((r) => `<cf:dvKey>${escapeBody(dvFingerprint(r))}</cf:dvKey>`).join('');
  const ext = `<ext uri="${CELLFORGE_EXT_URI}" xmlns:cf="${CELLFORGE_NS}"><cf:dvOwned>${keys}</cf:dvOwned></ext>`;
  // Must match ONLY a direct worksheet child `<extLst>`, never a nested `<conditionalFormatting><extLst>`.
  const topExtSpan = directChildren(sheetXml).find((child) => child.name === 'extLst');
  if (topExtSpan !== undefined) {
    const slice = sheetXml.slice(topExtSpan.start, topExtSpan.end);
    const parsed = findElement(slice, 'extLst');
    if (parsed !== undefined) {
      const updated = `<extLst${parsed.attributes}>${parsed.body}${ext}</extLst>`;
      return `${sheetXml.slice(0, topExtSpan.start)}${updated}${sheetXml.slice(topExtSpan.end)}`;
    }
  }
  return insertWorksheetChild(sheetXml, 'extLst', `<extLst>${ext}</extLst>`);
}

// ---------------------------------------------------------------------------
// Archive Application (Write) & Extraction (Read)
// ---------------------------------------------------------------------------

/** Writes modelled conditional formats and data validations into an unzipped `.xlsx` archive. */
export function applySheetRulesArchive(archive: Record<string, Uint8Array>, model: WorkbookModel): boolean {
  if (!workbookHasSheetRules(model)) return false;
  const paths = sheetPartPaths(archive);
  const stylesPart = archive['xl/styles.xml'];
  let stylesXml = stylesPart === undefined ? undefined : strFromU8(stylesPart);
  const existingDxfCount = stylesXml === undefined ? 0 : parseExistingDxfs(stylesXml).length;
  const appendedDxfs: string[] = [];
  let changed = false;

  model.sheets.forEach((sheet, sheetIndex) => {
    const cfRules = sheet.conditionalFormats ?? [];
    const dvRules = sheet.dataValidations ?? [];
    if (cfRules.length === 0 && dvRules.length === 0) return;
    const partPath = paths[sheetIndex];
    if (partPath === undefined) return;
    const partBytes = archive[partPath];
    if (partBytes === undefined) return;
    let sheetXml = strFromU8(partBytes);

    for (const rule of cfRules) {
      let dxfId: number | undefined;
      if (rule.kind !== 'dataBar' && rule.kind !== 'colorScale' && rule.style !== undefined) {
        dxfId = existingDxfCount + appendedDxfs.length;
        appendedDxfs.push(serializeDxf(rule.style));
      }
      const cfXml = serializeConditionalFormatXml(rule, dxfId);
      sheetXml = insertWorksheetChild(sheetXml, 'conditionalFormatting', cfXml);
      changed = true;
    }

    if (dvRules.length > 0) {
      const serialized = dvRules.map((rule) => serializeDataValidationXml(rule));
      sheetXml = mergeDataValidationsIntoSheet(sheetXml, serialized);
      sheetXml = addDvStampExtension(sheetXml, dvRules);
      changed = true;
    }

    archive[partPath] = strToU8(sheetXml);
  });

  if (appendedDxfs.length > 0 && stylesXml !== undefined) {
    stylesXml = writeStylesWithAppendedDxfs(stylesXml, appendedDxfs);
    archive['xl/styles.xml'] = strToU8(stylesXml);
    changed = true;
  }

  return changed;
}

/**
 * Lifts CellForge-stamped conditional formatting and data validation rules from
 * `sheet.preservedElements` into `sheet.conditionalFormats` / `sheet.dataValidations`.
 *
 * Foreign rules without the CellForge stamp stay untouched in `preservedElements`.
 */
export function extractSheetRules(model: WorkbookModel): void {
  const dxfsFragments = model.styles.preservedElements.get('dxfs') ?? [];
  const allDxfs = dxfsFragments.flatMap((frag) => {
    const el = findElement(frag, 'dxfs');
    return el === undefined ? [] : childElements(el.body, 'dxf');
  });
  const ownedDxfIndices = new Set<number>();
  const foreignReferencedDxfs = new Set<number>();

  for (const sheet of model.sheets) {
    // 1. Conditional Formatting (stamped fragments only)
    const cfFragments = sheet.preservedElements.get('conditionalFormatting') ?? [];
    if (cfFragments.length > 0) {
      const keptForeign: string[] = [];
      const lifted: ConditionalFormatRuleModel[] = [];
      for (const fragment of cfFragments) {
        if (hasStamp(fragment)) {
          const parsed = parseConditionalFormattingFragment(fragment, allDxfs);
          if (parsed.rules.length > 0) {
            lifted.push(...parsed.rules);
            for (const idx of parsed.usedDxfIds) ownedDxfIndices.add(idx);
            continue;
          }
        }
        keptForeign.push(fragment);
        for (const match of fragment.matchAll(/\bdxfId="(\d+)"/g)) {
          foreignReferencedDxfs.add(Number(match[1]));
        }
      }
      if (lifted.length > 0) {
        sheet.conditionalFormats = [...(sheet.conditionalFormats ?? []), ...lifted];
        if (keptForeign.length === 0) sheet.preservedElements.delete('conditionalFormatting');
        else sheet.preservedElements.set('conditionalFormatting', keptForeign);
      }
    }

    // 2. Data Validations (stamped via worksheet extLst)
    const extFragments = sheet.preservedElements.get('extLst') ?? [];
    const ownedDvKeys = new Set<string>();
    const keptExtFragments: string[] = [];
    for (const extFrag of extFragments) {
      if (!extFrag.includes(CELLFORGE_EXT_URI) || !extFrag.includes('dvOwned')) {
        keptExtFragments.push(extFrag);
        continue;
      }
      const extRoot = findElement(extFrag, 'extLst');
      if (extRoot === undefined) {
        keptExtFragments.push(extFrag);
        continue;
      }
      const remainingExts: string[] = [];
      for (const extEl of childElements(extRoot.body, 'ext')) {
        if (attributeOf(extEl, 'uri') === CELLFORGE_EXT_URI && extEl.includes('dvOwned')) {
          for (const keyEl of childElements(extEl, 'dvKey')) {
            const found = findElement(keyEl, 'dvKey');
            if (found !== undefined) ownedDvKeys.add(decodeText(found.body));
          }
        } else {
          remainingExts.push(extEl);
        }
      }
      if (remainingExts.length > 0) {
        keptExtFragments.push(`<extLst${extRoot.attributes}>${remainingExts.join('')}</extLst>`);
      }
    }

    if (ownedDvKeys.size > 0) {
      if (keptExtFragments.length === 0) sheet.preservedElements.delete('extLst');
      else sheet.preservedElements.set('extLst', keptExtFragments);

      const dvFragments = sheet.preservedElements.get('dataValidations') ?? [];
      const keptDvContainers: string[] = [];
      const liftedDv: DataValidationModel[] = [];
      for (const container of dvFragments) {
        const root = findElement(container, 'dataValidations');
        if (root === undefined) {
          keptDvContainers.push(container);
          continue;
        }
        const foreignChildren: string[] = [];
        for (const childXml of childElements(root.body, 'dataValidation')) {
          const parsed = parseDataValidationElement(childXml);
          if (parsed !== undefined && ownedDvKeys.has(dvFingerprint(parsed))) {
            liftedDv.push(parsed);
          } else {
            foreignChildren.push(childXml);
          }
        }
        if (foreignChildren.length > 0) {
          const attrs = setAttribute(root.attributes, 'count', String(foreignChildren.length));
          keptDvContainers.push(`<dataValidations${attrs}>${foreignChildren.join('')}</dataValidations>`);
        }
      }
      if (liftedDv.length > 0) {
        sheet.dataValidations = [...(sheet.dataValidations ?? []), ...liftedDv];
        if (keptDvContainers.length === 0) sheet.preservedElements.delete('dataValidations');
        else sheet.preservedElements.set('dataValidations', keptDvContainers);
      }
    }
  }

  // Strip trailing CellForge-owned `<dxf>` entries that no foreign preserved rule references,
  // so repeated round-trips never grow `<dxfs>` monotonically.
  if (ownedDxfIndices.size > 0 && allDxfs.length > 0) {
    let keepCount = allDxfs.length;
    while (keepCount > 0 && ownedDxfIndices.has(keepCount - 1) && !foreignReferencedDxfs.has(keepCount - 1)) {
      keepCount -= 1;
    }
    if (keepCount === 0) {
      model.styles.preservedElements.delete('dxfs');
    } else if (keepCount < allDxfs.length) {
      const kept = allDxfs.slice(0, keepCount);
      model.styles.preservedElements.set('dxfs', [`<dxfs count="${String(kept.length)}">${kept.join('')}</dxfs>`]);
    }
  }
}

/**
 * Read-only preview parser for foreign Excel `<conditionalFormatting>` and
 * `<dataValidations>` carried in `sheet.preservedElements`.
 *
 * Lets the grid visually show foreign dropdowns and highlights without lifting
 * or rewriting their untouched XML parts.
 */
export function inspectForeignSheetRules(
  model: WorkbookModel,
  sheet: SheetModel,
): { conditionalFormats: ConditionalFormatRuleModel[]; dataValidations: DataValidationModel[] } {
  const dxfsFragments = model.styles.preservedElements.get('dxfs') ?? [];
  const allDxfs = dxfsFragments.flatMap((frag) => {
    const el = findElement(frag, 'dxfs');
    return el === undefined ? [] : childElements(el.body, 'dxf');
  });
  const conditionalFormats: ConditionalFormatRuleModel[] = [];
  for (const frag of sheet.preservedElements.get('conditionalFormatting') ?? []) {
    conditionalFormats.push(...parseConditionalFormattingFragment(frag, allDxfs).rules);
  }
  const dataValidations: DataValidationModel[] = [];
  for (const container of sheet.preservedElements.get('dataValidations') ?? []) {
    const root = findElement(container, 'dataValidations');
    if (root === undefined) continue;
    for (const childXml of childElements(root.body, 'dataValidation')) {
      const parsed = parseDataValidationElement(childXml);
      if (parsed !== undefined) dataValidations.push(parsed);
    }
  }
  return { conditionalFormats, dataValidations };
}
