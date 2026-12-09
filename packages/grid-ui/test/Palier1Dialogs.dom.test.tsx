// @vitest-environment jsdom
import { cleanup, fireEvent, render, screen } from '@testing-library/react';
import {
  addConditionalFormat,
  addDataValidation,
  createConditionalFormatRule,
  createDataValidation,
  createEmptyWorkbook,
  setCellHyperlink,
  setCellValue,
  setFormula,
  type WorkbookModel,
} from '@cellforge/model';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { copyFor } from '../src/i18n.js';
import {
  ConditionalFormatDialog,
  DataToolsDialog,
  DataValidationDialog,
  HyperlinkDialog,
  NameManagerDialog,
  PasteSpecialDialog,
  SortFilterDialog,
} from '../src/Palier1Dialogs.js';
import { replaceAllInWorkbook, replaceMatchInWorkbook, findAll } from '../src/search.js';
import { SheetRulesLayer } from '../src/SheetRulesLayer.js';

afterEach(() => {
  cleanup();
});

describe('Palier 1 search & replace engine', () => {
  it('replaces matches in values and inside formulas', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 'Paris Nord');
    setCellValue(sheet, 'A2', 'Paris Sud');
    setFormula(sheet, 'B1', 'SUM(A1:A2)');
    sheet.cells.get('B1')!.v = 0;

    const matches = findAll(wb, 'Paris');
    expect(matches).toHaveLength(2);
    expect(replaceMatchInWorkbook(wb, matches[0]!, 'Paris', 'Lyon')).toBe(true);
    expect(sheet.cells.get('A1')?.v).toBe('Lyon Nord');

    const res = replaceAllInWorkbook(wb, 'SUM', 'AVERAGE', { searchInFormulas: true });
    expect(res.count).toBe(1);
    expect(sheet.cells.get('B1')?.f).toBe('AVERAGE(A1:A2)');
  });
});

describe('Palier 1 dialogs and grid rules overlay', () => {
  const copy = copyFor('en');

  it('commits a conditional formatting rule from ConditionalFormatDialog', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Sheet1' });
    let committed: WorkbookModel | undefined;
    render(
      <ConditionalFormatDialog
        copy={copy}
        workbook={wb}
        sheetIndex={0}
        initialRange="B2:B10"
        onClose={vi.fn()}
        onCommit={(next) => {
          committed = next;
        }}
      />,
    );
    fireEvent.click(screen.getByText(copy.cfAddRule));
    expect(committed?.sheets[0]?.conditionalFormats).toHaveLength(1);
    expect(committed?.sheets[0]?.conditionalFormats?.[0]?.sqref).toBe('B2:B10');
  });

  it('commits a data validation rule from DataValidationDialog', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Sheet1' });
    let committed: WorkbookModel | undefined;
    render(
      <DataValidationDialog
        copy={copy}
        workbook={wb}
        sheetIndex={0}
        initialRange="C2:C20"
        onClose={vi.fn()}
        onCommit={(next) => {
          committed = next;
        }}
      />,
    );
    fireEvent.click(screen.getByText(copy.dvAddRule));
    expect(committed?.sheets[0]?.dataValidations).toHaveLength(1);
    expect(committed?.sheets[0]?.dataValidations?.[0]?.type).toBe('list');
  });

  it('commits sort, defined names, hyperlinks, paste special, and text-to-columns', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Sheet1' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 'Name');
    setCellValue(sheet, 'A2', 'Zoe');
    setCellValue(sheet, 'A3', 'Ana');

    let sorted: WorkbookModel | undefined;
    render(
      <SortFilterDialog
        copy={copy}
        workbook={wb}
        sheetIndex={0}
        initialRange="A1:A3"
        onClose={vi.fn()}
        onCommit={(next) => {
          sorted = next;
        }}
      />,
    );
    fireEvent.click(screen.getByText(copy.sortApply));
    expect(sorted?.sheets[0]?.cells.get('A2')?.v).toBe('Ana');
    cleanup();

    let named: WorkbookModel | undefined;
    render(
      <NameManagerDialog
        copy={copy}
        workbook={wb}
        sheetIndex={0}
        initialRange="A1:A3"
        onClose={vi.fn()}
        onCommit={(next) => {
          named = next;
        }}
      />,
    );
    fireEvent.change(screen.getByLabelText(copy.nameManagerName), { target: { value: 'People' } });
    fireEvent.click(screen.getByText(copy.nameManagerSave));
    expect(named?.definedNames.some((n) => n.name === 'People')).toBe(true);
    cleanup();

    let linked: WorkbookModel | undefined;
    render(
      <HyperlinkDialog
        copy={copy}
        workbook={wb}
        sheetIndex={0}
        initialCell="B1"
        onClose={vi.fn()}
        onCommit={(next) => {
          linked = next;
        }}
        onOpenHyperlink={vi.fn()}
      />,
    );
    fireEvent.change(screen.getByLabelText(copy.hyperlinkTarget), { target: { value: 'https://example.org' } });
    fireEvent.click(screen.getByText(copy.hyperlinkSave));
    expect(linked?.sheets[0]?.cells.get('B1')?.l?.target).toBe('https://example.org');
    cleanup();

    let pasted: WorkbookModel | undefined;
    render(
      <PasteSpecialDialog
        copy={copy}
        workbook={wb}
        sheetIndex={0}
        initialSource="A1:A3"
        initialTarget="D1"
        onClose={vi.fn()}
        onCommit={(next) => {
          pasted = next;
        }}
      />,
    );
    fireEvent.click(screen.getByText(copy.pasteSpecialApply));
    expect(pasted?.sheets[0]?.cells.get('D2')?.v).toBe('Zoe');
    cleanup();

    setCellValue(sheet, 'C1', 'one,two');
    let split: WorkbookModel | undefined;
    render(
      <DataToolsDialog
        copy={copy}
        workbook={wb}
        sheetIndex={0}
        initialRange="C1:C1"
        initialTab="textToCols"
        onClose={vi.fn()}
        onCommit={(next) => {
          split = next;
        }}
      />,
    );
    fireEvent.click(screen.getByText(copy.textToColsRun));
    expect(split?.sheets[0]?.cells.get('C1')?.v).toBe('one');
    expect(split?.sheets[0]?.cells.get('D1')?.v).toBe('two');
  });

  it('renders live validation dropdown and hyperlink chip in SheetRulesLayer', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Sheet1' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 90);
    setCellHyperlink(sheet, 'A1', { target: 'https://example.com' });
    addConditionalFormat(
      sheet,
      createConditionalFormatRule(sheet, {
        sqref: 'A1:A1',
        kind: 'dataBar',
        dataBarColor: '638EC6',
      }),
    );
    addDataValidation(
      sheet,
      createDataValidation({
        sqref: 'A1:A1',
        type: 'list',
        formula1: '"Alpha,Beta"',
        showDropDown: true,
      }),
    );

    const onSelect = vi.fn();
    const onOpenLink = vi.fn();
    render(
      <SheetRulesLayer
        copy={copy}
        workbook={wb}
        sheet={sheet}
        activeCell="A1"
        onCommitWorkbook={vi.fn()}
        onSelectValidationValue={onSelect}
        onOpenHyperlink={onOpenLink}
      />,
    );

    fireEvent.click(screen.getByLabelText(copy.dvDropdownAria));
    fireEvent.click(screen.getByRole('option', { name: 'Beta' }));
    expect(onSelect).toHaveBeenCalledWith('A1', 'Beta');

    fireEvent.click(screen.getByText('↗ https://example.com'));
    expect(onOpenLink).toHaveBeenCalledWith('https://example.com');
  });
});
