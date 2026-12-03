/**
 * What the window says beyond the shell.
 *
 * The compatibility report used to carry its own sentences, in French, inside the
 * file layer — so an English user was warned about what a save would lose in a
 * language they may not read. The report names features now, and the sentences
 * live here, in both locales.
 *
 * `Record<ReportFeature, string>` is the first half of the guarantee: a feature
 * the report can name and the dictionaries cannot say is a compile error. These
 * tests are the second half — that what is written is written twice, and says two
 * different things.
 */

import { inventoryWorkbook, writeWorkbook } from '@cellforge/xlsx-io';
import { createEmptyWorkbook, setCellValue } from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import { appCopyFor, type AppLocale } from '../src/renderer/app-copy.js';

/** Both locales the application ships. */
const LOCALES: readonly AppLocale[] = ['fr', 'en'];

describe('the report’s sentences', () => {
  it('are all stated, in both locales', () => {
    for (const locale of LOCALES) {
      for (const [feature, sentence] of Object.entries(appCopyFor(locale).reportLosses)) {
        expect(sentence.trim(), `${locale}.${feature}`).not.toBe('');
      }
    }
  });

  it('say something different in each language', () => {
    // A dictionary copied from the other one would pass every check above while
    // telling an English reader about their file in French.
    const french = appCopyFor('fr').reportLosses;
    const english = appCopyFor('en').reportLosses;

    expect(Object.keys(english).sort()).toEqual(Object.keys(french).sort());
    for (const [feature, sentence] of Object.entries(french)) {
      expect(english[feature as keyof typeof english], feature).not.toBe(sentence);
    }
  });

  it('covers the features a report really produces', async () => {
    // The type says every feature is covered; this says the type is about the
    // right set, by looking at a report built from a real file.
    const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
    setCellValue(workbook.sheets[0]!, 'A1', 'texte');
    const report = inventoryWorkbook(await writeWorkbook(workbook));

    for (const finding of [...report.preserved, ...report.degraded, ...report.dropped]) {
      for (const locale of LOCALES) {
        expect(appCopyFor(locale).reportLosses[finding.feature], `${locale}.${finding.feature}`).toBeTruthy();
      }
    }
  });
});

describe('the window’s own notices', () => {
  it('are translated too', () => {
    expect(appCopyFor('fr').noFileAccess).not.toBe(appCopyFor('en').noFileAccess);
    expect(appCopyFor('fr').macroWorkbookKept).not.toBe(appCopyFor('en').macroWorkbookKept);
    for (const locale of LOCALES) {
      expect(appCopyFor(locale).noFileAccess.trim()).not.toBe('');
      expect(appCopyFor(locale).macroWorkbookKept.trim()).not.toBe('');
    }
  });

  it('formats CSV import notices in both languages with singular and plural counts', () => {
    const frSingle = appCopyFor('fr').csvImportedNotice('ventes.csv', 1);
    const frMany = appCopyFor('fr').csvImportedNotice('ventes.csv', 12);
    const enSingle = appCopyFor('en').csvImportedNotice('sales.csv', 1);
    const enMany = appCopyFor('en').csvImportedNotice('sales.csv', 12);

    expect(frSingle).toContain('ventes.csv');
    expect(frSingle).toContain('1 cellule');
    expect(frSingle).not.toContain('cellules');
    expect(frMany).toContain('12 cellules');

    expect(enSingle).toContain('sales.csv');
    expect(enSingle).toContain('1 cell');
    expect(enSingle).not.toContain('cells');
    expect(enMany).toContain('12 cells');
    expect(enMany).not.toContain('cellules');
  });

  it('formats Phase 5 notices in both languages', () => {
    expect(appCopyFor('fr').pageSetupSavedNotice).not.toBe(appCopyFor('en').pageSetupSavedNotice);
    expect(appCopyFor('fr').analysisAppliedNotice).not.toBe(appCopyFor('en').analysisAppliedNotice);
    expect(appCopyFor('fr').pdfExportedNotice('rapport.pdf', 3)).toContain('3 pages');
    expect(appCopyFor('en').pdfExportedNotice('report.pdf', 1)).toContain('1 page');
    expect(appCopyFor('fr').queriesRefreshedNotice(2, 0)).toContain('2 requêtes');
    expect(appCopyFor('en').queriesRefreshedNotice(1, 1)).toContain('1 failed');
    expect(appCopyFor('fr').externalLinkRefreshedNotice('src.xlsx', 4)).toContain('4 cellules');
    expect(appCopyFor('en').externalLinkRefreshedNotice('src.xlsx', 1)).toContain('1 cell');
  });
});
