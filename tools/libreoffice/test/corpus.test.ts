/**
 * LibreOffice differential over the matrix and `fixtures/private/`.
 *
 * Skips when `soffice` is missing. Private cell values are never asserted by
 * content — only names, counts, and classified gap kinds appear in failures.
 */

import { describe, expect, it } from 'vitest';

import {
  formatCorpusReport,
  listPrivateCorpus,
  runLibreOfficeCorpus,
  type CorpusRunSummary,
} from '../corpus.js';
import { findSoffice } from '../find-soffice.js';

const soffice = findSoffice();

describe('LibreOffice locator (macOS user Applications)', () => {
  it('finds soffice when installed under ~/Applications or CELLFORGE_SOFFICE', () => {
    if (soffice === undefined) {
      expect(soffice).toBeUndefined();
      return;
    }
    expect(soffice.length).toBeGreaterThan(0);
    expect(soffice.includes('soffice') || soffice.toLowerCase().includes('libreoffice')).toBe(true);
  });
});

describe.runIf(soffice !== undefined)('LibreOffice corpus differential', () => {
  it(
    'runs matrix + private corpus and reports only names/counts',
    async () => {
      const summary: CorpusRunSummary = await runLibreOfficeCorpus();
      const report = formatCorpusReport(summary);

      expect(summary.soffice).toBe(soffice);
      expect(summary.workbooks).toBeGreaterThanOrEqual(8);
      expect(summary.errors).toBe(0);

      const privateNames = listPrivateCorpus();
      if (privateNames.length > 0) {
        expect(summary.files.filter((f) => f.source === 'private')).toHaveLength(privateNames.length);
      }

      expect(report).toContain('classeurs:');
      for (const name of privateNames) {
        expect(report).toContain(name);
      }

      // eslint-disable-next-line no-console -- redacted audit trail for finish notes
      console.log(report);

      // CellForge must not change LO-visible values on round-trip, except the
      // documented LibreOffice pivot residues (blank labels + intermittent type
      // churn on refreshed pivot caches). The CRLF→`_x000d_` bug on file 08 must
      // stay gone.
      const file08 = summary.files.find((file) => file.name.startsWith('08-'));
      expect(file08?.loOriginalVsLoRoundtrip ?? []).toEqual([]);

      const loRoundtrip = summary.files.flatMap((file) =>
        file.loOriginalVsLoRoundtrip.map((diff) => ({
          file: file.name,
          class: diff.class,
          where: diff.where,
          label: diff.label,
        })),
      );
      const allowed = (row: { file: string; class: string }): boolean => {
        if (row.file === '13-tableau-croise-mfc-validation.xlsx' && row.class === 'value_change') {
          return true;
        }
        // LibreOffice sometimes materializes empty vs numeric pivot cells differently
        // on the original vs the round-trip even when pivot XML is byte-identical.
        if (row.file === '01-tableau-croise.xlsx' && row.class === 'type_change') {
          return true;
        }
        return false;
      };
      const unexpected = loRoundtrip.filter((row) => !allowed(row));
      expect(unexpected, `loRoundtrip gaps outside documented LO pivot remap:\n${report}`).toEqual([]);
    },
    600_000,
  );
});

describe.runIf(soffice === undefined)('LibreOffice corpus skipped', () => {
  it('documents absence instead of failing', () => {
    expect(soffice).toBeUndefined();
  });
});
