/**
 * What the native dialogs say, in both locales.
 *
 * The strings are the easy half. The other half is the confirmation's answer:
 * Electron reports the *index* of the button that was pressed, so the labels and
 * the reading of the answer have to come from the same list — and a translation
 * that moves a button must not be able to move what the user's answer means.
 *
 * Nothing here needs Electron, which is what makes the order testable.
 */

import { describe, expect, it } from 'vitest';

import {
  dialogCopyFor,
  discardButtons,
  discardChoiceFrom,
  DISCARD_CHOICES,
  type DialogCopy,
} from '../src/main/dialog-copy.js';
import type { MenuLocale } from '../src/main/menu-template.js';

/** Both locales the application ships. */
const LOCALES: readonly MenuLocale[] = ['fr', 'en'];

describe('the dialog strings', () => {
  it('are all stated, in both locales', () => {
    for (const locale of LOCALES) {
      const copy = dialogCopyFor(locale);
      for (const [key, value] of Object.entries(copy)) {
        if (typeof value === 'function') continue;
        expect(value, `${locale}.${key}`).toBeTruthy();
      }
      expect(copy.discardMessage('Budget.xlsx'), locale).toContain('Budget.xlsx');
    }
    expect(dialogCopyFor('fr').untitled).toBe('Sans titre');
    expect(dialogCopyFor('en').untitled).toBe('Untitled');
  });

  it('say different things in the two languages', () => {
    // A dictionary that was never translated would pass everything above.
    const french = dialogCopyFor('fr');
    const english = dialogCopyFor('en');
    for (const key of Object.keys(french) as (keyof DialogCopy)[]) {
      const left = french[key];
      const right = english[key];
      if (typeof left === 'function' || typeof right === 'function') continue;
      expect(right, key).not.toBe(left);
    }
  });
});

describe('the unsaved-changes confirmation', () => {
  it('labels one button per choice, in both locales', () => {
    for (const locale of LOCALES) {
      const buttons = discardButtons(locale);

      expect(buttons, locale).toHaveLength(DISCARD_CHOICES.length);
      // Every button says something, and no two say the same thing: a dialog with
      // two identical buttons is a dialog nobody can answer.
      expect(new Set(buttons).size, locale).toBe(buttons.length);
      for (const label of buttons) expect(label, locale).toBeTruthy();
    }
  });

  it('reads the answer through the same list the buttons came from', () => {
    // The contract: index in, choice out, and an answer that is not a button —
    // Electron says -1 when the dialog was closed — keeps the document rather
    // than discarding it.
    expect(DISCARD_CHOICES.map((_choice, index) => discardChoiceFrom(index))).toEqual([...DISCARD_CHOICES]);
    expect(discardChoiceFrom(-1)).toBe('cancel');
    expect(discardChoiceFrom(DISCARD_CHOICES.length)).toBe('cancel');
  });

  it('means by each index what the button at that index says', () => {
    // What the user reads and what the answer means have to be the same thing.
    // The order is a decision — saving first, cancelling last — and neither a
    // translation nor a reordering of the list may move a meaning: the first
    // button is the one `defaultId` names, and the last is the one `cancelId`
    // names, in both languages.
    for (const locale of LOCALES) {
      const copy = dialogCopyFor(locale);
      const labels = discardButtons(locale);

      expect(labels[0], locale).toBe(copy.save);
      expect(labels[1], locale).toBe(copy.discard);
      expect(labels[2], locale).toBe(copy.cancel);
      expect(discardChoiceFrom(0), locale).toBe('save');
      expect(discardChoiceFrom(1), locale).toBe('discard');
      expect(discardChoiceFrom(2), locale).toBe('cancel');
    }
    expect(DISCARD_CHOICES).toEqual(['save', 'discard', 'cancel']);
  });
});
