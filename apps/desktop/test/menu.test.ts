/**
 * The application menu.
 *
 * `docs/SHORTCUTS.md` says the shortcuts it lists are declared in the menu, which
 * makes the menu the source of truth for them — and a document nothing checks is
 * a document that drifts. These tests walk the menu the application installs and
 * check the three things the document promises: the accelerators it names, the
 * commands they send, and the roles Electron provides the rest of the keymap
 * with.
 *
 * The template needs no Electron, so all of this runs without a window.
 */

import type { MenuItemConstructorOptions } from 'electron';
import { describe, expect, it } from 'vitest';

import type { CommandMessage } from '../src/shared/ipc.cjs';
import { applicationMenu, menuCopyFor, menuLocaleFromTag, type MenuLocale } from '../src/main/menu-template.js';

/** Both locales the application ships, walked by the tests below. */
const LOCALES: readonly MenuLocale[] = ['fr', 'en'];

const isMac = process.platform === 'darwin';

/**
 * Collects the menu items of a template, submenus included.
 *
 * @param template Menu to walk.
 * @returns Every item, in the order the menu shows them.
 */
function itemsOf(template: readonly MenuItemConstructorOptions[]): MenuItemConstructorOptions[] {
  const found: MenuItemConstructorOptions[] = [];
  for (const item of template) {
    found.push(item);
    if (Array.isArray(item.submenu)) found.push(...itemsOf(item.submenu));
  }
  return found;
}

/**
 * Finds a submenu by the label of the item that holds it.
 *
 * @param template Menu to look in.
 * @param label Label of the item holding it.
 * @returns The submenu, empty when there is none.
 */
function submenuOf(template: readonly MenuItemConstructorOptions[], label: string): MenuItemConstructorOptions[] {
  // The list is flattened first: the submenu being looked for sits inside
  // another one, which is the whole reason it is being looked up by label.
  const item = itemsOf(template).find((candidate) => candidate.label === label);
  return item !== undefined && Array.isArray(item.submenu) ? item.submenu : [];
}

/**
 * Records the commands a menu sends when everything in it is invoked.
 *
 * The `click` a menu item carries takes arguments Electron supplies, so it is
 * called with none: none of the handlers in this menu reads them, and a test that
 * had to fake a window would be testing Electron rather than the menu.
 *
 * @param recentFiles Entries the recent-files submenu should offer.
 * @returns The commands sent, in menu order, with their arguments.
 */
function commandsSent(
  recentFiles: readonly { path: string; name: string; openedAt: string }[] = [],
  locale: MenuLocale = 'fr',
): CommandMessage[] {
  const sent: CommandMessage[] = [];
  const send = (message: CommandMessage): void => {
    sent.push(message);
  };
  for (const item of itemsOf(applicationMenu(send, recentFiles, locale))) {
    if (item.click === undefined) continue;
    (item.click as () => void)();
  }
  return sent;
}

describe('the shortcuts the documentation lists', () => {
  it('declares each one with the right accelerator and the right command', () => {
    // The left column is read off the table in `docs/SHORTCUTS.md`, accelerator by
    // accelerator: a shortcut the document promises and the menu does not declare
    // is a promise the application does not keep.
    const expected: [keyof ReturnType<typeof menuCopyFor>, CommandMessage['command'], string][] = [
      ['newWorkbook', 'new', 'CmdOrCtrl+N'],
      ['open', 'open', 'CmdOrCtrl+O'],
      ['save', 'save', 'CmdOrCtrl+S'],
      ['saveAs', 'save-as', 'CmdOrCtrl+Shift+S'],
      ['pageSetupPdf', 'page-setup-pdf', 'CmdOrCtrl+P'],
      ['checkUpdates', 'check-updates', 'CmdOrCtrl+U'],
      ['undo', 'undo', 'CmdOrCtrl+Z'],
      ['redo', 'redo', isMac ? 'Cmd+Shift+Z' : 'Ctrl+Y'],
      ['pasteSpecial', 'paste-special', 'CmdOrCtrl+Shift+V'],
      ['find', 'find', 'CmdOrCtrl+F'],
      ['replace', 'replace', 'CmdOrCtrl+H'],
      ['insertChart', 'insert-chart', 'CmdOrCtrl+Shift+G'],
      ['insertTable', 'insert-table', 'CmdOrCtrl+T'],
      ['insertPivot', 'insert-pivot', 'CmdOrCtrl+Shift+D'],
      ['insertComment', 'insert-comment', 'CmdOrCtrl+Shift+M'],
      ['insertHyperlink', 'insert-hyperlink', 'CmdOrCtrl+K'],
      ['sortFilter', 'sort-filter', 'CmdOrCtrl+Shift+F'],
      ['flashFill', 'flash-fill', 'CmdOrCtrl+E'],
      ['nameManager', 'name-manager', 'CmdOrCtrl+F3'],
      ['goalSeek', 'goal-seek', 'CmdOrCtrl+Shift+K'],
      ['solver', 'solver', 'CmdOrCtrl+Shift+L'],
      ['formulaAudit', 'formula-audit', 'CmdOrCtrl+Shift+A'],
      ['toggleFormulas', 'toggle-formulas', 'CmdOrCtrl+`'],
      ['commandPalette', 'command-palette', 'CmdOrCtrl+Shift+P'],
      ['shortcuts', 'shortcuts', 'CmdOrCtrl+/'],
    ];

    for (const locale of LOCALES) {
      const sent = commandsSent([], locale);
      for (const [key, command, accelerator] of expected) {
        const label = menuCopyFor(locale)[key];
        const item = itemsOf(applicationMenu(() => undefined, [], locale)).find((candidate) => candidate.label === label);
        expect(item, `${locale}: ${label}`).toBeDefined();
        expect(item?.accelerator, `${locale}: ${label}`).toBe(accelerator);
        // The click has to send what the label promises, not merely exist.
        expect(sent.some((message) => message.command === command), `${locale}: ${label} → ${command}`).toBe(true);
      }
    }
  });

  it('offers the clipboard, zoom, and window keys through Electron roles with their exact labels', () => {
    // Those rows of the table are not accelerators this application declares: they
    // are the roles whose own key bindings the documentation lists. Checking the
    // label alongside the role catches copy-paste mistakes such as `minimize`
    // displaying `Zoom out` in English.
    const roleKeys: [MenuItemConstructorOptions['role'], keyof ReturnType<typeof menuCopyFor>][] = [
      ['cut', 'cut'],
      ['copy', 'copy'],
      ['paste', 'paste'],
      ['selectAll', 'selectAll'],
      ['reload', 'reload'],
      ['toggleDevTools', 'developerTools'],
      ['resetZoom', 'actualSize'],
      ['zoomIn', 'zoomIn'],
      ['zoomOut', 'zoomOut'],
      ['togglefullscreen', 'fullScreen'],
      ['minimize', 'minimize'],
      ['zoom', 'zoom'],
      ['front', 'bringAllToFront'],
      [isMac ? 'close' : 'quit', isMac ? 'closeWindow' : 'quit'],
    ];

    for (const locale of LOCALES) {
      const items = itemsOf(applicationMenu(() => undefined, [], locale));
      const copy = menuCopyFor(locale);
      for (const [role, key] of roleKeys) {
        const item = items.find((candidate) => candidate.role === role);
        expect(item, `${locale}: ${String(role)}`).toBeDefined();
        expect(item?.label, `${locale}: ${String(role)}`).toBe(copy[key]);
      }
    }

    // Explicit regression guard for the minimize role in both locales.
    expect(
      itemsOf(applicationMenu(() => undefined, [], 'fr')).find((item) => item.role === 'minimize')?.label,
    ).toBe('Réduire');
    expect(
      itemsOf(applicationMenu(() => undefined, [], 'en')).find((item) => item.role === 'minimize')?.label,
    ).toBe('Minimize');
  });

  it('offers the import and export commands without a shortcut, as documented', () => {
    for (const locale of LOCALES) {
      const items = itemsOf(applicationMenu(() => undefined, [], locale));
      for (const key of ['importCsv', 'exportCsv'] as const) {
        const label = menuCopyFor(locale)[key];
        const item = items.find((candidate) => candidate.label === label);
        expect(item, `${locale}: ${label}`).toBeDefined();
        expect(item?.accelerator, label).toBeUndefined();
      }
    }
  });

  it('declares no accelerator twice', () => {
    // Electron keeps the first match, so a duplicate silently disables one of the
    // two shortcuts the menu appears to offer.
    for (const locale of LOCALES) {
      const accelerators = itemsOf(applicationMenu(() => undefined, [], locale))
        .map((item) => item.accelerator)
        .filter((accelerator): accelerator is string => accelerator !== undefined);

      expect(new Set(accelerators).size, locale).toBe(accelerators.length);
    }
  });
});

describe('the commands the menu sends', () => {
  it('is exactly the set the user interface handles, smoke checks aside', () => {
    // Written out rather than derived: adding a command to the menu is a decision,
    // and this is where it gets looked at.
    for (const locale of LOCALES) {
      const commands = commandsSent([], locale).map((message) => message.command);

      expect([...commands].sort(), locale).toEqual(
        [
          'automation-scripts',
          'check-updates',
          'command-palette',
          'conditional-format',
          'data-validation',
          'edit-rich-text',
          'export-csv',
          'find',
          'flash-fill',
          'formula-audit',
          'freeze-first-col',
          'freeze-panes',
          'freeze-top-row',
          'goal-seek',
          'import-csv',
          'insert-chart',
          'insert-comment',
          'insert-drawing',
          'insert-hyperlink',
          'insert-pivot',
          'insert-slicer',
          'insert-sparkline',
          'insert-table',
          'manage-external-links',
          'manage-queries',
          'name-manager',
          'new',
          'open',
          'page-setup-pdf',
          'paste-special',
          'pivot-panel',
          'protect-sheet',
          'redo',
          'remove-duplicates',
          'replace',
          'save',
          'save-as',
          'save-encrypted',
          'shortcuts',
          'solver',
          'sort-filter',
          'text-to-columns',
          'threaded-comments',
          'toggle-formulas',
          'undo',
          'unfreeze-panes',
        ].sort(),
      );
    }
  });
});

describe('the two locales', () => {
  it('differ in nothing but their words', () => {
    // The strong invariant: same shape, same commands, same accelerators, same
    // roles. A translation that moves a command or drops a role is a shortcut the
    // documentation promises in one language and not in the other.
    const shape = (locale: MenuLocale): string =>
      JSON.stringify(
        itemsOf(applicationMenu(() => undefined, [], locale)).map((item) => [
          item.type ?? 'item',
          item.role ?? null,
          item.accelerator ?? null,
          item.enabled ?? true,
        ]),
      );

    expect(shape('fr')).toBe(shape('en'));
    expect(commandsSent([], 'fr')).toEqual(commandsSent([], 'en'));
  });

  it('says different things in the two languages', () => {
    // A dictionary that was never translated would pass the invariant above.
    for (const key of Object.keys(menuCopyFor('fr')) as (keyof ReturnType<typeof menuCopyFor>)[]) {
      expect(menuCopyFor('en')[key], key).not.toBe(menuCopyFor('fr')[key]);
    }
  });

  it('reads the locale a system tag asks for, and answers French otherwise', () => {
    expect(menuLocaleFromTag('fr-FR')).toBe('fr');
    expect(menuLocaleFromTag('en-US')).toBe('en');
    expect(menuLocaleFromTag('EN')).toBe('en');
    expect(menuLocaleFromTag('de-DE')).toBe('fr');
    expect(menuLocaleFromTag('')).toBe('fr');
  });
});

describe('the recent files submenu', () => {
  it('offers one disabled line when there is nothing to offer', () => {
    // An empty submenu would look like a menu that failed to build.
    const submenu = submenuOf(applicationMenu(() => undefined), menuCopyFor('fr').openRecent);

    expect(submenu).toHaveLength(1);
    expect(submenu[0]?.enabled).toBe(false);
    expect(submenu[0]?.click).toBeUndefined();
  });

  it('offers every remembered workbook, newest first, with its full path', () => {
    const recent = [
      { path: '/tmp/deux/Budget.xlsx', name: 'Budget.xlsx', openedAt: '2023-01-02T00:00:00.000Z' },
      { path: '/tmp/un/Budget.xlsx', name: 'Budget.xlsx', openedAt: '2023-01-01T00:00:00.000Z' },
    ];
    const items = itemsOf(submenuOf(applicationMenu(() => undefined, recent), menuCopyFor('fr').openRecent));

    expect(items.map((item) => item.label)).toEqual(['Budget.xlsx', 'Budget.xlsx']);
    // Two workbooks can share a base name; the tooltip is what tells them apart.
    expect(items.map((item) => item.toolTip)).toEqual(['/tmp/deux/Budget.xlsx', '/tmp/un/Budget.xlsx']);

    expect(commandsSent(recent)).toContainEqual({ command: 'open-recent', path: '/tmp/un/Budget.xlsx' });
  });
});
