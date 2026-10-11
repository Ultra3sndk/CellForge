/**
 * Application menu: installation.
 *
 * The menu itself is described in `menu-template.ts`; this module is the part that
 * needs Electron, and it does nothing but hand the description over.
 *
 * The recent-files submenu is rebuilt whenever the list changes, because a menu
 * is a snapshot: entries added after `Menu.setApplicationMenu` would never
 * appear.
 */

import { Menu } from 'electron';

import type { CommandMessage, MenuCommand, RecentFile } from '../shared/ipc.cjs';
import { applicationMenu, type MenuLocale, type SendCommand } from './menu-template.js';

/**
 * Installs the application menu.
 *
 * @param send Delivers a command to the window's user interface.
 * @param recentFiles Recently opened workbooks, most recent first.
 * @param locale Locale the labels are rendered in.
 */
export function installApplicationMenu(
  send: SendCommand,
  recentFiles: readonly RecentFile[] = [],
  locale: MenuLocale = 'fr',
): void {
  Menu.setApplicationMenu(Menu.buildFromTemplate(applicationMenu(send, recentFiles, locale)));
}

/** Exposed so the menu can be rebuilt with a command the caller already sends. */
export type { CommandMessage, MenuCommand, RecentFile, SendCommand };
