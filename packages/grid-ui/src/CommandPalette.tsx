/**
 * Command Palette (Cmd/Ctrl+Shift+P) and Keyboard Shortcuts modal (Cmd/Ctrl+/).
 *
 * Shared Forge Suite ergonomics with PageForge: instant filtering, arrow-key
 * selection, and localized labels driven strictly by {@link GridCopy}.
 */

import { useEffect, useMemo, useRef, useState, type ReactElement } from 'react';

import type { GridCopy } from './i18n.js';
import { IconClose, IconKeyboard, IconSearch } from './icons.js';

/** One actionable command shown in {@link CommandPalette}. */
export interface PaletteCommand {
  id: string;
  label: string;
  category: string;
  shortcut?: string;
  keywords?: string;
  run: () => void;
}

/** Props of {@link CommandPalette}. */
export interface CommandPaletteProps {
  open: boolean;
  copy: GridCopy;
  commands: readonly PaletteCommand[];
  onClose: () => void;
}

/**
 * Filterable command launcher matching PageForge.
 *
 * @param props Palette state, localized copy, and available commands.
 * @returns The modal when open, or `null`.
 */
export function CommandPalette(props: CommandPaletteProps): ReactElement | null {
  const { open, copy, commands, onClose } = props;
  const [query, setQuery] = useState('');
  const [activeIndex, setActiveIndex] = useState(0);
  const inputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (!open) return;
    setQuery('');
    setActiveIndex(0);
    const frame = window.requestAnimationFrame(() => inputRef.current?.focus());
    return () => window.cancelAnimationFrame(frame);
  }, [open]);

  const filtered = useMemo(() => {
    const needle = query.trim().toLowerCase();
    if (needle === '') return commands;
    return commands.filter((cmd) => {
      const hay = `${cmd.label} ${cmd.category} ${cmd.keywords ?? ''} ${cmd.shortcut ?? ''}`.toLowerCase();
      return needle.split(/\s+/).every((part) => hay.includes(part));
    });
  }, [commands, query]);

  const safeIndex = filtered.length === 0 ? 0 : Math.min(activeIndex, filtered.length - 1);

  if (!open) return null;

  const execute = (cmd: PaletteCommand | undefined) => {
    if (cmd === undefined) return;
    onClose();
    cmd.run();
  };

  return (
    <div
      className="cf-dialog-backdrop"
      role="presentation"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) onClose();
      }}
    >
      <div
        className="cf-dialog cf-palette"
        role="dialog"
        aria-modal="true"
        aria-label={copy.paletteTitle}
        onKeyDown={(event) => {
          if (event.key === 'Escape') {
            event.preventDefault();
            onClose();
          } else if (event.key === 'ArrowDown') {
            event.preventDefault();
            if (filtered.length > 0) setActiveIndex((index) => (index + 1) % filtered.length);
          } else if (event.key === 'ArrowUp') {
            event.preventDefault();
            if (filtered.length > 0) {
              setActiveIndex((index) => (index - 1 + filtered.length) % filtered.length);
            }
          } else if (event.key === 'Enter') {
            event.preventDefault();
            execute(filtered[safeIndex]);
          }
        }}
      >
        <div className="cf-palette-search">
          <IconSearch size={16} />
          <input
            ref={inputRef}
            type="text"
            value={query}
            placeholder={copy.palettePlaceholder}
            aria-label={copy.paletteTitle}
            onChange={(event) => {
              setQuery(event.target.value);
              setActiveIndex(0);
            }}
          />
          <kbd className="cf-kbd">{copy.keyEsc}</kbd>
        </div>
        <div className="cf-palette-list" role="listbox" aria-label={copy.paletteTitle}>
          {filtered.length === 0 ? (
            <p className="cf-palette-empty">{copy.paletteEmpty}</p>
          ) : (
            filtered.map((cmd, idx) => (
              <button
                key={cmd.id}
                type="button"
                role="option"
                aria-selected={idx === safeIndex}
                className={`cf-palette-item${idx === safeIndex ? ' active' : ''}`}
                onMouseEnter={() => setActiveIndex(idx)}
                onClick={() => execute(cmd)}
              >
                <span className="cf-palette-meta">
                  <span className="cf-palette-cat">{cmd.category}</span>
                  <span className="cf-palette-label">{cmd.label}</span>
                </span>
                {cmd.shortcut === undefined ? null : <kbd className="cf-kbd">{cmd.shortcut}</kbd>}
              </button>
            ))
          )}
        </div>
      </div>
    </div>
  );
}

/** One section of keyboard shortcuts displayed in {@link ShortcutsDialog}. */
export interface ShortcutGroup {
  title: string;
  items: ReadonlyArray<{ label: string; keys: string }>;
}

/** Props of {@link ShortcutsDialog}. */
export interface ShortcutsDialogProps {
  open: boolean;
  copy: GridCopy;
  groups: readonly ShortcutGroup[];
  onClose: () => void;
}

/**
 * Keyboard shortcut cheatsheet modal matching PageForge.
 *
 * @param props Modal visibility, localized copy, and shortcut sections.
 * @returns The modal when open, or `null`.
 */
export function ShortcutsDialog(props: ShortcutsDialogProps): ReactElement | null {
  const { open, copy, groups, onClose } = props;

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.preventDefault();
        onClose();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, onClose]);

  if (!open) return null;

  return (
    <div
      className="cf-dialog-backdrop"
      role="presentation"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) onClose();
      }}
    >
      <div
        className="cf-dialog cf-shortcuts-dialog"
        role="dialog"
        aria-modal="true"
        aria-label={copy.shortcutsTitle}
      >
        <div className="cf-dialog-header">
          <div className="cf-dialog-title">
            <IconKeyboard size={16} />
            <h2>{copy.shortcutsTitle}</h2>
          </div>
          <button
            type="button"
            className="cf-icon-btn"
            onClick={onClose}
            aria-label={copy.dialogClose}
          >
            <IconClose size={15} />
          </button>
        </div>
        <div className="cf-shortcuts-grid">
          {groups.map((group) => (
            <section key={group.title} className="cf-shortcut-group">
              <h3>{group.title}</h3>
              <ul>
                {group.items.map((item) => (
                  <li key={`${group.title}-${item.label}`}>
                    <span>{item.label}</span>
                    <kbd className="cf-kbd">{item.keys}</kbd>
                  </li>
                ))}
              </ul>
            </section>
          ))}
        </div>
      </div>
    </div>
  );
}
