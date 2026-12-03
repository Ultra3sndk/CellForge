/**
 * Refreshing the cached values of external links from the files they point at.
 *
 * The package never touches a file system: the caller says how to fetch a
 * target (`resolve`), and this module reads what comes back with
 * {@link readWorkbook} and hands it to the model. A target that cannot be fetched
 * leaves its cache exactly as it was — Excel shows the cached value when the
 * source is unavailable, and so does this.
 */

import {
  getExternalLink,
  refreshExternalLink,
  type ExternalRefreshResult,
  type WorkbookModel,
} from '@cellforge/model';

import { readWorkbook } from './read.js';

/** A target resolved to something a host can open. */
export type ExternalTarget =
  | { kind: 'path'; path: string }
  | { kind: 'url'; url: string };

/**
 * Percent-decodes a target path, falling back to the raw text when it holds an
 * unescaped literal `%`.
 *
 * @param value Target path or URI path segment.
 * @returns Decoded path.
 */
function decodeTargetPath(value: string): string {
  try {
    return decodeURIComponent(value);
  } catch {
    return value;
  }
}

/**
 * Turns the target a link states into a path or a URL.
 *
 * Excel writes `file:///C:\dir\book.xlsx`, `file://localhost/...`, UNC shares
 * (`file://server/share/...`), a plain absolute path, or a path relative to the
 * workbook (`../data/book.xlsx`); SharePoint links are `https`.
 *
 * @param target Target as stored in the link.
 * @param baseDirectory Folder of the workbook that holds the link, for relative targets.
 * @returns The resolved target.
 */
export function resolveExternalTarget(target: string, baseDirectory?: string): ExternalTarget {
  const text = target.trim();
  if (/^https?:\/\//i.test(text)) return { kind: 'url', url: text };
  if (/^file:/i.test(text)) {
    const rest = text.slice(5);
    if (rest.startsWith('///')) {
      // Decode before checking the Windows drive letter so `file:///C%3A/...` works.
      let path = decodeTargetPath(rest.slice(2));
      if (/^\/[A-Za-z]:[\\/]/.test(path)) path = path.slice(1);
      return { kind: 'path', path };
    }
    if (rest.startsWith('//')) {
      const afterSlashes = rest.slice(2);
      const slash = afterSlashes.search(/[\\/]/);
      const host = slash < 0 ? afterSlashes : afterSlashes.slice(0, slash);
      const tail = slash < 0 ? '' : afterSlashes.slice(slash);
      if (host.toLowerCase() === 'localhost') {
        let path = decodeTargetPath(tail);
        if (/^\/[A-Za-z]:[\\/]/.test(path)) path = path.slice(1);
        return { kind: 'path', path };
      }
      if (/^[A-Za-z]:$/.test(decodeTargetPath(host))) {
        return { kind: 'path', path: decodeTargetPath(afterSlashes) };
      }
      // UNC share: `file://server/share/dir/book.xlsx` -> `\\server\share\dir\book.xlsx`.
      const uncPath = decodeTargetPath(afterSlashes).replace(/\//g, '\\');
      return { kind: 'path', path: `\\\\${uncPath}` };
    }
    let path = decodeTargetPath(rest);
    if (/^\/[A-Za-z]:[\\/]/.test(path)) path = path.slice(1);
    return { kind: 'path', path };
  }

  const decoded = decodeTargetPath(text);
  const absolute = /^([A-Za-z]:[\\/]|\\\\|\/)/.test(decoded);
  if (absolute || baseDirectory === undefined || baseDirectory === '') return { kind: 'path', path: decoded };

  const separator = baseDirectory.includes('\\') && !baseDirectory.includes('/') ? '\\' : '/';
  const isUncBase = /^\\\\/.test(baseDirectory);
  const isDriveBase = /^[A-Za-z]:[\\/]/.test(baseDirectory);
  const isPosixAbsolute = baseDirectory.startsWith('/');
  const isAbsoluteBase = isUncBase || isDriveBase || isPosixAbsolute;
  const parts = baseDirectory.split(/[\\/]/);
  if (parts[parts.length - 1] === '') parts.pop();
  const rootAnchorLength = isUncBase ? Math.min(4, parts.length) : isAbsoluteBase ? 1 : 0;

  for (const piece of decoded.split(/[\\/]/)) {
    if (piece === '' || piece === '.') continue;
    if (piece === '..') {
      if (parts.length > rootAnchorLength && parts[parts.length - 1] !== '..') {
        parts.pop();
      } else if (!isAbsoluteBase) {
        parts.push('..');
      }
      continue;
    }
    parts.push(piece);
  }
  if (isPosixAbsolute && parts.length === 1 && parts[0] === '') return { kind: 'path', path: '/' };
  if (isDriveBase && parts.length === 1) return { kind: 'path', path: `${parts[0]}${separator}` };
  return { kind: 'path', path: parts.join(separator) };
}

/** How a host fetches the bytes of a linked workbook; `undefined` means unavailable. */
export type ExternalLinkResolver = (
  target: ExternalTarget,
  statedTarget: string,
) => Promise<Uint8Array | undefined> | Uint8Array | undefined;

/** Options of {@link refreshExternalLinks}. */
export interface RefreshExternalLinksOptions {
  /** Fetches a target. Errors thrown are treated as "unavailable". */
  resolve: ExternalLinkResolver;
  /** Folder of the workbook being refreshed, used for relative targets. */
  baseDirectory?: string;
  /** Restrict the refresh to these links (id, number or target); all by default. */
  only?: readonly (string | number)[];
  /** Reads a linked workbook; defaults to {@link readWorkbook}. Overridable for tests. */
  read?: (bytes: Uint8Array) => Promise<{ model: WorkbookModel }>;
}

/** What happened to one link. */
export interface ExternalLinkOutcome {
  id: string;
  /** 1-based `[n]` number. */
  number: number;
  target: string;
  /** `refreshed`, `unavailable` (nothing fetched) or `unreadable` (fetched, not a workbook). */
  status: 'refreshed' | 'unavailable' | 'unreadable';
  result?: ExternalRefreshResult;
}

/**
 * Refreshes the links of a workbook from the files they point at.
 *
 * @param model Workbook owning the links; edited in place.
 * @param options How to fetch the targets.
 * @returns One outcome per link examined.
 */
export async function refreshExternalLinks(
  model: WorkbookModel,
  options: RefreshExternalLinksOptions,
): Promise<ExternalLinkOutcome[]> {
  const links = model.externalLinks ?? [];
  const wanted = options.only === undefined ? links : options.only.map((key) => getExternalLink(model, key));
  const read = options.read ?? ((bytes: Uint8Array) => readWorkbook(bytes));
  const outcomes: ExternalLinkOutcome[] = [];

  const seen = new Set<string>();
  for (const link of wanted) {
    if (link === undefined || !links.includes(link) || seen.has(link.id)) continue;
    seen.add(link.id);
    const number = links.indexOf(link) + 1;
    const base = { id: link.id, number, target: link.target };
    let bytes: Uint8Array | undefined;
    try {
      bytes = await options.resolve(resolveExternalTarget(link.target, options.baseDirectory), link.target);
    } catch {
      bytes = undefined;
    }
    if (bytes === undefined) {
      outcomes.push({ ...base, status: 'unavailable' });
      continue;
    }
    let source: WorkbookModel;
    try {
      source = (await read(bytes)).model;
    } catch {
      outcomes.push({ ...base, status: 'unreadable' });
      continue;
    }
    outcomes.push({ ...base, status: 'refreshed', result: refreshExternalLink(model, link.id, source) });
  }
  return outcomes;
}
