/**
 * Inline vector icons shared across CellForge chrome, visually aligned with PageForge.
 *
 * Every icon sets `aria-hidden="true"` and contains no text nodes so button
 * labels stay exact for screen readers and DOM tests.
 */

import type { ReactElement } from 'react';

interface IconProps {
  size?: number;
}

function svgProps(size = 14) {
  return {
    width: size,
    height: size,
    viewBox: '0 0 24 24',
    fill: 'none',
    stroke: 'currentColor',
    strokeWidth: 1.85,
    strokeLinecap: 'round' as const,
    strokeLinejoin: 'round' as const,
    'aria-hidden': true,
    className: 'cf-icon',
  };
}

export function IconFilePlus({ size }: IconProps): ReactElement {
  return (
    <svg {...svgProps(size)}>
      <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z" />
      <path d="M14 2v6h6" />
      <path d="M12 18v-6" />
      <path d="M9 15h6" />
    </svg>
  );
}

export function IconFolderOpen({ size }: IconProps): ReactElement {
  return (
    <svg {...svgProps(size)}>
      <path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v1H3V7z" />
      <path d="M3 10h18l-1.5 9a2 2 0 0 1-2 1.7H6.5a2 2 0 0 1-2-1.7L3 10z" />
    </svg>
  );
}

export function IconSave({ size }: IconProps): ReactElement {
  return (
    <svg {...svgProps(size)}>
      <path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z" />
      <path d="M17 21v-8H7v8" />
      <path d="M7 3v5h8" />
    </svg>
  );
}

export function IconSaveAs({ size }: IconProps): ReactElement {
  return (
    <svg {...svgProps(size)}>
      <path d="M17 3H5a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h7" />
      <path d="M7 3v5h7" />
      <path d="M16 14h6M19 11v6" />
    </svg>
  );
}

export function IconUpload({ size }: IconProps): ReactElement {
  return (
    <svg {...svgProps(size)}>
      <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4" />
      <path d="m17 8-5-5-5 5" />
      <path d="M12 3v12" />
    </svg>
  );
}

export function IconDownload({ size }: IconProps): ReactElement {
  return (
    <svg {...svgProps(size)}>
      <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4" />
      <path d="m7 10 5 5 5-5" />
      <path d="M12 15V3" />
    </svg>
  );
}

export function IconPdf({ size }: IconProps): ReactElement {
  return (
    <svg {...svgProps(size)}>
      <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z" />
      <path d="M14 2v6h6" />
      <path d="M8 15h8" />
      <path d="M8 11h3" />
    </svg>
  );
}

export function IconChart({ size }: IconProps): ReactElement {
  return (
    <svg {...svgProps(size)}>
      <path d="M3 3v18h18" />
      <path d="M7 16v-5" />
      <path d="M12 16V8" />
      <path d="M17 16v-8" />
    </svg>
  );
}

export function IconSearch({ size }: IconProps): ReactElement {
  return (
    <svg {...svgProps(size)}>
      <circle cx="11" cy="11" r="7" />
      <path d="m20 20-3.5-3.5" />
    </svg>
  );
}

export function IconCommand({ size }: IconProps): ReactElement {
  return (
    <svg {...svgProps(size)}>
      <path d="M18 3a3 3 0 0 0-3 3v12a3 3 0 0 0 3 3 3 3 0 0 0 3-3 3 3 0 0 0-3-3H6a3 3 0 0 0-3 3 3 3 0 0 0 3 3 3 3 0 0 0 3-3V6a3 3 0 0 0-3-3 3 3 0 0 0-3 3 3 3 0 0 0 3 3h12a3 3 0 0 0 3-3 3 3 0 0 0-3-3z" />
    </svg>
  );
}

export function IconKeyboard({ size }: IconProps): ReactElement {
  return (
    <svg {...svgProps(size)}>
      <rect x="2" y="5" width="20" height="14" rx="2" />
      <path d="M6 9h.01M10 9h.01M14 9h.01M18 9h.01M6 13h.01M10 13h.01M14 13h.01M18 13h.01M8 16h8" />
    </svg>
  );
}

export function IconSun({ size }: IconProps): ReactElement {
  return (
    <svg {...svgProps(size)}>
      <circle cx="12" cy="12" r="4" />
      <path d="M12 2v2M12 20v2M4.93 4.93l1.41 1.41M17.66 17.66l1.41 1.41M2 12h2M20 12h2M6.34 17.66l-1.41 1.41M19.07 4.93l-1.41 1.41" />
    </svg>
  );
}

export function IconMoon({ size }: IconProps): ReactElement {
  return (
    <svg {...svgProps(size)}>
      <path d="M12 3a6 6 0 0 0 9 9 9 9 0 1 1-9-9Z" />
    </svg>
  );
}

export function IconContrast({ size }: IconProps): ReactElement {
  return (
    <svg {...svgProps(size)}>
      <circle cx="12" cy="12" r="9" />
      <path d="M12 3v18" />
      <path d="M12 8l5-3M12 12l7-4M12 16l6-3" />
    </svg>
  );
}

export function IconClose({ size }: IconProps): ReactElement {
  return (
    <svg {...svgProps(size)}>
      <path d="M18 6 6 18M6 6l12 12" />
    </svg>
  );
}
