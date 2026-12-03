/**
 * Pure geometry behind the radar, bubble, surface and 3D chart paints.
 *
 * Kept free of React so the maths can be tested without rendering: the SVG
 * layer only turns these numbers into elements.
 */

import type { ChartView3DModel } from '@cellforge/model';

/** A point in SVG pixels. */
export interface Point {
  x: number;
  y: number;
}

/**
 * Position of one spoke end of a radar chart.
 *
 * Spoke 0 points straight up and the spokes run clockwise, as in Excel.
 *
 * @param cx Centre X.
 * @param cy Centre Y.
 * @param radius Radius of the full-scale ring.
 * @param index Category index.
 * @param count Number of categories.
 * @param ratio Value as a fraction of the full scale, 0…1.
 * @returns The point.
 */
export function radarPoint(
  cx: number,
  cy: number,
  radius: number,
  index: number,
  count: number,
  ratio: number,
): Point {
  const angle = -Math.PI / 2 + (index / Math.max(1, count)) * Math.PI * 2;
  return { x: cx + Math.cos(angle) * radius * ratio, y: cy + Math.sin(angle) * radius * ratio };
}

/**
 * Radar vertices for one series.
 *
 * @param values Series values.
 * @param count Number of spokes.
 * @param max Value that sits on the outer ring.
 * @param cx Centre X.
 * @param cy Centre Y.
 * @param radius Outer ring radius.
 * @returns One point per spoke; missing values count as 0, negatives clamp to the centre.
 */
export function radarPolygon(
  values: readonly number[],
  count: number,
  max: number,
  cx: number,
  cy: number,
  radius: number,
): Point[] {
  const scale = max > 0 ? max : 1;
  return Array.from({ length: count }, (_, index) =>
    radarPoint(cx, cy, radius, index, count, Math.min(1, Math.max(0, (values[index] ?? 0) / scale))),
  );
}

/**
 * Radius of a bubble.
 *
 * The *area* is proportional to the size, which is what Excel's default
 * "size represents area" does.
 *
 * @param size Bubble size.
 * @param maxSize Largest size in the chart.
 * @param maxRadius Radius of the largest bubble.
 * @returns A radius of at least 3 px for any positive size, 0 otherwise.
 */
export function bubbleRadius(size: number, maxSize: number, maxRadius: number): number {
  if (!(size > 0) || !(maxSize > 0)) return 0;
  return Math.max(3, Math.sqrt(size / maxSize) * maxRadius);
}

/**
 * Pixel offset that a unit of depth adds to a point in an oblique 3D view.
 *
 * Right-angle axes (what Excel's 3D column does by default) are an oblique
 * projection, so a back plane is simply the front plane shifted by this vector.
 *
 * @param view Camera of the chart.
 * @param width Width of the plot area.
 * @param height Height of the plot area.
 * @returns The shift of the back plane; `dx` ≥ 0 (to the right), `dy` ≤ 0 (up).
 */
export function obliqueOffset(
  view: ChartView3DModel | undefined,
  width: number,
  height: number,
): { dx: number; dy: number } {
  const depth = 0.12 * Math.min(width, height) * ((view?.depthPercent ?? 100) / 100);
  const elevation = (clamp(view?.rotX ?? 15, 5, 60) * Math.PI) / 180;
  const turn = (clamp(Math.abs(((view?.rotY ?? 20) % 180) - 90), 0, 90) * Math.PI) / 180;
  // rotY = 90 looks along the X axis (no sideways shift); 0 is the widest shift.
  const dx = depth * Math.sin(turn) * 0.9 + 2;
  const dy = -depth * Math.sin(elevation) - 2;
  return { dx, dy };
}

/**
 * Isometric projection of a surface grid point.
 *
 * @param u Category position, 0…1 (left to right on the front-left edge).
 * @param v Series position, 0…1 (front to back).
 * @param z Height, 0…1.
 * @param box Drawing box (`x`, `y`, `w`, `h`) the surface must fit inside.
 * @returns The projected point.
 */
export function isoPoint(
  u: number,
  v: number,
  z: number,
  box: { x: number; y: number; w: number; h: number },
): Point {
  const cos = Math.cos(Math.PI / 6);
  const sin = Math.sin(Math.PI / 6);
  // The footprint is a rhombus `1.73 × half` wide and `half` tall; the heights
  // use the rest of the box.
  const lift = box.h * 0.45;
  const half = Math.max(1, Math.min(box.w / (2 * cos), box.h - lift));
  const cx = box.x + box.w / 2;
  const top = box.y + lift;
  return {
    x: cx + (u - v) * cos * half,
    y: top + (u + v) * sin * half - z * lift,
  };
}

/** One quadrilateral of a surface mesh, with its painter's-order key. */
export interface SurfaceQuad {
  points: [Point, Point, Point, Point];
  /** Mean height, 0…1, used to pick the colour band. */
  level: number;
  /** Larger means closer to the viewer: paint in ascending order. */
  depth: number;
}

/**
 * Triangulation-free mesh of a surface chart.
 *
 * @param grid Values by series (rows) then category (columns).
 * @param box Drawing box.
 * @returns Quads sorted back to front; empty when the grid is smaller than 2 × 2.
 */
export function surfaceMesh(
  grid: readonly (readonly number[])[],
  box: { x: number; y: number; w: number; h: number },
): SurfaceQuad[] {
  const rows = grid.length;
  const cols = Math.max(0, ...grid.map((row) => row.length));
  if (rows < 2 || cols < 2) return [];
  const flat = grid.flatMap((row) => row);
  const min = Math.min(...flat);
  const max = Math.max(...flat);
  const span = max - min || 1;
  const height = (row: number, col: number): number => ((grid[row]?.[col] ?? min) - min) / span;
  const quads: SurfaceQuad[] = [];
  for (let row = 0; row < rows - 1; row += 1) {
    for (let col = 0; col < cols - 1; col += 1) {
      const corners: [number, number][] = [
        [col, row],
        [col + 1, row],
        [col + 1, row + 1],
        [col, row + 1],
      ];
      const points = corners.map(([c, r]) =>
        isoPoint(c / (cols - 1), r / (rows - 1), height(r, c), box),
      ) as [Point, Point, Point, Point];
      quads.push({
        points,
        level: corners.reduce((sum, [c, r]) => sum + height(r, c), 0) / 4,
        depth: col + row,
      });
    }
  }
  return quads.sort((a, b) => a.depth - b.depth);
}

const BANDS = ['#4c78a8', '#72b7b2', '#54a24b', '#eeca3b', '#f58518', '#e45756'];

/**
 * Colour band of a surface level, like Excel's banded legend.
 *
 * @param level Height as a 0…1 fraction.
 * @returns A hex colour.
 */
export function surfaceBand(level: number): string {
  const index = Math.min(BANDS.length - 1, Math.max(0, Math.floor(level * BANDS.length)));
  return BANDS[index]!;
}

/**
 * Darkens or lightens a `#rrggbb` colour for the faces of a 3D box.
 *
 * @param hex Source colour.
 * @param factor Below 1 darkens, above 1 lightens.
 * @returns The adjusted `#rrggbb`.
 */
export function shade(hex: string, factor: number): string {
  const match = /^#([0-9a-f]{6})$/i.exec(hex);
  if (match === null) return hex;
  const value = parseInt(match[1]!, 16);
  const channel = (shift: number): string =>
    Math.min(255, Math.max(0, Math.round(((value >> shift) & 255) * factor)))
      .toString(16)
      .padStart(2, '0');
  return `#${channel(16)}${channel(8)}${channel(0)}`;
}

/**
 * SVG path of an elliptical pie slice, flattened vertically for a 3D pie.
 *
 * @param cx Centre X.
 * @param cy Centre Y.
 * @param radius Horizontal radius.
 * @param tilt Vertical squash, 0…1 (1 is a flat circle).
 * @param start Start angle in radians.
 * @param end End angle in radians.
 * @returns A path, or an empty string for a degenerate slice.
 */
export function ellipseSlicePath(
  cx: number,
  cy: number,
  radius: number,
  tilt: number,
  start: number,
  end: number,
): string {
  const sweep = end - start;
  if (sweep < 0.001) return '';
  const ry = radius * tilt;
  if (sweep >= Math.PI * 2 - 0.001) {
    const x1 = cx + Math.cos(start) * radius;
    const y1 = cy + Math.sin(start) * ry;
    const xMid = cx - Math.cos(start) * radius;
    const yMid = cy - Math.sin(start) * ry;
    return (
      `M ${x1} ${y1} A ${radius} ${ry} 0 1 1 ${xMid} ${yMid} ` +
      `A ${radius} ${ry} 0 1 1 ${x1} ${y1} Z`
    );
  }
  const large = sweep > Math.PI ? 1 : 0;
  const x1 = cx + Math.cos(start) * radius;
  const y1 = cy + Math.sin(start) * ry;
  const x2 = cx + Math.cos(end) * radius;
  const y2 = cy + Math.sin(end) * ry;
  return `M ${cx} ${cy} L ${x1} ${y1} A ${radius} ${ry} 0 ${large} 1 ${x2} ${y2} Z`;
}

function clamp(value: number, low: number, high: number): number {
  return Math.min(high, Math.max(low, value));
}
