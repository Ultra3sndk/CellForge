/**
 * Maths behind the radar, bubble, surface and 3D chart paints.
 */

import { describe, expect, it } from 'vitest';

import {
  bubbleRadius,
  ellipseSlicePath,
  isoPoint,
  obliqueOffset,
  radarPoint,
  radarPolygon,
  shade,
  surfaceBand,
  surfaceMesh,
} from '../src/chart-geometry.js';

describe('radar', () => {
  it('puts spoke 0 straight up and runs clockwise', () => {
    const top = radarPoint(100, 100, 50, 0, 4, 1);
    expect(top.x).toBeCloseTo(100);
    expect(top.y).toBeCloseTo(50);
    const right = radarPoint(100, 100, 50, 1, 4, 1);
    expect(right.x).toBeCloseTo(150);
    expect(right.y).toBeCloseTo(100);
  });

  it('scales values to the ring and clamps them', () => {
    const polygon = radarPolygon([5, 10, -3, 20], 4, 10, 0, 0, 100);
    expect(polygon).toHaveLength(4);
    expect(polygon[0]!.y).toBeCloseTo(-50);
    expect(polygon[1]!.x).toBeCloseTo(100);
    expect(polygon[2]!.x).toBeCloseTo(0);
    expect(polygon[2]!.y).toBeCloseTo(0);
    // Above the maximum stays on the outer ring.
    expect(Math.hypot(polygon[3]!.x, polygon[3]!.y)).toBeCloseTo(100);
  });

  it('fills missing values with the centre', () => {
    const polygon = radarPolygon([10], 3, 10, 0, 0, 10);
    expect(polygon).toHaveLength(3);
    expect(Math.hypot(polygon[2]!.x, polygon[2]!.y)).toBeCloseTo(0);
  });
});

describe('bubbleRadius', () => {
  it('makes the area proportional to the size', () => {
    const big = bubbleRadius(100, 100, 40);
    const quarter = bubbleRadius(25, 100, 40);
    expect(big).toBe(40);
    expect(quarter).toBeCloseTo(20);
  });

  it('draws nothing for a non-positive size and keeps tiny bubbles visible', () => {
    expect(bubbleRadius(0, 100, 40)).toBe(0);
    expect(bubbleRadius(-4, 100, 40)).toBe(0);
    expect(bubbleRadius(1, 1_000_000, 40)).toBe(3);
  });
});

describe('3D helpers', () => {
  it('shifts the back plane up and to the right, more with more depth', () => {
    const base = obliqueOffset({ rotX: 15, rotY: 20 }, 300, 200);
    expect(base.dx).toBeGreaterThan(0);
    expect(base.dy).toBeLessThan(0);
    const deep = obliqueOffset({ rotX: 15, rotY: 20, depthPercent: 300 }, 300, 200);
    expect(deep.dx).toBeGreaterThan(base.dx);
    expect(deep.dy).toBeLessThan(base.dy);
    expect(obliqueOffset(undefined, 300, 200).dx).toBeGreaterThan(0);
  });

  it('projects the isometric corners inside the box', () => {
    const box = { x: 10, y: 20, w: 300, h: 200 };
    for (const [u, v, z] of [
      [0, 0, 0],
      [1, 0, 1],
      [0, 1, 1],
      [1, 1, 0],
      [0.5, 0.5, 0.5],
    ] as const) {
      const point = isoPoint(u, v, z, box);
      expect(point.x).toBeGreaterThanOrEqual(box.x - 0.01);
      expect(point.x).toBeLessThanOrEqual(box.x + box.w + 0.01);
      expect(point.y).toBeGreaterThanOrEqual(box.y - 0.01);
      expect(point.y).toBeLessThanOrEqual(box.y + box.h + 0.01);
    }
    // Height lifts a point up the screen.
    expect(isoPoint(0.5, 0.5, 1, box).y).toBeLessThan(isoPoint(0.5, 0.5, 0, box).y);
  });

  it('meshes a grid into back-to-front quads', () => {
    const quads = surfaceMesh(
      [
        [1, 2, 3],
        [4, 5, 6],
        [7, 8, 9],
      ],
      { x: 0, y: 0, w: 300, h: 200 },
    );
    expect(quads).toHaveLength(4);
    expect(quads.map((quad) => quad.depth)).toEqual([...quads.map((quad) => quad.depth)].sort((a, b) => a - b));
    expect(Math.max(...quads.map((quad) => quad.level))).toBeGreaterThan(Math.min(...quads.map((quad) => quad.level)));
    expect(surfaceMesh([[1, 2, 3]], { x: 0, y: 0, w: 10, h: 10 })).toEqual([]);
  });

  it('bands levels and shades colours', () => {
    expect(surfaceBand(0)).not.toBe(surfaceBand(1));
    expect(surfaceBand(-5)).toBe(surfaceBand(0));
    expect(surfaceBand(7)).toBe(surfaceBand(1));
    expect(shade('#808080', 0.5)).toBe('#404040');
    expect(shade('#808080', 10)).toBe('#ffffff');
    expect(shade('red', 0.5)).toBe('red');
  });

  it('builds a flattened slice path and skips a degenerate one', () => {
    expect(ellipseSlicePath(0, 0, 10, 0.5, 0, Math.PI / 2)).toContain('A 10 5');
    expect(ellipseSlicePath(0, 0, 10, 0.5, 1, 1)).toBe('');
    const full = ellipseSlicePath(0, 0, 10, 0.5, -Math.PI / 2, (3 * Math.PI) / 2);
    expect((full.match(/A 10 5/g) ?? []).length).toBe(2);
  });
});
