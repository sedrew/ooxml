import { describe, expect, it } from 'vitest';

import { arcToCubics, svgPathToSegments } from './svg-path-segments';

describe('svgPathToSegments', () => {
	it('reads absolute and relative lines, H / V and close', () => {
		expect(svgPathToSegments('M10 10 h5 v5 H0 V0 l1 1 z m2 2 L4 4')).toEqual([
			{ type: 'moveTo', pt: { x: 10, y: 10 } },
			{ type: 'lineTo', pt: { x: 15, y: 10 } },
			{ type: 'lineTo', pt: { x: 15, y: 15 } },
			{ type: 'lineTo', pt: { x: 0, y: 15 } },
			{ type: 'lineTo', pt: { x: 0, y: 0 } },
			{ type: 'lineTo', pt: { x: 1, y: 1 } },
			{ type: 'close' },
			// after Z the current point is the subpath start (10, 10)
			{ type: 'moveTo', pt: { x: 12, y: 12 } },
			{ type: 'lineTo', pt: { x: 4, y: 4 } },
		]);
	});

	it('turns extra moveto pairs into lines and reads compact numbers', () => {
		expect(svgPathToSegments('M0,0 10,0-5.5.5')).toEqual([
			{ type: 'moveTo', pt: { x: 0, y: 0 } },
			{ type: 'lineTo', pt: { x: 10, y: 0 } },
			{ type: 'lineTo', pt: { x: -5.5, y: 0.5 } },
		]);
	});

	it('expands S and T against the previous control point', () => {
		const segs = svgPathToSegments('M0 0 C0 10 10 10 10 0 S20 -10 20 0 Q25 5 30 0 T40 0');
		expect(segs[2]).toEqual({
			type: 'cubicBezTo',
			pts: [
				{ x: 10, y: -10 },
				{ x: 20, y: -10 },
				{ x: 20, y: 0 },
			],
		});
		expect(segs[4]).toEqual({
			type: 'quadBezTo',
			pts: [
				{ x: 35, y: -5 },
				{ x: 40, y: 0 },
			],
		});
	});

	it('writes an arc as cubic Béziers that stay on the ellipse', () => {
		// half circle of radius 10 from (0,0) to (20,0), with compact flags
		const segs = svgPathToSegments('M0 0a10 10 0 0120 0');
		expect(segs.slice(1).every((s) => s.type === 'cubicBezTo')).toBe(true);
		expect(segs).toHaveLength(3);
		const cubic = (index: number) => {
			const segment = segs[index];
			if (segment?.type !== 'cubicBezTo') {
				throw new Error(`segment ${index} is not a cubic`);
			}
			return segment;
		};
		expect(cubic(2).pts[2]).toEqual({ x: 20, y: 0 });
		// sweep=1 from (0,0) to (20,0) about (10,0) passes through (10,-10)
		expect(cubic(1).pts[2].x).toBeCloseTo(10, 9);
		expect(cubic(1).pts[2].y).toBeCloseTo(-10, 9);
	});

	it('draws a zero-radius arc as a straight segment', () => {
		expect(arcToCubics({ x: 0, y: 0 }, 0, 5, 0, false, true, { x: 4, y: 0 })).toEqual([
			[
				{ x: 0, y: 0 },
				{ x: 4, y: 0 },
				{ x: 4, y: 0 },
			],
		]);
	});

	it('rejects a path that does not start with a command', () => {
		expect(() => svgPathToSegments('10 10')).toThrow(SyntaxError);
	});
});
