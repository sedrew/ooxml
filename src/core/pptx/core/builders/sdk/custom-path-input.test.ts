/**
 * R24: custom geometry on new shapes, several paths with their own fill /
 * stroke flags, arcs written as cubic Béziers.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../PptxHandler';
import { createShapeElement } from './ElementFactory';
import type { ShapeOptions } from './types';

async function custGeom(options: ShapeOptions): Promise<string> {
	const { handler, createSlide } = await PptxHandler.create();
	const zip = await JSZip.loadAsync(
		await handler.save([createSlide('Blank').addShape('custGeom', options).build()]),
	);
	const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
	return /<a:custGeom>[\s\S]*<\/a:custGeom>/.exec(xml)?.[0] ?? '';
}

describe('custom geometry input (R24)', () => {
	it('writes one a:path per input with its own flags, arcs as cubics', async () => {
		const xml = await custGeom({
			width: 100,
			height: 50,
			fill: { type: 'solid', color: '#FF0000' },
			paths: [
				{ d: 'M0 0 H100 V50 H0 Z', width: 100, height: 50 },
				{ d: 'M10 25 a15 15 0 0 1 30 0', width: 100, height: 50, fill: 'none', stroke: true },
			],
		});
		const paths = xml.match(/<a:path\b[\s\S]*?<\/a:path>/g) ?? [];
		expect(paths).toHaveLength(2);
		// the 100 × 50 px shape: paths in EMU of its size
		expect(paths[0]).toMatch(/<a:path w="952500" h="476250"/);
		expect(paths[0]).not.toContain('fill=');
		expect(paths[1]).toContain('fill="none"');
		expect(paths[1]).toContain('<a:cubicBezTo>');
		expect(paths[1]).not.toContain('<a:lnTo>');
		expect(xml).not.toContain('prstGeom');
	});

	it('scales each path box over the shape', () => {
		const el = createShapeElement('custGeom', {
			width: 200,
			height: 100,
			paths: [{ d: 'M0 0 L1 1', width: 1, height: 1 }],
		});
		expect(el.shapeType).toBe('custom');
		const [path] = el.customGeometryPaths!;
		expect(path.segments[1]).toEqual({ type: 'lineTo', pt: { x: 1905000, y: 952500 } });
	});

	it('takes segments instead of path data', () => {
		const el = createShapeElement('custGeom', {
			paths: [
				{
					segments: [
						{ type: 'moveTo', pt: { x: 0, y: 0 } },
						{ type: 'lineTo', pt: { x: 10, y: 0 } },
						{ type: 'close' },
					],
					width: 10,
					height: 10,
				},
			],
		});
		expect(el.customGeometryPaths![0].segments).toHaveLength(3);
		expect(el.pathData).toContain('M 0 0');
	});

	it('rejects an empty path', () => {
		expect(() => createShapeElement('custGeom', { paths: [{ width: 1, height: 1 }] })).toThrow(
			RangeError,
		);
	});
});
