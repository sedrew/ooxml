/**
 * A text box built from segments whose styles all match is written from the
 * element `textStyle` (the save path collapses uniform runs), so the style the
 * segments share has to reach `textStyle`, or a single bold segment saves plain.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { createTextElement } from './ElementFactory';
import { PresentationBuilder } from './PresentationBuilder';
import type { TextSegmentInput } from './types';

async function runProperties(segments: TextSegmentInput[]): Promise<string[]> {
	const { handler, createSlide } = await PresentationBuilder.create();
	const slide = createSlide('Blank')
		.addText(segments, { x: 10, y: 10, width: 300, height: 60 })
		.build();
	const zip = await JSZip.loadAsync(await handler.save([slide]));
	const xml = (await zip.file('ppt/slides/slide1.xml')?.async('string')) ?? '';
	return [...xml.matchAll(/<a:r><a:rPr\b[^>]*>/gu)].map((m) => m[0]);
}

describe('text segment styles', () => {
	it('keeps the style of a single segment', async () => {
		const runs = await runProperties([{ text: 'Bold only', style: { bold: true, italic: true } }]);
		expect(runs).toHaveLength(1);
		expect(runs[0]).toContain('b="1"');
		expect(runs[0]).toContain('i="1"');
	});

	it('keeps a style every segment shares', async () => {
		const runs = await runProperties([
			{ text: 'A', style: { bold: true } },
			{ text: 'B', style: { bold: true } },
		]);
		expect(runs.every((run) => run.includes('b="1"'))).toBe(true);
	});

	it('still writes mixed segments run by run', async () => {
		const runs = await runProperties([
			{ text: 'A', style: { bold: true } },
			{ text: 'B', style: { italic: true } },
		]);
		expect(runs).toHaveLength(2);
		expect(runs[0]).toContain('b="1"');
		expect(runs[0]).not.toContain('i="1"');
		expect(runs[1]).toContain('i="1"');
		expect(runs[1]).not.toContain('b="1"');
	});

	it('lifts only the shared properties onto the element style', () => {
		const el = createTextElement(
			[
				{ text: 'A', style: { bold: true, color: '#FF0000' } },
				{ text: 'B', style: { bold: true, color: '#00FF00' } },
			],
			{ fontSize: 20 },
		);
		expect(el.textStyle).toMatchObject({ fontSize: 20, bold: true });
		expect(el.textStyle?.color).toBeUndefined();
	});
});
