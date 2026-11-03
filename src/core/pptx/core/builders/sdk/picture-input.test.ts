/**
 * R27: a new picture's opacity and brightness / contrast reach the file as
 * `a:alphaModFix` and `a:lum`.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../PptxHandler';
import type { ImageOptions } from './types';

const PNG =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

async function blip(options: ImageOptions): Promise<string> {
	const { handler, createSlide } = await PptxHandler.create();
	const zip = await JSZip.loadAsync(
		await handler.save([createSlide('Blank').addImage(PNG, options).build()]),
	);
	const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
	return /<a:blip\b[\s\S]*?(?:\/>|<\/a:blip>)/.exec(xml)?.[0] ?? '';
}

describe('picture input (R27)', () => {
	it('writes opacity as a:alphaModFix', async () => {
		expect(await blip({ opacity: 0.4 })).toContain('<a:alphaModFix amt="40000"');
	});

	it('writes nothing for full opacity', async () => {
		expect(await blip({ opacity: 1 })).not.toContain('alphaModFix');
	});

	it('writes brightness and contrast as a:lum, not the legacy attributes', async () => {
		const node = await blip({ brightness: 20, contrast: -10 });
		expect(node).toContain('<a:lum bright="20000" contrast="-10000"');
		expect(node).not.toMatch(/<a:blip [^>]*bright=/);
	});

	it('reads the transparency back', async () => {
		const { handler, createSlide } = await PptxHandler.create();
		const bytes = await handler.save([
			createSlide('Blank').addImage(PNG, { opacity: 0.5 }).build(),
		]);
		const data = await new PptxHandler().load(bytes.buffer as ArrayBuffer);
		const pic = data.slides[0].elements[0] as { imageEffects?: { alphaModFix?: number } };
		expect(pic.imageEffects?.alphaModFix).toBe(50);
	});
});
