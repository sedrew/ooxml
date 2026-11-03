/**
 * R5: new pictures with the same bytes share one media part.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../PptxHandler';

const RED =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
const OTHER =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

describe('media de-duplication (R5)', () => {
	it('writes one part per distinct picture, across slides', async () => {
		const { handler, createSlide } = await PptxHandler.create();
		const slides = [
			createSlide('Blank').addImage(RED).addImage(RED).addImage(OTHER).build(),
			createSlide('Blank').addImage(RED).build(),
		];
		const zip = await JSZip.loadAsync(await handler.save(slides));
		const media = Object.keys(zip.files).filter((name) => name.startsWith('ppt/media/'));
		expect(media).toHaveLength(2);

		const xml1 = await zip.file('ppt/slides/slide1.xml')!.async('string');
		const embeds = [...xml1.matchAll(/r:embed="([^"]+)"/g)].map((m) => m[1]);
		expect(embeds).toHaveLength(3);
		expect(embeds[0]).toBe(embeds[1]);
		expect(embeds[2]).not.toBe(embeds[0]);
		const rels1 = await zip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string');
		expect(rels1.match(/relationships\/image"/g)).toHaveLength(2);

		const rels2 = await zip.file('ppt/slides/_rels/slide2.xml.rels')!.async('string');
		const target1 = new RegExp(`Id="${embeds[0]}"[^>]*Target="([^"]+)"`).exec(rels1)?.[1];
		expect(rels2).toContain(`Target="${target1}"`);

		const data = await new PptxHandler().load(
			(await zip.generateAsync({ type: 'uint8array' })).buffer as ArrayBuffer,
		);
		expect(
			data.slides[0].elements.filter((el) => el.type === 'image' || el.type === 'picture'),
		).toHaveLength(3);
	});
});
