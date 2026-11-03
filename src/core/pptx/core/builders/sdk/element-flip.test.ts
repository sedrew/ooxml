/**
 * R29: flips on new elements are saved as `flipH` / `flipV`, not folded into a
 * rotation.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../PptxHandler';

const PNG =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

describe('element flips (R29)', () => {
	it('writes flipV and flipH on shapes, text boxes, pictures and connectors', async () => {
		const { handler, createSlide } = await PptxHandler.create();
		const slide = createSlide('Blank')
			.addShape('rtTriangle', { flipVertical: true })
			.addText('t', { flipHorizontal: true })
			.addImage(PNG, { flipVertical: true, flipHorizontal: true })
			.addConnector({ flipVertical: true })
			.addShape('rect');
		const zip = await JSZip.loadAsync(await handler.save([slide.build()]));
		const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
		const xfrms = xml.match(/<a:xfrm\b[^>]*>/g)!.slice(1); // [0] is the group's
		expect(xfrms[0]).toContain('flipV="1"');
		expect(xfrms[0]).not.toContain('rot=');
		expect(xfrms[0]).not.toContain('flipH');
		expect(xfrms[1]).toContain('flipH="1"');
		expect(xfrms[2]).toMatch(/flipH="1"[^>]*flipV="1"|flipV="1"[^>]*flipH="1"/);
		expect(xfrms[3]).toContain('flipV="1"');
		expect(xfrms[4]).not.toContain('flip');
	});
});
