/**
 * R26: a new shape's omitted `fill` can mean "no fill" instead of the SDK's
 * historic solid `#4472C4`, opted into with `PresentationOptions.shapeDefaults`.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../PptxHandler';
import type { PresentationOptions } from './types';

async function slideXml(
	options: PresentationOptions | undefined,
	build: (slide: ReturnType<Awaited<ReturnType<typeof PptxHandler.create>>['createSlide']>) => void,
): Promise<string> {
	const { handler, createSlide } = await PptxHandler.create(options);
	const slide = createSlide('Blank');
	build(slide);
	const zip = await JSZip.loadAsync(await handler.save([slide.build()]));
	return zip.file('ppt/slides/slide1.xml')!.async('string');
}

describe('shapeDefaults (R26)', () => {
	it('keeps the solid #4472C4 fill when not opted in', async () => {
		const xml = await slideXml(undefined, (s) => s.addShape('rect'));
		expect(xml).toContain('<a:srgbClr val="4472C4">');
	});

	it('writes a:noFill and no outline for an omitted fill when opted in', async () => {
		const xml = await slideXml({ shapeDefaults: { fill: { type: 'none' } } }, (s) =>
			s.addShape('rect'),
		);
		expect(xml).not.toContain('4472C4');
		expect(xml).toContain('<a:noFill></a:noFill></p:spPr>');
		expect(xml).not.toContain('<a:ln');
	});

	it('still lets an explicit fill win over the default', async () => {
		const xml = await slideXml({ shapeDefaults: { fill: { type: 'none' } } }, (s) =>
			s.addShape('rect', { fill: { type: 'solid', color: '#FF0000' } }),
		);
		expect(xml).toContain('<a:srgbClr val="FF0000">');
	});

	it('takes any fill as the default', async () => {
		const xml = await slideXml(
			{ shapeDefaults: { fill: { type: 'solid', color: '#00FF00' } } },
			(s) => s.addShape('ellipse').addShape('rect'),
		);
		expect(xml.match(/<a:srgbClr val="00FF00">/g)).toHaveLength(2);
	});
});
