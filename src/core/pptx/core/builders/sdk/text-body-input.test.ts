/**
 * R25: text body options (insets, autofit, wrap), character spacing and rich
 * segments on new text boxes and shapes, checked in the saved slide XML.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../PptxHandler';
import type { SlideBuilder } from './SlideBuilder';

async function slideXml(build: (slide: SlideBuilder) => void): Promise<string> {
	const { handler, createSlide } = await PptxHandler.create();
	const slide = createSlide('Blank');
	build(slide);
	const zip = await JSZip.loadAsync(await handler.save([slide.build()]));
	return zip.file('ppt/slides/slide1.xml')!.async('string');
}

const bodyPr = (xml: string) =>
	/<a:bodyPr\b[^>]*?(?:\/>|>[\s\S]*?<\/a:bodyPr>)/.exec(xml)?.[0] ?? '';
const runs = (xml: string) => xml.match(/<a:r>[\s\S]*?<\/a:r>/g) ?? [];

describe('text body options (R25)', () => {
	it('writes insets, wrap and shrink-text autofit on a text box', async () => {
		const xml = await slideXml((s) =>
			s.addText('Hi', {
				insets: { left: 0, top: 4, right: 0, bottom: 8 },
				autoFit: 'shrinkText',
				wrap: false,
			}),
		);
		const body = bodyPr(xml);
		expect(body).toContain('lIns="0"');
		expect(body).toContain('tIns="38100"');
		expect(body).toContain('rIns="0"');
		expect(body).toContain('bIns="76200"');
		expect(body).toContain('wrap="none"');
		expect(body).toContain('<a:normAutofit');
		expect(body).not.toContain('spAutoFit');
	});

	it('maps resizeShape to a:spAutoFit and none to a:noAutofit on shapes', async () => {
		const resize = bodyPr(
			await slideXml((s) => s.addShape('rect', { text: 'A', autoFit: 'resizeShape' })),
		);
		expect(resize).toContain('<a:spAutoFit');
		const none = bodyPr(await slideXml((s) => s.addShape('rect', { text: 'A', autoFit: 'none' })));
		expect(none).toContain('<a:noAutofit');
	});

	it('leaves the body as before when no option is given', async () => {
		const body = bodyPr(await slideXml((s) => s.addText('Hi')));
		expect(body).toBe('<a:bodyPr wrap="square"></a:bodyPr>');
	});

	it('keeps the style of a single rich segment', async () => {
		const xml = await slideXml((s) =>
			s.addText([{ text: 'A', style: { bold: true, fontFamily: 'Roboto' } }]),
		);
		const [run] = runs(xml);
		expect(run).toContain('b="1"');
		expect(run).toContain('<a:latin typeface="Roboto"');
	});

	it('writes every rich segment with its own style, also inside a shape', async () => {
		const xml = await slideXml((s) =>
			s.addShape('rect', {
				fill: { type: 'none' },
				text: [
					{ text: 'A', style: { bold: true, characterSpacing: 2 } },
					{ text: 'B', style: { strikethrough: true, color: '#FF0000' } },
				],
				textStyle: { fontSize: 20 },
			}),
		);
		const [a, b] = runs(xml);
		expect(a).toContain('b="1"');
		expect(a).toContain('spc="150"');
		expect(a).not.toContain('strike="sngStrike"');
		expect(b).toContain('strike="sngStrike"');
		expect(b).toContain('<a:srgbClr val="FF0000"');
		expect(b).not.toContain('b="1"');
		expect(a).toContain('sz="1500"');
		expect(b).toContain('sz="1500"');
	});

	it('does not let the element style override a value every segment shares', async () => {
		const xml = await slideXml((s) =>
			s.addText(
				[
					{ text: 'A', style: { bold: false, italic: true } },
					{ text: 'B', style: { bold: false } },
				],
				{ bold: true },
			),
		);
		for (const run of runs(xml)) {
			expect(run).not.toContain('b="1"');
		}
	});

	it('splits paragraphs at a newline inside a segment', async () => {
		const xml = await slideXml((s) =>
			s.addText([
				{ text: 'one\ntwo', style: { bold: true } },
				{ text: ' three', style: { italic: true } },
			]),
		);
		expect(xml.match(/<a:p>/g)).toHaveLength(2);
	});
});
