/**
 * R3: links on new elements and runs, including slide jumps by index, get
 * their relationship on save.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../PptxHandler';
import { createShapeElement } from './ElementFactory';
import type { SlideBuilder } from './SlideBuilder';

const PNG =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

async function save(build: (first: SlideBuilder) => void) {
	const { handler, createSlide } = await PptxHandler.create();
	const first = createSlide('Blank');
	build(first);
	const slides = [first.build()];
	slides.push(createSlide('Blank').addText('target').build());
	const zip = await JSZip.loadAsync(await handler.save(slides));
	const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
	const rels = await zip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string');
	const relTarget = (id: string) =>
		new RegExp(`<Relationship [^>]*Id="${id}"[^>]*>`).exec(rels)?.[0] ?? '';
	return { xml, rels, relTarget, bytes: await zip.generateAsync({ type: 'uint8array' }) };
}

const hlinks = (xml: string) => xml.match(/<a:hlinkClick\b[^>]*>/g) ?? [];
const rId = (node: string) => /r:id="([^"]*)"/.exec(node)?.[1] ?? '';

describe('link input (R3)', () => {
	it('writes a shape slide jump with its slide relationship', async () => {
		const { xml, relTarget } = await save((s) =>
			s.addShape('rect', { link: { slideIndex: 1, tooltip: 'Next' } }),
		);
		const [node] = hlinks(xml);
		expect(node).toContain('action="ppaction://hlinksldjump"');
		expect(node).toContain('tooltip="Next"');
		const rel = relTarget(rId(node));
		expect(rel).toContain('Target="slide2.xml"');
		expect(rel).toContain('relationships/slide"');
	});

	it('writes a run slide jump with its slide relationship', async () => {
		const { xml, relTarget } = await save((s) =>
			s.addText([
				{ text: 'go ', style: { bold: true } },
				{ text: 'there', style: { link: { slideIndex: 1 } } },
			]),
		);
		const [node] = hlinks(xml);
		expect(node).toContain('action="ppaction://hlinksldjump"');
		expect(rId(node)).not.toBe('');
		expect(relTarget(rId(node))).toContain('Target="slide2.xml"');
	});

	it('writes a run slide jump on a single-segment body', async () => {
		const { xml, relTarget } = await save((s) =>
			s.addText([{ text: 'all of it', style: { link: { slideIndex: 1 } } }]),
		);
		const [node] = hlinks(xml);
		expect(relTarget(rId(node))).toContain('Target="slide2.xml"');
	});

	it('writes URL links on runs, text boxes and pictures as external relationships', async () => {
		const { xml, relTarget } = await save((s) =>
			s
				.addText([{ text: 'site', style: { link: { url: 'https://example.com/a' } } }], {
					link: { url: 'https://example.com/b' },
				})
				.addImage(PNG, { link: { url: 'https://example.com/c' } }),
		);
		const targets = hlinks(xml).map((node) => relTarget(rId(node)));
		expect(targets).toHaveLength(3);
		for (const url of ['a', 'b', 'c']) {
			const rel = targets.find((t) => t.includes(`https://example.com/${url}`));
			expect(rel).toContain('TargetMode="External"');
		}
	});

	it('reads the jumps back as slide jumps to slide 2', async () => {
		const { bytes } = await save((s) =>
			s
				.addShape('rect', { link: { slideIndex: 1 } })
				.addText([{ text: 'x', style: { link: { slideIndex: 1 } } }]),
		);
		const data = await new PptxHandler().load(bytes.buffer as ArrayBuffer);
		const [shape, text] = data.slides[0].elements;
		expect(shape.actionClick?.targetSlideIndex).toBe(1);
		expect(
			(text as { textSegments?: Array<{ style?: { hyperlinkTargetSlideIndex?: number } }> })
				.textSegments?.[0]?.style?.hyperlinkTargetSlideIndex,
		).toBe(1);
	});

	it('rejects a slide index that is not a position', () => {
		expect(() => createShapeElement('rect', { link: { slideIndex: -1 } })).toThrow(RangeError);
	});
});
