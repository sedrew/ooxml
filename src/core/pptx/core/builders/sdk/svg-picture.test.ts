/**
 * R4: an SVG picture is saved the Office way, a raster blip with the SVG in
 * an `asvg:svgBlip` extension.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../PptxHandler';

const SVG = `data:image/svg+xml;base64,${Buffer.from(
	'<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"><rect width="10" height="10" fill="red"/></svg>',
).toString('base64')}`;
const PNG =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

async function save(fallback?: string) {
	const { handler, createSlide } = await PptxHandler.create();
	const slide = createSlide('Blank').addImage(SVG, fallback ? { svgFallback: fallback } : {});
	const zip = await JSZip.loadAsync(await handler.save([slide.build()]));
	const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
	const rels = await zip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string');
	const target = (id: string) =>
		new RegExp(`Id="${id}"[^>]*Target="([^"]+)"|Target="([^"]+)"[^>]*Id="${id}"`)
			.exec(rels)
			?.slice(1)
			.find(Boolean);
	return { zip, xml, target };
}

describe('SVG pictures (R4)', () => {
	it('embeds a PNG in the blip and the SVG in asvg:svgBlip', async () => {
		const { zip, xml, target } = await save();
		const blip = /<a:blip\b[\s\S]*?<\/a:blip>/.exec(xml)?.[0] ?? '';
		const raster = /<a:blip r:embed="([^"]+)"/.exec(blip)?.[1] ?? '';
		const svg = /<asvg:svgBlip [^>]*r:embed="([^"]+)"/.exec(blip)?.[1] ?? '';
		expect(blip).toContain('uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"');
		expect(blip).toContain(
			'xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main"',
		);
		expect(target(raster)).toMatch(/\.png$/);
		expect(target(svg)).toMatch(/\.svg$/);
		const types = await zip.file('[Content_Types].xml')!.async('string');
		expect(types).toMatch(
			/Extension="svg"[^>]*ContentType="image\/svg\+xml"|ContentType="image\/svg\+xml"[^>]*Extension="svg"/,
		);
	});

	it('uses the given raster fallback', async () => {
		const { zip } = await save(PNG);
		const png = Object.keys(zip.files).find((name) => name.endsWith('.png'))!;
		const bytes = await zip.file(png)!.async('base64');
		expect(PNG.endsWith(bytes)).toBe(true);
	});

	it('reads back as an SVG picture', async () => {
		const { zip } = await save();
		const data = await new PptxHandler().load(
			(await zip.generateAsync({ type: 'uint8array' })).buffer as ArrayBuffer,
		);
		const pic = data.slides[0].elements[0] as { svgPath?: string };
		expect(pic.svgPath).toMatch(/\.svg$/);
	});
});
