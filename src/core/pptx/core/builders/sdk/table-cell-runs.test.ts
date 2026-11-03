/**
 * R1: a new table cell's rich runs are written as given (one `a:r` per run
 * with its own `a:rPr`, paragraphs at `\n`, links with relationships).
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../PptxHandler';
import type { TableInput } from './types';

async function save(input: TableInput) {
	const { handler, createSlide } = await PptxHandler.create();
	const slides = [createSlide('Blank').addTable(input).build(), createSlide('Blank').build()];
	const zip = await JSZip.loadAsync(await handler.save(slides));
	const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
	const rels = await zip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string');
	const rel = (id: string) =>
		new RegExp(`<Relationship [^>]*Id="${id}"[^>]*>`).exec(rels)?.[0] ?? '';
	const cells = xml.match(/<a:tc\b[\s\S]*?<\/a:tc>/g) ?? [];
	return { xml, rel, cells, bytes: await zip.generateAsync({ type: 'uint8array' }) };
}

const runs = (xml: string) => xml.match(/<a:r>[\s\S]*?<\/a:r>/g) ?? [];

describe('table cell runs (R1)', () => {
	it('writes every run with its own properties and an external link', async () => {
		const { cells, rel } = await save({
			rows: [
				{
					cells: [
						{
							runs: [
								{ text: 'A', style: { bold: true, fontFamily: 'Roboto' } },
								{
									text: 'B',
									style: { strikethrough: true, link: { url: 'https://example.com/' } },
								},
							],
						},
					],
				},
			],
		});
		const cell = cells[0];
		expect(cell.match(/<a:p>/g)).toHaveLength(1);
		const [a, b] = runs(cell);
		expect(a).toContain('b="1"');
		expect(a).toContain('<a:latin typeface="Roboto"');
		expect(a).not.toContain('sngStrike');
		expect(b).toContain('strike="sngStrike"');
		const id = /<a:hlinkClick r:id="([^"]+)"/.exec(b)?.[1] ?? '';
		expect(rel(id)).toContain('Target="https://example.com/"');
		expect(rel(id)).toContain('TargetMode="External"');
	});

	it('starts a paragraph at a newline and writes a run slide jump', async () => {
		const { cells, rel } = await save({
			rows: [
				{
					cells: [
						{
							runs: [
								{ text: 'one\ntwo ', style: { italic: true } },
								{ text: 'next', style: { link: { slideIndex: 1 } } },
							],
							style: { alignment: 'center', fontSize: 12 },
						},
					],
				},
			],
		});
		const cell = cells[0];
		expect(cell.match(/<a:p>/g)).toHaveLength(2);
		expect(cell.match(/algn="ctr"/g)).toHaveLength(2);
		// cell style.fontSize is points: 12 pt
		for (const run of runs(cell)) {
			expect(run).toContain('sz="1200"');
		}
		const node = /<a:hlinkClick [^>]*>/.exec(cell)?.[0] ?? '';
		expect(node).toContain('action="ppaction://hlinksldjump"');
		const id = /r:id="([^"]+)"/.exec(node)?.[1] ?? '';
		expect(rel(id)).toContain('Target="slide2.xml"');
	});

	it('leaves plain cells as before', async () => {
		const { cells } = await save({ rows: [{ cells: [{ text: 'x', style: { bold: true } }] }] });
		expect(runs(cells[0])).toHaveLength(1);
		expect(runs(cells[0])[0]).toContain('b="1"');
	});

	it('reads the runs back', async () => {
		const { bytes } = await save({
			rows: [
				{
					cells: [
						{
							runs: [
								{ text: 'A', style: { bold: true } },
								{ text: 'B', style: { italic: true, fontSize: 16 } },
							],
						},
					],
				},
			],
		});
		const data = await new PptxHandler().load(bytes.buffer as ArrayBuffer);
		const table = data.slides[0].elements[0] as {
			tableData?: { rows: Array<{ cells: Array<{ text: string; textRuns?: unknown[] }> }> };
		};
		const cell = table.tableData!.rows[0].cells[0];
		expect(cell.text).toBe('AB');
		expect(cell.textRuns).toEqual([
			expect.objectContaining({ text: 'A', bold: true }),
			expect.objectContaining({ text: 'B', italic: true, fontSize: 12 }),
		]);
	});
});
