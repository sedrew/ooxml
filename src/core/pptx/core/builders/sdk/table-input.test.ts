/**
 * R28: tables made in code get column widths from their own frame, can skip
 * the default table style, and can have merged slots filled in for them.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../PptxHandler';
import { createTableElement } from './ElementFactory';
import type { TableInput, TableOptions } from './types';

async function tableXml(input: TableInput, options?: TableOptions): Promise<string> {
	const { handler, createSlide } = await PptxHandler.create();
	const zip = await JSZip.loadAsync(
		await handler.save([createSlide('Blank').addTable(input, options).build()]),
	);
	const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
	return /<a:tbl>[\s\S]*<\/a:tbl>/.exec(xml)?.[0] ?? '';
}

const gridWidths = (xml: string) =>
	[...xml.matchAll(/<a:gridCol w="(\d+)"/g)].map((m) => Number(m[1]));

describe('tables made in code (R28)', () => {
	it('sizes the columns from the frame width', async () => {
		// 400 px frame = 3 810 000 EMU; columns 100 / 300 px
		const xml = await tableXml(
			{ rows: [{ cells: [{ text: 'a' }, { text: 'b' }] }], columnWidths: [100, 300] },
			{ width: 400 },
		);
		expect(gridWidths(xml)).toEqual([952500, 2857500]);
	});

	it('splits the frame evenly without widths', async () => {
		const xml = await tableXml(
			{ rows: [{ cells: [{ text: 'a' }, { text: 'b' }, { text: 'c' }] }] },
			{ width: 300 },
		);
		expect(gridWidths(xml)).toEqual([952500, 952500, 952500]);
	});

	it("keeps the default table style, and drops it for style: 'none'", async () => {
		const rows = [{ cells: [{ text: 'a' }] }];
		expect(await tableXml({ rows })).toContain('<a:tableStyleId>');
		expect(await tableXml({ rows, style: 'none' })).not.toContain('tableStyleId');
		expect(createTableElement({ rows, style: 'none' }).tableData.tableStyleId).toBeUndefined();
	});

	it('fills the slots a merge covers when asked', async () => {
		const input: TableInput = {
			fillMergedCells: true,
			rows: [
				{ cells: [{ text: 'A', gridSpan: 2, rowSpan: 2 }, { text: 'B' }] },
				{ cells: [{ text: 'C' }] },
				{ cells: [{ text: 'D' }, { text: 'E', gridSpan: 2 }] },
			],
		};
		const el = createTableElement(input);
		expect(el.tableData.columnWidths).toHaveLength(3);
		const shape = el.tableData.rows.map((row) =>
			row.cells.map((c) =>
				c.hMerge && c.vMerge ? 'hv' : c.hMerge ? 'h' : c.vMerge ? 'v' : c.text,
			),
		);
		expect(shape).toEqual([
			['A', 'h', 'B'],
			['v', 'hv', 'C'],
			['D', 'E', 'h'],
		]);
		const xml = await tableXml(input);
		const rows = xml.match(/<a:tr\b[\s\S]*?<\/a:tr>/g) ?? [];
		expect(rows.map((r) => (r.match(/<a:tc\b/g) ?? []).length)).toEqual([3, 3, 3]);
		expect(rows[0]).toContain('<a:tc gridSpan="2" rowSpan="2">');
		expect(rows[1]).toContain('<a:tc hMerge="1" vMerge="1">');
	});

	it('takes the cells as given without fillMergedCells', () => {
		const el = createTableElement({
			rows: [{ cells: [{ text: 'A', gridSpan: 2 }, { text: '' }] }],
		});
		expect(el.tableData.rows[0].cells.map((c) => c.hMerge ?? false)).toEqual([false, false]);
	});
});
