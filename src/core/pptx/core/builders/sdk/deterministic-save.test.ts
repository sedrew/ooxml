/**
 * R2: `save(slides, { fixedDate })` gives the same bytes for the same input,
 * whenever it runs.
 */
import JSZip from 'jszip';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { PptxHandler } from '../../PptxHandler';

const PNG =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
const FIXED = new Date('2026-01-02T03:04:05Z');

async function build(fixedDate?: Date): Promise<Uint8Array> {
	const { handler, createSlide } = await PptxHandler.create({ title: 'Report' });
	const slide = createSlide('Blank')
		.addText('Hello', { fontSize: 24 })
		.addShape('rect', { fill: { type: 'solid', color: '#336699' } })
		.addImage(PNG)
		.addTable({ rows: [{ cells: [{ text: 'a' }, { text: 'b' }, { text: 'c' }] }] });
	return handler.save([slide.build()], fixedDate ? { fixedDate } : undefined);
}

afterEach(() => {
	vi.useRealTimers();
});

describe('fixedDate (R2)', () => {
	it('produces identical bytes for saves made at different times', async () => {
		vi.useFakeTimers({ toFake: ['Date'] });
		vi.setSystemTime(new Date('2026-05-05T10:00:00Z'));
		const first = await build(FIXED);
		vi.setSystemTime(new Date('2026-05-05T10:00:01.500Z'));
		const second = await build(FIXED);
		expect(Buffer.from(second).equals(Buffer.from(first))).toBe(true);
	});

	it('dates the package and takes revision 1', async () => {
		const zip = await JSZip.loadAsync(await build(FIXED));
		const core = await zip.file('docProps/core.xml')!.async('string');
		expect(core).toContain('<cp:revision>1</cp:revision>');
		expect(core).toMatch(/<dcterms:created [^>]*>2026-01-02T03:04:05Z<\/dcterms:created>/);
		expect(core).toMatch(/<dcterms:modified [^>]*>2026-01-02T03:04:05Z<\/dcterms:modified>/);
		// ZIP stores DOS local time to 2 s, so allow for the time zone.
		for (const file of Object.values(zip.files)) {
			expect(Math.abs(file.date.getTime() - FIXED.getTime())).toBeLessThanOrEqual(
				14 * 3600_000 + 2000,
			);
		}
	});

	it('keeps counting the revision and stamping now without it', async () => {
		const zip = await JSZip.loadAsync(await build());
		const core = await zip.file('docProps/core.xml')!.async('string');
		expect(core).toContain('<cp:revision>2</cp:revision>');
		expect(core).not.toContain('2026-01-02T03:04:05Z');
	});

	it('rejects an invalid date', async () => {
		await expect(build(new Date('nope'))).rejects.toThrow(RangeError);
	});
});
