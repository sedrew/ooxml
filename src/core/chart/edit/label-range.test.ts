import { describe, expect, it } from 'vitest';
import { parseChartSpace } from '../parse-space';
import { writeChartSpace } from '../write-space';
import { chartDataLabelsRange, setChartDataLabelsRange } from './label-range';
import { setChartDataLabels } from './legend-labels';
import { setChartPointLabel } from './point-label';
import { columnChart } from './test-support/column-chart';

describe('value-from-cells labels', () => {
	it('preserves sibling extensions and point overrides through edit and removal', () => {
		const source = columnChart();
		source.plotArea.groups[0]!.dataLabels = {
			labels: [{ index: 1, deleted: true }],
			extLst:
				'<c:extLst><c:ext uri="kept"><z:item xmlns:z="urn:test" value="opaque"/></c:ext><c:ext uri="{CE6537A1-D6FC-4f65-9D91-7224C49458BB}"><c15:xForSave xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart" val="1"/></c:ext></c:extLst>',
		};
		const next = setChartDataLabelsRange(source, {
			formula: 'Sheet1!$D$2:$D$3',
			cache: ['A & B', 'Second'],
		});
		const xml = writeChartSpace(next);
		expect(xml).toContain('A &amp; B');
		expect(xml).toContain('value="opaque"');
		expect(xml).toContain('xForSave');
		const reloaded = parseChartSpace(xml).chartSpace;
		expect(chartDataLabelsRange(reloaded.plotArea.groups[0]!.dataLabels!)).toEqual({
			formula: 'Sheet1!$D$2:$D$3',
			cache: ['A & B', 'Second'],
			show: true,
		});
		expect(reloaded.plotArea.groups[0]!.dataLabels!.labels[0]).toMatchObject({
			index: 1,
			deleted: true,
		});
		const removed = writeChartSpace(setChartDataLabelsRange(next, null));
		expect(removed).not.toContain('datalabelsRange');
		expect(removed).toContain('xForSave');
		expect(removed).toContain('value="opaque"');
		expect(source.plotArea.groups[0]!.dataLabels!.extLst).not.toContain('dlblRangeCache');
	});

	it('keeps identical source extension bytes and targets one series', () => {
		const range = { formula: 'Sheet1!$D$2:$D$3', cache: ['One', 'Two'] };
		const first = setChartDataLabelsRange(columnChart(), range, false, { series: 0 });
		expect(first.plotArea.groups[0]!.dataLabels).toBeUndefined();
		const labels = first.plotArea.groups[0]!.series[0]!.dataLabels!;
		expect(chartDataLabelsRange(labels)?.show).toBe(false);
		const second = setChartDataLabelsRange(first, range, false, { series: 0 });
		expect(second.plotArea.groups[0]!.series[0]!.dataLabels!.extLst).toBe(labels.extLst);
	});

	it('can hide and reshow labels without discarding series-specific formatting', () => {
		const source = setChartDataLabels(columnChart(), { show: true }, { series: 0 });
		const hidden = setChartDataLabels(source, { show: false, preserveHiddenContent: true });
		expect(hidden.plotArea.groups[0]!.dataLabels).toEqual({ labels: [], deleted: true });
		expect(hidden.plotArea.groups[0]!.series[0]!.dataLabels).toEqual(
			source.plotArea.groups[0]!.series[0]!.dataLabels,
		);
		const shown = setChartDataLabels(hidden, { show: true });
		expect(shown.plotArea.groups[0]!.dataLabels!.deleted).toBeUndefined();
		expect(shown.plotArea.groups[0]!.series[0]!.dataLabels).toEqual(
			source.plotArea.groups[0]!.series[0]!.dataLabels,
		);
	});

	it('writes only the delete flag of hidden labels and restores their content', () => {
		let source = setChartDataLabels(columnChart(), { show: true, separator: '; ' });
		source = setChartPointLabel(source, 0, 1, { showValue: true, position: 'inEnd' });
		source = setChartPointLabel(source, 0, 2, { deleted: true, showValue: true });
		const hidden = setChartDataLabels(source, { show: false, preserveHiddenContent: true });
		const xml = writeChartSpace(hidden);
		const group = xml.slice(xml.lastIndexOf('<c:dLbls>'), xml.lastIndexOf('</c:dLbls>'));
		expect(group).toBe('<c:dLbls><c:delete val="1"/>');
		const series = xml.slice(xml.indexOf('<c:dLbls>'), xml.indexOf('</c:dLbls>'));
		expect(series).toMatch(/^<c:dLbls><c:dLbl><c:idx val="1"\/><c:dLblPos val="inEnd"\/>/);
		expect(series).toContain('<c:dLbl><c:idx val="2"/><c:delete val="1"/></c:dLbl>');
		const back = parseChartSpace(xml);
		expect(back.issues).toEqual([]);
		// The model still holds the hidden switches, so showing the labels brings them back.
		expect(hidden.plotArea.groups[0]!.dataLabels).toMatchObject({ deleted: true, separator: '; ' });
		const shown = writeChartSpace(setChartDataLabels(hidden, { show: true }));
		const reshown = shown.slice(shown.lastIndexOf('<c:dLbls>'), shown.lastIndexOf('</c:dLbls>'));
		expect(reshown).not.toContain('<c:delete');
		expect(reshown).toContain('<c:separator>; </c:separator>');
	});
});
