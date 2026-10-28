import { describe, expect, it } from 'vitest';
import { setChartDataLabels, setChartLegend } from './edit/legend-labels';
import { setChartPointLabel } from './edit/point-label';
import { columnChart } from './edit/test-support/column-chart';
import { setChartGrouping, setChartType } from './edit/type';
import { chartSeriesForKind } from './edit/index';
import {
	chartLabelPositions,
	chartLabelPositionsForType,
	isChartLabelPositionAllowed,
} from './label-positions';
import type { ChartPlotGroup, ChartSpace } from './model';
import { parseChartSpace } from './parse-space';
import { writeChartSpace } from './write-space';

const group = (space: ChartSpace, index = 0): ChartPlotGroup => space.plotArea.groups[index]!;
const positions = (xml: string) => [...xml.matchAll(/dLblPos val="(\w+)"/g)].map((m) => m[1]);

describe('chartLabelPositions', () => {
	it('lists the positions Office offers per family', () => {
		const of = (kind: ChartPlotGroup['kind'], is3D = false, grouping?: string) =>
			chartLabelPositions(grouping === undefined ? { kind, is3D } : { kind, is3D, grouping });
		expect(of('bar', false, 'clustered')).toEqual(['ctr', 'inEnd', 'inBase', 'outEnd']);
		expect(of('bar', false, 'stacked')).toEqual(['ctr', 'inEnd', 'inBase']);
		expect(of('bar', false, 'percentStacked')).toEqual(['ctr', 'inEnd', 'inBase']);
		expect(of('bar', true, 'clustered')).toEqual([]);
		for (const kind of ['line', 'scatter', 'bubble', 'stock'] as const)
			expect(of(kind)).toEqual(['ctr', 'l', 'r', 't', 'b']);
		expect(of('line', true)).toEqual([]);
		expect(of('pie')).toEqual(['ctr', 'inEnd', 'outEnd', 'bestFit']);
		expect(of('pie', true)).toEqual(['ctr', 'inEnd', 'outEnd', 'bestFit']);
		expect(of('ofPie')).toEqual(['ctr', 'inEnd', 'outEnd', 'bestFit']);
		for (const kind of ['area', 'radar', 'doughnut', 'surface'] as const)
			expect(of(kind)).toEqual([]);
	});

	it('names types by element or Format pane name', () => {
		expect(chartLabelPositionsForType('bar')).toEqual(['ctr', 'inEnd', 'inBase', 'outEnd']);
		expect(chartLabelPositionsForType('barChart', 'stacked')).toEqual(['ctr', 'inEnd', 'inBase']);
		expect(chartLabelPositionsForType('pie3D')).toContain('bestFit');
		expect(chartLabelPositionsForType('bar3D')).toEqual([]);
		expect(chartLabelPositionsForType('histogram')).toEqual([]);
		expect(chartLabelPositionsForType(undefined)).toEqual([]);
		expect(isChartLabelPositionAllowed({ kind: 'line', is3D: false }, 'outEnd')).toBe(false);
	});
});

describe('label position edits', () => {
	it('refuses a position the series or point group does not allow', () => {
		expect(() => setChartDataLabels(columnChart(), { position: 'bestFit' })).toThrow(
			/allows data label position bestFit/,
		);
		expect(() => setChartDataLabels(columnChart(), { position: 't' }, { series: 0 })).toThrow(
			RangeError,
		);
		expect(() => setChartDataLabels(columnChart(), { position: 'middle' })).toThrow(
			/Invalid chart data label position/,
		);
		expect(() => setChartPointLabel(columnChart(), 0, 1, { position: 'l' })).toThrow(
			/does not allow data label position l/,
		);
		const stacked = setChartGrouping(columnChart(), 'stacked');
		expect(() => setChartPointLabel(stacked, 0, 1, { position: 'outEnd' })).toThrow(RangeError);
		const ok = setChartPointLabel(stacked, 0, 1, { position: 'inBase' });
		expect(group(ok).series[0]!.dataLabels!.labels[0]!.position).toBe('inBase');
		expect(group(setChartDataLabels(columnChart(), { position: null })).dataLabels?.position).toBe(
			undefined,
		);
	});

	it('applies a chart-wide position only to the groups that allow it', () => {
		const space = columnChart();
		const line = structuredClone(group(space));
		Object.assign(line, { kind: 'line', element: 'lineChart', grouping: 'standard' });
		delete line.barDirection;
		line.series = [line.series.pop()!];
		group(space).series.pop();
		space.plotArea.groups.push(line);
		const next = setChartDataLabels(space, { show: true, position: 'outEnd' });
		expect(group(next, 0).dataLabels?.position).toBe('outEnd');
		expect(group(next, 1).dataLabels?.showValue).toBe(true);
		expect(group(next, 1).dataLabels?.position).toBeUndefined();
	});

	it('drops positions the new type or grouping does not allow', () => {
		let space = setChartDataLabels(columnChart(), { show: true, position: 'outEnd' });
		space = setChartDataLabels(space, { position: 'inBase' }, { series: 0 });
		space = setChartPointLabel(space, 1, 2, { position: 'ctr', showValue: true });
		const pie = setChartType(space, { kind: 'pie' });
		expect(group(pie).dataLabels?.position).toBe('outEnd');
		expect(group(pie).series[0]!.dataLabels?.position).toBeUndefined();
		expect(group(pie).series[1]!.dataLabels?.labels[0]?.position).toBe('ctr');
		const line = setChartType(space, { kind: 'line' });
		expect(group(line).dataLabels?.position).toBeUndefined();
		expect(group(line).dataLabels?.showValue).toBe(true);
		expect(group(line).series[1]!.dataLabels?.labels[0]?.position).toBe('ctr');
		const bars3D = setChartType(space, { kind: 'bar', is3D: true });
		expect(positions(writeChartSpace(bars3D))).toEqual([]);
		const stacked = setChartGrouping(space, 'stacked');
		expect(group(stacked).dataLabels?.position).toBeUndefined();
		expect(group(stacked).series[0]!.dataLabels?.position).toBe('inBase');
		// The source model is not changed.
		expect(group(space).dataLabels?.position).toBe('outEnd');
	});

	it('drops a series position no variant of the new family allows', () => {
		const series = setChartDataLabels(columnChart(), { position: 'inBase' }, { series: 0 });
		const source = group(series).series[0]!;
		expect(chartSeriesForKind(source, 'bar', 'line').dataLabels?.position).toBeUndefined();
		expect(chartSeriesForKind(source, 'bar', 'bar').dataLabels?.position).toBe('inBase');
		expect(source.dataLabels?.position).toBe('inBase');
	});
});

describe('label position writer', () => {
	it('leaves out a loaded position the group does not allow', () => {
		const space = setChartLegend(columnChart(), { visible: false });
		const bar = group(space);
		bar.grouping = 'stacked';
		bar.dataLabels = { labels: [{ index: 0, position: 'ctr' }], position: 'outEnd' };
		bar.series[0]!.dataLabels = { labels: [{ index: 1, position: 'bestFit' }], position: 'inEnd' };
		const xml = writeChartSpace(space);
		expect(positions(xml)).toEqual(['inEnd', 'ctr']);
		expect(parseChartSpace(xml).issues).toEqual([]);
		// The model keeps what it was given.
		expect(bar.dataLabels.position).toBe('outEnd');
	});
});
