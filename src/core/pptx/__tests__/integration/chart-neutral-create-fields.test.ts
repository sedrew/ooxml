/**
 * Fields the legacy generator dropped from a NEW chart, which the shared chart core now writes
 * (`createChartThroughNeutral`): each case builds a chart with the SDK, saves, reloads and reads
 * the field back.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { setChartAxis, setChartSeriesChartType } from '../../core/builders/sdk/chart-operations';
import { withChartDataLabelOptions } from '../../core/builders/sdk/chart-format-options-operations';
import { withChartSeriesOnSecondaryAxis } from '../../core/builders/sdk/chart-series-axis-operations';
import { withChartElementFormat } from '../../core/builders/sdk/chart-element-format-operations';
import { PptxHandler } from '../../core/PptxHandler';
import type { ChartPptxElement, PptxChartData, PptxChartType } from '../../core/types';
import { createChartThroughNeutral } from '../../core/utils/chart-neutral-create';

async function newChart(type: PptxChartType = 'bar'): Promise<{
	element: ChartPptxElement;
	save: () => Promise<{ xml: string; chart: PptxChartData }>;
}> {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	const slide = createSlide('Blank')
		.addChart(
			type,
			{
				series: [
					{ name: 'Revenue', values: [10, 20, 30] },
					{ name: 'Margin', values: [3, 4, 5] },
					{ name: 'Cost', values: [7, 16, 25] },
				],
				categories: ['Q1', 'Q2', 'Q3'],
			},
			{ x: 50, y: 50, width: 500, height: 300 },
		)
		.build();
	data.slides.push(slide);
	const element = slide.elements.find((item) => item.type === 'chart') as ChartPptxElement;
	return {
		element,
		save: async () => {
			expect(createChartThroughNeutral(structuredClone(element.chartData!))).toBeDefined();
			const saved = await handler.save(data.slides);
			const xml = await (
				await JSZip.loadAsync(saved)
			)
				.file('ppt/charts/chart1.xml')!
				.async('string');
			const loaded = await new PptxHandler().load(saved.buffer as ArrayBuffer);
			const chart = loaded.slides[0]!.elements.find((item) => item.type === 'chart') as
				| ChartPptxElement
				| undefined;
			return { xml, chart: chart!.chartData! };
		},
	};
}

describe('fields a new chart part now keeps', () => {
	it('writes an axis title and number format set through setChartAxis', async () => {
		const { element, save } = await newChart();
		setChartAxis(element, 'valAx', { title: 'Revenue (k)', numberFormat: '0.0%' });
		setChartAxis(element, 'catAx', { title: 'Quarter' });
		const { xml, chart } = await save();
		const value = chart.axes!.find((axis) => axis.axisType === 'valAx')!;
		expect(value.titleText).toBe('Revenue (k)');
		expect(value.numFmt).toStrictEqual({ formatCode: '0.0%', sourceLinked: false });
		expect(value.axisId).toBe(222222222);
		expect(chart.axes!.find((axis) => axis.axisType === 'catAx')!.titleText).toBe('Quarter');
		expect(xml).not.toContain('<c:f>');
	});

	it('writes a combination chart set through setChartSeriesChartType', async () => {
		const { element, save } = await newChart();
		setChartSeriesChartType(element, 1, 'line');
		expect(element.chartData!.chartType).toBe('combo');
		const { xml, chart } = await save();
		expect(xml).toMatch(/<c:barChart>.*<c:lineChart>.*<\/c:plotArea>/u);
		expect(chart.chartType).toBe('combo');
		expect(chart.series.map((series) => series.seriesChartType)).toStrictEqual([
			'bar',
			'line',
			'bar',
		]);
		expect(chart.series.map((series) => series.name)).toStrictEqual(['Revenue', 'Margin', 'Cost']);
	});

	it('plots a series on a secondary axis once the axes carry the generated ids', async () => {
		const { element, save } = await newChart();
		// SDK axes have no ids, so `withChartSeriesOnSecondaryAxis` cannot pair a new
		// axis with them; given the ids the part is written with, it can.
		element.chartData = withChartSeriesOnSecondaryAxis(element.chartData!, 1, true);
		expect(element.chartData.axes).toBeUndefined();
		element.chartData.axes = [
			{ axisType: 'catAx', axisId: 111111111, crossAxisId: 222222222, axPos: 'b' },
			{ axisType: 'valAx', axisId: 222222222, crossAxisId: 111111111, axPos: 'l' },
		];
		element.chartData = withChartSeriesOnSecondaryAxis(element.chartData, 1, true);
		const secondary = element.chartData.series[1]!.axisId!;
		const { chart } = await save();
		const axis = chart.axes!.find((item) => item.axisId === secondary)!;
		expect(axis).toMatchObject({ axisType: 'valAx', axPos: 'r', crosses: 'max' });
		expect(chart.series[1]!.axisId).toBe(secondary);
		expect(chart.series[0]!.axisId).toBe(222222222);
	});

	it('writes series-level data labels set through withChartDataLabelOptions', async () => {
		const { element, save } = await newChart();
		element.chartData = withChartDataLabelOptions(
			element.chartData!,
			{ showValue: true, position: 'outEnd' },
			1,
		);
		const { chart } = await save();
		expect(chart.series[1]!.dataLabelOptions).toMatchObject({
			showValue: true,
			position: 'outEnd',
		});
		expect(chart.series[0]!.dataLabelOptions?.showValue).not.toBe(true);
	});

	it('writes how blanks are drawn and leaves blank points out of the literal cache', async () => {
		const { element, save } = await newChart('line');
		element.chartData!.chartChrome = { dispBlanksAs: 'zero' };
		element.chartData!.series[0]!.blanks = [false, true, false];
		const { xml, chart } = await save();
		expect(chart.chartChrome?.dispBlanksAs).toBe('zero');
		expect(chart.series[0]!.blanks).toStrictEqual([false, true, false]);
		expect(xml).toContain(
			'<c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="3"></c:ptCount><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="2">',
		);
	});

	it('writes series line width, dash and smoothing', async () => {
		const { element, save } = await newChart('line');
		Object.assign(element.chartData!.series[0]!, {
			color: '#C00000',
			lineWidth: 3,
			lineDashStyle: 'dash',
			smooth: true,
		});
		const { chart } = await save();
		expect(chart.series[0]).toMatchObject({
			color: '#C00000',
			lineWidth: 3,
			lineDashStyle: 'dash',
			smooth: true,
		});
	});

	it("formats the model's axis even when the part lists the generated axes in another order", async () => {
		const { element, save } = await newChart();
		setChartAxis(element, 'valAx', { min: 0 });
		element.chartData = withChartElementFormat(
			element.chartData!,
			{ kind: 'axis', axisIndex: 0 },
			{ line: { kind: 'solid', color: '#FF0000', width: 2 } },
		);
		const { xml } = await save();
		const axis = (name: string) => new RegExp(`<c:${name}>.*?</c:${name}>`, 'u').exec(xml)![0];
		expect(axis('valAx')).toContain('<a:srgbClr val="FF0000">');
		expect(axis('catAx')).not.toContain('FF0000');
	});

	it('writes the legend overlay', async () => {
		const { element, save } = await newChart();
		element.chartData!.style = { ...element.chartData!.style, legendOverlay: true };
		const { chart } = await save();
		expect(chart.style).toMatchObject({
			hasLegend: true,
			legendPosition: 'r',
			legendOverlay: true,
		});
	});
});
