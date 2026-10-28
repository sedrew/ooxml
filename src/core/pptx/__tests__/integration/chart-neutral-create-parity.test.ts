/**
 * A new SDK chart written through the shared chart core (`createChartThroughNeutral`) reloads as
 * the same chart as the legacy generator's part (`buildLegacyChartSpaceXml`): type, grouping,
 * direction, series, categories, title, legend, axes and group options. Each case saves one deck,
 * then swaps the legacy part in for the second load.
 *
 * Intentional differences, not compared here: a stock series colour is written on the series
 * line (the shared colour policy for line-drawn families) where the generator wrote a fill; the
 * part starts with an XML declaration; a series gradient has no `rotWithShape`; and blank points
 * are left out of the value cache where the generator wrote their placeholder value.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxRuntimeDependencyFactory } from '../../core/core/factories/PptxRuntimeDependencyFactory';
import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import type { ChartInput } from '../../core/builders/sdk/types';
import { PptxHandler } from '../../core/PptxHandler';
import type { ChartPptxElement, PptxChartData, PptxChartType } from '../../core/types';
import { createChartThroughNeutral } from '../../core/utils/chart-neutral-create';
import { buildLegacyChartSpaceXml } from '../../core/utils/chart-xml-generator';

const builder = new PptxRuntimeDependencyFactory().createBuilder();

interface Case {
	name: string;
	type: PptxChartType;
	input?: Partial<ChartInput>;
	edit?: (data: PptxChartData) => void;
	seriesCount?: number;
}

const CASES: Case[] = [
	{ name: 'clustered column', type: 'bar' },
	{ name: 'stacked column', type: 'bar', input: { grouping: 'stacked' } },
	{ name: '100% stacked column', type: 'bar', input: { grouping: 'percentStacked' } },
	{ name: 'clustered bar', type: 'bar', input: { barDirection: 'bar' } },
	{ name: 'stacked bar', type: 'bar', input: { barDirection: 'bar', grouping: 'stacked' } },
	{
		name: '100% stacked bar',
		type: 'bar',
		input: { barDirection: 'bar', grouping: 'percentStacked', gapWidth: 80, overlap: 100 },
	},
	{
		name: 'line with markers',
		type: 'line',
		edit: (data) => {
			data.series[0]!.marker = { symbol: 'circle', size: 7 };
		},
	},
	{ name: 'area', type: 'area' },
	{ name: 'stacked area', type: 'area', input: { grouping: 'stacked' } },
	{ name: 'pie', type: 'pie', input: { firstSliceAngle: 45 }, seriesCount: 1 },
	{ name: 'doughnut', type: 'doughnut', input: { holeSize: 60 }, seriesCount: 1 },
	{ name: 'pie of pie', type: 'ofPie', seriesCount: 1 },
	{ name: 'scatter', type: 'scatter' },
	{ name: 'bubble', type: 'bubble' },
	{ name: 'radar', type: 'radar' },
	{ name: '3-D column', type: 'bar3D' },
	{ name: '3-D line', type: 'line3D' },
	{ name: '3-D pie', type: 'pie3D', seriesCount: 1 },
	{ name: '3-D area', type: 'area3D' },
	{ name: 'surface', type: 'surface' },
	{
		name: '3-D surface',
		type: 'surface',
		edit: (data) => {
			data.surfaceTopView = false;
		},
	},
	{ name: 'stock', type: 'stock', seriesCount: 4 },
];

const SERIES = [
	{ name: 'North', values: [4, 5, 6, 7], color: '#1F77B4' },
	{ name: 'South', values: [2, 3, 1, 4] },
	{ name: 'East', values: [6, 1, 3, 2], color: '#2CA02C' },
	{ name: 'West', values: [3, 4, 5, 6] },
];

async function reloadChart(bytes: ArrayBuffer): Promise<PptxChartData> {
	const loaded = await new PptxHandler().load(bytes);
	const chart = loaded.slides[0]!.elements.find((element) => element.type === 'chart') as
		| ChartPptxElement
		| undefined;
	return chart!.chartData!;
}

/** The new chart saved through the neutral path and, separately, with the legacy part. */
async function saveBoth(test: Case): Promise<{ neutral: PptxChartData; legacy: PptxChartData }> {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	const slide = createSlide('Blank')
		.addChart(
			test.type,
			{
				series: SERIES.slice(0, test.seriesCount ?? 3),
				categories: ['Q1', 'Q2', 'Q3', 'Q4'],
				title: `${test.name} chart`,
				...test.input,
			},
			{ x: 50, y: 50, width: 500, height: 300 },
		)
		.build();
	const element = slide.elements.find((item) => item.type === 'chart') as ChartPptxElement;
	test.edit?.(element.chartData!);
	const chartData = structuredClone(element.chartData!);
	const created = createChartThroughNeutral(chartData);
	expect(created, 'created through the shared core').toBeDefined();
	data.slides.push(slide);
	const saved = await handler.save(data.slides);
	const zip = await JSZip.loadAsync(saved);
	expect(await zip.file('ppt/charts/chart1.xml')!.async('string')).toBe(builder.build(created));
	zip.file('ppt/charts/chart1.xml', builder.build(buildLegacyChartSpaceXml(chartData)));
	const legacyBytes = await zip.generateAsync({ type: 'arraybuffer' });
	return {
		neutral: await reloadChart(saved.buffer as ArrayBuffer),
		legacy: await reloadChart(legacyBytes),
	};
}

/** The fields both writers must agree on. */
function essentials(data: PptxChartData) {
	return {
		chartType: data.chartType,
		grouping: data.grouping,
		groupingStandard: data.groupingStandard,
		barDirection: data.barDirection,
		varyColors: data.varyColors,
		radarStyle: data.radarStyle,
		scatterStyle: data.scatterStyle,
		wireframe: data.wireframe,
		surfaceTopView: data.surfaceTopView,
		categories: data.categories,
		title: data.title,
		hasLegend: data.style?.hasLegend,
		legendPosition: data.style?.legendPosition,
		barGapWidth: data.barGapWidth,
		barOverlap: data.barOverlap,
		doughnutHoleSize: data.doughnutHoleSize,
		firstSliceAngle: data.firstSliceAngle,
		series: data.series.map((series) => ({
			name: series.name,
			values: series.values,
			xValues: series.xValues,
			bubbleSizes: series.bubbleSizes,
			...(data.chartType === 'stock' ? {} : { color: series.color }),
			marker: series.marker,
		})),
		axes: (data.axes ?? [])
			.map((axis) => ({
				axisType: axis.axisType,
				axisId: axis.axisId,
				crossAxisId: axis.crossAxisId,
				axPos: axis.axPos,
				deleted: axis.deleted ?? false,
			}))
			.sort((a, b) => (a.axisId ?? 0) - (b.axisId ?? 0)),
	};
}

describe('new chart parts written through the shared chart core', () => {
	it.each(CASES)('$name reloads as the legacy generator wrote it', async (test) => {
		const { neutral, legacy } = await saveBoth(test);
		expect(essentials(neutral)).toStrictEqual(essentials(legacy));
		expect(neutral.series.length).toBe(test.seriesCount ?? 3);
		expect(neutral.series[0]!.values).toStrictEqual([4, 5, 6, 7]);
	});
});
