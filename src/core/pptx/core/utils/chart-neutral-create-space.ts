/**
 * The minimal neutral chart part of a new classic chart (`chart-neutral-create.ts`): what the
 * legacy generator (`chart-xml-generator.ts`) writes for the model's structure and nothing more.
 * One chart group with the generator's container settings and defaults (gap width 150, doughnut
 * hole 50, varied colours on the pie family), its axes (`chart-neutral-create-axes.ts`), literal
 * series data (`c:tx/c:v` names, `c:strLit` or `c:numLit` categories, `c:numLit` values, no
 * formula and no workbook), the title, the legend at the right and the generator's chrome. Every
 * other field reaches the part through the save planner's edit operations.
 *
 * @module utils/chart-neutral-create-space
 */
import {
	categorySource,
	chartTextBodyFromXml,
	numberSource,
	type ChartAxis,
	type ChartDataSource,
	type ChartPlotGroup,
	type ChartSpace,
	type ChartSpaceSeries,
	type ChartTitle,
} from '../../../chart/index';
import { CHART_GROUP_ELEMENTS } from '../../../chart/index';
import type { PptxChartData, PptxChartSeries } from '../types';
import { generatedChartGroupOptions } from './chart-group-options';
import { chartPercentUnionValue } from './chart-percent-union-value';
import { encodeXmlTextValue } from './xml-entities';
import type { ChartFamily } from './chart-xml-container-map';

/** A literal number source; blanks (`null`) leave their point out, the count keeps them. */
const literalNumbers = (values: readonly (number | null)[], formatCode?: string) => {
	const source = numberSource(values, undefined);
	if (formatCode !== undefined) source.cache!.formatCode = formatCode;
	return source;
};

function seriesData(
	chart: PptxChartData,
	family: ChartFamily,
	series: PptxChartSeries,
): Partial<ChartSpaceSeries> {
	const values = series.values.map((value, index) => (series.blanks?.[index] ? null : value));
	if (family === 'scatter' || family === 'bubble') {
		// The generator's X values: each category as a number, else its 1-based position.
		const xs = chart.categories.map((category, index) => {
			const number = Number.parseFloat(category);
			return Number.isFinite(number) ? number : index + 1;
		});
		return {
			xValues: literalNumbers(xs),
			yValues: literalNumbers(values),
			...(family === 'bubble' ? { bubbleSizes: literalNumbers(values.map(() => 1)) } : {}),
		};
	}
	const dates = chart.dateCategories;
	const categories: ChartDataSource = dates
		? literalNumbers(dates.values, dates.formatCode ?? 'General')
		: categorySource(chart.categories, undefined);
	return { categories, values: literalNumbers(values) };
}

function neutralSeries(
	chart: PptxChartData,
	family: ChartFamily,
	series: PptxChartSeries,
	index: number,
): ChartSpaceSeries {
	return {
		index,
		order: index,
		tx: { value: series.name, text: series.name },
		dataPoints: [],
		...seriesData(chart, family, series),
	};
}

/** The container settings the generator writes for `family` (`buildChartTypeContainer`). */
function familySettings(chart: PptxChartData, family: ChartFamily): Partial<ChartPlotGroup> {
	const vary = (value: boolean) => ({ varyColors: chart.varyColors ?? value });
	switch (family) {
		case 'bar': {
			const grouping = chart.grouping ?? 'clustered';
			return {
				barDirection: chart.barDirection === 'bar' ? 'bar' : 'col',
				grouping: chart.groupingStandard && grouping === 'clustered' ? 'standard' : grouping,
				...vary(false),
				...(chart.chartType === 'bar3D' && chart.barShape ? { shape: chart.barShape } : {}),
			};
		}
		case 'line':
		case 'area':
			return { grouping: chart.grouping ?? 'standard', ...vary(false) };
		case 'radar':
			return { radarStyle: chart.radarStyle ?? 'marker', ...vary(false) };
		case 'scatter':
			return { scatterStyle: chart.scatterStyle ?? 'lineMarker', ...vary(false) };
		case 'ofPie': {
			const options = chart.ofPieOptions;
			return {
				ofPieType: options?.ofPieType ?? 'pie',
				...vary(true),
				...(options?.splitType ? { splitType: options.splitType } : {}),
				...(options?.splitPos !== undefined ? { splitPosition: options.splitPos } : {}),
				...(options?.custSplit ? { customSplit: [...options.custSplit] } : {}),
				...(options?.secondPieSize !== undefined ? { secondPieSize: options.secondPieSize } : {}),
				...(options?.serLines ? { seriesLines: true } : {}),
			};
		}
		case 'stock':
			// Stock containers carry neither grouping nor varyColors; high-low lines join the prices.
			return { hiLowLines: true };
		case 'surface':
			return { wireframe: chart.wireframe !== false };
		case 'bubble': {
			const options = chart.bubbleOptions;
			const scale = options?.bubbleScale;
			return {
				...vary(false),
				...(options?.bubble3D !== undefined ? { bubble3D: options.bubble3D } : {}),
				...(scale !== undefined
					? {
							bubbleScale: Number(
								chartPercentUnionValue(scale, { name: 'bubbleScale', min: 0, max: 300 }),
							),
						}
					: {}),
				...(options?.showNegativeBubbles !== undefined
					? { showNegativeBubbles: options.showNegativeBubbles }
					: {}),
				...(options?.sizeRepresents ? { sizeRepresents: options.sizeRepresents } : {}),
			};
		}
		default:
			return vary(true);
	}
}

/** The generator's one-run title, kept as its source so the title edits work on it. */
function generatedTitle(text: string): ChartTitle {
	const rich = chartTextBodyFromXml(
		`<a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${encodeXmlTextValue(text)}</a:t></a:r></a:p>`,
	);
	return { tx: { rich, text: rich.text }, text: rich.text, overlay: false };
}

const GAP_DEPTH = new Set(['bar3DChart', 'area3DChart', 'line3DChart']);
const OPTION_FIELDS = {
	gapWidth: 'gapWidth',
	overlap: 'overlap',
	firstSliceAng: 'firstSliceAngle',
	holeSize: 'holeSize',
} as const;

/** The minimal chart part for `chart`, drawn as the `element` group with `axes`. */
export function minimalChartSpace(
	chart: PptxChartData,
	family: ChartFamily,
	element: string,
	axes: { neutral: ChartAxis[]; groupAxisIds: number[] },
): ChartSpace {
	const shape = CHART_GROUP_ELEMENTS[element];
	if (!shape) throw new RangeError(`No chart group element ${element}`);
	const group: ChartPlotGroup = {
		kind: shape.kind,
		element,
		is3D: shape.is3D,
		series: chart.series.map((series, index) => neutralSeries(chart, family, series, index)),
		axisIds: [...axes.groupAxisIds],
		...familySettings(chart, family),
	};
	for (const [option, value] of generatedChartGroupOptions(element, chart))
		group[OPTION_FIELDS[option]] = Number(value);
	if (GAP_DEPTH.has(element) && chart.gapDepth !== undefined) group.gapDepth = chart.gapDepth;
	const space: ChartSpace = {
		...(chart.date1904 !== undefined ? { date1904: chart.date1904 } : {}),
		...(chart.title ? { title: generatedTitle(chart.title) } : {}),
		autoTitleDeleted: !chart.title,
		plotArea: { layout: {}, groups: [group], axes: axes.neutral },
		plotVisibleOnly: true,
		displayBlanksAs: 'gap',
	};
	if (chart.style?.hasLegend)
		space.legend = {
			position: chart.style.legendPosition ?? 'r',
			overlay: false,
			entries: [],
		};
	return space;
}
