/**
 * Creates the chart part of a new classic chart (SDK `addChart`, `createChartElement`,
 * `ChartBuilder`, Insert Chart) through the shared chart core, as extended charts already are
 * (`chart-ex-neutral-create.ts`). The minimal part the legacy generator would write for the
 * model's structure is built in the neutral model (`chart-neutral-create-space.ts`), a baseline
 * `PptxChartData` describes what that part holds, and the loaded-chart save planner
 * (`planNeutralChartSave`) turns every other field of the model into `chart/edit` operations,
 * which `writeChartSpace` then writes. The data stays literal: no formula, no workbook.
 *
 * Anything the shared core cannot hold yet returns `undefined` and the caller keeps the legacy
 * generator (`buildLegacyChartSpaceXml`): a type it does not create, a field no planner family
 * claims, an edit the shared operation rejects, a reference the edits introduced, or a part the
 * neutral parser reports content it would lose in. `createNeutralChartSpace` names the reason,
 * which a chart asking for an embedded workbook reports (`chart-neutral-create-workbook.ts`).
 *
 * @module utils/chart-neutral-create
 */
import { chartIssuesLostOnWrite, parseChartSpace, writeChartSpace } from '../../../chart/index';
import type { ChartSpace } from '../../../chart/index';
import type {
	PptxChartAxisFormatting,
	PptxChartData,
	PptxChartSeries,
	PptxChartStyle,
	XmlObject,
} from '../types';
import { generatedChartAxes } from './chart-neutral-create-axes';
import { minimalChartSpace } from './chart-neutral-create-space';
import { same } from './chart-neutral-save-common';
import { planNeutralChartSave } from './chart-neutral-save-plan';
import { resolveChartContainerType } from './chart-xml-container-map';
import { parseXmlKeepingSiblingOrder } from './xml-ordered-tree';

/** The chart types created here (a combination chart starts as the generator's bar chart). */
const CREATED = new Set<PptxChartData['chartType']>([
	'bar',
	'bar3D',
	'line',
	'line3D',
	'area',
	'area3D',
	'pie',
	'pie3D',
	'doughnut',
	'ofPie',
	'scatter',
	'bubble',
	'radar',
	'stock',
	'surface',
	'combo',
]);

/**
 * Chart fields the minimal part already holds, or that the chart part written here never carried
 * (package parts, session state and fields the legacy generator never wrote): the baseline keeps
 * them, so the planner leaves them alone. Every other field is the planner's to claim.
 */
const KEPT_FIELDS = [
	'title',
	'dateCategories',
	'grouping',
	'groupingStandard',
	'varyColors',
	'barDirection',
	'barShape',
	'radarStyle',
	'wireframe',
	'surfaceTopView',
	'scatterStyle',
	'barGapWidth',
	'barOverlap',
	'firstSliceAngle',
	'doughnutHoleSize',
	'gapDepth',
	'ofPieOptions',
	'bubbleOptions',
	'date1904',
	'titleTextEditable',
	'dataLabelTextEditable',
	'dataLabelSourceShape',
	'dataLabelTextOnly',
	'titleTextOnly',
	'titleTextOnlyStyles',
	'filteredSeries',
	'filteredSeriesTitle',
	'filteredCategoryTitle',
	'chartPartPath',
	'chartRelationshipId',
	'bandFmts',
	'externalData',
	'embeddedWorkbookData',
	'embedWorkbook',
	'colorPalette',
	'themeAccentColors',
	'colorMethod',
	'colorStylePartPath',
	'colorStyleOriginalPalette',
	'colorStyleOriginalMethod',
	'printSettings',
	'userShapesXml',
	'userShapes',
	'pivotFormats',
	'clrMapOvr',
	'chartStyleDefinition',
] as const satisfies readonly (keyof PptxChartData)[];

/** Style fields the minimal part holds (title presence, the legend) or that are only derived. */
const KEPT_STYLE = [
	'hasLegend',
	'legendPosition',
	'hasTitle',
	'hasGridlines',
] as const satisfies readonly (keyof PptxChartStyle)[];

/** Series fields the minimal part holds, or that only extended charts and the session use. */
const KEPT_SERIES = [
	'name',
	'idx',
	'values',
	'blanks',
	'numberFormat',
	'boxWhiskerOptions',
	'histogramOptions',
	'waterfallOptions',
	'regionMapOptions',
	'treemapOptions',
	'picture',
	'impliedPicture',
	'uniqueId',
] as const satisfies readonly (keyof PptxChartSeries)[];

function pick<T extends object>(source: T, keys: readonly (keyof T)[]): Partial<T> {
	const out: Partial<T> = {};
	for (const key of keys)
		if (source[key] !== undefined) out[key] = structuredClone(source[key]) as T[keyof T];
	return out;
}

/** What the minimal part holds, as the planner's "before". */
function baselineOf(
	full: PptxChartData,
	axes: PptxChartAxisFormatting[] | undefined,
): PptxChartData {
	const style = full.style && pick(full.style, KEPT_STYLE);
	// One category level is the flat categories the part already holds (extended charts list it).
	const levels = full.categoryLevels;
	const flatLevels = levels && levels.length <= 1 && same(levels[0] ?? [], full.categories);
	return {
		...pick(full, KEPT_FIELDS),
		...(flatLevels ? { categoryLevels: structuredClone(levels) } : {}),
		chartType: full.chartType,
		categories: [...full.categories],
		series: full.series.map((series) => pick(series, KEPT_SERIES) as PptxChartSeries),
		...(style && Object.keys(style).length ? { style } : {}),
		...(axes ? { axes } : {}),
	};
}

/** Whether an edit left a cell reference (`c:f`) or a workbook link the new part cannot back. */
function referencesData(space: ChartSpace): boolean {
	if (space.externalDataRelId !== undefined) return true;
	const visit = (value: unknown): boolean => {
		if (Array.isArray(value)) return value.some(visit);
		if (!value || typeof value !== 'object') return false;
		const node = value as Record<string, unknown>;
		if (typeof node['kind'] === 'string' && node['kind'].endsWith('Ref')) return true;
		return Object.values(node).some(visit);
	};
	return visit(space.plotArea.groups);
}

/** Chart part elements whose content is text, kept as strings in the object tree. */
const TEXT_ELEMENTS = new Set(['c:v', 'c:f', 'c:formatCode', 'c:separator', 'c:name', 'a:t']);

/** The written part as the object tree the runtime builder writes back byte for byte. */
const chartSpaceTree = (xml: string): XmlObject =>
	parseXmlKeepingSiblingOrder(
		xml,
		{
			ignoreAttributes: false,
			parseTagValue: false,
			trimValues: false,
			isArray: (name) => name === 'c:ser' || name === 'c:pt',
		},
		TEXT_ELEMENTS,
	);

/** Hex series colours upper-cased, as the generator wrote them (`srgbClr/@val`). */
function upperCaseColors(chart: PptxChartData): void {
	for (const series of chart.series)
		if (series.color && /^#?[\da-f]{6}$/iu.test(series.color))
			series.color = series.color.toUpperCase();
}

/** The neutral part of a new classic chart, or why the shared chart core cannot write it. */
export type NeutralChartCreation = { space: ChartSpace; xml: string } | { reason: string };

/**
 * The `c:chartSpace` tree of a new classic chart written through the shared chart core, or
 * `undefined` when the legacy generator must write it.
 */
export function createChartThroughNeutral(chart: PptxChartData): XmlObject | undefined {
	const created = createNeutralChartSpace(chart);
	return 'xml' in created ? chartSpaceTree(created.xml) : undefined;
}

/**
 * The neutral chart part of a new classic chart with its literal data, written and checked, or
 * the reason the legacy generator has to write it instead.
 */
export function createNeutralChartSpace(chart: PptxChartData): NeutralChartCreation {
	try {
		return createThroughNeutral(chart);
	} catch (error) {
		// An edit the shared operation rejects (a combination the core cannot split, a property a
		// family does not allow) keeps the legacy generator, which writes or reports it as before.
		const message = error instanceof Error ? error.message : String(error);
		return { reason: `the shared chart core rejected an edit (${message})` };
	}
}

function createThroughNeutral(chart: PptxChartData): NeutralChartCreation {
	if (!CREATED.has(chart.chartType))
		return { reason: `the shared chart core does not create "${chart.chartType}" charts` };
	if (chart.chartType === 'stock' && ![3, 4].includes(chart.series.length))
		return { reason: 'a stock chart needs 3 or 4 series' };
	const { family, tag } = resolveChartContainerType(chart.chartType);
	const element =
		family === 'surface' && chart.surfaceTopView === false
			? 'surface3DChart'
			: tag.replace(/^c:/u, '');
	const axes = generatedChartAxes(chart, family);
	if (!axes) return { reason: 'its axes cannot be written by the shared chart core' };
	const full = structuredClone(chart);
	upperCaseColors(full);
	const listed = chart.axes !== undefined || axes.axes.length > 0;
	if (listed) full.axes = structuredClone(axes.axes);
	if (axes.elementFormats) full.elementFormats = axes.elementFormats;
	const plan = planNeutralChartSave(baselineOf(full, listed ? axes.baseline : undefined), full);
	if (!plan)
		return { reason: 'a chart field has no shared chart edit yet (a pivot source, for example)' };
	let space = minimalChartSpace(full, family, element, axes);
	for (const edit of plan.edits) space = edit(space);
	if (referencesData(space)) return { reason: 'an edit introduced a cell reference' };
	const xml = writeChartSpace(space);
	if (chartIssuesLostOnWrite(parseChartSpace(xml).issues).length > 0)
		return { reason: 'the written chart part would lose content' };
	return { space, xml };
}
