// Data label positions (`c:dLblPos`, ST_DLblPos, ECMA-376 Part 1, 21.2.3.13) each chart family
// accepts. The schema lets every `c:dLbls` and `c:dLbl` carry any of the nine values, but Office
// only offers the ones its Format Data Labels pane lists for the chart type: 2-D bars take the
// bar positions (stacked bars lose Outside End), 2-D lines, stock, scatter and bubble charts take
// the point positions, 2-D and 3-D pies and bars of pie take the pie positions, and area, radar,
// doughnut, surface and the 3-D bar and line charts take none. The edits refuse a position the
// family does not allow, a type change drops it, and the writer never emits it.
import type { ChartPlotGroup } from './model';
import type { ChartDataLabels } from './model-series';
import { CHART_GROUP_ELEMENTS } from './parse-plot';

/** ST_DLblPos. */
export type ChartLabelPosition =
	| 'bestFit'
	| 'b'
	| 'ctr'
	| 'inBase'
	| 'inEnd'
	| 'l'
	| 'outEnd'
	| 'r'
	| 't';

/** Every ST_DLblPos value. */
export const CHART_LABEL_POSITIONS: readonly ChartLabelPosition[] = [
	'bestFit',
	'b',
	'ctr',
	'inBase',
	'inEnd',
	'l',
	'outEnd',
	'r',
	't',
];

/** What decides a group's label positions. */
export type ChartLabelPositionFamily = Pick<ChartPlotGroup, 'kind' | 'is3D' | 'grouping'>;

const NONE: readonly ChartLabelPosition[] = [];
const BAR: readonly ChartLabelPosition[] = ['ctr', 'inEnd', 'inBase', 'outEnd'];
const STACKED_BAR: readonly ChartLabelPosition[] = ['ctr', 'inEnd', 'inBase'];
const POINT: readonly ChartLabelPosition[] = ['ctr', 'l', 'r', 't', 'b'];
const PIE: readonly ChartLabelPosition[] = ['ctr', 'inEnd', 'outEnd', 'bestFit'];

/** The label positions a chart group allows, in the order Office's pane lists them. */
export function chartLabelPositions(
	group: ChartLabelPositionFamily,
): readonly ChartLabelPosition[] {
	switch (group.kind) {
		case 'bar':
			if (group.is3D) return NONE;
			return group.grouping === 'stacked' || group.grouping === 'percentStacked'
				? STACKED_BAR
				: BAR;
		case 'line':
			return group.is3D ? NONE : POINT;
		case 'stock':
		case 'scatter':
		case 'bubble':
			return POINT;
		case 'pie':
		case 'ofPie':
			return PIE;
		default:
			return NONE;
	}
}

/**
 * The label positions of a chart type named by its group element (`barChart`) or without the
 * suffix (`bar`, `pie3D`), as the Format pane names types; none for an unknown name.
 */
export function chartLabelPositionsForType(
	type: string | undefined,
	grouping?: string,
): readonly ChartLabelPosition[] {
	if (!type) return NONE;
	const element = type.endsWith('Chart') ? type : `${type}Chart`;
	if (!Object.hasOwn(CHART_GROUP_ELEMENTS, element)) return NONE;
	const family = CHART_GROUP_ELEMENTS[element]!;
	return chartLabelPositions(grouping === undefined ? family : { ...family, grouping });
}

/** Whether `position` is an ST_DLblPos value. */
export const isChartLabelPosition = (position: string): position is ChartLabelPosition =>
	(CHART_LABEL_POSITIONS as readonly string[]).includes(position);

/** Whether a group allows `position`. */
export const isChartLabelPositionAllowed = (
	group: ChartLabelPositionFamily,
	position: string,
): boolean => (chartLabelPositions(group) as readonly string[]).includes(position);

/** Throws when `position` is not a label position `group` allows. */
export function assertChartLabelPosition(group: ChartLabelPositionFamily, position: string): void {
	if (!isChartLabelPosition(position))
		throw new RangeError(`Invalid chart data label position: ${position}`);
	if (!isChartLabelPositionAllowed(group, position))
		throw new RangeError(
			`A ${group.is3D ? '3-D ' : ''}${group.kind} chart does not allow data label position ${position}`,
		);
}

/** `labels` without the positions `allowed` leaves out; the same object when none is dropped. */
export function chartLabelsWithPositions(
	labels: ChartDataLabels,
	allowed: readonly string[],
): ChartDataLabels {
	const drop = (position: string | undefined) =>
		position !== undefined && !allowed.includes(position);
	if (!drop(labels.position) && !labels.labels.some((label) => drop(label.position))) return labels;
	const next = { ...labels, labels: labels.labels.map((label) => ({ ...label })) };
	for (const holder of [next, ...next.labels]) if (drop(holder.position)) delete holder.position;
	return next;
}

/** Removes the label positions (group, series and point labels) `group` does not allow. */
export function stripChartLabelPositions(group: ChartPlotGroup): void {
	const allowed = chartLabelPositions(group);
	if (group.dataLabels) group.dataLabels = chartLabelsWithPositions(group.dataLabels, allowed);
	for (const series of group.series)
		if (series.dataLabels) series.dataLabels = chartLabelsWithPositions(series.dataLabels, allowed);
}
