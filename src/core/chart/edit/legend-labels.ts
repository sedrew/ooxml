// Legend and data-label edits. Legend: PowerPoint's `setChartLegend` semantics (a position shows a
// hidden legend), written the way Excel adds one (`c:legendPos`, `c:overlay val="0"`). Data labels:
// PowerPoint's `setChartDataLabels` semantics (a content flag or position shows the labels; showing
// labels that say nothing turns the value on), with Office's explicit switches on new labels. A
// position must be one the group's family allows (`label-positions.ts`).
import {
	assertChartLabelPosition,
	isChartLabelPosition,
	isChartLabelPositionAllowed,
} from '../label-positions';
import type { ChartSpace } from '../model';
import type { ChartDataLabels } from '../model-series';
import { assignOrDelete, chartSeriesEntryAt, chartSpaceSeries, editChartSpace } from './draft';

/** ST_LegendPos. */
export type ChartLegendPosition = 'b' | 'tr' | 'l' | 'r' | 't';

export interface ChartLegendEdit {
	visible?: boolean;
	position?: ChartLegendPosition;
	overlay?: boolean;
}

/** Shows, hides, places or overlays the legend. Hiding removes `c:legend` and its entries. */
export function setChartLegend(space: ChartSpace, edit: ChartLegendEdit): ChartSpace {
	return editChartSpace(space, (draft) => {
		if (edit.visible === false) {
			delete draft.legend;
			return;
		}
		if (edit.visible || edit.position !== undefined)
			draft.legend ??= { position: edit.position ?? 'r', overlay: false, entries: [] };
		if (!draft.legend) return;
		if (edit.position !== undefined) draft.legend.position = edit.position;
		if (edit.overlay !== undefined) draft.legend.overlay = edit.overlay;
	});
}

export interface ChartDataLabelsEdit {
	show?: boolean;
	/** Hide with c:delete while retaining authored switches and series overrides. */
	preserveHiddenContent?: boolean;
	showValue?: boolean;
	showCategoryName?: boolean;
	showSeriesName?: boolean;
	showPercent?: boolean;
	showBubbleSize?: boolean;
	showLegendKey?: boolean;
	/**
	 * `c:dLblPos` (`ctr`, `inEnd`, `outEnd`, `bestFit`...); `null` returns to the default. It must
	 * be a position the series' group allows; on the whole chart, at least one group must allow it,
	 * and only the groups that allow it take it.
	 */
	position?: string | null;
	/** `null` removes the separator. */
	separator?: string | null;
	/** A number format code not linked to the source; `null` removes it. */
	numberFormat?: string | null;
}

const CONTENT = [
	'showValue',
	'showCategoryName',
	'showSeriesName',
	'showPercent',
	'showBubbleSize',
] as const;
const SWITCHES = ['showLegendKey', ...CONTENT] as const;

/** New labels with every switch written, as Office writes them. */
const newLabels = (): ChartDataLabels => ({
	labels: [],
	showLegendKey: false,
	showValue: false,
	showCategoryName: false,
	showSeriesName: false,
	showPercent: false,
	showBubbleSize: false,
});

function applyLabels(current: ChartDataLabels | undefined, edit: ChartDataLabelsEdit) {
	const contentEdit =
		SWITCHES.some((key) => edit[key] !== undefined) ||
		edit.position !== undefined ||
		edit.separator !== undefined ||
		edit.numberFormat !== undefined;
	if (edit.show === false) {
		if (edit.preserveHiddenContent) return { ...(current ?? { labels: [] }), deleted: true };
		if (!current) return newLabels();
		for (const key of SWITCHES) current[key] = false;
		delete current.deleted;
		return current;
	}
	if (!edit.show && !contentEdit) return current;
	const labels = current ?? newLabels();
	delete labels.deleted;
	for (const key of SWITCHES) if (edit[key] !== undefined) labels[key] = edit[key];
	if (edit.show && edit.showValue === undefined && !CONTENT.some((key) => labels[key] === true))
		labels.showValue = true;
	if (edit.position !== undefined) assignOrDelete(labels, 'position', edit.position || undefined);
	if (edit.separator !== undefined)
		assignOrDelete(labels, 'separator', edit.separator ?? undefined);
	if (edit.numberFormat !== undefined)
		assignOrDelete(
			labels,
			'numberFormat',
			edit.numberFormat ? { formatCode: edit.numberFormat, sourceLinked: false } : undefined,
		);
	return labels;
}

function withoutPosition(edit: ChartDataLabelsEdit): ChartDataLabelsEdit {
	const rest = { ...edit };
	delete rest.position;
	return rest;
}

/**
 * Edits the data labels of the whole chart (every group's `c:dLbls`) or of one series. Hiding the
 * chart's labels also removes every series' own labels, as Office's Chart Elements box does; hiding
 * one series' labels writes switched-off labels on it so the group's labels do not show through.
 */
export function setChartDataLabels(
	space: ChartSpace,
	edit: ChartDataLabelsEdit,
	target: { series?: number } = {},
): ChartSpace {
	const position = edit.position || undefined;
	return editChartSpace(space, (draft) => {
		if (target.series !== undefined) {
			const { group, series } = chartSeriesEntryAt(draft, target.series);
			if (position !== undefined) assertChartLabelPosition(group, position);
			const next = applyLabels(series.dataLabels, edit);
			assignOrDelete(series, 'dataLabels', next);
			return;
		}
		const groups = draft.plotArea.groups.filter((group) => group.kind !== 'surface');
		if (position !== undefined) {
			if (!isChartLabelPosition(position))
				throw new RangeError(`Invalid chart data label position: ${position}`);
			if (!groups.some((group) => isChartLabelPositionAllowed(group, position)))
				throw new RangeError(`No chart group allows data label position ${position}`);
		}
		for (const group of groups) {
			if (edit.show === false && !edit.preserveHiddenContent && !group.dataLabels) continue;
			const own =
				position === undefined || isChartLabelPositionAllowed(group, position)
					? edit
					: withoutPosition(edit);
			assignOrDelete(group, 'dataLabels', applyLabels(group.dataLabels, own));
		}
		if (edit.show === false && !edit.preserveHiddenContent)
			for (const series of chartSpaceSeries(draft)) delete series.dataLabels;
	});
}
