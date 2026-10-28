/**
 * The axes of a new classic chart created through the shared chart core
 * (`chart-neutral-create.ts`): the axes the legacy generator always wrote
 * (`chart-xml-generator.ts`), matched to the model's axes the way it matched
 * them (by axis id, else by type and order), with the generated ids assigned.
 * SDK-created axes carry no id (`setChartAxis` adds `{ axisType }` entries),
 * so the ids given here are what lets the save planner's axis family claim
 * their edits.
 *
 * Three lists come back in one order (the generated axes in the generator's
 * order, then any secondary axes a series is plotted on): the model's axes
 * with ids, positions and crossings filled in, what the minimal chart part
 * holds for each (the planner's "before"), and the neutral axes themselves.
 *
 * @module utils/chart-neutral-create-axes
 */
import type { ChartAxis, ChartAxisKind } from '../../../chart/index';
import type { PptxChartAxisFormatting, PptxChartData, PptxChartElementFormats } from '../types';
import type { ChartFamily } from './chart-xml-container-map';
import { GENERATED_CHART_AXIS_IDS } from './chart-xml-container-map';

type AxisType = PptxChartAxisFormatting['axisType'];
type AxisPosition = NonNullable<PptxChartAxisFormatting['axPos']>;

const KINDS: Readonly<Record<AxisType, ChartAxisKind>> = {
	catAx: 'cat',
	valAx: 'val',
	dateAx: 'date',
	serAx: 'ser',
};
const POSITIONS = new Set<string>(['b', 'l', 'r', 't']);
const AXIS_FORMAT_KEY = /^(axis|majorGridlines|minorGridlines):(\d+)$/u;

/** One axis the legacy generator writes: its type, id, crossing axis and position. */
interface AxisSlot {
	type: AxisType;
	id: number;
	cross: number;
	position: AxisPosition;
	/** Which axis of `type` the generator formats it from when no axis has its id. */
	typeIndex: number;
}

/** The generated axes, matched to the model's axes. */
export interface GeneratedChartAxes {
	/** The model's axes with ids, positions and crossings, in the part's axis order. */
	axes: PptxChartAxisFormatting[];
	/** What the minimal part holds for each of `axes`. */
	baseline: PptxChartAxisFormatting[];
	/** The neutral axes of the minimal part, in the same order. */
	neutral: ChartAxis[];
	/** The ids the chart group references (`c:axId`). */
	groupAxisIds: number[];
	/** `elementFormats` with axis-indexed keys moved to the part's axis order. */
	elementFormats?: PptxChartElementFormats;
}

/** A model axis as an entry of the part: `deleted: false` is the `c:delete val="0"` it holds. */
function ownAxis(axis: PptxChartAxisFormatting): PptxChartAxisFormatting {
	const own = structuredClone(axis);
	if (own.deleted === false) delete own.deleted;
	return own;
}

const matchesSlot = (axes: readonly PptxChartAxisFormatting[], slot: AxisSlot) =>
	axes.find((axis) => axis.axisId === slot.id) ??
	axes.filter((axis) => axis.axisType === slot.type)[slot.typeIndex];

/** The axes `buildLegacyChartSpaceXml` writes for `family` (none for the pie family). */
function axisSlots(chart: PptxChartData, family: ChartFamily): AxisSlot[] {
	if (family === 'pie' || family === 'doughnut' || family === 'ofPie') return [];
	const { cat, val, ser } = GENERATED_CHART_AXIS_IDS;
	if (family === 'scatter' || family === 'bubble')
		return [
			{ type: 'valAx', id: cat, cross: val, position: 'b', typeIndex: 0 },
			{ type: 'valAx', id: val, cross: cat, position: 'l', typeIndex: 1 },
		];
	const dateSlot: AxisSlot = { type: 'dateAx', id: cat, cross: val, position: 'b', typeIndex: 0 };
	const date = chart.dateCategories && matchesSlot(chart.axes ?? [], dateSlot);
	return [
		date ? dateSlot : { ...dateSlot, type: 'catAx' },
		{ type: 'valAx', id: val, cross: cat, position: 'l', typeIndex: 0 },
		...(chart.chartType === 'line3D' || family === 'surface'
			? [{ type: 'serAx', id: ser, cross: val, position: 'b', typeIndex: 0 } as const]
			: []),
	];
}

function neutralAxis(axis: PptxChartAxisFormatting): ChartAxis {
	return {
		kind: KINDS[axis.axisType],
		...(axis.axisId === undefined ? {} : { id: axis.axisId }),
		...(axis.crossAxisId === undefined ? {} : { crossAxisId: axis.crossAxisId }),
		...(axis.axPos === undefined ? {} : { position: axis.axPos }),
		scaling: { orientation: 'minMax' },
		deleted: false,
		majorGridlines: false,
		minorGridlines: false,
	};
}

/** The secondary axes a series is plotted on: its value axis and the axis that crosses it. */
function plottedExtras(
	chart: PptxChartData,
	extras: readonly PptxChartAxisFormatting[],
): Set<PptxChartAxisFormatting> {
	const used = new Set<PptxChartAxisFormatting>();
	for (const series of chart.series) {
		if (series.axisId === undefined) continue;
		const value = extras.find((axis) => axis.axisType === 'valAx' && axis.axisId === series.axisId);
		const cross =
			value?.crossAxisId !== undefined &&
			extras.find((axis) => axis !== value && axis.axisId === value.crossAxisId);
		if (value && cross) used.add(value).add(cross);
	}
	return used;
}

function movedFormats(
	formats: PptxChartElementFormats | undefined,
	moved: ReadonlyMap<number, number>,
): PptxChartElementFormats | undefined | false {
	if (!formats) return undefined;
	const out: PptxChartElementFormats = {};
	for (const [key, value] of Object.entries(formats)) {
		const match = AXIS_FORMAT_KEY.exec(key);
		if (!match) {
			out[key] = value;
			continue;
		}
		const index = moved.get(Number(match[2]));
		if (index === undefined) return false;
		out[`${match[1]}:${index}`] = value;
	}
	return out;
}

/**
 * The axes of the new part, or `undefined` when the model's axes cannot be matched to them
 * unambiguously (the caller then keeps the legacy generator). Model axes the generator never wrote
 * (a pie chart's, or a secondary pair no series is plotted on) are left out, as they always were.
 */
export function generatedChartAxes(
	chart: PptxChartData,
	family: ChartFamily,
): GeneratedChartAxes | undefined {
	const model = chart.axes ?? [];
	const slots = axisSlots(chart, family);
	const matches = slots.map((slot) => matchesSlot(model, slot));
	if (matches.some((axis, i) => axis !== undefined && axis.axisType !== slots[i]!.type))
		return undefined;
	const matched = matches.filter((axis) => axis !== undefined);
	if (new Set(matched).size !== matched.length) return undefined;
	const ids = slots.map((slot, i) => matches[i]?.axisId ?? slot.id);
	const idOf = (id: number) => ids[slots.findIndex((slot) => slot.id === id)]!;
	const extras = model.filter((axis) => !matched.includes(axis));
	const plotted = plottedExtras(chart, extras);
	const axes: PptxChartAxisFormatting[] = [];
	const baseline: PptxChartAxisFormatting[] = [];
	const moved = new Map<number, number>();
	slots.forEach((slot, i) => {
		const own = matches[i];
		const generated: PptxChartAxisFormatting = {
			axisType: slot.type,
			axisId: ids[i]!,
			crossAxisId: idOf(slot.cross),
			axPos: slot.position,
		};
		if (own) moved.set(model.indexOf(own), axes.length);
		baseline.push(generated);
		axes.push(
			own
				? {
						...ownAxis(own),
						axisId: generated.axisId!,
						axPos: own.axPos ?? slot.position,
						crossAxisId: own.crossAxisId ?? generated.crossAxisId!,
					}
				: generated,
		);
	});
	for (const axis of extras.filter((item) => plotted.has(item))) {
		moved.set(model.indexOf(axis), axes.length);
		const { axisType, axisId, crossAxisId, axPos } = axis;
		baseline.push({ axisType, axisId, crossAxisId, ...(axPos === undefined ? {} : { axPos }) });
		axes.push(ownAxis(axis));
	}
	const ownIds = axes.map((axis) => axis.axisId);
	if (
		new Set(ownIds).size !== ownIds.length ||
		axes.some((axis) => axis.axPos !== undefined && !POSITIONS.has(axis.axPos))
	)
		return undefined;
	const elementFormats = movedFormats(chart.elementFormats, moved);
	if (elementFormats === false) return undefined;
	return {
		axes,
		baseline,
		neutral: baseline.map(neutralAxis),
		groupAxisIds: ids,
		...(elementFormats ? { elementFormats } : {}),
	};
}
