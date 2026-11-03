/**
 * Pure element creation functions for the headless PPTX SDK.
 *
 * Each function creates a valid {@link PptxElement} object ready to be
 * pushed into a slide's `elements` array. These are framework-agnostic
 * data constructors with no XML or ZIP involvement.
 *
 * @module sdk/ElementFactory
 */

import { TRANSPARENT_PNG_DATA_URL } from '../../core/runtime/picture-svg-blip';
import { DEFAULT_POWERPOINT_TABLE_STYLE_ID } from '../../core/runtime/table-style-defaults';
import { svgToCustomGeometryPaths } from '../../geometry/custom-geometry';
import type { PptxChartData, PptxChartSeries, PptxChartType } from '../../types/chart';
import type {
	TextPptxElement,
	ShapePptxElement,
	ConnectorPptxElement,
	ImagePptxElement,
	TablePptxElement,
	ChartPptxElement,
	MediaPptxElement,
	GroupPptxElement,
	PptxElement,
} from '../../types/elements';
import type { PptxAction } from '../../types/actions';
import type { ShapeStyle } from '../../types/shape-style';
import type {
	PptxTableData,
	PptxTableRow,
	PptxTableCell,
	PptxTableCellStyle,
} from '../../types/table';
import type { TextStyle, TextSegment } from '../../types/text';
import { chartSeriesGradientFromInput } from './chart-gradient-input';
import { applyChartInputLayout } from './chart-layout-operations';
import { customGeometryFromInput } from './custom-path-input';
import { mapLinkToAction, mapLinkToRunStyle } from './link-input';
import { tableCellRunsFromSegments } from './table-cell-runs-input';
import { placeTableCells } from './table-merge-input';
import { elementStyleForSegments, mapTextBodyInput } from './text-body-input';
import {
	buildShapeStyle,
	connectorLineEndOverride,
	mapStrokeToShapeStyle,
} from './shape-style-input';
import type { ShapeStyleInputs } from './shape-style-input';
import type {
	TextOptions,
	TextSegmentInput,
	ShapeOptions,
	ImageOptions,
	TableInput,
	TableOptions,
	ChartInput,
	ChartOptions,
	ConnectorOptions,
	MediaOptions,
	GroupOptions,
	TextStyleInput,
	ShapeDefaultsInput,
	FillInput,
	LinkInput,
	TableCellInput,
	ElementPosition,
} from './types';

// ---------------------------------------------------------------------------
// ID generation
// ---------------------------------------------------------------------------

let idCounter = 0;

function generateId(prefix: string): string {
	idCounter += 1;
	return `${prefix}_${Date.now().toString(36)}_${idCounter}`;
}

/** Reset the ID counter (useful for tests). */
export function resetIdCounter(): void {
	idCounter = 0;
}

// ---------------------------------------------------------------------------
// Internal mapping helpers
// ---------------------------------------------------------------------------

/** The fill, stroke and effect inputs of a text box or shape, with `fill` resolved. */
function effectInputs(
	options: TextOptions | ShapeOptions | undefined,
	fill: ShapeStyleInputs['fill'],
): ShapeStyleInputs {
	return {
		fill,
		stroke: options?.stroke,
		shadow: options?.shadow,
		innerShadow: options?.innerShadow,
		glow: options?.glow,
		softEdge: options?.softEdge,
		reflection: options?.reflection,
	};
}

function mapTextStyleInput(opts?: Partial<TextStyleInput>): Partial<TextStyle> {
	if (!opts) {
		return {};
	}
	const ts: Partial<TextStyle> = {};
	if (opts.fontSize !== undefined) {
		ts.fontSize = opts.fontSize;
	}
	if (opts.fontFamily !== undefined) {
		ts.fontFamily = opts.fontFamily;
	}
	if (opts.bold !== undefined) {
		ts.bold = opts.bold;
	}
	if (opts.italic !== undefined) {
		ts.italic = opts.italic;
	}
	if (opts.underline !== undefined) {
		ts.underline = opts.underline;
	}
	if (opts.strikethrough !== undefined) {
		ts.strikethrough = opts.strikethrough;
	}
	if (opts.color !== undefined) {
		ts.color = opts.color;
	}
	if (opts.themeColorRef !== undefined) {
		ts.colorRef = opts.themeColorRef;
	}
	if (opts.alignment !== undefined) {
		ts.align = opts.alignment;
	}
	if (opts.verticalAlignment !== undefined) {
		ts.vAlign = opts.verticalAlignment;
	}
	if (opts.lineSpacing !== undefined) {
		ts.lineSpacing = opts.lineSpacing;
	}
	if (opts.spaceBefore !== undefined) {
		ts.paragraphSpacingBefore = opts.spaceBefore;
	}
	if (opts.spaceAfter !== undefined) {
		ts.paragraphSpacingAfter = opts.spaceAfter;
	}
	if (opts.characterSpacing !== undefined) {
		// `a:rPr/@spc` is in hundredths of a point; SDK lengths are px.
		ts.characterSpacing = Math.round(opts.characterSpacing * 75);
	}
	if (opts.link !== undefined) {
		Object.assign(ts, mapLinkToRunStyle(opts.link));
	}
	return ts;
}

function buildTextSegments(
	input: string | TextSegmentInput[],
	baseStyle?: Partial<TextStyleInput>,
): TextSegment[] {
	const base = mapTextStyleInput(baseStyle);
	if (typeof input === 'string') {
		const lines = input.split('\n');
		const segments: TextSegment[] = [];
		for (let i = 0; i < lines.length; i++) {
			segments.push({ text: lines[i], style: base as TextStyle });
			if (i < lines.length - 1) {
				segments.push({
					text: '\n',
					isParagraphBreak: true,
					style: base as TextStyle,
				});
			}
		}
		return segments;
	}
	return input.map((seg) => ({
		text: seg.text,
		style: { ...base, ...mapTextStyleInput(seg.style) } as TextStyle,
	}));
}

/**
 * `{ imageEffects: { lum } }` for a picture's brightness / contrast, or
 * nothing. `a:lum` is what PowerPoint reads; the model's top-level
 * `brightness` / `contrast` are the legacy `a:blip` attributes it ignores.
 */
function pictureLum(options: ImageOptions | undefined): Pick<ImagePptxElement, 'imageEffects'> {
	const { brightness, contrast } = options ?? {};
	if (brightness === undefined && contrast === undefined) {
		return {};
	}
	return {
		imageEffects: {
			lum: {
				...(brightness !== undefined ? { bright: brightness } : {}),
				...(contrast !== undefined ? { contrast } : {}),
			},
		},
	};
}

/** The element's flips (`a:xfrm/@flipH`, `@flipV`), only when set. */
function flipsOf(
	options: Partial<ElementPosition> | undefined,
): Pick<PptxElement, 'flipHorizontal' | 'flipVertical'> {
	return {
		...(options?.flipHorizontal ? { flipHorizontal: true } : {}),
		...(options?.flipVertical ? { flipVertical: true } : {}),
	};
}

/** `{ actionClick }` for an element link, or nothing. */
function withAction(link: LinkInput | undefined): { actionClick?: PptxAction } {
	const actionClick = mapLinkToAction(link);
	return actionClick ? { actionClick } : {};
}

/** The text of a shape's options: plain or rich, with the text body options. */
function applyShapeText(el: ShapePptxElement, options: ShapeOptions | undefined): void {
	const text = options?.text;
	if (!text || text.length === 0) {
		return;
	}
	const textSegments = buildTextSegments(text, options.textStyle);
	el.text = typeof text === 'string' ? text : text.map((s) => s.text).join('');
	el.textStyle = {
		...elementStyleForSegments(mapTextStyleInput(options.textStyle), textSegments),
		...mapTextBodyInput(options),
	} as TextStyle;
	el.textSegments = textSegments;
}

// ---------------------------------------------------------------------------
// Default positions
// ---------------------------------------------------------------------------

const DEFAULTS = {
	text: { x: 100, y: 100, width: 600, height: 50 },
	shape: { x: 200, y: 200, width: 300, height: 200 },
	image: { x: 100, y: 100, width: 400, height: 300 },
	table: { x: 50, y: 150, width: 860, height: 200 },
	chart: { x: 100, y: 150, width: 600, height: 400 },
	connector: { x: 100, y: 100, width: 200, height: 0 },
	media: { x: 100, y: 100, width: 480, height: 270 },
	group: { x: 0, y: 0, width: 600, height: 400 },
} as const;

function pos(
	type: keyof typeof DEFAULTS,
	opts?: Partial<{ x: number; y: number; width: number; height: number }>,
) {
	const d = DEFAULTS[type];
	return {
		x: opts?.x ?? d.x,
		y: opts?.y ?? d.y,
		width: opts?.width ?? d.width,
		height: opts?.height ?? d.height,
	};
}

// ---------------------------------------------------------------------------
// Element creation functions
// ---------------------------------------------------------------------------

/**
 * Create a text box element.
 *
 * @param text - Plain string or rich text segments.
 * @param options - Position, size, and text styling.
 * @returns A valid {@link TextPptxElement}.
 *
 * @example
 * ```ts
 * const el = createTextElement("Hello World", { fontSize: 36, bold: true });
 * ```
 */
export function createTextElement(
	text: string | TextSegmentInput[],
	options?: TextOptions,
): TextPptxElement {
	const p = pos('text', options);
	const plainText = typeof text === 'string' ? text : text.map((s) => s.text).join('');
	const textStyleBase: Partial<TextStyleInput> = {
		fontSize: options?.fontSize,
		fontFamily: options?.fontFamily,
		bold: options?.bold,
		italic: options?.italic,
		underline: options?.underline,
		strikethrough: options?.strikethrough,
		color: options?.color,
		alignment: options?.alignment,
		verticalAlignment: options?.verticalAlignment,
		lineSpacing: options?.lineSpacing,
	};

	const textSegments = buildTextSegments(text, textStyleBase);
	return {
		type: 'text',
		id: generateId('txt'),
		...p,
		rotation: options?.rotation,
		...flipsOf(options),
		opacity: options?.opacity,
		text: plainText,
		textStyle: {
			...elementStyleForSegments(mapTextStyleInput(textStyleBase), textSegments),
			...mapTextBodyInput(options),
		} as TextStyle,
		textSegments,
		shapeStyle: buildShapeStyle(effectInputs(options, options?.fill)),
		...withAction(options?.link),
	};
}

/**
 * Create a shape element with optional text overlay.
 *
 * @param shapeType - Preset geometry name (e.g. "rect", "ellipse", "roundRect").
 * @param options - Position, styling, and optional text.
 * @param defaults - What an omitted option falls back to (an omitted `fill`
 *   is {@link DEFAULT_SHAPE_FILL} unless `defaults.fill` says otherwise).
 * @returns A valid {@link ShapePptxElement}.
 *
 * @example
 * ```ts
 * const el = createShapeElement("roundRect", {
 *   fill: { type: "solid", color: "#4472C4" },
 *   text: "Click me",
 * });
 * ```
 */
/** The fill a new shape gets when neither its options nor the defaults give one. */
export const DEFAULT_SHAPE_FILL: FillInput = { type: 'solid', color: '#4472C4' };

export function createShapeElement(
	shapeType: string,
	options?: ShapeOptions,
	defaults?: ShapeDefaultsInput,
): ShapePptxElement {
	const p = pos('shape', options);
	const el: ShapePptxElement = {
		type: 'shape',
		id: generateId('shp'),
		...p,
		rotation: options?.rotation,
		...flipsOf(options),
		opacity: options?.opacity,
		shapeType,
		shapeAdjustments: options?.adjustments,
		shapeStyle: buildShapeStyle(
			effectInputs(options, options?.fill ?? defaults?.fill ?? DEFAULT_SHAPE_FILL),
		),
		...withAction(options?.link),
	};
	if (options?.paths && options.paths.length > 0) {
		Object.assign(el, customGeometryFromInput(options.paths, p.width, p.height));
	}
	applyShapeText(el, options);
	return el;
}

/**
 * Create a connector (line) element.
 *
 * @param options - Connector type, stroke, arrows, and connection endpoints.
 * @returns A valid {@link ConnectorPptxElement}.
 */
export function createConnectorElement(options?: ConnectorOptions): ConnectorPptxElement {
	const p = pos('connector', options);
	const connType =
		options?.type === 'bent'
			? 'bentConnector3'
			: options?.type === 'curved'
				? 'curvedConnector3'
				: 'straightConnector1';

	// The SDK's own connector defaults (black, 1 px) apply field by field, so a
	// stroke that sets only a dash or an arrow does not fall through to the
	// connector writer's UI defaults instead.
	const strokeInput = options?.stroke;
	const stroke = mapStrokeToShapeStyle({
		...strokeInput,
		color: strokeInput?.color ?? '#000000',
		width: strokeInput?.width ?? 1,
	});
	const style: ShapeStyle = {
		...stroke,
		...connectorLineEndOverride('Start', options?.startArrow),
		...connectorLineEndOverride('End', options?.endArrow),
	} as ShapeStyle;
	style.connectorStartArrow ??= 'none';
	style.connectorEndArrow ??= 'none';

	if (options?.from) {
		style.connectorStartConnection = {
			shapeId: options.from.elementId,
			connectionSiteIndex: options.from.site,
		};
	}
	if (options?.to) {
		style.connectorEndConnection = {
			shapeId: options.to.elementId,
			connectionSiteIndex: options.to.site,
		};
	}

	return {
		type: 'connector',
		id: generateId('cxn'),
		...p,
		rotation: options?.rotation,
		...flipsOf(options),
		shapeType: connType,
		shapeStyle: style,
	};
}

/**
 * Create an image element.
 *
 * @param source - Data URL (`data:image/...;base64,...`) or archive path.
 * @param options - Position, alt text, and crop settings.
 * @returns A valid {@link ImagePptxElement}.
 */
export function createImageElement(source: string, options?: ImageOptions): ImagePptxElement {
	const p = pos('image', options);
	if (/^data:image\/svg\+xml[;,]/iu.test(source)) {
		// The Office form of an SVG picture: a raster in the blip, the SVG in its
		// `asvg:svgBlip` extension (written on save). Renderers prefer `svgData`.
		const svgPicture = createImageElement(options?.svgFallback ?? TRANSPARENT_PNG_DATA_URL, {
			...options,
			svgFallback: undefined,
		});
		svgPicture.svgData = source;
		return svgPicture;
	}
	const isDataUrl = source.startsWith('data:');
	return {
		type: 'image',
		id: generateId('img'),
		...p,
		rotation: options?.rotation,
		...flipsOf(options),
		opacity: options?.opacity,
		imagePath: isDataUrl ? undefined : source,
		imageData: isDataUrl ? source : undefined,
		altText: options?.altText,
		cropLeft: options?.cropLeft,
		cropTop: options?.cropTop,
		cropRight: options?.cropRight,
		cropBottom: options?.cropBottom,
		...pictureLum(options),
		...withAction(options?.link),
	};
}

/** A table cell from its input: plain text with the cell style, or rich runs. */
function createTableCell(cellInput: TableCellInput): PptxTableCell {
	if (cellInput.runs && cellInput.runs.length > 0) {
		return createRichTableCell(cellInput);
	}
	return {
		text: cellInput.text ?? '',
		gridSpan: cellInput.gridSpan,
		rowSpan: cellInput.rowSpan,
		style: cellInput.style
			? {
					fontSize: cellInput.style.fontSize,
					bold: cellInput.style.bold,
					italic: cellInput.style.italic,
					color: cellInput.style.color,
					align: cellInput.style.alignment,
				}
			: undefined,
	};
}

/**
 * A cell with rich text: the runs become `textSegments` (written as given)
 * and `textRuns` (what the table renderers draw). The cell style keeps only
 * what is not run formatting, so the save does not stamp one run's format
 * over the others.
 */
function createRichTableCell(cellInput: TableCellInput): PptxTableCell {
	const { fontSize, ...rest } = cellInput.style ?? {};
	// Cell `style.fontSize` is points; runs, like all text segments, take px.
	const base: Partial<TextStyleInput> = {
		...rest,
		...(fontSize !== undefined ? { fontSize: (fontSize * 96) / 72 } : {}),
	};
	const textSegments = buildTextSegments(cellInput.runs ?? [], base);
	const style: PptxTableCellStyle = {};
	if (cellInput.style?.alignment !== undefined) {
		style.align = cellInput.style.alignment;
	}
	if (cellInput.style?.verticalAlignment !== undefined) {
		style.vAlign = cellInput.style.verticalAlignment;
	}
	return {
		text: textSegments.map((segment) => segment.text).join(''),
		textSegments,
		textRuns: tableCellRunsFromSegments(textSegments),
		gridSpan: cellInput.gridSpan,
		rowSpan: cellInput.rowSpan,
		...(Object.keys(style).length > 0 ? { style } : {}),
	};
}

/**
 * Create a table element.
 *
 * @param input - Table rows, columns, and styling options.
 * @param options - Position overrides.
 * @returns A valid {@link TablePptxElement}.
 *
 * @example
 * ```ts
 * const el = createTableElement({
 *   rows: [
 *     { cells: [{ text: "Name" }, { text: "Score" }] },
 *     { cells: [{ text: "Alice" }, { text: "95" }] },
 *   ],
 *   firstRow: true,
 *   bandRows: true,
 * });
 * ```
 */
export function createTableElement(input: TableInput, options?: TableOptions): TablePptxElement {
	const grid = input.fillMergedCells ? placeTableCells(input) : undefined;
	const numCols = grid?.columnCount ?? Math.max(...input.rows.map((r) => r.cells.length), 1);
	const rowHeight = input.rows.length > 0 ? Math.max(30, Math.floor(200 / input.rows.length)) : 30;
	const totalHeight = options?.height ?? Math.max(100, input.rows.length * rowHeight);
	const p = pos('table', { ...options, height: totalHeight });

	// Normalize column widths to proportions summing to 1. The save gives the
	// grid the frame's width, so absolute widths that add up to it keep their
	// sizes.
	let colWidths: number[];
	if (input.columnWidths && input.columnWidths.length === numCols) {
		const sum = input.columnWidths.reduce((a, b) => a + b, 0);
		colWidths = input.columnWidths.map((w) => w / sum);
	} else {
		colWidths = Array(numCols).fill(1 / numCols);
	}

	const rows: PptxTableRow[] = input.rows.map((rowInput, ri) => ({
		height: rowInput.height ?? rowHeight,
		cells: grid
			? grid.rows[ri].map((slot) =>
					slot.cell
						? createTableCell(slot.cell)
						: {
								text: '',
								...(slot.hMerge ? { hMerge: true } : {}),
								...(slot.vMerge ? { vMerge: true } : {}),
							},
				)
			: rowInput.cells.map(createTableCell),
	}));

	const tableData: PptxTableData = {
		rows,
		columnWidths: colWidths,
		bandedRows: input.bandRows,
		bandedColumns: input.bandColumns,
		firstRowHeader: input.firstRow,
		lastRow: input.lastRow,
		firstCol: input.firstCol,
		lastCol: input.lastCol,
		// Match PowerPoint's "Insert > Table": a new table gets Medium Style 2 -
		// Accent 1 unless the caller picked a style. This is decided at
		// creation time so the save pipeline never has to invent a style for
		// loaded tables that legitimately have none.
		// `style: 'none'` (or '') opts out, so cell fills are not painted over by
		// the theme banding.
		tableStyleId:
			input.style === 'none' ? undefined : (input.style ?? DEFAULT_POWERPOINT_TABLE_STYLE_ID),
	};

	return {
		type: 'table',
		id: generateId('tbl'),
		...p,
		tableData,
	};
}

/**
 * Create a chart element.
 *
 * @param chartType - One of the supported chart type discriminators.
 * @param input - Series data, categories, title, legend options.
 * @param options - Position overrides.
 * @returns A valid {@link ChartPptxElement}.
 *
 * @example
 * ```ts
 * const el = createChartElement("bar", {
 *   series: [{ name: "Q1", values: [45, 62, 38] }],
 *   categories: ["A", "B", "C"],
 *   title: "Sales",
 * });
 * ```
 */
export function createChartElement(
	chartType: PptxChartType,
	input: ChartInput,
	options?: ChartOptions,
): ChartPptxElement {
	const p = pos('chart', options);

	const series: PptxChartSeries[] = input.series.map((s, index) => ({
		name: s.name,
		values: s.values,
		color: s.color,
		...chartSeriesGradientFromInput(chartType, s.gradientFill, index),
		...(s.boxWhiskerOptions ? { boxWhiskerOptions: { ...s.boxWhiskerOptions } } : {}),
		...(s.histogramOptions ? { histogramOptions: { ...s.histogramOptions } } : {}),
		...(s.waterfallOptions
			? {
					waterfallOptions: {
						...s.waterfallOptions,
						...(s.waterfallOptions.subtotalIndices
							? { subtotalIndices: [...s.waterfallOptions.subtotalIndices] }
							: {}),
					},
				}
			: {}),
		...(s.regionMapOptions
			? {
					regionMapOptions: {
						...s.regionMapOptions,
						...(s.regionMapOptions.entityIds
							? { entityIds: [...s.regionMapOptions.entityIds] }
							: {}),
					},
				}
			: {}),
		...(s.treemapOptions ? { treemapOptions: { ...s.treemapOptions } } : {}),
	}));

	const chartData: PptxChartData = {
		chartType,
		categories: input.categories,
		categoryLevels: input.categoryLevels?.map((level) => [...level]),
		series,
		title: input.title,
		grouping: input.grouping,
		...(input.barDirection !== undefined ? { barDirection: input.barDirection } : {}),
		style: {
			hasLegend: input.hasLegend ?? true,
			legendPosition: input.legendPosition,
		},
	};

	const element: ChartPptxElement = {
		type: 'chart',
		id: generateId('cht'),
		...p,
		chartData,
	};
	applyChartInputLayout(element, input);
	return element;
}

/**
 * Create a media element (audio or video).
 *
 * @param mediaType - "video" or "audio".
 * @param source - Data URL or archive path for the media file.
 * @param options - Playback options and position.
 * @returns A valid {@link MediaPptxElement}.
 */
export function createMediaElement(
	mediaType: 'video' | 'audio',
	source: string,
	options?: MediaOptions,
): MediaPptxElement {
	const p = pos('media', options);
	const isDataUrl = source.startsWith('data:');
	return {
		type: 'media',
		id: generateId('med'),
		...p,
		rotation: options?.rotation,
		...flipsOf(options),
		mediaType,
		mediaPath: isDataUrl ? undefined : source,
		mediaData: isDataUrl ? source : undefined,
		autoPlay: options?.autoPlay,
		loop: options?.loop,
		volume: options?.volume,
		trimStartMs: options?.trimStartMs,
		trimEndMs: options?.trimEndMs,
		posterFrameData: options?.posterFrame,
	};
}

/**
 * Create a group element containing child elements.
 *
 * @param children - Array of child elements.
 * @param options - Position overrides for the group container.
 * @returns A valid {@link GroupPptxElement}.
 */
export function createGroupElement(
	children: PptxElement[],
	options?: GroupOptions,
): GroupPptxElement {
	const p = pos('group', options);
	return {
		type: 'group',
		id: generateId('grp'),
		...p,
		rotation: options?.rotation,
		...flipsOf(options),
		children,
	};
}

/**
 * Create a freeform shape element from SVG path data.
 *
 * Uses a custom geometry (a:custGeom) shape with the provided path data.
 * The path is parsed into structured {@link CustomGeometryPath} segments
 * for round-tripping through OOXML serialization.
 *
 * @param pathData - An SVG path data string (e.g. `"M 0 0 L 100 50 L 50 100 Z"`).
 * @param options - Optional position, styling, and size overrides.
 * @returns A valid {@link ShapePptxElement} with custom geometry.
 *
 * @example
 * ```ts
 * const el = createFreeformElement("M 0 0 C 33 0 66 100 100 100", {
 *   stroke: { color: "#FF0000", width: 2 },
 * });
 * ```
 */
export function createFreeformElement(pathData: string, options?: ShapeOptions): ShapePptxElement {
	const p = pos('shape', options);
	const pathWidth = options?.width ?? p.width;
	const pathHeight = options?.height ?? p.height;
	const customGeometryPaths = svgToCustomGeometryPaths(pathData, pathWidth, pathHeight);

	const el: ShapePptxElement = {
		type: 'shape',
		id: generateId('frm'),
		...p,
		rotation: options?.rotation,
		...flipsOf(options),
		opacity: options?.opacity,
		shapeType: 'custom',
		pathData,
		pathWidth,
		pathHeight,
		customGeometryPaths,
		shapeStyle: buildShapeStyle({
			...effectInputs(options, options?.fill ?? { type: 'none' }),
			stroke: options?.stroke ?? { color: '#000000', width: 2 },
		}),
		...withAction(options?.link),
	};
	applyShapeText(el, options);
	return el;
}
