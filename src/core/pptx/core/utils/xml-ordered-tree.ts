/**
 * Parses XML into the object-tree shape the runtime builder writes, keeping the document order of
 * interleaved siblings. fast-xml-parser groups same-tag siblings under one key, ordered by first
 * occurrence, so `<c:barChart/><c:lineChart/><c:barChart/>` (a combination chart) or
 * `<a:r/><a:br/><a:r/>` would be rebuilt with the two `c:barChart` (or `a:r`) elements together.
 * Where a parent's children interleave, each child gets its own `#pptx-order-N` key
 * (`orderedXmlKey`), which the runtime builder strips on output (`stripXmlOrderMarkers`). Parents
 * whose children are already grouped by tag keep the ordinary shape. The result has the shape the
 * object-tree writers build (attributes first, empty elements as `{}`), so code reading a written
 * tree sees what it would see from those writers.
 *
 * @module utils/xml-ordered-tree
 */
import { XMLParser, type X2jOptions } from 'fast-xml-parser';
import { orderedXmlKey, stripXmlOrderSuffix } from '../geometry/custom-geometry-command-order';
import type { XmlObject } from '../types';

type OrderedNode = Record<string, unknown>;

const tagOf = (node: OrderedNode) =>
	Object.keys(node).find((key) => key !== ':@' && key !== '#text');

const occurrence = (value: unknown, index: number): unknown =>
	Array.isArray(value) ? value[index] : index === 0 ? value : undefined;

/** Restores the order of `element`'s interleaved children from `children` (preserve-order form). */
function restoreOrder(children: readonly OrderedNode[], element: XmlObject): void {
	const counts = new Map<string, number>();
	const sequence: [string, number][] = [];
	for (const node of children) {
		const tag = tagOf(node);
		if (tag === undefined) continue;
		const index = counts.get(tag) ?? 0;
		counts.set(tag, index + 1);
		sequence.push([tag, index]);
		const child = occurrence(element[tag], index);
		if (child && typeof child === 'object' && Array.isArray(node[tag]))
			restoreOrder(node[tag] as OrderedNode[], child as XmlObject);
	}
	const interleaved = sequence.some(
		([tag, index], at) => index > 0 && sequence[at - 1]![0] !== tag,
	);
	if (!interleaved) return;
	const values = sequence.map(([tag, index]) => occurrence(element[tag], index));
	for (const tag of counts.keys()) delete element[tag];
	const rest = Object.entries(element);
	for (const [key] of rest) delete element[key];
	for (const [key, value] of rest) if (key.startsWith('@_')) element[key] = value;
	sequence.forEach(([tag], at) => {
		element[orderedXmlKey(tag, at)] = values[at] as XmlObject[string];
	});
	for (const [key, value] of rest) if (!key.startsWith('@_')) element[key] = value;
}

/**
 * The shape the object-tree writers build: attributes before children, and an empty element
 * that holds no text as `{}` rather than the parser's `''` (both are written `<x></x>`).
 */
function writerShape(element: XmlObject, textElements: ReadonlySet<string>): void {
	const entries = Object.entries(element);
	for (const [key] of entries) delete element[key];
	const shaped = (key: string, value: unknown): unknown => {
		if (Array.isArray(value)) return value.map((item) => shaped(key, item));
		if (value === '' && !textElements.has(stripXmlOrderSuffix(key))) return {};
		if (value && typeof value === 'object') writerShape(value as XmlObject, textElements);
		return value;
	};
	for (const attributes of [true, false])
		for (const [key, value] of entries)
			if (key.startsWith('@_') === attributes)
				element[key] =
					attributes || key === '#text' ? value : (shaped(key, value) as XmlObject[string]);
}

/**
 * `xml` parsed with `options` into the object-tree writers' shape, interleaved siblings kept in
 * document order. `textElements` are the elements whose empty content is text (`''`).
 */
export function parseXmlKeepingSiblingOrder(
	xml: string,
	options: Partial<X2jOptions>,
	textElements: ReadonlySet<string> = new Set(),
): XmlObject {
	const tree = new XMLParser(options).parse(xml) as XmlObject;
	const ordered = new XMLParser({ ...options, isArray: undefined, preserveOrder: true }).parse(
		xml,
	) as OrderedNode[];
	restoreOrder(ordered, tree);
	writerShape(tree, textElements);
	return tree;
}
