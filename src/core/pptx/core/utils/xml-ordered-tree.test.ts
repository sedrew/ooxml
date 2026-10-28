import { describe, expect, it } from 'vitest';

import { PptxRuntimeDependencyFactory } from '../core/factories/PptxRuntimeDependencyFactory';
import { parseXmlKeepingSiblingOrder } from './xml-ordered-tree';

const OPTIONS = { ignoreAttributes: false, parseTagValue: false, trimValues: false };
const builder = new PptxRuntimeDependencyFactory().createBuilder();

describe('parseXmlKeepingSiblingOrder', () => {
	it('rebuilds interleaved siblings in document order', () => {
		const xml =
			'<c:plotArea><c:barChart><c:v>1</c:v></c:barChart><c:lineChart/><c:barChart><c:v>2</c:v></c:barChart><c:catAx/></c:plotArea>';
		expect(builder.build(parseXmlKeepingSiblingOrder(xml, OPTIONS, new Set(['c:v'])))).toBe(
			'<c:plotArea><c:barChart><c:v>1</c:v></c:barChart><c:lineChart></c:lineChart><c:barChart><c:v>2</c:v></c:barChart><c:catAx></c:catAx></c:plotArea>',
		);
	});

	it('keeps runs, breaks and fields of a paragraph in order', () => {
		const xml = '<a:p><a:r><a:t>A</a:t></a:r><a:br/><a:r><a:t> B</a:t></a:r></a:p>';
		expect(builder.build(parseXmlKeepingSiblingOrder(xml, OPTIONS, new Set(['a:t'])))).toBe(
			'<a:p><a:r><a:t>A</a:t></a:r><a:br></a:br><a:r><a:t> B</a:t></a:r></a:p>',
		);
	});

	it('keeps grouped siblings in the ordinary shape, attributes first and empty elements as {}', () => {
		const tree = parseXmlKeepingSiblingOrder(
			'<c:ser a="1"><c:pt idx="0"><c:v></c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt><c:spPr/></c:ser>',
			OPTIONS,
			new Set(['c:v']),
		);
		expect(tree).toStrictEqual({
			'c:ser': {
				'@_a': '1',
				'c:pt': [
					{ '@_idx': '0', 'c:v': '' },
					{ '@_idx': '1', 'c:v': '2' },
				],
				'c:spPr': {},
			},
		});
		expect(Object.keys(tree['c:ser'] as object)).toStrictEqual(['@_a', 'c:pt', 'c:spPr']);
	});
});
