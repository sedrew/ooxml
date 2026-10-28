import { describe, expect, it } from 'vitest';

import { PptxRuntimeDependencyFactory } from '../core/factories/PptxRuntimeDependencyFactory';
import type { PptxChartData, XmlObject } from '../types';
import { createChartThroughNeutral } from './chart-neutral-create';
import { buildChartSpaceXml, buildLegacyChartSpaceXml } from './chart-xml-generator';

const builder = new PptxRuntimeDependencyFactory().createBuilder();

const chart = (overrides: Partial<PptxChartData> = {}): PptxChartData => ({
	chartType: 'bar',
	categories: ['Q1', 'Q2', 'Q3'],
	series: [
		{ name: 'North', values: [1, 2, 3] },
		{ name: 'South', values: [4, 5, 6] },
	],
	style: { hasLegend: true },
	...overrides,
});

function created(data: PptxChartData): string {
	const tree = createChartThroughNeutral(data);
	expect(tree, 'created through the shared core').toBeDefined();
	return builder.build(tree);
}

describe('createChartThroughNeutral', () => {
	it("writes literal data with the generator's defaults", () => {
		const xml = created(chart({ title: 'Sales & Costs' }));
		expect(xml).toContain(
			'<c:title><c:tx><c:rich><a:bodyPr></a:bodyPr><a:lstStyle></a:lstStyle><a:p><a:r><a:t>Sales &amp; Costs</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"></c:overlay></c:title><c:autoTitleDeleted val="0">',
		);
		expect(xml).toContain('<c:tx><c:v>North</c:v></c:tx>');
		expect(xml).toContain('<c:cat><c:strLit><c:ptCount val="3"></c:ptCount><c:pt idx="0">');
		expect(xml).toContain('<c:val><c:numLit><c:formatCode>General</c:formatCode>');
		expect(xml).toContain(
			'<c:gapWidth val="150"></c:gapWidth><c:axId val="111111111"></c:axId><c:axId val="222222222"></c:axId></c:barChart>',
		);
		expect(xml).toContain(
			'<c:legend><c:legendPos val="r"></c:legendPos><c:overlay val="0"></c:overlay></c:legend><c:plotVisOnly val="1"></c:plotVisOnly><c:dispBlanksAs val="gap"></c:dispBlanksAs>',
		);
		for (const absent of ['<c:f>', 'c:externalData', 'c:roundedCorners', 'c:overlap', 'c:style'])
			expect(xml).not.toContain(absent);
	});

	it('writes no title and no legend when the model has neither', () => {
		const xml = created(chart({ style: { hasLegend: false } }));
		expect(xml).toContain('<c:chart><c:autoTitleDeleted val="1">');
		expect(xml).not.toContain('<c:legend>');
	});

	it('leaves blank points out of the literal cache and keeps the count', () => {
		const xml = created(
			chart({ series: [{ name: 'North', values: [1, 0, 3], blanks: [false, true, false] }] }),
		);
		expect(xml).toContain(
			'<c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="3"></c:ptCount><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="2"><c:v>3</c:v></c:pt></c:numLit>',
		);
	});

	it('writes date categories as a number literal with their format', () => {
		const xml = created(
			chart({
				chartType: 'line',
				dateCategories: { values: [45000, 45001, 45002], formatCode: 'd-mmm' },
				axes: [{ axisType: 'dateAx' }],
			}),
		);
		expect(xml).toContain('<c:cat><c:numLit><c:formatCode>d-mmm</c:formatCode>');
		expect(xml).toContain('<c:dateAx><c:axId val="111111111"></c:axId>');
	});

	it('gives SDK axes without ids the generated ids, so their edits are written', () => {
		const xml = created(
			chart({ axes: [{ axisType: 'valAx', max: 10, orientation: 'maxMin', deleted: false }] }),
		);
		expect(xml).toMatch(
			/<c:catAx><c:axId val="111111111"><\/c:axId>.*<c:valAx><c:axId val="222222222"><\/c:axId><c:scaling><c:orientation val="maxMin"><\/c:orientation><c:max val="10"><\/c:max><\/c:scaling><c:delete val="0"><\/c:delete><c:axPos val="l">/u,
		);
	});

	it('keeps the order of interleaved combination groups', () => {
		const xml = created(
			chart({
				chartType: 'combo',
				series: [
					{ name: 'A', values: [1, 2, 3] },
					{ name: 'B', values: [1, 2, 3], seriesChartType: 'line' },
					{ name: 'C', values: [1, 2, 3] },
				],
			}),
		);
		const groups = [...xml.matchAll(/<c:(barChart|lineChart)>.*?<c:v>(\w)<\/c:v>/gu)];
		expect(groups.map((match) => `${match[1]}:${match[2]}`)).toStrictEqual([
			'barChart:A',
			'lineChart:B',
			'barChart:C',
		]);
	});

	it('returns the tree shape the object-tree writers build', () => {
		const space = createChartThroughNeutral(chart())!['c:chartSpace'] as XmlObject;
		expect(Object.keys(space).slice(0, 3)).toStrictEqual(['@_xmlns:c', '@_xmlns:a', '@_xmlns:r']);
		const plotArea = (space['c:chart'] as XmlObject)['c:plotArea'] as XmlObject;
		expect(plotArea['c:layout']).toStrictEqual({});
		expect(((plotArea['c:barChart'] as XmlObject)['c:ser'] as XmlObject[]).length).toBe(2);
	});
});

describe('createChartThroughNeutral fallbacks', () => {
	it.each(['unknown', 'funnel', 'regionMap'] as const)('leaves %s to the generators', (type) => {
		expect(createChartThroughNeutral(chart({ chartType: type }))).toBeUndefined();
	});

	it('leaves a stock chart without three or four price series to the generator', () => {
		expect(createChartThroughNeutral(chart({ chartType: 'stock' }))).toBeUndefined();
	});

	it('leaves a field no planner family claims to the generator, which still writes it', () => {
		const data = chart({ pivotSource: { name: '[Book1.xlsx]Sheet1!PivotTable1', formatId: 0 } });
		expect(createChartThroughNeutral(data)).toBeUndefined();
		expect(buildChartSpaceXml(data)).toStrictEqual(buildLegacyChartSpaceXml(data));
		expect(builder.build(buildChartSpaceXml(data))).toContain('PivotTable1');
	});

	it('leaves an edit the shared core rejects to the generator', () => {
		const data = chart({
			chartType: 'combo',
			series: [
				{ name: 'A', values: [1, 2, 3] },
				{ name: 'B', values: [1, 2, 3], seriesChartType: 'pie' },
			],
		});
		expect(createChartThroughNeutral(data)).toBeUndefined();
		expect(buildChartSpaceXml(data)).toStrictEqual(buildLegacyChartSpaceXml(data));
	});

	it('leaves multi-level categories, which the core writes as a reference, to the generator', () => {
		const data = chart({
			categoryLevels: [
				['Q1', 'Q2', 'Q3'],
				['2024', '2024', '2025'],
			],
		});
		expect(createChartThroughNeutral(data)).toBeUndefined();
	});

	it('creates a chart whose one category level is its flat categories', () => {
		expect(
			createChartThroughNeutral(chart({ categoryLevels: [['Q1', 'Q2', 'Q3']] })),
		).toBeDefined();
	});

	it('leaves axes it cannot match unambiguously to the generator', () => {
		const data = chart({ axes: [{ axisType: 'valAx', axisId: 111111111 }] });
		expect(createChartThroughNeutral(data)).toBeUndefined();
	});
});
