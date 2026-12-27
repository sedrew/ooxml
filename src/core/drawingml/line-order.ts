/**
 * `CT_LineProperties` child order (ECMA-376 §20.1.2.2.24) by local name, shared
 * by every outline writer: the fill choice, the dash choice, the join choice,
 * the two line ends and `extLst`. Kept apart from `write-line.ts` so writers on
 * other XML models can import it without the DOM writer.
 */

/** The fill choices an outline writer clears before writing a new fill. */
export const DRAWING_LINE_FILLS: readonly string[] = [
	'noFill',
	'solidFill',
	'gradFill',
	'pattFill',
	'blipFill',
	'grpFill',
];

export const DRAWING_LINE_CHILD_ORDER: readonly string[] = [
	...DRAWING_LINE_FILLS,
	'prstDash',
	'custDash',
	'round',
	'bevel',
	'miter',
	'headEnd',
	'tailEnd',
	'extLst',
];
