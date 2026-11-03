/**
 * Text body options of a new text box or shape (`a:bodyPr`): insets, autofit
 * and wrapping, and the element style that makes rich segments save as given.
 *
 * @module sdk/text-body-input
 */

import type { TextSegment, TextStyle } from '../../types/text';
import type { TextBodyInput } from './types';

/**
 * The `TextStyle` body fields for {@link TextBodyInput}. Only the options that
 * are given are set, so an element without them saves exactly as before.
 */
export function mapTextBodyInput(input: TextBodyInput | undefined): Partial<TextStyle> {
	const style: Partial<TextStyle> = {};
	if (!input) {
		return style;
	}
	const { insets, autoFit, wrap } = input;
	if (insets?.left !== undefined) {
		style.bodyInsetLeft = insets.left;
	}
	if (insets?.top !== undefined) {
		style.bodyInsetTop = insets.top;
	}
	if (insets?.right !== undefined) {
		style.bodyInsetRight = insets.right;
	}
	if (insets?.bottom !== undefined) {
		style.bodyInsetBottom = insets.bottom;
	}
	// The model's `autoFitMode` names read the other way round: `'normal'` is
	// `a:normAutofit` (PowerPoint shrinks the text on overflow) and `'shrink'`
	// is `a:spAutoFit` (the shape grows to fit the text).
	if (autoFit === 'shrinkText') {
		style.autoFit = true;
		style.autoFitMode = 'normal';
	} else if (autoFit === 'resizeShape') {
		style.autoFit = true;
		style.autoFitMode = 'shrink';
	} else if (autoFit === 'none') {
		style.autoFit = false;
		style.autoFitMode = 'none';
	}
	if (wrap !== undefined) {
		style.textWrap = wrap ? 'square' : 'none';
	}
	return style;
}

/** Run-level keys the save path takes from the element style when every segment agrees. */
const RUN_KEYS = [
	'fontFamily',
	'fontSize',
	'bold',
	'italic',
	'underline',
	'strikethrough',
	'color',
	'colorRef',
	'characterSpacing',
	'hyperlink',
	'hyperlinkAction',
	'hyperlinkTargetSlideIndex',
	'hyperlinkTooltip',
	'align',
] as const satisfies ReadonlyArray<keyof TextStyle>;

/**
 * The element style for rich text built from segments, so the runs save as
 * given.
 *
 * The save path writes a body whose segments all share one style from the
 * element style alone, and for a key that every segment shares it lets the
 * element style override the segments. Built from the segments' common
 * values, the element style says what the segments say: a single bold
 * segment stays bold, and a key the segments agree on is not replaced.
 */
export function elementStyleForSegments(
	textStyle: Partial<TextStyle>,
	segments: readonly TextSegment[],
): Partial<TextStyle> {
	const styled = segments.filter((segment) => !segment.isParagraphBreak);
	const first = styled[0]?.style;
	if (!first) {
		return textStyle;
	}
	const next: Partial<TextStyle> = { ...textStyle };
	for (const key of RUN_KEYS) {
		const value = first[key];
		if (styled.every((segment) => sameValue(segment.style?.[key], value))) {
			if (value === undefined) {
				delete next[key];
			} else {
				(next as Record<string, unknown>)[key] = value;
			}
		}
	}
	return next;
}

function sameValue(a: unknown, b: unknown): boolean {
	if (a === b) {
		return true;
	}
	if (a && b && typeof a === 'object' && typeof b === 'object') {
		return JSON.stringify(a) === JSON.stringify(b);
	}
	return false;
}
