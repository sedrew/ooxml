/**
 * The picture effects a new picture is saved with.
 *
 * A picture's transparency is `a:blip/a:alphaModFix`, which the writer takes
 * from `imageEffects.alphaModFix`; the element's own `opacity` (what the SDK's
 * `ImageOptions.opacity` and the renderers use) was never written, so a new
 * semi-transparent picture saved opaque. For a picture made in code (no
 * `rawXml`) without its own `alphaModFix`, the opacity becomes one. A loaded
 * picture saves as before.
 *
 * @module runtime/picture-opacity-effects
 */

import type { PptxElement, PptxImageEffects } from '../../types';

export function pictureEffectsForSave(el: PptxElement): PptxImageEffects | undefined {
	const effects = (el as { imageEffects?: PptxImageEffects }).imageEffects;
	const opacity = el.opacity;
	if (
		el.rawXml !== undefined ||
		typeof opacity !== 'number' ||
		!Number.isFinite(opacity) ||
		opacity < 0 ||
		opacity >= 1 ||
		effects?.alphaModFix !== undefined
	) {
		return effects;
	}
	return { ...effects, alphaModFix: Math.round(opacity * 100000) / 1000 };
}
