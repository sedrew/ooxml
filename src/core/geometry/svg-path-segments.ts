/**
 * An SVG path `d` string as DrawingML path segments: move, line, cubic and
 * quadratic Bézier, close. Every SVG command is accepted, absolute and
 * relative (`M L H V C S Q T A Z`), with implicit repeats; `H` / `V` become
 * lines, `S` / `T` their explicit Béziers, and an elliptical arc `A` exact
 * cubic Béziers (at most a quarter turn each), never a polyline.
 *
 * @module geometry/svg-path-segments
 */

import type { Point2 } from './svg-path-types';

/** One DrawingML path command (`a:moveTo`, `a:lnTo`, `a:cubicBezTo`, `a:quadBezTo`, `a:close`). */
export type SvgPathSegment =
	| { type: 'moveTo'; pt: Point2 }
	| { type: 'lineTo'; pt: Point2 }
	| { type: 'cubicBezTo'; pts: [Point2, Point2, Point2] }
	| { type: 'quadBezTo'; pts: [Point2, Point2] }
	| { type: 'close' };

const ARG_COUNT: Record<string, number> = {
	M: 2,
	L: 2,
	H: 1,
	V: 1,
	C: 6,
	S: 4,
	Q: 4,
	T: 2,
	A: 7,
	Z: 0,
};

interface Command {
	type: string;
	args: number[];
}

const NUMBER_RE = /^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/u;

/** Split `d` into commands, reading the arc flags as single digits (`a1 1 0 011 1`). */
function tokenize(d: string): Command[] {
	const commands: Command[] = [];
	let current: Command | undefined;
	let i = 0;
	while (i < d.length) {
		const ch = d.charAt(i);
		if (/[\s,]/u.test(ch)) {
			i += 1;
			continue;
		}
		if (/[a-z]/iu.test(ch) && ARG_COUNT[ch.toUpperCase()] !== undefined) {
			current = { type: ch, args: [] };
			commands.push(current);
			i += 1;
			continue;
		}
		if (!current) {
			throw new SyntaxError(`SVG path must start with a command: ${d}`);
		}
		const isArc = current.type.toUpperCase() === 'A';
		const position = current.args.length % 7;
		if (isArc && (position === 3 || position === 4) && (ch === '0' || ch === '1')) {
			current.args.push(Number(ch));
			i += 1;
			continue;
		}
		const match = NUMBER_RE.exec(d.slice(i));
		if (!match) {
			throw new SyntaxError(`Unexpected "${ch}" in SVG path at ${i}: ${d}`);
		}
		current.args.push(Number.parseFloat(match[0]));
		i += match[0].length;
	}
	return commands;
}

/** Parse an SVG path into DrawingML path segments in the path's own coordinates. */
export function svgPathToSegments(d: string): SvgPathSegment[] {
	const out: SvgPathSegment[] = [];
	let cur: Point2 = { x: 0, y: 0 };
	let start: Point2 = { x: 0, y: 0 };
	// The reflected control point for S / T, and which kind it is.
	let lastCubic: Point2 | undefined;
	let lastQuad: Point2 | undefined;

	for (const { type, args } of tokenize(d)) {
		const upper = type.toUpperCase();
		const relative = type !== upper;
		const count = ARG_COUNT[upper] ?? 0;
		if (count === 0) {
			out.push({ type: 'close' });
			cur = start;
			lastCubic = lastQuad = undefined;
			continue;
		}
		for (let at = 0; at + count <= args.length; at += count) {
			const a = args.slice(at, at + count);
			const pt = (x: number, y: number): Point2 =>
				relative ? { x: cur.x + x, y: cur.y + y } : { x, y };
			// A moveto's extra pairs are linetos.
			const command = upper === 'M' && at > 0 ? 'L' : upper;
			let nextCubic: Point2 | undefined;
			let nextQuad: Point2 | undefined;
			switch (command) {
				case 'M':
					cur = start = pt(a[0]!, a[1]!);
					out.push({ type: 'moveTo', pt: cur });
					break;
				case 'L':
					cur = pt(a[0]!, a[1]!);
					out.push({ type: 'lineTo', pt: cur });
					break;
				case 'H':
					cur = { x: relative ? cur.x + a[0]! : a[0]!, y: cur.y };
					out.push({ type: 'lineTo', pt: cur });
					break;
				case 'V':
					cur = { x: cur.x, y: relative ? cur.y + a[0]! : a[0]! };
					out.push({ type: 'lineTo', pt: cur });
					break;
				case 'C':
				case 'S': {
					const c1 = command === 'C' ? pt(a[0]!, a[1]!) : lastCubic ? reflect(lastCubic, cur) : cur;
					const rest = command === 'C' ? a.slice(2) : a;
					const c2 = pt(rest[0]!, rest[1]!);
					const end = pt(rest[2]!, rest[3]!);
					out.push({ type: 'cubicBezTo', pts: [c1, c2, end] });
					nextCubic = c2;
					cur = end;
					break;
				}
				case 'Q':
				case 'T': {
					const c = command === 'Q' ? pt(a[0]!, a[1]!) : lastQuad ? reflect(lastQuad, cur) : cur;
					const end = command === 'Q' ? pt(a[2]!, a[3]!) : pt(a[0]!, a[1]!);
					out.push({ type: 'quadBezTo', pts: [c, end] });
					nextQuad = c;
					cur = end;
					break;
				}
				case 'A': {
					const end = pt(a[5]!, a[6]!);
					for (const pts of arcToCubics(cur, a[0]!, a[1]!, a[2]!, a[3] !== 0, a[4] !== 0, end)) {
						out.push({ type: 'cubicBezTo', pts });
					}
					cur = end;
					break;
				}
			}
			lastCubic = nextCubic;
			lastQuad = nextQuad;
		}
	}
	return out;
}

function reflect(control: Point2, about: Point2): Point2 {
	return { x: 2 * about.x - control.x, y: 2 * about.y - control.y };
}

/**
 * An SVG elliptical arc from `from` to `to` as cubic Béziers, through the
 * endpoint-to-centre conversion of SVG 1.1 appendix F.6; each piece spans at
 * most 90°. A zero radius is a straight line (as SVG draws it), written as a
 * degenerate cubic so the segment count does not depend on the radii.
 */
export function arcToCubics(
	from: Point2,
	rxIn: number,
	ryIn: number,
	xAxisRotationDeg: number,
	largeArc: boolean,
	sweep: boolean,
	to: Point2,
): Array<[Point2, Point2, Point2]> {
	if (from.x === to.x && from.y === to.y) {
		return [];
	}
	let rx = Math.abs(rxIn);
	let ry = Math.abs(ryIn);
	if (rx === 0 || ry === 0) {
		return [[from, to, to]];
	}
	const phi = (xAxisRotationDeg * Math.PI) / 180;
	const cosPhi = Math.cos(phi);
	const sinPhi = Math.sin(phi);
	const dx = (from.x - to.x) / 2;
	const dy = (from.y - to.y) / 2;
	const x1p = cosPhi * dx + sinPhi * dy;
	const y1p = -sinPhi * dx + cosPhi * dy;
	const lambda = (x1p * x1p) / (rx * rx) + (y1p * y1p) / (ry * ry);
	if (lambda > 1) {
		rx *= Math.sqrt(lambda);
		ry *= Math.sqrt(lambda);
	}
	const num = rx * rx * ry * ry - rx * rx * y1p * y1p - ry * ry * x1p * x1p;
	const den = rx * rx * y1p * y1p + ry * ry * x1p * x1p;
	let coef = den === 0 ? 0 : Math.sqrt(Math.max(0, num / den));
	if (largeArc === sweep) {
		coef = -coef;
	}
	const cxp = (coef * rx * y1p) / ry;
	const cyp = (-coef * ry * x1p) / rx;
	const cx = cosPhi * cxp - sinPhi * cyp + (from.x + to.x) / 2;
	const cy = sinPhi * cxp + cosPhi * cyp + (from.y + to.y) / 2;
	const angle = (ux: number, uy: number, vx: number, vy: number): number =>
		Math.atan2(ux * vy - uy * vx, ux * vx + uy * vy);
	const theta1 = angle(1, 0, (x1p - cxp) / rx, (y1p - cyp) / ry);
	let dTheta = angle((x1p - cxp) / rx, (y1p - cyp) / ry, (-x1p - cxp) / rx, (-y1p - cyp) / ry);
	if (!sweep && dTheta > 0) {
		dTheta -= 2 * Math.PI;
	} else if (sweep && dTheta < 0) {
		dTheta += 2 * Math.PI;
	}
	const pieces = Math.max(1, Math.ceil(Math.abs(dTheta) / (Math.PI / 2) - 1e-9));
	const step = dTheta / pieces;
	const k = (4 / 3) * Math.tan(step / 4);
	const place = (x: number, y: number): Point2 => ({
		x: cosPhi * x - sinPhi * y + cx,
		y: sinPhi * x + cosPhi * y + cy,
	});
	const out: Array<[Point2, Point2, Point2]> = [];
	let a = theta1;
	for (let i = 0; i < pieces; i++) {
		const b = a + step;
		const cosA = Math.cos(a);
		const sinA = Math.sin(a);
		const cosB = Math.cos(b);
		const sinB = Math.sin(b);
		out.push([
			place(rx * (cosA - k * sinA), ry * (sinA + k * cosA)),
			place(rx * (cosB + k * sinB), ry * (sinB - k * cosB)),
			// The last end is the exact target, so rounding opens no gap.
			i === pieces - 1 ? { x: to.x, y: to.y } : place(rx * cosB, ry * sinB),
		]);
		a = b;
	}
	return out;
}
