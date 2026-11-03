/**
 * Merged cells of a table made in code: OOXML keeps an `a:tc` for every grid
 * slot, and a slot a merge covers is an empty cell marked `hMerge` (to the
 * right of the merge's first cell) and / or `vMerge` (below it). With
 * `TableInput.fillMergedCells`, the caller lists only the real cells and this
 * places them on the grid and adds the covered slots.
 *
 * @module sdk/table-merge-input
 */

import type { TableCellInput, TableInput } from './types';

/** One grid slot: a real cell, or a slot a merge covers. */
export type TableSlot =
	| { cell: TableCellInput }
	| { cell?: undefined; hMerge: boolean; vMerge: boolean };

/** The table's real cells placed on its grid, every row `columnCount` slots long. */
export interface TableGrid {
	columnCount: number;
	rows: TableSlot[][];
}

/**
 * Place each row's cells left to right in the slots that earlier merges
 * leave free; a cell spanning `gridSpan` × `rowSpan` covers the slots to its
 * right and below. The column count is `columnWidths.length` when given,
 * else the widest row; a short row is padded with empty cells.
 */
export function placeTableCells(input: TableInput): TableGrid {
	const rowCount = input.rows.length;
	const slots: Array<Array<TableSlot | undefined>> = input.rows.map(() => []);
	input.rows.forEach((row, ri) => {
		let ci = 0;
		for (const cell of row.cells) {
			while (slots[ri][ci]) {
				ci += 1;
			}
			const colSpan = Math.max(1, Math.floor(cell.gridSpan ?? 1));
			const rowSpan = Math.max(1, Math.floor(cell.rowSpan ?? 1));
			for (let dr = 0; dr < rowSpan && ri + dr < rowCount; dr++) {
				for (let dc = 0; dc < colSpan; dc++) {
					slots[ri + dr][ci + dc] =
						dr === 0 && dc === 0 ? { cell } : { hMerge: dc > 0, vMerge: dr > 0 };
				}
			}
			ci += colSpan;
		}
	});
	const columnCount = Math.max(
		input.columnWidths?.length ?? 0,
		...slots.map((row) => row.length),
		1,
	);
	return {
		columnCount,
		rows: slots.map((row) =>
			Array.from({ length: columnCount }, (_, ci) => row[ci] ?? { cell: { text: '' } }),
		),
	};
}
