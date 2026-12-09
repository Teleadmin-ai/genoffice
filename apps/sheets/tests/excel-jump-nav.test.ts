/**
 * Ctrl/Cmd+Arrow data-edge jumps must use Excel's emptiness rule: a cell
 * with a formula (even one whose computed value is an empty string, or one
 * whose value hasn't been materialized in cache mode) is an entry the jump
 * stops at. Upstream Univer only looks at the computed display value.
 */
import { describe, expect, it } from 'vitest'
import { Direction, Styles, Worksheet } from '@univerjs/core'
import type { ICellData, IWorksheetData } from '@univerjs/core'
import { _internals } from '../src/renderer/excel-jump-nav'

const { excelCellHasValue, findNextGapRange } = _internals

function makeSheet(cellData: Record<number, Record<number, ICellData>>): Worksheet {
  const snapshot: Partial<IWorksheetData> = {
    id: 'test-sheet',
    name: 'Test',
    rowCount: 1000,
    columnCount: 26,
    cellData,
    mergeData: [],
    rowData: {},
    columnData: {},
    defaultRowHeight: 19,
    defaultColumnWidth: 73,
  }
  return new Worksheet('test-unit', snapshot as IWorksheetData, new Styles())
}

const cellAt = (row: number) => ({
  startRow: row,
  endRow: row,
  startColumn: 0,
  endColumn: 0,
})

describe('excelCellHasValue', () => {
  it('counts values, rich text, formulas, and shared formulas as entries', () => {
    expect(excelCellHasValue({ v: 42 })).toBe(true)
    expect(excelCellHasValue({ v: '' })).toBe(true)
    expect(excelCellHasValue({ v: 0 })).toBe(true)
    expect(excelCellHasValue({ f: '=IF(A1,"",B1)' })).toBe(true)
    expect(excelCellHasValue({ si: 'shared-1' } as ICellData)).toBe(true)
    expect(excelCellHasValue({ p: {} as ICellData['p'] })).toBe(true)
    expect(excelCellHasValue({})).toBe(false)
    expect(excelCellHasValue(null)).toBe(false)
    expect(excelCellHasValue({ s: 'style-only' } as ICellData)).toBe(false)
  })
})

describe('findNextGapRange (DOWN)', () => {
  it('walks block edge → next block start → isolated cell → sheet end', () => {
    const sheet = makeSheet({
      0: { 0: { v: 10 } },
      1: { 0: { v: 20 } },
      2: { 0: { v: 30 } },
      6: { 0: { v: 70 } },
      7: { 0: { v: 80 } },
      19: { 0: { v: 999 } },
    })
    let range = findNextGapRange(cellAt(0), Direction.DOWN, sheet)
    expect(range.startRow).toBe(2)
    range = findNextGapRange(cellAt(2), Direction.DOWN, sheet)
    expect(range.startRow).toBe(6)
    range = findNextGapRange(cellAt(7), Direction.DOWN, sheet)
    expect(range.startRow).toBe(19)
    range = findNextGapRange(cellAt(19), Direction.DOWN, sheet)
    expect(range.startRow).toBe(999)
  })

  it('stops at a formula block whose values are empty strings (r-genoffice-6#1)', () => {
    const sheet = makeSheet({
      0: { 0: { v: 10 } },
      6: { 0: { f: '=IF(B6,"","")', v: '' } },
      7: { 0: { f: '=IF(B7,"","")', v: '' } },
      12: { 0: { v: 99 } },
    })
    const range = findNextGapRange(cellAt(0), Direction.DOWN, sheet)
    expect(range.startRow).toBe(6)
  })

  it('stops at un-materialized formula cells (cache mode: f present, no v)', () => {
    const sheet = makeSheet({
      0: { 0: { v: 10 } },
      6: { 0: { f: '=SUM(B1:B9)' } },
      7: { 0: { si: 'shared-0' } as ICellData },
    })
    let range = findNextGapRange(cellAt(0), Direction.DOWN, sheet)
    expect(range.startRow).toBe(6)
    range = findNextGapRange(cellAt(6), Direction.DOWN, sheet)
    expect(range.startRow).toBe(7)
  })

  it('style-only cells are still gaps', () => {
    const sheet = makeSheet({
      0: { 0: { v: 10 } },
      6: { 0: { s: 'style-1' } as ICellData },
      12: { 0: { v: 99 } },
    })
    const range = findNextGapRange(cellAt(0), Direction.DOWN, sheet)
    expect(range.startRow).toBe(12)
  })
})

describe('findNextGapRange (UP/LEFT/RIGHT)', () => {
  it('mirrors the same semantics in the other directions', () => {
    const sheet = makeSheet({
      0: { 0: { v: 1 }, 3: { f: '=""' }, 8: { v: 9 } },
      5: { 0: { v: 5 } },
      9: { 0: { f: '=""' } },
    })
    // UP from row 9: formula cell at 9 is an entry; next stop is 5
    let range = findNextGapRange(cellAt(9), Direction.UP, sheet)
    expect(range.startRow).toBe(5)
    // RIGHT from A1: jump to the ="" formula cell at column 3
    range = findNextGapRange(
      { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
      Direction.RIGHT,
      sheet,
    )
    expect(range.startColumn).toBe(3)
    // LEFT from I1 (col 8): back to the formula cell at column 3
    range = findNextGapRange(
      { startRow: 0, endRow: 0, startColumn: 8, endColumn: 8 },
      Direction.LEFT,
      sheet,
    )
    expect(range.startColumn).toBe(3)
  })
})

describe('getExpandFocusCell', () => {
  const { getExpandFocusCell } = _internals
  const anchor = { startRow: 1, startColumn: 1 } // B2

  it('expanding DOWN from the anchor reveals the bottom edge, same column', () => {
    const dest = { startRow: 1, endRow: 64, startColumn: 1, endColumn: 1 }
    expect(getExpandFocusCell(dest, anchor, Direction.DOWN)).toEqual({ row: 64, column: 1 })
  })

  it('shrinking with UP (anchor still on top) tracks the moving bottom edge', () => {
    const dest = { startRow: 1, endRow: 29, startColumn: 1, endColumn: 1 }
    expect(getExpandFocusCell(dest, anchor, Direction.UP)).toEqual({ row: 29, column: 1 })
  })

  it('anchor at the bottom: extending UP reveals the top edge', () => {
    const bottomAnchor = { startRow: 64, startColumn: 1 }
    const dest = { startRow: 1, endRow: 64, startColumn: 1, endColumn: 1 }
    expect(getExpandFocusCell(dest, bottomAnchor, Direction.UP)).toEqual({ row: 1, column: 1 })
  })

  it('horizontal extension reveals the moving column edge, same row', () => {
    const dest = { startRow: 1, endRow: 1, startColumn: 1, endColumn: 12 }
    expect(getExpandFocusCell(dest, anchor, Direction.RIGHT)).toEqual({ row: 1, column: 12 })
  })

  it('vertical extension of a multi-column selection keeps the anchor column', () => {
    const dest = { startRow: 1, endRow: 40, startColumn: 1, endColumn: 4 }
    expect(getExpandFocusCell(dest, { startRow: 1, startColumn: 2 }, Direction.DOWN)).toEqual({
      row: 40,
      column: 2,
    })
  })

  it('falls back to the direction edge when there is no primary', () => {
    const dest = { startRow: 1, endRow: 40, startColumn: 1, endColumn: 1 }
    expect(getExpandFocusCell(dest, null, Direction.DOWN)).toEqual({ row: 40, column: 1 })
  })
})

/// Ctrl+Shift+Arrow, as Excel documents it: "extend the selection to the last
/// nonblank cell in the same column or row as the active cell". The active
/// cell stays put; the opposite corner jumps like Ctrl+Arrow along the active
/// cell's column/row.
describe('excelExpandRange (Ctrl+Shift+Arrow)', () => {
  const { excelExpandRange } = _internals
  const box = (row: number, column: number) => ({
    startRow: row,
    endRow: row,
    startColumn: column,
    endColumn: column,
  })
  const area = (startRow: number, startColumn: number, endRow: number, endColumn: number) => ({
    startRow,
    startColumn,
    endRow,
    endColumn,
  })
  // A1:A20 filled; B filled on rows 10-20 only (a ragged neighbour column).
  const column = (rows: number[], col: number) =>
    Object.fromEntries(rows.map((row) => [row, { [col]: { v: row } }]))
  const range = (from: number, to: number) =>
    Array.from({ length: to - from + 1 }, (_, i) => from + i)
  function ragged() {
    const cells: Record<number, Record<number, ICellData>> = {}
    for (const [row, cols] of Object.entries(column(range(0, 19), 0))) cells[+row] = { ...cols }
    for (const row of range(9, 19)) cells[row] = { ...cells[row], 1: { v: row } }
    return makeSheet(cells)
  }

  it('extends from the bottom of the data to the top of its block', () => {
    const sheet = ragged()
    expect(excelExpandRange(box(19, 0), box(19, 0), Direction.UP, sheet)).toMatchObject(
      area(0, 0, 19, 0),
    )
  })

  it('follows the active cell column, not every column of the selection', () => {
    const sheet = ragged()
    // A20:B20 with the active cell in A: column A's block reaches row 1.
    expect(excelExpandRange(area(19, 0, 19, 1), box(19, 0), Direction.UP, sheet)).toMatchObject(
      area(0, 0, 19, 1),
    )
    // Same selection, active cell in B: column B's block stops at row 10.
    expect(excelExpandRange(area(19, 0, 19, 1), box(19, 1), Direction.UP, sheet)).toMatchObject(
      area(9, 0, 19, 1),
    )
  })

  it('moves the far edge back past the active cell instead of collapsing onto it', () => {
    const sheet = ragged()
    // From A6, Ctrl+Shift+Down gave A6:A20; Ctrl+Shift+Up then sends the far
    // edge (row 20) to the top of the block: A1:A6, like Excel.
    const down = excelExpandRange(box(5, 0), box(5, 0), Direction.DOWN, sheet)
    expect(down).toMatchObject(area(5, 0, 19, 0))
    expect(excelExpandRange(down!, box(5, 0), Direction.UP, sheet)).toMatchObject(area(0, 0, 5, 0))
  })

  it('stops at the next block when the next cell is blank, and at the sheet edge', () => {
    const sheet = makeSheet({ 0: { 0: { v: 1 } }, 30: { 0: { v: 2 } } })
    expect(excelExpandRange(box(0, 0), box(0, 0), Direction.DOWN, sheet)).toMatchObject(
      area(0, 0, 30, 0),
    )
    expect(excelExpandRange(box(0, 0), box(0, 0), Direction.UP, sheet)).toBeNull()
  })

  it('works the same way along rows for Left/Right', () => {
    const sheet = makeSheet({ 2: { 0: { v: 1 }, 1: { v: 2 }, 2: { v: 3 }, 3: { v: 4 } } })
    expect(excelExpandRange(box(2, 3), box(2, 3), Direction.LEFT, sheet)).toMatchObject(
      area(2, 0, 2, 3),
    )
    expect(excelExpandRange(box(2, 0), box(2, 0), Direction.RIGHT, sheet)).toMatchObject(
      area(2, 0, 2, 3),
    )
  })

  it('moves a merged active cell from its edge in the key direction', () => {
    // A11:A12 merged and active; data in A1:A12.
    const cells: Record<number, Record<number, ICellData>> = {}
    for (const row of range(0, 11)) cells[row] = { 0: { v: row } }
    const sheet = new Worksheet(
      'test-unit',
      {
        id: 'merged',
        name: 'Merged',
        rowCount: 100,
        columnCount: 26,
        cellData: cells,
        mergeData: [{ startRow: 10, endRow: 11, startColumn: 0, endColumn: 0 }],
        rowData: {},
        columnData: {},
        defaultRowHeight: 19,
        defaultColumnWidth: 73,
      } as unknown as IWorksheetData,
      new Styles(),
    )
    const merged = area(10, 0, 11, 0)
    expect(excelExpandRange(merged, merged, Direction.UP, sheet)).toMatchObject(area(0, 0, 11, 0))
  })
})
