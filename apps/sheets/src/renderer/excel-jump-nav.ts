/**
 * Excel-semantics Ctrl/Cmd+Arrow (and +Shift) data-edge navigation.
 *
 * Univer's jump navigation decides "does this cell have content" from the
 * computed display value only (`cellHasValue`: v non-empty or rich text p).
 * Excel stops at any cell with a value OR A FORMULA — so upstream skips
 * formula cells whose result is an empty string, and, worse, in cache mode
 * (values not materialized client-side) whole formula regions look blank and
 * Ctrl+Down sails past them to the sheet end.
 *
 * Fix: re-register the eight jump shortcuts (move + expand × 4 directions)
 * at a higher priority with the same preconditions, backed by a faithful
 * port of Univer's findNextGapRange whose emptiness test also counts
 * formulas (f / shared-formula si) and any present value including "".
 * Plain arrow keys and every other selection command stay upstream; when
 * the precondition fails (cell editor open, formula bar focused) the
 * dispatcher falls through to Univer's own items untouched.
 */
import {
  CommandType,
  Direction,
  ICommandService,
  IUniverInstanceService,
  RANGE_TYPE,
  Rectangle,
} from '@univerjs/core'
import type { ICellData, ICommand, IRange, Worksheet } from '@univerjs/core'
import { IShortcutService, KeyCode, MetaKeys } from '@univerjs/ui'
import type { IShortcutItem } from '@univerjs/ui'
import {
  ScrollToCellOperation,
  SelectionMoveType,
  SetSelectionsOperation,
  SheetsSelectionsService,
  alignToMergedCellsBorders,
  getCellAtRowCol,
  getSheetCommandTarget,
} from '@univerjs/sheets'
import { whenSheetEditorFocused } from '@univerjs/sheets-ui'
import type { UniverRuntime } from './univer-state'

const MOVE_JUMP_COMMAND_ID = 'genoffice.command.move-selection-excel-jump'
const EXPAND_JUMP_COMMAND_ID = 'genoffice.command.expand-selection-excel-jump'

interface IJumpParams {
  direction: Direction
}

type MatrixCell = ICellData & { rowSpan?: number; colSpan?: number }

/** Excel's rule: an entry is any value (including ""), rich text, or a formula */
export function excelCellHasValue(cell: MatrixCell | null | undefined): boolean {
  if (cell == null) return false
  if (cell.v !== undefined && cell.v !== null) return true
  if (cell.p !== undefined && cell.p !== null) return true
  const f = (cell as { f?: unknown }).f
  const si = (cell as { si?: unknown }).si
  return (typeof f === 'string' && f.length > 0) || (typeof si === 'string' && si.length > 0)
}

function rangeHasValue(
  worksheet: Worksheet,
  row: number,
  col: number,
  rowEnd: number,
  colEnd: number,
): { hasValue: boolean; matrix: ReturnType<Worksheet['getMatrixWithMergedCells']> } {
  let hasValue = false
  const matrix = worksheet
    .getMatrixWithMergedCells(row, col, rowEnd, colEnd)
    .forValue((_, __, value) => {
      if (excelCellHasValue(value as MatrixCell)) {
        hasValue = true
        return false
      }
    })
  return { hasValue, matrix }
}

function getEdgeOfRange(startRange: IRange, direction: Direction, worksheet: Worksheet): IRange {
  let destRange: IRange
  switch (direction) {
    case Direction.UP:
      destRange = {
        startRow: startRange.startRow,
        startColumn: startRange.startColumn,
        endRow: startRange.startRow,
        endColumn: startRange.endColumn,
        rangeType: RANGE_TYPE.NORMAL,
      }
      break
    case Direction.DOWN:
      destRange = {
        startRow: startRange.endRow,
        startColumn: startRange.startColumn,
        endRow: startRange.endRow,
        endColumn: startRange.endColumn,
        rangeType: RANGE_TYPE.NORMAL,
      }
      break
    case Direction.LEFT:
      destRange = {
        startRow: startRange.startRow,
        startColumn: startRange.startColumn,
        endRow: startRange.endRow,
        endColumn: startRange.startColumn,
        rangeType: RANGE_TYPE.NORMAL,
      }
      break
    case Direction.RIGHT:
      destRange = {
        startRow: startRange.startRow,
        startColumn: startRange.endColumn,
        endRow: startRange.endRow,
        endColumn: startRange.endColumn,
        rangeType: RANGE_TYPE.NORMAL,
      }
      break
    default:
      throw new Error('Invalid direction')
  }
  return alignToMergedCellsBorders(destRange, worksheet, false)
}

/**
 * Faithful port of Univer's findNextGapRange with the Excel emptiness test.
 * Walks whole rows/columns of the (merge-aligned) edge range towards
 * `direction`, stopping at data-block boundaries the way Ctrl+Arrow does.
 */
function findNextGapRange(startRange: IRange, direction: Direction, worksheet: Worksheet): IRange {
  const destRange = { ...startRange }
  const { startRow, startColumn, endRow, endColumn } = getEdgeOfRange(
    startRange,
    direction,
    worksheet,
  )
  let currentPositionHasValue = rangeHasValue(
    worksheet,
    startRow,
    startColumn,
    endRow,
    endColumn,
  ).hasValue
  let firstMove = true
  let shouldContinue = true
  while (shouldContinue) {
    if (Direction.UP === direction) {
      let next = destRange.startRow - 1
      while (next > -1 && !worksheet.getRowVisible(next)) next -= 1
      if (next === -1) break
      const { hasValue: nextRangeHasValue, matrix } = rangeHasValue(
        worksheet,
        next,
        destRange.startColumn,
        next,
        destRange.endColumn,
      )
      if (currentPositionHasValue && !nextRangeHasValue && !firstMove) break
      if (matrix.getLength() !== 0) {
        let min = next
        matrix.forValue((row) => {
          min = Math.min(row, min)
        })
        destRange.startRow = min
      } else {
        destRange.startRow = next
      }
      destRange.endRow = destRange.startRow
      if (!currentPositionHasValue && nextRangeHasValue) break
      currentPositionHasValue = nextRangeHasValue
      firstMove = false
    } else if (Direction.DOWN === direction) {
      let next = destRange.endRow + 1
      while (next < worksheet.getRowCount() && !worksheet.getRowVisible(next)) next += 1
      if (next === worksheet.getRowCount()) break
      const { hasValue: nextRangeHasValue, matrix } = rangeHasValue(
        worksheet,
        next,
        destRange.startColumn,
        next,
        destRange.endColumn,
      )
      if (currentPositionHasValue && !nextRangeHasValue && !firstMove) break
      if (matrix.getLength() !== 0) {
        let max = next
        matrix.forValue((row, _, value) => {
          max = Math.max(row + ((value as MatrixCell).rowSpan || 1) - 1, max)
        })
        destRange.endRow = max
      } else {
        destRange.endRow = next
      }
      destRange.startRow = destRange.endRow
      if (!currentPositionHasValue && nextRangeHasValue) break
      currentPositionHasValue = nextRangeHasValue
      firstMove = false
    } else if (Direction.LEFT === direction) {
      let next = destRange.startColumn - 1
      while (next > -1 && !worksheet.getColVisible(next)) next -= 1
      if (next === -1) break
      const { hasValue: nextRangeHasValue, matrix } = rangeHasValue(
        worksheet,
        destRange.startRow,
        next,
        destRange.endRow,
        next,
      )
      if (currentPositionHasValue && !nextRangeHasValue && !firstMove) break
      if (matrix.getLength() !== 0) {
        let min = next
        matrix.forValue((_, col) => {
          min = Math.min(col, min)
        })
        destRange.startColumn = min
      } else {
        destRange.startColumn = next
      }
      destRange.endColumn = destRange.startColumn
      if (!currentPositionHasValue && nextRangeHasValue) break
      currentPositionHasValue = nextRangeHasValue
      firstMove = false
    } else if (Direction.RIGHT === direction) {
      let next = destRange.endColumn + 1
      while (next < worksheet.getColumnCount() && !worksheet.getColVisible(next)) next += 1
      if (next === worksheet.getColumnCount()) break
      const { hasValue: nextRangeHasValue, matrix } = rangeHasValue(
        worksheet,
        destRange.startRow,
        next,
        destRange.endRow,
        next,
      )
      if (currentPositionHasValue && !nextRangeHasValue && !firstMove) break
      if (matrix.getLength() !== 0) {
        let max = next
        matrix.forValue((_, col, value) => {
          max = Math.max(col + ((value as MatrixCell).colSpan || 1) - 1, max)
        })
        destRange.endColumn = max
      } else {
        destRange.endColumn = next
      }
      destRange.startColumn = destRange.endColumn
      if (!currentPositionHasValue && nextRangeHasValue) break
      currentPositionHasValue = nextRangeHasValue
      firstMove = false
    } else {
      shouldContinue = false
    }
  }
  return destRange
}

/** anchor the walk on the selection's primary (active) cell, as upstream does */
function getStartRange(
  range: IRange,
  primary: { actualRow: number; actualColumn: number } | null | undefined,
  direction: Direction,
): IRange {
  const ret = Rectangle.clone(range)
  if (primary == null) return ret
  switch (direction) {
    case Direction.UP:
    case Direction.DOWN:
      ret.startColumn = ret.endColumn = primary.actualColumn
      break
    case Direction.LEFT:
    case Direction.RIGHT:
      ret.startRow = ret.endRow = primary.actualRow
      break
  }
  return ret
}

/**
 * Excel's Ctrl+Shift+Arrow: "extend the selection to the last nonblank cell
 * in the same column or row as the active cell". The selection is the range
 * between the active cell, which never moves, and an end cell: the corner of
 * the selection opposite the active cell. The end cell takes a Ctrl+Arrow
 * jump along the active cell's column (vertical keys) or row (horizontal
 * keys), and the new selection spans from the active cell to it, keeping the
 * other axis as it was.
 *
 * The previous port of Univer's expand/shrink differed from Excel in two
 * ways: it tested every column of a multi-column selection for content (so a
 * jump could stop at the first row where *any* column changed, short of
 * where the active column's data ends), and a jump that crossed the active
 * cell was clamped to the active cell alone instead of extending past it
 * (Ctrl+Shift+Down then Ctrl+Shift+Up from mid-column selected only the
 * starting cell rather than the block above it).
 *
 * Returns null when the end cell cannot move (sheet edge).
 */
function excelExpandRange(
  range: IRange,
  active: IRange,
  direction: Direction,
  worksheet: Worksheet,
): IRange | null {
  // `active` is the active cell's own box (a merged cell spans several rows
  // or columns); the end edge is the side of the selection away from it. A
  // selection no taller (wider) than the active cell moves from its edge in
  // the key's direction.
  if (direction === Direction.UP || direction === Direction.DOWN) {
    const endRow =
      active.startRow === range.startRow && active.endRow === range.endRow
        ? direction === Direction.UP
          ? range.startRow
          : range.endRow
        : active.startRow === range.startRow
          ? range.endRow
          : range.startRow
    const cell = {
      startRow: endRow,
      endRow,
      startColumn: active.startColumn,
      endColumn: active.startColumn,
    }
    const next = findNextGapRange(cell, direction, worksheet)
    const target = direction === Direction.UP ? next.startRow : next.endRow
    if (target === endRow) return null
    return alignToMergedCellsBorders(
      {
        ...range,
        startRow: Math.min(active.startRow, target),
        endRow: Math.max(active.endRow, target),
      },
      worksheet,
      true,
    )
  }
  const endColumn =
    active.startColumn === range.startColumn && active.endColumn === range.endColumn
      ? direction === Direction.LEFT
        ? range.startColumn
        : range.endColumn
      : active.startColumn === range.startColumn
        ? range.endColumn
        : range.startColumn
  const cell = {
    startRow: active.startRow,
    endRow: active.startRow,
    startColumn: endColumn,
    endColumn,
  }
  const next = findNextGapRange(cell, direction, worksheet)
  const target = direction === Direction.LEFT ? next.startColumn : next.endColumn
  if (target === endColumn) return null
  return alignToMergedCellsBorders(
    {
      ...range,
      startColumn: Math.min(active.startColumn, target),
      endColumn: Math.max(active.endColumn, target),
    },
    worksheet,
    true,
  )
}

/**
 * The cell to reveal after Ctrl+Shift+Arrow: the range corner AWAY from the
 * anchor on the moving axis (covers expand and shrink in one rule — after a
 * shrink the moving edge sits opposite the direction key), the anchor's own
 * row/column on the other axis so the viewport never scrolls sideways for a
 * vertical extension (and vice versa).
 */
function getExpandFocusCell(
  destRange: IRange,
  primary: { startRow: number; startColumn: number } | null | undefined,
  direction: Direction,
): { row: number; column: number } {
  const vertical = direction === Direction.UP || direction === Direction.DOWN
  const anchorRow = primary?.startRow ?? destRange.startRow
  const anchorColumn = primary?.startColumn ?? destRange.startColumn
  const clamp = (v: number, lo: number, hi: number) => Math.min(Math.max(v, lo), hi)
  return {
    row: vertical
      ? anchorRow === destRange.startRow
        ? destRange.endRow
        : destRange.startRow
      : clamp(anchorRow, destRange.startRow, destRange.endRow),
    column: vertical
      ? clamp(anchorColumn, destRange.startColumn, destRange.endColumn)
      : anchorColumn === destRange.startColumn
        ? destRange.endColumn
        : destRange.startColumn,
  }
}

export function registerExcelJumpNav(runtime: UniverRuntime): void {
  const injector = runtime.univer.__getInjector()
  const commandService = injector.get(ICommandService)
  const shortcutService = injector.get(IShortcutService)

  const moveCommand: ICommand<IJumpParams> = {
    id: MOVE_JUMP_COMMAND_ID,
    type: CommandType.COMMAND,
    handler: (accessor, params) => {
      if (!params) return false
      const target = getSheetCommandTarget(accessor.get(IUniverInstanceService))
      if (!target) return false
      const { workbook, worksheet } = target
      const selection = accessor.get(SheetsSelectionsService).getCurrentLastSelection()
      if (!selection) return false
      const { direction } = params
      const { range, primary } = selection
      const startRange = getStartRange(range, primary, direction)
      const next = findNextGapRange(startRange, direction, worksheet)
      const destRange = getCellAtRowCol(next.startRow, next.startColumn, worksheet)
      if (Rectangle.equals(destRange, startRange)) return false
      return accessor.get(ICommandService).executeCommand(SetSelectionsOperation.id, {
        unitId: workbook.getUnitId(),
        subUnitId: worksheet.getSheetId(),
        selections: [
          {
            range: Rectangle.clone(destRange),
            primary: {
              startRow: destRange.startRow,
              startColumn: destRange.startColumn,
              endRow: destRange.endRow,
              endColumn: destRange.endColumn,
              actualRow: next.startRow,
              actualColumn: next.startColumn,
              isMerged: destRange.isMerged,
              isMergedMainCell:
                destRange.startRow === next.startRow && destRange.startColumn === next.startColumn,
            },
          },
        ],
        type: SelectionMoveType.MOVE_END,
        reveal: true,
      })
    },
  }

  const expandCommand: ICommand<IJumpParams> = {
    id: EXPAND_JUMP_COMMAND_ID,
    type: CommandType.COMMAND,
    handler: (accessor, params) => {
      if (!params) return false
      const target = getSheetCommandTarget(accessor.get(IUniverInstanceService))
      if (!target) return false
      const { worksheet, unitId, subUnitId } = target
      const selection = accessor.get(SheetsSelectionsService).getCurrentLastSelection()
      if (!selection) return false
      const { direction } = params
      const { range: startRange, primary } = selection
      // Without a primary (cannot happen from the grid) the top-left cell
      // stands in for the active cell.
      const active: IRange = primary
        ? {
            startRow: primary.startRow,
            endRow: primary.endRow,
            startColumn: primary.startColumn,
            endColumn: primary.endColumn,
          }
        : {
            startRow: startRange.startRow,
            endRow: startRange.startRow,
            startColumn: startRange.startColumn,
            endColumn: startRange.startColumn,
          }
      const destRange = excelExpandRange(startRange, active, direction, worksheet)
      if (!destRange) return false
      if (selection.range.rangeType !== undefined) destRange.rangeType = selection.range.rangeType
      if (Rectangle.equals(destRange, startRange)) return false
      const commandService = accessor.get(ICommandService)
      const applied = commandService.syncExecuteCommand(SetSelectionsOperation.id, {
        unitId,
        subUnitId,
        type: SelectionMoveType.MOVE_END,
        selections: [{ range: destRange, primary }],
        reveal: true,
      })
      // `reveal` scrolls to `primary` — the anchor, which never moves while
      // extending — so upstream pairs its ExpandSelectionCommand with a scroll
      // controller listener that follows the moving edge. That listener keys
      // on upstream's command id and never fires for this override, leaving
      // the viewport behind the growing selection (user report:
      // Ctrl+Shift+Down extended B2:B65 with no scroll). Reveal the moving
      // edge ourselves; the scroll no-ops when it is already visible.
      if (applied) {
        const { row, column } = getExpandFocusCell(destRange, primary, direction)
        commandService.syncExecuteCommand(ScrollToCellOperation.id, {
          unitId,
          subUnitId,
          range: {
            startRow: row,
            endRow: row,
            startColumn: column,
            endColumn: column,
            rangeType: RANGE_TYPE.NORMAL,
          },
        })
      }
      return applied
    },
  }

  // registrations live for the app lifetime (one workbook per window)
  commandService.registerCommand(moveCommand)
  commandService.registerCommand(expandCommand)

  const directions: Array<[Direction, KeyCode]> = [
    [Direction.DOWN, KeyCode.ARROW_DOWN],
    [Direction.UP, KeyCode.ARROW_UP],
    [Direction.LEFT, KeyCode.ARROW_LEFT],
    [Direction.RIGHT, KeyCode.ARROW_RIGHT],
  ]
  for (const [direction, keyCode] of directions) {
    const move: IShortcutItem<IJumpParams> = {
      id: MOVE_JUMP_COMMAND_ID,
      // outranks Univer's own items on the same binding; when the
      // precondition fails the dispatcher falls through to upstream
      priority: 100,
      binding: keyCode | MetaKeys.CTRL_COMMAND,
      preconditions: whenSheetEditorFocused,
      staticParameters: { direction },
    }
    const expand: IShortcutItem<IJumpParams> = {
      id: EXPAND_JUMP_COMMAND_ID,
      priority: 100,
      binding: keyCode | MetaKeys.CTRL_COMMAND | MetaKeys.SHIFT,
      preconditions: whenSheetEditorFocused,
      staticParameters: { direction },
    }
    shortcutService.registerShortcut(move)
    shortcutService.registerShortcut(expand)
  }
}

/** exported for tests */
export const _internals = {
  excelCellHasValue,
  excelExpandRange,
  findNextGapRange,
  getExpandFocusCell,
  MOVE_JUMP_COMMAND_ID,
  EXPAND_JUMP_COMMAND_ID,
}
