import { describe, expect, it } from 'vitest'

import { createEditJournal, recordPivotAdd } from '../src/renderer/edit-journal'
import { pivotSelectionKey, type PivotActionContext } from '../src/renderer/pivot-actions'
import type { LazyWorkbookState } from '../src/renderer/univer-state'
import type { WorkbookPivotAdd } from '../src/shared/desktop-api'

/// Cursor on `sheetId` at (row, column); the workbook file knows only s1.
function contextAt(state: LazyWorkbookState, sheetId: string, row: number, column: number) {
  const range = {
    getRow: () => row,
    getColumn: () => column,
    getHeight: () => 1,
    getWidth: () => 1,
  }
  const workbook = {
    getActiveSheet: () => ({ getSheetId: () => sheetId }),
    getActiveRange: () => range,
  }
  return {
    univerRef: { current: { univerAPI: { getActiveWorkbook: () => workbook } } },
    lazyWorkbookRef: { current: state },
  } as unknown as PivotActionContext
}

describe('pivotSelectionKey', () => {
  it('finds a pivot created on a worksheet added this session (New Worksheet placement)', () => {
    const state = {
      file: { sheets: [{ id: 's1', pivotTables: [] }] },
      pivotDefinitions: new Map(),
      editJournal: createEditJournal(),
    } as unknown as LazyWorkbookState
    state.editJournal.sheets.added.set('s2', { name: 'Sheet1' })
    recordPivotAdd(state.editJournal, {
      sheetId: 's2',
      sourceSheetId: 's1',
      sourceArea: { startRow: 0, startColumn: 0, endRow: 2, endColumn: 2 },
      location: { startRow: 2, startColumn: 0, endRow: 5, endColumn: 1 },
      name: 'PivotTable1',
      fieldNames: ['Region', 'Revenue', 'Units'],
      rowFieldIndices: [0],
      rowItems: ['East', 'West'],
      values: [{ fieldIndex: 1, agg: 'sum' }],
    } as WorkbookPivotAdd)

    expect(pivotSelectionKey(contextAt(state, 's2', 3, 1))).toBe('session:PivotTable1')
    expect(pivotSelectionKey(contextAt(state, 's2', 9, 1))).toBeNull()
  })
})
