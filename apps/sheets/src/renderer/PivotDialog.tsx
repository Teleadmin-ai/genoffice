import { useState } from 'react'

import { useI18n } from './i18n/locale'
import { useModalDialog } from './modal-dialog'

/// Create PivotTable: source range (from the selection) and where the report
/// goes — a new worksheet (Excel's default) or a cell of the active sheet. The
/// layout itself is edited in the PivotTable Fields pane that opens once the
/// pivot exists, like Excel.

export type {
  OoXmlPivotConfig,
  PivotField,
  PivotGroupingOption,
  PivotLabelFilterOption,
  PivotValueFilterOption,
  PivotValueSpec,
} from './pivot-field-model'

/// Excel's "Choose where you want the PivotTable report to be placed".
export type PivotPlacement =
  { readonly kind: 'new-sheet' } | { readonly kind: 'existing-sheet'; readonly targetCell: string }

export interface PivotCreateRequest {
  readonly sourceRange: string
  readonly placement: PivotPlacement
}

export function PivotDialog({
  hasFields,
  sourceRange,
  onCreate,
  onClose,
}: {
  readonly hasFields: boolean
  readonly sourceRange: string
  /// Returns an error message, or null on success.
  readonly onCreate: (request: PivotCreateRequest) => string | null
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [placement, setPlacement] = useState<PivotPlacement['kind']>('new-sheet')
  const [targetCell, setTargetCell] = useState('')
  const [error, setError] = useState<string | null>(null)
  const modal = useModalDialog(onClose)
  return (
    <div className="dialog-backdrop" onClick={onClose}>
      <div
        className="format-cells-dialog pivot-dialog"
        role="dialog"
        {...modal}
        aria-label={t('dlgPivotCreateTitle')}
        style={{ minWidth: 380 }}
        onClick={(event) => event.stopPropagation()}
      >
        <header>{t('dlgPivotCreateTitle')}</header>
        {!hasFields ? (
          <p className="dialog-note">{t('dlgPivotNoFields')}</p>
        ) : (
          <div className="dialog-grid">
            <label>
              {t('dlgPivotSourceRange')}
              <input type="text" className="cell-input" value={sourceRange} readOnly />
            </label>
            <p className="dialog-note dialog-span">{t('dlgPivotPlacement')}</p>
            <label className="dialog-check">
              <input
                type="radio"
                name="pivot-placement"
                checked={placement === 'new-sheet'}
                onChange={() => setPlacement('new-sheet')}
              />
              {t('dlgPivotNewSheet')}
            </label>
            <label className="dialog-check">
              <input
                type="radio"
                name="pivot-placement"
                checked={placement === 'existing-sheet'}
                onChange={() => setPlacement('existing-sheet')}
              />
              {t('dlgPivotExistingSheet')}
            </label>
            <label>
              {t('dlgPivotTargetCell')}
              <input
                type="text"
                className="cell-input"
                placeholder={t('dlgPivotTargetPlaceholder')}
                value={targetCell}
                disabled={placement !== 'existing-sheet'}
                onChange={(event) => setTargetCell(event.target.value.toUpperCase())}
                style={{ width: 80 }}
              />
            </label>
            <p className="dialog-note dialog-span">{t('dlgPivotCreateHint')}</p>
          </div>
        )}
        {error && (
          <p className="dialog-note dialog-error" role="alert">
            {error}
          </p>
        )}
        <div className="dialog-actions">
          <button className="secondary" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          {hasFields && (
            <button
              className="primary-action"
              onClick={() => {
                const failure = onCreate({
                  sourceRange,
                  placement:
                    placement === 'new-sheet'
                      ? { kind: 'new-sheet' }
                      : { kind: 'existing-sheet', targetCell: targetCell.trim() || 'A1' },
                })
                if (failure !== null) setError(failure)
                else onClose()
              }}
            >
              {t('dlgCreate')}
            </button>
          )}
        </div>
      </div>
    </div>
  )
}
