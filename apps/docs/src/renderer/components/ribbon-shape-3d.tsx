import type { Editor } from '@tiptap/core'
import type { Shape3dPatch } from '@genoffice/docx-engine'
import { selectedShape3d } from '../editor/shape-3d-edit'
import {
  SHAPE_BEVELS,
  SHAPE_ROTATIONS,
  bevelPick,
  currentBevel,
  currentCamera,
  rotationPick,
} from '../editor/shape-3d-presets'
import { useI18n } from '../i18n/locale'
import type { ActionCommandId } from '../../shared/commands'
import { IconBevel, IconCaret, IconRotate3d } from './icons'
import { useRunCommand } from './ribbon-command'
import { BIG, toggleDropdown, type SetDropdown } from './ribbon-tabs'

/**
 * Shape Format > 3-D Effects: Word's Bevel and 3-D Rotation galleries (Shape
 * Effects), each with its way into Format Shape's 3-D options.
 */
export function Shape3dGroup({
  editor,
  hasDoc,
  dropdown,
  setDropdown,
}: {
  editor: Editor
  hasDoc: boolean
  dropdown: string | null
  setDropdown: SetDropdown
}) {
  const { t } = useI18n()
  const runCommand = useRunCommand()
  const selected = hasDoc ? selectedShape3d(editor) : null
  const scene = selected?.scene3d
  const pick = (id: ActionCommandId, payload?: string) => {
    runCommand(id, payload)
    setDropdown(() => null)
  }
  const pick3d = (patch: Shape3dPatch) => pick('shape-3d', JSON.stringify(patch))
  const bevel = currentBevel(scene)
  const camera = currentCamera(scene)
  return (
    <div className="ribbon-group">
      <div className="ribbon-group-items">
        <div className="rb-split-wrap">
          <button
            className="rb-big"
            data-icon={1}
            disabled={!selected}
            data-tip={t('ribbonFxBevel')}
            onClick={() => toggleDropdown(setDropdown, 'shape-bevel')}
          >
            <span className="rb-big-icon">
              <IconBevel size={BIG} />
              <IconCaret />
            </span>
            <span>{t('ribbonFxBevel')}</span>
          </button>
          {dropdown === 'shape-bevel' && (
            <div data-rb-panel="" className="layout-menu layout-menu-scroll shape-3d-menu">
              <div className="layout-menu-head">{t('ribbonFxNoBevel')}</div>
              <button className={bevel ? '' : 'active'} onClick={() => pick3d(bevelPick(null))}>
                {t('paneEffNone')}
              </button>
              <div className="layout-menu-head">{t('ribbonFxBevel')}</div>
              {SHAPE_BEVELS.map(([prst, label]) => (
                <button
                  key={prst}
                  className={bevel === prst ? 'active' : ''}
                  data-bevel={prst}
                  onClick={() => pick3d(bevelPick(prst))}
                >
                  {t(label)}
                </button>
              ))}
              <div className="rb-menu-sep" />
              <button onClick={() => pick('shape-3d-options')}>{t('ribbonFx3dOptions')}</button>
            </div>
          )}
        </div>
        <div className="rb-split-wrap">
          <button
            className="rb-big"
            data-icon={1}
            disabled={!selected}
            data-tip={t('ribbonFx3dRotation')}
            onClick={() => toggleDropdown(setDropdown, 'shape-rotation-3d')}
          >
            <span className="rb-big-icon">
              <IconRotate3d size={BIG} />
              <IconCaret />
            </span>
            <span>{t('ribbonFx3dRotation')}</span>
          </button>
          {dropdown === 'shape-rotation-3d' && (
            <div data-rb-panel="" className="layout-menu layout-menu-scroll shape-3d-menu">
              <div className="layout-menu-head">{t('ribbonFxNoRotation')}</div>
              <button className={camera ? '' : 'active'} onClick={() => pick3d(rotationPick(null))}>
                {t('paneEffNone')}
              </button>
              {SHAPE_ROTATIONS.map((group) => [
                <div key={group.title} className="layout-menu-head">
                  {t(group.title)}
                </div>,
                ...group.cameras.map(([prst, label]) => (
                  <button
                    key={prst}
                    className={camera === prst ? 'active' : ''}
                    data-camera={prst}
                    onClick={() => pick3d(rotationPick(prst))}
                  >
                    {t(label)}
                  </button>
                )),
              ])}
              <div className="rb-menu-sep" />
              <button onClick={() => pick('shape-3d-options')}>
                {t('ribbonFx3dRotationOptions')}
              </button>
            </div>
          )}
        </div>
      </div>
      <div className="ribbon-group-label">{t('ribbonShape3d')}</div>
    </div>
  )
}
