import { useState } from 'react'
import { shape3dPatchOf, type TextboxScene3D } from '@genoffice/docx-engine'
import {
  cameraIsPerspective,
  cameraPresetFov,
  cameraPresetRot,
} from '../../../../../packages/pptx-render/src/scene3d'
import {
  SHAPE_BEVELS,
  SHAPE_LIGHT_RIGS,
  SHAPE_MATERIALS,
  SHAPE_ROTATIONS,
} from '../editor/shape-3d-presets'
import type { Shape3dEdit } from '../editor/shape-3d-edit'
import { useI18n, type StringKey } from '../i18n/locale'
import { LengthInput } from './LengthInput'
import { FormDialog } from './MenuDialogs'

/** EMU per twip: LengthInput speaks twips, the file EMU */
const EMU_PER_TWIP = 635
/** Word's 3-D Format boxes stop at 1584 pt */
const MAX_TWIPS = 1584 * 20
const ANGLE = 60000
const FLAT = 'orthographicFront'
/** a box's twips as the whole EMU the file holds, so the model is what a reopen reads */
const emuOf = (tw: number | null | undefined) => Math.round((tw ?? 0) * EMU_PER_TWIP)

type Bevel = { preset: string; wEmu: number; hEmu: number } | null
type Rot = { lat: number; lon: number; rev: number }

/** what the dialog edits: Format Shape's 3-D Format and 3-D Rotation, as the boxes show them */
export interface Draft {
  bevelTop: Bevel
  bevelBottom: Bevel
  depthEmu: number
  depthColor: string | null
  contourEmu: number
  contourColor: string | null
  material: string | null
  lightRig: string | null
  /** a:lightRig a:rot; the Angle box sets its rev */
  lightRot: Rot | null
  camera: string
  /** a:camera a:rot; null is the preset's own angles */
  rot: Rot | null
  /** a:camera fov in degrees; null is the preset's */
  fov: number | null
  flatText: boolean
  /** a:sp3d z: Distance from ground (EMU, either side of the ground) */
  zEmu: number
  /** what the shape has that the dialog has no box for, carried over unchanged */
  lightDir?: string
}

/** the boxes as they open on a shape's 3-D */
export function draftOf(s: TextboxScene3D | undefined): Draft {
  return {
    bevelTop: s?.bevelTop ? { ...s.bevelTop } : null,
    bevelBottom: s?.bevelBottom ? { ...s.bevelBottom } : null,
    depthEmu: s?.extrusionEmu ?? 0,
    depthColor: s?.extrusionColor ?? null,
    contourEmu: s?.contour?.wEmu ?? 0,
    contourColor: s?.contour?.color ?? null,
    material: s?.material ?? null,
    lightRig: s?.lightRig ?? null,
    lightRot: s?.lightRot ? { ...s.lightRot } : null,
    camera: s?.cameraPreset ?? FLAT,
    rot: s?.cameraRot ? { ...s.cameraRot } : null,
    fov: s?.cameraFov ? s.cameraFov / ANGLE : null,
    flatText: !!s?.flatText,
    zEmu: s?.zEmu ?? 0,
    ...(s?.lightDir ? { lightDir: s.lightDir } : {}),
  }
}

/** the 3-D the boxes describe, in the model the save writes from; undefined is a flat shape */
export function sceneOfDraft(d: Draft): TextboxScene3D | undefined {
  const s: TextboxScene3D = { cameraPreset: d.camera }
  if (d.rot) s.cameraRot = d.rot
  if (d.fov != null && cameraIsPerspective(d.camera)) s.cameraFov = Math.round(d.fov * ANGLE)
  if (d.lightRig) s.lightRig = d.lightRig
  if (d.lightDir) s.lightDir = d.lightDir
  if (d.lightRot) s.lightRot = d.lightRot
  if (d.lightRig || s.lightRot) {
    s.lightRig ??= 'threePt'
    s.lightDir ??= 't'
  }
  if (d.bevelTop) s.bevelTop = d.bevelTop
  if (d.bevelBottom) s.bevelBottom = d.bevelBottom
  if (d.depthEmu) s.extrusionEmu = d.depthEmu
  if (d.depthColor) s.extrusionColor = d.depthColor
  if (d.zEmu) s.zEmu = d.zEmu
  if (d.material) s.material = d.material
  if (d.contourEmu || d.contourColor)
    s.contour = { wEmu: d.contourEmu, color: d.contourColor ?? '000000' }
  if (d.flatText) s.flatText = true
  const has3d =
    s.bevelTop ||
    s.bevelBottom ||
    s.extrusionEmu ||
    s.extrusionColor ||
    s.zEmu ||
    s.material ||
    s.contour
  const flatScene = s.cameraPreset === FLAT && !s.cameraRot && !s.cameraFov && !s.lightRot
  return !has3d && flatScene && !d.lightRig ? undefined : s
}

/** degrees to 60000ths of a degree, within one turn */
const normAngle = (deg: number) => ((Math.round(deg * ANGLE) % 21600000) + 21600000) % 21600000

/** the 3-D Options edit: the parts the boxes changed, and Keep text flat */
export function shape3dEditFromDialog(was: TextboxScene3D | undefined, draft: Draft): Shape3dEdit {
  const now = sceneOfDraft(draft)
  return {
    patch: shape3dPatchOf(was, now),
    ...(!!was?.flatText !== draft.flatText ? { flatText: draft.flatText } : {}),
  }
}

/**
 * Format Shape's 3-D Format and 3-D Rotation for the selected shape, or
 * Format Picture's for the selected picture (`picture`: no text to keep flat)
 */
export function Shape3dDialog({
  current,
  picture,
  title,
  onApply,
  onClose,
}: {
  current: TextboxScene3D | undefined
  picture?: boolean
  title: string
  onApply: (edit: Shape3dEdit) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const [d, setD] = useState<Draft>(() => draftOf(current))
  // the angle box being typed into and its text, kept while it is not a number yet ('', '-')
  const [typing, setTyping] = useState<{ name: string; text: string } | null>(null)
  const set = (patch: Partial<Draft>) => setD((prev) => ({ ...prev, ...patch }))
  const shownRot = d.rot ?? cameraPresetRot(d.camera) ?? { lat: 0, lon: 0, rev: 0 }
  const setRot = (key: keyof Rot, deg: number) =>
    set({ rot: { ...shownRot, [key]: normAngle(deg) } })
  const perspective = cameraIsPerspective(d.camera)
  const known = (list: ReadonlyArray<readonly [string, StringKey, ...unknown[]]>, v: string) =>
    list.some(([k]) => k === v)

  // Word's Format Shape pane, row by row: a label and its box, the second pair
  // (Width, Size, Angle) beside the first; Height comes under Width
  const bevelRows = (which: 'bevelTop' | 'bevelBottom', label: string) => {
    const bevel = d[which]
    return (
      <>
        <span className="shape-3d-row">{label}</span>
        <select
          name={`${which}Preset`}
          aria-label={label}
          value={bevel?.preset ?? ''}
          onChange={(e) => {
            const prst = e.target.value
            const gallery = SHAPE_BEVELS.find(([p]) => p === prst)
            set({
              [which]: prst
                ? {
                    preset: prst,
                    wEmu: bevel?.wEmu ?? gallery?.[2] ?? 76200,
                    hEmu: bevel?.hEmu ?? gallery?.[3] ?? 76200,
                  }
                : null,
            })
          }}
        >
          <option value="">{t('paneEffNone')}</option>
          {bevel && !known(SHAPE_BEVELS, bevel.preset) && (
            <option value={bevel.preset}>{bevel.preset}</option>
          )}
          {SHAPE_BEVELS.map(([prst, key]) => (
            <option key={prst} value={prst}>
              {t(key)}
            </option>
          ))}
        </select>
        <span>{t('ribbonPicWidth')}</span>
        <LengthInput
          value={bevel ? bevel.wEmu / EMU_PER_TWIP : 0}
          min={0}
          max={MAX_TWIPS}
          live
          disabled={!bevel}
          ariaLabel={`${label}: ${t('ribbonPicWidth')}`}
          onCommit={(tw) => bevel && set({ [which]: { ...bevel, wEmu: emuOf(tw) } })}
        />
        <span className="shape-3d-under">{t('ribbonPicHeight')}</span>
        <LengthInput
          value={bevel ? bevel.hEmu / EMU_PER_TWIP : 0}
          min={0}
          max={MAX_TWIPS}
          live
          disabled={!bevel}
          ariaLabel={`${label}: ${t('ribbonPicHeight')}`}
          onCommit={(tw) => bevel && set({ [which]: { ...bevel, hEmu: emuOf(tw) } })}
        />
      </>
    )
  }

  const colorSizeRow = (
    row: 'depth' | 'contour',
    label: string,
    sizeLabel: string,
    color: string | null,
    emu: number,
    onColor: (hex: string) => void,
    onSize: (emu: number) => void,
  ) => (
    <>
      <span className="shape-3d-row">{label}</span>
      <input
        type="color"
        name={`${row}Color`}
        aria-label={label}
        value={`#${(color ?? '000000').toLowerCase()}`}
        onChange={(e) => onColor(e.target.value.replace('#', '').toUpperCase())}
      />
      <span>{sizeLabel}</span>
      <LengthInput
        value={emu / EMU_PER_TWIP}
        min={0}
        max={MAX_TWIPS}
        live
        ariaLabel={sizeLabel}
        onCommit={(tw) => onSize(emuOf(tw))}
      />
    </>
  )

  /** a label and its degree box, two cells of the grid; `first`: it starts a row */
  const angleCells = (
    name: string,
    label: string,
    deg: number,
    onDeg: (deg: number) => void,
    first = false,
  ) => (
    <>
      <span className={first ? 'shape-3d-row' : undefined}>{label}</span>
      <span className="size-scale-field">
        <input
          name={name}
          inputMode="decimal"
          aria-label={label}
          value={typing?.name === name ? typing.text : String(Math.round(deg * 10) / 10)}
          onChange={(e) => {
            const text = e.target.value
            setTyping({ name, text })
            const v = Number(text.replace(',', '.'))
            if (text.trim() !== '' && Number.isFinite(v)) onDeg(v)
          }}
          onBlur={() => setTyping(null)}
        />
        °
      </span>
    </>
  )

  return (
    <FormDialog
      title={title}
      name="shape-3d-dialog"
      onClose={onClose}
      onSubmit={() => {
        onClose()
        onApply(shape3dEditFromDialog(current, d))
      }}
    >
      <fieldset data-section="format">
        <legend>{t('paneEff3dFormat')}</legend>
        <div className="tco-grid shape-3d-grid">
          {bevelRows('bevelTop', t('paneEffTopBevel'))}
          {bevelRows('bevelBottom', t('paneEffBottomBevel'))}
          {colorSizeRow(
            'depth',
            t('ribbonS3dDepth'),
            t('ribbonS3dDepthSize'),
            d.depthColor,
            d.depthEmu,
            (hex) => set({ depthColor: hex }),
            (emu) => set({ depthEmu: emu }),
          )}
          {colorSizeRow(
            'contour',
            t('paneEffContour'),
            t('paneEffContourSize'),
            d.contourColor,
            d.contourEmu,
            (hex) => set({ contourColor: hex }),
            (emu) => set({ contourEmu: emu }),
          )}
          <span className="shape-3d-row">{t('ribbonS3dMaterial')}</span>
          <select
            name="material"
            aria-label={t('ribbonS3dMaterial')}
            value={d.material ?? 'warmMatte'}
            onChange={(e) => set({ material: e.target.value })}
          >
            {d.material && !known(SHAPE_MATERIALS, d.material) && (
              <option value={d.material}>{d.material}</option>
            )}
            {SHAPE_MATERIALS.map(([prst, key]) => (
              <option key={prst} value={prst}>
                {t(key)}
              </option>
            ))}
          </select>
          <span className="shape-3d-row">{t('ribbonS3dLighting')}</span>
          <select
            name="lighting"
            aria-label={t('ribbonS3dLighting')}
            value={d.lightRig ?? 'threePt'}
            onChange={(e) => set({ lightRig: e.target.value })}
          >
            {d.lightRig && !known(SHAPE_LIGHT_RIGS, d.lightRig) && (
              <option value={d.lightRig}>{d.lightRig}</option>
            )}
            {SHAPE_LIGHT_RIGS.map(([rig, key]) => (
              <option key={rig} value={rig}>
                {t(key)}
              </option>
            ))}
          </select>
          {angleCells('lightAngle', t('paneEffAngle'), (d.lightRot?.rev ?? 0) / ANGLE, (deg) =>
            set({ lightRot: { lat: 0, lon: 0, ...d.lightRot, rev: normAngle(deg) } }),
          )}
        </div>
      </fieldset>
      <fieldset data-section="rotation">
        <legend>{t('ribbonFx3dRotation')}</legend>
        <div className="tco-grid shape-3d-grid">
          <span className="shape-3d-row">{t('ribbonFx3dRotation')}</span>
          <select
            name="camera"
            className="shape-3d-wide"
            aria-label={t('ribbonFx3dRotation')}
            value={d.camera}
            // a preset brings its own angles, as Word's gallery does
            onChange={(e) => set({ camera: e.target.value, rot: null, fov: null })}
          >
            <option value={FLAT}>{t('ribbonFxNoRotation')}</option>
            {d.camera !== FLAT &&
              !SHAPE_ROTATIONS.some((g) => g.cameras.some(([p]) => p === d.camera)) && (
                <option value={d.camera}>{d.camera}</option>
              )}
            {SHAPE_ROTATIONS.map((group) => (
              <optgroup key={group.title} label={t(group.title)}>
                {group.cameras.map(([prst, key]) => (
                  <option key={prst} value={prst}>
                    {t(key)}
                  </option>
                ))}
              </optgroup>
            ))}
          </select>
          {angleCells(
            'rotX',
            t('ribbonS3dXRotation'),
            shownRot.lon / ANGLE,
            (deg) => setRot('lon', deg),
            true,
          )}
          {angleCells('rotY', t('ribbonS3dYRotation'), shownRot.lat / ANGLE, (deg) =>
            setRot('lat', deg),
          )}
          {angleCells(
            'rotZ',
            t('ribbonS3dZRotation'),
            shownRot.rev / ANGLE,
            (deg) => setRot('rev', deg),
            true,
          )}
          {perspective &&
            // a preset with no fov of its own shows the one it draws with
            angleCells(
              'fov',
              t('paneEffPerspective'),
              d.fov ?? cameraPresetFov(d.camera) ?? 45,
              (deg) => set({ fov: Math.max(0, Math.min(180, deg)) }),
            )}
          <span className="shape-3d-row">{t('ribbonS3dDistance')}</span>
          <LengthInput
            value={d.zEmu / EMU_PER_TWIP}
            min={-MAX_TWIPS}
            max={MAX_TWIPS}
            live
            ariaLabel={t('ribbonS3dDistance')}
            onCommit={(tw) => set({ zEmu: emuOf(tw) })}
          />
        </div>
        {!picture && (
          <label className="tco-check shape-3d-flat">
            <input
              type="checkbox"
              name="flatText"
              checked={d.flatText}
              onChange={(e) => set({ flatText: e.target.checked })}
            />
            {t('ribbonS3dKeepTextFlat')}
          </label>
        )}
      </fieldset>
      <div className="modal-actions shape-3d-reset">
        <button
          type="button"
          name="reset"
          onClick={() => setD({ ...draftOf(undefined), flatText: d.flatText })}
        >
          {t('ribbonS3dReset')}
        </button>
      </div>
    </FormDialog>
  )
}
