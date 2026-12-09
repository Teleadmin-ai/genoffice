/**
 * Format Shape > 3-D Format and 3-D Rotation on the selected shape, and
 * Format Picture's on the selected picture: the command payload that carries
 * an edit, and the edit itself. The model change is Slides'
 * (applyShape3dPatch over pptx-engine's patchScene3dModel); the save writes
 * only the parts that changed (convert.ts textboxStylesPatch, imagePatchOf,
 * and the picture-in-a-line path).
 */
import type { Editor } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import { NodeSelection } from '@tiptap/pm/state'
import {
  applyShape3dPatch,
  has3dPatch,
  singlePictureSpPr,
  type Shape3dPatch,
  type TextboxDisplay,
  type TextboxScene3D,
} from '@genoffice/docx-engine'
import { cameraPresetRot } from '../../../../../packages/pptx-render/src/scene3d'
import { isStraightLineKind } from './shape-svg'
import { selectedBoxIndex } from './selected-box'
import { SHAPE_BEVELS, ST_LIGHT_DIRS, ST_LIGHT_RIGS, ST_MATERIALS } from './shape-3d-presets'

/** one edit: the 3-D parts it sets (null takes a part off) and Keep text flat */
export interface Shape3dEdit {
  patch: Shape3dPatch
  flatText?: boolean
}

const COLOR_RE = /^#?[0-9A-Fa-f]{6}$/
/** EMU lengths: Word's 3-D Format boxes stop at 1584 pt */
const MAX_EMU = 1584 * 12700
/** 60000ths of a degree */
const FULL_TURN = 21600000
/** ST_FOVAngle: a field of view stops at 180 degrees */
const MAX_FOV = 10800000

const record = (v: unknown): v is Record<string, unknown> =>
  typeof v === 'object' && v !== null && !Array.isArray(v)
const emu = (v: unknown): number | undefined =>
  typeof v === 'number' && Number.isFinite(v) && v >= 0 && v <= MAX_EMU ? Math.round(v) : undefined
const angle = (v: unknown): number | undefined =>
  typeof v === 'number' && Number.isFinite(v)
    ? ((Math.round(v) % FULL_TURN) + FULL_TURN) % FULL_TURN
    : undefined
/** a name of the schema's list: the file holds no other */
const oneOf =
  (list: readonly string[]) =>
  (v: unknown): string | undefined =>
    typeof v === 'string' && list.includes(v) ? v : undefined
const camera = (v: unknown): string | undefined =>
  typeof v === 'string' && cameraPresetRot(v) ? v : undefined
const bevelName = oneOf(SHAPE_BEVELS.map(([prst]) => prst))
const material = oneOf(ST_MATERIALS)
const lightRig = oneOf(ST_LIGHT_RIGS)
const lightDir = oneOf(ST_LIGHT_DIRS)
const fovOf = (v: unknown): number | undefined =>
  typeof v === 'number' && Number.isFinite(v) && v >= 0 && v <= MAX_FOV ? Math.round(v) : undefined
const color = (v: unknown): string | undefined =>
  typeof v === 'string' && COLOR_RE.test(v) ? `#${v.replace(/^#/, '').toUpperCase()}` : undefined

function rotOf(v: unknown): { lat: number; lon: number; rev: number } | undefined | false {
  if (v === undefined) return undefined
  if (!record(v)) return false
  const lat = angle(v.lat ?? 0)
  const lon = angle(v.lon ?? 0)
  const rev = angle(v.rev ?? 0)
  return lat === undefined || lon === undefined || rev === undefined ? false : { lat, lon, rev }
}

function bevelOf(v: unknown): Shape3dPatch['bevel'] | false {
  if (v === null) return null
  if (!record(v)) return false
  const prst = bevelName(v.prst)
  const w = v.w === undefined ? 76200 : emu(v.w)
  const h = v.h === undefined ? 76200 : emu(v.h)
  return prst && w !== undefined && h !== undefined ? { prst, w, h } : false
}

/**
 * The edit a 'shape-3d' payload names: JSON whose keys are Shape3dPatch's
 * (null takes that part off) and flatText. Null when the payload is not one,
 * or names a value the file could not hold; nothing of a bad payload applies.
 */
export function shape3dEditOf(payload: string | undefined): Shape3dEdit | null {
  if (!payload) return null
  let raw: unknown
  try {
    raw = JSON.parse(payload)
  } catch {
    return null
  }
  if (!record(raw)) return null
  const patch: Shape3dPatch = {}
  for (const [key, v] of Object.entries(raw)) {
    switch (key) {
      case 'camera': {
        if (v === null) {
          patch.camera = null
          break
        }
        if (!record(v)) return null
        const prst = camera(v.prst)
        const rot = rotOf(v.rot)
        const fov = v.fov === undefined ? undefined : fovOf(v.fov)
        if (!prst || rot === false || (v.fov !== undefined && fov === undefined)) return null
        patch.camera = { prst, ...(rot ? { rot } : {}), ...(fov ? { fov } : {}) }
        break
      }
      case 'lightRig': {
        if (v === null) {
          patch.lightRig = null
          break
        }
        if (!record(v)) return null
        const rig = lightRig(v.rig)
        const dir = v.dir === undefined ? 't' : lightDir(v.dir)
        const rot = rotOf(v.rot)
        if (!rig || !dir || rot === false) return null
        patch.lightRig = { rig, dir, ...(rot ? { rot } : {}) }
        break
      }
      case 'bevel':
      case 'bevelBottom': {
        const bevel = bevelOf(v)
        if (bevel === false) return null
        patch[key] = bevel
        break
      }
      case 'material': {
        if (v !== null && !material(v)) return null
        patch.material = v === null ? null : material(v)!
        break
      }
      case 'extrusion': {
        if (v !== null && emu(v) === undefined) return null
        patch.extrusion = v === null ? null : emu(v)!
        break
      }
      case 'extrusionColor': {
        if (v !== null && !color(v)) return null
        patch.extrusionColor = v === null ? null : color(v)!
        break
      }
      case 'contour': {
        if (v === null) {
          patch.contour = null
          break
        }
        if (!record(v)) return null
        const w = emu(v.w ?? 0)
        const c = color(v.color ?? '#000000')
        if (w === undefined || !c) return null
        patch.contour = { w, color: c }
        break
      }
      case 'z': {
        // Distance from ground: either side of the ground, as far as a depth may reach
        if (v !== null && (typeof v !== 'number' || !Number.isFinite(v) || Math.abs(v) > MAX_EMU))
          return null
        patch.z = v === null ? null : Math.round(v)
        break
      }
      case 'flatText':
        if (typeof v !== 'boolean') return null
        break
      default:
        return null
    }
  }
  const flatText = typeof raw.flatText === 'boolean' ? raw.flatText : undefined
  if (!has3dPatch(patch) && flatText === undefined) return null
  return { patch, ...(flatText !== undefined ? { flatText } : {}) }
}

/**
 * A box Format Shape's 3-D applies to: a shape or a text box, not a line, not
 * one kept read-only; and a picture drawn as a box of its paragraph (read-only
 * for its text alone) whose drawing holds it alone. Not a member of a group,
 * shape or picture: the save finds a box by its own drawing, which a group's
 * members share, so an edit would be shown and then lost (a group's 3-D is
 * still drawn).
 */
export function takes3d(box: TextboxDisplay | undefined): boolean {
  if (!box || box.grouped || isStraightLineKind(box.prst)) return false
  if (box.picture) return box.drawingIndex !== undefined && !box.no3d
  return !box.readOnly
}

/**
 * Whether a picture node takes Format Picture's 3-D: a picture in a line of
 * text or an image block whose drawing has one DrawingML picture of its own
 * to write it into (singlePictureSpPr). A legacy VML picture, an embedded
 * object's preview, a rule or a picture group would show the edit and lose
 * it on save. A picture put in here has no drawing yet: the one it is given
 * takes it.
 */
export function pictureNodeTakes3d(node: PmNode): boolean {
  if (node.type.name === 'docInlineImage') {
    // a rule has no picture; a picture group's members are drawn flat as its layers
    if (node.attrs.rule || node.attrs.layers || !node.attrs.dataUrl) return false
    return !node.attrs.xml || singlePictureSpPr(String(node.attrs.xml)) !== undefined
  }
  if (node.type.name === 'docProtected' && node.attrs.blockType === 'image')
    return !!node.attrs.imageDataUrl && !node.attrs.imageNo3d
  return false
}

/** the selected box Format Shape's 3-D reads and writes, if the selection is one */
export function selected3dBox(
  editor: Editor,
): { boxes: TextboxDisplay[]; index: number; box: TextboxDisplay } | null {
  const boxes = editor.getAttributes('docProtected')?.textboxes as TextboxDisplay[] | null
  if (!Array.isArray(boxes) || boxes.length === 0) return null
  const index = selectedBoxIndex(editor.state)
  const box = boxes[index]
  return box && takes3d(box) ? { boxes, index, box } : null
}

/** a picture of the text Format Picture's 3-D applies to: one picture, not a rule nor a group's */
interface Picture3dTarget {
  pos: number
  /** the 3-D attribute of its node: a picture in a line of text, or an image block */
  key: 'scene3d' | 'imageScene3d'
  attrs: Record<string, unknown>
}

export function selected3dPicture(editor: Editor): Picture3dTarget | null {
  const sel = editor.state.selection
  if (!(sel instanceof NodeSelection)) return null
  const { node } = sel
  if (!pictureNodeTakes3d(node)) return null
  return {
    pos: sel.from,
    key: node.type.name === 'docInlineImage' ? 'scene3d' : 'imageScene3d',
    attrs: node.attrs,
  }
}

/**
 * The selected shape's or picture's 3-D; null when nothing that takes 3-D is
 * selected. `picture`: there is no text to keep flat.
 */
export function selectedShape3d(
  editor: Editor,
): { scene3d: TextboxScene3D | undefined; picture?: true } | null {
  const picture = selected3dPicture(editor)
  if (picture)
    return {
      scene3d: (picture.attrs[picture.key] as TextboxScene3D | null) ?? undefined,
      picture: true,
    }
  const sel = selected3dBox(editor)
  if (!sel) return null
  return sel.box.picture
    ? { scene3d: sel.box.scene3d, picture: true }
    : { scene3d: sel.box.scene3d }
}

/**
 * The box after an edit: its 3-D patched, Keep text flat set where there is
 * 3-D to keep it from and text to keep (a picture box has none: the file
 * would not hold it).
 */
export function boxWith3d(box: TextboxDisplay, edit: Shape3dEdit): TextboxDisplay {
  const { scene3d: cur, ...rest } = box
  let next = has3dPatch(edit.patch) ? applyShape3dPatch(cur, edit.patch) : cur
  if (next && edit.flatText !== undefined && !box.picture) {
    const { flatText: _was, ...scene } = next
    next = edit.flatText ? { ...scene, flatText: true } : scene
  }
  return next ? { ...rest, scene3d: next } : rest
}

/** Format Shape's 3-D on the selected shape, Format Picture's on the selected picture; false when there is none to take it */
export function setSelectedShape3d(editor: Editor, edit: Shape3dEdit): boolean {
  const picture = selected3dPicture(editor)
  if (picture) {
    if (!editor.isEditable || !has3dPatch(edit.patch)) return false
    const cur = (picture.attrs[picture.key] as TextboxScene3D | null) ?? undefined
    const next = applyShape3dPatch(cur, edit.patch) ?? null
    const { state, view } = editor
    const tr = state.tr.setNodeMarkup(picture.pos, undefined, {
      ...picture.attrs,
      [picture.key]: next,
    })
    view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, picture.pos)))
    return true
  }
  // what is being typed into the box goes into its model first, or the new model would overwrite it
  window.dispatchEvent(new Event('ai-docs-commit-tables'))
  const sel = selected3dBox(editor)
  if (!sel || !editor.isEditable) return false
  const box = boxWith3d(sel.box, edit)
  return editor
    .chain()
    .focus()
    .updateAttributes('docProtected', {
      textboxes: sel.boxes.map((b, i) => (i === sel.index ? box : b)),
    })
    .run()
}
