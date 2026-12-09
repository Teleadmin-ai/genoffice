/**
 * Format Shape > 3-D Format and 3-D Rotation of a Word shape: the edits a box's
 * TextboxScene3D takes and the markup they write. The rules are Slides' own
 * (pptx-engine effects-xml): the same Shape3dPatch, the same pairing of
 * a:scene3d with a:sp3d, so a shape edited in either app reads back alike.
 */
import {
  has3dPatch,
  isDefaultScene,
  patch3dXml,
  patchScene3dModel,
  type Shape3dPatch,
} from '@genoffice/pptx-engine/effects-xml'
import type { Scene3D } from '@genoffice/pptx-engine'
import type { TextboxScene3D } from './types'

export { has3dPatch, isDefaultScene, patch3dXml, type Shape3dPatch }

type Rot = { lat: number; lon: number; rev: number }
type Bevel = { wEmu: number; hEmu: number; preset: string }

const same = (a: unknown, b: unknown): boolean =>
  JSON.stringify(a ?? null) === JSON.stringify(b ?? null)
const rot = (r: Rot | undefined): Rot | undefined =>
  r ? { lat: r.lat, lon: r.lon, rev: r.rev } : undefined
const bevelPatch = (b: Bevel | undefined) => (b ? { prst: b.preset, w: b.wEmu, h: b.hEmu } : null)
/** the model keeps 'RRGGBB'; Slides' patch takes '#RRGGBB' */
const hash = (hex: string): string => (hex.startsWith('#') ? hex : `#${hex}`)
const bare = (hex: string): string => hex.replace(/^#/, '').slice(0, 6).toUpperCase()

const cameraOf = (s: TextboxScene3D | undefined) =>
  s ? { prst: s.cameraPreset, rot: rot(s.cameraRot), fov: s.cameraFov || undefined } : undefined
const rigOf = (s: TextboxScene3D | undefined) =>
  s ? { rig: s.lightRig ?? 'threePt', dir: s.lightDir ?? 't', rot: rot(s.lightRot) } : undefined

/**
 * What turns the 3-D of `was` into that of `now`: only the parts that differ,
 * so the parts the edit left alone keep their bytes in the file. A `was` that
 * came from the theme effect style is not in the shape's own markup, so every
 * part of `now` is written.
 */
export function shape3dPatchOf(
  was: TextboxScene3D | undefined,
  now: TextboxScene3D | undefined,
): Shape3dPatch {
  const base = was?.themed ? undefined : was
  // the theme's 3-D is not in the shape: taking it off has to be written out
  if (was?.themed && !now)
    return {
      camera: null,
      lightRig: null,
      bevel: null,
      bevelBottom: null,
      material: null,
      extrusion: null,
      extrusionColor: null,
      contour: null,
      z: null,
    }
  const patch: Shape3dPatch = {}
  const camera = cameraOf(now)
  if (!same(cameraOf(base), camera))
    patch.camera = camera
      ? {
          prst: camera.prst,
          ...(camera.rot ? { rot: camera.rot } : {}),
          ...(camera.fov ? { fov: camera.fov } : {}),
        }
      : null
  const rig = rigOf(now)
  if (!same(rigOf(base), rig))
    patch.lightRig = rig
      ? { rig: rig.rig, dir: rig.dir, ...(rig.rot ? { rot: rig.rot } : {}) }
      : null
  if (!same(base?.bevelTop, now?.bevelTop)) patch.bevel = bevelPatch(now?.bevelTop)
  if (!same(base?.bevelBottom, now?.bevelBottom)) patch.bevelBottom = bevelPatch(now?.bevelBottom)
  if (!same(base?.material, now?.material)) patch.material = now?.material ?? null
  if (!same(base?.extrusionEmu || undefined, now?.extrusionEmu || undefined))
    patch.extrusion = now?.extrusionEmu || null
  if (!same(base?.extrusionColor, now?.extrusionColor))
    patch.extrusionColor = now?.extrusionColor ? hash(now.extrusionColor) : null
  if (!same(base?.contour, now?.contour))
    patch.contour = now?.contour ? { w: now.contour.wEmu, color: hash(now.contour.color) } : null
  if (!same(base?.zEmu || undefined, now?.zEmu || undefined)) patch.z = now?.zEmu || null
  return patch
}

function toSlides(s: TextboxScene3D): Scene3D {
  const { flatText: _flat, themed: _themed, extrusionColor, contour, ...rest } = s
  return {
    ...rest,
    ...(extrusionColor ? { extrusionColor: hash(extrusionColor) } : {}),
    ...(contour ? { contour: { wEmu: contour.wEmu, color: hash(contour.color) } } : {}),
  } as Scene3D
}

/**
 * The box's 3-D after a patch, as a reopen of the saved file reads it back;
 * undefined once nothing of the 3-D is left. Keep text flat is not part of
 * the patch and stays as it was.
 */
export function applyShape3dPatch(
  cur: TextboxScene3D | undefined,
  patch: Shape3dPatch,
): TextboxScene3D | undefined {
  const next = patchScene3dModel(cur ? toSlides(cur) : undefined, patch)
  if (!next) return undefined
  const { extrusionColor, contour, ...rest } = next
  const out: TextboxScene3D = { ...(rest as Omit<TextboxScene3D, 'extrusionColor' | 'contour'>) }
  if (extrusionColor) out.extrusionColor = bare(String(extrusionColor))
  if (contour) out.contour = { wEmu: contour.wEmu, color: bare(String(contour.color)) }
  if (cur?.flatText) out.flatText = true
  return out
}

/** the default scene a flat shape is left with when its theme effect style is 3-D */
const FLAT_OVER_THEME =
  '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d><a:sp3d/>'

/** the end of a wps:spPr / pic:spPr's own children: before its a:extLst, else before the close tag */
function spPrTail(spPr: string): number {
  const close = spPr.lastIndexOf('</')
  const body = spPr.slice(0, close)
  const ext = /<a:extLst>(?:(?!<a:extLst>)[\s\S])*<\/a:extLst>\s*$/.exec(body)
  return ext ? ext.index : close
}

/** a top-level child of an spPr slice: a:scene3d or a:sp3d, self-closed or not */
function childSlice(spPr: string, name: 'a:scene3d' | 'a:sp3d'): string | undefined {
  const open = new RegExp(`<${name}\\b[^>]*?(/?)>`).exec(spPr)
  if (!open) return undefined
  if (open[1] === '/') return open[0]
  const end = spPr.indexOf(`</${name}>`, open.index)
  return end < 0 ? undefined : spPr.slice(open.index, end + name.length + 3)
}

/**
 * A wps:spPr (or pic:spPr) slice with its a:scene3d / a:sp3d patched. Both go
 * back after the fill, line and effects, before the slice's own a:extLst, as
 * the schema orders them. `overTheme`: the shape's theme effect style is 3-D,
 * so the shape states both parts: a flat scene and an empty a:sp3d when it is
 * left flat, an empty a:sp3d when it keeps a scene with no 3-D format.
 */
export function patchSpPr3d(spPr: string, patch: Shape3dPatch, overTheme = false): string {
  if (!has3dPatch(patch)) return spPr
  const scene = childSlice(spPr, 'a:scene3d')
  const sp3d = childSlice(spPr, 'a:sp3d')
  let rest = spPr
  if (scene) rest = rest.replace(scene, '')
  if (sp3d) rest = rest.replace(sp3d, '')
  const next = patch3dXml(scene, sp3d, patch)
  // over a 3-D theme style both parts are stated, or the style's would show through
  const markup =
    next.scene3d || next.sp3d
      ? next.scene3d + (next.sp3d || (overTheme ? '<a:sp3d/>' : ''))
      : overTheme
        ? FLAT_OVER_THEME
        : ''
  if (!markup) return rest
  const at = spPrTail(rest)
  return rest.slice(0, at) + markup + rest.slice(at)
}

/**
 * Keep text flat on a wps:bodyPr: a:flatTx goes after the autofit and the
 * text's own 3-D, before an a:extLst; false takes it off.
 */
export function patchBodyPrFlatText(drawingXml: string, flat: boolean): string {
  const open = /<wps:bodyPr\b[^>]*?(\/?)>/.exec(drawingXml)
  if (!open) {
    return flat
      ? drawingXml.replace('</wps:wsp>', '<wps:bodyPr><a:flatTx/></wps:bodyPr></wps:wsp>')
      : drawingXml
  }
  if (open[1] === '/') {
    if (!flat) return drawingXml
    const tag = open[0].replace(/\s*\/>$/, '>')
    return drawingXml.replace(open[0], `${tag}<a:flatTx/></wps:bodyPr>`)
  }
  const end = drawingXml.indexOf('</wps:bodyPr>', open.index)
  if (end < 0) return drawingXml
  const inner = drawingXml.slice(open.index + open[0].length, end)
  const cleared = inner.replace(/<a:flatTx\b[^>]*?(?:\/>|>[\s\S]*?<\/a:flatTx>)/, '')
  let nextInner = cleared
  if (flat) {
    const ext = /<a:extLst>[\s\S]*<\/a:extLst>\s*$/.exec(cleared)
    nextInner = ext
      ? cleared.slice(0, ext.index) + '<a:flatTx/>' + cleared.slice(ext.index)
      : cleared + '<a:flatTx/>'
  }
  return drawingXml.slice(0, open.index + open[0].length) + nextInner + drawingXml.slice(end)
}

/**
 * The pic:spPr of a drawing's one picture, where its Format Picture > 3-D is
 * read and written. Undefined when the drawing holds no picture of its own
 * (a legacy VML picture, an embedded object's preview), several (a picture
 * group: each member has its own) or only an mc:Fallback one (the picture
 * Word stands in for a chart it draws itself).
 */
export function singlePictureSpPr(drawingXml: string): string | undefined {
  const all = [...drawingXml.matchAll(/<pic:spPr\b[^>]*?(?:\/>|>[\s\S]*?<\/pic:spPr>)/g)]
  if (all.length !== 1) return undefined
  const at = all[0]!.index
  const fallback = drawingXml.lastIndexOf('<mc:Fallback', at)
  if (fallback >= 0 && drawingXml.indexOf('</mc:Fallback>', fallback) > at) return undefined
  return all[0]![0]
}

/**
 * A drawing with the 3-D of its one picture patched (Format Picture > 3-D):
 * the pic:spPr takes the parts as a shape's spPr does. A drawing with no
 * such picture (singlePictureSpPr) is returned as it is.
 */
export function patchPicture3d(drawingXml: string, patch: Shape3dPatch): string {
  if (!has3dPatch(patch)) return drawingXml
  const spPr = singlePictureSpPr(drawingXml)
  if (!spPr) return drawingXml
  // a self-closed pic:spPr opens up to take the parts
  const open = spPr.endsWith('/>') ? spPr.replace(/\s*\/>$/, '></pic:spPr>') : spPr
  const at = drawingXml.indexOf(spPr)
  return drawingXml.slice(0, at) + patchSpPr3d(open, patch) + drawingXml.slice(at + spPr.length)
}
