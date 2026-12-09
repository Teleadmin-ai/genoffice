/**
 * Word shapes in 3-D: Format Shape > 3-D Format / 3-D Rotation (a:scene3d +
 * a:sp3d in wps:spPr), drawn with the same projection and shading as Slides
 * (pptx-render scene3d.ts, calibrated against Office).
 *
 * The drawing is document data, not chrome: its colors are the shape's own.
 * It rides on the box as a border-image with an outset, because a tilted or
 * extruded shape reaches past its box and the box clips its content
 * (overflow: hidden for fixed-height text), while its own border image is
 * painted outside that clip. The text stays flat on the front face.
 */
import type { TextboxDisplay, TextboxScene3D } from '@genoffice/docx-engine'
import {
  bevelMaterialFaceColor,
  buildBevelFaces,
  buildExtrusion,
  contourUnderlay,
  ellipseRing,
  flattenSvgPath,
  inPlaneRotationDeg,
  outlinePath,
  roundRectRing,
  type ExtrusionRender,
  type Scene3DProps,
} from '../../../../../packages/pptx-render/src/scene3d'
import { isPillPreset } from '../../../../../packages/pptx-render/src/preset-geometry'
import { isStraightLineKind, shapePaths } from './shape-svg'

const EMU_PER_PX = 9525
const R = (v: number) => Math.round(v * 100) / 100
const px = (emu: number) => emu / EMU_PER_PX
const hex = (h: string) => `#${h.replace(/^#/, '')}`

/** the docx model in the shape Slides' renderer takes (colors with '#') */
export function scene3dProps(s: TextboxScene3D): Scene3DProps {
  return {
    ...s,
    ...(s.extrusionColor ? { extrusionColor: hex(s.extrusionColor) } : {}),
    ...(s.contour ? { contour: { wEmu: s.contour.wEmu, color: hex(s.contour.color) } } : {}),
  }
}

/** Scale a normalized (0..1) custGeom path into a w×h box, as shape-svg does. */
function scaleNormPath(d: string, w: number, h: number): string {
  let axis = 0
  return d
    .split(' ')
    .map((tok) => {
      const n = Number(tok)
      if (!Number.isFinite(n)) {
        axis = 0
        return tok
      }
      return String(R(n * (axis++ % 2 === 0 ? w : h)))
    })
    .join(' ')
}

/** The shape's outline as closed rings (local px), the input the 3-D mesh takes. */
export function outlineRings(box: TextboxDisplay, w: number, h: number): number[][] {
  const rect = [[0, 0, w, 0, w, h, 0, h]]
  const custom = box.pathData?.path ?? box.pathData?.fillPath
  // flattenSvgPath reads M/L/C/Q/Z only; an elliptical arc would be misread
  // as points, so such an outline falls back to its box
  const flatten = (d: string) => (/[Aa]/.test(d) ? rect : flattenSvgPath(d))
  let rings: number[][]
  if (custom) rings = flatten(scaleNormPath(custom, w, h))
  else if (!box.prst || box.prst === 'rect' || box.prst === 'flowChartProcess') rings = rect
  else if (box.prst === 'ellipse') rings = [ellipseRing(w, h)]
  else if (box.prst === 'roundRect' || box.prst === 'flowChartAlternateProcess')
    rings = [roundRectRing(w, h, Math.min(w, h) * 0.16667)]
  else if (isPillPreset(box.prst)) rings = [roundRectRing(w, h, Math.min(w, h) / 2)]
  else {
    const main = shapePaths(box.prst, w, h)?.main
    rings = main ? flatten(main) : rect
  }
  rings = rings.filter((r) => r.length >= 6)
  if (!rings.length) rings = rect
  if (!box.flipH && !box.flipV) return rings
  // a:xfrm flips mirror the outline about the middle of its box
  return rings.map((ring) =>
    ring.map((v, i) => (i % 2 === 0 ? (box.flipH ? w - v : v) : box.flipV ? h - v : v)),
  )
}

/**
 * The turn a box is drawn at: its own a:xfrm rot plus the in-plane turn of a
 * camera that only revolves it (a:camera a:rot rev), which Word adds on top.
 * One source for the box and the editor's rotator, so both turn alike.
 */
export function boxTurnDeg(box: TextboxDisplay): number {
  const own = box.rotDeg ?? 0
  if (!box.scene3d || isStraightLineKind(box.prst) || box.fillImageDataUrl) return own
  const spin = inPlaneRotationDeg(scene3dProps(box.scene3d)) ?? 0
  return own + spin
}

export interface Shape3dRender {
  /** the shaded faces; absent when the shape stays flat */
  extrusion?: ExtrusionRender
  /** the flat face's fill once the material and light have tinted it (hex without '#') */
  tintedFill?: string
}

/**
 * The 3-D of a box, following Slides' adapter (pptx-render build-slide
 * applyScene3D): a camera that only turns the shape in its plane keeps it
 * flat (boxTurnDeg turns it), with bevel bands when it has a top bevel;
 * anything tilted or deep is meshed, projected and shaded.
 */
export function shape3dRender(box: TextboxDisplay, w: number, h: number): Shape3dRender | null {
  if (!box.scene3d || w <= 0 || h <= 0) return null
  // lines keep their stroke rendering; a picture front needs the bitmap path
  // Slides has (relief), not wired here yet
  if (isStraightLineKind(box.prst) || box.fillImageDataUrl) return null
  const scene = scene3dProps(box.scene3d)
  const rings = outlineRings(box, w, h)
  const filled = !!box.fill
  const frontColor = box.fill ? hex(box.fill) : '#FFFFFF'
  const stroke = box.borderColor
    ? { strokeColor: hex(box.borderColor), strokeWidthPx: box.borderWidthPx ?? 0.75 }
    : {}
  const depthPx = px(scene.extrusionEmu ?? 0)
  const spin = inPlaneRotationDeg(scene)
  if (spin != null) {
    // the turn itself is boxTurnDeg's
    const out: Shape3dRender = {}
    if (depthPx <= 0 && filled) {
      const bevel = scene.bevelTop
        ? buildBevelFaces({
            rings,
            w,
            h,
            scene,
            frontColor,
            bevelPx: px(scene.bevelTop.wEmu),
            ...stroke,
          })
        : null
      if (bevel) out.extrusion = bevel
      else {
        const tinted = bevelMaterialFaceColor(frontColor, scene)
        if (tinted.toUpperCase() !== frontColor.toUpperCase()) out.tintedFill = tinted.slice(1)
      }
    }
    if (scene.contour && scene.contour.wEmu > 0 && filled) {
      const outline = outlinePath(rings)
      const flat: ExtrusionRender = out.extrusion ?? {
        faces: [
          { path: outline, color: out.tintedFill ? hex(out.tintedFill) : frontColor },
          ...(stroke.strokeColor
            ? [
                {
                  path: outline,
                  color: 'transparent',
                  stroke: stroke.strokeColor,
                  strokeWidthPx: stroke.strokeWidthPx,
                },
              ]
            : []),
        ],
        shadowPath: outline,
        flat: true,
      }
      out.extrusion = {
        ...flat,
        faces: [
          contourUnderlay(outline, { wPx: px(scene.contour.wEmu), color: scene.contour.color }),
          ...flat.faces,
        ],
      }
    }
    return out.extrusion || out.tintedFill ? out : null
  }
  // Word colors the extruded walls with the outline color when there is one, else the fill
  const sideColor = scene.extrusionColor ?? stroke.strokeColor ?? frontColor
  const extrusion = buildExtrusion({
    rings,
    w,
    h,
    depthPx,
    zPx: px(scene.zEmu ?? 0),
    scene,
    frontColor,
    sideColor,
    ...(scene.bevelTop && filled
      ? {
          bevel: {
            wPx: px(scene.bevelTop.wEmu),
            hPx: px(scene.bevelTop.hEmu),
            preset: scene.bevelTop.preset,
          },
        }
      : {}),
    ...(scene.bevelBottom
      ? {
          bevelBottom: {
            wPx: px(scene.bevelBottom.wEmu),
            hPx: px(scene.bevelBottom.hEmu),
            preset: scene.bevelBottom.preset,
          },
        }
      : {}),
    ...(scene.contour
      ? { contour: { wPx: px(scene.contour.wEmu), color: scene.contour.color } }
      : {}),
    ...stroke,
  })
  return extrusion ? { extrusion } : null
}

/** Bounding box of every face (local px), strokes included. */
function facesBounds(ext: ExtrusionRender): { x0: number; y0: number; x1: number; y1: number } {
  let x0 = Infinity
  let y0 = Infinity
  let x1 = -Infinity
  let y1 = -Infinity
  for (const face of ext.faces) {
    const half = face.stroke ? (face.strokeWidthPx ?? 1) / 2 : 0
    for (const ring of flattenSvgPath(face.path, 4)) {
      for (let i = 0; i + 1 < ring.length; i += 2) {
        x0 = Math.min(x0, ring[i]! - half)
        x1 = Math.max(x1, ring[i]! + half)
        y0 = Math.min(y0, ring[i + 1]! - half)
        y1 = Math.max(y1, ring[i + 1]! + half)
      }
    }
  }
  return { x0, y0, x1, y1 }
}

/** '#RRGGBBAA' → fill + fill-opacity attributes (SVG 1.1 renderers ignore 8-digit hex) */
function paintAttrs(name: 'fill' | 'stroke', color: string): string {
  if (color === 'transparent' || color === 'none') return `${name}="none"`
  const m = /^#([0-9a-f]{6})([0-9a-f]{2})$/i.exec(color)
  if (!m) return `${name}="${color}"`
  return `${name}="#${m[1]}" ${name}-opacity="${R(parseInt(m[2]!, 16) / 255)}"`
}

/**
 * The faces as inline CSS on the box: a data-URI SVG border image reaching
 * past the box by the outsets the projection needs. Null when there is
 * nothing drawn (no finite face).
 */
export function shape3dCss(ext: ExtrusionRender, w: number, h: number): string | null {
  const b = facesBounds(ext)
  if (![b.x0, b.y0, b.x1, b.y1].every(Number.isFinite)) return null
  // a pixel of slack on every side so antialiased edges are not cut
  const x0 = Math.floor(Math.min(0, b.x0) - 1)
  const y0 = Math.floor(Math.min(0, b.y0) - 1)
  const x1 = Math.ceil(Math.max(w, b.x1) + 1)
  const y1 = Math.ceil(Math.max(h, b.y1) + 1)
  const vw = x1 - x0
  const vh = y1 - y0
  const faces = ext.faces
    .map((face) => {
      const fill = ext.wireframe ? 'fill="none"' : paintAttrs('fill', face.color)
      const stroke = face.stroke
        ? `${paintAttrs('stroke', face.stroke)} stroke-width="${R(face.strokeWidthPx ?? 1)}" stroke-linejoin="round"`
        : ''
      return `<path d="${face.path}" ${fill} ${stroke} fill-rule="evenodd"/>`
    })
    .join('')
  const svg =
    `<svg xmlns="http://www.w3.org/2000/svg" width="${vw}" height="${vh}" ` +
    `viewBox="${x0} ${y0} ${vw} ${vh}">${faces}</svg>`
  const outset = [-y0, x1 - w, y1 - h, -x0].map((v) => `${Math.max(0, v)}px`).join(' ')
  return [
    `border-image-source:url("data:image/svg+xml,${encodeURIComponent(svg)}")`,
    'border-image-slice:0 fill',
    'border-image-width:0',
    `border-image-outset:${outset}`,
    'border-image-repeat:stretch',
  ].join(';')
}
