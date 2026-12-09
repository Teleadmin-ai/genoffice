/**
 * Word shapes in 3-D: Format Shape > 3-D Format / 3-D Rotation (a:scene3d +
 * a:sp3d in wps:spPr), drawn with the same projection and shading as Slides
 * (pptx-render scene3d.ts, calibrated against Office).
 *
 * The drawing is document data, not chrome: its colors are the shape's own.
 * It rides on the box as a border-image with an outset, because a tilted or
 * extruded shape reaches past its box and the box clips its content
 * (overflow: hidden for fixed-height text), while its own border image is
 * painted outside that clip.
 *
 * What lies on the front face turns with it: the box itself takes the map of
 * that face (`warp`: the camera's plane map for a picture fill, Slides' text
 * tilt for text), and the faces are drawn through the inverse of that map, so
 * they land where the projection puts them while the text and the picture are
 * carried onto the face. Keep text flat (a:flatTx) leaves the text upright.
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
  planeAffine,
  projectPlanePoint,
  roundRectRing,
  type ExtrusionRender,
  type Scene3DProps,
} from '../../../../../packages/pptx-render/src/scene3d'
import { pictureProjection } from '../../../../../packages/pptx-render/src/picture-3d'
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

/** a preset whose outline is its box: no outline, rect, or the flowchart's Process */
function isRectPreset(
  prst: string | undefined,
): prst is undefined | '' | 'rect' | 'flowChartProcess' {
  return !prst || prst === 'rect' || prst === 'flowChartProcess'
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
  else if (isRectPreset(box.prst)) rings = rect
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
  if (!box.scene3d || isStraightLineKind(box.prst)) return own
  const spin = inPlaneRotationDeg(scene3dProps(box.scene3d)) ?? 0
  return own + spin
}

export interface Shape3dRender {
  /** the shaded faces; absent when the shape stays flat */
  extrusion?: ExtrusionRender
  /** the flat face's fill once the material and light have tinted it (hex without '#') */
  tintedFill?: string
  /**
   * Where the front face lies: a row-major 3x3 map of the box's local px
   * (origin top left) that the box is drawn through, so its text or picture
   * lies on the face. Absent when the face is the box as it stands.
   */
  warp?: number[]
  /**
   * The front is a picture the box shows: what lies behind it (walls, the
   * contour) must not cover it, whatever order the faces come in.
   */
  pictureFront?: true
}

/** below this the face is seen edge on: text squeezed to nothing is left flat */
const MIN_TILT_DET = 0.05

/** Slides' text tilt (a 2x2 map about the centre) as a 3x3 map of local px */
function tiltWarp(
  t: { a: number; b: number; c: number; d: number },
  w: number,
  h: number,
): number[] {
  const cx = w / 2
  const cy = h / 2
  return [t.a, t.c, cx - t.a * cx - t.c * cy, t.b, t.d, cy - t.b * cx - t.d * cy, 0, 0, 1]
}

const IDENTITY3 = [1, 0, 0, 0, 1, 0, 0, 0, 1]

/** m · n, row-major 3x3 */
function mul3(m: number[], n: number[]): number[] {
  const out: number[] = []
  for (let r = 0; r < 3; r++)
    for (let c = 0; c < 3; c++)
      out.push(m[r * 3]! * n[c]! + m[r * 3 + 1]! * n[3 + c]! + m[r * 3 + 2]! * n[6 + c]!)
  return out
}

/** the mirror of a box about its middle (a picture box turned over whole) */
function mirror3(flipH: boolean, flipV: boolean, w: number, h: number): number[] {
  return [flipH ? -1 : 1, 0, flipH ? w : 0, 0, flipV ? -1 : 1, flipV ? h : 0, 0, 0, 1]
}

/**
 * The front's map of a picture turned over whole: the mirror goes into the
 * map, so the faces, drawn through its inverse, undo it as well
 */
export function mirroredWarp(
  warp: number[] | undefined,
  flipH: boolean,
  flipV: boolean,
  w: number,
  h: number,
): number[] {
  return mul3(warp ?? IDENTITY3, mirror3(flipH, flipV, w, h))
}

function invert3(m: number[]): number[] | null {
  const [a, b, c, d, e, f, g, h, i] = m as [
    number,
    number,
    number,
    number,
    number,
    number,
    number,
    number,
    number,
  ]
  const A = e * i - f * h
  const B = -(d * i - f * g)
  const C = d * h - e * g
  const det = a * A + b * B + c * C
  if (Math.abs(det) < 1e-12) return null
  return [
    A / det,
    -(b * i - c * h) / det,
    (b * f - c * e) / det,
    B / det,
    (a * i - c * g) / det,
    -(a * f - c * d) / det,
    C / det,
    -(a * h - b * g) / det,
    (a * e - b * d) / det,
  ]
}

const isIdentity = (m: number[]) => m.every((v, k) => Math.abs(v - (k % 4 === 0 ? 1 : 0)) < 1e-9)

/**
 * The CSS transform that draws the box through a 3x3 map of its local px: the
 * box turns about its centre, the map is about its top left corner.
 */
export function warpCss(m: number[], w: number, h: number): string {
  const n = m.map((v) => v / m[8]!)
  const k = (v: number) => Number(v.toFixed(9))
  const [a, b, c, d, e, f, g, hh, i] = n.map(k) as number[]
  const cx = R(w / 2)
  const cy = R(h / 2)
  const affine = g === 0 && hh === 0
  const map = affine
    ? `matrix(${a},${d},${b},${e},${c},${f})`
    : `matrix3d(${a},${d},0,${g},${b},${e},0,${hh},0,0,1,0,${c},${f},0,${i})`
  return `translate(${-cx}px,${-cy}px) ${map} translate(${cx}px,${cy}px)`
}

/**
 * The 3-D of a box, following Slides' adapter (pptx-render build-slide
 * applyScene3D): a camera that only turns the shape in its plane keeps it
 * flat (boxTurnDeg turns it), with bevel bands when it has a top bevel;
 * anything tilted or deep is meshed, projected and shaded.
 */
export function shape3dRender(box: TextboxDisplay, w: number, h: number): Shape3dRender | null {
  if (!box.scene3d || w <= 0 || h <= 0) return null
  // lines keep their stroke rendering
  if (isStraightLineKind(box.prst)) return null
  const scene = scene3dProps(box.scene3d)
  const rings = outlineRings(box, w, h)
  if (box.fillImageDataUrl) return picture3dRender(box, scene, rings, w, h)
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
  // the text lies on the tilted face, as Slides draws it (textTilt), unless kept flat
  const tilt = box.scene3d.flatText ? null : planeAffine(scene)
  const warp =
    tilt && Math.abs(tilt.a * tilt.d - tilt.b * tilt.c) >= MIN_TILT_DET
      ? tiltWarp(tilt, w, h)
      : undefined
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
  return extrusion ? { extrusion, ...(warp ? { warp } : {}) } : null
}

/**
 * A shape filled with a picture: Slides' picture projection. The picture is
 * the front, drawn by the box itself through the camera's map of its frame;
 * the walls and the bevel strips are faces around and over it.
 */
function picture3dRender(
  box: TextboxDisplay,
  scene: Scene3DProps,
  rings: number[][],
  w: number,
  h: number,
): Shape3dRender | null {
  // a picture cut to a preset outline is clipped by that outline, walls and all
  if (!box.pathData && !isRectPreset(box.prst)) return null
  const strokeWidthPx = box.borderColor ? (box.borderWidthPx ?? 0.75) : 0
  const result = pictureProjection({
    scene,
    w,
    h,
    rings,
    scale: 1 / EMU_PER_PX,
    ...(box.borderColor ? { strokeColor: hex(box.borderColor) } : {}),
    padPx: strokeWidthPx / 2,
  })
  const projection = result?.projection
  if (!projection) return null
  // seen head-on with nothing around it, the picture is its flat self
  if (!projection.behind.length && !projection.veils.length && isIdentity(projection.matrix))
    return null
  // the picture's line lies on its front, over the bevel's bands, as Slides strokes it
  const outline = box.borderColor ? frontOutline(rings, projection.matrix) : null
  const faces = [
    ...projection.behind,
    ...projection.veils,
    ...(outline
      ? [
          {
            path: outline,
            color: 'transparent',
            stroke: hex(box.borderColor!),
            strokeWidthPx,
            veil: true as const,
          },
        ]
      : []),
  ]
  return {
    extrusion: { faces, ...(projection.silhouette ? { shadowPath: projection.silhouette } : {}) },
    ...(isIdentity(projection.matrix) ? {} : { warp: projection.matrix }),
    pictureFront: true,
  }
}

/** the outline's rings where the camera puts the front; null when a point is behind the eye */
function frontOutline(rings: number[][], matrix: number[]): string | null {
  const parts: string[] = []
  for (const ring of rings) {
    const pts: string[] = []
    for (let i = 0; i + 1 < ring.length; i += 2) {
      const p = projectPlanePoint(matrix, ring[i]!, ring[i + 1]!)
      if (!p) return null
      pts.push(`${R(p[0])} ${R(p[1])}`)
    }
    parts.push(`M ${pts.join(' L ')} Z`)
  }
  return parts.join(' ')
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

/**
 * The faces through the inverse of the box's own map: drawn on the box, the
 * map carries them back to where the projection put them. Null when a face
 * lies where the map cannot reach (behind the eye of a perspective).
 */
function unwarpFaces(ext: ExtrusionRender, warp: number[]): ExtrusionRender | null {
  const inv = invert3(warp)
  if (!inv) return null
  const faces = []
  for (const face of ext.faces) {
    // the mesh's paths are absolute polygons (M/L/Z, open edges for a wireframe):
    // each point goes through the map, the commands stay as they are
    const toks = face.path.trim().split(/[\s,]+/)
    const out: string[] = []
    for (let i = 0; i < toks.length;) {
      const tok = toks[i]!
      if (/^[A-Za-z]$/.test(tok)) {
        out.push(tok)
        i++
        continue
      }
      const x = Number(tok)
      const y = Number(toks[i + 1])
      if (!Number.isFinite(x) || !Number.isFinite(y)) return null
      const q = inv[6]! * x + inv[7]! * y + inv[8]!
      if (!(q > 1e-9)) return null
      out.push(
        String(R((inv[0]! * x + inv[1]! * y + inv[2]!) / q)),
        String(R((inv[3]! * x + inv[4]! * y + inv[5]!) / q)),
      )
      i += 2
    }
    faces.push({ ...face, path: out.join(' ') })
  }
  return { ...ext, faces }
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
export function shape3dCss(
  ext: ExtrusionRender,
  w: number,
  h: number,
  warp?: number[],
  opts?: { pictureFront?: boolean },
): string | null {
  if (warp) {
    const drawn = unwarpFaces(ext, warp)
    if (!drawn) return null
    ext = drawn
  }
  const b = facesBounds(ext)
  if (![b.x0, b.y0, b.x1, b.y1].every(Number.isFinite)) return null
  // a pixel of slack on every side so antialiased edges are not cut
  const x0 = Math.floor(Math.min(0, b.x0) - 1)
  const y0 = Math.floor(Math.min(0, b.y0) - 1)
  const x1 = Math.ceil(Math.max(w, b.x1) + 1)
  const y1 = Math.ceil(Math.max(h, b.y1) + 1)
  const vw = x1 - x0
  const vh = y1 - y0
  const draw = (face: ExtrusionRender['faces'][number]) => {
    const fill = ext.wireframe ? 'fill="none"' : paintAttrs('fill', face.color)
    const stroke = face.stroke
      ? `${paintAttrs('stroke', face.stroke)} stroke-width="${R(face.strokeWidthPx ?? 1)}" stroke-linejoin="round"`
      : ''
    return `<path d="${face.path}" ${fill} ${stroke} fill-rule="evenodd"/>`
  }
  let faces: string
  if (opts?.pictureFront) {
    // in the box's own px the picture is the box: what lies behind it is cut
    // away there, what lies on it (the bevel's bands, its line) is drawn over
    const behind = ext.faces
      .filter((f) => !f.veil)
      .map(draw)
      .join('')
    const over = ext.faces
      .filter((f) => f.veil)
      .map(draw)
      .join('')
    const cut =
      `<clipPath id="b"><path clip-rule="evenodd" ` +
      `d="M ${x0} ${y0} H ${x1} V ${y1} H ${x0} Z M 0 0 V ${R(h)} H ${R(w)} V 0 Z"/></clipPath>`
    faces = `${cut}${behind ? `<g clip-path="url(#b)">${behind}</g>` : ''}${over}`
  } else {
    faces = ext.faces.map(draw).join('')
  }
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

/** what Format Picture > 3-D puts on the element that shows a picture */
export interface Picture3dStyle {
  /** the picture's turn, then the front's map (its flips folded in), in transform order */
  transform: string[]
  /**
   * Declarations for that element: the picture as its background, under the
   * faces drawn as its border image (the element's own content is emptied, so
   * the bevel's bands and the line come over the picture). Empty when the
   * camera only turns the picture in its plane.
   */
  decls: string[]
  /** the faces alone, for an element laid over a picture drawn by its children (a crop window) */
  faces: string
}

/**
 * Format Picture > 3-D on a picture of the text (an image block or a picture
 * in a line of text), drawn as Slides draws a picture in 3-D. Null when it
 * stays flat; the picture's line is then the element's own border.
 */
export function picture3dStyle(p: {
  src: string
  widthPx: number
  heightPx: number
  scene3d: TextboxScene3D | null | undefined
  border?: { color: string; widthPt: number } | null
  rotDeg?: number | null
  flipH?: boolean | null
  flipV?: boolean | null
  /** the kept window of the picture, in fractions of each side (a:srcRect); negative leaves room */
  crop?: { l: number; t: number; r: number; b: number } | null
}): Picture3dStyle | null {
  const w = Number(p.widthPx)
  const h = Number(p.heightPx)
  if (!p.scene3d || !(w > 0) || !(h > 0) || !p.src) return null
  const box: TextboxDisplay = {
    paras: [],
    widthPx: w,
    heightPx: h,
    fillImageDataUrl: p.src,
    ...(p.border
      ? { borderColor: p.border.color, borderWidthPx: (p.border.widthPt * 96) / 72 }
      : {}),
    ...(p.rotDeg ? { rotDeg: Number(p.rotDeg) } : {}),
    ...(p.flipH ? { flipH: true } : {}),
    ...(p.flipV ? { flipV: true } : {}),
    scene3d: p.scene3d,
  }
  const turn = boxTurnDeg(box)
  const rotate = turn ? [`rotate(${R(turn)}deg)`] : []
  const flips = [p.flipH ? 'scaleX(-1)' : '', p.flipV ? 'scaleY(-1)' : ''].filter(Boolean)
  const r = shape3dRender(box, w, h)
  if (!r?.extrusion) {
    // a camera that only revolves the picture adds to its turn
    return turn !== (Number(p.rotDeg) || 0)
      ? { transform: [...rotate, ...flips], decls: [], faces: '' }
      : null
  }
  // the picture turns over whole
  const warp = p.flipH || p.flipV ? mirroredWarp(r.warp, !!p.flipH, !!p.flipV, w, h) : r.warp
  const css = shape3dCss(r.extrusion, w, h, warp, { pictureFront: true })
  if (!css) return null
  return {
    transform: [...rotate, ...(warp ? [warpCss(warp, w, h)] : [])],
    decls: [
      // the content box is emptied: the picture is the background, under the faces
      `width:${R(w)}px`,
      `height:${R(h)}px`,
      'box-sizing:border-box',
      `padding:${R(h / 2)}px ${R(w / 2)}px`,
      pictureBackground(p.src, w, h, p.crop),
      'border:0',
      'max-width:none',
      // one declaration each (the faces' svg is URI-encoded: no bare ';' inside), so React styles can take them
      ...css.split(';'),
    ],
    faces: css,
  }
}

/** the picture as the background of its emptied box: the crop's window stretched over it, as Word draws it */
function pictureBackground(
  src: string,
  w: number,
  h: number,
  crop: { l: number; t: number; r: number; b: number } | null | undefined,
): string {
  const url = `url("${src.replace(/"/g, '%22')}")`
  if (!crop) return `background:${url} 0 0 / 100% 100% no-repeat`
  const keepW = 1 - crop.l - crop.r
  const keepH = 1 - crop.t - crop.b
  // Word draws nothing once the crop leaves no part of the picture
  if (!(keepW > 0) || !(keepH > 0)) return 'background:none'
  const sw = w / keepW
  const sh = h / keepH
  return `background:${url} ${R(-crop.l * sw)}px ${R(-crop.t * sh)}px / ${R(sw)}px ${R(sh)}px no-repeat`
}
