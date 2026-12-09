import type { Node as PmNode } from '@tiptap/pm/model'
import type { Transaction } from '@tiptap/pm/state'
import {
  applyShape3dPatch,
  has3dPatch,
  type Shape3dPatch,
  type TextboxDisplay,
  type TextboxScene3D,
} from '@genoffice/docx-engine'
import {
  cameraIsPerspective,
  cameraPresetRot,
} from '../../../../../packages/pptx-render/src/scene3d'
import { t } from '../i18n/locale'
import { boxWith3d, takes3d, type Shape3dEdit } from '../editor/shape-3d-edit'
import { NO_3D, SHAPE_BEVELS } from '../editor/shape-3d-presets'
import type { Op, OpDef, OpResult, RunEnv, Target, TopBlock } from './ops'

/**
 * Word's Format Shape > 3-D Format and 3-D Rotation for the agent, the
 * built-in one and an MCP client alike (apply_ops): the same edit the ribbon's
 * galleries and the 3-D Options dialog make, on the shapes and text boxes of
 * the target blocks, or, in a block with none, on its pictures (Format
 * Picture's 3-D).
 */

export interface Shape3dOpHelpers {
  validateShape(op: Op, def: OpDef, where: string): string | null
  matchTarget(doc: PmNode, target: Target, sel: RunEnv['sel']): TopBlock[]
  markChanged(tr: Transaction, pos: number, ctx: RunEnv['ctx']): void
}

const KEYS = [
  'shapeIndex',
  'reset',
  'rotation',
  'rotationX',
  'rotationY',
  'rotationZ',
  'perspective',
  'bevel',
  'bevelWidth',
  'bevelHeight',
  'bevelBottom',
  'bevelBottomWidth',
  'bevelBottomHeight',
  'depth',
  'depthColor',
  'contour',
  'contourColor',
  'material',
  'lighting',
  'lightAngle',
  'distance',
  'keepTextFlat',
] as const

/** ST_BevelPresetType */
const BEVELS = SHAPE_BEVELS.map(([prst]) => prst)
/** ST_PresetMaterialType */
const MATERIALS = [
  'legacyMatte',
  'legacyPlastic',
  'legacyMetal',
  'legacyWireframe',
  'matte',
  'plastic',
  'metal',
  'warmMatte',
  'translucentPowder',
  'powder',
  'dkEdge',
  'softEdge',
  'clear',
  'flat',
  'softmetal',
]
/** ST_LightRigType */
const LIGHT_RIGS = [
  ...[1, 2, 3, 4].flatMap((n) => [`legacyFlat${n}`, `legacyNormal${n}`, `legacyHarsh${n}`]),
  'threePt',
  'balanced',
  'soft',
  'harsh',
  'flood',
  'contrasting',
  'morning',
  'sunrise',
  'sunset',
  'chilly',
  'freezing',
  'flat',
  'twoPt',
  'glow',
  'brightRoom',
]
const NONE = 'none'
const HEX = /^#?([0-9a-f]{6})$/i
const EMU_PER_PT = 12700
const MAX_PT = 1584
const ANGLE = 60000
const FLAT = 'orthographicFront'

const isNum = (v: unknown): v is number => typeof v === 'number' && Number.isFinite(v)
const turn = (deg: number) => ((Math.round(deg * ANGLE) % 21600000) + 21600000) % 21600000
const pt = (v: number) => Math.round(v * EMU_PER_PT)

/** the first problem with a setShape3d op's 3-D fields, or null */
function problemOf(op: Op): string | null {
  if (
    op.shapeIndex !== undefined &&
    !(Number.isInteger(op.shapeIndex) && Number(op.shapeIndex) >= 0)
  )
    return 'shapeIndex must be a whole number from 0'
  if (op.reset !== undefined && op.reset !== true) return 'reset must be true'
  if (op.rotation !== undefined && op.rotation !== NONE && op.rotation !== null) {
    if (typeof op.rotation !== 'string' || !cameraPresetRot(op.rotation))
      return 'rotation must be a camera preset (isometricLeftDown, perspectiveRight, obliqueTopLeft, …) or "none"'
  }
  for (const k of ['rotationX', 'rotationY', 'rotationZ', 'lightAngle'] as const)
    if (op[k] !== undefined && !isNum(op[k])) return `${k} must be a number of degrees`
  if (
    op.perspective !== undefined &&
    !(isNum(op.perspective) && op.perspective >= 0 && op.perspective <= 180)
  )
    return 'perspective must be 0-180 degrees'
  for (const k of ['bevel', 'bevelBottom'] as const) {
    const v = op[k]
    if (v !== undefined && v !== null && v !== NONE && !BEVELS.includes(String(v)))
      return `${k} must be one of ${BEVELS.join(', ')} or "none"`
  }
  for (const k of [
    'bevelWidth',
    'bevelHeight',
    'bevelBottomWidth',
    'bevelBottomHeight',
    'depth',
    'contour',
  ] as const) {
    const v = op[k]
    if (v !== undefined && !(isNum(v) && v >= 0 && v <= MAX_PT))
      return `${k} must be 0-${MAX_PT} points`
  }
  for (const k of ['depthColor', 'contourColor'] as const) {
    const v = op[k]
    if (v !== undefined && v !== null && !(typeof v === 'string' && HEX.test(v.trim())))
      return `${k} must be "#RRGGBB"${k === 'depthColor' ? ' or null' : ''}`
  }
  if (op.contourColor === null)
    return 'contourColor must be "#RRGGBB" (contour 0 takes the contour off)'
  if (op.material !== undefined && op.material !== null && !MATERIALS.includes(String(op.material)))
    return `material must be one of ${MATERIALS.join(', ')} or null`
  if (
    op.lighting !== undefined &&
    op.lighting !== null &&
    !LIGHT_RIGS.includes(String(op.lighting))
  )
    return `lighting must be one of ${LIGHT_RIGS.filter((r) => !r.startsWith('legacy')).join(', ')} or null`
  if (op.distance !== undefined && !(isNum(op.distance) && Math.abs(op.distance) <= MAX_PT))
    return `distance must be ${-MAX_PT} to ${MAX_PT} points`
  if (op.keepTextFlat !== undefined && typeof op.keepTextFlat !== 'boolean')
    return 'keepTextFlat must be true or false'
  if (KEYS.every((k) => k === 'shapeIndex' || op[k] === undefined))
    return `give at least one of ${KEYS.filter((k) => k !== 'shapeIndex').join(', ')}`
  return null
}

const hex = (v: unknown) => `#${HEX.exec(String(v).trim())![1]!.toUpperCase()}`

/** the edit a valid setShape3d op makes on a shape whose 3-D is `cur` */
export function shape3dOpEdit(op: Op, cur: TextboxScene3D | undefined): Shape3dEdit {
  const patch: Shape3dPatch = op.reset ? { ...NO_3D } : {}
  const base = op.reset ? undefined : cur
  // 3-D Rotation: a preset (with its own angles), then the angles and perspective given
  const turned = ['rotationX', 'rotationY', 'rotationZ'].some((k) => op[k] !== undefined)
  if (op.rotation === NONE || op.rotation === null) patch.camera = null
  else if (typeof op.rotation === 'string' || turned || op.perspective !== undefined) {
    const preset = typeof op.rotation === 'string'
    const prst = preset ? String(op.rotation) : (base?.cameraPreset ?? FLAT)
    // a new preset starts from its own angles; otherwise the shape's stay
    const own = preset ? undefined : base?.cameraRot
    const from = own ?? cameraPresetRot(prst) ?? { lat: 0, lon: 0, rev: 0 }
    const rot = turned
      ? {
          lat: isNum(op.rotationY) ? turn(op.rotationY) : from.lat,
          lon: isNum(op.rotationX) ? turn(op.rotationX) : from.lon,
          rev: isNum(op.rotationZ) ? turn(op.rotationZ) : from.rev,
        }
      : own
    const fov = isNum(op.perspective)
      ? Math.round(op.perspective * ANGLE)
      : preset
        ? undefined
        : base?.cameraFov
    patch.camera = {
      prst,
      ...(rot ? { rot } : {}),
      ...(fov && cameraIsPerspective(prst) ? { fov } : {}),
    }
  }
  // 3-D Format: bevels at the gallery's size unless sizes are given
  for (const [key, cur3d, w, h] of [
    ['bevel', base?.bevelTop, op.bevelWidth, op.bevelHeight],
    ['bevelBottom', base?.bevelBottom, op.bevelBottomWidth, op.bevelBottomHeight],
  ] as const) {
    const named = op[key]
    if (named === NONE || named === null) {
      patch[key] = null
      continue
    }
    if (named === undefined && w === undefined && h === undefined) continue
    const prst = typeof named === 'string' ? named : (cur3d?.preset ?? 'circle')
    const gallery = SHAPE_BEVELS.find(([p]) => p === prst)
    const keep = typeof named === 'string' ? undefined : cur3d
    patch[key] = {
      prst,
      w: isNum(w) ? pt(w) : (keep?.wEmu ?? gallery?.[2] ?? 76200),
      h: isNum(h) ? pt(h) : (keep?.hEmu ?? gallery?.[3] ?? 76200),
    }
  }
  if (isNum(op.depth)) patch.extrusion = op.depth > 0 ? pt(op.depth) : null
  if (op.depthColor !== undefined)
    patch.extrusionColor = op.depthColor === null ? null : hex(op.depthColor)
  if (op.contour !== undefined || op.contourColor !== undefined) {
    const w = isNum(op.contour) ? pt(op.contour) : (base?.contour?.wEmu ?? 0)
    const color =
      op.contourColor !== undefined
        ? hex(op.contourColor)
        : base?.contour
          ? `#${base.contour.color}`
          : '#000000'
    patch.contour = w > 0 || op.contourColor !== undefined ? { w, color } : null
  }
  if (op.material !== undefined) patch.material = (op.material as string | null) ?? null
  if (isNum(op.distance)) patch.z = op.distance ? pt(op.distance) : null
  if (op.lighting !== undefined || op.lightAngle !== undefined) {
    if (op.lighting === null && op.lightAngle === undefined) patch.lightRig = null
    else {
      const rig = typeof op.lighting === 'string' ? op.lighting : (base?.lightRig ?? 'threePt')
      const rev = isNum(op.lightAngle) ? turn(op.lightAngle) : base?.lightRot?.rev
      patch.lightRig = {
        rig,
        dir: base?.lightDir ?? 't',
        ...(rev
          ? { rot: { lat: base?.lightRot?.lat ?? 0, lon: base?.lightRot?.lon ?? 0, rev } }
          : {}),
      }
    }
  }
  return {
    patch,
    ...(typeof op.keepTextFlat === 'boolean' ? { flatText: op.keepTextFlat } : {}),
  }
}

export function shape3dOpDefs(h: Shape3dOpHelpers): OpDef[] {
  return [
    {
      name: 'setShape3d',
      signature:
        '{ op: "setShape3d", target, shapeIndex?, reset?: true, rotation?: camera preset|"none", rotationX?, rotationY?, rotationZ?, perspective?: degrees, bevel?: preset|"none", bevelWidth?, bevelHeight?: pt, bevelBottom?, bevelBottomWidth?, bevelBottomHeight?, depth?: pt, depthColor?: "#RRGGBB"|null, contour?: pt, contourColor?, material?, lighting?, lightAngle?: degrees, distance?: pt, keepTextFlat?: boolean }  // Word Format Shape > 3-D Format / 3-D Rotation on the shapes and text boxes of the target blocks (all of them, or the shapeIndex-th of a block); rotation: isometricLeftDown|isometricRightUp|isometricTopUp|isometricBottomDown|isometricOffAxis1Left…|perspectiveFront|perspectiveLeft|perspectiveRight|perspectiveAbove|perspectiveBelow|perspectiveRelaxed…|obliqueTopLeft…; bevel: circle|relaxedInset|cross|coolSlant|angle|softRound|convex|slope|divot|riblet|hardEdge|artDeco; material: matte|warmMatte|plastic|metal|dkEdge|softEdge|flat|legacyWireframe|translucentPowder|clear|softmetal; lighting: threePt|balanced|soft|harsh|flood|contrasting|morning|sunrise|sunset|chilly|freezing|flat|twoPt|glow|brightRoom; distance: Distance from ground in pt (negative sinks it); reset takes all 3-D off first. A target block with no shape takes the edit on its pictures (an image block, or the pictures in a paragraph\'s lines; shapeIndex then counts those); keepTextFlat does not apply to a picture',
      keys: KEYS,
      target: 'required',
      validate(op, where) {
        const shape = h.validateShape(op, this, where)
        if (shape) return shape
        const problem = problemOf(op)
        return problem ? `${where}: ${problem}` : null
      },
      apply(op, env): OpResult {
        const { tr, sel, ctx } = env
        const matched = h.matchTarget(tr.doc, op.target as Target, sel)
        const only = op.shapeIndex === undefined ? null : Number(op.shapeIndex)
        let changed = 0
        let shapes = 0
        for (const b of matched) {
          const node = tr.doc.nodeAt(b.pos)
          const boxes = node?.attrs.textboxes as TextboxDisplay[] | null | undefined
          if (!node) continue
          if (node.type.name !== 'docProtected' || !Array.isArray(boxes) || !boxes.length) {
            // Format Picture's 3-D on the block's pictures
            const pictures = picturesOf(node, b.pos)
            pictures.forEach((pic, i) => {
              if (only !== null && i !== only) return
              shapes++
              const cur = (pic.node.attrs[pic.key] as TextboxScene3D | null) ?? undefined
              const { patch } = shape3dOpEdit(op, cur)
              if (!has3dPatch(patch)) return
              const next = applyShape3dPatch(cur, patch) ?? null
              if (JSON.stringify(next) === JSON.stringify(cur ?? null)) return
              tr.setNodeMarkup(pic.pos, undefined, { ...pic.node.attrs, [pic.key]: next })
              h.markChanged(tr, b.pos, ctx)
              changed++
            })
            continue
          }
          let touched = false
          const next = boxes.map((box, i) => {
            if ((only !== null && i !== only) || !takes3d(box)) return box
            shapes++
            const edited = boxWith3d(box, shape3dOpEdit(op, box.scene3d))
            if (JSON.stringify(edited.scene3d ?? null) === JSON.stringify(box.scene3d ?? null))
              return box
            touched = true
            return edited
          })
          if (!touched) continue
          tr.setNodeMarkup(b.pos, undefined, { ...node.attrs, textboxes: next })
          h.markChanged(tr, b.pos, ctx)
          changed++
        }
        if (shapes === 0)
          throw new Error(
            'setShape3d: the target blocks hold no shape, text box or picture that takes 3-D (lines and read-only drawings do not)',
          )
        return { op: 'setShape3d', matched: matched.length, changed, skippedProtected: 0 }
      },
    },
  ]
}

/** the pictures of a block Format Picture's 3-D applies to: the image block itself, or the pictures in its lines */
function picturesOf(
  node: PmNode,
  pos: number,
): Array<{ node: PmNode; pos: number; key: 'scene3d' | 'imageScene3d' }> {
  if (node.type.name === 'docProtected')
    return node.attrs.blockType === 'image' && node.attrs.imageDataUrl
      ? [{ node, pos, key: 'imageScene3d' }]
      : []
  const out: Array<{ node: PmNode; pos: number; key: 'scene3d' }> = []
  node.descendants((child, offset) => {
    // a rule has no picture; a picture group's members are drawn flat as its layers
    if (
      child.type.name === 'docInlineImage' &&
      child.attrs.dataUrl &&
      !child.attrs.rule &&
      !child.attrs.layers
    )
      out.push({ node: child, pos: pos + 1 + offset, key: 'scene3d' })
    return true
  })
  return out
}

/** the apply_ops summary line for this op */
export const shape3dSummary = (count: number): string => t('aiCmdShapes3d', { count })
