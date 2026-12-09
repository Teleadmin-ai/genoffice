/**
 * What Shape Format > 3-D Effects offers: Word's bevel and 3-D rotation
 * galleries and the 3-D Format lists (material, lighting), with what each pick
 * writes, and the schema's own lists, which say what a file may hold. Document
 * data, so the values stay literal and never follow the UI theme; the
 * galleries are Office's own, the same as Slides' (effect-presets).
 */
import type { Shape3dPatch, TextboxScene3D } from '@genoffice/docx-engine'
import type { StringKey } from '../i18n/locale'

/** The twelve top bevels in gallery order: ST_BevelPresetType with the gallery's width and height (EMU) */
export const SHAPE_BEVELS: ReadonlyArray<
  readonly [prst: string, label: StringKey, w: number, h: number]
> = [
  ['circle', 'ribbonFxBevelCircle', 76200, 76200],
  ['relaxedInset', 'ribbonFxBevelRelaxedInset', 76200, 76200],
  ['cross', 'ribbonFxBevelCross', 139700, 76200],
  ['coolSlant', 'ribbonFxBevelCoolSlant', 165100, 76200],
  ['angle', 'ribbonFxBevelAngle', 76200, 76200],
  ['softRound', 'ribbonFxBevelSoftRound', 152400, 50800],
  ['convex', 'ribbonFxBevelConvex', 76200, 76200],
  ['slope', 'ribbonFxBevelSlope', 76200, 76200],
  ['divot', 'ribbonFxBevelDivot', 139700, 139700],
  ['riblet', 'ribbonFxBevelRiblet', 101600, 76200],
  ['hardEdge', 'ribbonFxBevelHardEdge', 114300, 76200],
  ['artDeco', 'ribbonFxBevelArtDeco', 114300, 76200],
]

/** The 25 rotations in gallery order: ST_PresetCameraType by Word's name for it */
export const SHAPE_ROTATIONS: ReadonlyArray<{
  title: StringKey
  cameras: ReadonlyArray<readonly [prst: string, label: StringKey]>
}> = [
  {
    title: 'ribbonFxParallel',
    cameras: [
      ['isometricLeftDown', 'ribbonFxRotIsoLeftDown'],
      ['isometricRightUp', 'ribbonFxRotIsoRightUp'],
      ['isometricTopUp', 'ribbonFxRotIsoTopUp'],
      ['isometricBottomDown', 'ribbonFxRotIsoBottomDown'],
      ['isometricOffAxis1Left', 'ribbonFxRotOffAxis1Left'],
      ['isometricOffAxis1Right', 'ribbonFxRotOffAxis1Right'],
      ['isometricOffAxis1Top', 'ribbonFxRotOffAxis1Top'],
      ['isometricOffAxis2Left', 'ribbonFxRotOffAxis2Left'],
      ['isometricOffAxis2Right', 'ribbonFxRotOffAxis2Right'],
      ['isometricOffAxis2Top', 'ribbonFxRotOffAxis2Top'],
    ],
  },
  {
    title: 'paneEffPerspective',
    cameras: [
      ['perspectiveFront', 'ribbonFxRotPerspFront'],
      ['perspectiveLeft', 'ribbonFxRotPerspLeft'],
      ['perspectiveRight', 'ribbonFxRotPerspRight'],
      ['perspectiveBelow', 'ribbonFxRotPerspBelow'],
      ['perspectiveAbove', 'ribbonFxRotPerspAbove'],
      ['perspectiveRelaxedModerately', 'ribbonFxRotPerspRelaxedMod'],
      ['perspectiveRelaxed', 'ribbonFxRotPerspRelaxed'],
      ['perspectiveContrastingLeftFacing', 'ribbonFxRotPerspContrastLeft'],
      ['perspectiveContrastingRightFacing', 'ribbonFxRotPerspContrastRight'],
      ['perspectiveHeroicExtremeLeftFacing', 'ribbonFxRotPerspHeroicLeft'],
      ['perspectiveHeroicExtremeRightFacing', 'ribbonFxRotPerspHeroicRight'],
    ],
  },
  {
    title: 'ribbonFxOblique',
    cameras: [
      ['obliqueTopLeft', 'ribbonFxRotObliqueTopLeft'],
      ['obliqueTopRight', 'ribbonFxRotObliqueTopRight'],
      ['obliqueBottomLeft', 'ribbonFxRotObliqueBottomLeft'],
      ['obliqueBottomRight', 'ribbonFxRotObliqueBottomRight'],
    ],
  },
]

/** 3-D Format > Material, in Word's order (Standard, Special Effect, Translucent): ST_PresetMaterialType */
export const SHAPE_MATERIALS: ReadonlyArray<readonly [prst: string, label: StringKey]> = [
  ['matte', 'ribbonS3dMatMatte'],
  ['warmMatte', 'ribbonS3dMatWarmMatte'],
  ['plastic', 'ribbonS3dMatPlastic'],
  ['metal', 'ribbonS3dMatMetal'],
  ['dkEdge', 'ribbonS3dMatDarkEdge'],
  ['softEdge', 'ribbonS3dMatSoftEdge'],
  ['flat', 'ribbonS3dMatFlat'],
  ['legacyWireframe', 'ribbonS3dMatWireframe'],
  ['translucentPowder', 'ribbonS3dMatPowder'],
  ['clear', 'ribbonS3dMatClear'],
  ['softmetal', 'ribbonS3dMatSoftMetal'],
]

/** 3-D Format > Lighting, in Word's order (Neutral, Warm, Cool, Special): ST_LightRigType */
export const SHAPE_LIGHT_RIGS: ReadonlyArray<readonly [rig: string, label: StringKey]> = [
  ['threePt', 'ribbonS3dLightThreePt'],
  ['balanced', 'ribbonS3dLightBalanced'],
  ['soft', 'ribbonS3dLightSoft'],
  ['harsh', 'ribbonS3dLightHarsh'],
  ['flood', 'ribbonS3dLightFlood'],
  ['contrasting', 'ribbonS3dLightContrasting'],
  ['morning', 'ribbonS3dLightMorning'],
  ['sunrise', 'ribbonS3dLightSunrise'],
  ['sunset', 'ribbonS3dLightSunset'],
  ['chilly', 'ribbonS3dLightChilly'],
  ['freezing', 'ribbonS3dLightFreezing'],
  ['flat', 'ribbonS3dLightFlat'],
  ['twoPt', 'ribbonS3dLightTwoPt'],
  ['glow', 'ribbonS3dLightGlow'],
  ['brightRoom', 'ribbonS3dLightBrightRoom'],
]

/** every ST_PresetMaterialType: Word's list, and the legacy names it reads but no longer offers */
export const ST_MATERIALS: readonly string[] = [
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

/** every ST_LightRigType: Word's list, and the legacy names it reads but no longer offers */
export const ST_LIGHT_RIGS: readonly string[] = [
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

/** ST_LightRigDirection */
export const ST_LIGHT_DIRS: readonly string[] = ['tl', 't', 'tr', 'l', 'r', 'bl', 'b', 'br']

/** the bevel gallery's pick: the preset at the gallery's size */
export function bevelPick(prst: string | null): Shape3dPatch {
  if (!prst) return { bevel: null }
  const found = SHAPE_BEVELS.find(([p]) => p === prst)
  return { bevel: { prst, w: found?.[2] ?? 76200, h: found?.[3] ?? 76200 } }
}

/** the rotation gallery's pick: the camera with the preset's own angles */
export const rotationPick = (prst: string | null): Shape3dPatch => ({
  camera: prst ? { prst } : null,
})

/** everything 3-D taken off: Reset in Word's 3-D Format and 3-D Rotation */
export const NO_3D: Shape3dPatch = {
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

/** the gallery entry a box's 3-D stands on, for the menus' current mark */
export function currentBevel(s: TextboxScene3D | undefined): string | null {
  return s?.bevelTop?.preset ?? null
}

export function currentCamera(s: TextboxScene3D | undefined): string | null {
  return s && s.cameraPreset !== 'orthographicFront' ? s.cameraPreset : null
}
