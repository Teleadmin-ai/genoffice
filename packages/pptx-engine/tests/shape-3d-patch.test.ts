/**
 * Format Shape > 3-D Format > Distance from ground: a:sp3d's z, which Word and
 * PowerPoint write in EMU and allow below the ground too.
 */
import { describe, expect, it } from 'vitest'
import { patch3dXml, patchScene3dModel, SHAPE_3D_KEYS } from '../src/effects-xml'
import type { Scene3D } from '../src/types'

describe('distance from ground (a:sp3d z)', () => {
  const sp3d = '<a:sp3d extrusionH="76200"><a:bevelT/></a:sp3d>'

  it('is one of the 3-D keys a patch may carry', () => {
    expect(SHAPE_3D_KEYS).toContain('z')
  })

  // z leads the attributes, in CT_Shape3D order, as Word writes it
  it('writes, moves below the ground and removes z on a:sp3d, keeping its children', () => {
    const up = patch3dXml(undefined, sp3d, { z: 25400 })
    expect(up.sp3d).toBe('<a:sp3d z="25400" extrusionH="76200"><a:bevelT/></a:sp3d>')
    const down = patch3dXml(undefined, up.sp3d, { z: -12700 })
    expect(down.sp3d).toBe('<a:sp3d z="-12700" extrusionH="76200"><a:bevelT/></a:sp3d>')
    expect(patch3dXml(undefined, down.sp3d, { z: null }).sp3d).toBe(sp3d)
  })

  it('follows in the model', () => {
    expect(patchScene3dModel(undefined, { z: 25400 })?.zEmu).toBe(25400)
    const lifted: Scene3D = { cameraPreset: 'orthographicFront', zEmu: 25400, extrusionEmu: 76200 }
    const flat = patchScene3dModel(lifted, { z: null })
    expect(flat?.zEmu).toBeUndefined()
    expect(flat?.extrusionEmu).toBe(76200)
  })
})
