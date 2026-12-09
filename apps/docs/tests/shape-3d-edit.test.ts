// @vitest-environment jsdom
/**
 * Format Shape > 3-D on a Word shape, editor side: the ribbon's Bevel and 3-D
 * Rotation galleries and the 3-D Options dialog run the 'shape-3d' command,
 * the agent (built-in or MCP, through apply_ops) runs setShape3d, and the save
 * writes what changed into the shape's wps:spPr. On screen the text and a
 * picture fill lie on the tilted face.
 */
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { Editor } from '@tiptap/core'
import { parseDocx, saveDocx, type TextboxDisplay } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { executeOps } from '../src/renderer/ai/ops'
import {
  draftOf,
  sceneOfDraft,
  shape3dEditFromDialog,
} from '../src/renderer/components/Shape3dDialog'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { textboxBoxStyle } from '../src/renderer/editor/protected-render'
import { selectBoxAt } from '../src/renderer/editor/selected-box'
import { shape3dRender } from '../src/renderer/editor/shape-3d'
import { selectedShape3d, shape3dEditOf } from '../src/renderer/editor/shape-3d-edit'
import { NO_3D, bevelPick, rotationPick } from '../src/renderer/editor/shape-3d-presets'
import { commandRunner } from './helpers/ribbon-props'

const EMU = 9525

const shapeXml = (spPr3d = '', bodyPr = '<wps:bodyPr/>') =>
  '<w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" ' +
  'relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  `<wp:positionH relativeFrom="column"><wp:posOffset>${40 * EMU}</wp:posOffset></wp:positionH>` +
  `<wp:positionV relativeFrom="paragraph"><wp:posOffset>${20 * EMU}</wp:posOffset></wp:positionV>` +
  `<wp:extent cx="${200 * EMU}" cy="${100 * EMU}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>` +
  '<wp:docPr id="2" name="Rectangle 2"/><wp:cNvGraphicFramePr/>' +
  '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  '<wps:wsp><wps:cNvSpPr/><wps:spPr>' +
  `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${200 * EMU}" cy="${100 * EMU}"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill>' +
  '<a:ln w="12700"><a:solidFill><a:srgbClr val="2F528F"/></a:solidFill></a:ln>' +
  `${spPr3d}</wps:spPr>` +
  '<wps:txbx><w:txbxContent><w:p><w:r><w:t>Relief</w:t></w:r></w:p></w:txbxContent></wps:txbx>' +
  `${bodyPr}</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>`

const body = (drawing: string) =>
  `<w:p><w:r>${drawing}</w:r></w:p><w:p><w:r><w:t>Text</w:t></w:r></w:p>`

const ISO_BEVEL =
  '<a:scene3d><a:camera prst="isometricLeftDown"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>' +
  '<a:sp3d extrusionH="190500"><a:bevelT/></a:sp3d>'

async function open(spPr3d = '', bodyPr?: string) {
  const parsed = await parseDocx(await buildDocx({ bodyXml: body(shapeXml(spPr3d, bodyPr)) }))
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  let pos = -1
  let blockIndex = -1
  let i = 0
  editor.state.doc.forEach((node, at) => {
    if (node.type.name === 'docProtected' && node.attrs.textboxes && pos < 0) {
      pos = at
      blockIndex = i
    }
    i++
  })
  const select = () => editor.view.dispatch(selectBoxAt(editor.state.tr, pos, 0))
  const box = () => (editor.state.doc.nodeAt(pos)!.attrs.textboxes as TextboxDisplay[])[0]!
  const save = async () => {
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const saved = await saveDocx(parsed, plan.saveBlocks)
    const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string')
    const [again] = (await parseDocx(saved)).blocks.flatMap((b) => b.textboxes ?? [])
    return { xml, again }
  }
  return { editor, pos, blockIndex, select, box, save }
}

describe('the 3-D galleries and their command', () => {
  it('bevels a flat shape and saves the bevel after its line', async () => {
    const doc = await open()
    doc.select()
    expect(selectedShape3d(doc.editor)).toEqual({ scene3d: undefined })
    commandRunner(doc.editor)('shape-3d', JSON.stringify(bevelPick('coolSlant')))
    expect(doc.box().scene3d).toEqual({
      cameraPreset: 'orthographicFront',
      lightRig: 'threePt',
      lightDir: 't',
      bevelTop: { wEmu: 165100, hEmu: 76200, preset: 'coolSlant' },
    })
    const { xml, again } = await doc.save()
    expect(xml).toContain(
      '</a:ln><a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>' +
        '<a:sp3d><a:bevelT w="165100" prst="coolSlant"/></a:sp3d></wps:spPr>',
    )
    expect(again?.scene3d).toEqual(doc.box().scene3d)
    doc.editor.destroy()
  })

  it('turns a shape with a rotation preset and takes the 3-D off again', async () => {
    const doc = await open(ISO_BEVEL)
    doc.select()
    commandRunner(doc.editor)('shape-3d', JSON.stringify(rotationPick('perspectiveRight')))
    expect(doc.box().scene3d?.cameraPreset).toBe('perspectiveRight')
    // the bevel and depth are untouched by a rotation
    expect(doc.box().scene3d?.extrusionEmu).toBe(190500)
    let saved = await doc.save()
    expect(saved.xml).toContain('<a:camera prst="perspectiveRight"/>')
    expect(saved.xml).toContain('<a:sp3d extrusionH="190500"><a:bevelT/></a:sp3d>')

    commandRunner(doc.editor)('shape-3d', JSON.stringify(NO_3D))
    expect(doc.box().scene3d).toBeUndefined()
    saved = await doc.save()
    expect(saved.xml).not.toContain('a:scene3d')
    expect(saved.xml).not.toContain('a:sp3d')
    expect(saved.again?.scene3d).toBeUndefined()
    doc.editor.destroy()
  })

  it('refuses a payload the file could not hold, and changes nothing for it', async () => {
    expect(shape3dEditOf('{"bevel":{"prst":"circle\\"/><x"}}')).toBeNull()
    expect(shape3dEditOf('{"extrusion":-5}')).toBeNull()
    expect(shape3dEditOf('{"camera":{"prst":"perspectiveLeft","rot":{"lat":"x"}}}')).toBeNull()
    expect(shape3dEditOf('{"unknown":1}')).toBeNull()
    expect(shape3dEditOf('not json')).toBeNull()
    expect(shape3dEditOf('{"extrusionColor":"#00ff00"}')).toEqual({
      patch: { extrusionColor: '#00FF00' },
    })
    const doc = await open(ISO_BEVEL)
    doc.select()
    const before = doc.box().scene3d
    commandRunner(doc.editor)('shape-3d', '{"material":"metal","extrusion":-1}')
    expect(doc.box().scene3d).toEqual(before)
    doc.editor.destroy()
  })

  it('offers no 3-D for a line', async () => {
    const doc = await open()
    const line = { ...doc.box(), prst: 'line' }
    doc.editor.view.dispatch(
      doc.editor.state.tr.setNodeMarkup(doc.pos, undefined, {
        ...doc.editor.state.doc.nodeAt(doc.pos)!.attrs,
        textboxes: [line],
      }),
    )
    doc.select()
    expect(selectedShape3d(doc.editor)).toBeNull()
    doc.editor.destroy()
  })
})

describe('the 3-D Options dialog', () => {
  it('changes nothing when opened and closed with OK', async () => {
    const [box] = (
      await parseDocx(await buildDocx({ bodyXml: body(shapeXml(ISO_BEVEL)) }))
    ).blocks.flatMap((b) => b.textboxes ?? [])
    const edit = shape3dEditFromDialog(box!.scene3d, draftOf(box!.scene3d))
    expect(edit).toEqual({ patch: {} })
    expect(sceneOfDraft(draftOf(undefined))).toBeUndefined()
  })

  it('writes the angles, depth, contour, material, lighting and Keep text flat it is given', async () => {
    const doc = await open(ISO_BEVEL)
    doc.select()
    const was = doc.box().scene3d
    const draft = {
      ...draftOf(was),
      rot: { lat: 1200000, lon: 1800000, rev: 0 },
      depthEmu: 254000,
      depthColor: 'C00000',
      contourEmu: 12700,
      contourColor: '00B050',
      material: 'metal',
      lightRig: 'sunrise',
      lightRot: { lat: 0, lon: 0, rev: 2700000 },
      flatText: true,
    }
    const edit = shape3dEditFromDialog(was, draft)
    commandRunner(doc.editor)(
      'shape-3d',
      JSON.stringify({ ...edit.patch, flatText: edit.flatText }),
    )
    const { xml, again } = await doc.save()
    expect(xml).toContain(
      '<a:camera prst="isometricLeftDown"><a:rot lat="1200000" lon="1800000" rev="0"/></a:camera>',
    )
    expect(xml).toContain(
      '<a:lightRig rig="sunrise" dir="t"><a:rot lat="0" lon="0" rev="2700000"/></a:lightRig>',
    )
    expect(xml).toMatch(
      /<a:sp3d extrusionH="254000" contourW="12700" prstMaterial="metal"><a:bevelT\/><a:extrusionClr><a:srgbClr val="C00000"\/><\/a:extrusionClr><a:contourClr><a:srgbClr val="00B050"\/><\/a:contourClr><\/a:sp3d>/,
    )
    expect(xml).toContain('<wps:bodyPr><a:flatTx/></wps:bodyPr>')
    expect(again?.scene3d).toEqual(doc.box().scene3d)
    expect(again?.scene3d?.flatText).toBe(true)
    doc.editor.destroy()
  })
})

describe('setShape3d for the agent and MCP clients', () => {
  it('puts a rotation, bevel, depth and material on the shapes of a block', async () => {
    const doc = await open()
    const outcome = executeOps(doc.editor, [
      {
        op: 'setShape3d',
        target: { blockIndexes: [doc.blockIndex] },
        rotation: 'isometricLeftDown',
        bevel: 'circle',
        depth: 20,
        depthColor: '#7F7F7F',
        material: 'metal',
        lighting: 'balanced',
      },
    ])
    expect(outcome.ok).toBe(true)
    expect(doc.box().scene3d).toEqual({
      cameraPreset: 'isometricLeftDown',
      lightRig: 'balanced',
      lightDir: 't',
      bevelTop: { wEmu: 76200, hEmu: 76200, preset: 'circle' },
      extrusionEmu: 254000,
      extrusionColor: '7F7F7F',
      material: 'metal',
    })
    const { again } = await doc.save()
    expect(again?.scene3d).toEqual(doc.box().scene3d)
    doc.editor.destroy()
  })

  it('turns by degrees from the shape’s own angles and takes everything off with reset', async () => {
    const doc = await open(ISO_BEVEL)
    let outcome = executeOps(doc.editor, [
      { op: 'setShape3d', target: { blockIndexes: [doc.blockIndex] }, rotationZ: 15 },
    ])
    expect(outcome.ok).toBe(true)
    // isometricLeftDown is lat 35°, lon 45°: only the turn about z is new
    expect(doc.box().scene3d?.cameraRot).toEqual({ lat: 2100000, lon: 2700000, rev: 900000 })
    outcome = executeOps(doc.editor, [
      { op: 'setShape3d', target: { blockIndexes: [doc.blockIndex] }, reset: true },
    ])
    expect(outcome.ok).toBe(true)
    expect(doc.box().scene3d).toBeUndefined()
    doc.editor.destroy()
  })

  it('refuses unknown presets with the usage line, and applies nothing', async () => {
    const doc = await open()
    const outcome = executeOps(doc.editor, [
      { op: 'setShape3d', target: { blockIndexes: [doc.blockIndex] }, material: 'gold' },
    ])
    expect(outcome.ok).toBe(false)
    expect(outcome.error).toMatch(/material must be one of/)
    expect(outcome.error).toMatch(/usage: \{ op: "setShape3d"/)
    expect(doc.box().scene3d).toBeUndefined()
    doc.editor.destroy()
  })
})

describe('what lies on the tilted face', () => {
  const base: TextboxDisplay = {
    paras: [{ runs: [{ text: 'Relief' }] }] as TextboxDisplay['paras'],
    widthPx: 200,
    heightPx: 100,
    fill: '4472C4',
    borderColor: '2F528F',
    borderWidthPx: 1.33,
  }
  const iso = {
    cameraPreset: 'isometricLeftDown',
    lightRig: 'threePt',
    lightDir: 't',
    extrusionEmu: 190500,
  }

  const pathsOf = (css: string): number[][] => {
    const svg = decodeURIComponent(
      /border-image-source:url\("data:image\/svg\+xml,([^"]+)"\)/.exec(css)?.[1] ?? '',
    )
    return [...svg.matchAll(/ d="([^"]+)"/g)].map((m) =>
      (m[1]!.match(/-?\d+(?:\.\d+)?/g) ?? []).map(Number),
    )
  }

  it('tilts the text with the face, and draws the faces where the projection puts them', () => {
    const render = shape3dRender({ ...base, scene3d: iso }, 200, 100)!
    expect(render.warp).toBeDefined()
    const style = textboxBoxStyle({ ...base, scene3d: iso })
    expect(style).toMatch(
      /transform:translate\(-100px,-50px\) matrix\([^)]+\) translate\(100px,50px\)/,
    )
    // the faces drawn on the box, carried by the box's map, are the projected faces
    const flat = pathsOf(textboxBoxStyle({ ...base, scene3d: { ...iso, flatText: true } }))
    const warped = pathsOf(style)
    const m = render.warp!
    expect(warped.length).toBe(flat.length)
    warped.forEach((pts, f) => {
      for (let i = 0; i + 1 < pts.length; i += 2) {
        const x = pts[i]!
        const y = pts[i + 1]!
        expect(m[0]! * x + m[1]! * y + m[2]!).toBeCloseTo(flat[f]![i]!, 0)
        expect(m[3]! * x + m[4]! * y + m[5]!).toBeCloseTo(flat[f]![i + 1]!, 0)
      }
    })
  })

  it('keeps the text upright when it is kept flat', () => {
    const style = textboxBoxStyle({ ...base, scene3d: { ...iso, flatText: true } })
    expect(style).toContain('border-image-source')
    expect(style).not.toContain('matrix')
  })

  it('lays a picture fill on the face, under its bevel and beside its walls', () => {
    const picture: TextboxDisplay = {
      ...base,
      fill: undefined,
      fillImageDataUrl: 'data:image/png;base64,AAAA',
      scene3d: {
        cameraPreset: 'perspectiveLeft',
        lightRig: 'threePt',
        lightDir: 't',
        extrusionEmu: 95250,
        bevelTop: { wEmu: 76200, hEmu: 76200, preset: 'circle' },
      },
    }
    const style = textboxBoxStyle(picture)
    // the picture stays the box's own background, drawn through the face's map
    expect(style).toContain('background-image:url("data:image/png;base64,AAAA")')
    expect(style).toMatch(/transform:translate\(-100px,-50px\) matrix3d\(/)
    expect(style).toContain('border-image-source')
  })
})
