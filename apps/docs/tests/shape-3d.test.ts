// @vitest-environment jsdom
/**
 * Word shapes in 3-D (Format Shape > 3-D Format / 3-D Rotation): the shape's
 * a:scene3d + a:sp3d are read into the box, drawn with Slides' projection and
 * shading as a border image that may reach past the box, and kept as written
 * when the document is saved.
 */
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { Editor } from '@tiptap/core'
import { parseDocx, saveDocx, type TextboxDisplay } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { textboxBoxStyle } from '../src/renderer/editor/protected-render'
import { selectBoxAt } from '../src/renderer/editor/selected-box'
import { boxTurnDeg, outlineRings, shape3dRender } from '../src/renderer/editor/shape-3d'
import { commandRunner } from './helpers/ribbon-props'

const EMU = 9525

/** A Word text box whose wps:spPr carries the given 3-D markup. */
const shape3d = (spPr3d: string, prst = 'rect', fill = '<a:srgbClr val="4472C4"/>') =>
  '<w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" ' +
  'relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  `<wp:positionH relativeFrom="column"><wp:posOffset>${40 * EMU}</wp:posOffset></wp:positionH>` +
  `<wp:positionV relativeFrom="paragraph"><wp:posOffset>${20 * EMU}</wp:posOffset></wp:positionV>` +
  `<wp:extent cx="${200 * EMU}" cy="${100 * EMU}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>` +
  '<wp:docPr id="2" name="Text Box 2"/><wp:cNvGraphicFramePr/>' +
  '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  '<wps:wsp><wps:cNvPr id="2" name="Text Box 2"/><wps:cNvSpPr txBox="1"/><wps:spPr>' +
  `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${200 * EMU}" cy="${100 * EMU}"/></a:xfrm>` +
  `<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom><a:solidFill>${fill}</a:solidFill>` +
  '<a:ln w="12700"><a:solidFill><a:srgbClr val="2F528F"/></a:solidFill></a:ln>' +
  `${spPr3d}</wps:spPr>` +
  '<wps:txbx><w:txbxContent><w:p><w:r><w:t>Relief</w:t></w:r></w:p></w:txbxContent></wps:txbx>' +
  '<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>'

const PERSPECTIVE =
  '<a:scene3d><a:camera prst="perspectiveRelaxedModerately"><a:rot lat="18000000" lon="0" rev="0"/></a:camera>' +
  '<a:lightRig rig="threePt" dir="t"/></a:scene3d>' +
  '<a:sp3d extrusionH="381000" prstMaterial="plastic">' +
  '<a:bevelT w="101600" h="38100" prst="angle"/>' +
  '<a:extrusionClr><a:schemeClr val="accent2"/></a:extrusionClr>' +
  '<a:contourClr><a:srgbClr val="FF0000"/></a:contourClr></a:sp3d>'

const BEVEL_ONLY =
  '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>' +
  '<a:sp3d><a:bevelT/></a:sp3d>'

const body = (drawing: string) =>
  `<w:p><w:r>${drawing}</w:r></w:p><w:p><w:r><w:t>Text</w:t></w:r></w:p>`

async function boxesOf(bodyXml: string): Promise<TextboxDisplay[]> {
  const parsed = await parseDocx(await buildDocx({ bodyXml }))
  return parsed.blocks.flatMap((block) => block.textboxes ?? [])
}

const svgOf = (css: string) =>
  decodeURIComponent(
    /border-image-source:url\("data:image\/svg\+xml,([^"]+)"\)/.exec(css)?.[1] ?? '',
  )

const outsetOf = (css: string) =>
  (/border-image-outset:([^;]+)/.exec(css)?.[1] ?? '').split(' ').map((v) => parseFloat(v))

describe('reading the 3-D of a Word shape', () => {
  it('reads camera, light, depth, bevel, material and colors off wps:spPr', async () => {
    const [box] = await boxesOf(body(shape3d(PERSPECTIVE)))
    expect(box?.scene3d).toEqual({
      cameraPreset: 'perspectiveRelaxedModerately',
      cameraRot: { lat: 18000000, lon: 0, rev: 0 },
      lightRig: 'threePt',
      lightDir: 't',
      extrusionEmu: 381000,
      material: 'plastic',
      bevelTop: { wEmu: 101600, hEmu: 38100, preset: 'angle' },
      // accent2 of the default Office theme
      extrusionColor: expect.stringMatching(/^[0-9A-F]{6}$/),
      // a colour with no width is kept but draws nothing
      contour: { wEmu: 0, color: 'FF0000' },
    })
  })

  it('takes the defaults Word leaves out of a bare a:bevelT', async () => {
    const [box] = await boxesOf(body(shape3d(BEVEL_ONLY)))
    expect(box?.scene3d?.bevelTop).toEqual({ wEmu: 76200, hEmu: 76200, preset: 'circle' })
  })

  it('leaves a flat shape flat', async () => {
    const [box] = await boxesOf(body(shape3d('')))
    expect(box?.scene3d).toBeUndefined()
    // a light rig with no camera is not 3-D either
    const [rigOnly] = await boxesOf(
      body(shape3d('<a:scene3d><a:lightRig rig="threePt" dir="t"/></a:scene3d>')),
    )
    expect(rigOnly?.scene3d).toBeUndefined()
  })
})

describe('drawing a Word shape in 3-D', () => {
  const base: TextboxDisplay = {
    paras: [{ runs: [{ text: 'Relief' }] }] as TextboxDisplay['paras'],
    widthPx: 200,
    heightPx: 100,
    fill: '4472C4',
    borderColor: '2F528F',
    borderWidthPx: 1.33,
  }

  it('meshes a tilted, extruded shape and lets it reach past its box', () => {
    const style = textboxBoxStyle({
      ...base,
      scene3d: {
        cameraPreset: 'perspectiveRelaxedModerately',
        cameraRot: { lat: 18000000, lon: 0, rev: 0 },
        lightRig: 'threePt',
        lightDir: 't',
        extrusionEmu: 381000,
      },
    })
    // the faces replace the flat geometry: no flat background, no CSS border
    expect(style).toContain('border-image-source:url("data:image/svg+xml,')
    expect(style).toContain('border-image-slice:0 fill')
    expect(style).not.toContain('background-color')
    expect(style).not.toContain('border-color')
    const svg = svgOf(style)
    // seen from above: the tilted front cap and the wall below it, shaded apart
    const fills = [...svg.matchAll(/fill="(#[0-9a-f]{6})"/gi)].map((m) => m[1]!.toLowerCase())
    expect(fills.length).toBeGreaterThanOrEqual(2)
    expect(new Set(fills).size).toBeGreaterThanOrEqual(2)
    // 40 px of depth seen from above reaches past at least one edge of the box
    expect(Math.max(...outsetOf(style))).toBeGreaterThan(5)
  })

  it('draws a straight-on bevel inside the outline, with lit bands', () => {
    const style = textboxBoxStyle({
      ...base,
      scene3d: {
        cameraPreset: 'orthographicFront',
        lightRig: 'threePt',
        lightDir: 't',
        bevelTop: { wEmu: 76200, hEmu: 76200, preset: 'circle' },
      },
    })
    const svg = svgOf(style)
    expect(svg.match(/<path /g)!.length).toBeGreaterThan(4)
    // a bevel stays within the box: only the pixel of slack around it
    for (const v of outsetOf(style)) expect(v).toBeLessThanOrEqual(2)
  })

  it('turns a shape whose camera only revolves it, in the box and in the editor rotator alike', () => {
    const spun: TextboxDisplay = {
      ...base,
      rotDeg: 10,
      scene3d: { cameraPreset: 'orthographicFront', cameraRot: { lat: 0, lon: 0, rev: 1800000 } },
    }
    expect(boxTurnDeg(spun)).toBe(10 - 30)
    expect(textboxBoxStyle(spun)).toContain('transform:rotate(-20deg)')
    // nothing to shade: the flat geometry stays
    expect(textboxBoxStyle(spun)).not.toContain('border-image')
    expect(textboxBoxStyle(spun, { editorChrome: true })).not.toContain('rotate(')
  })

  it('keeps lines, and pictures seen head-on or cut to an outline, flat', () => {
    const scene3d = { cameraPreset: 'perspectiveFront', extrusionEmu: 190500 }
    const picture = { ...base, fillImageDataUrl: 'data:image/png;base64,AAAA' }
    expect(shape3dRender({ ...base, prst: 'line', scene3d }, 200, 100)).toBeNull()
    // head-on, the walls hide behind the picture and the frame maps onto itself
    expect(shape3dRender({ ...picture, scene3d }, 200, 100)).toBeNull()
    // turned, it would be drawn in 3-D, but the outline's clip would cut its walls
    const turned = { cameraPreset: 'isometricLeftDown', extrusionEmu: 190500 }
    expect(shape3dRender({ ...picture, scene3d: turned }, 200, 100)).not.toBeNull()
    expect(shape3dRender({ ...picture, prst: 'ellipse', scene3d: turned }, 200, 100)).toBeNull()
    // a Process box is a rectangle: nothing of it to cut
    expect(
      shape3dRender({ ...picture, prst: 'flowChartProcess', scene3d: turned }, 200, 100),
    ).not.toBeNull()
    expect(textboxBoxStyle({ ...base, scene3d: undefined })).not.toContain('border-image')
  })

  it('follows the preset outline and its flips', () => {
    const [ellipse] = outlineRings({ ...base, prst: 'ellipse' }, 200, 100)
    expect(ellipse!.length).toBeGreaterThan(40)
    const [tri] = outlineRings({ ...base, prst: 'rtTriangle' }, 200, 100)
    const [flipped] = outlineRings({ ...base, prst: 'rtTriangle', flipH: true }, 200, 100)
    expect(flipped).toEqual(tri!.map((v, i) => (i % 2 === 0 ? 200 - v : v)))
  })
})

describe('saving a Word shape in 3-D', () => {
  it('keeps the 3-D markup as written when the shape is turned and saved', async () => {
    const parsed = await parseDocx(await buildDocx({ bodyXml: body(shape3d(PERSPECTIVE)) }))
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    let pos = -1
    editor.state.doc.forEach((node, at) => {
      if (node.type.name === 'docProtected' && node.attrs.textboxes) pos = at
    })
    expect(pos).toBeGreaterThanOrEqual(0)
    editor.view.dispatch(selectBoxAt(editor.state.tr, pos, 0))
    commandRunner(editor)('picture-rotate', '90')

    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const saved = await saveDocx(parsed, plan.saveBlocks)
    const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string')
    expect(xml).toMatch(/<wps:spPr><a:xfrm rot="5400000">/)
    expect(xml).toContain(
      '<a:camera prst="perspectiveRelaxedModerately"><a:rot lat="18000000" lon="0" rev="0"/></a:camera>',
    )
    expect(xml).toContain('<a:bevelT w="101600" h="38100" prst="angle"/>')
    const [again] = (await parseDocx(saved)).blocks.flatMap((block) => block.textboxes ?? [])
    expect(again?.rotDeg).toBe(90)
    expect(again?.scene3d).toEqual(
      parsed.blocks.flatMap((block) => block.textboxes ?? [])[0]?.scene3d,
    )
    editor.destroy()
  })
})
