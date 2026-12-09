/**
 * Format Shape > 3-D on a Word shape, engine side: the 3-D a shape takes from
 * its theme effect style, Keep text flat, and the markup an edit writes into
 * wps:spPr (only the parts that changed, in schema order) and reads back.
 */
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import {
  applyShape3dPatch,
  parseDocx,
  patchBodyPrFlatText,
  patchShapeStyles,
  patchSpPr3d,
  shape3dPatchOf,
  type TextboxDisplay,
  type TextboxScene3D,
} from '../src/index'
import { buildDocx } from './helpers/build-docx'

const EMU = 9525

const shapeXml = (spPrExtra: string, opts: { effectIdx?: number; bodyPr?: string } = {}) =>
  '<w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" ' +
  'relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  `<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>` +
  `<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
  `<wp:extent cx="${200 * EMU}" cy="${100 * EMU}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>` +
  '<wp:docPr id="2" name="Rectangle 2"/><wp:cNvGraphicFramePr/>' +
  '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  '<wps:wsp><wps:cNvSpPr/><wps:spPr>' +
  `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${200 * EMU}" cy="${100 * EMU}"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
  `${spPrExtra}</wps:spPr>` +
  (opts.effectIdx !== undefined
    ? '<wps:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef>' +
      '<a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef>' +
      `<a:effectRef idx="${opts.effectIdx}"><a:schemeClr val="accent2"/></a:effectRef>` +
      '<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></wps:style>'
    : '') +
  '<wps:txbx><w:txbxContent><w:p><w:r><w:t>Box</w:t></w:r></w:p></w:txbxContent></wps:txbx>' +
  `${opts.bodyPr ?? '<wps:bodyPr/>'}</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>`

const body = (drawing: string) => `<w:p><w:r>${drawing}</w:r></w:p>`

/** an Office 2007-style theme whose third effect style is bevelled (Intense Effect) */
const THEME_3D =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme"><a:themeElements>' +
  '<a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>' +
  '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F497D"/></a:dk2>' +
  '<a:lt2><a:srgbClr val="EEECE1"/></a:lt2><a:accent1><a:srgbClr val="4F81BD"/></a:accent1>' +
  '<a:accent2><a:srgbClr val="C0504D"/></a:accent2><a:accent3><a:srgbClr val="9BBB59"/></a:accent3>' +
  '<a:accent4><a:srgbClr val="8064A2"/></a:accent4><a:accent5><a:srgbClr val="4BACC6"/></a:accent5>' +
  '<a:accent6><a:srgbClr val="F79646"/></a:accent6><a:hlink><a:srgbClr val="0000FF"/></a:hlink>' +
  '<a:folHlink><a:srgbClr val="800080"/></a:folHlink></a:clrScheme>' +
  '<a:fontScheme name="Office"><a:majorFont><a:latin typeface="Cambria"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>' +
  '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>' +
  '<a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' +
  '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>' +
  '<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>' +
  '<a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>' +
  '<a:ln w="38100"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>' +
  '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle>' +
  '<a:effectStyle><a:effectLst/>' +
  '<a:scene3d><a:camera prst="orthographicFront"><a:rot lat="0" lon="0" rev="0"/></a:camera>' +
  '<a:lightRig rig="threePt" dir="t"><a:rot lat="0" lon="0" rev="1200000"/></a:lightRig></a:scene3d>' +
  '<a:sp3d><a:bevelT w="63500" h="25400"/><a:extrusionClr><a:schemeClr val="phClr"><a:lumMod val="50000"/></a:schemeClr></a:extrusionClr></a:sp3d>' +
  '</a:effectStyle></a:effectStyleLst>' +
  '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' +
  '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>' +
  '</a:fmtScheme></a:themeElements></a:theme>'

const THEME_PART = {
  path: 'word/theme/theme1.xml',
  xml: THEME_3D,
  contentType: 'application/vnd.openxmlformats-officedocument.theme+xml',
}

async function boxesOf(
  bodyXml: string,
  theme: boolean | string = false,
): Promise<TextboxDisplay[]> {
  const part = typeof theme === 'string' ? { ...THEME_PART, xml: theme } : THEME_PART
  const docx = await buildDocx({ bodyXml, ...(theme ? { extraParts: [part] } : {}) })
  return (await parseDocx(docx)).blocks.flatMap((b) => b.textboxes ?? [])
}

const SP_PR =
  '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill>' +
  '<a:ln w="12700"><a:solidFill><a:srgbClr val="2F528F"/></a:solidFill></a:ln></wps:spPr>'

describe('the 3-D of a theme effect style', () => {
  it("is what a shape without its own takes, with the reference's color for phClr", async () => {
    const [box] = await boxesOf(body(shapeXml('', { effectIdx: 3 })), true)
    expect(box?.scene3d).toMatchObject({
      cameraPreset: 'orthographicFront',
      lightRig: 'threePt',
      lightRot: { lat: 0, lon: 0, rev: 1200000 },
      bevelTop: { wEmu: 63500, hEmu: 25400, preset: 'circle' },
      // accent2 C0504D at 50% luminance
      extrusionColor: '602827',
      themed: true,
    })
    expect(box?.themeEffect3d).toBe(true)
  })

  it('gives way to the shape’s own scene and 3-D format, each on its own', async () => {
    const own =
      '<a:scene3d><a:camera prst="isometricLeftDown"/><a:lightRig rig="flat" dir="t"/></a:scene3d>'
    const [box] = await boxesOf(body(shapeXml(own, { effectIdx: 3 })), true)
    expect(box?.scene3d?.cameraPreset).toBe('isometricLeftDown')
    expect(box?.scene3d?.lightRig).toBe('flat')
    // the bevel is still the style's
    expect(box?.scene3d?.bevelTop?.wEmu).toBe(63500)
    expect(box?.scene3d?.themed).toBe(true)
  })

  it('leaves a shape on a flat effect style flat', async () => {
    const [box] = await boxesOf(body(shapeXml('', { effectIdx: 1 })), true)
    expect(box?.scene3d).toBeUndefined()
    expect(box?.themeEffect3d).toBeUndefined()
  })

  it('marks a style with a 3-D format but no scene, so a bevel taken off stays off', async () => {
    // the style's bevel shows under the shape's own scene
    const bevelOnly = THEME_3D.replace(/<a:scene3d>[\s\S]*?<\/a:scene3d>/, '').replace(
      /<a:extrusionClr>[\s\S]*?<\/a:extrusionClr>/,
      '',
    )
    const own =
      '<a:scene3d><a:camera prst="isometricLeftDown"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>'
    const [box] = await boxesOf(body(shapeXml(own, { effectIdx: 3 })), bevelOnly)
    expect(box?.scene3d?.bevelTop?.wEmu).toBe(63500)
    expect(box?.themeEffect3d).toBe(true)
    // turned still, its bevel taken off: the shape states an empty 3-D format over the style's
    const now = applyShape3dPatch(box!.scene3d, { bevel: null })
    const spPr = patchSpPr3d(
      SP_PR.replace('</wps:spPr>', `${own}</wps:spPr>`),
      shape3dPatchOf(box!.scene3d, now),
      !!box!.themeEffect3d,
    )
    expect(spPr).toContain(`${own}<a:sp3d/></wps:spPr>`)
  })
})

describe('Keep text flat', () => {
  it('is read off wps:bodyPr a:flatTx', async () => {
    const scene =
      '<a:scene3d><a:camera prst="perspectiveLeft"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>'
    const [box] = await boxesOf(
      body(shapeXml(scene, { bodyPr: '<wps:bodyPr><a:spAutoFit/><a:flatTx/></wps:bodyPr>' })),
    )
    expect(box?.scene3d?.flatText).toBe(true)
  })

  it('goes in after the autofit and comes out again', () => {
    const drawing = '<wps:wsp><wps:bodyPr rot="0"><a:spAutoFit/></wps:bodyPr></wps:wsp>'
    const flat = patchBodyPrFlatText(drawing, true)
    expect(flat).toBe(
      '<wps:wsp><wps:bodyPr rot="0"><a:spAutoFit/><a:flatTx/></wps:bodyPr></wps:wsp>',
    )
    expect(patchBodyPrFlatText(flat, false)).toBe(drawing)
    // a self-closed bodyPr opens up for it
    expect(patchBodyPrFlatText('<wps:wsp><wps:bodyPr/></wps:wsp>', true)).toBe(
      '<wps:wsp><wps:bodyPr><a:flatTx/></wps:bodyPr></wps:wsp>',
    )
  })
})

describe('what an edit writes into wps:spPr', () => {
  it('puts the scene and the 3-D format after the line, in schema order', () => {
    const out = patchSpPr3d(SP_PR, {
      camera: { prst: 'isometricLeftDown' },
      bevel: { prst: 'circle', w: 76200, h: 76200 },
      material: 'metal',
      extrusion: 254000,
    })
    expect(out).toContain(
      '</a:ln><a:scene3d><a:camera prst="isometricLeftDown"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>' +
        '<a:sp3d extrusionH="254000" prstMaterial="metal"><a:bevelT/></a:sp3d></wps:spPr>',
    )
  })

  it("keeps a shape's own a:extLst last", () => {
    const withExt = SP_PR.replace(
      '</wps:spPr>',
      '<a:extLst><a:ext uri="{X}"><a14:hiddenFill/></a:ext></a:extLst></wps:spPr>',
    )
    const out = patchSpPr3d(withExt, { bevel: { prst: 'angle', w: 76200, h: 76200 } })
    expect(out).toMatch(/<\/a:ln><a:scene3d>.*<\/a:sp3d><a:extLst>/)
  })

  it('rewrites only what changed and drops a 3-D taken off', () => {
    const was: TextboxScene3D = {
      cameraPreset: 'perspectiveRight',
      cameraRot: { lat: 600000, lon: 19800000, rev: 0 },
      lightRig: 'threePt',
      lightDir: 't',
      bevelTop: { wEmu: 76200, hEmu: 76200, preset: 'circle' },
    }
    const now = applyShape3dPatch(was, { material: 'plastic' })!
    expect(shape3dPatchOf(was, now)).toEqual({ material: 'plastic' })
    const gone = applyShape3dPatch(was, {
      camera: null,
      lightRig: null,
      bevel: null,
    })
    expect(gone).toBeUndefined()
    const spPr = patchSpPr3d(
      SP_PR.replace(
        '</wps:spPr>',
        '<a:scene3d><a:camera prst="perspectiveRight"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>' +
          '<a:sp3d><a:bevelT/></a:sp3d></wps:spPr>',
      ),
      shape3dPatchOf(was, gone),
    )
    expect(spPr).toBe(SP_PR)
  })

  it('says a shape is flat, or has no 3-D format, when its theme style is 3-D', () => {
    const was: TextboxScene3D = {
      cameraPreset: 'orthographicFront',
      lightRig: 'threePt',
      bevelTop: { wEmu: 63500, hEmu: 25400, preset: 'circle' },
      themed: true,
    }
    const flat = patchSpPr3d(SP_PR, shape3dPatchOf(was, undefined), true)
    expect(flat).toContain(
      '</a:ln><a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d><a:sp3d/></wps:spPr>',
    )
    // turned with the style's bevel taken off: the style's 3-D format must not come back
    const turned = patchSpPr3d(
      SP_PR,
      shape3dPatchOf(was, {
        cameraPreset: 'isometricLeftDown',
        lightRig: 'threePt',
        lightDir: 't',
      }),
      true,
    )
    expect(turned).toContain(
      '<a:scene3d><a:camera prst="isometricLeftDown"/><a:lightRig rig="threePt" dir="t"/></a:scene3d><a:sp3d/>',
    )
  })

  it('writes into a wps:spPr that carries attributes (bwMode)', () => {
    const para = body(shapeXml('')).replace('<wps:spPr>', '<wps:spPr bwMode="auto">')
    const patched = patchShapeStyles(para, [
      { shape3d: { bevel: { prst: 'circle', w: 76200, h: 76200 } }, drawingIndex: 0 },
    ])
    expect(patched).toContain('<a:sp3d><a:bevelT/></a:sp3d></wps:spPr>')
    expect(patched).toContain('<wps:spPr bwMode="auto">')
  })

  it('patches the drawing of a paragraph and reads back as the model it came from', async () => {
    const docx = await buildDocx({ bodyXml: body(shapeXml('')) })
    const xml = await (await JSZip.loadAsync(docx)).file('word/document.xml')!.async('string')
    // the body's one paragraph (its text box holds paragraphs of its own)
    const para = xml.slice(xml.indexOf('<w:body>') + 8, xml.indexOf('<w:sectPr'))
    const now = applyShape3dPatch(undefined, {
      camera: { prst: 'obliqueTopRight' },
      extrusion: 190500,
      extrusionColor: '#FF0000',
      contour: { w: 12700, color: '#00FF00' },
      bevel: { prst: 'softRound', w: 152400, h: 50800 },
    })!
    const patched = patchShapeStyles(para, [
      { shape3d: shape3dPatchOf(undefined, now), drawingIndex: 0 },
    ])
    expect(patched).not.toBe(para)
    const [box] = await boxesOf(patched)
    expect(box?.scene3d).toEqual(now)
  })
})
