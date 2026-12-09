/**
 * Format Picture > 3-D on a Word picture, engine side: the 3-D its pic:spPr
 * carries is read for a picture alone in its paragraph and for one in a line
 * of text, and an edit writes the parts that changed back into that pic:spPr.
 */
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import {
  applyShape3dPatch,
  parseDocx,
  patchImageParagraphXml,
  patchPicture3d,
  patchShapeStyles,
  pictureScene3d,
  saveDocx,
  shape3dPatchOf,
  singlePictureSpPr,
} from '../src/index'
import { buildDocx } from './helpers/build-docx'

const EMU = 9525

/** a picture as Word writes it, with `spPrExtra` after its geometry */
const pictureDrawing = (spPrExtra: string, spPr?: string) =>
  '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
  `<wp:extent cx="${200 * EMU}" cy="${100 * EMU}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>` +
  '<wp:docPr id="1" name="Picture 1"/><wp:cNvGraphicFramePr/>' +
  '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
  '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:nvPicPr><pic:cNvPr id="1" name="photo.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
  '<pic:blipFill><a:blip r:embed="rId10"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  (spPr ??
    '<pic:spPr><a:xfrm><a:off x="0" y="0"/>' +
      `<a:ext cx="${200 * EMU}" cy="${100 * EMU}"/></a:xfrm>` +
      `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${spPrExtra}</pic:spPr>`) +
  '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>'

/** Word's "Bevel Perspective" picture style: a white line, a turned camera, a bevel */
const BEVEL_PERSPECTIVE =
  '<a:ln w="12700"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln>' +
  '<a:scene3d><a:camera prst="perspectiveLeft" fov="5400000"/>' +
  '<a:lightRig rig="threePt" dir="t"><a:rot lat="0" lon="0" rev="2700000"/></a:lightRig></a:scene3d>' +
  '<a:sp3d z="38100" extrusionH="76200" prstMaterial="plastic"><a:bevelT w="63500" h="38100"/>' +
  '<a:extrusionClr><a:schemeClr val="accent1"/></a:extrusionClr></a:sp3d>'

describe('a picture in 3-D', () => {
  it('reads the 3-D of a picture alone in its paragraph', async () => {
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml: `<w:p><w:r>${pictureDrawing(BEVEL_PERSPECTIVE)}</w:r></w:p>`,
        withImage: true,
      }),
    )
    const block = parsed.blocks.find((b) => b.type === 'image')
    expect(block?.imageScene3d).toEqual({
      cameraPreset: 'perspectiveLeft',
      cameraFov: 5400000,
      lightRig: 'threePt',
      lightDir: 't',
      lightRot: { lat: 0, lon: 0, rev: 2700000 },
      extrusionEmu: 76200,
      zEmu: 38100,
      material: 'plastic',
      bevelTop: { wEmu: 63500, hEmu: 38100, preset: 'circle' },
      // accent1 of the built-in Office palette
      extrusionColor: expect.stringMatching(/^[0-9A-F]{6}$/),
    })
  })

  it('reads the 3-D of a picture in a line of text', async () => {
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml:
          `<w:p><w:r><w:t xml:space="preserve">Before </w:t></w:r>` +
          `<w:r>${pictureDrawing(BEVEL_PERSPECTIVE)}</w:r><w:r><w:t> after</w:t></w:r></w:p>`,
        withImage: true,
      }),
    )
    const run = parsed.blocks.flatMap((b) => b.runs ?? []).find((r) => r.image)
    expect(run?.image?.scene3d?.cameraPreset).toBe('perspectiveLeft')
    expect(run?.image?.scene3d?.bevelTop?.wEmu).toBe(63500)
  })

  it('leaves a flat picture, and Word’s flat scene, without 3-D', () => {
    expect(pictureScene3d(pictureDrawing(''))).toBeUndefined()
    const flat =
      '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>'
    expect(pictureScene3d(pictureDrawing(flat))).toBeUndefined()
  })

  it('writes an edit into the picture’s own pic:spPr, after its line', () => {
    const xml = pictureDrawing(
      '<a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>',
    )
    const out = patchPicture3d(xml, {
      camera: { prst: 'isometricLeftDown' },
      bevel: { prst: 'angle', w: 50800, h: 50800 },
      z: 25400,
    })
    expect(out).toContain(
      '</a:ln><a:scene3d><a:camera prst="isometricLeftDown"/>' +
        '<a:lightRig rig="threePt" dir="t"/></a:scene3d>' +
        '<a:sp3d z="25400"><a:bevelT w="50800" h="50800" prst="angle"/></a:sp3d></pic:spPr>',
    )
    // read back the same
    expect(pictureScene3d(out)).toEqual({
      cameraPreset: 'isometricLeftDown',
      lightRig: 'threePt',
      lightDir: 't',
      zEmu: 25400,
      bevelTop: { wEmu: 50800, hEmu: 50800, preset: 'angle' },
    })
    // and taken off whole
    const back = patchPicture3d(out, {
      camera: null,
      bevel: null,
      z: null,
    })
    expect(back).toBe(xml)
  })

  it('opens a self-closed pic:spPr and leaves picture groups alone', () => {
    const out = patchPicture3d(pictureDrawing('', '<pic:spPr/>'), { bevel: { prst: 'circle' } })
    expect(out).toContain(
      '<pic:spPr><a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/>' +
        '</a:scene3d><a:sp3d><a:bevelT/></a:sp3d></pic:spPr>',
    )
    const group = pictureDrawing('') + pictureDrawing('')
    expect(patchPicture3d(group, { bevel: { prst: 'circle' } })).toBe(group)
  })

  it('neither reads nor writes the picture Word stands in for a chart it draws itself', () => {
    const fallback =
      '<mc:AlternateContent><mc:Choice Requires="cx1"><w:drawing><wp:inline>' +
      '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2014/chartex">' +
      '<cx:chart r:id="rId5"/></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice>' +
      `<mc:Fallback>${pictureDrawing(BEVEL_PERSPECTIVE)}</mc:Fallback></mc:AlternateContent>`
    expect(singlePictureSpPr(fallback)).toBeUndefined()
    expect(pictureScene3d(fallback)).toBeUndefined()
    expect(patchPicture3d(fallback, { bevel: { prst: 'circle' } })).toBe(fallback)
    // a picture in the Choice Word reads is its own
    const choice =
      `<mc:AlternateContent><mc:Choice Requires="wpg">${pictureDrawing('')}</mc:Choice>` +
      '<mc:Fallback><w:pict/></mc:Fallback></mc:AlternateContent>'
    expect(singlePictureSpPr(choice)).toMatch(/^<pic:spPr>/)
    expect(patchPicture3d(choice, { bevel: { prst: 'circle' } })).toContain(
      '<a:sp3d><a:bevelT/></a:sp3d></pic:spPr>',
    )
    // a legacy VML picture has no pic:spPr to hold it
    expect(
      singlePictureSpPr('<w:pict><v:shape><v:imagedata r:id="rId10"/></v:shape></w:pict>'),
    ).toBeUndefined()
  })

  it('saves only the parts that changed through the image paragraph patch', () => {
    const para = `<w:p><w:r>${pictureDrawing(BEVEL_PERSPECTIVE)}</w:r></w:p>`
    const was = pictureScene3d(para)!
    // the depth goes, the distance from ground moves: the camera, light and colour keep their bytes
    const now = applyShape3dPatch(was, { extrusion: null, z: 50800 })
    const patch = shape3dPatchOf(was, now)
    expect(patch).toEqual({ extrusion: null, z: 50800 })
    const out = patchImageParagraphXml(para, { scene3d: patch })
    expect(out).toContain(
      '<a:sp3d z="50800" prstMaterial="plastic"><a:bevelT w="63500" h="38100"/>' +
        '<a:extrusionClr><a:schemeClr val="accent1"/></a:extrusionClr></a:sp3d>',
    )
    expect(out).toContain(
      '<a:camera prst="perspectiveLeft" fov="5400000"/><a:lightRig rig="threePt" dir="t">' +
        '<a:rot lat="0" lon="0" rev="2700000"/></a:lightRig>',
    )
  })
})

describe('3-D in a header and a footer', () => {
  /** a bevelled, turned text box as Word writes one in a header */
  const shape3d =
    '<w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" ' +
    'relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
    '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
    '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
    `<wp:extent cx="${100 * EMU}" cy="${40 * EMU}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>` +
    '<wp:docPr id="3" name="Text Box 3"/><wp:cNvGraphicFramePr/>' +
    '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr>' +
    `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${100 * EMU}" cy="${40 * EMU}"/></a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill>' +
    '<a:scene3d><a:camera prst="isometricLeftDown"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>' +
    '<a:sp3d extrusionH="63500"><a:bevelT/></a:sp3d></wps:spPr>' +
    '<wps:txbx><w:txbxContent><w:p><w:r><w:t>Logo</w:t></w:r></w:p></w:txbxContent></wps:txbx>' +
    '<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>'
  const picture = pictureDrawing(BEVEL_PERSPECTIVE)
  const header =
    `<w:p><w:r>${shape3d}</w:r></w:p>` +
    `<w:p><w:r>${picture.replace('r:embed="rId10"', 'r:embed="rIdImg"')}</w:r></w:p>` +
    // a picture sharing its line with text is laid out as a run of that line
    '<w:p><w:r><w:t xml:space="preserve">Logo </w:t></w:r>' +
    `<w:r>${picture.replace('r:embed="rId10"', 'r:embed="rIdImg"').replace(/ id="1"/g, ' id="5"')}</w:r></w:p>` +
    '<w:p><w:r><w:t>Revista</w:t></w:r></w:p>'
  const rels =
    '<Relationship Id="rIdImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>'

  it('keeps the 3-D markup of its shapes and pictures through a text edit', async () => {
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml: '<w:p><w:r><w:t>Body</w:t></w:r></w:p>',
        withImage: true,
        headerXml: header,
        headerRelsXml: rels,
        footerXml: header,
        footerRelsXml: rels,
      }),
    )
    // the strip draws its pictures in 3-D: their scene is read
    expect(parsed.headerImages?.find((im) => im.scene3d)?.scene3d?.cameraPreset).toBe(
      'perspectiveLeft',
    )
    // and so does the run that holds an inline one, which the strip draws in its line
    const run3d = parsed.headerParas!.flatMap((p) => p.runs).find((r) => r.image?.scene3d)
    expect(run3d?.image?.scene3d?.cameraPreset).toBe('perspectiveLeft')
    const edit = (paras: NonNullable<typeof parsed.headerParas>) =>
      paras.map((p) =>
        p.runs.some((r) => r.text === 'Revista')
          ? { ...p, runs: p.runs.map((r) => ({ ...r, text: 'Journal' })) }
          : p,
      )
    const saved = await saveDocx(parsed, [{ kind: 'original', docxIndex: 0 }], {
      header: { text: 'Journal', paras: edit(parsed.headerParas!) },
      footer: { text: 'Journal', paras: edit(parsed.footerParas!) },
    })
    const zip = await JSZip.loadAsync(saved)
    for (const part of ['word/header1.xml', 'word/footer1.xml']) {
      const xml = await zip.file(part)!.async('string')
      expect(xml).toContain('Journal')
      expect(xml).not.toContain('Revista')
      expect(xml).toContain(
        '<a:scene3d><a:camera prst="isometricLeftDown"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>' +
          '<a:sp3d extrusionH="63500"><a:bevelT/></a:sp3d></wps:spPr>',
      )
      expect(xml).toContain(BEVEL_PERSPECTIVE + '</pic:spPr>')
    }
  })
})

describe('a picture drawn as a box of its paragraph', () => {
  /** an anchored drawing, its graphic data given */
  const anchored = (id: number, uri: string, inner: string) =>
    '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" ' +
    'relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
    '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
    '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
    `<wp:extent cx="${100 * EMU}" cy="${50 * EMU}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>` +
    `<wp:docPr id="${id}" name="Drawing ${id}"/><wp:cNvGraphicFramePr/>` +
    `<a:graphic><a:graphicData uri="${uri}">${inner}</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`
  const textBox =
    '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr>' +
    `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${100 * EMU}" cy="${50 * EMU}"/></a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>' +
    '<wps:txbx><w:txbxContent><w:p><w:r><w:t>Card</w:t></w:r></w:p></w:txbxContent></wps:txbx>' +
    '<wps:bodyPr/></wps:wsp>'
  const pic = (spPrExtra: string) =>
    '<pic:pic><pic:nvPicPr><pic:cNvPr id="8" name="photo.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
    '<pic:blipFill><a:blip r:embed="rId10"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${100 * EMU}" cy="${50 * EMU}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${spPrExtra}</pic:spPr></pic:pic>`
  const body = (spPrExtra: string) =>
    '<w:p>' +
    anchored(7, 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape', textBox) +
    anchored(8, 'http://schemas.openxmlformats.org/drawingml/2006/picture', pic(spPrExtra)) +
    '</w:p>'

  it('reads, saves and removes its 3-D on its own pic:spPr', async () => {
    const parsed = await parseDocx(
      await buildDocx({ bodyXml: body(BEVEL_PERSPECTIVE), withImage: true }),
    )
    const box = parsed.blocks[0].textboxes?.find((b) => b.picture)
    expect(box?.scene3d?.cameraPreset).toBe('perspectiveLeft')
    const index = parsed.blocks[0].textboxes!.indexOf(box!)
    const styles = (patch: Parameters<typeof patchPicture3d>[1]) =>
      parsed.blocks[0].textboxes!.map((b, i) =>
        i === index ? { shape3d: patch, drawingIndex: b.drawingIndex } : null,
      )
    const xml = body(BEVEL_PERSPECTIVE)
    const turned = patchShapeStyles(xml, styles({ camera: { prst: 'isometricLeftDown' } }))
    expect(turned).toContain('<a:camera prst="isometricLeftDown"/>')
    // the text box beside it keeps its markup
    expect(turned).toContain(textBox)
    const flat = patchShapeStyles(xml, styles(shape3dPatchOf(box!.scene3d, undefined)))
    expect(flat).not.toMatch(/<a:(?:scene3d|sp3d)\b/)
    // the line stays: only the 3-D goes
    expect(flat).toContain(
      pic('<a:ln w="12700"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln>'),
    )
    expect(box?.no3d).toBeUndefined()
  })

  it('marks the box a group of pictures is drawn as, which has no one pic:spPr to write into', async () => {
    const group =
      '<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/>' +
      `<a:ext cx="${100 * EMU}" cy="${50 * EMU}"/><a:chOff x="0" y="0"/><a:chExt cx="${100 * EMU}" cy="${50 * EMU}"/>` +
      `</a:xfrm></wpg:grpSpPr>${pic('')}${pic('').replace(/ id="8"/, ' id="9"')}</wpg:wgp>`
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml:
          '<w:p>' +
          anchored(
            7,
            'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
            textBox,
          ) +
          anchored(8, 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup', group) +
          '</w:p>',
        withImage: true,
      }),
    )
    const whole = parsed.blocks[0].textboxes?.find((b) => b.picture && !b.grouped)
    expect(whole?.drawingIndex).toBe(1)
    expect(whole?.no3d).toBe(true)
  })
})
