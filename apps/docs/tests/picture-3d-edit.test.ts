// @vitest-environment jsdom
/**
 * Format Picture > 3-D on a Word picture, editor side: a picture alone in its
 * paragraph and one in a line of text are drawn in 3-D, take the 'shape-3d'
 * command (ribbon galleries, 3-D Options) and setShape3d (agent, MCP), and the
 * save writes what changed into the picture's own pic:spPr.
 */
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { renderToStaticMarkup } from 'react-dom/server'
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import {
  parseDocx,
  saveDocx,
  type HfImage,
  type TextboxDisplay,
  type TextboxScene3D,
} from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { executeOps } from '../src/renderer/ai/ops'
import { shape3dEditFromDialog, draftOf } from '../src/renderer/components/Shape3dDialog'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { picture3dStyle } from '../src/renderer/editor/shape-3d'
import { declsToStyle } from '../src/renderer/editor/run-typography'
import { boxWith3d, selectedShape3d } from '../src/renderer/editor/shape-3d-edit'
import { selectBoxAt } from '../src/renderer/editor/selected-box'
import { HeaderFooterArea, HfContent } from '../src/renderer/components/HeaderFooterArea'
import { makeGapHfEl, type HfStripGeom } from '../src/renderer/editor/hf-dom'
import { bevelPick, rotationPick } from '../src/renderer/editor/shape-3d-presets'
import { commandRunner } from './helpers/ribbon-props'

const EMU = 9525

const pictureDrawing = (spPrExtra: string) =>
  '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
  `<wp:extent cx="${200 * EMU}" cy="${100 * EMU}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>` +
  '<wp:docPr id="1" name="Picture 1"/><wp:cNvGraphicFramePr/>' +
  '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
  '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:nvPicPr><pic:cNvPr id="1" name="photo.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
  '<pic:blipFill><a:blip r:embed="rId10"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${200 * EMU}" cy="${100 * EMU}"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${spPrExtra}</pic:spPr>` +
  '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>'

/**
 * The style the node's spec gives its img: read from the spec, not the DOM,
 * because jsdom's CSS parser drops a style attribute it cannot read whole
 * (border-image, matrix3d), where a browser keeps every declaration it knows.
 */
function imgStyleOf(editor: Editor, pos: number): string {
  const node = editor.state.doc.nodeAt(pos)!
  const spec = node.type.spec.toDOM!(node) as unknown
  const find = (s: unknown): string | null => {
    if (!Array.isArray(s)) return null
    const [tag, attrs, ...kids] = s as [string, Record<string, string> | unknown, ...unknown[]]
    const own = attrs && typeof attrs === 'object' && !Array.isArray(attrs) ? attrs : null
    if (tag === 'img') return (own as Record<string, string> | null)?.style ?? ''
    for (const kid of own ? kids : [attrs, ...kids]) {
      const hit = find(kid)
      if (hit !== null) return hit
    }
    return null
  }
  return find(spec) ?? ''
}

const LINE = '<a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>'
/** a Word "Perspective Left" with a 4.5 pt bevel and 6 pt of depth */
const PERSPECTIVE =
  '<a:scene3d><a:camera prst="perspectiveLeft"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>' +
  '<a:sp3d extrusionH="76200" prstMaterial="plastic"><a:bevelT w="57150" h="57150"/></a:sp3d>'

async function open(bodyXml: string) {
  const parsed = await parseDocx(await buildDocx({ bodyXml, withImage: true }))
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  const find = (name: string): { pos: number; block: number } => {
    let found = { pos: -1, block: -1 }
    let block = -1
    editor.state.doc.forEach((node, at) => {
      block++
      if (found.pos >= 0) return
      if (name === 'docProtected' && node.type.name === name && node.attrs.blockType === 'image')
        found = { pos: at, block }
      node.descendants((child, offset) => {
        if (found.pos < 0 && child.type.name === name) found = { pos: at + 1 + offset, block }
        return found.pos < 0
      })
    })
    return found
  }
  const select = (pos: number) =>
    editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos)))
  const attr = (pos: number, key: string) =>
    (editor.state.doc.nodeAt(pos)!.attrs[key] as TextboxScene3D | null) ?? undefined
  const save = async () => {
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const saved = await saveDocx(parsed, plan.saveBlocks)
    const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string')
    return { xml, again: await parseDocx(saved) }
  }
  return { editor, find, select, attr, save }
}

describe('a picture alone in its paragraph', () => {
  const body = `<w:p><w:r>${pictureDrawing(LINE + PERSPECTIVE)}</w:r></w:p>`

  it('turns with the 3-D Rotation gallery and saves only the camera', async () => {
    const doc = await open(body)
    const { pos } = doc.find('docProtected')
    doc.select(pos)
    expect(selectedShape3d(doc.editor)).toMatchObject({
      picture: true,
      scene3d: { cameraPreset: 'perspectiveLeft', extrusionEmu: 76200 },
    })
    commandRunner(doc.editor)('shape-3d', JSON.stringify(rotationPick('isometricLeftDown')))
    expect(doc.attr(pos, 'imageScene3d')?.cameraPreset).toBe('isometricLeftDown')
    const { xml, again } = await doc.save()
    expect(xml).toContain(
      LINE +
        '<a:scene3d><a:camera prst="isometricLeftDown"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>' +
        // the depth, material and bevel keep their bytes
        '<a:sp3d extrusionH="76200" prstMaterial="plastic"><a:bevelT w="57150" h="57150"/></a:sp3d></pic:spPr>',
    )
    const block = again.blocks.find((b) => b.type === 'image')
    expect(block?.imageScene3d).toEqual(doc.attr(pos, 'imageScene3d'))
    doc.editor.destroy()
  })

  it('saves an untouched picture as it was', async () => {
    const doc = await open(body)
    const { xml } = await doc.save()
    expect(xml).toContain(LINE + PERSPECTIVE + '</pic:spPr>')
    doc.editor.destroy()
  })

  it('sets the distance from ground in the 3-D Options dialog', async () => {
    const doc = await open(body)
    const { pos } = doc.find('docProtected')
    doc.select(pos)
    const was = doc.attr(pos, 'imageScene3d')
    const edit = shape3dEditFromDialog(was, { ...draftOf(was), zEmu: 38100 })
    expect(edit).toEqual({ patch: { z: 38100 } })
    commandRunner(doc.editor)('shape-3d', JSON.stringify(edit.patch))
    const { xml } = await doc.save()
    expect(xml).toContain('<a:sp3d z="38100" extrusionH="76200" prstMaterial="plastic">')
    doc.editor.destroy()
  })

  it('is drawn on its face, under its bevel and line, beside its walls', async () => {
    const doc = await open(body)
    const { pos } = doc.find('docProtected')
    const style = imgStyleOf(doc.editor, pos)
    // the picture is the background, the faces its border image, the front's map its transform
    expect(style).toMatch(/background:url\("data:image\/png;base64,[^"]+"\) 0 0 \/ 100% 100%/)
    expect(style).toContain('padding:50px 100px')
    expect(style).toContain('border-image-source:url("data:image/svg+xml,')
    expect(style).toMatch(/transform:translate\(-100px,-50px\) matrix3d\(/)
    // the line is among the faces, not a CSS border
    expect(style).not.toMatch(/border:[\d.]+px solid/)
    const svg = decodeURIComponent(/svg\+xml,([^"]+)"/.exec(style)![1]!)
    expect(svg).toContain('stroke="#000000"')
    // the walls are cut away where the picture is
    expect(svg).toContain('<clipPath id="b">')
    doc.editor.destroy()
  })
})

describe('a picture in a line of text', () => {
  const body =
    '<w:p><w:r><w:t xml:space="preserve">Before </w:t></w:r>' +
    `<w:r>${pictureDrawing('')}</w:r><w:r><w:t xml:space="preserve"> after</w:t></w:r></w:p>`

  it('takes a bevel and a distance from ground and saves them in its drawing', async () => {
    const doc = await open(body)
    const { pos } = doc.find('docInlineImage')
    expect(pos).toBeGreaterThan(0)
    doc.select(pos)
    expect(selectedShape3d(doc.editor)).toEqual({ scene3d: undefined, picture: true })
    commandRunner(doc.editor)('shape-3d', JSON.stringify({ ...bevelPick('angle'), z: 25400 }))
    expect(doc.attr(pos, 'scene3d')).toEqual({
      cameraPreset: 'orthographicFront',
      lightRig: 'threePt',
      lightDir: 't',
      bevelTop: { wEmu: 76200, hEmu: 76200, preset: 'angle' },
      zEmu: 25400,
    })
    const { xml, again } = await doc.save()
    expect(xml).toContain(
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
        '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>' +
        '<a:sp3d z="25400"><a:bevelT prst="angle"/></a:sp3d></pic:spPr>',
    )
    const run = again.blocks.flatMap((b) => b.runs ?? []).find((r) => r.image)
    expect(run?.image?.scene3d).toEqual(doc.attr(pos, 'scene3d'))
    doc.editor.destroy()
  })

  it('keeps its crop once it is drawn in 3-D', async () => {
    const cropped = body.replace(
      '<a:blip r:embed="rId10"/>',
      '<a:blip r:embed="rId10"/><a:srcRect l="25000" r="25000" b="50000"/>',
    )
    const doc = await open(cropped)
    const { pos } = doc.find('docInlineImage')
    // flat, the img's own view box crops it
    expect(imgStyleOf(doc.editor, pos)).toContain('object-view-box:inset(0% 25% 50% 25%)')
    doc.select(pos)
    commandRunner(doc.editor)('shape-3d', JSON.stringify(bevelPick('circle')))
    // in 3-D the picture is the background of its emptied box: the window is stretched over it
    const style = imgStyleOf(doc.editor, pos)
    expect(style).not.toContain('object-view-box')
    expect(style).toMatch(/background:url\("[^"]+"\) -100px 0px \/ 400px 200px no-repeat/)
    doc.editor.destroy()
  })

  it('draws its bevel bands over it', async () => {
    const doc = await open(body)
    const { pos } = doc.find('docInlineImage')
    doc.select(pos)
    commandRunner(doc.editor)('shape-3d', JSON.stringify(bevelPick('circle')))
    const style = imgStyleOf(doc.editor, pos)
    expect(style).toContain('border-image-source:url("data:image/svg+xml,')
    expect(style).toContain('padding:50px 100px')
    doc.editor.destroy()
  })
})

describe('a picture drawn as a box of its paragraph', () => {
  /** a text box and a picture anchored in one paragraph: the picture becomes a box beside it */
  const anchored = (id: number, uri: string, inner: string) =>
    '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" ' +
    'relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
    '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
    '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
    `<wp:extent cx="${200 * EMU}" cy="${100 * EMU}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>` +
    `<wp:docPr id="${id}" name="Drawing ${id}"/><wp:cNvGraphicFramePr/>` +
    `<a:graphic><a:graphicData uri="${uri}">${inner}</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`
  const body =
    '<w:p>' +
    anchored(
      7,
      'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
      '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr>' +
        `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${200 * EMU}" cy="${100 * EMU}"/></a:xfrm>` +
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>' +
        '<wps:txbx><w:txbxContent><w:p><w:r><w:t>Card</w:t></w:r></w:p></w:txbxContent></wps:txbx>' +
        '<wps:bodyPr/></wps:wsp>',
    ) +
    pictureDrawing('')
      .replace('<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">', '')
      .replace(/<\/wp:inline><\/w:drawing>$/, '')
      .replace(/^[\s\S]*?(<a:graphic )/, '$1')
      .replace(
        /^<a:graphic [^>]*><a:graphicData [^>]*>([\s\S]*)<\/a:graphicData><\/a:graphic>$/,
        (_m, inner: string) =>
          anchored(8, 'http://schemas.openxmlformats.org/drawingml/2006/picture', inner),
      ) +
    '</w:p><w:p><w:r><w:t>Text</w:t></w:r></w:p>'

  it('takes the galleries, as Format Picture, and saves into its own pic:spPr', async () => {
    const doc = await open(body)
    let pos = -1
    doc.editor.state.doc.forEach((node, at) => {
      if (pos < 0 && node.type.name === 'docProtected' && node.attrs.textboxes) pos = at
    })
    const boxes = doc.editor.state.doc.nodeAt(pos)!.attrs.textboxes as TextboxDisplay[]
    const index = boxes.findIndex((b) => b.picture)
    expect(index).toBeGreaterThanOrEqual(0)
    doc.editor.view.dispatch(selectBoxAt(doc.editor.state.tr, pos, index))
    expect(selectedShape3d(doc.editor)).toEqual({ scene3d: undefined, picture: true })
    commandRunner(doc.editor)('shape-3d', JSON.stringify(rotationPick('isometricLeftDown')))
    const { xml, again } = await doc.save()
    expect(xml).toContain(
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
        '<a:scene3d><a:camera prst="isometricLeftDown"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>' +
        '</pic:spPr>',
    )
    const box = again.blocks.flatMap((b) => b.textboxes ?? []).find((b) => b.picture)
    expect(box?.scene3d?.cameraPreset).toBe('isometricLeftDown')
    // it has no text to keep flat, and its file could not say so
    expect(boxWith3d(box!, { patch: {}, flatText: true }).scene3d?.flatText).toBeUndefined()
    doc.editor.destroy()
  })
})

describe('a picture whose file has no place for 3-D', () => {
  const vml =
    '<w:pict><v:shape id="p1" style="width:100pt;height:50pt" type="#_x0000_t75">' +
    '<v:imagedata r:id="rId10" o:title=""/></v:shape></w:pict>'
  const pic = (id: number, x: number) =>
    `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="p${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    '<pic:blipFill><a:blip r:embed="rId10"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
    `<pic:spPr><a:xfrm><a:off x="${x * EMU}" y="0"/><a:ext cx="${100 * EMU}" cy="${50 * EMU}"/></a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>'
  /** two pictures grouped, anchored to the paragraph */
  const group =
    '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" ' +
    'relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
    '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
    '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
    `<wp:extent cx="${220 * EMU}" cy="${50 * EMU}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>` +
    '<wp:docPr id="4" name="Group 4"/><wp:cNvGraphicFramePr/>' +
    '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">' +
    '<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/>' +
    `<a:ext cx="${220 * EMU}" cy="${50 * EMU}"/><a:chOff x="0" y="0"/><a:chExt cx="${220 * EMU}" cy="${50 * EMU}"/>` +
    `</a:xfrm></wpg:grpSpPr>${pic(5, 0)}${pic(6, 120)}</wpg:wgp>` +
    '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>'

  // Word offers no 3-D for them either: an edit would be drawn, then lost on save
  it.each([
    ['a legacy VML picture alone in its paragraph', `<w:p><w:r>${vml}</w:r></w:p>`, 'docProtected'],
    [
      'a legacy VML picture in a line of text',
      `<w:p><w:r><w:t xml:space="preserve">Before </w:t></w:r><w:r>${vml}</w:r></w:p>`,
      'docInlineImage',
    ],
    ['a group of pictures alone in its paragraph', `<w:p>${group}</w:p>`, 'docProtected'],
  ])('offers none for %s', async (_name, body, kind) => {
    const doc = await open(body)
    const { pos, block } = doc.find(kind)
    expect(pos).toBeGreaterThanOrEqual(0)
    doc.select(pos)
    expect(selectedShape3d(doc.editor)).toBeNull()
    const outcome = executeOps(doc.editor, [
      { op: 'setShape3d', target: { blockIndexes: [block] }, bevel: 'circle' },
    ])
    expect(outcome.ok).toBe(false)
    expect(outcome.error).toMatch(/legacy VML pictures, groups and their members do not/)
    doc.editor.destroy()
  })

  it('offers none for the box a group of pictures is drawn as beside a text box', async () => {
    const card =
      '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" ' +
      'relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
      '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
      '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
      `<wp:extent cx="${100 * EMU}" cy="${50 * EMU}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>` +
      '<wp:docPr id="7" name="Text Box 7"/><wp:cNvGraphicFramePr/>' +
      '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr>' +
      `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${100 * EMU}" cy="${50 * EMU}"/></a:xfrm>` +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>' +
      '<wps:txbx><w:txbxContent><w:p><w:r><w:t>Card</w:t></w:r></w:p></w:txbxContent></wps:txbx>' +
      '<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>'
    const doc = await open(`<w:p>${card}${group}</w:p><w:p><w:r><w:t>Text</w:t></w:r></w:p>`)
    let pos = -1
    doc.editor.state.doc.forEach((node, at) => {
      if (pos < 0 && node.type.name === 'docProtected' && node.attrs.textboxes) pos = at
    })
    const boxes = doc.editor.state.doc.nodeAt(pos)!.attrs.textboxes as TextboxDisplay[]
    const whole = boxes.findIndex((b) => b.picture && !b.grouped)
    expect(whole).toBeGreaterThanOrEqual(0)
    doc.editor.view.dispatch(selectBoxAt(doc.editor.state.tr, pos, whole))
    expect(selectedShape3d(doc.editor)).toBeNull()
    doc.editor.destroy()
  })
})

describe('setShape3d on pictures', () => {
  it('puts 3-D on the image block a target names, with its distance from ground', async () => {
    const doc = await open(`<w:p><w:r>${pictureDrawing('')}</w:r></w:p>`)
    const { pos, block } = doc.find('docProtected')
    const outcome = executeOps(doc.editor, [
      {
        op: 'setShape3d',
        target: { blockIndexes: [block] },
        rotation: 'perspectiveRight',
        bevel: 'circle',
        distance: 3,
      },
    ])
    expect(outcome.ok).toBe(true)
    expect(doc.attr(pos, 'imageScene3d')).toMatchObject({
      cameraPreset: 'perspectiveRight',
      bevelTop: { wEmu: 76200, hEmu: 76200, preset: 'circle' },
      zEmu: 38100,
    })
    const { again } = await doc.save()
    const saved = again.blocks.find((b) => b.type === 'image')?.imageScene3d
    expect(saved).toEqual(doc.attr(pos, 'imageScene3d'))
    // reset takes every part off, the distance from ground among them
    const reset = executeOps(doc.editor, [
      { op: 'setShape3d', target: { blockIndexes: [block] }, reset: true },
    ])
    expect(reset.ok).toBe(true)
    expect(reset.results[0]?.changed).toBe(1)
    expect(doc.attr(pos, 'imageScene3d')).toBeUndefined()
    doc.editor.destroy()
  })

  it('reaches the pictures in a paragraph’s lines, and refuses a distance past Word’s', async () => {
    const doc = await open(`<w:p><w:r><w:t>Logo </w:t></w:r><w:r>${pictureDrawing('')}</w:r></w:p>`)
    const { pos, block } = doc.find('docInlineImage')
    let outcome = executeOps(doc.editor, [
      { op: 'setShape3d', target: { blockIndexes: [block] }, distance: 2000 },
    ])
    expect(outcome.ok).toBe(false)
    expect(outcome.error).toMatch(/distance must be -1584 to 1584 points/)
    outcome = executeOps(doc.editor, [
      { op: 'setShape3d', target: { blockIndexes: [block] }, depth: 10 },
    ])
    expect(outcome.ok).toBe(true)
    expect(doc.attr(pos, 'scene3d')?.extrusionEmu).toBe(127000)
    doc.editor.destroy()
  })
})

describe('the picture renderer', () => {
  const src = 'data:image/png;base64,AAAA'

  it('leaves a flat picture to its own rendering', () => {
    expect(picture3dStyle({ src, widthPx: 200, heightPx: 100, scene3d: undefined })).toBeNull()
  })

  it('turns a picture whose camera only revolves it', () => {
    const style = picture3dStyle({
      src,
      widthPx: 200,
      heightPx: 100,
      rotDeg: 10,
      scene3d: { cameraPreset: 'orthographicFront', cameraRot: { lat: 0, lon: 0, rev: 1200000 } },
    })
    // Word adds the camera's in-plane turn (20°, the other way) to the picture's own
    expect(style).toEqual({ transform: ['rotate(-10deg)'], decls: [], faces: '' })
  })

  it('stretches the crop window over the box, and draws nothing of a picture cropped away', () => {
    const scene3d: TextboxScene3D = {
      cameraPreset: 'orthographicFront',
      bevelTop: { wEmu: 76200, hEmu: 76200, preset: 'circle' },
    }
    const at = (crop: { l: number; t: number; r: number; b: number }) =>
      picture3dStyle({ src, widthPx: 200, heightPx: 100, scene3d, crop })!.decls.find((d) =>
        d.startsWith('background:'),
      )
    expect(at({ l: 0.25, t: 0, r: 0.25, b: 0.5 })).toMatch(
      /\) -100px 0px \/ 400px 200px no-repeat$/,
    )
    // a negative side leaves that share of the box empty
    expect(at({ l: -0.5, t: 0, r: 0.5, b: 0 })).toMatch(/\) 100px 0px \/ 200px 100px no-repeat$/)
    expect(at({ l: 0.6, t: 0, r: 0.4, b: 0 })).toBe('background:none')
  })

  it('gives one declaration per entry, so a React style takes them', () => {
    const style = picture3dStyle({
      src,
      widthPx: 200,
      heightPx: 100,
      scene3d: { cameraPreset: 'isometricLeftDown', extrusionEmu: 76200 },
    })!
    const props = declsToStyle(style.decls)
    expect(props.borderImageSource).toMatch(/^url\("data:image\/svg\+xml,/)
    expect(props.borderImageOutset).toMatch(/^[\d.]+px [\d.]+px [\d.]+px [\d.]+px$/)
    expect(props.padding).toBe('50px 100px')
    expect(style.decls.join(';')).toContain(style.faces)
  })

  it('folds a mirrored picture into the front’s map', () => {
    const scene3d: TextboxScene3D = {
      cameraPreset: 'orthographicFront',
      lightRig: 'threePt',
      lightDir: 't',
      bevelTop: { wEmu: 76200, hEmu: 76200, preset: 'circle' },
    }
    const style = picture3dStyle({ src, widthPx: 200, heightPx: 100, flipH: true, scene3d })!
    expect(style.transform).toEqual([
      'translate(-100px,-50px) matrix(-1,0,0,1,200,0) translate(100px,50px)',
    ])
    expect(style.decls.join(';')).not.toContain('scaleX')
  })
})

describe('a picture in a header or footer line', () => {
  const src = 'data:image/png;base64,AAAA'
  const scene3d: TextboxScene3D = {
    cameraPreset: 'orthographicFront',
    bevelTop: { wEmu: 88900, hEmu: 88900, preset: 'softRound' },
  }
  const image = { dataUrl: src, xml: '<w:drawing/>', widthPx: 80, heightPx: 40, scene3d }
  const geom: HfStripGeom = {
    pageW: 816,
    pageH: 1056,
    marginLeft: 96,
    marginRight: 96,
    marginTop: 96,
    marginBottom: 96,
    headerStripTop: 48,
    footerDist: 48,
  }

  it('is drawn in 3-D in the strip, as in the body', () => {
    const html = renderToStaticMarkup(
      createElement(HfContent, {
        kind: 'header',
        paras: [{ runs: [{ text: 'Header: ' }, { text: '', image }] }],
        display: (t: string) => t,
        boxGeom: geom,
      }),
    )
    const img = /<img class="page-hf-run-img"[^>]*>/.exec(html)?.[0] ?? ''
    expect(img).toContain('border-image-source:url(&quot;data:image/svg+xml,')
    expect(img).toContain('padding:20px 40px')
    expect(img).toContain('box-sizing:border-box')
  })

  it('is drawn in 3-D alone on its line and anchored to a paragraph, the anchor turning it first', () => {
    // the strip reads live stores (no server snapshot): rendered in the page as the app does
    const host = document.createElement('div')
    const root = createRoot(host)
    act(() =>
      root.render(
        createElement(HeaderFooterArea, {
          kind: 'header',
          value: { text: '', paras: [] },
          images: [{ dataUrl: src, widthPx: 80, heightPx: 40, scene3d }],
          onCommit: () => {},
        }),
      ),
    )
    // jsdom's CSS parser drops border-image (see imgStyleOf): what is left pins the 3-D box
    const lone = host.querySelector<HTMLImageElement>('.page-hf-images img')!
    expect(lone.style.padding).toBe('20px 40px')
    expect(lone.style.boxSizing).toBe('border-box')
    expect(lone.style.backgroundImage).toContain(src)
    act(() => root.unmount())
    const anchored: HfImage = {
      dataUrl: src,
      widthPx: 80,
      heightPx: 40,
      scene3d: { ...scene3d, cameraPreset: 'isometricLeftDown', extrusionEmu: 76200 },
      floating: true,
      anchorPara: 0,
      posVRel: 'paragraph',
      posYPx: 4,
      posXPx: 10,
    }
    const html = renderToStaticMarkup(
      createElement(HfContent, {
        kind: 'header',
        paras: [{ runs: [{ text: 'Header' }] }],
        images: [anchored],
        display: (t: string) => t,
        boxGeom: geom,
      }),
    )
    const img = /<img[^>]*border-image-source[^>]*>/.exec(html)?.[0] ?? ''
    expect(img).toContain('padding:20px 40px')
    // the isometric camera's map comes after whatever places the picture
    expect(img).toMatch(/transform:[^;"]*matrix\(/)
  })

  it('is drawn in 3-D by the strip painted outside React too', () => {
    const host = makeGapHfEl({
      kind: 'header',
      value: { text: 'Header: ', paras: [{ runs: [{ text: 'Header: ' }, { text: '', image }] }] },
      pageNo: 1,
      pageTotal: 1,
      geom,
    })
    const img = host.querySelector('img')!
    expect(img.dataset.picture3d).toBe('1')
    expect(img.getAttribute('style')).toContain('padding:20px 40px')
  })
})
