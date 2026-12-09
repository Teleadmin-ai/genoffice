// @vitest-environment jsdom
/**
 * Format Shape > 3-D on a Word shape, editor side: the ribbon's Bevel and 3-D
 * Rotation galleries and the 3-D Options dialog run the 'shape-3d' command,
 * the agent (built-in or MCP, through apply_ops) runs setShape3d, and the save
 * writes what changed into the shape's wps:spPr. On screen the text and a
 * picture fill lie on the tilted face.
 */
import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { renderToStaticMarkup } from 'react-dom/server'
import JSZip from 'jszip'
import { Editor } from '@tiptap/core'
import { parseDocx, saveDocx, type TextboxDisplay } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { executeOps } from '../src/renderer/ai/ops'
import { shape3dOpEdit } from '../src/renderer/ai/shape-3d-ops'
import {
  Shape3dDialog,
  draftOf,
  sceneOfDraft,
  shape3dEditFromDialog,
} from '../src/renderer/components/Shape3dDialog'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { textboxBoxStyle } from '../src/renderer/editor/protected-render'
import { selectBoxAt } from '../src/renderer/editor/selected-box'
import { shape3dRender } from '../src/renderer/editor/shape-3d'
import {
  selectedShape3d,
  shape3dEditOf,
  type Shape3dEdit,
} from '../src/renderer/editor/shape-3d-edit'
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
    // names outside the schema's lists, which Word would refuse the file for
    expect(shape3dEditOf('{"camera":{"prst":"perspectiveSideways"}}')).toBeNull()
    expect(shape3dEditOf('{"bevel":{"prst":"roundish"}}')).toBeNull()
    expect(shape3dEditOf('{"material":"chrome"}')).toBeNull()
    expect(shape3dEditOf('{"lightRig":{"rig":"neon"}}')).toBeNull()
    expect(shape3dEditOf('{"lightRig":{"rig":"threePt","dir":"up"}}')).toBeNull()
    // a field of view stops at 180 degrees, and is never turned around to fit
    expect(shape3dEditOf('{"camera":{"prst":"perspectiveLeft","fov":12000000}}')).toBeNull()
    expect(shape3dEditOf('{"camera":{"prst":"perspectiveLeft","fov":-600000}}')).toBeNull()
    // the legacy names the lists leave out are the file's own, and stay writable
    expect(
      shape3dEditOf(
        '{"material":"legacyMetal","lightRig":{"rig":"legacyHarsh3","dir":"br"},"camera":{"prst":"legacyObliqueTop","fov":10800000}}',
      ),
    ).toEqual({
      patch: {
        material: 'legacyMetal',
        lightRig: { rig: 'legacyHarsh3', dir: 'br' },
        camera: { prst: 'legacyObliqueTop', fov: 10800000 },
      },
    })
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

  it('offers no 3-D for a member of a group, which the save could not find on its own', async () => {
    const member = (id: number, x: number) =>
      `<wps:wsp><wps:cNvPr id="${id}" name="Shape ${id}"/><wps:cNvSpPr/><wps:spPr>` +
      `<a:xfrm><a:off x="${x * EMU}" y="0"/><a:ext cx="${100 * EMU}" cy="${50 * EMU}"/></a:xfrm>` +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></wps:spPr>' +
      `<wps:txbx><w:txbxContent><w:p><w:r><w:t>Member ${id}</w:t></w:r></w:p></w:txbxContent></wps:txbx>` +
      '<wps:bodyPr/></wps:wsp>'
    const group =
      '<w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" ' +
      'relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
      '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
      '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
      `<wp:extent cx="${220 * EMU}" cy="${50 * EMU}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>` +
      '<wp:docPr id="1" name="Group 1"/><wp:cNvGraphicFramePr/>' +
      '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">' +
      '<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/>' +
      `<a:ext cx="${220 * EMU}" cy="${50 * EMU}"/><a:chOff x="0" y="0"/><a:chExt cx="${220 * EMU}" cy="${50 * EMU}"/>` +
      `</a:xfrm></wpg:grpSpPr>${member(2, 0)}${member(3, 120)}</wpg:wgp></a:graphicData></a:graphic></wp:anchor></w:drawing>`
    const parsed = await parseDocx(await buildDocx({ bodyXml: body(group) }))
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    let pos = -1
    let blockIndex = -1
    let i = 0
    editor.state.doc.forEach((node, at) => {
      if (pos < 0 && node.type.name === 'docProtected' && node.attrs.textboxes) {
        pos = at
        blockIndex = i
      }
      i++
    })
    const boxes = editor.state.doc.nodeAt(pos)!.attrs.textboxes as TextboxDisplay[]
    expect(boxes.map((b) => b.grouped)).toEqual([true, true])
    editor.view.dispatch(selectBoxAt(editor.state.tr, pos, 1))
    expect(selectedShape3d(editor)).toBeNull()
    const outcome = executeOps(editor, [
      { op: 'setShape3d', target: { blockIndexes: [blockIndex] }, bevel: 'angle' },
    ])
    expect(outcome.ok).toBe(false)
    expect(outcome.error).toMatch(
      /takes 3-D \(lines, read-only drawings, legacy VML pictures, groups and their members do not\)/,
    )
    editor.destroy()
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

  it('shows the field of view a perspective preset draws with when the file gives none', () => {
    const fovBox = (cameraPreset: string, cameraFov?: number) => {
      const html = renderToStaticMarkup(
        createElement(Shape3dDialog, {
          current: { cameraPreset, ...(cameraFov ? { cameraFov } : {}) },
          title: '3-D',
          onApply: () => {},
          onClose: () => {},
        }),
      )
      return /<input[^>]*name="fov"[^>]*>/.exec(html)?.[0] ?? ''
    }
    expect(fovBox('perspectiveFront')).toContain('value="45"')
    // the heroic extremes are 80° cameras
    expect(fovBox('perspectiveHeroicExtremeLeftFacing')).toContain('value="80"')
    expect(fovBox('perspectiveHeroicExtremeLeftFacing', 30 * 60000)).toContain('value="30"')
    // a parallel camera has no Perspective box
    expect(fovBox('isometricLeftDown')).toBe('')
  })

  it('lays each section out as one grid of labels and boxes, Height under Width', () => {
    const host = document.createElement('div')
    host.innerHTML = renderToStaticMarkup(
      createElement(Shape3dDialog, {
        current: {
          cameraPreset: 'perspectiveLeft',
          bevelTop: { wEmu: 76200, hEmu: 76200, preset: 'circle' },
        },
        title: '3-D',
        onApply: () => {},
        onClose: () => {},
      }),
    )
    for (const section of host.querySelectorAll('fieldset')) {
      const grids = section.querySelectorAll('.shape-3d-grid')
      expect(grids.length).toBe(1)
      // every box is a cell of that grid (or of a field in it), so the columns line up
      for (const box of section.querySelectorAll('select, input:not([type="checkbox"])')) {
        const cell = box.parentElement!.classList.contains('size-scale-field')
          ? box.parentElement!
          : box
        expect(cell.parentElement).toBe(grids[0])
      }
    }
    const height = [...host.querySelectorAll('.shape-3d-under')].map((e) => e.textContent)
    expect(height).toHaveLength(2)
    // the stylesheet places those cells: four columns, Height under Width, each row's label first
    const css = readFileSync(
      join(dirname(fileURLToPath(import.meta.url)), '../src/renderer/styles.css'),
      'utf8',
    )
    const rule = (sel: string) => {
      const at = css.indexOf(`${sel} {`)
      expect(at).toBeGreaterThan(-1)
      return css.slice(at, css.indexOf('}', at))
    }
    expect(rule('.shape-3d-dialog .shape-3d-grid')).toMatch(
      /grid-template-columns:\s*minmax\([^)]*\) minmax\([^)]*\)\s*minmax\([^)]*\) minmax\([^)]*\);/,
    )
    expect(rule('.shape-3d-dialog .shape-3d-grid > .shape-3d-under')).toContain('grid-column: 3;')
    expect(rule('.shape-3d-dialog .shape-3d-grid > .shape-3d-row')).toContain('grid-column: 1;')
  })

  it('lets an angle box be cleared and typed into, a minus sign first', () => {
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
    const host = document.createElement('div')
    document.body.appendChild(host)
    const root = createRoot(host)
    let applied: Shape3dEdit | null = null
    act(() =>
      root.render(
        createElement(Shape3dDialog, {
          current: { cameraPreset: 'isometricLeftDown', lightRig: 'threePt', lightDir: 't' },
          title: '3-D',
          onApply: (edit: Shape3dEdit) => (applied = edit),
          onClose: () => {},
        }),
      ),
    )
    const setValue = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!
    const type = (box: HTMLInputElement, text: string) =>
      act(() => {
        setValue.call(box, text)
        box.dispatchEvent(new Event('input', { bubbles: true }))
      })
    const leave = (box: HTMLInputElement) =>
      act(() => box.dispatchEvent(new FocusEvent('focusout', { bubbles: true })))
    const box = host.querySelector<HTMLInputElement>('input[name="rotZ"]')!
    // what is typed stays in the box while it is incomplete
    type(box, '')
    expect(box.value).toBe('')
    type(box, '-')
    expect(box.value).toBe('-')
    type(box, '-30')
    expect(box.value).toBe('-30')
    // leaving the box shows the angle the file takes
    leave(box)
    expect(box.value).toBe('330')
    // a decimal comma reads as the decimal point
    const lat = host.querySelector<HTMLInputElement>('input[name="rotY"]')!
    type(lat, '35,5')
    leave(lat)
    expect(lat.value).toBe('35.5')
    act(() =>
      host
        .querySelector('form')!
        .dispatchEvent(new Event('submit', { bubbles: true, cancelable: true })),
    )
    expect(applied!.patch.camera).toEqual({
      prst: 'isometricLeftDown',
      rot: { lat: 2130000, lon: 2700000, rev: 19800000 },
    })
    act(() => root.unmount())
    host.remove()
    vi.unstubAllGlobals()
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

  it('sets the light angle about z and keeps the rig’s other angles', () => {
    const cur = {
      cameraPreset: 'orthographicFront',
      lightRig: 'threePt',
      lightDir: 't',
      lightRot: { lat: 600000, lon: 300000, rev: 1200000 },
      bevelTop: { wEmu: 76200, hEmu: 76200, preset: 'circle' },
    }
    // an angle of 0 takes only the turn about z off
    expect(shape3dOpEdit({ op: 'setShape3d', lightAngle: 0 }, cur).patch.lightRig).toEqual({
      rig: 'threePt',
      dir: 't',
      rot: { lat: 600000, lon: 300000, rev: 0 },
    })
    // another rig keeps the angles the shape has
    const tilted = { ...cur, lightRot: { lat: 600000, lon: 0, rev: 0 } }
    expect(shape3dOpEdit({ op: 'setShape3d', lighting: 'sunrise' }, tilted).patch.lightRig).toEqual(
      { rig: 'sunrise', dir: 't', rot: { lat: 600000, lon: 0, rev: 0 } },
    )
    // and a rig never turned is written without a:rot
    const plain = { ...cur, lightRot: undefined }
    expect(shape3dOpEdit({ op: 'setShape3d', lighting: 'soft' }, plain).patch.lightRig).toEqual({
      rig: 'soft',
      dir: 't',
    })
  })

  it('refuses unknown presets with the usage line, and applies nothing', async () => {
    const doc = await open()
    const outcome = executeOps(doc.editor, [
      { op: 'setShape3d', target: { blockIndexes: [doc.blockIndex] }, material: 'gold' },
    ])
    expect(outcome.ok).toBe(false)
    // Word's own list, as the signature names it: the legacy names are read and kept, not offered
    expect(outcome.error).toMatch(
      /material must be one of matte, warmMatte, plastic, metal, dkEdge, softEdge, flat, legacyWireframe, translucentPowder, clear, softmetal or null/,
    )
    expect(outcome.error).toMatch(/usage: \{ op: "setShape3d"/)
    expect(doc.box().scene3d).toBeUndefined()
    // a legacy name the file may hold is still taken
    const legacy = executeOps(doc.editor, [
      { op: 'setShape3d', target: { blockIndexes: [doc.blockIndex] }, material: 'legacyMetal' },
    ])
    expect(legacy.ok).toBe(true)
    expect(doc.box().scene3d?.material).toBe('legacyMetal')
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
    // a rectangle's outline clips nothing of the picture, but a clip would cut the walls off
    const rect = textboxBoxStyle({ ...picture, prst: 'rect' })
    expect(rect).toContain('border-image-source')
    expect(rect).not.toMatch(/(?:^|;)clip-path:/)
  })

  it('turns a mirrored picture box over through the face’s map, faces and all', () => {
    const picture: TextboxDisplay = {
      ...base,
      paras: [],
      fill: undefined,
      fillImageDataUrl: 'data:image/png;base64,AAAA',
      scene3d: iso,
    }
    const map = (css: string) =>
      /transform:[^;]*matrix(?:3d)?\(([^)]+)\)/.exec(css)![1]!.split(',').map(Number)
    const upright = textboxBoxStyle(picture)
    const mirrored = textboxBoxStyle({ ...picture, flipH: true })
    // no CSS flip on top of the map: the faces drawn through it would turn over with the picture
    expect(mirrored).not.toContain('scaleX(-1)')
    expect(mirrored).toContain('border-image-source')
    // the map's x axis is turned over, its y axis kept
    expect(map(mirrored)[0]).toBeCloseTo(-map(upright)[0]!, 6)
    expect(map(mirrored)[1]).toBeCloseTo(-map(upright)[1]!, 6)
    expect(map(mirrored)[2]).toBeCloseTo(map(upright)[2]!, 6)
    expect(map(mirrored)[3]).toBeCloseTo(map(upright)[3]!, 6)
  })
})
