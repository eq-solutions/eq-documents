// One test per fault fixed in v0.2.2. Each fails against v0.2.1.
import { test } from 'node:test'
import assert from 'node:assert/strict'
import JSZip from 'jszip'
import { docx, preflight } from '../dist/documents.esm.js'
import { acmeKit, tagged, turnedPixels } from './fixtures.mjs'

const build = (children) => docx.toUint8Array(docx.createDocument(acmeKit, { sections: [{ children }] }))
const open = async (bytes) => {
  const zip = await JSZip.loadAsync(bytes)
  const media = Object.keys(zip.files).find((p) => p.startsWith('word/media/'))
  return { xml: await zip.file('word/document.xml').async('string'), picture: Buffer.from(await zip.file(media).async('uint8array')) }
}
const size = (xml, tag) => xml.match(new RegExp(`<${tag} cx="(\\d+)" cy="(\\d+)"`)).slice(1).map((n) => Math.round(n / 9525))
const turn = (xml) => {
  const xfrm = xml.match(/<a:xfrm[^>]*>/)[0]
  return { rotation: Number(xfrm.match(/\brot="(\d+)"/)?.[1] ?? 0) / 60000, mirrored: /\bflipH="(1|true)"/.test(xfrm), upsideDown: /\bflipV="(1|true)"/.test(xfrm) }
}
/** The value of the one orientation tag the fixture writes. */
const orientation = (jpg) => jpg.readUInt16BE(jpg.indexOf('Exif') + 6 + 18)

const WANTED = {
  1: { rotation: 0, mirrored: false, upsideDown: false },
  2: { rotation: 0, mirrored: true, upsideDown: false },
  3: { rotation: 180, mirrored: false, upsideDown: false },
  4: { rotation: 0, mirrored: false, upsideDown: true },
  5: { rotation: 270, mirrored: true, upsideDown: false },
  6: { rotation: 90, mirrored: false, upsideDown: false },
  7: { rotation: 90, mirrored: true, upsideDown: false },
  8: { rotation: 270, mirrored: false, upsideDown: false },
}

test('photoGrid: a photo saved turned or mirrored is shown upright, in the shape it is seen in', async () => {
  for (const n of [1, 2, 3, 4, 5, 6, 7, 8]) {
    const { xml, picture } = await open(await build([docx.photoGrid(acmeKit, { photos: [{ bytes: tagged(turnedPixels(n), n), mime: 'image/jpeg' }] })]))
    // The upright picture is 152 x 200, so it is 164 x 216 inside the 288 x 216 box. A quarter turn is sized before it turns.
    const want = n > 4 ? [216, 164] : [164, 216]
    assert.deepEqual(size(xml, 'wp:extent'), want, `orientation ${n}`)
    assert.deepEqual(size(xml, 'a:ext'), want, `orientation ${n}`)
    assert.deepEqual(turn(xml), WANTED[n], `orientation ${n}`)
    assert.equal(orientation(picture), 1, `orientation ${n}: nothing may turn it a second time`)
  }
})

test('either byte order is read, and the caller keeps its own bytes', async () => {
  for (const little of [false, true]) {
    const bytes = tagged(turnedPixels(6), 6, little)
    const before = Buffer.from(bytes)
    const { xml } = await open(await build([docx.photoGrid(acmeKit, { photos: [{ bytes, mime: 'image/jpeg' }] })]))
    assert.equal(turn(xml).rotation, 90)
    assert.deepEqual(bytes, before)
  }
})

test('imageRun: the size asked for is the space the turned picture takes', async () => {
  const run = docx.imageRun({ bytes: tagged(turnedPixels(6), 6), mime: 'image/jpeg', widthPx: 120, heightPx: 160 })
  const { xml } = await open(await build([new (await import('docx')).Paragraph({ children: [run] })]))
  assert.deepEqual(size(xml, 'wp:extent'), [160, 120])
})

test('a damaged orientation header is left alone, not an error', async () => {
  const good = tagged(turnedPixels(1), 6)
  const badOffset = Buffer.from(good)
  badOffset.writeUInt32BE(0xffffff, badOffset.indexOf('Exif') + 10)
  for (const bytes of [badOffset, good.subarray(0, 24), tagged(turnedPixels(1), 99)]) {
    const { xml } = await open(await build([docx.photoGrid(acmeKit, { photos: [{ bytes, mime: 'image/jpeg' }] })]))
    assert.equal(turn(xml).rotation, 0)
  }
})

/** The brand check on a clean document with `xml` added to its body. */
async function checked(xml) {
  const zip = await JSZip.loadAsync(await build([docx.body('Text')]))
  const before = await zip.file('word/document.xml').async('string')
  const after = before.replace('<w:body>', `<w:body>${xml}`)
  assert.notEqual(after, before, 'the edit under test took effect')
  zip.file('word/document.xml', after)
  const result = await preflight.preflightDocx(acmeKit, await zip.generateAsync({ type: 'uint8array' }))
  return Object.fromEntries(result.checks.map((c) => [c.id, c]))
}
const run = (props) => `<w:p><w:r><w:rPr>${props}</w:rPr><w:t>x</w:t></w:r></w:p>`
const shape = (props) => `<w:p><w:r><w:drawing><wps:spPr>${props}</wps:spPr></w:drawing></w:r></w:p>`

test('flat: newer Word, drawing and old-shape effects are all caught', async () => {
  for (const xml of [
    run('<w14:shadow w14:blurRad="50800" w14:dist="38100"><w14:srgbClr w14:val="1F4E79"/></w14:shadow>'),
    run('<w14:glow w14:rad="63500"><w14:srgbClr w14:val="1F4E79"/></w14:glow>'),
    run('<w14:reflection w14:blurRad="6350"/>'),
    run('<w14:textFill><w14:gradFill><w14:gsLst/></w14:gradFill></w14:textFill>'),
    run('<w14:textOutline w14:w="9525"><w14:solidFill><w14:srgbClr w14:val="1F4E79"/></w14:solidFill></w14:textOutline>'),
    run('<w14:props3d w14:extrusionH="57150"/>'),
    shape('<a:effectDag type="sib"><a:grayscl/></a:effectDag>'),
    shape('<a:effectLst><a:outerShdw blurRad="50800"/></a:effectLst>'),
    '<w:p><w:r><w:pict><v:rect><v:shadow on="t" color="black"/></v:rect></w:pict></w:r></w:p>',
    '<w:p><w:r><w:pict><v:rect><v:fill type="gradient" angle="90"/></v:rect></w:pict></w:r></w:p>',
  ]) {
    assert.equal((await checked(xml)).flat.pass, false, xml)
  }
})

test('flat: things that draw nothing do not fail it', async () => {
  for (const xml of [
    run('<w14:textOutline w14:w="0"><w14:noFill/></w14:textOutline>'),
    run('<w14:textOutline w14:w="0"/><w14:textFill><w14:solidFill><w14:srgbClr w14:val="1F4E79"/></w14:solidFill></w14:textFill>'),
    shape('<a:effectLst/>'),
    shape('<a:effectLst></a:effectLst>'),
    '<w:p><w:r><w:pict><v:rect><v:shadow on="f"/></v:rect></w:pict></w:r></w:p>',
  ]) {
    assert.equal((await checked(xml)).flat.pass, true, xml)
  }
})

test('palette: an off-brand shape, line or text fill is named; a brand one is not', async () => {
  for (const xml of [
    shape('<a:solidFill><a:srgbClr val="FF00FF"/></a:solidFill>'),
    shape('<a:ln><a:solidFill><a:srgbClr val="FF00FF"/></a:solidFill></a:ln>'),
    run('<w14:textFill><w14:solidFill><w14:srgbClr w14:val="FF00FF"/></w14:solidFill></w14:textFill>'),
    '<w:p><w:r><w:pict><v:rect fillcolor="#ff00ff"/></w:pict></w:r></w:p>',
    '<w:p><w:r><w:pict><v:rect strokecolor="#FF00FF"/></w:pict></w:r></w:p>',
  ]) {
    const { palette } = await checked(xml)
    assert.equal(palette.pass, false, xml)
    assert.match(palette.detail, /FF00FF/)
  }
  assert.equal((await checked(shape('<a:solidFill><a:srgbClr val="1F4E79"/></a:solidFill>'))).palette.pass, true)
})
