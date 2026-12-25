// One test per fault fixed in v0.1.17. Tests marked [fault] fail against v0.1.16.
import { test } from 'node:test'
import assert from 'node:assert/strict'
import JSZip from 'jszip'
import * as X from 'docx'
const { docx, preflight, brand, xlsx } = await import(process.env.KIT_DIST ?? '../dist/documents.esm.js')
import { acmeKit, neutralKit, paleTenantKit, paleTextKit, skyKit, PNG_1x1 } from './fixtures.mjs'

const build = (kit, children, opts = {}) => docx.toUint8Array(docx.createDocument(kit, { ...opts, sections: [{ children }] }))
const read = async (bytes, name) => (await JSZip.loadAsync(bytes)).file(name).async('string')
const check = async (kit, bytes, id, opts) => (await preflight.preflightDocx(kit, bytes, opts)).checks.find((c) => c.id === id)
const run = (text, color, extra = {}) => new X.TextRun({ text, color, ...extra })
const picture = (altText) => new X.Paragraph({ children: [new X.ImageRun({ type: 'png', data: PNG_1x1, transformation: { width: 100, height: 30 }, altText })] })
const styleColour = (xml, id) => new RegExp(`w:styleId="${id}"[\\s\\S]*?<w:color w:val="([0-9A-F]{6})"`).exec(xml)[1]
const swap = async (bytes, name, from, to) => {
  const zip = await JSZip.loadAsync(bytes)
  const before = await zip.file(name).async('string')
  const after = before.replace(from, to)
  assert.notEqual(after, before, 'the edit under test took effect')
  zip.file(name, after)
  return zip.generateAsync({ type: 'uint8array' })
}

const COLOURED = ['DocTitle', 'DocSubtitle', 'DocH1', 'DocH2', 'DocH3', 'DocBody', 'DocSmall', 'DocFooter']

for (const kit of [paleTextKit, skyKit, paleTenantKit]) {
  test(`[fault] readable text: every ${kit.tenant.slug} style reads at 4.5:1 on white`, async () => {
    const xml = await read(await build(kit, [docx.body('x')]), 'word/styles.xml')
    for (const id of COLOURED) {
      const c = styleColour(xml, id)
      assert.ok(brand.contrastRatio(c, 'FFFFFF') >= 4.5, `${id} ${c}`)
    }
  })
}

test('readable text: a brand that already reads keeps its exact colours', async () => {
  const kit = { ...acmeKit, palette: { ...acmeKit.palette, deep: '1F6FB2' } }
  const xml = await read(await build(kit, [docx.body('x')]), 'word/styles.xml')
  assert.deepEqual(['DocTitle', 'DocH2', 'DocBody'].map((id) => styleColour(xml, id)), ['1F4E79', '1F6FB2', '1B1B24'])
})

test('readable text: rules under titles keep the exact brand colour', async () => {
  const xml = await read(await build(paleTextKit, [docx.body('x')]), 'word/styles.xml')
  assert.match(/w:styleId="DocSubtitle"[\s\S]*?<\/w:style>/.exec(xml)[0], /<w:bottom[^>]*w:color="C79A00"/)
})

test('[fault] readable text: stat tiles read on the soft fill, and contents links on white', async () => {
  const bytes = await build(skyKit, [docx.kpiRow(skyKit, [{ label: 'Total', value: '12', sub: 'a' }]), ...docx.toc(skyKit, [{ label: 'One', anchor: 'one' }])])
  const xml = await read(bytes, 'word/document.xml')
  const colour = (text) => new RegExp(`<w:color w:val="([0-9A-F]{6})"/>(?:(?!</w:r>).)*>${text}<`).exec(xml)[1]
  assert.ok(brand.contrastRatio(colour('12'), skyKit.palette.ice) >= 4.5)
  assert.ok(brand.contrastRatio(colour('One'), 'FFFFFF') >= 4.5)
})

test('[fault] readable text: result colours reach 4.5:1 on white', () => {
  for (const [k, c] of Object.entries(docx.STATUS_COLOR)) assert.ok(brand.contrastRatio(c, 'FFFFFF') >= 4.5, k)
})

test('[fault] readable text: spreadsheet titles too', () => {
  const c = xlsx.xlsxTheme(paleTextKit).titleFont.color.argb.slice(2)
  assert.ok(brand.contrastRatio(c, 'FFFFFF') >= 4.5, c)
})

test('readableText: hue kept, never lighter, always succeeds', () => {
  assert.equal(brand.readableText('203060'), '203060')
  assert.equal(brand.readableText('3DA8D8'), '2E7EA2')
  assert.equal(brand.contrastRatio(brand.readableText('FFFFFF'), 'FFFFFF') >= 4.5, true)
})

test('[fault] check: white text on a pale fill fails, whichever level sets the fill', async () => {
  const shading = { type: X.ShadingType.CLEAR, fill: 'EAF1FB', color: 'auto' }
  const para = new X.Paragraph({ shading, children: [run('in a paragraph', 'FFFFFF')] })
  const own = new X.Paragraph({ children: [run('in a run', 'FFFFFF', { shading })] })
  const cell = new X.Table({ rows: [new X.TableRow({ children: [new X.TableCell({ shading, children: [new X.Paragraph({ children: [run('in a cell', 'FFFFFF')] })] })] })] })
  for (const [block, words] of [[para, 'in a paragraph'], [own, 'in a run'], [cell, 'in a cell']]) {
    const c = await check(acmeKit, await build(acmeKit, [block]), 'palette')
    assert.equal(c.pass, false, words)
    assert.match(c.detail, new RegExp(`hard to read: "${words}" is 1\\.\\d:1`))
  }
})

test('[fault] check: a colour coming from a style is graded, and so is the footer', async () => {
  const bytes = await build(paleTextKit, [docx.h1('Heading')])
  const darkened = styleColour(await read(bytes, 'word/styles.xml'), 'DocH1')
  const pale = await swap(bytes, 'word/styles.xml', new RegExp(`(w:styleId="DocH1"[\\s\\S]*?w:val=")${darkened}`), '$1FFE066')
  assert.match((await check(paleTextKit, pale, 'palette')).detail, /"Heading" is 1\.3:1/)
  const footer = await swap(bytes, 'word/styles.xml', /(w:styleId="DocFooter"[\s\S]*?<w:color w:val=")[0-9A-F]{6}/, '$1FFE066')
  assert.match((await check(paleTextKit, footer, 'palette')).detail, /Yellow Co Pty Ltd/)
})

test('check: large text needs 3:1, small text 4.5:1, blank text nothing', async () => {
  const kit = { ...acmeKit, palette: { ...acmeKit.palette, accent: '7C77B9' } } // 4.0:1 on white
  const text = (t, size, bold) => build(kit, [new X.Paragraph({ children: [run(t, '7C77B9', { size, bold })] })])
  assert.equal((await check(kit, await text('big', 36), 'palette')).pass, true)
  assert.equal((await check(kit, await text('big bold', 28, true), 'palette')).pass, true)
  assert.equal((await check(kit, await text('  ', 20), 'palette')).pass, true)
})

test('[fault] check: small brand-coloured text at 4.0:1 fails', async () => {
  const kit = { ...acmeKit, palette: { ...acmeKit.palette, accent: '7C77B9' } }
  const bytes = await build(kit, [new X.Paragraph({ children: [run('small', '7C77B9', { size: 20 })] })])
  assert.match((await check(kit, bytes, 'palette')).detail, /"small" is 4\.0:1 \(7C77B9 on FFFFFF\)/)
})

test('check: white text on a dark cell passes, in a nested table too', async () => {
  const table = (fill, child) => new X.Table({ rows: [new X.TableRow({ children: [new X.TableCell({ shading: { type: X.ShadingType.CLEAR, fill, color: 'auto' }, children: [child, new X.Paragraph('')] })] })] })
  const inner = new X.Table({ rows: [new X.TableRow({ children: [new X.TableCell({ children: [new X.Paragraph({ children: [run('x', 'FFFFFF')] })] })] })] })
  assert.equal((await check(acmeKit, await build(acmeKit, [table('1F4E79', inner)]), 'palette')).pass, true)
})

test('[fault] check: an unlabelled picture is "not checked", never a tick', async () => {
  for (const alt of [undefined, { name: 'Picture 3', description: '', title: '' }]) {
    const r = await preflight.preflightDocx(acmeKit, await build(acmeKit, [picture(alt)]), { logoBytes: PNG_1x1 })
    assert.match(r.line, /– logo \(not checked: 1 unlabelled picture\)/)
    assert.equal(r.ok, true, 'something not checked does not fail the document')
  }
})

test('check: labelled pictures, and the kit\'s own photos and signatures, keep the logo tick', async () => {
  const photo = { bytes: PNG_1x1, mime: 'image/png', caption: 'Switchboard' }
  const bytes = await build(acmeKit, [
    picture({ name: 'customer-logo', description: 'Logo', title: 'customer-logo' }),
    docx.photoGrid(acmeKit, { photos: [photo, { ...photo, caption: undefined }] }),
    docx.signatureGrid(acmeKit, { attendees: [{ name: 'A. Person', sig: photo }] }),
  ])
  assert.match((await preflight.preflightDocx(acmeKit, bytes)).line, /✓ logo/)
})

test('[fault] pictures: photos and signatures carry a description for screen readers', async () => {
  const pic = { bytes: PNG_1x1, mime: 'image/png' }
  const xml = await read(await build(acmeKit, [
    docx.photoGrid(acmeKit, { photos: [{ ...pic, caption: 'Switchboard' }, pic] }),
    docx.signatureGrid(acmeKit, { attendees: [{ name: 'A. Person', sig: pic }] }),
  ]), 'word/document.xml')
  assert.deepEqual([...xml.matchAll(/<wp:docPr[^>]*descr="([^"]*)"/g)].map((m) => m[1]), ['Switchboard', 'photo', 'Signature: A. Person'])
})

const withFooter = (kit, from, to) => build(kit, [docx.body('x')]).then((b) => swap(b, 'word/footer1.xml', from, to))

test('[fault] check: a second company, or another ABN, in the footer fails', async () => {
  const second = await withFooter(acmeKit, 'Acme Pty Ltd', 'Acme Pty Ltd and Other Co Pty Ltd')
  assert.match((await check(acmeKit, second, 'footer')).detail, /footer also names .*Other Co Pty Ltd/)
  const abn = await withFooter(acmeKit, 'ABN 11 111 111 111', 'ABN 11 111 111 111 ABN 22 222 222 222')
  assert.match((await check(acmeKit, abn, 'footer')).detail, /ABN 22 222 222 222/)
})

test('check: a customer the footer is meant to name is allowed', async () => {
  const bytes = await withFooter(acmeKit, 'Acme Pty Ltd', 'Acme Pty Ltd for Customer One Pty Ltd')
  assert.equal((await check(acmeKit, bytes, 'footer', { footerCompanies: ['Customer One Pty Ltd'] })).pass, true)
})

test('check: ordinary footers still pass, page numbers and ampersands included', async () => {
  const kit = { ...acmeKit, tenant: { ...acmeKit.tenant, legalName: 'Smith & Sons (NSW) Pty Ltd', displayName: 'Smith & Sons' } }
  for (const k of [acmeKit, kit, neutralKit]) {
    const c = await check(k, await build(k, [docx.body('x')], { pageNumbers: true }), 'footer')
    assert.equal(c.pass, true, c.detail)
  }
})

test('[fault] pictures: every one has its own id, across body, header and footer', async () => {
  const pic = { bytes: PNG_1x1, mime: 'image/png' }
  const doc = () => docx.createDocument(acmeKit, {
    sections: [{
      headers: { default: new X.Header({ children: [picture()] }) },
      children: [docx.masthead(acmeKit, { title: 'T', logoBytes: PNG_1x1 }), picture(), docx.photoGrid(acmeKit, { photos: [pic, pic, pic] })],
    }],
  })
  const blob = await docx.toBlob(doc())
  assert.equal(blob.type, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document')
  for (const bytes of [await docx.toUint8Array(doc()), await docx.toBuffer(doc()), await blob.arrayBuffer()]) {
    const zip = await JSZip.loadAsync(bytes)
    const xml = (await Promise.all(Object.keys(zip.files).filter((p) => /^word\/(document|header\d*|footer\d*)\.xml$/.test(p)).map((p) => zip.file(p).async('string')))).join('')
    const ids = [...xml.matchAll(/<wp:docPr\b[^>]*?\bid="(\d+)"/g)].map((m) => m[1])
    assert.equal(ids.length, 6)
    assert.equal(new Set(ids).size, 6, ids.join())
  }
})

test('[fault] contents links: every bookmark has its own id, each end matching its start', async () => {
  const other = new X.Paragraph({ children: [new X.Bookmark({ id: 'outer', children: [new X.TextRun('a')] })] })
  const xml = await read(await build(acmeKit, [docx.h1('One', { bookmark: 'one' }), other, docx.h1('Two', { bookmark: 'two' })]), 'word/document.xml')
  const marks = [...xml.matchAll(/<w:bookmark(Start|End)\b[^>]*?w:id="(\d+)"/g)].map((m) => m[1] + m[2])
  assert.deepEqual(marks, ['Start1', 'End1', 'Start2', 'End2', 'Start3', 'End3'])
})
