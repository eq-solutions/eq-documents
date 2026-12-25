// One test per bug fixed in v0.1.15. Each fails against v0.1.14.
import { test } from 'node:test'
import assert from 'node:assert/strict'
import JSZip from 'jszip'
import * as X from 'docx'
import { docx, preflight, template, xlsx, brand } from '../dist/documents.esm.js'
import { acmeKit, PNG_1x1 } from './fixtures.mjs'

const build = (kit, children, opts = {}) => docx.toUint8Array(docx.createDocument(kit, { ...opts, sections: [{ children }] }))
const part = async (bytes, name) => (await JSZip.loadAsync(bytes)).file(name).async('string')
const documentXml = (bytes) => part(bytes, 'word/document.xml')
const check = (r, id) => r.checks.find((c) => c.id === id)
const OTHER_LOGO = Buffer.concat([PNG_1x1, Buffer.from('other')])

test('1 palette: a foreign text colour fails, in a run or in a kit style', async () => {
  const red = await build(acmeKit, [new X.Paragraph({ children: [new X.TextRun({ text: 'x', color: 'FF0000' })] })])
  assert.match(check(await preflight.preflightDocx(acmeKit, red), 'palette').detail, /FF0000/)

  const zip = await JSZip.loadAsync(await build(acmeKit, [docx.body('x')]))
  const styles = await zip.file('word/styles.xml').async('string')
  zip.file('word/styles.xml', styles.replace(/(w:styleId="DocBody"[\s\S]*?<w:color w:val=")[0-9A-F]{6}/, '$1FF0000'))
  const restyled = await zip.generateAsync({ type: 'uint8array' })
  assert.equal(check(await preflight.preflightDocx(acmeKit, restyled), 'palette').pass, false)
})

test('1 palette: the docx library\'s own unused default styles are not graded', async () => {
  const bytes = await build(acmeKit, [docx.body('x'), ...docx.toc(acmeKit, [{ label: 'a', anchor: 'a' }])])
  assert.ok((await part(bytes, 'word/styles.xml')).includes('2E74B5'), 'library default still present, so this test means something')
  assert.equal((await preflight.preflightDocx(acmeKit, bytes)).ok, true)
})

test('2 logo: another image fails, the right one ticks, and no comparison is never a tick', async () => {
  const withLogo = (logoBytes) => build(acmeKit, [docx.masthead(acmeKit, { title: 't', logoBytes })])
  const right = await withLogo(PNG_1x1)
  const wrong = await withLogo(OTHER_LOGO)

  const bad = await preflight.preflightDocx(acmeKit, wrong, { logoBytes: PNG_1x1 })
  assert.equal(bad.ok, false)
  assert.match(bad.line, /✗ logo → embedded logo is not the expected image/)

  assert.match((await preflight.preflightDocx(acmeKit, right, { logoBytes: PNG_1x1 })).line, /✓ logo/)
  assert.match((await preflight.preflightDocx(acmeKit, right, { logoBytes: [OTHER_LOGO, PNG_1x1] })).line, /✓ logo/)

  const unknown = await preflight.preflightDocx(acmeKit, right)
  assert.equal(unknown.ok, true, 'not checked is not a failure')
  assert.match(unknown.line, /– logo \(not checked\)/)
  assert.doesNotMatch(unknown.line, /✓ logo/)
})

test('2 logo: a placed logo whose image cannot be found is not checked, never a tick', () => {
  const facts = { usedHex: [], usedFonts: [], hasEffects: false, hasFooter: true, footerText: 'Acme Pty Ltd', logoPlacements: [{ width: 2000, height: 723 }], logoImages: [] }
  assert.match(preflight.preflight(acmeKit, facts, { logoBytes: PNG_1x1 }).line, /– logo \(not checked\)/)
})

test('2 logo: a logo placed in a page header is compared too', async () => {
  const header = new X.Header({ children: [new X.Paragraph({ children: [docx.logoRun(acmeKit.logos.light, OTHER_LOGO, 100)] })] })
  const bytes = await docx.toUint8Array(docx.createDocument(acmeKit, { sections: [{ headers: { default: header }, children: [docx.body('x')] }] }))
  assert.equal(check(await preflight.preflightDocx(acmeKit, bytes, { logoBytes: PNG_1x1 }), 'logo').pass, false)
})

test('3 footer: a legal name with & < > or quotes passes; another company still fails', async () => {
  for (const legalName of ['Smith & Sons Pty Ltd', `O'Brien "Elec" <NSW> Pty Ltd`, 'A &lt; B Pty Ltd']) {
    const kit = { ...acmeKit, tenant: { ...acmeKit.tenant, legalName } }
    const bytes = await build(kit, [docx.body('x')])
    assert.equal(check(await preflight.preflightDocx(kit, bytes), 'footer').pass, true, legalName)
    assert.equal(check(await preflight.preflightDocx(acmeKit, bytes), 'footer').pass, false)
  }
})

test('4 ratio: a dark logo with its own shape passes; a stretched one still fails', async () => {
  const dark = { url: 'https://example.test/acme/dark.png', widthPx: 100, heightPx: 100, mime: 'image/png' }
  const kit = { ...acmeKit, logos: { ...acmeKit.logos, dark } }
  const ratioOf = async (asset) => check(await preflight.preflightDocx(kit, await build(kit, [new X.Paragraph({ children: [docx.logoRun(asset, PNG_1x1, 100)] })])), 'ratio').pass
  assert.equal(await ratioOf(dark), true)
  assert.equal(await ratioOf({ ...dark, heightPx: 50 }), false)
})

test('5 xlsx: header text clears AA on a mid-tone brand colour, with the same fill as Word', () => {
  const kit = { ...acmeKit, palette: { ...acmeKit.palette, primary: '7C77B9', ink: '1A1A2E' } }
  const theme = xlsx.xlsxTheme(kit)
  const fill = theme.headerFill.fgColor.argb.slice(2)
  assert.equal(fill, docx.tableHeadFill(kit))
  assert.ok(brand.contrastRatio(fill, theme.headerFont.color.argb.slice(2)) >= 4.5)
})

test('6 template: dollar patterns in a value are written literally, in fields and loops', () => {
  const sdt = (tag, inner) => `<w:sdt><w:sdtPr><w:tag w:val="${tag}"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`
  const field = sdt('T', '<w:r><w:t>OLD</w:t></w:r>')
  for (const value of ["Revenue ($'000)", 'A$$B', '$&', '$`x', '$1,200']) {
    const want = `<w:sdtContent><w:r><w:t xml:space="preserve">${template.escapeXml(value)}</w:t></w:r></w:sdtContent>`
    assert.ok(template.replaceSdtByTag(field, 'T', value).xml.includes(want), value)
    const loop = template.replaceLoopByTag(sdt('L', `<w:tr>${field}</w:tr>`), 'L', [{ T: value }]).xml
    assert.ok(loop.includes(want) && !loop.includes('OLD'), `loop ${value}`)
  }
})

test('7 line breaks survive in every primitive that takes free text', async () => {
  const typed = 'one\ntwo\r\nthree\n'
  const blocks = {
    body: docx.body(typed),
    small: docx.small(typed),
    h2: docx.h2(typed, { bookmark: 'b' }),
    kvTable: docx.kvTable(acmeKit, [['Hazards', typed]]),
    dataTable: docx.dataTable(acmeKit, { head: ['H'], rows: [[typed]] }),
    boldCell: docx.dataTable(acmeKit, { head: ['H'], rows: [[{ text: typed, bold: true }]] }),
    alertTable: docx.alertTable({ lines: [typed] }),
    caption: docx.photoGrid(acmeKit, { photos: [{ bytes: PNG_1x1, mime: 'image/png', caption: typed }] }),
  }
  for (const [name, block] of Object.entries(blocks)) {
    const xml = await documentXml(await build(acmeKit, [block]))
    assert.equal(xml.match(/<w:br\/>/g)?.length, 2, `${name}: two breaks, none for the trailing newline`)
    for (const line of ['one', 'two', 'three']) assert.match(xml, new RegExp(`<w:t[^>]*>${line}</w:t>`), name)
  }
})

test('8 characters Word cannot open are removed from every part; tabs are kept', async () => {
  const bad = 'a\u0000b\u0008c\u001Fd\uFFFEe\tf'
  const kit = { ...acmeKit, legal: { address: bad } }
  const bytes = await build(kit, [docx.masthead(kit, { title: bad }), docx.body(bad)], { title: bad, description: bad, creator: bad, header: { left: bad, right: bad } })
  const zip = await JSZip.loadAsync(bytes)
  for (const name of Object.keys(zip.files).filter((n) => /\.xml$/.test(n))) {
    // eslint-disable-next-line no-control-regex
    assert.doesNotMatch(await zip.file(name).async('string'), /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/, name)
  }
  assert.ok((await documentXml(bytes)).includes('abcde\tf'))
  assert.equal(template.escapeXml('a\u0008b'), 'ab')
})

test('8 Word\'s own soft line break (pasted text) becomes a line break, not a lost one', async () => {
  assert.match(await documentXml(await build(acmeKit, [docx.body('one\u000Btwo')])), /<w:br\/>/)
})

test('9 null, undefined and numeric cells render instead of throwing', async () => {
  const table = docx.dataTable(acmeKit, { head: ['a', 'b', 'c', 'd'], rows: [[null, undefined, { text: null }, 0]] })
  const xml = await documentXml(await build(acmeKit, [table, docx.kvTable(acmeKit, [['k', null]])]))
  assert.doesNotMatch(xml, />(null|undefined)</)
  assert.match(xml, />0<\/w:t>/)
})
