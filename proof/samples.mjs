// Writes the sample documents the proof runs on to proof/out/. Synthetic companies only.
//   out/*.docx            one page set per brand, using every block in the kit; validated and pictured
//   out/files/*           other ways a Word file gets built; validated only
//   out/sheet-*.xlsx      a branded spreadsheet for a dark and a pale brand; validated and pictured
//   out/broken/*          deliberately faulty; the validator must reject each one
import { mkdir, rm, writeFile } from 'node:fs/promises'
import ExcelJS from 'exceljs'
import JSZip from 'jszip'
import { PNG } from 'pngjs'
import { Footer, Header, ImageRun, Paragraph } from 'docx'
import { docx, preflight, template, xlsx } from '../dist/documents.esm.js'
import { acmeKit, neutralKit, paleTextKit, skyKit } from '../test/fixtures.mjs'

const OUT = new URL('./out/', import.meta.url)

/** A flat picture: a block of one colour with a contrasting diagonal, so a flip or stretch shows. */
function picture(width, height, [r, g, b]) {
  const png = new PNG({ width, height })
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const line = Math.abs(x / width - y / height) < 0.04
      png.data.set(line ? [255, 255, 255, 255] : [r, g, b, 255], (y * width + x) * 4)
    }
  }
  return PNG.sync.write(png)
}
const LOGO = picture(400, 145, [31, 78, 121]) // 2000 x 723, the synthetic kit's stored shape
const PHOTO = picture(320, 240, [120, 130, 140])
const SIGNATURE = picture(288, 96, [60, 60, 70])

function everything(kit) {
  const photo = { bytes: PHOTO, mime: 'image/png' }
  const rows = Array.from({ length: 32 }, (_, i) => [
    `Item ${i + 1}`,
    i % 5 === 0 ? 'A longer answer that has to wrap on to a second line inside its cell' : 'Checked',
    { text: ['Pass', 'Fail', 'Review'][i % 3], status: ['pass', 'fail', 'warn'][i % 3] },
    { text: `${i % 5}/4`, progress: { done: i % 5, total: 4 } },
  ])
  return docx.createDocument(kit, {
    title: 'Sample document',
    pageNumbers: true,
    header: { left: kit.tenant.displayName, right: 'Sample document' },
    sections: [{
      children: [
        docx.masthead(kit, { title: 'Site Pre-Start Briefing', subtitle: 'Sample site, level 2', logoBytes: kit.logos.light ? LOGO : undefined }),
        ...docx.toc(kit, [{ label: 'Details', anchor: 'details' }, { label: 'Results', anchor: 'results', indent: true }]),
        docx.kpiRow(kit, [
          { label: 'Total', value: '32', sub: 'items' },
          { label: 'Passed', value: '11', status: 'pass' },
          { label: 'Failed', value: '11', status: 'fail' },
          { label: 'To review', value: '10', status: 'warn' },
        ]),
        docx.h1('Details', { bookmark: 'details' }),
        docx.body('First line of the scope.\nSecond line, typed on its own line. Symbols: & < > " \u2013 \u00e9.'),
        docx.small('Small print sits under the body text.'),
        docx.h2('Hazards and controls'),
        docx.alertTable({ lines: ['Work at height above 2 metres', 'Work near live electrical parts'] }),
        docx.h3('Site'),
        docx.kvTable(kit, [['Date', '1 July 2026'], ['Supervisor', 'A. Person'], ['Notes', 'Line one\nLine two']]),
        docx.h1('Results', { bookmark: 'results', pageBreakBefore: true }),
        docx.dataTable(kit, { head: ['Item', 'Answer', 'Result', 'Progress'], rows, widths: [16, 44, 16, 24] }),
        docx.h2('Crew'),
        docx.signatureGrid(kit, { attendees: [{ name: 'A. Person', sig: { bytes: SIGNATURE, mime: 'image/png' } }, { name: 'B. Person' }, { name: 'C. Person', sig: { bytes: SIGNATURE, mime: 'image/png' } }] }),
        docx.h2('Photos'),
        docx.photoGrid(kit, { photos: [{ ...photo, caption: 'Switchboard' }, photo, { ...photo, caption: 'Cable tray' }] }),
      ],
    }],
  })
}

/** Pictures placed with the docx library directly, in every part, as eq-service does. */
function mixedPictures() {
  const raw = (altText) => new Paragraph({ children: [new ImageRun({ type: 'png', data: PHOTO, transformation: { width: 60, height: 45 }, altText })] })
  return docx.createDocument(acmeKit, {
    sections: [{
      headers: { default: new Header({ children: [raw()] }) },
      footers: { default: new Footer({ children: [raw(), new Paragraph('Acme Pty Ltd')] }) },
      children: [raw({ name: 'customer-logo', title: 'customer-logo', description: 'Logo' }), raw(), docx.body('Text')],
    }],
  })
}

/** A kit document whose first body paragraph becomes a content control, filled the way a letterhead is. */
async function filledTemplate() {
  const zip = await JSZip.loadAsync(await docx.toUint8Array(docx.createDocument(acmeKit, { sections: [{ children: [docx.body('Client name'), docx.body('Letter text')] }] })))
  const xml = await zip.file('word/document.xml').async('string')
  zip.file('word/document.xml', xml.replace(/<w:p>.*?<\/w:p>/, (p) => `<w:sdt><w:sdtPr><w:tag w:val="ClientName"/></w:sdtPr><w:sdtContent>${p}</w:sdtContent></w:sdt>`))
  const { bytes, filled } = await template.fillDocx(await zip.generateAsync({ type: 'uint8array' }), { ClientName: 'Customer One & Sons\nLevel 2' })
  if (filled.length !== 1) throw new Error('the template sample was not filled')
  return bytes
}

/** Two pictures sharing one id: the fault fixed in v0.1.17. */
async function duplicatePictureIds(bytes) {
  const zip = await JSZip.loadAsync(bytes)
  const xml = await zip.file('word/document.xml').async('string')
  zip.file('word/document.xml', xml.replace(/(<wp:docPr\b[^>]*?\bid=")\d+/g, '$11'))
  return zip.generateAsync({ type: 'uint8array' })
}

/** A register the way eq-shell builds one: masthead, header row, zebra rows. */
async function register(kit) {
  const wb = new ExcelJS.Workbook()
  const ws = wb.addWorksheet('Register', { pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 } })
  ws.columns = [24, 24, 18, 12, 14, 30].map((width) => ({ width }))
  const theme = xlsx.xlsxTheme(kit)
  const head = xlsx.xlsxMasthead(wb, ws, kit, { title: 'Licence register', subtitle: 'Sample site, level 2', logoBytes: LOGO })
  ws.getRow(head).values = ['Name', 'Licence', 'Number', 'State', 'Expires', 'Note']
  xlsx.applyHeaderRow(ws.getRow(head), theme)
  const count = 12
  for (let i = 1; i <= count; i++) ws.getRow(head + i).values = [`Person ${i}`, 'Electrical', `EC-${1000 + i}`, 'NSW', '1 July 2027', i % 4 === 0 ? 'Renewal sent' : '']
  xlsx.applyBodyRows(ws, theme, head + 1, head + count, 6)
  return Buffer.from(await wb.xlsx.writeBuffer())
}

/** A fill pattern Excel does not have. */
async function badFill(bytes) {
  const zip = await JSZip.loadAsync(bytes)
  const xml = await zip.file('xl/styles.xml').async('string')
  zip.file('xl/styles.xml', xml.replace('patternType="solid"', 'patternType="sparkly"'))
  return zip.generateAsync({ type: 'uint8array' })
}

await rm(OUT, { recursive: true, force: true })
for (const dir of ['', 'files/', 'broken/']) await mkdir(new URL(dir, OUT), { recursive: true })
const save = (name, bytes) => writeFile(new URL(name, OUT), bytes)

for (const [name, kit] of Object.entries({ dark: acmeKit, sky: skyKit, pale: paleTextKit, neutral: neutralKit })) {
  const bytes = await docx.toUint8Array(everything(kit))
  const { ok, line } = await preflight.preflightDocx(kit, bytes, { logoBytes: LOGO })
  console.log(`${name}: ${line}`)
  if (!ok || line.includes('not checked')) throw new Error(`the ${name} sample does not pass its own brand check`)
  await save(`${name}.docx`, bytes)
  if (name === 'dark') await save('broken/duplicate-picture-ids.docx', await duplicatePictureIds(bytes))
}
for (const [name, kit] of Object.entries({ dark: acmeKit, pale: paleTextKit })) {
  const bytes = await register(kit)
  await save(`sheet-${name}.xlsx`, bytes)
  if (name === 'dark') await save('broken/bad-fill.xlsx', await badFill(bytes))
}
await save('files/mixed-pictures.docx', await docx.toUint8Array(mixedPictures()))
await save('files/filled-template.docx', await filledTemplate())
