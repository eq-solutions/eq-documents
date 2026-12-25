// One test per fault fixed in v0.1.18. Each fails against v0.1.17.
import { test } from 'node:test'
import assert from 'node:assert/strict'
import JSZip from 'jszip'
import { docx } from '../dist/documents.esm.js'
import { acmeKit } from './fixtures.mjs'

async function parts(children, opts = {}) {
  const zip = await JSZip.loadAsync(await docx.toBuffer(docx.createDocument(acmeKit, { sections: [{ children }], ...opts })))
  const read = (p) => zip.file(p).async('string')
  return { body: await read('word/document.xml'), styles: await read('word/styles.xml'), core: await read('docProps/core.xml') }
}
const grid = (xml) => [...xml.matchAll(/<w:gridCol w:w="(\d+)"/g)].map((m) => Number(m[1]))

test('kvTable: the label column takes the share asked for, in a fixed layout', async () => {
  for (const pct of [30, 45]) {
    const { body } = await parts([docx.kvTable(acmeKit, [['Date', '1 July 2026']], pct)])
    const [label, value] = grid(body)
    assert.equal(Math.round((label / (label + value)) * 100), pct)
    assert.match(body, /<w:tblLayout w:type="fixed"\/>/)
  }
})

test('kvTable is as wide as dataTable', async () => {
  const total = async (table) => grid((await parts([table])).body).reduce((a, b) => a + b, 0)
  assert.equal(
    await total(docx.kvTable(acmeKit, [['Date', '1 July 2026']])),
    await total(docx.dataTable(acmeKit, { head: ['A', 'B'], widths: [30, 70], rows: [['1', '2']] })),
  )
})

test('the document says it is in Australian English', async () => {
  const { styles } = await parts([docx.body('Colour')])
  assert.match(styles, /<w:docDefaults>.*<w:lang w:val="en-AU"\/>.*<\/w:docDefaults>/s)
})

test('last modified by names the creator, not "Un-named"', async () => {
  const by = (core) => core.match(/<cp:lastModifiedBy>(.*?)<\/cp:lastModifiedBy>/)[1]
  assert.equal(by((await parts([docx.body('x')])).core), acmeKit.tenant.displayName)
  assert.equal(by((await parts([docx.body('x')], { creator: 'A. Person' })).core), 'A. Person')
})
