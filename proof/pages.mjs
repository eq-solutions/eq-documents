// Turns proof/out/*.docx and *.xlsx into page pictures and compares them with proof/approved/.
// Also draws proof/out/turned/: phone photos saved on their side must look like the upright ones.
//   node proof/pages.mjs            compare; exit 1 on any difference
//   node proof/pages.mjs --approve  replace the approved pictures with these
//
// Always the same converter: the Gotenberg image eq-shell runs in production,
// pinned by digest, so fonts and LibreOffice cannot move under the comparison.
// That is LibreOffice's view of the page. Word itself is not checked here.
import { execFileSync } from 'node:child_process'
import { chmodSync, existsSync, mkdirSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import pixelmatch from 'pixelmatch'
import { PNG } from 'pngjs'

const IMAGE = 'gotenberg/gotenberg:8.40.0-libreoffice@sha256:ce2fc1d0a43de0ecc6bbaa2d1ec7b3df06384408dd74f5826c33eedfa4dec7ab'
const DPI = 80
/** Share of a page's pixels that may differ: room for a stray edge pixel, not for a recoloured heading. */
const TOLERANCE = 0.0001

const dir = (p) => fileURLToPath(new URL(p, import.meta.url))
const OUT = dir('./out/')
const PAGES = dir('./out/pages/')
const DIFFS = dir('./out/differences/')
const APPROVED = dir('./approved/')
const TURNED = dir('./out/turned/')
const TURNED_PAGES = dir('./out/turned-pages/')
const pngs = (d) => (existsSync(d) ? readdirSync(d).filter((f) => f.endsWith('.png')).sort() : [])

for (const d of [PAGES, DIFFS, TURNED_PAGES]) {
  rmSync(d, { recursive: true, force: true })
  mkdirSync(d, { recursive: true })
}
const files = readdirSync(OUT).filter((f) => /\.(docx|xlsx)$/.test(f))
const names = files.map((f) => f.slice(0, -'.docx'.length))
if (names.length === 0) throw new Error('no samples: run node proof/samples.mjs first')

/** Draws each document in `from` as PNG pages in `to`. */
function render(from, documents, to) {
  chmodSync(to, 0o777) // the converter runs as its own user
  execFileSync('docker', ['run', '--rm', '--network', 'none', '-v', `${from}:/in:ro`, '-v', `${to}:/pdf`, '-e', 'HOME=/tmp', '--entrypoint', 'soffice', IMAGE,
    '--headless', '--convert-to', 'pdf', '--outdir', '/pdf', ...documents.map((f) => `/in/${f}`)], { stdio: ['ignore', 'ignore', 'inherit'] })
  for (const f of documents) {
    const n = f.slice(0, -'.docx'.length)
    execFileSync('pdftoppm', ['-r', String(DPI), '-png', `${to}${n}.pdf`, `${to}${n}`])
  }
}
render(OUT, files, PAGES)
render(TURNED, ['phone.docx', 'upright.docx'], TURNED_PAGES)

const made = pngs(PAGES)
if (process.argv.includes('--approve')) {
  for (const f of pngs(APPROVED)) rmSync(APPROVED + f)
  for (const f of made) writeFileSync(APPROVED + f, readFileSync(PAGES + f))
  console.log(`approved ${made.length} pages`)
  process.exit(0)
}

const problems = []
for (const f of new Set([...made, ...pngs(APPROVED)])) {
  if (!existsSync(APPROVED + f)) problems.push(`${f}: a page that was not there before`)
  else if (!existsSync(PAGES + f)) problems.push(`${f}: page missing`)
  else {
    const [a, b] = [APPROVED, PAGES].map((d) => PNG.sync.read(readFileSync(d + f)))
    if (a.width !== b.width || a.height !== b.height) {
      problems.push(`${f}: page size changed`)
      continue
    }
    const diff = new PNG({ width: a.width, height: a.height })
    const changed = pixelmatch(a.data, b.data, diff.data, a.width, a.height, { threshold: 0.1 })
    if (changed > a.width * a.height * TOLERANCE) {
      writeFileSync(DIFFS + f, PNG.sync.write(diff))
      problems.push(`${f}: ${changed} pixels differ`)
    }
  }
}
// One wrongly turned picture changes several percent of a page; edge pixels from turning one change far less.
const turnedPages = (name) => pngs(TURNED_PAGES).filter((f) => f.startsWith(`${name}-`))
const [phone, upright] = [turnedPages('phone'), turnedPages('upright')]
if (phone.length === 0 || phone.length !== upright.length) problems.push(`turned photos: ${phone.length} pages against ${upright.length} upright ones`)
else {
  phone.forEach((f, i) => {
    const [a, b] = [f, upright[i]].map((n) => PNG.sync.read(readFileSync(TURNED_PAGES + n)))
    const same = a.width === b.width && a.height === b.height
    const changed = same ? pixelmatch(a.data, b.data, undefined, a.width, a.height, { threshold: 0.1 }) : Infinity
    console.log(`turned photos, page ${i + 1}: ${changed} pixels differ from the upright ones`)
    if (changed > a.width * a.height * 0.01) problems.push(`turned photos, page ${i + 1}: phone photos do not draw like upright ones`)
  })
}
if (problems.length) {
  console.error(`Pages differ from the approved ones:\n  ${problems.join('\n  ')}\nIf the change is meant, look at proof/out/pages, then approve them (see README, "Proof").`)
  process.exit(1)
}
console.log(`${made.length} pages match the approved ones`)
