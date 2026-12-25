// Turns proof/out/*.docx and *.xlsx into page pictures and compares them with proof/approved/.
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
const pngs = (d) => (existsSync(d) ? readdirSync(d).filter((f) => f.endsWith('.png')).sort() : [])

for (const d of [PAGES, DIFFS]) {
  rmSync(d, { recursive: true, force: true })
  mkdirSync(d, { recursive: true })
}
const files = readdirSync(OUT).filter((f) => /\.(docx|xlsx)$/.test(f))
const names = files.map((f) => f.slice(0, -'.docx'.length))
if (names.length === 0) throw new Error('no samples: run node proof/samples.mjs first')

chmodSync(PAGES, 0o777) // the converter runs as its own user
execFileSync('docker', ['run', '--rm', '--network', 'none', '-v', `${OUT}:/in:ro`, '-v', `${PAGES}:/pdf`, '-e', 'HOME=/tmp', '--entrypoint', 'soffice', IMAGE,
  '--headless', '--convert-to', 'pdf', '--outdir', '/pdf', ...files.map((f) => `/in/${f}`)], { stdio: ['ignore', 'ignore', 'inherit'] })
for (const n of names) execFileSync('pdftoppm', ['-r', String(DPI), '-png', `${PAGES}${n}.pdf`, `${PAGES}${n}`])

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
if (problems.length) {
  console.error(`Pages differ from the approved ones:\n  ${problems.join('\n  ')}\nIf the change is meant, look at proof/out/pages, then approve them (see README, "Proof").`)
  process.exit(1)
}
console.log(`${made.length} pages match the approved ones`)
