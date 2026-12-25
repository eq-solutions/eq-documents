/**
 * text — the one clean-up applied to caller-supplied text before it is
 * written into a document. Typed and pasted text arrives with line breaks,
 * characters XML 1.0 forbids (Word refuses to open a file containing one),
 * and, from untyped callers such as eq-field, null or undefined.
 */

// Everything below U+0020 except tab, LF and CR, plus the two non-characters XML 1.0 forbids.
// eslint-disable-next-line no-control-regex
const XML_ILLEGAL = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g

/** Text safe to write into XML. Line endings become `\n`; null and undefined become ''. */
export function cleanText(value: unknown): string {
  if (value === null || value === undefined) return ''
  return String(value)
    .replace(/\r\n?|\u000B/g, '\n') // U+000B is Word's own soft line break, so text pasted from Word keeps its lines
    .replace(XML_ILLEGAL, '')
}

/** cleanText for places that hold one line only: footers, page headers, file properties. */
export function cleanLine(value: unknown): string {
  return cleanText(value).replace(/\s*\n\s*/g, ' ').trim()
}
