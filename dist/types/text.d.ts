/**
 * text — the one clean-up applied to caller-supplied text before it is
 * written into a document. Typed and pasted text arrives with line breaks,
 * characters XML 1.0 forbids (Word refuses to open a file containing one),
 * and, from untyped callers such as eq-field, null or undefined.
 */
/** Text safe to write into XML. Line endings become `\n`; null and undefined become ''. */
export declare function cleanText(value: unknown): string;
/** cleanText for places that hold one line only: footers, page headers, file properties. */
export declare function cleanLine(value: unknown): string;
