export interface HardToRead {
    text: string;
    /** Text colour and the fill behind it, uppercase bare hex. */
    colour: string;
    fill: string;
    ratio: number;
}
interface TextProps {
    colour?: string;
    fill?: string;
    /** Half-points. */
    size?: number;
    bold?: boolean;
}
export interface StyleReader {
    /** Document defaults plus the paragraph style (or the default one). */
    paragraph(id?: string): TextProps;
    /** Only what the character style itself sets. */
    character(id?: string): TextProps;
}
/** Resolves style ids to text properties, following basedOn. */
export declare function styleReader(stylesXml: string): StyleReader;
/** Text in one document part that misses WCAG AA: 4.5:1, or 3:1 at 18 pt and up (14 pt bold). */
export declare function hardToRead(xml: string, styles: StyleReader): HardToRead[];
export {};
