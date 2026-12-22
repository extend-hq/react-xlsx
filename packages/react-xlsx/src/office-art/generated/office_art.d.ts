/* tslint:disable */
/* eslint-disable */

export interface ResolvedColor {
    /** A `#RRGGBB` color. */
    color: string;
    /** Opacity from 0 to 1. Defaults to 1. */
    opacity?: number;
}

export interface ArtContext {
    /** Resolves a DrawingML color element against the document theme. */
    resolveColor(xml: string): ResolvedColor | null | undefined;
    /** Resolves an image relationship ID to a data URI. */
    resolveImage?(relationshipId: string): string | null | undefined;
    /** Resolves a theme style reference to its DrawingML. */
    resolveStyleReference?(
    kind: "fill" | "line" | "effect",
    index: number,
    placeholderXml: string,
    ): string | null | undefined;
}

export interface PaintBounds {
    xPx: number;
    yPx: number;
    widthPx: number;
    heightPx: number;
    layoutWidthPx: number;
    layoutHeightPx: number;
}

export interface RenderedArt {
    svg: string;
    /** Pixels painted outside the layout box, when they differ from it. */
    paintBounds?: PaintBounds;
}

export interface TextFill {
    attributes: string;
    definitions: string;
}



/**
 * Converts a base64 image data URI, including TIFF, to a PNG data URI.
 */
export function normalizeRaster(source: string): string | undefined;

/**
 * Renders InkML traces to SVG.
 */
export function renderInk(xml: string, width: number, height: number): RenderedArt | undefined;

/**
 * Renders a DrawingML picture and its resolved image source to SVG.
 * Returns `undefined` when the original image needs no changes or is unsupported.
 */
export function renderPicture(xml: string, source: string, width: number, height: number, context: ArtContext): RenderedArt | undefined;

/**
 * Renders shape or connector properties to SVG. Text layout stays with the caller.
 */
export function renderShape(propertiesXml: string, styleXml: string, width: number, height: number, context: ArtContext): RenderedArt | undefined;

/**
 * Renders a text fill to SVG paint attributes and definitions.
 */
export function renderTextFill(fillXml: string, id: string, context: ArtContext): TextFill | undefined;

export type InitInput = RequestInfo | URL | Response | BufferSource | WebAssembly.Module;

export interface InitOutput {
    readonly memory: WebAssembly.Memory;
    readonly normalizeRaster: (a: number, b: number, c: number) => void;
    readonly renderInk: (a: number, b: number, c: number, d: number, e: number) => void;
    readonly renderPicture: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number) => void;
    readonly renderShape: (a: number, b: number, c: number, d: number, e: number, f: number, g: number, h: number) => void;
    readonly renderTextFill: (a: number, b: number, c: number, d: number, e: number, f: number) => void;
    readonly __wbindgen_export: (a: number, b: number) => number;
    readonly __wbindgen_export2: (a: number, b: number, c: number, d: number) => number;
    readonly __wbindgen_export3: (a: number) => void;
    readonly __wbindgen_add_to_stack_pointer: (a: number) => number;
    readonly __wbindgen_export4: (a: number, b: number, c: number) => void;
}

export type SyncInitInput = BufferSource | WebAssembly.Module;

/**
 * Instantiates the given `module`, which can either be bytes or
 * a precompiled `WebAssembly.Module`.
 *
 * @param {{ module: SyncInitInput }} module - Passing `SyncInitInput` directly is deprecated.
 *
 * @returns {InitOutput}
 */
export function initSync(module: { module: SyncInitInput } | SyncInitInput): InitOutput;

/**
 * If `module_or_path` is {RequestInfo} or {URL}, makes a request and
 * for everything else, calls `WebAssembly.instantiate` directly.
 *
 * @param {{ module_or_path: InitInput | Promise<InitInput> }} module_or_path - Passing `InitInput` directly is deprecated.
 *
 * @returns {Promise<InitOutput>}
 */
export default function __wbg_init (module_or_path?: { module_or_path: InitInput | Promise<InitInput> } | InitInput | Promise<InitInput>): Promise<InitOutput>;
