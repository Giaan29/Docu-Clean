import {
  EncryptedPDFError,
  PDFArray,
  PDFDocument,
  PDFRawStream,
  PDFStream,
  decodePDFRawStream,
} from "@cantoo/pdf-lib";
import type { PDFObject } from "@cantoo/pdf-lib";
import { LIMITS } from "../limits";
import { CleanError, type CleanReport, type PdfOptions } from "./types";

/**
 * PDF cleaning engine.
 *
 * pdf-lib handles page removal, CropBox changes, and saving. pdfjs-dist is used
 * only for read-only content analysis: the page is rendered to a small
 * offscreen canvas, then the ink coverage and ink bounding box are measured.
 * That catches blank scanned pages, pages that only contain a page number or a
 * full-page white background, and it gives accurate margins for cropping.
 *
 * When a canvas is unavailable (for example `@napi-rs/canvas` was not
 * installed), the engine falls back to reading text and drawing operators.
 * No PDF content is rewritten beyond the CropBox.
 *
 * Free of Next.js imports so it can later run in the browser; the canvas and
 * pdfjs modules are loaded dynamically and are optional.
 */

type PdfjsModule = typeof import("pdfjs-dist/legacy/build/pdf.mjs");

let pdfjsPromise: Promise<PdfjsModule> | null = null;

function loadPdfjs(): Promise<PdfjsModule> {
  pdfjsPromise ??= import("pdfjs-dist/legacy/build/pdf.mjs");
  return pdfjsPromise;
}

interface CanvasContext2D {
  fillStyle: string;
  fillRect: (x: number, y: number, width: number, height: number) => void;
  getImageData: (
    x: number,
    y: number,
    width: number,
    height: number,
  ) => { data: ArrayLike<number> };
}

interface CanvasModule {
  createCanvas: (width: number, height: number) => {
    getContext: (kind: "2d") => CanvasContext2D | null;
  };
}

let canvasPromise: Promise<CanvasModule | null> | null = null;

/** Rendering is optional: without a canvas the operator fallback is used. */
function loadCanvas(): Promise<CanvasModule | null> {
  canvasPromise ??= import("@napi-rs/canvas")
    .then((module) => module as unknown as CanvasModule)
    .catch(() => null);
  return canvasPromise;
}

interface BBox {
  minX: number;
  minY: number;
  maxX: number;
  maxY: number;
}

interface PageAnalysis {
  blank: boolean;
  bbox: BBox | null;
}

interface PageBox {
  x: number;
  y: number;
  width: number;
  height: number;
}

interface AnalyzableViewport {
  width: number;
  height: number;
  convertToPdfPoint: (x: number, y: number) => number[];
}

interface AnalyzablePage {
  view: number[];
  getTextContent: () => Promise<{ items: unknown[] }>;
  getOperatorList: () => Promise<{ fnArray: number[]; argsArray: unknown[][] }>;
  getViewport: (params: { scale: number }) => AnalyzableViewport;
  render: (params: {
    canvasContext: CanvasContext2D;
    viewport: AnalyzableViewport;
    background: string;
  }) => { promise: Promise<void> };
  cleanup: () => void;
}

const WHITE_THRESHOLD = 0.98;
const BACKGROUND_COVERAGE = 0.9;

/**
 * A page is considered visually blank when less than 0.15% of its rendered
 * surface is inked. That covers pages with only a page number, a faint scan
 * edge, or a full-page white image, while keeping a page with a real line of
 * text. The text guard protects against a font that fails to render: if the
 * page has a meaningful amount of extractable text it is never treated as
 * blank, even if the rendered pixels look empty.
 */
const RENDER_SCALE = 0.5;
/** Cap the longest rendered side so very large pages stay cheap to scan. */
const MAX_RENDER_SIDE = 1600;
const INK_CHANNEL_THRESHOLD = 245;
const BLANK_INK_RATIO = 0.001;
/** Text inside this band around the page edge is a header, footer, or number. */
const MARGIN_BAND_POINTS = 54;
/** Larger text in the margin is probably a heading, not page furniture. */
const MAX_PAGE_FURNITURE_TEXT_HEIGHT = 14;
/** More text than this on a page means it is content, even if it did not render. */
const BLANK_TEXT_CHAR_LIMIT = 120;

function emptyBBox(): BBox {
  return { minX: Infinity, minY: Infinity, maxX: -Infinity, maxY: -Infinity };
}

function addPoint(box: BBox, x: number, y: number): void {
  if (!Number.isFinite(x) || !Number.isFinite(y)) return;
  box.minX = Math.min(box.minX, x);
  box.minY = Math.min(box.minY, y);
  box.maxX = Math.max(box.maxX, x);
  box.maxY = Math.max(box.maxY, y);
}

function addBox(target: BBox, source: BBox): void {
  addPoint(target, source.minX, source.minY);
  addPoint(target, source.maxX, source.maxY);
}

function finalizeBBox(box: BBox): BBox | null {
  if (!Number.isFinite(box.minX) || !Number.isFinite(box.minY)) return null;
  if (box.maxX <= box.minX || box.maxY <= box.minY) return null;
  return box;
}

function applyMatrix(matrix: number[], x: number, y: number): [number, number] {
  return [
    matrix[0] * x + matrix[2] * y + matrix[4],
    matrix[1] * x + matrix[3] * y + matrix[5],
  ];
}

function matrixBBox(matrix: number[], width: number, height: number): BBox {
  const box = emptyBBox();
  for (const [x, y] of [
    [0, 0],
    [width, 0],
    [0, height],
    [width, height],
  ]) {
    const [px, py] = applyMatrix(matrix, x, y);
    addPoint(box, px, py);
  }
  return box;
}

function readMinMax(value: unknown): BBox | null {
  if (!value || typeof value !== "object") return null;

  const source = value as Record<string, unknown>;
  const numbers = [0, 1, 2, 3].map((key) => source[key]);

  if (!numbers.every((item): item is number => typeof item === "number")) {
    return null;
  }

  return { minX: numbers[0], minY: numbers[1], maxX: numbers[2], maxY: numbers[3] };
}

function textItemBox(item: {
  str?: string;
  transform?: number[];
  width?: number;
  height?: number;
}): BBox | null {
  if (!item.str || item.str.trim().length === 0) return null;
  const transform = item.transform;
  if (!transform || transform.length < 6) return null;

  const [a, b, c, d, e, f] = transform;
  const width = item.width ?? 0;
  const height = item.height ?? Math.hypot(c, d);

  const directionLength = Math.hypot(a, b) || 1;
  const upLength = Math.hypot(c, d) || 1;
  const directionX = a / directionLength;
  const directionY = b / directionLength;
  const upX = c / upLength;
  const upY = d / upLength;

  const baselineX = e + directionX * width;
  const baselineY = f + directionY * width;

  const box = emptyBBox();
  addPoint(box, e, f);
  addPoint(box, baselineX, baselineY);
  addPoint(box, e + upX * height, f + upY * height);
  addPoint(box, baselineX + upX * height, baselineY + upY * height);
  return finalizeBBox(box);
}

function colorIsWhite(kind: "rgb" | "gray" | "cmyk", args: unknown[]): boolean {
  if (kind === "rgb") {
    const value = args[0];
    if (typeof value !== "string") return false;
    const match = /^#([0-9a-f]{6})$/i.exec(value);
    if (!match) return false;
    const hex = match[1];
    const channels = [0, 2, 4].map((index) => parseInt(hex.slice(index, index + 2), 16) / 255);
    return channels.every((channel) => channel >= WHITE_THRESHOLD);
  }

  if (kind === "gray") {
    const value = Number(args[0]);
    return Number.isFinite(value) && value >= WHITE_THRESHOLD;
  }

  const channels = args.slice(0, 4).map(Number);
  if (channels.length < 4 || channels.some((channel) => !Number.isFinite(channel))) return false;
  return channels.every((channel) => channel <= 1 - WHITE_THRESHOLD);
}

async function analyzeOperators(
  pdfjs: PdfjsModule,
  page: AnalyzablePage,
  text: { items: unknown[] },
): Promise<PageAnalysis> {
  const { OPS } = pdfjs;
  const [viewMinX, viewMinY, viewMaxX, viewMaxY] = page.view;
  const pageArea = Math.max(0, (viewMaxX - viewMinX) * (viewMaxY - viewMinY));

  const contentBox = emptyBBox();
  let hasText = false;
  let hasImage = false;
  let hasVector = false;
  let bboxUnknown = false;

  for (const rawItem of text.items) {
    const item = rawItem as {
      str?: string;
      transform?: number[];
      width?: number;
      height?: number;
    };
    if (!item.str || item.str.trim().length === 0) continue;
    hasText = true;
    const box = textItemBox(item);
    if (box) addBox(contentBox, box);
  }

  const operators = await page.getOperatorList();
  let ctm = [1, 0, 0, 1, 0, 0];
  const stack: number[][] = [];

  let fillIsWhite = false;
  const imageOps = new Set<number>([
    OPS.paintImageXObject,
    OPS.paintInlineImageXObject,
    OPS.paintImageMaskXObject,
    OPS.paintImageXObjectRepeat,
    OPS.paintImageMaskXObjectRepeat,
    OPS.paintSolidColorImageMask,
    OPS.paintInlineImageXObjectGroup,
    OPS.paintImageMaskXObjectGroup,
  ]);

  // `constructPath` carries the paint operator in its first argument. Paths
  // used only for clipping (or left unpainted) must not count as visible
  // content, or a blank page with a clip region would look non-blank.
  const pathPaintOps = new Set<number>([
    OPS.stroke,
    OPS.closeStroke,
    OPS.fill,
    OPS.eoFill,
    OPS.fillStroke,
    OPS.eoFillStroke,
    OPS.closeFillStroke,
    OPS.closeEOFillStroke,
  ]);
  const fillOnlyOps = new Set<number>([OPS.fill, OPS.eoFill]);

  for (let index = 0; index < operators.fnArray.length; index += 1) {
    const fn = operators.fnArray[index];
    const args = operators.argsArray[index] ?? [];

    if (fn === OPS.save) {
      stack.push(ctm);
      continue;
    }
    if (fn === OPS.restore) {
      ctm = stack.pop() ?? [1, 0, 0, 1, 0, 0];
      continue;
    }
    if (fn === OPS.transform) {
      const matrix = args.slice(0, 6).map(Number);
      if (matrix.length === 6 && matrix.every(Number.isFinite)) {
        ctm = pdfjs.Util.transform(ctm, matrix);
      }
      continue;
    }
    if (fn === OPS.paintFormXObjectBegin) {
      stack.push(ctm);
      const matrix = Array.isArray(args[0]) ? (args[0] as unknown[]).slice(0, 6).map(Number) : null;
      if (matrix && matrix.length === 6 && matrix.every(Number.isFinite)) {
        ctm = pdfjs.Util.transform(ctm, matrix);
      }
      continue;
    }
    if (fn === OPS.paintFormXObjectEnd) {
      ctm = stack.pop() ?? [1, 0, 0, 1, 0, 0];
      continue;
    }
    if (fn === OPS.setFillRGBColor) {
      fillIsWhite = colorIsWhite("rgb", args);
      continue;
    }
    if (fn === OPS.setFillGray) {
      fillIsWhite = colorIsWhite("gray", args);
      continue;
    }
    if (fn === OPS.setFillCMYKColor) {
      fillIsWhite = colorIsWhite("cmyk", args);
      continue;
    }
    if (fn === OPS.setFillColor || fn === OPS.setFillColorN || fn === OPS.setFillColorSpace) {
      fillIsWhite = false;
      continue;
    }
    if (fn === OPS.setFillTransparent) {
      fillIsWhite = false;
      continue;
    }

    if (fn === OPS.constructPath) {
      const paintOp = Number(args[0]);
      if (!pathPaintOps.has(paintOp)) continue;

      const minMax = readMinMax(args[2]);
      if (!minMax) {
        hasVector = true;
        bboxUnknown = true;
        continue;
      }

      const box = emptyBBox();
      for (const [x, y] of [
        [minMax.minX, minMax.minY],
        [minMax.maxX, minMax.minY],
        [minMax.minX, minMax.maxY],
        [minMax.maxX, minMax.maxY],
      ]) {
        const [px, py] = applyMatrix(ctm, x, y);
        addPoint(box, px, py);
      }
      const finalBox = finalizeBBox(box);
      if (!finalBox) continue;

      const width = finalBox.maxX - finalBox.minX;
      const height = finalBox.maxY - finalBox.minY;
      const coversPage = pageArea > 0 && (width * height) / pageArea >= BACKGROUND_COVERAGE;

      // A white rectangle covering the page is a background, not content.
      if (fillOnlyOps.has(paintOp) && fillIsWhite && coversPage) continue;

      hasVector = true;
      addBox(contentBox, finalBox);
      continue;
    }

    if (fn === OPS.shadingFill || fn === OPS.rawFillPath) {
      hasVector = true;
      bboxUnknown = true;
      continue;
    }

    if (imageOps.has(fn)) {
      hasImage = true;
      const box = finalizeBBox(matrixBBox(ctm, 1, 1));
      if (box) addBox(contentBox, box);
      continue;
    }
  }

  const bbox = bboxUnknown
    ? { minX: viewMinX, minY: viewMinY, maxX: viewMaxX, maxY: viewMaxY }
    : finalizeBBox(contentBox);

  return {
    blank: !hasText && !hasImage && !hasVector,
    bbox,
  };
}

function countTextChars(items: unknown[]): number {
  let chars = 0;
  for (const rawItem of items) {
    const str = (rawItem as { str?: string }).str;
    if (str) chars += str.replace(/\s/g, "").length;
  }
  return chars;
}

/**
 * True when every visible text box sits in the outer band of the page and is
 * small enough to be page furniture (a header, footer, or page number). Such
 * text does not make an otherwise empty page meaningful. Text with no usable
 * position is treated as content.
 */
function textIsPageFurniture(items: unknown[], view: number[]): boolean {
  const [viewMinX, viewMinY, viewMaxX, viewMaxY] = view;
  const band = Math.min(
    MARGIN_BAND_POINTS,
    (viewMaxX - viewMinX) * 0.15,
    (viewMaxY - viewMinY) * 0.15,
  );

  let sawText = false;

  for (const rawItem of items) {
    const item = rawItem as {
      str?: string;
      transform?: number[];
      width?: number;
      height?: number;
    };
    if (!item.str || item.str.trim().length === 0) continue;

    const itemBox = textItemBox(item);
    if (!itemBox) return false;

    const height =
      item.height ?? (item.transform ? Math.hypot(item.transform[2], item.transform[3]) : 0);
    if (height > MAX_PAGE_FURNITURE_TEXT_HEIGHT) return false;

    const inMargin =
      itemBox.maxY <= viewMinY + band ||
      itemBox.minY >= viewMaxY - band ||
      itemBox.maxX <= viewMinX + band ||
      itemBox.minX >= viewMaxX - band;
    if (!inMargin) return false;

    sawText = true;
  }

  return sawText;
}

interface RenderedAnalysis {
  inkRatio: number;
  bodyInkRatio: number;
  bbox: BBox | null;
}

/** Render one page and measure how much of it is actually inked. */
async function analyzeRenderedPage(
  page: AnalyzablePage,
  canvasModule: CanvasModule,
): Promise<RenderedAnalysis | null> {
  const [viewMinX, viewMinY, viewMaxX, viewMaxY] = page.view;
  const longestSide = Math.max(viewMaxX - viewMinX, viewMaxY - viewMinY);
  // Oversized pages (plotters, posters) are downscaled further to keep the
  // rendered bitmap small; the ink ratio is unaffected.
  const scale =
    longestSide > 0 ? Math.min(RENDER_SCALE, MAX_RENDER_SIDE / longestSide) : RENDER_SCALE;
  const viewport = page.getViewport({ scale });
  const width = Math.max(1, Math.ceil(viewport.width));
  const height = Math.max(1, Math.ceil(viewport.height));
  const canvas = canvasModule.createCanvas(width, height);
  const context = canvas.getContext("2d");
  if (!context) return null;

  // Fill first so transparent areas count as white paper, not black.
  context.fillStyle = "#ffffff";
  context.fillRect(0, 0, width, height);
  await page.render({ canvasContext: context, viewport, background: "#ffffff" }).promise;

  const pixels = context.getImageData(0, 0, width, height).data;
  const band = Math.min(
    MARGIN_BAND_POINTS,
    (viewMaxX - viewMinX) * 0.15,
    (viewMaxY - viewMinY) * 0.15,
  );
  const bandX = Math.max(0, Math.floor(band * scale));
  const bandY = Math.max(0, Math.floor(band * scale));

  let ink = 0;
  let bodyInk = 0;
  let minX = width;
  let minY = height;
  let maxX = -1;
  let maxY = -1;

  for (let y = 0; y < height; y += 1) {
    const inBodyRow = y >= bandY && y < height - bandY;
    for (let x = 0; x < width; x += 1) {
      const index = (y * width + x) * 4;
      const alpha = pixels[index + 3];
      if (alpha === 0) continue;
      if (
        pixels[index] >= INK_CHANNEL_THRESHOLD &&
        pixels[index + 1] >= INK_CHANNEL_THRESHOLD &&
        pixels[index + 2] >= INK_CHANNEL_THRESHOLD
      ) {
        continue;
      }
      ink += 1;
      if (inBodyRow && x >= bandX && x < width - bandX) bodyInk += 1;
      if (x < minX) minX = x;
      if (x > maxX) maxX = x;
      if (y < minY) minY = y;
      if (y > maxY) maxY = y;
    }
  }

  const total = width * height;
  const inkRatio = ink / total;
  if (ink === 0) return { inkRatio: 0, bodyInkRatio: 0, bbox: null };

  const [x1, y1] = viewport.convertToPdfPoint(minX, minY);
  const [x2, y2] = viewport.convertToPdfPoint(maxX + 1, maxY + 1);
  const bbox = finalizeBBox({
    minX: Math.min(x1, x2),
    minY: Math.min(y1, y2),
    maxX: Math.max(x1, x2),
    maxY: Math.max(y1, y2),
  });

  return { inkRatio, bodyInkRatio: bodyInk / total, bbox };
}

/**
 * Prefer rendered pixels because they describe what a reader actually sees.
 * Fall back to text/drawing operators if the canvas cannot render the page.
 */
async function analyzePage(
  pdfjs: PdfjsModule,
  page: AnalyzablePage,
  canvasModule: CanvasModule | null,
): Promise<PageAnalysis> {
  const text = await page.getTextContent();

  if (canvasModule) {
    try {
      const rendered = await analyzeRenderedPage(page, canvasModule);
      if (rendered) {
        const pageFurnitureText = textIsPageFurniture(text.items, page.view);
        const hasIgnorableText =
          countTextChars(text.items) < BLANK_TEXT_CHAR_LIMIT || pageFurnitureText;
        // A page with only a header, footer, or page number can have more ink
        // than the tiny-ink threshold. Ignore that furniture when every text
        // item is small and sits in an outer band.
        const blankByInk = rendered.inkRatio < BLANK_INK_RATIO && hasIgnorableText;
        const blankByFurniture =
          rendered.bodyInkRatio < BLANK_INK_RATIO && pageFurnitureText;
        const blank = blankByInk || blankByFurniture;
        return { blank, bbox: blank ? null : rendered.bbox };
      }
    } catch {
      // Rendering is best-effort; the operator analysis below still works.
    }
  }

  return analyzeOperators(pdfjs, page, text);
}

function logAnalysisFailure(error: unknown): void {
  // Log the error class only: never file names or document content.
  const reason = error instanceof Error ? error.name : "UnknownError";
  console.warn(JSON.stringify({ event: "pdf_analysis_failed", reason }));
}

/**
 * Read-only analysis for blank-page removal and cropping. Returns `null` when
 * the document cannot be analyzed at all; callers must then skip those two
 * features rather than reject an otherwise cleanable PDF.
 *
 * A single page that fails to parse is treated as non-blank with no known
 * bounding box, so the rest of the document is still processed.
 */
async function analyzePdf(input: Uint8Array): Promise<PageAnalysis[] | null> {
  let pdfjs: PdfjsModule;
  let loadingTask: ReturnType<PdfjsModule["getDocument"]>;
  try {
    pdfjs = await loadPdfjs();
    loadingTask = pdfjs.getDocument({
      data: new Uint8Array(input),
      useSystemFonts: false,
      disableFontFace: true,
      useWorkerFetch: false,
      verbosity: 0,
    });
  } catch (error) {
    logAnalysisFailure(error);
    return null;
  }

  try {
    const pdf = await loadingTask.promise;
    const canvasModule = await loadCanvas();
    const analyses: PageAnalysis[] = [];

    for (let pageNumber = 1; pageNumber <= pdf.numPages; pageNumber += 1) {
      try {
        const page = await pdf.getPage(pageNumber);
        analyses.push(
          await analyzePage(pdfjs, page as unknown as AnalyzablePage, canvasModule),
        );
        page.cleanup();
      } catch (error) {
        logAnalysisFailure(error);
        analyses.push({ blank: false, bbox: null });
      }
    }

    return analyses;
  } catch (error) {
    logAnalysisFailure(error);
    return null;
  } finally {
    await loadingTask.destroy().catch(() => undefined);
  }
}

const PAINTING_OPERATORS = new Set([
  "Tj",
  "TJ",
  "'",
  '"',
  "Do",
  "S",
  "s",
  "f",
  "F",
  "f*",
  "B",
  "B*",
  "b",
  "b*",
  "sh",
  "BI",
]);

function isContentDelimiter(char: string): boolean {
  return "()<>[]{}/%".includes(char);
}

function isContentWhitespace(char: string): boolean {
  return char === " " || char === "\n" || char === "\r" || char === "\t" || char === "\f";
}

/**
 * Very small content-stream scanner used only when pdfjs cannot open the file.
 * It looks for operators that can paint text, images, or paths. A stream with
 * no painting operator is treated as blank. The scan is deliberately
 * conservative: any unknown painting-looking token keeps the page.
 */
function contentHasVisiblePaint(streams: Uint8Array[]): boolean {
  const decoder = new TextDecoder("latin1");

  for (const bytes of streams) {
    const text = decoder.decode(bytes);
    let index = 0;

    while (index < text.length) {
      const char = text[index];

      if (isContentWhitespace(char) || isContentDelimiter(char)) {
        // Skip literal strings, hex strings, names, arrays, and dictionaries
        // without treating their contents as operators.
        if (char === "%") {
          while (index < text.length && text[index] !== "\n" && text[index] !== "\r") {
            index += 1;
          }
          continue;
        }
        if (char === "(") {
          let depth = 1;
          index += 1;
          while (index < text.length && depth > 0) {
            const inner = text[index];
            if (inner === "\\") {
              index += 2;
              continue;
            }
            if (inner === "(") depth += 1;
            if (inner === ")") depth -= 1;
            index += 1;
          }
          continue;
        }
        if (char === "<" && text[index + 1] !== "<") {
          index += 1;
          while (index < text.length && text[index] !== ">") index += 1;
          index += 1;
          continue;
        }
        if (char === "/") {
          index += 1;
          while (
            index < text.length &&
            !isContentWhitespace(text[index]) &&
            !isContentDelimiter(text[index])
          ) {
            index += 1;
          }
          continue;
        }
        index += 1;
        continue;
      }

      const start = index;
      while (
        index < text.length &&
        !isContentWhitespace(text[index]) &&
        !isContentDelimiter(text[index])
      ) {
        index += 1;
      }

      if (PAINTING_OPERATORS.has(text.slice(start, index))) return true;
    }
  }

  return false;
}

function collectContentStreams(
  object: PDFObject,
  document: PDFDocument,
  out: Uint8Array[],
): void {
  const resolved = document.context.lookup(object);
  if (resolved instanceof PDFStream) {
    out.push(
      resolved instanceof PDFRawStream
        ? decodePDFRawStream(resolved).decode()
        : resolved.getContents(),
    );
    return;
  }
  if (resolved instanceof PDFArray) {
    for (const item of resolved.asArray()) collectContentStreams(item, document, out);
  }
}

/**
 * Fallback analysis for PDFs that pdfjs cannot parse. It can only identify
 * pages whose content streams contain no painting operators; it cannot measure
 * margins. A damaged page is treated as non-blank so no content is lost.
 */
function analyzePdfStructure(document: PDFDocument): PageAnalysis[] {
  const analyses: PageAnalysis[] = [];

  for (let index = 0; index < document.getPageCount(); index += 1) {
    try {
      const page = document.getPage(index);
      // A page with form fields, links, or other annotations is not blank even
      // if its content stream paints nothing.
      const annots = page.node.Annots();
      if (annots && annots.size() > 0) {
        analyses.push({ blank: false, bbox: null });
        continue;
      }

      const contents = page.node.Contents();
      const streams: Uint8Array[] = [];
      if (contents) collectContentStreams(contents, document, streams);
      analyses.push({ blank: !contentHasVisiblePaint(streams), bbox: null });
    } catch {
      analyses.push({ blank: false, bbox: null });
    }
  }

  return analyses;
}

function clampBox(box: BBox, outer: PageBox, padding: number): PageBox | null {
  const x = Math.max(outer.x, box.minX - padding);
  const y = Math.max(outer.y, box.minY - padding);
  const maxX = Math.min(outer.x + outer.width, box.maxX + padding);
  const maxY = Math.min(outer.y + outer.height, box.maxY + padding);

  const width = maxX - x;
  const height = maxY - y;

  // Never create a degenerate or nearly invisible page.
  if (width < 10 || height < 10) return null;

  // If the new box is effectively the old box, there is nothing to gain.
  if (
    Math.abs(x - outer.x) < 0.5 &&
    Math.abs(y - outer.y) < 0.5 &&
    Math.abs(width - outer.width) < 0.5 &&
    Math.abs(height - outer.height) < 0.5
  ) {
    return null;
  }

  return { x, y, width, height };
}

function unionBoxes(boxes: BBox[]): BBox | null {
  if (boxes.length === 0) return null;
  const union = emptyBBox();
  for (const box of boxes) addBox(union, box);
  return finalizeBBox(union);
}

export interface PdfCleanResult {
  bytes: Uint8Array;
  report: CleanReport;
}

export async function cleanPdf(input: Uint8Array, options: PdfOptions): Promise<PdfCleanResult> {
  let document: PDFDocument;
  try {
    document = await PDFDocument.load(input);
  } catch (error) {
    if (error instanceof EncryptedPDFError) {
      throw new CleanError(
        "encrypted_file",
        "This PDF is password-protected. Remove the password and try again.",
      );
    }
    throw new CleanError("invalid_file", "This PDF is corrupted or could not be read.");
  }

  // pdf-lib parses lazily, so a damaged page tree can only fail once the pages
  // are actually read. Treat that as an invalid file, not a server error.
  let pagesBefore: number;
  try {
    pagesBefore = document.getPageCount();
  } catch {
    throw new CleanError("invalid_file", "This PDF is corrupted or could not be read.");
  }

  if (pagesBefore === 0) {
    throw new CleanError("invalid_file", "This PDF has no pages.");
  }
  if (pagesBefore > LIMITS.maxPdfPages) {
    throw new CleanError(
      "invalid_file",
      `PDFs must have ${LIMITS.maxPdfPages} pages or fewer.`,
    );
  }

  const needsAnalysis = options.removeBlankPages || options.cropWhitespace;

  if (!needsAnalysis) {
    return {
      bytes: input,
      report: {
        format: "pdf",
        bytesBefore: input.length,
        bytesAfter: input.length,
        pagesBefore,
        pagesAfter: pagesBefore,
        spacesCollapsed: 0,
        spacesTrimmed: 0,
        emptyParagraphsRemoved: 0,
        blankLinesRemoved: 0,
        pageBreaksRemoved: 0,
        blankPagesRemoved: 0,
        croppedPages: 0,
        analysisSkipped: false,
        changed: false,
      },
    };
  }

  const fullAnalyses = await analyzePdf(input);
  const analysisSkipped = fullAnalyses === null;
  // If pdfjs cannot open the document, fall back to the content streams that
  // pdf-lib can still read. This removes pages with no painting operators even
  // though margins cannot be measured.
  const analyses = fullAnalyses ?? analyzePdfStructure(document);

  const blankIndexes: number[] = [];
  if (options.removeBlankPages) {
    analyses.forEach((analysis, index) => {
      if (analysis.blank) blankIndexes.push(index);
    });
  }

  // Keep at least one page. A fully blank file is already clean.
  const removable = blankIndexes.length === analyses.length ? [] : blankIndexes;

  for (let index = removable.length - 1; index >= 0; index -= 1) {
    document.removePage(removable[index]);
  }

  const survivors = analyses
    .map((analysis, index) => ({ analysis, index }))
    .filter((entry) => !removable.includes(entry.index));

  let croppedPages = 0;

  if (options.cropWhitespace) {
    const uniformBox = options.uniformCrop
      ? unionBoxes(
          survivors
            .map((entry) => entry.analysis.bbox)
            .filter((box): box is BBox => box !== null),
        )
      : null;

    survivors.forEach((entry, newIndex) => {
      const source = uniformBox ?? entry.analysis.bbox;
      if (!source) return;

      try {
        const page = document.getPage(newIndex);
        const outer = page.getCropBox();
        const cropped = clampBox(source, outer, options.cropPadding);
        if (!cropped) return;

        page.setCropBox(cropped.x, cropped.y, cropped.width, cropped.height);
        croppedPages += 1;
      } catch {
        // Leave a page with an unreadable box untouched.
      }
    });
  }

  const pagesAfter = document.getPageCount();
  const blankPagesRemoved = removable.length;
  const changed = blankPagesRemoved > 0 || croppedPages > 0;

  let output: Uint8Array = input;
  if (changed) {
    try {
      output = await document.save({ useObjectStreams: true });
    } catch {
      throw new CleanError("processing_failed", "The cleaned PDF could not be created.");
    }
  }

  return {
    bytes: output,
    report: {
      format: "pdf",
      bytesBefore: input.length,
      bytesAfter: output.length,
      pagesBefore,
      pagesAfter,
      spacesCollapsed: 0,
      spacesTrimmed: 0,
      emptyParagraphsRemoved: 0,
      blankLinesRemoved: 0,
      pageBreaksRemoved: 0,
      blankPagesRemoved,
      croppedPages,
      analysisSkipped,
      changed,
    },
  };
}
