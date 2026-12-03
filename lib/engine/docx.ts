import JSZip from "jszip";
import { XMLBuilder, XMLParser, XMLValidator } from "fast-xml-parser";
import { LIMITS } from "../limits";
import { CleanError, type CleanReport, type DocxOptions } from "./types";

/**
 * DOCX cleaning engine.
 *
 * A .docx is a zip whose main part is `word/document.xml`. This module edits
 * that XML and re-zips the archive, so styles, images, headers, footers, and
 * relationships are left byte-for-byte alone.
 *
 * Deliberately free of Next.js and Node-only imports so it can later run in
 * the browser (see section 4.4 of project_overview.md).
 */

type XmlNode = Record<string, unknown>;

interface DocxStats {
  spacesCollapsed: number;
  spacesTrimmed: number;
  emptyParagraphsRemoved: number;
  blankLinesRemoved: number;
  pageBreaksRemoved: number;
}

const parser = new XMLParser({
  preserveOrder: true,
  ignoreAttributes: false,
  attributeNamePrefix: "@_",
  parseTagValue: false,
  parseAttributeValue: false,
  trimValues: false,
  processEntities: true,
  htmlEntities: false,
  allowBooleanAttributes: true,
});

const builder = new XMLBuilder({
  preserveOrder: true,
  ignoreAttributes: false,
  attributeNamePrefix: "@_",
  format: false,
  suppressEmptyNode: true,
  processEntities: true,
});

/**
 * Elements that make a paragraph meaningful even when it has no text.
 * Removing a paragraph that contains any of these could lose content,
 * layout, a bookmark, a comment anchor, or a section break.
 */
const BLOCKER_TAGS = new Set([
  "w:drawing",
  "w:pict",
  "w:object",
  "w:embeddedObject",
  "w:fldSimple",
  "w:fldChar",
  "w:instrText",
  "w:sectPr",
  "w:bookmarkStart",
  "w:bookmarkEnd",
  "w:commentRangeStart",
  "w:commentRangeEnd",
  "w:commentReference",
  "w:footnoteReference",
  "w:footnoteRef",
  "w:endnoteReference",
  "w:endnoteRef",
  "w:annotationRef",
  "w:br",
  "w:cr",
  "w:tab",
  "w:sym",
  "w:noBreakHyphen",
  "w:softHyphen",
  "w:del",
  "w:ins",
  "w:moveFrom",
  "w:moveTo",
  "w:altChunk",
  "w:txbxContent",
]);

/**
 * Markers that produce no visible ink. They must not interrupt a run of line
 * breaks, or a blank line with a bookmark in it would look like content.
 */
const INVISIBLE_TAGS = new Set([
  "w:bookmarkStart",
  "w:bookmarkEnd",
  "w:commentRangeStart",
  "w:commentRangeEnd",
  "w:commentReference",
  "w:proofErr",
  "w:lastRenderedPageBreak",
  "w:permStart",
  "w:permEnd",
  "w:moveFromRangeStart",
  "w:moveFromRangeEnd",
  "w:moveToRangeStart",
  "w:moveToRangeEnd",
]);

/**
 * Visible elements that are not plain text. A line break next to one of these
 * is a real line, so blank-line collapsing must stop at it.
 */
const VISIBLE_CONTENT_TAGS = new Set(
  [...BLOCKER_TAGS].filter((tag) => !INVISIBLE_TAGS.has(tag)),
);

/** Containers that hold no text or line breaks, or that are handled separately. */
const LINE_BREAK_SKIP_TAGS = new Set([
  "w:p",
  "w:pPr",
  "w:rPr",
  "w:tbl",
  "w:tblPr",
  "w:tblGrid",
  "w:trPr",
  "w:tcPr",
  "w:sectPr",
]);

function tagName(node: XmlNode): string | undefined {
  for (const key of Object.keys(node)) {
    if (key !== ":@") return key;
  }
  return undefined;
}

function childNodes(node: XmlNode): XmlNode[] {
  const tag = tagName(node);
  if (!tag) return [];
  const value = node[tag];
  return Array.isArray(value) ? (value as XmlNode[]) : [];
}

function attributes(node: XmlNode): Record<string, string> {
  const value = node[":@"];
  return value && typeof value === "object" ? (value as Record<string, string>) : {};
}

function nodeText(node: XmlNode): string {
  return childNodes(node)
    .filter((child) => tagName(child) === "#text")
    .map((child) => (typeof child["#text"] === "string" ? child["#text"] : ""))
    .join("");
}

function setNodeText(node: XmlNode, text: string): void {
  const tag = tagName(node);
  if (!tag) return;

  const children = childNodes(node);
  const firstTextIndex = children.findIndex((child) => tagName(child) === "#text");
  const textNode: XmlNode = { "#text": text };

  if (firstTextIndex >= 0) {
    children[firstTextIndex] = textNode;
    // Drop any duplicate text children; Word writes exactly one.
    for (let index = children.length - 1; index > firstTextIndex; index -= 1) {
      if (tagName(children[index]) === "#text") children.splice(index, 1);
    }
  } else {
    children.unshift(textNode);
  }

  node[tag] = children;
}

/** OOXML requires xml:space="preserve" whenever text starts or ends with whitespace. */
function preserveEdgeWhitespace(node: XmlNode, text: string): void {
  if (!/^\s|\s$/.test(text)) return;
  const attrs = attributes(node);
  if (!attrs["@_xml:space"]) {
    attrs["@_xml:space"] = "preserve";
    node[":@"] = attrs;
  }
}

function collapseSpaces(node: XmlNode, stats: DocxStats): void {
  const original = nodeText(node);
  const collapsed = original.replace(/ {2,}/g, " ");
  if (collapsed === original) return;

  stats.spacesCollapsed += original.length - collapsed.length;
  setNodeText(node, collapsed);
  preserveEdgeWhitespace(node, collapsed);
}

/**
 * Word often splits a paragraph across several runs, so a double space can sit
 * on the boundary between two `w:t` nodes where the per-node pass cannot see
 * it. Drop the leading spaces of a node when the previous node already ends
 * with one, keeping exactly one space between them.
 */
function collapseSpacesAcrossNodes(nodes: XmlNode[], stats: DocxStats): void {
  let previousEndsWithSpace = false;

  for (const node of nodes) {
    let text = nodeText(node);

    if (previousEndsWithSpace && text.startsWith(" ")) {
      const stripped = text.replace(/^ +/, "");
      stats.spacesCollapsed += text.length - stripped.length;
      setNodeText(node, stripped);
      preserveEdgeWhitespace(node, stripped);
      text = stripped;
    }

    // Empty text nodes must not break the chain between two runs.
    if (text.length > 0) previousEndsWithSpace = text.endsWith(" ");
  }
}

function collectTextNodes(node: XmlNode, out: XmlNode[]): void {
  for (const child of childNodes(node)) {
    const tag = tagName(child);
    // Nested paragraphs (text boxes) are processed on their own.
    if (tag === "w:p") continue;
    if (tag === "w:t") {
      out.push(child);
      continue;
    }
    collectTextNodes(child, out);
  }
}

function trimParagraphEdges(textNodes: XmlNode[], stats: DocxStats): void {
  let first = -1;
  let last = -1;

  for (let index = 0; index < textNodes.length; index += 1) {
    if (nodeText(textNodes[index]).length > 0) {
      if (first < 0) first = index;
      last = index;
    }
  }

  if (first < 0) return;

  const firstText = nodeText(textNodes[first]);
  const startTrimmed = firstText.replace(/^ +/, "");
  if (startTrimmed !== firstText) {
    stats.spacesTrimmed += firstText.length - startTrimmed.length;
    setNodeText(textNodes[first], startTrimmed);
    preserveEdgeWhitespace(textNodes[first], startTrimmed);
  }

  const lastText = nodeText(textNodes[last]);
  const endTrimmed = lastText.replace(/ +$/, "");
  if (endTrimmed !== lastText) {
    stats.spacesTrimmed += lastText.length - endTrimmed.length;
    setNodeText(textNodes[last], endTrimmed);
    preserveEdgeWhitespace(textNodes[last], endTrimmed);
  }
}

function processParagraph(
  paragraph: XmlNode,
  inTable: boolean,
  options: DocxOptions,
  stats: DocxStats,
): void {
  const textNodes: XmlNode[] = [];
  collectTextNodes(paragraph, textNodes);

  if (options.collapseSpaces) {
    for (const node of textNodes) collapseSpaces(node, stats);
    collapseSpacesAcrossNodes(textNodes, stats);
  }

  // Table text is only space-collapsed; cells and their layout stay as they are.
  if (options.trimParagraphEdges && !inTable) {
    trimParagraphEdges(textNodes, stats);
  }

  // Removing blank lines in a table cell would change the cell's height.
  if (!inTable) {
    removeBlankLineBreaks(paragraph, options, stats);
  }
}

function visitParagraphs(
  node: XmlNode,
  inTable: boolean,
  options: DocxOptions,
  stats: DocxStats,
): void {
  const tag = tagName(node);
  const nowInTable = inTable || tag === "w:tbl";

  if (tag === "w:p") processParagraph(node, nowInTable, options, stats);

  for (const child of childNodes(node)) {
    visitParagraphs(child, nowInTable, options, stats);
  }
}

function containsBlocker(node: XmlNode): boolean {
  for (const child of childNodes(node)) {
    const tag = tagName(child);
    if (tag && BLOCKER_TAGS.has(tag)) return true;
    if (containsBlocker(child)) return true;
  }
  return false;
}

function paragraphIsEmpty(paragraph: XmlNode): boolean {
  if (containsBlocker(paragraph)) return false;

  const text = childNodes(paragraph)
    .flatMap(function collect(node): string[] {
      const tag = tagName(node);
      if (tag === "w:t") return [nodeText(node)];
      if (tag === "#text") return [];
      return childNodes(node).flatMap(collect);
    })
    .join("")
    .replace(/\u00a0/g, " ")
    .trim();

  return text.length === 0;
}

function isPageBreak(node: XmlNode): boolean {
  return attributes(node)["@_w:type"] === "page";
}

/** A soft line break. Page and column breaks are not blank lines. */
function isLineBreak(node: XmlNode): boolean {
  const tag = tagName(node);
  if (tag === "w:cr") return true;
  if (tag !== "w:br") return false;
  const type = attributes(node)["@_w:type"];
  return type === undefined || type === "textWrapping";
}

interface ParagraphEntry {
  kind: "text" | "break" | "other";
  blank?: boolean;
  node?: XmlNode;
  parent?: XmlNode;
}

function entryHasContent(entry: ParagraphEntry): boolean {
  return entry.kind === "other" || (entry.kind === "text" && !entry.blank);
}

/**
 * Flatten a paragraph into text, line-break, and visible-content entries in
 * document order. Nested paragraphs and tables are processed on their own.
 */
function collectParagraphEntries(node: XmlNode, entries: ParagraphEntry[]): void {
  for (const child of childNodes(node)) {
    const tag = tagName(child);
    if (!tag || tag === "#text" || LINE_BREAK_SKIP_TAGS.has(tag)) continue;

    if (tag === "w:t") {
      entries.push({ kind: "text", blank: nodeText(child).trim().length === 0 });
      continue;
    }

    if (isLineBreak(child)) {
      entries.push({ kind: "break", node: child, parent: node });
      continue;
    }

    if (VISIBLE_CONTENT_TAGS.has(tag)) {
      entries.push({ kind: "other" });
      continue;
    }

    collectParagraphEntries(child, entries);
  }
}

function removeChildNode(parent: XmlNode, child: XmlNode): void {
  const tag = tagName(parent);
  if (!tag) return;
  const children = childNodes(parent);
  const index = children.indexOf(child);
  if (index >= 0) children.splice(index, 1);
}

/**
 * Remove blank lines made of `w:br`/`w:cr` line breaks.
 *
 * Word stores a blank line either as an empty paragraph or as extra line
 * breaks inside a run. The paragraph pass below handles the first form; this
 * handles the second. A single break between two lines is kept, because that
 * is how Word wraps a multi-line address or title. Leading/trailing breaks and
 * runs of breaks beyond the configured blank-line limit are removed.
 */
function removeBlankLineBreaks(
  paragraph: XmlNode,
  options: DocxOptions,
  stats: DocxStats,
): void {
  const entries: ParagraphEntry[] = [];
  collectParagraphEntries(paragraph, entries);

  // Removing every empty paragraph also means no blank lines anywhere.
  const maxBlank = options.removeEmptyParagraphs ? 0 : options.maxConsecutiveBlankLines;

  let index = 0;
  while (index < entries.length) {
    if (entries[index].kind !== "break") {
      index += 1;
      continue;
    }

    const start = index;
    let end = index;
    while (end + 1 < entries.length) {
      const next = entries[end + 1];
      // Whitespace between two breaks is still an empty line.
      if (next.kind === "break" || (next.kind === "text" && next.blank)) {
        end += 1;
        continue;
      }
      break;
    }

    const breaks: ParagraphEntry[] = [];
    for (let cursor = start; cursor <= end; cursor += 1) {
      if (entries[cursor].kind === "break") breaks.push(entries[cursor]);
    }

    const hasContentBefore = entries.slice(0, start).some(entryHasContent);
    const hasContentAfter = entries.slice(end + 1).some(entryHasContent);

    // One break between two lines is a normal line break. Each extra break is
    // a blank line. At a paragraph edge every break is a blank line.
    let allowed = hasContentBefore && hasContentAfter ? maxBlank + 1 : maxBlank;
    if (options.removeTrailingBlankContent && !hasContentAfter) allowed = 0;

    const removeCount = Math.max(0, breaks.length - allowed);
    for (let cursor = breaks.length - 1; cursor >= breaks.length - removeCount; cursor -= 1) {
      const entry = breaks[cursor];
      if (!entry.node || !entry.parent) continue;
      removeChildNode(entry.parent, entry.node);
      stats.blankLinesRemoved += 1;
    }

    index = end + 1;
  }
}

function pageBreakBeforeEnabled(node: XmlNode): boolean {
  const value = attributes(node)["@_w:val"];
  if (value === undefined) return true;
  return !["0", "false", "off"].includes(value.toLowerCase());
}

function removeManualPageBreaks(node: XmlNode, stats: DocxStats): void {
  const children = childNodes(node);

  for (let index = children.length - 1; index >= 0; index -= 1) {
    const child = children[index];
    const tag = tagName(child);

    // Leave tables alone beyond space collapsing.
    if (tag === "w:tbl") continue;

    if (tag === "w:br" && isPageBreak(child)) {
      children.splice(index, 1);
      stats.pageBreaksRemoved += 1;
      continue;
    }

    if (tag === "w:pageBreakBefore" && pageBreakBeforeEnabled(child)) {
      children.splice(index, 1);
      stats.pageBreaksRemoved += 1;
      continue;
    }

    removeManualPageBreaks(child, stats);
  }
}

function bodyHasContent(children: XmlNode[]): boolean {
  return children.some((child) => {
    const tag = tagName(child);
    if (!tag) return false;
    if (tag === "w:p") return !paragraphIsEmpty(child);
    return tag !== "w:sectPr";
  });
}

function removeParagraphsAt(children: XmlNode[], indexes: number[], stats: DocxStats): void {
  for (const index of [...indexes].sort((a, b) => b - a)) {
    children.splice(index, 1);
    stats.emptyParagraphsRemoved += 1;
  }
}

function applyParagraphRemoval(
  children: XmlNode[],
  options: DocxOptions,
  stats: DocxStats,
): void {
  if (options.removeEmptyParagraphs) {
    const indexes: number[] = [];
    children.forEach((child, index) => {
      if (tagName(child) === "w:p" && paragraphIsEmpty(child)) indexes.push(index);
    });
    removeParagraphsAt(children, indexes, stats);
    return;
  }

  // "Limit consecutive blank lines": keep at most N blank paragraphs in a row.
  let run = 0;
  for (let index = 0; index < children.length; index += 1) {
    const child = children[index];
    if (tagName(child) === "w:p" && paragraphIsEmpty(child)) {
      run += 1;
      if (run > options.maxConsecutiveBlankLines) {
        children.splice(index, 1);
        stats.emptyParagraphsRemoved += 1;
        index -= 1;
      }
    } else {
      run = 0;
    }
  }
}

function stripTrailingBlankParagraphs(children: XmlNode[], stats: DocxStats): void {
  let lastContentIndex = -1;

  children.forEach((child, index) => {
    const tag = tagName(child);
    if (tag === "w:sectPr") return;
    if (tag === "w:p" && paragraphIsEmpty(child)) return;
    lastContentIndex = index;
  });

  for (let index = children.length - 1; index > lastContentIndex; index -= 1) {
    const child = children[index];
    if (tagName(child) === "w:p" && paragraphIsEmpty(child)) {
      children.splice(index, 1);
      stats.emptyParagraphsRemoved += 1;
    }
  }
}

function findTag(nodes: XmlNode[], tag: string): XmlNode | null {
  for (const node of nodes) {
    if (tagName(node) === tag) return node;
    const found = findTag(childNodes(node), tag);
    if (found) return found;
  }
  return null;
}

function entryName(entry: JSZip.JSZipObject): string {
  return entry.name.replace(/\\/g, "/");
}

function assertZipSafety(zip: JSZip): void {
  const entries = Object.values(zip.files);

  if (entries.length > LIMITS.maxDocxEntries) {
    throw new CleanError("invalid_file", "This Word document contains too many parts.");
  }

  let uncompressed = 0;
  for (const entry of entries) {
    const internal = (entry as unknown as { _data?: { uncompressedSize?: number } })._data;
    if (typeof internal?.uncompressedSize === "number") {
      uncompressed += internal.uncompressedSize;
    }
  }

  if (uncompressed > LIMITS.maxDocxUncompressedBytes) {
    throw new CleanError("invalid_file", "This Word document is too large when unpacked.");
  }

  for (const entry of entries) {
    const name = entryName(entry);
    if (/(^|\/)vbaProject\.bin$/i.test(name)) {
      throw new CleanError(
        "unsupported_format",
        "Macro-enabled Word documents (.docm) are not supported.",
      );
    }
    if (/^(EncryptionInfo|EncryptedPackage)$/i.test(name)) {
      throw new CleanError(
        "encrypted_file",
        "This Word document is password-protected. Remove the password and try again.",
      );
    }
  }
}

async function assertNotProtected(zip: JSZip): Promise<void> {
  const contentTypes = zip.file("[Content_Types].xml");
  if (contentTypes) {
    const xml = await contentTypes.async("string");
    if (/macroEnabled/i.test(xml)) {
      throw new CleanError(
        "unsupported_format",
        "Macro-enabled Word documents (.docm) are not supported.",
      );
    }
  }

  const settings = zip.file("word/settings.xml");
  if (!settings) return;

  const xml = await settings.async("string");
  const hasPasswordHash = (attrs: string): boolean =>
    /w:(?:hash|salt|algorithmName|cryptAlgorithmSid|spinCount)=/i.test(attrs);

  // `w:writeProtection` without a hash is only "read-only recommended", which
  // does not stop processing. A hash means a real password to modify.
  const writeProtection = /<w:writeProtection\b([^>]*)>/i.exec(xml);
  if (writeProtection && hasPasswordHash(writeProtection[1])) {
    throw new CleanError(
      "encrypted_file",
      "This Word document is password-protected. Remove the password and try again.",
    );
  }

  const protection = /<w:documentProtection\b([^>]*)>/i.exec(xml);
  if (protection) {
    const attrs = protection[1];
    const enforcement = /w:enforcement="([^"]*)"/i.exec(attrs)?.[1]?.toLowerCase();
    const enforced = enforcement === undefined || !["0", "false", "off"].includes(enforcement);
    if (enforced && hasPasswordHash(attrs)) {
      throw new CleanError(
        "encrypted_file",
        "This Word document is password-protected. Remove the password and try again.",
      );
    }
  }
}

export interface DocxCleanResult {
  bytes: Uint8Array;
  report: CleanReport;
}

export async function cleanDocx(
  input: Uint8Array,
  options: DocxOptions,
): Promise<DocxCleanResult> {
  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(input);
  } catch {
    throw new CleanError("invalid_file", "This file is not a valid .docx document.");
  }

  assertZipSafety(zip);
  await assertNotProtected(zip);

  if (!zip.file("[Content_Types].xml") || !zip.file("word/document.xml")) {
    throw new CleanError("invalid_file", "This file is not a valid .docx document.");
  }

  const documentPart = zip.file("word/document.xml");
  if (!documentPart) {
    throw new CleanError("invalid_file", "This file is not a valid .docx document.");
  }

  let xml: string;
  try {
    xml = await documentPart.async("string");
  } catch {
    throw new CleanError("invalid_file", "The document contents could not be read.");
  }

  if (XMLValidator.validate(xml) !== true) {
    throw new CleanError("invalid_file", "The document contents are corrupted.");
  }

  let parsed: XmlNode[];
  try {
    parsed = parser.parse(xml) as XmlNode[];
  } catch {
    throw new CleanError("invalid_file", "The document contents are corrupted.");
  }

  const body = findTag(parsed, "w:body");
  if (!body) {
    throw new CleanError("invalid_file", "This file is not a valid .docx document.");
  }

  const stats: DocxStats = {
    spacesCollapsed: 0,
    spacesTrimmed: 0,
    emptyParagraphsRemoved: 0,
    blankLinesRemoved: 0,
    pageBreaksRemoved: 0,
  };

  visitParagraphs(body, false, options, stats);

  if (options.removeManualPageBreaks) {
    removeManualPageBreaks(body, stats);
  }

  const bodyChildren = childNodes(body);

  // Never reduce a document that has no content at all to zero paragraphs.
  if (bodyHasContent(bodyChildren)) {
    applyParagraphRemoval(bodyChildren, options, stats);
    if (options.removeTrailingBlankContent) {
      stripTrailingBlankParagraphs(bodyChildren, stats);
    }
  }

  const changed =
    stats.spacesCollapsed > 0 ||
    stats.spacesTrimmed > 0 ||
    stats.emptyParagraphsRemoved > 0 ||
    stats.blankLinesRemoved > 0 ||
    stats.pageBreaksRemoved > 0;

  // If nothing changed, hand back the original archive byte-for-byte. Re-zipping
  // an unchanged document can reorder or reformat XML for no benefit.
  if (!changed) {
    return {
      bytes: input,
      report: {
        format: "docx",
        bytesBefore: input.length,
        bytesAfter: input.length,
        pagesBefore: null,
        pagesAfter: null,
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

  let outputXml: string;
  try {
    outputXml = builder.build(parsed);
  } catch {
    throw new CleanError("processing_failed", "The document could not be rebuilt.");
  }

  zip.file("word/document.xml", outputXml);

  let output: Uint8Array;
  try {
    output = await zip.generateAsync({
      type: "uint8array",
      compression: "DEFLATE",
      compressionOptions: { level: 6 },
      mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
  } catch {
    throw new CleanError("processing_failed", "The cleaned document could not be created.");
  }

  return {
    bytes: output,
    report: {
      format: "docx",
      bytesBefore: input.length,
      bytesAfter: output.length,
      pagesBefore: null,
      pagesAfter: null,
      spacesCollapsed: stats.spacesCollapsed,
      spacesTrimmed: stats.spacesTrimmed,
      emptyParagraphsRemoved: stats.emptyParagraphsRemoved,
      blankLinesRemoved: stats.blankLinesRemoved,
      pageBreaksRemoved: stats.pageBreaksRemoved,
      blankPagesRemoved: 0,
      croppedPages: 0,
      analysisSkipped: false,
      changed,
    },
  };
}
