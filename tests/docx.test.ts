import { describe, expect, it } from "vitest";
import JSZip from "jszip";
import { XMLValidator } from "fast-xml-parser";
import { cleanDocx } from "@/lib/engine/docx";
import { CleanError, DEFAULT_DOCX_OPTIONS } from "@/lib/engine/types";
import { fixture, makeDocx, readDocxPart } from "./helpers";

const BASE = DEFAULT_DOCX_OPTIONS;

async function cleanFixture(name: string, options = BASE) {
  return cleanDocx(await fixture(name), options);
}

function emptyParagraphCount(xml: string): number {
  return (xml.match(/<w:p\/>/g) ?? []).length;
}

describe("DOCX engine: spaces", () => {
  it("collapses repeated spaces and trims paragraph edges", async () => {
    const result = await cleanFixture("double-spaces.docx");
    const xml = await readDocxPart(result.bytes, "word/document.xml");

    expect(result.report.spacesCollapsed).toBeGreaterThan(0);
    expect(result.report.spacesTrimmed).toBeGreaterThan(0);
    expect(result.report.changed).toBe(true);
    expect(xml).toContain("The quick brown fox.");
    expect(xml).toContain("Leading and trailing spaces.");
    expect(xml).toContain("One space stays.");
    expect(XMLValidator.validate(xml)).toBe(true);
  });

  it("collapses spaces split across Word runs", async () => {
    const input = await makeDocx(
      '<w:p><w:r><w:t xml:space="preserve">Hello </w:t></w:r>' +
        '<w:r><w:t xml:space="preserve"> world</w:t></w:r></w:p>',
    );

    const result = await cleanDocx(input, BASE);
    const xml = await readDocxPart(result.bytes, "word/document.xml");
    const text = [...xml.matchAll(/<w:t[^>]*>([\s\S]*?)<\/w:t>/g)]
      .map((match) => match[1])
      .join("");

    expect(result.report.spacesCollapsed).toBe(1);
    expect(text).toContain("Hello world");
    expect(text).not.toContain("Hello  world");
  });

  it("can leave spaces alone when both space options are off", async () => {
    const result = await cleanFixture("double-spaces.docx", {
      ...BASE,
      collapseSpaces: false,
      trimParagraphEdges: false,
    });
    const xml = await readDocxPart(result.bytes, "word/document.xml");

    expect(result.report.spacesCollapsed).toBe(0);
    expect(result.report.spacesTrimmed).toBe(0);
    expect(xml).toContain("The  quick   brown    fox.");
  });
});

describe("DOCX engine: blank lines", () => {
  it("removes leading, trailing, and repeated line breaks inside a paragraph", async () => {
    const input = await makeDocx(
      [
        "<w:p><w:r>",
        "<w:br/>",
        "<w:t>Gi</w:t><w:br/>",
        "<w:t>an</w:t><w:br/><w:br/><w:br/>",
        "<w:t>Hello</w:t><w:br/><w:br/><w:br/><w:br/>",
        "</w:r></w:p>",
        "<w:sectPr/>",
      ].join(""),
    );

    const result = await cleanDocx(input, BASE);
    const xml = await readDocxPart(result.bytes, "word/document.xml");

    // One leading, two of the three middle, and all four trailing breaks go.
    expect(result.report.blankLinesRemoved).toBe(7);
    expect(result.report.changed).toBe(true);
    expect((xml.match(/<w:br\/>/g) ?? []).length).toBe(2);
    expect(xml).toContain("Gi");
    expect(xml).toContain("an");
    expect(xml).toContain("Hello");
    expect(XMLValidator.validate(xml)).toBe(true);
  });

  it("keeps a single line break between two lines of text", async () => {
    const input = await makeDocx(
      '<w:p><w:r><w:t>Line one</w:t><w:br/><w:t>Line two</w:t></w:r></w:p><w:sectPr/>',
    );

    const result = await cleanDocx(input, BASE);

    expect(result.report.blankLinesRemoved).toBe(0);
    expect(result.report.changed).toBe(false);
    expect(Buffer.from(result.bytes).equals(Buffer.from(input))).toBe(true);
  });

  it("honours the blank-line limit when empty paragraph removal is off", async () => {
    const input = await makeDocx(
      [
        "<w:p><w:r>",
        "<w:t>First</w:t><w:br/><w:br/><w:br/>",
        "<w:t>Second</w:t><w:br/><w:br/><w:br/>",
        "</w:r></w:p>",
        "<w:sectPr/>",
      ].join(""),
    );

    const result = await cleanDocx(input, {
      ...BASE,
      removeEmptyParagraphs: false,
      removeTrailingBlankContent: false,
      maxConsecutiveBlankLines: 1,
    });
    const xml = await readDocxPart(result.bytes, "word/document.xml");

    // Keep two middle breaks (one blank line) and one trailing break.
    expect(result.report.blankLinesRemoved).toBe(3);
    expect((xml.match(/<w:br\/>/g) ?? []).length).toBe(3);
  });

  it("removes a paragraph that only contains line breaks", async () => {
    const input = await makeDocx(
      '<w:p><w:r><w:br/><w:br/><w:br/></w:r></w:p><w:p><w:r><w:t>Body</w:t></w:r></w:p><w:sectPr/>',
    );

    const result = await cleanDocx(input, BASE);
    const xml = await readDocxPart(result.bytes, "word/document.xml");

    expect(result.report.blankLinesRemoved).toBe(3);
    expect(result.report.emptyParagraphsRemoved).toBe(1);
    expect(xml).toContain("Body");
    expect((xml.match(/<w:p\/>/g) ?? []).length).toBe(0);
  });

  it("leaves line breaks in table cells alone", async () => {
    const input = await makeDocx(
      [
        "<w:tbl><w:tr><w:tc><w:p><w:r>",
        "<w:t>Cell</w:t><w:br/><w:br/><w:br/>",
        "</w:r></w:p></w:tc></w:tr></w:tbl>",
        "<w:p><w:r><w:t>Body</w:t></w:r></w:p>",
        "<w:sectPr/>",
      ].join(""),
    );

    const result = await cleanDocx(input, BASE);

    expect(result.report.blankLinesRemoved).toBe(0);
    expect(result.report.changed).toBe(false);
    expect(Buffer.from(result.bytes).equals(Buffer.from(input))).toBe(true);
  });
});

describe("DOCX engine: empty paragraphs", () => {
  it("removes every empty paragraph by default", async () => {
    const result = await cleanFixture("blank-paragraphs.docx");
    const xml = await readDocxPart(result.bytes, "word/document.xml");

    expect(result.report.emptyParagraphsRemoved).toBe(4);
    expect(emptyParagraphCount(xml)).toBe(0);
    expect(xml).toContain("First");
    expect(xml).toContain("Second");
    expect(xml).toContain("Third");
  });

  it("keeps at most one blank paragraph in a row when the limit is 1", async () => {
    const result = await cleanFixture("blank-paragraphs.docx", {
      ...BASE,
      removeEmptyParagraphs: false,
      maxConsecutiveBlankLines: 1,
    });
    const xml = await readDocxPart(result.bytes, "word/document.xml");

    expect(result.report.emptyParagraphsRemoved).toBe(2);
    expect(emptyParagraphCount(xml)).toBe(2);
  });

  it("keeps at most two blank paragraphs in a row when the limit is 2", async () => {
    const result = await cleanFixture("blank-paragraphs.docx", {
      ...BASE,
      removeEmptyParagraphs: false,
      maxConsecutiveBlankLines: 2,
    });

    expect(result.report.emptyParagraphsRemoved).toBe(1);
  });
});

describe("DOCX engine: page breaks", () => {
  it("leaves manual page breaks alone by default", async () => {
    const result = await cleanFixture("page-break.docx");
    const xml = await readDocxPart(result.bytes, "word/document.xml");

    expect(result.report.pageBreaksRemoved).toBe(0);
    expect(xml).toContain('w:type="page"');
    expect(xml).toContain("w:pageBreakBefore");
  });

  it("removes manual page breaks and page-break-before when asked", async () => {
    const result = await cleanFixture("page-break.docx", {
      ...BASE,
      removeManualPageBreaks: true,
    });
    const xml = await readDocxPart(result.bytes, "word/document.xml");

    expect(result.report.pageBreaksRemoved).toBe(2);
    expect(xml).not.toContain('w:type="page"');
    expect(xml).not.toContain("w:pageBreakBefore");
    expect(xml).toContain("Heading");
  });
});

describe("DOCX engine: trailing blank content", () => {
  it("strips empty paragraphs at the end of the body", async () => {
    const result = await cleanFixture("trailing-blank.docx");
    const xml = await readDocxPart(result.bytes, "word/document.xml");

    expect(result.report.emptyParagraphsRemoved).toBe(3);
    expect(emptyParagraphCount(xml)).toBe(0);
    expect(xml).toContain("Last real paragraph");
    expect(xml).toContain("w:sectPr");
  });

  it("keeps the configured number of trailing blanks when removal is off", async () => {
    const result = await cleanFixture("trailing-blank.docx", {
      ...BASE,
      removeEmptyParagraphs: false,
      removeTrailingBlankContent: false,
      maxConsecutiveBlankLines: 2,
    });
    const xml = await readDocxPart(result.bytes, "word/document.xml");

    expect(result.report.emptyParagraphsRemoved).toBe(1);
    expect(emptyParagraphCount(xml)).toBe(2);
  });

  it("can remove trailing blanks without removing other empty paragraphs", async () => {
    const input = await makeDocx(
      [
        "<w:p/>",
        '<w:p><w:r><w:t>Body</w:t></w:r></w:p>',
        "<w:p/>",
        "<w:p/>",
        "<w:sectPr/>",
      ].join(""),
    );

    const result = await cleanDocx(input, {
      ...BASE,
      removeEmptyParagraphs: false,
      removeTrailingBlankContent: true,
      maxConsecutiveBlankLines: 2,
    });
    const xml = await readDocxPart(result.bytes, "word/document.xml");

    // The leading blank stays; the two trailing blanks are stripped.
    expect(result.report.emptyParagraphsRemoved).toBe(2);
    expect(emptyParagraphCount(xml)).toBe(1);
  });
});

describe("DOCX engine: safety", () => {
  it("preserves drawings, tables, section breaks, and table cell text", async () => {
    const result = await cleanFixture("images-tables.docx");
    const xml = await readDocxPart(result.bytes, "word/document.xml");

    expect(xml).toContain("w:drawing");
    expect(xml).toContain("w:tbl");
    expect(xml).toContain("w:sectPr");
    expect(xml).toContain("Cell one");
    expect(xml).toContain("After media");
    expect(result.report.emptyParagraphsRemoved).toBe(0);

    const inputZip = await JSZip.loadAsync(await fixture("images-tables.docx"));
    const outputZip = await JSZip.loadAsync(result.bytes);
    const inputImage = await inputZip.file("word/media/image1.png")!.async("uint8array");
    const outputImage = await outputZip.file("word/media/image1.png")!.async("uint8array");
    const inputRels = await inputZip.file("word/_rels/document.xml.rels")!.async("string");
    const outputRels = await outputZip.file("word/_rels/document.xml.rels")!.async("string");

    expect(Buffer.from(outputImage).equals(Buffer.from(inputImage))).toBe(true);
    expect(outputRels).toBe(inputRels);
  });

  it("does not strip a document that has no content left", async () => {
    const input = await makeDocx("<w:p/><w:p/><w:sectPr/>");
    const result = await cleanDocx(input, BASE);

    expect(result.report.emptyParagraphsRemoved).toBe(0);
    expect(result.report.changed).toBe(false);
    expect(Buffer.from(result.bytes).equals(Buffer.from(input))).toBe(true);
  });

  it("returns the original archive byte-for-byte when nothing changed", async () => {
    const input = await fixture("double-spaces.docx");
    const result = await cleanDocx(input, {
      ...BASE,
      collapseSpaces: false,
      trimParagraphEdges: false,
      removeEmptyParagraphs: false,
      removeTrailingBlankContent: false,
      removeManualPageBreaks: false,
      maxConsecutiveBlankLines: 2,
    });

    expect(result.report.changed).toBe(false);
    expect(result.report.bytesAfter).toBe(input.length);
    expect(Buffer.from(result.bytes).equals(Buffer.from(input))).toBe(true);
  });
});

describe("DOCX engine: rejection", () => {
  it("rejects a file that is not a zip", async () => {
    await expect(cleanDocx(new TextEncoder().encode("not a docx"), BASE)).rejects.toMatchObject({
      code: "invalid_file",
    });
  });

  it("rejects macro-enabled documents", async () => {
    const input = await makeDocx('<w:p><w:r><w:t>Hello</w:t></w:r></w:p>', {
      "word/vbaProject.bin": "macro",
    });

    await expect(cleanDocx(input, BASE)).rejects.toMatchObject({
      code: "unsupported_format",
    });
  });

  it("rejects encrypted OOXML containers", async () => {
    const input = await makeDocx('<w:p><w:r><w:t>Hello</w:t></w:r></w:p>', {
      EncryptionInfo: "encrypted",
    });

    await expect(cleanDocx(input, BASE)).rejects.toMatchObject({ code: "encrypted_file" });
  });

  it("rejects a document with a modify password", async () => {
    const input = await makeDocx('<w:p><w:r><w:t>Hello</w:t></w:r></w:p>', {
      "word/settings.xml":
        '<w:settings><w:writeProtection w:algorithmName="SHA-512" w:hash="abc" w:salt="def"/></w:settings>',
    });

    await expect(cleanDocx(input, BASE)).rejects.toMatchObject({ code: "encrypted_file" });
  });

  it("allows read-only recommended documents without a password", async () => {
    const input = await makeDocx('<w:p><w:r><w:t>Hello</w:t></w:r></w:p>', {
      "word/settings.xml": '<w:settings><w:writeProtection w:recommended="1"/></w:settings>',
    });

    const result = await cleanDocx(input, BASE);
    expect(result.report.format).toBe("docx");
  });

  it("rejects archives with too many entries", async () => {
    const extraParts: Record<string, string> = {};
    for (let index = 0; index < 2001; index += 1) {
      extraParts[`word/extra-${index}.xml`] = "<x/>";
    }
    const input = await makeDocx('<w:p><w:r><w:t>Hello</w:t></w:r></w:p>', extraParts);

    await expect(cleanDocx(input, BASE)).rejects.toMatchObject({ code: "invalid_file" });
  });

  it("throws CleanError instances with user-safe messages", async () => {
    try {
      await cleanDocx(new TextEncoder().encode("not a docx"), BASE);
      expect.unreachable("should have thrown");
    } catch (error) {
      expect(error).toBeInstanceOf(CleanError);
      expect((error as CleanError).status).toBe(400);
      expect((error as CleanError).message.length).toBeGreaterThan(0);
    }
  });
});
