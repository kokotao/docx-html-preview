import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import {
  mountDocxPreview,
  parseDocx,
  renderToHtml,
  type DocxDocumentModel
} from "./index";

const mockDocument: DocxDocumentModel = {
  page: {
    widthPx: 794,
    minHeightPx: 1123,
    marginTopPx: 48,
    marginRightPx: 48,
    marginBottomPx: 48,
    marginLeftPx: 48
  },
  floatingBlocks: [],
  blocks: [
    {
      type: "paragraph",
      id: "p1",
      style: {
        headingLevel: 1
      },
      runs: [
        {
          type: "text",
          id: "t1",
          text: "Hello <DOCX>",
          style: {
            bold: true
          }
        }
      ]
    },
    {
      type: "paragraph",
      id: "p2",
      style: {},
      list: {
        numId: "1",
        level: 0,
        ordered: true,
        format: "decimal"
      },
      runs: [
        {
          type: "text",
          id: "t2",
          text: "First item",
          style: {}
        }
      ]
    }
  ]
};

describe("@tauchun/docx-html-preview", () => {
  it("parses a minimal docx blob into document model", async () => {
    const zip = new JSZip();
    zip.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8"?>
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:body>
          <w:p>
            <w:r>
              <w:t>Hello parser</w:t>
            </w:r>
          </w:p>
        </w:body>
      </w:document>`
    );

    const parsed = await parseDocx(await zip.generateAsync({ type: "blob" }));

    expect(parsed.document.blocks[0]?.type).toBe("paragraph");
    if (parsed.document.blocks[0]?.type === "paragraph") {
      expect(parsed.document.blocks[0].runs[0]).toMatchObject({
        type: "text",
        text: "Hello parser"
      });
    }
    parsed.dispose();
  });

  it("renders document model to escaped html", () => {
    const html = renderToHtml(mockDocument);

    expect(html).toContain("docx-xml-preview");
    expect(html).toContain("&lt;DOCX&gt;");
    expect(html).toContain("docx-xml-list-marker");
  });

  it("mounts preview html into container and clears on destroy", async () => {
    const container = document.createElement("div");

    const mounted = await mountDocxPreview(container, mockDocument);

    expect(container.innerHTML).toContain("Hello");
    mounted.destroy();
    expect(container.innerHTML).toBe("");
  });
});
