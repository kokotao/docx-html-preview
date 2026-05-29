import type {
  DocxBlock,
  DocxDocumentModel,
  DocxFloatingBlock,
  DocxFloatingImageBlock,
  DocxFloatingTextBox,
  DocxHyperlinkNode,
  DocxImageNode,
  DocxInlineNode,
  DocxPageLayout,
  DocxParagraphBlock,
  DocxRunStyle,
  DocxTableBlock,
  DocxTableCell,
  DocxTextNode
} from "./parser";

export type RenderDocxOptions = {
  structuredLayout?: "auto" | "always" | "never";
};

export function renderToHtml(document: DocxDocumentModel, options: RenderDocxOptions = {}) {
  const useStructuredLayout = resolveStructuredLayout(document, options);
  const pageStyle = styleAttr(buildPageStyle(document.page));
  const flowStyle = styleAttr(buildFlowStyle(document.page));

  if (useStructuredLayout) {
    return [
      `<div class="docx-xml-preview">`,
      `<div class="docx-xml-page docx-xml-page-structured"${pageStyle}>`,
      `<div class="docx-xml-flow docx-xml-structured-flow"${flowStyle}>`,
      renderStructuredLayout(document),
      `</div></div></div>`
    ].join("");
  }

  const listState = new Map<string, number[]>();
  return [
    `<div class="docx-xml-preview">`,
    `<div class="docx-xml-page"${pageStyle}>`,
    `<div class="docx-xml-flow"${flowStyle}>`,
    document.blocks.map((block, index) => renderBlock(block, listState, `block-${index}`)).join(""),
    `</div>`,
    `<div class="docx-xml-floating-layer">`,
    document.floatingBlocks.map((block, index) => renderFloatingBlock(block, `floating-${index}`)).join(""),
    `</div></div></div>`
  ].join("");
}

function resolveStructuredLayout(document: DocxDocumentModel, options: RenderDocxOptions) {
  if (options.structuredLayout === "always") {
    return true;
  }
  if (options.structuredLayout === "never") {
    return false;
  }
  return shouldUseStructuredLayout(document);
}

function renderStructuredLayout(document: DocxDocumentModel) {
  const textBlocks = document.floatingBlocks.filter(
    (block): block is DocxFloatingTextBox => block.type === "floating-textbox" && hasMeaningfulText(block.blocks)
  );
  const imageBlocks = document.floatingBlocks.filter(
    (block): block is DocxFloatingImageBlock => block.type === "floating-image"
  );
  const headerImages = imageBlocks.filter((block) => (block.frame.yPx ?? 0) < 260);
  const bodyImages = imageBlocks.filter((block) => !headerImages.includes(block));
  const leadingBlocks = textBlocks.filter((block) => (block.frame.yPx ?? 0) < 260);
  const bodyBlocks = textBlocks.filter((block) => !leadingBlocks.includes(block));
  const listState = new Map<string, number[]>();

  return [
    `<div class="docx-xml-structured-shell">`,
    (leadingBlocks.length || headerImages.length)
      ? [
          `<div class="docx-xml-structured-hero">`,
          `<div class="docx-xml-structured-main">`,
          leadingBlocks.map((block, index) => renderStructuredTextBlock(block, listState, `lead-${index}`)).join(""),
          `</div>`,
          headerImages.length
            ? [
                `<div class="docx-xml-structured-aside">`,
                headerImages.map((block) => renderStructuredImage(block)).join(""),
                `</div>`
              ].join("")
            : "",
          `</div>`
        ].join("")
      : "",
    bodyBlocks.map((block, index) => renderStructuredTextBlock(block, listState, `body-${index}`)).join(""),
    bodyImages.length
      ? [
          `<div class="docx-xml-structured-gallery">`,
          bodyImages.map((block) => renderStructuredImage(block)).join(""),
          `</div>`
        ].join("")
      : "",
    `</div>`
  ].join("");
}

function renderStructuredTextBlock(
  block: DocxFloatingTextBox,
  listState: Map<string, number[]>,
  key: string
) {
  const text = extractBlockText(block.blocks);
  const isSectionTitle = text.length > 0 && text.length <= 18 && block.blocks.length <= 2;
  const className = isSectionTitle ? "docx-xml-structured-section-title" : "docx-xml-structured-section";

  return [
    `<section class="${className}" data-docx-key="${escapeAttribute(key)}">`,
    block.blocks.map((item, index) => renderBlock(item, listState, `${key}-${index}`)).join(""),
    `</section>`
  ].join("");
}

function renderStructuredImage(block: DocxFloatingImageBlock) {
  const image = block.image;
  return [
    `<div class="docx-xml-structured-image-card">`,
    `<img class="docx-xml-image" src="${escapeAttribute(image.src)}" alt="${escapeAttribute(
      image.alt || "docx image"
    )}"${styleAttr({
      width: image.widthPx ? `${image.widthPx}px` : "100%",
      height: image.heightPx ? `${image.heightPx}px` : undefined
    })} />`,
    `</div>`
  ].join("");
}

function renderBlock(block: DocxBlock, listState: Map<string, number[]>, key: string): string {
  if (block.type === "table") {
    return renderTable(block, listState, key);
  }
  return renderParagraph(block, listState, key);
}

function renderParagraph(block: DocxParagraphBlock, listState: Map<string, number[]>, key: string) {
  const headingLevel = Math.min(Math.max(block.style.headingLevel || 0, 0), 6);
  const paragraphStyle = styleAttr(buildParagraphStyle(block));
  const content = [
    block.runs.map((run, index) => renderInline(run, `${block.id}-run-${index}`)).join(""),
    block.runs.some((run) => run.type === "break" && run.kind === "page")
      ? `<div class="docx-xml-page-break">分页</div>`
      : ""
  ].join("");

  if (headingLevel > 0) {
    return `<h${headingLevel} data-docx-key="${escapeAttribute(key)}"${paragraphStyle}>${content}</h${headingLevel}>`;
  }

  if (block.list) {
    return [
      `<div class="docx-xml-list-row" data-docx-key="${escapeAttribute(key)}"${paragraphStyle}>`,
      `<span class="docx-xml-list-marker">${escapeHtml(resolveListMarker(block, listState))}</span>`,
      `<div class="docx-xml-list-content">${content}</div>`,
      `</div>`
    ].join("");
  }

  return `<p data-docx-key="${escapeAttribute(key)}"${paragraphStyle}>${content}</p>`;
}

function renderTable(block: DocxTableBlock, listState: Map<string, number[]>, key: string) {
  return [
    `<div class="docx-xml-table-wrap" data-docx-key="${escapeAttribute(key)}">`,
    `<table class="docx-xml-table"><tbody>`,
    block.rows
      .map(
        (row, rowIndex) =>
          `<tr>${row.cells
            .map((cell, cellIndex) => renderTableCell(cell, listState, `${block.id}-cell-${rowIndex}-${cellIndex}`))
            .join("")}</tr>`
      )
      .join(""),
    `</tbody></table></div>`
  ].join("");
}

function renderTableCell(cell: DocxTableCell, listState: Map<string, number[]>, key: string) {
  const colSpan = cell.colSpan > 1 ? ` colspan="${cell.colSpan}"` : "";
  const rowSpan = cell.rowSpan > 1 ? ` rowspan="${cell.rowSpan}"` : "";

  return [
    `<td${colSpan}${rowSpan} data-docx-key="${escapeAttribute(key)}">`,
    cell.blocks.map((block, index) => renderBlock(block, listState, `${key}-${index}`)).join(""),
    `</td>`
  ].join("");
}

function renderFloatingBlock(block: DocxFloatingBlock, key: string) {
  if (block.type === "floating-image") {
    return renderFloatingImage(block, key);
  }
  return renderFloatingTextBox(block, key);
}

function renderFloatingTextBox(block: DocxFloatingTextBox, key: string) {
  const listState = new Map<string, number[]>();
  return [
    `<div class="docx-xml-floating-box" data-docx-key="${escapeAttribute(key)}"${styleAttr(
      buildFloatingFrameStyle(block)
    )}>`,
    block.blocks.map((item, index) => renderBlock(item, listState, `${block.id}-${index}`)).join(""),
    `</div>`
  ].join("");
}

function renderFloatingImage(block: DocxFloatingImageBlock, key: string) {
  const image = block.image;
  return [
    `<div class="docx-xml-floating-image" data-docx-key="${escapeAttribute(key)}"${styleAttr(
      buildFloatingFrameStyle(block)
    )}>`,
    `<img class="docx-xml-image" src="${escapeAttribute(image.src)}" alt="${escapeAttribute(
      image.alt || "docx image"
    )}"${styleAttr({
      width: image.widthPx ? `${image.widthPx}px` : "100%",
      height: image.heightPx ? `${image.heightPx}px` : undefined
    })} />`,
    `</div>`
  ].join("");
}

function renderInline(node: DocxInlineNode, key: string): string {
  if (node.type === "text") {
    return renderText(node, key);
  }
  if (node.type === "break") {
    return node.kind === "line" ? `<br data-docx-key="${escapeAttribute(key)}" />` : `<span data-docx-key="${escapeAttribute(key)}"></span>`;
  }
  if (node.type === "image") {
    return renderImage(node, key);
  }
  return renderHyperlink(node, key);
}

function renderText(node: DocxTextNode, key: string) {
  return `<span class="docx-xml-text" data-docx-key="${escapeAttribute(key)}"${styleAttr(
    buildRunStyle(node.style)
  )}>${escapeHtml(node.text)}</span>`;
}

function renderImage(node: DocxImageNode, key: string) {
  return `<img class="docx-xml-image" data-docx-key="${escapeAttribute(key)}" src="${escapeAttribute(
    node.src
  )}" alt="${escapeAttribute(node.alt || "docx image")}"${styleAttr({
    width: node.widthPx ? `${node.widthPx}px` : undefined,
    height: node.heightPx ? `${node.heightPx}px` : undefined
  })} />`;
}

function renderHyperlink(node: DocxHyperlinkNode, key: string) {
  return [
    `<a class="docx-xml-link" data-docx-key="${escapeAttribute(key)}" href="${escapeAttribute(
      node.href
    )}" target="_blank" rel="noreferrer">`,
    node.children.map((child, index) => renderInline(child, `${node.id}-${index}`)).join(""),
    `</a>`
  ].join("");
}

function buildParagraphStyle(block: DocxParagraphBlock) {
  const style = block.style;
  const indentLeft = (style.indentLeftPt || 0) - (style.hangingPt || 0);
  return {
    textAlign: style.align,
    marginTop: `${ptToPx(style.beforePt, 0)}px`,
    marginBottom: `${ptToPx(style.afterPt, 16)}px`,
    marginLeft: `${ptToPx(indentLeft, 0)}px`,
    marginRight: `${ptToPx(style.indentRightPt, 0)}px`,
    textIndent: `${ptToPx(style.firstLinePt ? style.firstLinePt - (style.hangingPt || 0) : 0, 0)}px`,
    lineHeight: style.lineHeight
      ? style.lineHeight > 8
        ? `${ptToPx(style.lineHeight, 0)}px`
        : String(style.lineHeight)
      : undefined,
    paddingLeft: block.list ? `${block.list.level * 24}px` : undefined
  };
}

function buildRunStyle(style: DocxRunStyle) {
  return {
    fontWeight: style.bold ? "700" : undefined,
    fontStyle: style.italic ? "italic" : undefined,
    textDecoration: [style.underline ? "underline" : "", style.strike ? "line-through" : ""]
      .filter(Boolean)
      .join(" ") || undefined,
    color: style.color,
    backgroundColor: resolveHighlightColor(style.highlight),
    fontSize: style.fontSizePt ? `${ptToPx(style.fontSizePt, 0)}px` : undefined,
    verticalAlign: style.verticalAlign,
    whiteSpace: "pre-wrap"
  };
}

function buildFloatingFrameStyle(block: DocxFloatingTextBox | DocxFloatingImageBlock) {
  const { frame } = block;
  return {
    position: "absolute",
    left: `${frame.xPx ?? 0}px`,
    top: `${frame.yPx ?? 0}px`,
    width: frame.widthPx ? `${frame.widthPx}px` : undefined,
    minHeight: frame.heightPx ? `${frame.heightPx}px` : undefined,
    zIndex: frame.zIndex ? String(frame.zIndex) : undefined,
    paddingTop: frame.paddingTopPx ? `${frame.paddingTopPx}px` : "0px",
    paddingRight: frame.paddingRightPx ? `${frame.paddingRightPx}px` : "0px",
    paddingBottom: frame.paddingBottomPx ? `${frame.paddingBottomPx}px` : "0px",
    paddingLeft: frame.paddingLeftPx ? `${frame.paddingLeftPx}px` : "0px"
  };
}

function buildPageStyle(layout: DocxPageLayout) {
  return {
    width: `${layout.widthPx}px`,
    minHeight: `${layout.minHeightPx}px`
  };
}

function buildFlowStyle(layout: DocxPageLayout) {
  return {
    position: "relative",
    zIndex: "1",
    paddingTop: `${layout.marginTopPx}px`,
    paddingRight: `${layout.marginRightPx}px`,
    paddingBottom: `${layout.marginBottomPx}px`,
    paddingLeft: `${layout.marginLeftPx}px`
  };
}

function shouldUseStructuredLayout(document: DocxDocumentModel) {
  const floatingCount = document.floatingBlocks.length;
  const paragraphRelativeCount = document.floatingBlocks.filter(
    (block) => block.frame.positionVRelativeTo === "paragraph"
  ).length;
  return floatingCount >= 8 && paragraphRelativeCount >= Math.ceil(floatingCount * 0.6);
}

function hasMeaningfulText(blocks: DocxBlock[]): boolean {
  return extractBlockText(blocks).replace(/\s+/g, "").length > 0;
}

function extractBlockText(blocks: DocxBlock[]): string {
  return blocks
    .map((block) => {
      if (block.type === "paragraph") {
        return block.runs
          .map((run) => {
            if (run.type === "text") {
              return run.text;
            }
            if (run.type === "break") {
              return "\n";
            }
            return "";
          })
          .join("");
      }

      return block.rows
        .map((row) => row.cells.map((cell) => extractBlockText(cell.blocks)).join(" "))
        .join("\n");
    })
    .join("\n")
    .trim();
}

function resolveListMarker(block: DocxParagraphBlock, listState: Map<string, number[]>) {
  if (!block.list) {
    return "";
  }

  if (!block.list.ordered) {
    return "•";
  }

  const counters = listState.get(block.list.numId) || [];
  while (counters.length <= block.list.level) {
    counters.push(0);
  }
  counters[block.list.level] += 1;
  counters.splice(block.list.level + 1);
  listState.set(block.list.numId, counters);
  return formatListCounter(counters[block.list.level], block.list.format);
}

function formatListCounter(value: number, format: string) {
  switch (format) {
    case "lowerLetter":
      return `${toAlphabet(value).toLowerCase()}.`;
    case "upperLetter":
      return `${toAlphabet(value).toUpperCase()}.`;
    case "lowerRoman":
      return `${toRoman(value).toLowerCase()}.`;
    case "upperRoman":
      return `${toRoman(value)}.`;
    default:
      return `${value}.`;
  }
}

function toAlphabet(value: number) {
  let current = value;
  let result = "";
  while (current > 0) {
    current -= 1;
    result = String.fromCharCode(65 + (current % 26)) + result;
    current = Math.floor(current / 26);
  }
  return result || "A";
}

function toRoman(value: number) {
  const symbols: Array<[number, string]> = [
    [1000, "M"],
    [900, "CM"],
    [500, "D"],
    [400, "CD"],
    [100, "C"],
    [90, "XC"],
    [50, "L"],
    [40, "XL"],
    [10, "X"],
    [9, "IX"],
    [5, "V"],
    [4, "IV"],
    [1, "I"]
  ];
  let current = value;
  let result = "";
  for (const [amount, symbol] of symbols) {
    while (current >= amount) {
      result += symbol;
      current -= amount;
    }
  }
  return result || "I";
}

function resolveHighlightColor(color?: string) {
  if (!color) {
    return undefined;
  }
  const palette: Record<string, string> = {
    yellow: "#fff59d",
    green: "#c8e6c9",
    cyan: "#b2ebf2",
    magenta: "#f8bbd0",
    blue: "#bbdefb",
    red: "#ffcdd2",
    darkYellow: "#ffe082",
    darkBlue: "#90caf9",
    darkRed: "#ef9a9a",
    gray: "#e5e7eb"
  };
  return palette[color] || undefined;
}

function ptToPx(value: number | undefined, fallback: number) {
  if (!value) {
    return fallback;
  }
  return Math.round(value * 1.3333);
}

function styleAttr(style: Record<string, string | undefined>) {
  const text = Object.entries(style)
    .filter((entry) => entry[1] !== undefined && entry[1] !== "")
    .map(([key, value]) => `${toKebabCase(key)}:${value}`)
    .join(";");

  return text ? ` style="${escapeAttribute(text)}"` : "";
}

function toKebabCase(value: string) {
  return value.replace(/[A-Z]/g, (matched) => `-${matched.toLowerCase()}`);
}

function escapeHtml(value: string) {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function escapeAttribute(value: string) {
  return escapeHtml(value);
}
