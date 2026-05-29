import JSZip from "jszip";

export type DocxPreviewBundle = {
  document: DocxDocumentModel;
  objectUrls: string[];
};

export type DocxDocumentModel = {
  blocks: DocxBlock[];
  floatingBlocks: DocxFloatingBlock[];
  page: DocxPageLayout;
};

export type DocxPageLayout = {
  widthPx: number;
  minHeightPx: number;
  marginTopPx: number;
  marginRightPx: number;
  marginBottomPx: number;
  marginLeftPx: number;
};

export type DocxBlock = DocxParagraphBlock | DocxTableBlock;

export type DocxParagraphBlock = {
  type: "paragraph";
  id: string;
  style: DocxParagraphStyle;
  list?: DocxListInfo;
  runs: DocxInlineNode[];
};

export type DocxTableBlock = {
  type: "table";
  id: string;
  rows: DocxTableRow[];
};

export type DocxTableRow = {
  cells: DocxTableCell[];
};

export type DocxTableCell = {
  colSpan: number;
  rowSpan: number;
  blocks: DocxBlock[];
};

export type DocxFloatingBlock = DocxFloatingTextBox | DocxFloatingImageBlock;

export type DocxFloatingTextBox = {
  type: "floating-textbox";
  id: string;
  frame: DocxFloatingFrame;
  blocks: DocxBlock[];
};

export type DocxFloatingImageBlock = {
  type: "floating-image";
  id: string;
  frame: DocxFloatingFrame;
  image: DocxImageNode;
};

export type DocxFloatingFrame = {
  xPx?: number;
  yPx?: number;
  widthPx?: number;
  heightPx?: number;
  zIndex?: number;
  positionHRelativeTo?: string;
  positionVRelativeTo?: string;
  sourceParagraphIndex?: number;
  paddingTopPx?: number;
  paddingRightPx?: number;
  paddingBottomPx?: number;
  paddingLeftPx?: number;
};

export type DocxInlineNode = DocxTextNode | DocxBreakNode | DocxImageNode | DocxHyperlinkNode;

export type DocxTextNode = {
  type: "text";
  id: string;
  text: string;
  style: DocxRunStyle;
};

export type DocxBreakNode = {
  type: "break";
  id: string;
  kind: "line" | "page";
};

export type DocxImageNode = {
  type: "image";
  id: string;
  src: string;
  alt: string;
  widthPx?: number;
  heightPx?: number;
};

export type DocxHyperlinkNode = {
  type: "hyperlink";
  id: string;
  href: string;
  children: DocxInlineNode[];
};

export type DocxParagraphStyle = {
  headingLevel?: number;
  align?: "left" | "center" | "right" | "justify";
  beforePt?: number;
  afterPt?: number;
  lineHeight?: number;
  indentLeftPt?: number;
  indentRightPt?: number;
  firstLinePt?: number;
  hangingPt?: number;
  pageBreakBefore?: boolean;
};

export type DocxRunStyle = {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  highlight?: string;
  fontSizePt?: number;
  verticalAlign?: "superscript" | "subscript";
};

export type DocxListInfo = {
  numId: string;
  level: number;
  ordered: boolean;
  format: string;
};

type XmlDoc = Document;

type NumberingLevel = {
  format: string;
};

type ParseContext = {
  zip: JSZip;
  objectUrls: string[];
  relationships: Map<string, string>;
  numbering: Map<string, Map<number, NumberingLevel>>;
  styles: DocxStyles;
  blockCounter: number;
  inlineCounter: number;
  currentParagraphIndex: number;
  floatingBlocks: DocxFloatingBlock[];
};

type StyleRecord = {
  type: string;
  basedOn?: string;
  name?: string;
  paragraphStyle: DocxParagraphStyle;
  runStyle: DocxRunStyle;
};

type DocxStyles = {
  defaultParagraph: DocxParagraphStyle;
  defaultRun: DocxRunStyle;
  stylesById: Map<string, StyleRecord>;
};

export async function parseDocxToDocumentModel(file: File): Promise<DocxPreviewBundle> {
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  const objectUrls: string[] = [];
  const relationships = await parseRelationships(zip, "word/_rels/document.xml.rels", "word/document.xml");
  const numbering = await parseNumbering(zip);
  const styles = await parseStyles(zip);
  const documentXml = await readZipText(zip, "word/document.xml");

  if (!documentXml) {
    throw new Error("未找到 word/document.xml");
  }

  const documentDoc = parseXml(documentXml);
  const body = firstChildByName(documentDoc.documentElement, "body");
  if (!body) {
    throw new Error("DOCX 文档内容为空");
  }

  const context: ParseContext = {
    zip,
    objectUrls,
    relationships,
    numbering,
    styles,
    blockCounter: 0,
    inlineCounter: 0,
    currentParagraphIndex: -1,
    floatingBlocks: []
  };

  const blocks = await parseBlockChildren(body, context);
  return {
    document: {
      blocks,
      floatingBlocks: sortFloatingBlocks(context.floatingBlocks),
      page: parsePageLayout(body)
    },
    objectUrls
  };
}

async function parseBlockChildren(parent: Element, context: ParseContext): Promise<DocxBlock[]> {
  const blocks: DocxBlock[] = [];
  let paragraphIndex = 0;
  for (const child of elementChildren(parent)) {
    if (child.localName === "p") {
      context.currentParagraphIndex = paragraphIndex;
      const paragraph = await parseParagraph(child, context);
      if (shouldKeepParagraph(paragraph)) {
        blocks.push(paragraph);
      }
      paragraphIndex += 1;
      continue;
    }
    if (child.localName === "tbl") {
      blocks.push(await parseTable(child, context));
    }
  }
  return blocks;
}

async function parseParagraph(node: Element, context: ParseContext): Promise<DocxParagraphBlock> {
  const pPr = firstChildByName(node, "pPr");
  const styleId = attrVal(firstChildByName(pPr, "pStyle"), "val");
  const baseParagraphStyle = resolveParagraphStyle(context.styles, styleId);
  const paragraphStyle = mergeParagraphStyle(baseParagraphStyle, parseParagraphProperties(pPr));
  const paragraphRunStyle = mergeRunStyle(
    resolveInheritedRunStyle(context.styles, styleId || "", "paragraph"),
    parseRunProperties(firstChildByName(pPr, "rPr"))
  );
  const runs: DocxInlineNode[] = [];

  for (const child of elementChildren(node)) {
    if (child.localName === "r") {
      runs.push(...(await parseRun(child, context, styleId, paragraphRunStyle)));
      continue;
    }
    if (child.localName === "hyperlink") {
      runs.push(await parseHyperlink(child, context, styleId, paragraphRunStyle));
    }
  }

  if (!runs.length) {
    runs.push({
      type: "text",
      id: nextInlineId(context),
      text: "",
      style: {}
    });
  }

  return {
    type: "paragraph",
    id: nextBlockId(context),
    style: paragraphStyle,
    list: resolveListInfo(pPr, context),
    runs
  };
}

async function parseTable(node: Element, context: ParseContext): Promise<DocxTableBlock> {
  const rows: DocxTableRow[] = [];
  for (const rowNode of childrenByName(node, "tr")) {
    const cells: DocxTableCell[] = [];
    for (const cellNode of childrenByName(rowNode, "tc")) {
      const tcPr = firstChildByName(cellNode, "tcPr");
      const gridSpan = Number(attrVal(firstChildByName(tcPr, "gridSpan"), "val") || 1);
      const rowSpan = firstChildByName(tcPr, "vMerge") ? 1 : 1;
      cells.push({
        colSpan: gridSpan,
        rowSpan,
        blocks: await parseBlockChildren(cellNode, context)
      });
    }
    rows.push({ cells });
  }
  return {
    type: "table",
    id: nextBlockId(context),
    rows
  };
}

async function parseRun(
  node: Element,
  context: ParseContext,
  paragraphStyleId?: string,
  paragraphRunStyle: DocxRunStyle = {}
): Promise<DocxInlineNode[]> {
  const rPr = firstChildByName(node, "rPr");
  const runStyleId = attrVal(firstChildByName(rPr, "rStyle"), "val");
  const style = mergeRunStyle(
    paragraphRunStyle,
    resolveRunStyle(context.styles, paragraphStyleId, runStyleId, rPr)
  );
  return parseInlineContainer(node, context, style, paragraphStyleId);
}

async function parseVisualNode(node: Element, context: ParseContext): Promise<DocxInlineNode[]> {
  const inlineNodes: DocxInlineNode[] = [];
  const frame = parseFloatingFrame(node, context);
  const textbox = await parseFloatingTextBox(node, context, frame);
  if (textbox) {
    context.floatingBlocks.push(textbox);
  }

  const image = await parseImage(node, context);
  if (!image) {
    return inlineNodes;
  }

  if (isFloatingVisual(node, frame)) {
    context.floatingBlocks.push({
      type: "floating-image",
      id: nextBlockId(context),
      frame,
      image
    });
    return inlineNodes;
  }

  inlineNodes.push(image);
  return inlineNodes;
}

async function parseFloatingTextBox(
  node: Element,
  context: ParseContext,
  frame: DocxFloatingFrame
): Promise<DocxFloatingTextBox | null> {
  const txbxContent = firstDescendantByName(node, "txbxContent");
  if (!txbxContent) {
    return null;
  }

  const blocks = await parseBlockChildren(txbxContent, context);
  if (!blocks.length) {
    return null;
  }

  const bodyPr = firstDescendantByName(node, "bodyPr");
  const mergedFrame = {
    ...frame,
    paddingTopPx: mergeNumberish(frame.paddingTopPx, emuToPx(Number(attrVal(bodyPr, "tIns") || 0))),
    paddingRightPx: mergeNumberish(frame.paddingRightPx, emuToPx(Number(attrVal(bodyPr, "rIns") || 0))),
    paddingBottomPx: mergeNumberish(frame.paddingBottomPx, emuToPx(Number(attrVal(bodyPr, "bIns") || 0))),
    paddingLeftPx: mergeNumberish(frame.paddingLeftPx, emuToPx(Number(attrVal(bodyPr, "lIns") || 0)))
  };

  return {
    type: "floating-textbox",
    id: nextBlockId(context),
    frame: mergedFrame,
    blocks
  };
}

async function parseHyperlink(
  node: Element,
  context: ParseContext,
  paragraphStyleId?: string,
  paragraphRunStyle: DocxRunStyle = {}
): Promise<DocxHyperlinkNode> {
  const relationshipId = attrVal(node, "id");
  const anchor = attrVal(node, "anchor");
  const href =
    (relationshipId ? context.relationships.get(relationshipId) : null) ||
    (anchor ? `#${anchor}` : "#");
  const children: DocxInlineNode[] = [];

  for (const child of childrenByName(node, "r")) {
    children.push(...(await parseRun(child, context, paragraphStyleId, paragraphRunStyle)));
  }

  return {
    type: "hyperlink",
    id: nextInlineId(context),
    href,
    children
  };
}

async function parseImage(node: Element, context: ParseContext): Promise<DocxImageNode | null> {
  const blip = firstDescendantByName(node, "blip");
  const imageData = firstDescendantByName(node, "imagedata");
  const imageRelId =
    attrVal(blip, "embed") ||
    attrVal(blip, "link") ||
    attrVal(imageData, "id") ||
    attrVal(imageData, "relid");
  const target = imageRelId ? context.relationships.get(imageRelId) || null : null;
  if (!target) {
    return null;
  }

  const zipFile = context.zip.file(target);
  if (!zipFile) {
    return null;
  }

  const blob = await zipFile.async("blob");
  const src = URL.createObjectURL(blob);
  context.objectUrls.push(src);

  const drawingExtent = firstDescendantByName(node, "extent");
  const shape = firstDescendantByName(node, "shape");
  const styleText = shape?.getAttribute("style") || "";
  return {
    type: "image",
    id: nextInlineId(context),
    src,
    alt:
      attrVal(firstDescendantByName(node, "docPr"), "descr") ||
      attrVal(firstDescendantByName(node, "docPr"), "name") ||
      attrVal(shape, "id") ||
      "",
    widthPx: drawingExtent ? emuToPx(Number(attrVal(drawingExtent, "cx") || 0)) : parseMeasure(styleText, "width"),
    heightPx: drawingExtent ? emuToPx(Number(attrVal(drawingExtent, "cy") || 0)) : parseMeasure(styleText, "height")
  };
}

function parseFloatingFrame(node: Element, context: ParseContext): DocxFloatingFrame {
  const anchor = firstDescendantByName(node, "anchor");
  const extent = firstDescendantByName(node, "extent");
  const positionH = firstDescendantByName(node, "positionH");
  const positionV = firstDescendantByName(node, "positionV");
  const shape = firstDescendantByName(node, "shape");
  const styleText = shape?.getAttribute("style") || "";
  const anchorX = emuToPx(Number(textContentOf(firstChildByName(positionH, "posOffset")) || 0));
  const anchorY = emuToPx(Number(textContentOf(firstChildByName(positionV, "posOffset")) || 0));
  const styleX = parseMeasure(styleText, "margin-left") ?? parseMeasure(styleText, "left");
  const styleY = parseMeasure(styleText, "margin-top") ?? parseMeasure(styleText, "top");
  const widthPx = extent ? emuToPx(Number(attrVal(extent, "cx") || 0)) : parseMeasure(styleText, "width");
  const heightPx = extent ? emuToPx(Number(attrVal(extent, "cy") || 0)) : parseMeasure(styleText, "height");
  const zIndex = parseRawNumberish(styleText, "z-index") || Number(attrVal(anchor, "relativeHeight") || 0) || undefined;

  return {
    xPx: mergeNumberish(anchorX, styleX),
    yPx: mergeNumberish(anchorY, styleY),
    widthPx,
    heightPx,
    zIndex,
    positionHRelativeTo: attrVal(positionH, "relativeFrom") || undefined,
    positionVRelativeTo: attrVal(positionV, "relativeFrom") || undefined,
    sourceParagraphIndex: context.currentParagraphIndex
  };
}

async function parseInlineContainer(
  node: Element,
  context: ParseContext,
  style: DocxRunStyle,
  paragraphStyleId?: string
): Promise<DocxInlineNode[]> {
  const nodes: DocxInlineNode[] = [];

  for (const child of elementChildren(node)) {
    if (child.localName === "t" || child.localName === "delText" || child.localName === "instrText") {
      nodes.push({
        type: "text",
        id: nextInlineId(context),
        text: child.textContent || "",
        style
      });
      continue;
    }
    if (child.localName === "tab") {
      nodes.push({
        type: "text",
        id: nextInlineId(context),
        text: "\t",
        style
      });
      continue;
    }
    if (child.localName === "noBreakHyphen") {
      nodes.push({
        type: "text",
        id: nextInlineId(context),
        text: "-",
        style
      });
      continue;
    }
    if (child.localName === "br" || child.localName === "cr" || child.localName === "lastRenderedPageBreak") {
      nodes.push({
        type: "break",
        id: nextInlineId(context),
        kind:
          child.localName === "lastRenderedPageBreak" || attrVal(child, "type") === "page" ? "page" : "line"
      });
      continue;
    }
    if (child.localName === "drawing" || child.localName === "pict" || child.localName === "object") {
      nodes.push(...(await parseVisualNode(child, context)));
      continue;
    }
    if (child.localName === "AlternateContent") {
      nodes.push(...(await parseAlternateContent(child, context, style, paragraphStyleId)));
      continue;
    }
    if (child.localName === "sym") {
      const symbol = decodeWordSymbol(attrVal(child, "char"));
      if (symbol) {
        nodes.push({
          type: "text",
          id: nextInlineId(context),
          text: symbol,
          style
        });
      }
    }
  }

  return nodes;
}

async function parseAlternateContent(
  node: Element,
  context: ParseContext,
  style: DocxRunStyle,
  paragraphStyleId?: string
) {
  const selected = firstChildByName(node, "Choice") || firstChildByName(node, "Fallback");
  if (!selected) {
    return [] as DocxInlineNode[];
  }
  return parseInlineContainer(selected, context, style, paragraphStyleId);
}

function isFloatingVisual(node: Element, frame: DocxFloatingFrame) {
  if (firstDescendantByName(node, "anchor")) {
    return true;
  }
  if (firstDescendantByName(node, "textbox") || firstDescendantByName(node, "txbx")) {
    return true;
  }
  return frame.xPx !== undefined || frame.yPx !== undefined;
}

function shouldKeepParagraph(block: DocxParagraphBlock) {
  if (block.list) {
    return true;
  }
  if (block.style.headingLevel || block.style.pageBreakBefore) {
    return true;
  }
  const text = block.runs
    .filter((run) => run.type === "text")
    .map((run) => run.text)
    .join("")
    .replace(/\s+/g, "");
  const hasOtherInline = block.runs.some((run) => run.type !== "text");
  return Boolean(text || hasOtherInline);
}

function parsePageLayout(body: Element): DocxPageLayout {
  const sectPr = firstDescendantByName(body, "sectPr");
  const pgSz = firstChildByName(sectPr, "pgSz");
  const pgMar = firstChildByName(sectPr, "pgMar");
  const widthPx = twipToPx(Number(attrVal(pgSz, "w") || 11906)) || 794;
  const minHeightPx = twipToPx(Number(attrVal(pgSz, "h") || 16838)) || 1123;

  return {
    widthPx,
    minHeightPx,
    marginTopPx: twipToPx(Number(attrVal(pgMar, "top") || 720)) || 48,
    marginRightPx: twipToPx(Number(attrVal(pgMar, "right") || 720)) || 48,
    marginBottomPx: twipToPx(Number(attrVal(pgMar, "bottom") || 720)) || 48,
    marginLeftPx: twipToPx(Number(attrVal(pgMar, "left") || 720)) || 48
  };
}

function sortFloatingBlocks(blocks: DocxFloatingBlock[]) {
  const normalizedBlocks = normalizeFloatingBlockFrames(blocks);
  return [...normalizedBlocks].sort((left, right) => {
    const leftZ = left.frame.zIndex || 0;
    const rightZ = right.frame.zIndex || 0;
    if (leftZ !== rightZ) {
      return leftZ - rightZ;
    }
    const topDiff = (left.frame.yPx || 0) - (right.frame.yPx || 0);
    if (topDiff !== 0) {
      return topDiff;
    }
    return (left.frame.xPx || 0) - (right.frame.xPx || 0);
  });
}

function normalizeFloatingBlockFrames(blocks: DocxFloatingBlock[]) {
  const normalized = blocks.map((block) => ({
    ...block,
    frame: { ...block.frame }
  }));

  const paragraphRelativeGroups = new Map<number, DocxFloatingBlock[]>();
  for (const block of normalized) {
    if (block.frame.positionVRelativeTo !== "paragraph") {
      continue;
    }
    const key = block.frame.sourceParagraphIndex ?? -1;
    const group = paragraphRelativeGroups.get(key) || [];
    group.push(block);
    paragraphRelativeGroups.set(key, group);
  }

  const absoluteParagraphGroups = new Set<number>();
  for (const [paragraphIndex, group] of paragraphRelativeGroups.entries()) {
    if (group.length < 2) {
      continue;
    }
    const yValues = group.map((item) => item.frame.yPx ?? 0);
    const spread = Math.max(...yValues) - Math.min(...yValues);
    if (spread >= 120) {
      absoluteParagraphGroups.add(paragraphIndex);
    }
  }

  let lastAnchorTop = 0;
  let lastFlowBottom = 0;

  for (const block of normalized) {
    const frame = block.frame;
    const height = resolveFloatingHeight(block);
    const top = frame.yPx || 0;
    const paragraphIndex = frame.sourceParagraphIndex ?? -1;

    if (frame.positionVRelativeTo === "paragraph") {
      if (absoluteParagraphGroups.has(paragraphIndex)) {
        lastFlowBottom = Math.max(lastFlowBottom, top + height);
        continue;
      }

      const paragraphBaseTop = Math.max(lastAnchorTop, lastFlowBottom);
      const nextTop = paragraphBaseTop + top;
      frame.yPx = nextTop;
      lastFlowBottom = nextTop + height + 6;
      continue;
    }

    lastAnchorTop = top;
    lastFlowBottom = Math.max(top + height, lastFlowBottom);
  }

  return normalized;
}

function resolveFloatingHeight(block: DocxFloatingBlock) {
  if (block.frame.heightPx) {
    return block.frame.heightPx;
  }

  if (block.type === "floating-image") {
    return block.image.heightPx || 120;
  }

  const lineEstimate = Math.max(
    block.blocks.reduce((count, item) => {
      if (item.type === "paragraph") {
        return count + 1;
      }
      return count + item.rows.length * 2;
    }, 0),
    1
  );

  return lineEstimate * 28;
}

function resolveListInfo(pPr: Element | null | undefined, context: ParseContext): DocxListInfo | undefined {
  const numPr = firstChildByName(pPr, "numPr");
  if (!numPr) {
    return undefined;
  }

  const numId = attrVal(firstChildByName(numPr, "numId"), "val");
  if (!numId) {
    return undefined;
  }

  const level = Number(attrVal(firstChildByName(numPr, "ilvl"), "val") || 0);
  const levelInfo = context.numbering.get(numId)?.get(level);
  const format = levelInfo?.format || "bullet";
  return {
    numId,
    level,
    ordered: format !== "bullet",
    format
  };
}

async function parseRelationships(zip: JSZip, path: string, ownerPath: string): Promise<Map<string, string>> {
  const xml = await readZipText(zip, path);
  const map = new Map<string, string>();
  if (!xml) {
    return map;
  }

  const doc = parseXml(xml);
  for (const rel of childrenByName(doc.documentElement, "Relationship")) {
    const id = rel.getAttribute("Id");
    const target = rel.getAttribute("Target");
    if (id && target) {
      map.set(id, resolveZipTarget(ownerPath, target));
    }
  }
  return map;
}

async function parseNumbering(zip: JSZip): Promise<Map<string, Map<number, NumberingLevel>>> {
  const xml = await readZipText(zip, "word/numbering.xml");
  const numbering = new Map<string, Map<number, NumberingLevel>>();
  if (!xml) {
    return numbering;
  }

  const doc = parseXml(xml);
  const abstractNums = new Map<string, Map<number, NumberingLevel>>();

  for (const abstractNum of childrenByName(doc.documentElement, "abstractNum")) {
    const abstractNumId = attrVal(abstractNum, "abstractNumId");
    if (!abstractNumId) {
      continue;
    }
    const levels = new Map<number, NumberingLevel>();
    for (const levelNode of childrenByName(abstractNum, "lvl")) {
      const level = Number(attrVal(levelNode, "ilvl") || 0);
      const format = attrVal(firstChildByName(levelNode, "numFmt"), "val") || "bullet";
      levels.set(level, { format });
    }
    abstractNums.set(abstractNumId, levels);
  }

  for (const num of childrenByName(doc.documentElement, "num")) {
    const numId = attrVal(num, "numId");
    const abstractNumId = attrVal(firstChildByName(num, "abstractNumId"), "val");
    if (numId && abstractNumId && abstractNums.has(abstractNumId)) {
      numbering.set(numId, abstractNums.get(abstractNumId) || new Map<number, NumberingLevel>());
    }
  }

  return numbering;
}

async function parseStyles(zip: JSZip): Promise<DocxStyles> {
  const xml = await readZipText(zip, "word/styles.xml");
  if (!xml) {
    return {
      defaultParagraph: {},
      defaultRun: {},
      stylesById: new Map<string, StyleRecord>()
    };
  }

  const doc = parseXml(xml);
  const docDefaults = firstChildByName(doc.documentElement, "docDefaults");
  const defaultParagraph = parseParagraphProperties(firstChildByName(firstChildByName(docDefaults, "pPrDefault"), "pPr"));
  const defaultRun = parseRunProperties(firstChildByName(firstChildByName(docDefaults, "rPrDefault"), "rPr"));
  const stylesById = new Map<string, StyleRecord>();

  for (const styleNode of childrenByName(doc.documentElement, "style")) {
    const styleId = attrVal(styleNode, "styleId");
    if (!styleId) {
      continue;
    }
    stylesById.set(styleId, {
      type: attrVal(styleNode, "type") || "paragraph",
      basedOn: attrVal(firstChildByName(styleNode, "basedOn"), "val"),
      name: attrVal(firstChildByName(styleNode, "name"), "val"),
      paragraphStyle: parseParagraphProperties(firstChildByName(styleNode, "pPr")),
      runStyle: parseRunProperties(firstChildByName(styleNode, "rPr"))
    });
  }

  return {
    defaultParagraph,
    defaultRun,
    stylesById
  };
}

function resolveParagraphStyle(styles: DocxStyles, styleId?: string): DocxParagraphStyle {
  if (!styleId) {
    return styles.defaultParagraph;
  }

  const seen = new Set<string>();
  const parts: DocxParagraphStyle[] = [styles.defaultParagraph];
  let currentId: string | undefined = styleId;
  while (currentId && !seen.has(currentId)) {
    seen.add(currentId);
    const style = styles.stylesById.get(currentId);
    if (!style) {
      break;
    }
    if (style.type === "paragraph") {
      parts.push(style.paragraphStyle);
      if (!style.paragraphStyle.headingLevel) {
        const inferredHeadingLevel = inferHeadingLevel(style);
        if (inferredHeadingLevel) {
          parts.push({ headingLevel: inferredHeadingLevel });
        }
      }
    }
    currentId = style.basedOn;
  }
  return parts.reduce(mergeParagraphStyle, {});
}

function resolveRunStyle(
  styles: DocxStyles,
  paragraphStyleId: string | undefined,
  runStyleId: string | undefined,
  rPr: Element | null | undefined
): DocxRunStyle {
  const parts: DocxRunStyle[] = [styles.defaultRun];
  if (paragraphStyleId) {
    parts.push(resolveInheritedRunStyle(styles, paragraphStyleId, "paragraph"));
  }
  if (runStyleId) {
    parts.push(resolveInheritedRunStyle(styles, runStyleId, "character"));
  }
  parts.push(parseRunProperties(rPr));
  return parts.reduce(mergeRunStyle, {});
}

function resolveInheritedRunStyle(styles: DocxStyles, styleId: string, expectedType: string): DocxRunStyle {
  const seen = new Set<string>();
  const parts: DocxRunStyle[] = [];
  let currentId: string | undefined = styleId;
  while (currentId && !seen.has(currentId)) {
    seen.add(currentId);
    const style = styles.stylesById.get(currentId);
    if (!style) {
      break;
    }
    if (style.type === expectedType || (expectedType === "paragraph" && style.type === "paragraph")) {
      parts.push(style.runStyle);
    }
    currentId = style.basedOn;
  }
  return parts.reduce(mergeRunStyle, {});
}

function parseParagraphProperties(node: Element | null | undefined): DocxParagraphStyle {
  if (!node) {
    return {};
  }

  const jc = attrVal(firstChildByName(node, "jc"), "val");
  const spacing = firstChildByName(node, "spacing");
  const indent = firstChildByName(node, "ind");
  const outlineLevel = attrVal(firstChildByName(node, "outlineLvl"), "val");

  return {
    headingLevel: outlineLevel ? Number(outlineLevel) + 1 : undefined,
    align: isParagraphAlign(jc) ? jc : undefined,
    beforePt: twipToPt(Number(attrVal(spacing, "before") || 0)),
    afterPt: twipToPt(Number(attrVal(spacing, "after") || 0)),
    lineHeight: resolveLineHeight(attrVal(spacing, "line"), attrVal(spacing, "lineRule")),
    indentLeftPt: twipToPt(Number(attrVal(indent, "left") || 0)),
    indentRightPt: twipToPt(Number(attrVal(indent, "right") || 0)),
    firstLinePt: twipToPt(Number(attrVal(indent, "firstLine") || 0)),
    hangingPt: twipToPt(Number(attrVal(indent, "hanging") || 0)),
    pageBreakBefore: hasBooleanProperty(node, "pageBreakBefore")
  };
}

function parseRunProperties(node: Element | null | undefined): DocxRunStyle {
  if (!node) {
    return {};
  }

  const color = attrVal(firstChildByName(node, "color"), "val");
  const highlight = attrVal(firstChildByName(node, "highlight"), "val");
  const verticalAlign = attrVal(firstChildByName(node, "vertAlign"), "val");
  return {
    bold: hasBooleanProperty(node, "b"),
    italic: hasBooleanProperty(node, "i"),
    underline: attrVal(firstChildByName(node, "u"), "val") !== "none" && Boolean(firstChildByName(node, "u")),
    strike: hasBooleanProperty(node, "strike"),
    color: color && color !== "auto" ? `#${color}` : undefined,
    highlight: highlight && highlight !== "none" ? highlight : undefined,
    fontSizePt: halfPointToPt(Number(attrVal(firstChildByName(node, "sz"), "val") || 0)),
    verticalAlign:
      verticalAlign === "superscript" || verticalAlign === "subscript" ? verticalAlign : undefined
  };
}

function mergeParagraphStyle(base: DocxParagraphStyle, extra: DocxParagraphStyle): DocxParagraphStyle {
  return {
    ...base,
    ...stripUndefined(extra)
  };
}

function mergeRunStyle(base: DocxRunStyle, extra: DocxRunStyle): DocxRunStyle {
  return {
    ...base,
    ...stripUndefined(extra)
  };
}

async function readZipText(zip: JSZip, path: string) {
  const file = zip.file(path);
  return file ? file.async("text") : null;
}

function parseXml(xml: string): XmlDoc {
  const document = new DOMParser().parseFromString(xml, "application/xml");
  if (document.querySelector("parsererror")) {
    throw new Error("DOCX XML 解析失败");
  }
  return document;
}

function childrenByName(parent: Element | null | undefined, localName: string) {
  return elementChildren(parent).filter((child) => child.localName === localName);
}

function firstChildByName(parent: Element | null | undefined, localName: string) {
  return childrenByName(parent, localName)[0] || null;
}

function firstDescendantByName(parent: Element | null | undefined, localName: string): Element | null {
  if (!parent) {
    return null;
  }
  const walker = parent.ownerDocument?.createTreeWalker(parent, NodeFilter.SHOW_ELEMENT);
  if (!walker) {
    return null;
  }
  let current = walker.nextNode();
  while (current) {
    if (current instanceof Element && current.localName === localName) {
      return current;
    }
    current = walker.nextNode();
  }
  return null;
}

function elementChildren(parent: Element | null | undefined) {
  if (!parent) {
    return [] as Element[];
  }
  return Array.from(parent.children);
}

function attrVal(node: Element | null | undefined, localName: string) {
  if (!node) {
    return "";
  }
  for (const attr of Array.from(node.attributes)) {
    if (attr.localName === localName || attr.name === localName) {
      return attr.value;
    }
  }
  return "";
}

function textContentOf(node: Element | null | undefined) {
  return node?.textContent?.trim() || "";
}

function hasBooleanProperty(parent: Element | null | undefined, localName: string) {
  const node = firstChildByName(parent, localName);
  if (!node) {
    return false;
  }
  const val = attrVal(node, "val");
  return val !== "false" && val !== "0";
}

function resolveZipTarget(ownerPath: string, target: string) {
  if (target.startsWith("/")) {
    return target.slice(1);
  }

  const base = ownerPath.split("/").slice(0, -1);
  const segments = target.split("/");
  for (const segment of segments) {
    if (!segment || segment === ".") {
      continue;
    }
    if (segment === "..") {
      base.pop();
      continue;
    }
    base.push(segment);
  }
  return base.join("/");
}

function nextBlockId(context: ParseContext) {
  context.blockCounter += 1;
  return `docx-block-${context.blockCounter}`;
}

function nextInlineId(context: ParseContext) {
  context.inlineCounter += 1;
  return `docx-inline-${context.inlineCounter}`;
}

function stripUndefined<T extends object>(value: T): T {
  return Object.fromEntries(Object.entries(value).filter((entry) => entry[1] !== undefined)) as T;
}

function inferHeadingLevel(style: StyleRecord) {
  const text = `${style.name || ""} ${style.type}`.toLowerCase();
  if (/heading\s*1|标题\s*1/.test(text)) {
    return 1;
  }
  if (/heading\s*2|标题\s*2/.test(text)) {
    return 2;
  }
  if (/heading\s*3|标题\s*3/.test(text)) {
    return 3;
  }
  return undefined;
}

function halfPointToPt(value: number) {
  return value > 0 ? value / 2 : undefined;
}

function twipToPt(value: number) {
  return value > 0 ? value / 20 : undefined;
}

function twipToPx(value: number) {
  const pt = twipToPt(value);
  return pt ? Math.round(pt * 1.3333) : undefined;
}

function resolveLineHeight(line: string, lineRule: string) {
  const value = Number(line || 0);
  if (!value) {
    return undefined;
  }
  if (lineRule === "exact" || lineRule === "atLeast") {
    return twipToPt(value);
  }
  return value / 240;
}

function emuToPx(value: number) {
  return value > 0 ? Math.round(value / 9525) : undefined;
}

function parseMeasure(styleText: string, property: string) {
  const ptMatch = styleText.match(new RegExp(`${escapeRegExp(property)}:\\s*([\\d.]+)pt`, "i"));
  if (ptMatch) {
    return Math.round(Number(ptMatch[1]) * 1.3333);
  }

  const rawMatch = styleText.match(new RegExp(`${escapeRegExp(property)}:\\s*([\\d.]+)(?![a-z%])`, "i"));
  if (!rawMatch) {
    return undefined;
  }

  const value = Number(rawMatch[1]);
  if (!Number.isFinite(value) || value <= 0) {
    return undefined;
  }
  if (value > 1000) {
    return emuToPx(value);
  }
  return Math.round(value);
}

function parseRawNumberish(styleText: string, property: string) {
  const match = styleText.match(new RegExp(`${escapeRegExp(property)}:\\s*(\\d+)`, "i"));
  if (!match) {
    return undefined;
  }
  const value = Number(match[1]);
  return Number.isFinite(value) ? value : undefined;
}

function mergeNumberish(primary?: number, secondary?: number) {
  return primary !== undefined ? primary : secondary;
}

function decodeWordSymbol(hex: string) {
  if (!hex) {
    return "";
  }
  const codePoint = Number.parseInt(hex, 16);
  return Number.isFinite(codePoint) ? String.fromCodePoint(codePoint) : "";
}

function escapeRegExp(value: string) {
  return value.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function isParagraphAlign(value: string): value is "left" | "center" | "right" | "justify" {
  return value === "left" || value === "center" || value === "right" || value === "justify";
}
