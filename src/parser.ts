import {
  parseDocxToDocumentModel,
  type DocxBlock,
  type DocxBreakNode,
  type DocxDocumentModel,
  type DocxFloatingBlock,
  type DocxFloatingFrame,
  type DocxFloatingImageBlock,
  type DocxFloatingTextBox,
  type DocxHyperlinkNode,
  type DocxImageNode,
  type DocxInlineNode,
  type DocxListInfo,
  type DocxPageLayout,
  type DocxParagraphBlock,
  type DocxParagraphStyle,
  type DocxPreviewBundle,
  type DocxRunStyle,
  type DocxTableBlock,
  type DocxTableCell,
  type DocxTableRow,
  type DocxTextNode
} from "./docx-parser-core";

const DOCX_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

export type {
  DocxBlock,
  DocxBreakNode,
  DocxDocumentModel,
  DocxFloatingBlock,
  DocxFloatingFrame,
  DocxFloatingImageBlock,
  DocxFloatingTextBox,
  DocxHyperlinkNode,
  DocxImageNode,
  DocxInlineNode,
  DocxListInfo,
  DocxPageLayout,
  DocxParagraphBlock,
  DocxParagraphStyle,
  DocxPreviewBundle,
  DocxRunStyle,
  DocxTableBlock,
  DocxTableCell,
  DocxTableRow,
  DocxTextNode
};

export type DocxBinaryInput = File | Blob | ArrayBuffer | Uint8Array;

export type ParsedDocxResult = {
  document: DocxDocumentModel;
  objectUrls: string[];
  dispose: () => void;
};

export async function parseDocx(input: DocxBinaryInput): Promise<ParsedDocxResult> {
  const bundle = await parseDocxToDocumentModel(await toDocxFileLike(input));
  return {
    document: bundle.document,
    objectUrls: bundle.objectUrls,
    dispose() {
      bundle.objectUrls.forEach((url) => URL.revokeObjectURL(url));
    }
  };
}

async function toDocxFileLike(input: DocxBinaryInput): Promise<File> {
  if (typeof File !== "undefined" && input instanceof File && typeof input.arrayBuffer === "function") {
    return input;
  }

  const buffer = await readInputAsArrayBuffer(input);
  return {
    arrayBuffer: async () => buffer
  } as File;
}

async function readInputAsArrayBuffer(input: DocxBinaryInput): Promise<ArrayBuffer> {
  if (input instanceof ArrayBuffer) {
    return input;
  }

  if (input instanceof Uint8Array) {
    const bytes = new Uint8Array(input.byteLength);
    bytes.set(input);
    return bytes.buffer;
  }

  if (isBlobInput(input)) {
    if (typeof input.arrayBuffer === "function") {
      return input.arrayBuffer();
    }
    return readBlobWithFileReader(input);
  }

  throw new Error(`不支持的 DOCX 输入类型: ${DOCX_CONTENT_TYPE}`);
}

function readBlobWithFileReader(input: Blob): Promise<ArrayBuffer> {
  return new Promise<ArrayBuffer>((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(reader.error || new Error("DOCX blob 读取失败"));
    reader.onload = () => resolve(reader.result as ArrayBuffer);
    reader.readAsArrayBuffer(input);
  });
}

function isBlobInput(input: DocxBinaryInput): input is Blob {
  return typeof Blob !== "undefined" && input instanceof Blob;
}
