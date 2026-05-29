import { parseDocx, type DocxBinaryInput, type DocxDocumentModel, type ParsedDocxResult } from "./parser";
import { renderToHtml, type RenderDocxOptions } from "./render";

export type MountDocxInput = DocxBinaryInput | DocxDocumentModel;

export type MountedDocxPreview = {
  document: DocxDocumentModel;
  destroy: () => void;
};

export async function mountDocxPreview(
  container: HTMLElement,
  input: MountDocxInput,
  options: RenderDocxOptions = {}
): Promise<MountedDocxPreview> {
  let parsed: ParsedDocxResult | null = null;
  const document = isDocxDocumentModel(input) ? input : (parsed = await parseDocx(input)).document;

  container.innerHTML = renderToHtml(document, options);

  return {
    document,
    destroy() {
      container.innerHTML = "";
      parsed?.dispose();
    }
  };
}

function isDocxDocumentModel(input: MountDocxInput): input is DocxDocumentModel {
  return typeof input === "object" && input !== null && "blocks" in input && "floatingBlocks" in input && "page" in input;
}
