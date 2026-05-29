# @tauchun/docx-html-preview

A reusable DOCX to HTML preview package for JavaScript, TypeScript, and Vue projects.

`@tauchun/docx-html-preview` extracts the DOCX XML preview capability from the `SuperHermes` project and exposes a framework-agnostic API for engineering projects.

## Features

- `npm install` ready
- Works in plain JavaScript, TypeScript, and Vue projects
- Supports `Blob`, `File`, `ArrayBuffer`, and `Uint8Array` inputs
- Exposes both document-model parsing and direct DOM mounting APIs
- Includes built-in preview styles via `styles.css`

## Install

```bash
npm install @tauchun/docx-html-preview
```

## API

### `parseDocx(input)`

Parse a DOCX binary into a standard document model:

```ts
import { parseDocx } from "@tauchun/docx-html-preview";

const parsed = await parseDocx(file);
console.log(parsed.document.blocks);
parsed.dispose();
```

### `renderToHtml(document, options?)`

Render a parsed document model into an HTML string:

```ts
import { parseDocx, renderToHtml } from "@tauchun/docx-html-preview";

const parsed = await parseDocx(file);
const html = renderToHtml(parsed.document);
parsed.dispose();
```

### `mountDocxPreview(container, input, options?)`

Mount preview HTML directly into a DOM container:

```ts
import { mountDocxPreview } from "@tauchun/docx-html-preview";
import "@tauchun/docx-html-preview/styles.css";

const mounted = await mountDocxPreview(document.getElementById("preview")!, file);

// later
mounted.destroy();
```

## Usage

### Plain JavaScript

```html
<div id="preview"></div>
<script type="module">
  import { mountDocxPreview } from "@tauchun/docx-html-preview";
  import "@tauchun/docx-html-preview/styles.css";

  const input = document.querySelector("#docx");
  input.addEventListener("change", async (event) => {
    const file = event.target.files?.[0];
    if (!file) return;
    await mountDocxPreview(document.getElementById("preview"), file);
  });
</script>
```

### TypeScript

```ts
import { mountDocxPreview, type DocxDocumentModel } from "@tauchun/docx-html-preview";
import "@tauchun/docx-html-preview/styles.css";

const container = document.querySelector<HTMLDivElement>("#preview");
if (container) {
  await mountDocxPreview(container, file);
}
```

### Vue

```vue
<script setup lang="ts">
import { onBeforeUnmount, ref } from "vue";
import { mountDocxPreview, type MountedDocxPreview } from "@tauchun/docx-html-preview";
import "@tauchun/docx-html-preview/styles.css";

const host = ref<HTMLDivElement | null>(null);
let mounted: MountedDocxPreview | null = null;

async function preview(file: File) {
  if (!host.value) return;
  mounted?.destroy();
  mounted = await mountDocxPreview(host.value, file);
}

onBeforeUnmount(() => mounted?.destroy());
</script>

<template>
  <div ref="host" />
</template>
```

## Notes

- This package currently targets browser-side preview flows.
- Complex VML, WPS-specific layout, and some advanced floating-object cases may degrade gracefully rather than matching Word pixel-perfectly.
- Use the returned `destroy()` or `dispose()` APIs to release object URLs after preview.

## License

MIT
