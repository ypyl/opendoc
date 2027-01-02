# opendoc

A read-only Word document component for React apps. It opens `.docx` and legacy `.doc` files by reading and laying out the pages itself, draws the pages in the browser, and never uploads the file.

## Try the demo

Open [https://ypyl.github.io/opendoc/](https://ypyl.github.io/opendoc/) and choose an `.docx` or `.doc` file. The file is opened in the tab and never uploaded.

## Status

The viewer opens `.docx` and Word 97-2003 `.doc` files. It lays out the pages in the browser and matches the LibreOffice 26.8.3.1 reference on the committed fixtures.

### `.docx`

Supported content includes:

- Page layout, margins, gutters, page borders, sections, page numbering and line numbering.
- Paragraph formatting, run formatting, fonts, tabs, spacing, indents, alignment, keep flags, highlights, shading, borders and tracked changes or moves in body, table cells and stories.
- Top-level tables with stored widths, borders, shading, margins, spans, vertical merges, repeated headers, split or protected rows, grid offsets, alignment, indents, floating-table flow, autofit and table styles.
- Bulleted and numbered lists with stored formats, starts, overrides, suffixes, labels, indents, legal numbering, numbering style links and picture bullets.
- Default, first-page and even-page headers and footers with page fields, tables and pictures.
- Stored-result fields, content controls, smartTag and customXml wrappers, and theme font resolution.
- Inline, anchored, floated and header or footer PNG, JPEG, GIF, BMP, WebP, ICO, AVIF and statically safe SVG pictures with stored crops, rotations, flips and wrap modes. Readable fallbacks cover tight and through wrap contours, drawing effects, anchored picture positions and superscript, subscript and small-caps synthetic glyphs.
- One-column text flow with readable single-column layout for multi-column sections, and explicit fallback behavior for unsupported field codes, drawing text boxes and decorative drawings.

### Legacy `.doc`

Supported content includes:

- Next-page, continuous, even-page, odd-page and next-column sections with stored geometry, page setup, per-section headers and footers, inheritance and page numbering.
- Paragraph and character formatting, paragraph mark formatting for empty paragraphs, page geometry, margins, colours, styles, tabs, consecutive default tab intervals, reference line heights for common substituted fonts, leaders, keep flags, contextual spacing, column breaks and unsupported section break fallbacks.
- Top-level tables with stored columns, per-row column boundaries, cell padding, borders, shading, spans, merges, alignment, horizontal offsets, row heights, repeated headers, table styles, floating-table layout and nested-table plain-paragraph fallback.
- Lists with stored formats, starts, levels, suffixes, labels, indents, legal numbering, header/footer stories and readable fallbacks for unsupported formats, overrides, bullets and malformed list forms.
- Body, header and footer stored-result fields including `PAGE`, `NUMPAGES`, `IF`, `HYPERLINK`, `QUOTE`, reference, document-information, form-text and stored-result codes.
- Tracked insertions and deletions with author colours and revision marks; other revision forms draw plain text without a notice.
- PNG, JPEG, GIF, BMP and WebP pictures in body, table cells and headers or footers with stored crops, rotations and flips, including top-and-bottom, square, tight, through and floating wrap fallbacks. Inline WordArt draws readable stored text with its stored font family, colour and line height, anchored line drawings and arrowheads draw at stored positions, and other undrawable pictures draw a `[Picture]` placeholder.
- Footnote, endnote and comment story text as labelled plain paragraphs after the body; header and footer section breaks as line breaks and note or comment markers without notices.
- Header and footer tables, lists, fields and pictures, including stored markers, page fields and readable placeholders.

### Notices and limits

- Unreadable files and missing fonts are refused with a reason.
- The skipped-content notice names missing or unsupported numbering definitions, unsupported list suffixes, missing, malformed or unknown header/footer references, unsupported section break types, unsupported `.docx` page-number formats or restarts, `.docx` nested tables, unsupported anchored drawings, floating shapes, unsupported or missing images, malformed or unsupported picture crops or rotations, `.docx` notes, comments, nested or authorless tracked moves and malformed tracked changes.
- Legacy `.doc` unsupported or malformed body fields (unsupported drawing `SHAPE` fields, malformed fields and fields without a stored result), malformed table forms and unsupported list suffix values are reported in the skipped-content notice.
- Unsupported fields and unsupported `.docx` image formats other than PNG, JPEG, GIF, BMP, WebP, ICO, AVIF and statically safe SVG are not applied.
- This is not a PDF viewer, editor, server or Microsoft Word clone. It does not write, save, export or upload documents.

## Use it in an app

```bash
npm install @ypyl/opendoc
```

```tsx
import { useState } from 'react'
import { OpendocViewer, type FontFile } from '@ypyl/opendoc'

export function WordScreen({ fonts }: { fonts: FontFile[] }) {
  const [file, setFile] = useState<File | null>(null)
  return (
    <>
      <input type="file" accept=".doc,.docx" onChange={(event) => setFile(event.target.files?.[0] ?? null)} />
      <div style={{ height: 600 }}>
        <OpendocViewer file={file} fonts={fonts} />
      </div>
    </>
  )
}
```

`OpendocViewer` fills its container, so give the container a height. It shows an empty state with no file, an opening state while the worker lays the document out, positioned pages when ready, a notice for skipped content, and a refusal message when the file or a font cannot be used.

`fonts` supplies the font bytes keyed by the family name the document uses:

```ts
type FontFile = {
  family: string // for example 'Calibri'
  weight?: 'normal' | 'bold'
  style?: 'normal' | 'italic'
  bytes: ArrayBuffer | Uint8Array
}
```

The package carries no fonts. The demo supplies free fonts under common Word family names: OFL-licensed Carlito for `Calibri`/`Carlito`/`Calibri Light`/`Aptos` and the malformed `inherit` font name, OFL-licensed Caladea for `Cambria`/`Caladea`/`Georgia`, OFL-licensed Liberation fonts for `Arial`/`Tahoma`/`Verdana`/`Segoe UI`/`Helvetica`/`Trebuchet MS`, `Times New Roman`/`Times`, `Courier New`/`Consolas`, and `Arial Narrow`, and DejaVu Sans for `Symbol`/`Wingdings`/`DejaVu Sans`. The metric-compatible replacements let demo documents open with reference-like layout. The tests supply Carlito under `Calibri` and `Carlito`.

## Run it

```
npm install
npm run dev
```

`npm run build` builds the npm package into `dist/` with Vite library mode and its declarations. `npm run build:demo` builds the demo app into `dist-demo/`. `npm run lint` runs Vite+'s format, lint and type check (`vp check`); `npm test` runs Vitest. The toolchain is Vite+ through the project-local `vite-plus` package; no global `vp` is needed. Node 22.20 or newer and npm are required.

## Fixtures and the reference

- `fixtures/phase-*/generate.py` generate deterministic test fixtures. Most scripts write `.docx` packages with the Python standard library; legacy `.doc` fixtures convert deterministic OOXML inputs through the local LibreOffice MS Word 97 export. Run a generator with `python fixtures/phase-<n>/generate.py`.
- `fixtures/fonts/carlito/` holds the four Carlito TTFs and their OFL licence, `fixtures/fonts/caladea/` holds the four Caladea TTFs and their OFL licence for the demo's Cambria family, `fixtures/fonts/liberation/` holds the Liberation Sans, Sans Narrow, Serif and Mono TTFs and their OFL licence for common Word font aliases, and `fixtures/fonts/dejavu/` holds DejaVu Sans and its licence for `Symbol` and `Wingdings` aliases.
- `fixtures/reference/` holds the LibreOffice 26.8.3.1 reference for every `.docx` and `.doc` fixture in `fixtures/phase-*`: pages, line text, line positions and spans. The tests compare layout against it; CI needs no LibreOffice.
- `scripts/reference/extract.py` regenerates the reference with LibreOffice and PyMuPDF (development only). After changing a fixture, run its generator (for example `python fixtures/phase-1/generate.py`) and then `python scripts/reference/extract.py`.

The larger private and public corpus lives outside the repository at `C:\Users\ypyl\projects\opendoc-fixtures`. `OPENDOC_FIXTURES` names it when a test wants it.

## Source layout

- `src/docx/` and `src/doc/` read `.docx` and legacy `.doc` containers and document models.
- `src/layout/` measures text, lays out paragraphs, tables, pictures and pages, and produces page fragments.
- `src/ui/`, `src/engine/` and `src/fonts/` run the worker, render pages and load font bytes.
- `fixtures/phase-*` hold deterministic fixtures and generators; `fixtures/reference/` holds the LibreOffice 26.8.3.1 layout reference.

## License

MIT. See `LICENSE`.
