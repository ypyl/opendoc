# Changelog

One entry per user-facing change, newest first, under `## Unreleased`. The rules
are in `AGENTS.md` under **Versions and changelog**.

## Unreleased

## opendoc-v0.1.0

- **`@ypyl/opendoc` now installs from npm and publishes releases from GitHub.** Install the package with `npm install @ypyl/opendoc`; `opendoc-v*` tags on the product-only GitHub snapshot publish with npm OIDC trusted publishing, provenance, smoke checks and a GitHub release without a stored npm token.
- **Legacy `.doc` whitespace-only paragraphs and empty textbox stories now follow stored formatting and notices.** Whitespace-only paragraphs take their height from the stored paragraph mark formatting, keeping following text at reference positions, and empty textbox stories no longer add a skipped-content notice.
- **Legacy `.doc` wide and aligned floating tables now lay out like the reference.** Centered and right-aligned floating tables follow their stored alignment, full-width floating tables move following text below them, and large table row property records keep their stored rows and cells.
- **`.docx` decorative borders now draw like the reference.** Wavy and art borders draw solid lines, double-wave borders draw two solid lines, emboss borders draw three shaded solid lines derived from the stored colour, and ordinary single, dashed, dotted and double borders keep their existing drawing at the stored width, colour and spacing.
- **Legacy `.doc` footnotes, endnotes and comments now draw like the reference.** Footnote and endnote reference markers draw as superscripts in body text, footnotes draw at the bottom of the page below a separator line, endnotes draw after the body below a separator line, and comment markers and comment text are omitted, with no skipped-content notice.
- **Legacy `.doc` table offsets, floating tables and nested tables now draw like the reference.** Left-aligned legacy tables apply stored positive, zero and negative horizontal offsets; floating tables draw at their stored offset and surrounding text wraps beside them using stored side clearances; nested tables draw their own columns, rows, borders and cell text inside the enclosing cell between surrounding cell paragraphs, with no skipped-content notice.
- **Legacy `.doc` rotated and flipped pictures now draw like the reference.** Rotated legacy pictures fill the reference image box with the stored crop area, and vertical or both flip flags draw in the reference orientation while keeping layout and notices unchanged.
- **Text now draws on the reference baseline and inline pictures draw above anchored behind-text pictures.** Expanded line spacing, raised and lowered runs, and lines shared with inline pictures keep the reference glyph baseline, and anchored pictures stored behind text no longer cover overlapping inline pictures.
- **Legacy `.doc` inline WordArt now draws readable text and anchored line drawings draw as lines and arrowheads.** Inline WordArt uses its stored text, font family, colour and line height instead of a `[Picture]` placeholder, anchored lines and arrows render at their stored positions without changing text flow, and neither fallback adds a skipped-content notice.
- **Legacy `.doc` empty paragraphs, default tabs and substituted-font line heights now follow stored formatting and reference metrics.** Empty paragraphs and anchor-only paragraphs take their height from the stored paragraph mark formatting, consecutive tabs without custom stops advance one default interval each, and Times New Roman, Arial, Tahoma and Arial Narrow text uses reference line heights.
- **Legacy `.doc` tables with different column boundaries per row now draw each row at its stored positions.** Header, body and final rows use their own stored column widths, borders and shading, left-aligned tables keep their stored horizontal offset, and vertical merges continue across rows whose column boundaries differ.
- **Legacy `.doc` revision forms other than insertions and deletions now draw as plain text.** Runs with unsupported revision forms draw without revision marks or a tracked-changes skipped-content notice while surrounding text and supported revisions stay intact.
- **Legacy `.doc` body pictures that cannot be drawn now show a `[Picture]` placeholder.** Undrawable body inline pictures, anchored pictures and drawings draw readable placeholder text in their paragraph with surrounding text and order preserved, and no skipped-content drawing notice.
- **Legacy `.doc` header and footer markers now have readable fallbacks.** Section break markers draw as line breaks, and note and comment reference markers are omitted while surrounding header and footer text and page fields keep their order, with no skipped-content notice.
- **Legacy `.doc` header and footer pictures that cannot be drawn now show a `[Picture]` placeholder.** Undrawable header or footer pictures draw readable placeholder text in their story position with surrounding text, page fields and order preserved, and no skipped-content drawing notice.
- **Legacy `.doc` footnote, endnote and comment stories now draw their text after the body.** Stored footnote, endnote and comment story paragraphs draw as labeled plain paragraphs after the body in document order with no notes or comments skipped-content notice.
- **Legacy `.doc` tables with stored table styles now state their readable plain-table fallback.** Styled legacy tables draw their stored grid widths, cell borders, header shading, margins and text in normal flow without skipped-content notices; style-only formatting not stored on the table or cells is not applied.
- **Legacy `.doc` floating tables now state their normal-flow fallback.** Floating tables draw as tables in normal document flow at their stored grid widths, cell borders, margins and text order without skipped-content notices.
- **Legacy `.doc` paragraphs with malformed list forms now draw as plain text without a notice.** Paragraphs whose stored list reference has no usable list definition, level or marker pattern draw their text without markers, preserving surrounding layout and skipping the numbering notice.
- **Legacy `.doc` nested table content now draws as plain paragraphs in the enclosing table cell.** Nested table cell text draws in document order inside the outer cell without an extra empty row-terminator paragraph or a skipped-content notice; malformed or unsupported legacy table arrangements other than nested tables stay reported.
- **Legacy `.doc` floating pictures with wrap code zero now draw as square-wrapped anchored pictures.** Supported legacy floating anchored pictures storing wrap code zero draw at stored extents, positions and side distances with square wrapping and no skipped-content notice.
- **`.docx` superscript, subscript and small-caps runs now state their synthetic glyph fallback.** These runs draw reduced raised or lowered glyphs and scaled uppercase glyphs even when the chosen font exposes OpenType superscript, subscript or small-capital features, with no skipped-content notices.
- **`.docx` pictures with drawing effects now state their plain-picture fallback.** Inline and anchored pictures with stored shadows, reflections, glow, soft edges or 3-D effects draw at their stored extents and positions as plain pictures without skipped-content notices.
- **`.docx` ICO and AVIF pictures now draw at their stored extents.** Valid ICO and AVIF media embedded in `.docx` packages draw in inline, anchored, table-cell and header or footer positions with stored crops, rotations and flips and no skipped-content notice, while malformed ICO or AVIF media stays reported as skipped.
- **`.docx` gradient and patterned underline fills now draw an averaged solid underline colour.** Underlined runs with gradient stops or pattern foreground and background colours draw a solid underline equal to the equal-weight average of those colours in body, table-cell, header and footer text, keeping underline styles and word-only settings and adding no skipped-content notice.
- **Legacy `.doc` unsupported list number formats and list overrides now draw readable fallback markers.** Unsupported legacy list number formats draw decimal markers, lists with stored overrides draw their base-level markers at stored indents, and both fallbacks avoid skipped-content notices.
- **`.docx` gradient paragraph shading now draws a blended solid fallback.** Paragraphs with stored gradient shading draw a solid background equal to the equal-weight average of stored stop colours, or the stored hex fill when stops are absent or unreadable, in body, table cell, header and footer paragraphs while text, borders and spacing stay unchanged and no skipped-content notice appears.
- **Legacy `.doc` stored-result fields with any field code now draw their stored results.** Legacy body, header and footer fields with stored results now draw for any field code other than unsupported drawing `SHAPE` forms, including checkbox, dropdown, form, `PRIVATE`, `TC`, `XE` and `INCLUDEPICTURE` codes, and no longer produce skipped-content notices for those stored-result fields.
- **`.docx` fitText runs now scale uniformly to their stored widths.** Runs with a positive fitText target width draw at uniformly scaled glyph sizes occupying that width in body, table cell, header and footer text, with line heights and following content adjusting to the scaled glyphs and no skipped-content notice for supported fitText runs.
- **Legacy `.doc` column breaks now draw in readable single-column flow.** Body column breaks start a new page while header and footer column breaks draw a new line within the story, keeping surrounding text formatting and no longer producing a skipped-content notice for columns.
- **Legacy `.doc` Symbol and Wingdings bullet markers now draw readable fallback bullets.** Legacy bullet list levels with Symbol or Wingdings fonts, private-use glyphs or empty markers draw a standard bullet at the stored marker position with list text at the stored indent and no skipped-content notice.
- **Legacy `.doc` unknown section break codes now start the next section on the next page.** Legacy section break codes outside the known set keep stored page setup, headers, footers and page fields as a readable next-page fallback and no longer appear in the skipped-content notice.
- **`.docx` tight and through wrap contours now shape line free space.** Lines against tight or through wrapped pictures with valid non-rectangular wrap contours now use the free space beside each contour span with stored side distances and wrap-side selection, while missing or malformed contour points fall back to rectangular bounds without skipped-content notices.
- **Legacy `.doc` multi-column sections now draw in readable single-column flow.** Sections that store multiple text columns draw their paragraphs in document order across the stored page geometry, headers, footers and page fields, and no longer produce a skipped-content notice for columns.
- **`.docx` header and footer drawings now fall back to readable story text.** DrawingML and VML text boxes in headers and footers draw their text in story order with stored run formatting, decorative non-text header and footer drawings are ignored, and supported header and footer drawings no longer produce a skipped-content notice.
- **`.docx` static SVG pictures now draw at their stored extents.** Safe self-contained static SVG media parts in inline, anchored, table-cell and header or footer positions draw with stored crops, rotations and flips and no skipped-content notice, while active, external, entity or malformed SVG content stays reported as skipped.
- **`.docx` autofit tables now fit the text width.** Tables with explicit autofit layout whose stored column grid is wider than the text column now scale their columns proportionally to fit the horizontal page margins while fixed-layout tables keep their stored widths and autofit tables add no skipped-content notice.
- **`.docx` multi-column sections now draw in readable single-column flow.** Sections that store multiple text columns draw their paragraphs in document order across the full text width with stored page geometry, headers, footers and page fields, and no longer produce a skipped-content notice for columns.
- **Legacy `.doc` header and footer tables now draw their cell text in story order.** Cell paragraphs from legacy header and footer tables flow in row-major order with stored formatting while empty delimiters add no blank paragraph, and supported tables no longer produce a skipped-content notice.
- **`.docx` split lines now keep tabs, inline pictures and list markers readable.** Lines split around mid-column wrapped pictures now keep tab stops inside picture-free slots, move tabs to the next free slot or line when a stop crosses the picture, and draw inline pictures and list markers inside split lines without skipped-content notices.
- **`.docx` Symbol and Wingdings symbol runs now draw mapped or fallback glyphs.** Symbol runs in body, table cell, header and footer paragraphs now draw mapped Unicode glyphs for common symbols and a readable fallback glyph for unmapped codes, instead of being dropped with a skipped-content notice.
- **Legacy `.doc` next-column section breaks now start the next section on the next page.** In the single-column viewer, legacy next-column section breaks keep stored page setup, headers, footers and page fields and no longer appear in the skipped-content notice.
- **`.docx` paragraph, line and character anchored pictures now draw with a readable margin fallback.** Anchored pictures whose stored position is relative to a paragraph, line or character now draw at the stored offset or alignment against the margin with their stored wrap and distances, instead of being dropped with a skipped-content notice.
- **`.docx` numbering style links now resolve list levels.** Lists whose abstract numbering definitions reference a numbering style now draw the markers and formatting from the linked numbering levels, keeping overrides and adding no skipped-content notice for supported numbering styles.
- **Legacy `.doc` sections now support continuous, even-page and odd-page breaks.** Legacy Word continuous sections continue on the current page, parity sections start on the required page parity with a blank previous-section page when needed, and stored page setup, headers, footers and page fields stay intact while supported breaks add no skipped-content notices.
- **`.docx` custom bullet marker text draws as stored.** Readable custom bullet markers stored in list numbering levels now draw in the marker position with their paragraph text and no skipped-content notice.
- **`.docx` header and footer tables now draw their cell text in story order.** Supported header and footer tables flow their cell paragraphs in row-major order beside surrounding story paragraphs, with no skipped-content notice for those tables.
- **`.docx` picture bullets now draw their stored marker images.** Supported numbering picture-bullet definitions now draw their stored image at the stored marker extents in body, table cell and story lists, with standard bullet fallback when an image is missing or unreadable and no skipped-content notice for supported picture bullets.
- **`.docx` floating tables now draw in document flow.** Supported tables with floating position properties now draw their stored grid widths, rows, cell formatting and content in flow while surrounding paragraph order stays unchanged and no skipped-content notice is added for those tables.
- **`.docx` sections now support even-page and odd-page breaks.** Supported parity section breaks now start the next section on the next page with the stored parity, inserting a blank page with the previous section page setup, headers and footers when needed while preserving page numbering and adding no skipped-content notice.
- **`.docx` tables now apply stored table styles and conditional banding.** Supported table styles resolve base borders, shading, cell margins, alignment and indent with conditional first or last row or column and horizontal or vertical banding, while direct table and cell formatting keeps priority and layout stays unchanged.
- **`.docx` anchored pictures now support one-sided and largest-side wrapping.** Supported square, tight and through wrapped pictures now wrap text only on the stored left or right side or the side with more room, and move text below the picture when the selected side has no room while adding no skipped-content notice.
- **`.docx` capped runs now honour stored run language casing.** Supported all-caps and small-caps runs now apply locale-specific uppercase rules such as Turkish dotted i in body, table cell and header/footer text, with standard uppercase fallback and unchanged layout.
- **`.docx` pattern paragraph shading now draws a blended solid fallback.** Supported percentage pattern paragraph shading in body, table cell and header/footer paragraphs blends the stored foreground and background colours by pattern density while surrounding layout stays unchanged and supported patterns add no skipped-content notices.
- **`.docx` underlines now resolve theme, tint and shade colours.** Supported underline theme colours resolve from the document theme colour scheme with tint or shade modifiers in body, table cell and header/footer runs, falling back to a stored hex colour when the theme colour is missing while layout stays unchanged.
- **`.docx` runs with both an underline colour and a strike-through now draw distinct decoration colours.** The underline draws in its stored underline colour and the strike-through draws in the run text colour, preserving decoration styles and surrounding layout.
- **Legacy `.doc` pictures now draw GIF, BMP and WebP formats.** Supported
  legacy Word inline, anchored and header/footer GIF, BMP and WebP pictures now
  draw with their stored extents, positions, crops, rotations, flips and layout
  while supported formats add no skipped-content notices.
- **`.docx` decorative borders now draw visible fallback borders.**
  Supported `.docx` wavy, triple, thin-thick, art and three-dimensional
  paragraph, table and page border styles now draw visible single, dashed or
  double fallback lines at their stored widths, colours and positions while
  surrounding layout stays unchanged and supported styles add no
  skipped-content notices.
- **`.docx` continuous section breaks continue content on the current page.**
  Supported `.docx` sections beginning with a continuous break now continue
  below the preceding content without an extra page break, later next-page
  sections keep their stored page size, margins, headers and footers, and
  supported continuous breaks add no skipped-content notices.
- **Legacy `.doc` pictures now draw their stored flips.** Supported legacy Word
  inline, anchored, table-cell and header/footer pictures now draw mirrored
  when they store horizontal or vertical flip flags, at the reference positions
  and extents while surrounding layout stays unchanged and supported flips add
  no skipped-content notices.
- **`.docx` automatic run color entries now clear inherited text colors.**
  Supported `.docx` runs storing `w:color w:val="auto"` now draw with the
  default text color instead of keeping inherited default or style colors while
  explicit hex colors keep precedence, surrounding layout stays unchanged and
  supported automatic entries add no skipped-content notices.
- **`.docx` zero-padded and circled page number formats now render PAGE fields.**
  Supported `.docx` section page-number formats `decimalZero` and
  `decimalEnclosedCircle` now draw two-digit zero-padded or circled Unicode
  page values in headers and footers at reference positions while body layout
  stays unchanged and supported formats add no skipped-content notices.
- **`.docx` theme major and minor fonts now resolve for run layout.**
  Supported `.docx` theme font tokens in document defaults, styles, numbering
  and direct runs now draw with the theme major or minor typeface metrics at
  reference positions while explicit fonts keep precedence, surrounding layout
  stays unchanged and themed runs add no skipped-content notices.
- **`.docx` suppressed paragraphs now hide line numbers without advancing numbering.**
  Supported `.docx` paragraph line-number suppression settings now omit margin
  numbers beside marked body lines and leave following unsuppressed lines with
  reference numbering values while text, page flow and surrounding layout stay
  unchanged. Supported suppression adds no skipped-content notices.
- **`.docx` section line numbering now draws numbers beside body lines.**
  Supported `.docx` section line numbering settings now draw margin numbers
  beside body paragraph lines with reference values, positions, count
  intervals, start offsets and page restarts while table cell and story lines
  stay unnumbered and surrounding layout stays unchanged. Supported line
  numbering adds no skipped-content notices.
- **`.docx` row table property exceptions now override table borders and cell margins.**
  Supported `.docx` row `w:tblPrEx` table border and cell margin overrides now
  apply to that row's borders, shared row boundaries and cell text positions
  while ordinary rows and surrounding layout stay unchanged. Supported row
  exceptions add no skipped-content notices.
- **`.docx` paragraph between borders now draw between grouped paragraphs.**
  Supported `.docx` paragraph `between` border edges now draw separator lines
  between consecutive matching bordered paragraphs with reference spacing while
  outer borders and surrounding layout stay unchanged. Supported between edges
  add no skipped-content notices.
- **`.docx` cell border nil and none overrides now clear inherited table edges.**
  Supported `.docx` table cell border entries with `nil` or `none` now remove
  the inherited table border on those sides while remaining table and cell
  edges keep reference positions and surrounding layout stays unchanged.
  Supported clearing overrides add no skipped-content notices.
- **`.docx` picture horizontal and vertical flips now render mirrored.**
  Supported `.docx` `flipH` and `flipV` picture flags now draw inline, anchored,
  header and footer pictures mirrored at reference positions and extents,
  keeping surrounding text and layout unchanged. Supported flip flags add no
  skipped-content notices.
- **`.docx` startChars and endChars indent aliases now position paragraphs.**
  Supported `.docx` paragraph indent aliases `startChars` and `endChars` now
  draw matching left and right character indents, placing first and wrapped
  lines at reference positions while explicit `leftChars` and `rightChars`
  entries still win. Ordinary indents and layout stay unchanged, and supported
  aliases add no skipped-content notice.
- **`.docx` decimalEnclosedCircle lists now render circled digit markers.**
  Supported `.docx` list levels using `decimalEnclosedCircle` now draw circled
  digit markers for low and high values while keeping literal marker text,
  suffixes and indents. These lists no longer add skipped-content notices, while
  surrounding list layout stays unchanged.
- **`.docx` start and end tab stop aliases now act as left and right tab stops.**
  Supported `.docx` tab stops stored as `start` or `end` now position following
  text and leaders at reference positions, matching left and right stops.
  Ordinary tab stops and surrounding layout stay unchanged, and supported
  aliases add no skipped-content notice.
- **`.docx` widow control now keeps or allows single-line paragraph page splits.**
  Supported `.docx` paragraphs with `w:widowControl` on (the default) now move
  whole when one line would be stranded at a page edge, while explicit off
  settings allow one line on the first page and the rest on the next. Page
  breaks, lines and baselines match the reference, and supported settings add
  no skipped-content notice.
- **`.docx` decimal-zero and none list formats now render their markers.**
  Supported `.docx` list levels using `decimalZero` now draw leading-zero
  markers, and `none` levels replace placeholders with empty text while keeping
  literal marker text and indents. Lists with these formats no longer add
  skipped-content notices, while surrounding list layout stays unchanged.
- **`.docx` table and cell border start and end aliases now draw their edges.**
  Supported `.docx` `w:start` and `w:end` entries in table and cell border
  elements now draw left and right border lines at reference positions, widths,
  colours and styles, winning over left and right entries when both exist.
  Surrounding table layout stays unchanged, and supported aliases add no
  skipped-content notice.
- **`.docx` line-unit paragraph spacing now positions paragraphs like the reference.**
  Supported `.docx` `beforeLines` and `afterLines` spacing now adds reference
  vertical gaps in body, table cell, header and footer paragraphs, with explicit
  twip spacing taking precedence when both forms exist. Ordinary spacing stays
  unchanged, and supported line-unit spacing adds no skipped-content notice.
- **`.docx` character-unit hanging indents now position paragraphs like the reference.**
  Supported `.docx` `w:hangingChars` paragraphs now draw first and
  continuation lines in body, table cell, header and footer text at reference
  positions, including combined character left indents. Twip hanging and
  first-line indents stay unchanged, and supported character hanging indents
  add no skipped-content notice.
- **`.docx` run character scaling now stretches and condenses text.**
  Supported `.docx` runs with stored horizontal scaling now draw expanded or
  condensed in body, wrapped, table cell, header and footer text, with following
  fragments and line wraps at reference positions. Default runs and line heights
  stay unchanged, and supported scaling adds no skipped-content notice.
- **`.docx` content controls wrapping table cells now render in the table grid.**
  Supported `.docx` table cells wrapped in content controls now draw in the
  matching grid columns with reference widths, positions, margins and row
  heights beside ordinary cells. Supported cell-level controls, including
  nested controls, no longer add skipped-content notices, while surrounding
  table layout stays unchanged.
- **`.docx` block and table customXml wrappers now render their content.**
  Supported `.docx` `customXml` wrappers around body paragraphs and tables,
  table rows, table cells, cell paragraphs and header and footer paragraphs now
  draw their content at reference positions and row heights. Supported wrappers
  no longer add skipped-content notices, while data binding and custom XML parts
  keep existing handling.
- **`.docx` table cell margin start and end aliases now position cells.**
  Supported `.docx` `start` and `end` margin aliases in table and cell margin
  elements now resolve to left and right margins, drawing cell text at the
  matching reference positions. Explicit left and right entries still take
  precedence when both exist, and surrounding table layout stays unchanged.
- **`.docx` inline smartTag and customXml wrappers now render their runs.**
  Supported `.docx` runs wrapped in inline smartTag or customXml elements in
  body, table cell, header and footer paragraphs now draw as ordinary text at
  reference positions and line breaks. Supported inline wrappers no longer add
  skipped-content notices, while block-level customXml and wrapper properties
  keep existing handling.
- **`.docx` table rows inside content controls now render in the table grid.**
  Supported `.docx` table rows wrapped in content controls now draw their cells
  in the matching grid columns with reference widths, positions and row
  heights beside ordinary rows. Supported row-level content controls no longer
  add skipped-content notices, while surrounding table layout stays unchanged.
- **`.docx` content controls now render their supported content.** Supported
  `.docx` content controls wrapping body paragraphs, inline runs, table cell
  paragraphs and header or footer paragraphs now render their content at the
  same positions as ordinary content. Supported content controls no longer add
  skipped-content notices, while surrounding layout stays unchanged.
- **`.docx` character-unit right indents now use paragraph font size.**
  Supported `.docx` paragraphs with `rightChars` indents now wrap lines at
  positions converted from hundredths of a character using the paragraph mark
  font size, overriding stored twip right indents when both are present.
  Wrapping, other indents and surrounding layout stay unchanged, and supported
  character right indents draw without skipped-content notices.
- **`.docx` list label justification now applies with space and no suffixes.**
  Supported `.docx` centered and right-justified list labels with space or
  nothing suffixes now align at numeric reference positions, counting the
  suffix space in the aligned label width. Left-aligned labels, tab-suffix
  alignment, list text placement and surrounding layout stay unchanged, and
  supported suffix-justified labels draw without skipped-content notices.
- **`.docx` character-unit left and first-line indents now use paragraph font
  size.** Supported `.docx` paragraphs with `leftChars` or `firstLineChars`
  indents now draw at positions converted from hundredths of a character using
  the paragraph mark font size, overriding stored twip indents when both are
  present. Wrapping, ordinary twip indents and surrounding layout stay
  unchanged, and supported character indents draw without skipped-content
  notices.
- **`.docx` table rows now align correctly with gridBefore and gridAfter
  offsets.** Supported `.docx` table rows that skip leading grid columns now
  draw their cells in the matching table columns, and rows that skip trailing
  columns keep trailing grid columns empty, matching LibreOffice positions.
  Ordinary rows, surrounding layout and text positions stay unchanged, and
  supported grid offset rows draw without skipped-content notices.
- **`.docx` list labels now align centered or right at the first-line indent.**
  Supported `.docx` numbered list levels with center or right justification now
  draw markers centered on or ending at the first-line indent while following
  list text stays at the left indent, matching LibreOffice positions. Existing
  left-aligned lists, wrapping and surrounding layout stay unchanged, and
  supported justified labels draw without skipped-content notices.
- **`.docx` thick and heavy underlines now draw heavier decoration.** Supported
  `.docx` runs stored with thick, dottedHeavy, dashedHeavy, dashLongHeavy or
  wavyHeavy underline values now keep their solid, dotted, dashed or wavy
  pattern with thicker decoration in body, table cell, header and footer text.
  Ordinary underline styles and layout stay unchanged, and supported heavy
  underlines draw without skipped-content notices.
- **`.docx` word-only underlines now underline words without marking spaces.**
  Supported `.docx` runs stored with the words underline style now draw
  underline decoration under each word segment while leaving spaces unmarked in
  body, table cell, header and footer text, honoring stored underline colours.
  Line breaks, positions and surrounding layout stay unchanged, and supported
  word-only underlines draw without skipped-content notices.
- **`.docx` distributed paragraphs now stretch all lines to the text width.**
  Supported `.docx` paragraphs with distributed alignment now stretch every
  line with spaces, including the final line, to the full text width like
  LibreOffice while justified paragraphs keep their final line at natural width.
  Line breaks, baselines and surrounding layout stay unchanged, and supported
  distributed paragraphs draw without skipped-content notices.
- **`.docx` keep-with-next paragraphs now stay with their following table.**
  Supported `.docx` body paragraphs marked keep-with-next before a table now
  move to the next page with the table's first row when they do not fit
  together, including chained keep-with-next headings, matching LibreOffice
  page distribution and baselines. Existing paragraph and table pagination
  stays unchanged, and supported groups draw without skipped-content notices.
- **`.docx` page gutters now shift document content.** Supported `.docx` page
  gutter margins now shift body text, tables and headers right for left
  gutters, or shift headers and body text down when gutter at top is enabled,
  matching LibreOffice while preserving page size, other margins and footer
  position. Supported page gutters render without skipped-content notices.
- **`.docx` text-offset page borders now draw around text margins.** Supported
  `.docx` sections with page borders offset from text or margins now draw top,
  left, bottom and right edges around the text margins at stored spacing, width
  and colour, keeping page-relative page borders, page geometry and text
  positions unchanged. Supported text-offset page borders draw without
  skipped-content notices.
- **`.docx` heavy and middle-dot tab leaders now draw matching fills.**
  Supported `.docx` tab stops with heavy leaders now draw repeated underscore
  fills and middle-dot leaders draw repeated middle-dot fills up to the stored
  tab target in body, table cell, header and footer paragraphs. Existing dot,
  hyphen and underscore leaders keep their layout, and supported leaders draw
  without skipped-content notices.
- **`.docx` contextual spacing now suppresses same-style paragraph spacing.**
  Supported `.docx` paragraphs with contextual spacing now suppress stored
  spacing after before same-style paragraphs and suppress spacing before when
  both same-style paragraphs carry the flag, matching LibreOffice spacing in
  body text, table cells, headers and footers. Spacing between different
  styles or without the flag stays unchanged, and supported contextual spacing
  draws without skipped-content notices.
- **`.docx` keep-with-next and keep-lines now control page breaks.** Supported
  `.docx` body paragraphs now honor stored keep-with-next and keep-lines flags,
  including inherited paragraph styles and chained keep-with-next paragraphs,
  moving them to the next page with the following paragraph or keeping a
  multi-line paragraph whole like LibreOffice. Ordinary paragraphs keep their
  existing layout and page geometry, and supported keep flags draw without
  skipped-content notices.
- **`.docx` paragraph borders now draw in table cells, headers and footers.**
  Supported `.docx` bordered paragraphs in table cells, headers and footers now
  draw their stored solid, dashed, dotted or double edges at LibreOffice
  positions with matching widths, colours and spacing, preserving cell, story
  and page layout. Supported cell and story paragraph borders draw without
  skipped-content notices.
- **`.docx` dashed, dotted and double page borders now draw matching styles.**
  Supported `.docx` page borders now draw dashed and dotted patterns or double
  parallel lines around every page of each section with stored spacing, width
  and colour, preserving page geometry and text positions. Supported styled
  page borders draw without skipped-content notices.
- **`.docx` solid page borders now draw around section pages.** Supported
  `.docx` sections with solid page borders now draw top, left, bottom and
  right edges around every page at the stored spacing, width and colour,
  preserving page geometry, text positions and surrounding content. Supported
  page borders draw without skipped-content notices.
- **`.docx` table indent now shifts left-aligned tables.** Supported `.docx`
  default and left-aligned tables now shift right by the stored table indent,
  including their borders and cell contents, while center and right aligned
  tables stay positioned by alignment and table widths, wrapping and
  formatting remain unchanged. Supported table indents draw without
  skipped-content notices.
- **`.docx` dashed, dotted and double table borders now draw matching styles.**
  Supported `.docx` table and cell borders now draw dashed and dotted stroke
  patterns and double parallel lines with stored widths, colours and geometry
  while preserving table layout and text positions. Supported styled table
  borders draw without skipped-content notices.
- **`.docx` dashed, dotted and double paragraph borders now draw matching styles.**
  Supported `.docx` paragraph borders now draw dashed and dotted patterns or
  double parallel lines with stored widths, colours and spacing, preserving
  border flow padding, merging matching contiguous paragraphs and leaving text
  positions unchanged. Supported styled borders draw without skipped-content
  notices.
- **`.docx` paragraph borders now draw solid borders around paragraphs.**
  Supported `.docx` solid paragraph border edges now draw around body
  paragraphs with stored widths, colours and spacing, respecting indents and
  paragraph spacing and merging contiguous paragraphs with matching border
  settings while preserving text positions and wrapping. Supported paragraph
  borders draw without skipped-content notices.
- **`.docx` paragraph shading now draws stored backgrounds behind paragraphs.**
  Supported `.docx` clear and solid paragraph shading fills now draw behind
  shaded body, table cell, header and footer paragraphs with stored indents and
  spacing while preserving text positions and wrapping. Supported paragraph
  shading draws without skipped-content notices.
- **`.docx` small caps now draw reduced uppercase lowercase forms.** Supported
  `.docx` small-caps runs now draw lowercase letters as 80%-size uppercase
  glyphs while uppercase letters keep their stored size across body text,
  table cells, headers and footers, preserving bold, italic, colour, highlight
  and reference positions. Supported small-caps runs draw without
  skipped-content notices.
- **`.docx` text position now raises and lowers runs with matching line flow.**
  Supported `.docx` positive and negative `w:position` runs now draw at normal
  glyph size at LibreOffice-calibrated raised or lowered baselines across body
  text, table cells, headers and footers, with affected line boxes and
  following line positions matching the reference. Supported positioned runs
  draw without skipped-content notices.
- **`.docx` tracked moves now draw in table cells and stories.** Supported
  `.docx` moved-from runs in table cells, headers and footers now draw green
  double strike-through and moved-to runs draw green double underlines
  regardless of author while preserving formatting and reference positions.
  Supported cell and story moves draw without skipped-content notices; nested
  and authorless moves remain reported.
- **`.docx` underline colours now draw with the stored decoration colour.**
  Supported `.docx` underlined runs now draw their underlines in the stored
  colour across body text, table cells, headers and footers while preserving
  single, double, dotted, dashed and wavy styles and surrounding bold, italic,
  text colour and highlight formatting. Supported underline colours draw
  without skipped-content notices; theme or tint underline colours and distinct
  underline and strike-through colours on one run remain unsupported.
- **`.docx` superscript and subscript now draw raised and lowered small text.**
  Supported `.docx` superscript and subscript runs now draw at 58% of their
  stored size with raised or lowered baselines in body text, table cells,
  headers and footers while preserving bold, italic, colour, highlight and
  reference positions. Supported runs draw without skipped-content notices;
  raised text from `w:position` and automatic font-feature scripts remain
  unsupported.
- **`.docx` tracked moves now draw green revision marks.** Supported `.docx`
  moved-from body runs now draw green double strike-through and moved-to body
  runs draw green double underline regardless of author, while preserving
  surrounding formatting and reference positions. Supported moves draw without
  skipped-content notices; moves outside body text and malformed or authorless
  moves remain reported.
- **`.docx` dotted, dashed and wavy underlines now draw matching styles.**
  Supported `.docx` body, table cell, header and footer runs stored with
  dotted, dashed or wave underline values now draw dotted, dashed or wavy
  underlines, with heavy variants mapped to their base style while preserving
  bold, colour and reference positions. Supported underline styles draw without
  skipped-content notices; other multi-pattern underline values keep plain
  solid underlines.
- **`.docx` tracked changes now draw in table cells and stories.**
  Supported `.docx` tracked insertions and deletions in table cells, headers
  and footers now draw author-coloured underlines and strike-through matching
  body revision marks while keeping reference layout positions. Supported
  table and story tracked changes draw without skipped-content notices; tracked
  moves and malformed revisions remain reported.
- **`.docx` hidden runs are now omitted from layout.**
  Supported `.docx` body, table cell, header and footer runs stored with hidden
  formatting are omitted so they take no space and surrounding visible text
  wraps and positions at reference points. Supported hidden runs draw without a
  skipped-content notice; direct visible toggles keep runs visible. Hidden
  fields, drawings, list markers and paragraph marks remain out of scope.
- **`.docx` runs now apply stored character spacing.**
  Supported `.docx` body, table cell, header and footer runs stored with
  expanded or condensed character spacing now draw at the stored glyph advances
  and wrap at reference line breaks while preserving bold, italic, colour,
  highlight, shading, underline, strike and caps formatting. Supported spacing
  draws without skipped-content notices; zero or absent spacing keeps normal
  text spacing.
- **`.docx` double-struck runs now draw double strike-through.**
  Supported `.docx` body, table cell, header and footer runs stored with a
  double strikethrough now draw double strike-through while preserving bold,
  italic, underline, colour, highlight and shading formatting and reference
  positions. Supported double-struck runs draw without skipped-content notices;
  single strike-through keeps plain single strike behavior.
- **`.docx` double-underlined runs now draw double underlines.**
  Supported `.docx` body, table cell, header and footer runs stored with a
  double underline now draw a double underline while preserving bold, italic,
  colour, highlight and shading formatting and reference positions. Supported
  double-underlined runs draw without skipped-content notices; other underline
  styles keep plain single underline behavior.
- **`.docx` all-caps runs now draw their text in uppercase.**
  Supported `.docx` body, table cell, header and footer runs stored with
  all-caps formatting now draw uppercase text with uppercase glyph advances,
  reference wrapping and preserved bold, italic, underline, colour, highlight
  and shading formatting. Supported all-caps runs draw without skipped-content
  notices; small caps, field capitals and drawing text remain out of scope.
- **`.docx` shaded runs now draw their stored fill backgrounds.**
  Supported `.docx` body, table cell, header and footer runs stored with solid
  or clear shading fills now draw the fill colour behind their text while
  keeping run formatting and reference positions. Supported shading fills draw
  without skipped-content notices; `auto`, missing, invalid and pattern fills
  leave text unshaded.
- **`.docx` highlighted runs now draw their stored background colours.**
  Supported `.docx` body, table cell, header and footer runs stored with
  standard Word highlight colours now draw the matching colour behind their
  text while keeping run formatting and reference positions. Supported
  highlights draw without skipped-content notices; `none` and unknown highlight
  values leave text unhighlighted.
- **`.docx` page numbers now draw ordinal and text formats.**
  Supported `.docx` sections with ordinal, cardinal-text or ordinal-text page
  numbering now draw `PAGE` fields as English ordinals or title-case number
  words in headers and footers while preserving section restarts, continuation
  and decimal `NUMPAGES` totals. Supported formats draw without skipped-content
  page-number notices; other unsupported formats remain reported.
- **`.docx` tab stops now inherit and clear across paragraph styles.**
  Supported `.docx` paragraphs now combine custom tab stops inherited from
  paragraph styles with directly stored tab stops, and clear entries remove the
  inherited stop at the cleared position while style-only stops remain. Tabbed
  text keeps reference positions and supported inherited stops draw without
  skipped-content notices.
- **`.docx` lists now draw ordinal and text number formats.**
  Supported `.docx` list levels stored with ordinal, cardinal-text and
  ordinal-text formats now draw English ordinal suffixes and spelled-out
  number words in title case, keeping counters, wrapping and indentation at
  reference positions. Supported formats draw without skipped-content numbering
  notices; other unsupported list formats remain reported.
- **`.docx` bar tab stops now position text at their stored stops.**
  Supported `.docx` paragraphs with bar tab stops now advance following tabbed
  text to the stored bar position and order bar stops with other custom tab
  stops, preserving surrounding layout. Supported bar tab stops draw without
  skipped-content notices; heavy and middle-dot tab leaders remain unsupported.
- **`.docx` tracked insertions and deletions now draw revision marks.**
  Supported `.docx` inserted body runs draw underlined in their author's
  markup colour and deleted body runs draw struck through in that author's
  colour, preserving surrounding run formatting and reference layout. Supported
  tracked insertions and deletions no longer raise skipped-content notices;
  tracked moves and malformed revisions remain reported.
- **`.docx` vertically merged table rows now split across pages.**
  Supported `.docx` rows containing vertically merged cells now split at line
  boundaries across pages, continuing the merged cell's lines, borders and
  shading on every page slice and keeping later merged continuation rows
  aligned. Supported vertically merged split rows draw without skipped-content
  notices; rows marked `cantSplit` or with exact heights stay whole.
- **`.docx` default tab stops now follow the document setting.**
  Supported `.docx` tabs without a custom stop now advance by the stored
  default tab stop interval in body paragraphs, table cells, headers and
  footers, falling back to the standard interval when the setting is absent or
  invalid. Supported default tabs draw without skipped-content notices; custom
  stops, decimal stops and leaders keep their stored behavior.
- **`.docx` tight and through wrapped pictures now draw and wrap text.**
  Supported anchored `.docx` PNG/JPEG pictures stored with tight or through
  wrapping draw at stored extents and positions and wrap overlapping lines and
  following paragraphs beside their rectangular bounds using stored distances.
  Supported tight and through wrapped pictures no longer raise skipped-content
  drawing notices; one-sided or largest square wrapping and custom
  non-rectangular wrap contours remain out of scope.
- **`.docx` table rows now split across pages when permitted.**
  Long `.docx` table rows without `cantSplit` or an exact height now split at
  line boundaries across pages, continue their cell lines, borders, shading and
  padding, and repeat stored header rows on continuation pages. Rows marked
  `cantSplit` or with an exact height stay whole and move to the next page.
  Supported split rows draw without skipped-content notices.
- **`.docx` paragraphs now draw decimal tab stops and stored tab leaders.**
  Supported `.docx` decimal tab stops align numbers on the decimal point and
  whole values by their right edge, and stored dot, hyphen and underscore
  leaders fill tab gaps with repeated characters while keeping following text
  at reference positions. Supported decimal stops and leaders draw without
  adding skipped-content notices.
- **`.docx` lists now draw stored space and no-suffix markers and legal numbering.**
  Supported `.docx` list levels with space or no suffix draw their markers with
  the stored spacing and wrapping, and legal list levels render every numbered
  placeholder in decimal while non-legal levels keep their stored formats.
  Supported suffixes and legal levels no longer raise skipped-content numbering
  notices; unsupported suffix values remain reported.
- **`.docx` sections now draw restarted and formatted page numbers.**
  Supported `.docx` section page-number formats (decimal, upper and lower
  Roman, upper and lower letter) and positive page-number restarts now resolve
  `PAGE` fields per section and choose even and odd headers and footers from
  the displayed page number; `NUMPAGES` stays the decimal physical total.
  Unsupported formats fall back to decimal and malformed restarts are ignored
  with a skipped-content notice.
- **`.docx` stored-result fields now draw without skipped-content notices.**
  Supported body and header/footer stored-result fields in `.docx` files draw
  their stored result text and formatting in place, including document
  information, reference and link, form text, merge, fill-in, macro-button,
  user, date/time, sequence, style-reference, section-page, document-variable,
  table-of-contents, embedded, control and body page fields. Header and footer
  `PAGE` and `NUMPAGES` fields stay dynamic. Supported fields no longer raise
  skipped-content field notices; unsupported, malformed and resultless fields
  remain reported, links, macros and controls stay non-interactive, and the
  viewer remains read-only.
- **`.docx` pictures now draw their stored crops and rotations.**
  Supported inline, anchored and header/footer PNG/JPEG pictures in `.docx`
  files draw cropped to their stored sides and rotated at their stored angles,
  preserving reference line flow, wrapping, header/footer repetition and page
  layout. Supported crops and rotations no longer appear in the skipped-content
  notice; malformed or unsupported crop and rotation values are reported while
  surrounding content still draws.
- **`.docx` header and footer pictures now draw with their stories.**
  Supported inline and anchored PNG/JPEG pictures in `.docx` headers and
  footers draw at stored extents and positions behind or in front of text on
  every page using that story, preserving header/footer/body layout and page
  fields. Supported header and footer pictures no longer raise skipped drawing
  notices; tables, unsupported wraps or drawings, unsupported formats and
  missing pictures remain reported.
- **Legacy `.doc` stored-result fields now draw across body and headers/footers without notices.**
  Supported legacy `FILLIN`, `MACROBUTTON`, `MERGEFIELD`, `USERNAME`,
  `CREATEDATE`, `SAVEDATE`, `DATE`, `TIME`, `PRINTDATE`, `SEQ`, `STYLEREF`,
  `SECTIONPAGES`, `DOCVARIABLE`, `TOC`, `EMBED` and `CONTROL` fields with
  stored results draw their result text and formatting in body and header/footer
  stories and no longer raise skipped-content field notices. Malformed fields,
  fields without stored results, unsupported form/drawing fields and
  `.docx` fields remain reported; links, macros and controls stay
  non-interactive and the viewer remains read-only.
- **Legacy `.doc` header and footer reference and link fields now show stored results without notices.**
  Supported legacy header and footer `REF`, `PAGEREF` and `HYPERLINK` fields
  with stored results draw their bookmark, page-reference and link result text
  and no longer raise skipped-content field notices. Malformed fields, fields
  without stored results, style-reference, sequence, section-pages, date/time,
  embedded, private and other unsupported fields remain reported; links stay
  non-interactive and dynamic reference updates remain out of scope.
- **Legacy `.doc` body form text fields now show stored results without notices.**
  Supported legacy body `FORMTEXT` fields with stored results draw their filled
  text and formatting and no longer raise skipped-content field notices.
  Malformed fields, fields without stored results, checkbox, dropdown, control,
  fill-in and other unsupported fields remain reported; form fields stay
  non-interactive and the viewer remains read-only.
- **The demo header no longer shows a Save button.**
  The demo header now contains only the Open document control, making clear
  that opendoc is a read-only viewer with no edit, save or export capability.
  README now states the read-only boundary explicitly.
- **Legacy `.doc` body reference fields now show stored results without notices.**
  Supported legacy body `REF` and `PAGEREF` fields with stored results draw
  their bookmark text and page reference text and no longer raise
  skipped-content field notices. Malformed fields, fields without stored
  results, date/time, style-reference, sequence, table-of-contents, form,
  macro, embedded and other unsupported fields remain reported; dynamic
  reference updates remain out of scope.
- **Legacy `.doc` header and footer document-information fields now show stored results without notices.**
  Supported legacy header and footer `TITLE`, `SUBJECT`, `AUTHOR`,
  `LASTSAVEDBY`, `FILENAME` and `DOCPROPERTY` fields with stored results draw
  their result text on every page and no longer raise skipped-content field
  notices. Malformed fields, fields without stored results, date/time,
  reference, form, macro, embedded and other unsupported fields remain
  reported; dynamic updates remain out of scope.
- **Legacy `.doc` body document-information fields now show stored results without notices.**
  Supported legacy body `TITLE`, `SUBJECT`, `AUTHOR`, `LASTSAVEDBY`, `FILENAME`
  and `DOCPROPERTY` fields with stored results draw their result text and no
  longer raise skipped-content field notices. Malformed fields, fields without
  stored results, date/time, reference, form, macro, embedded and other
  unsupported fields remain reported; dynamic updates remain out of scope.
- **Legacy `.doc` body page fields now show stored page results without notices.**
  Supported legacy body `PAGE` and `NUMPAGES` fields with stored results draw
  their page number and total page count at the reference positions and no
  longer raise skipped-content field notices. Body page fields without stored
  results and other unsupported body fields remain reported; dynamic body page
  field updates remain out of scope.
- **Legacy `.doc` rotated header and footer pictures now draw on every page.**
  Supported legacy inline rotated header and footer pictures draw inside their
  story lines and grow the header or footer block as stored, while anchored
  rotated pictures with stored crops draw at the reference rotated crop boxes
  on every page alongside footer text and `PAGE`/`NUMPAGES` fields. Supported
  rotated header and footer pictures no longer raise skipped field or drawing
  notices; inline rotated header/footer crops and `.docx` header/footer
  rotation remain out of scope.
- **Legacy `.doc` cropped rotated inline pictures now draw within text flow.**
  Supported legacy inline PNG and JPEG pictures with stored rotation and crop
  fractions draw at the reference cropped rotated inline boxes, show the stored
  cropped portion within the visible rotated inline frame, advance surrounding
  text by the visible rotated width, keep line heights and following paragraph
  baselines, and no longer raise skipped field or drawing notices. Inline
  rotated pictures in header/footer stories and `.docx` inline rotation remain
  out of scope.
- **Legacy `.doc` inline rotated pictures now draw and reflow their lines.**
  Supported legacy inline PNG and JPEG pictures with stored rotations draw at
  the reference rotated inline boxes, advance surrounding text by the rotated
  box width, expand mixed text-and-picture and image-only line heights, keep
  following paragraph baselines and page layout, and no longer raise skipped
  field or drawing notices. Inline rotation combined with crops, rotated
  header/footer inline pictures and `.docx` inline rotation remain out of
  scope.
- **Legacy `.doc` cropped rotated anchored pictures now draw their stored crops.**
  Supported legacy anchored PNG and JPEG pictures with stored rotation and crop
  fractions draw at the reference rotated crop image boxes, show the stored
  cropped portion within each rotated anchored frame, keep behind or in-front
  ordering and wrap text around the visible rotated frame, and no longer raise
  the skipped-content notice. Inline rotation, `.docx` rotation and rotated
  header/footer picture layout remain out of scope.
- **Legacy `.doc` wrapped rotated anchored pictures now wrap text around rotated boxes.**
  Supported legacy anchored PNG and JPEG pictures with stored rotation and
  square, tight, through or top-and-bottom wrapping draw at the rotated
  bounding box, align by stored margins, use LibreOffice default wrap distances
  when stored distances are omitted, and wrap overlapping text around the box.
  Supported wrapped rotations no longer raise the skipped-content notice;
  crop-combined rotated anchors, inline rotation and `.docx` rotation remain out
  of scope.
- **Legacy `.doc` tracked insertions and deletions now draw revision marks.**
  Supported legacy inserted body runs draw with their author's markup colour and
  underline, and deleted body runs draw with their author's markup colour and
  strike-through while surrounding text formatting and page layout stay
  unchanged. Supported run revisions no longer appear in the skipped-content
  notice; paragraph-mark and table-row revisions, other revision forms and
  `.docx` tracked changes remain out of scope.
- **Legacy `.doc` anchored pictures now draw at stored rotation angles.**
  Supported no-wrap legacy anchored PNG and JPEG pictures with stored rotation
  angles draw around their anchor frame center with the rotated bounding box,
  preserving anchor positions, behind/in-front ordering and surrounding text.
  Wrapped or crop-combined rotated anchors, inline rotation and `.docx`
  rotation remain out of scope.
- **Legacy `.doc` anchored pictures now draw their stored crops.**
  Supported legacy anchored PNG and JPEG pictures with stored top, bottom,
  left or right crop fractions draw the cropped portion within their anchor
  frame while keeping anchor positions, behind/in-front ordering, wrap bands
  and surrounding text unchanged. Malformed crops remain reported; picture
  rotation and `.docx` cropping remain out of scope.
- **Legacy `.doc` inline pictures now draw their stored crops.**
  Supported legacy inline PNG and JPEG pictures with stored left, right, top
  and bottom crops draw the cropped portion within its frame, and surrounding
  text and line flow use that frame. Crop amounts leaving no visible area are
  reported as malformed picture data; anchored picture cropping, picture
  rotation and `.docx` cropping remain out of scope.
- **Legacy `.doc` lists now draw ordinal and English text markers.**
  Supported legacy list levels stored with ordinal, cardinal-text or
  ordinal-text number formats draw markers such as `1st`, `2nd`, `One`,
  `Twenty-one`, `First` and `Twenty-first` with the stored indents, suffix
  spacing, marker styles and counters. Unsupported list forms remain reported
  in the skipped-content notice.
- **Legacy `.doc` page fields now use stored page number formats.**
  Supported legacy section headers and footers render `PAGE` fields in the
  section's stored decimal, upper or lower Roman, or upper or lower letter
  format while page numbering continues across sections and `NUMPAGES` stays a
  decimal whole-document count. Unsupported stored formats draw decimal page
  numbers and are reported in the skipped-content notice.
- **Legacy `.doc` sections now restart page numbers at stored starts.**
  Supported legacy next-page sections with a stored page number restart show
  restarted `PAGE` numbers in headers and footers, later sections without a
  restart continue the sequence, and even and odd header and footer variants
  follow the displayed page number. Layout geometry and total page counts stay
  unchanged. Non-decimal page number formats and section breaks other than next
  page remain out of scope.
- **Legacy `.doc` header and footer lists now draw their stored markers.**
  Supported legacy header and footer story lists draw bullet, numbered and
  lettered markers with stored formats, suffixes, indents and per-story
  numbering, repeating on every page using the story. Missing, unsupported or
  overridden story lists and other unsupported header/footer content remain
  reported.
- **Legacy `.doc` wrapped header and footer pictures now draw with their stories.**
  Supported legacy header and footer stories draw square, top-and-bottom, tight
  and through wrapped anchored PNG and JPEG pictures at their stored extents and
  positions on every page using the story, repeating with stored text and page
  fields without moving header, footer or body text. Unsupported wrap codes,
  other drawings, header/footer tables and malformed pictures remain reported.
- **Legacy `.doc` tables now split rows with vertically merged cells across pages.**
  Supported legacy table rows containing vertically merged cells continue their
  cell lines and merged-cell borders and shading across pages instead of moving
  whole, while exact-height, stored-height and non-splitting rows stay whole and
  following rows keep their reference positions.
- **Legacy `.doc` tab stops now draw their stored dot, hyphen and underscore leaders.**
  Supported legacy paragraphs fill the gap before leader tab stops with
  repeated leader characters while keeping following text at the stop position
  and leaving tabs without leaders unchanged. Bar tab stops and other leader
  styles remain unsupported.
- **Legacy `.doc` tight and through wrapped pictures now draw with wrapped text.**
  Supported legacy body pictures stored with tight or through wrap keep their
  stored extents and positions while nearby lines and following paragraphs wrap
  beside their bounding box. Floating shapes, text boxes and wrapped header or
  footer pictures remain reported.
- **Legacy `.doc` lists now use stored marker suffixes and legal numbering.**
  Supported legacy lists place markers with a tab, a space, or no separator
  and wrap continuation lines at the stored list text indent. Legal list
  levels render every placeholder in decimal form while non-legal levels keep
  their stored formats. Symbol bullets, other number formats and overrides
  remain reported.
- **Legacy `.doc` paragraphs now align text at stored decimal tab stops.**
  Supported legacy paragraphs align a tabbed number's decimal point, or a
  whole number's trailing edge, at stored decimal tab stops and continue
  following text after it. Decimal stops combine in order with left, centre
  and right custom stops and fall back to the next applicable or default stop.
  Bar tab stops and tab leader styles remain unsupported.
- **Legacy `.doc` text runs now apply their stored named character styles.**
  Supported legacy runs use named character styles for font family, size,
  bold, italic, underline, strike and colour, inherit unset properties through
  base character-style chains, and let direct run formatting override style
  properties without changing text layout or notices. Named table and list
  styles, theme fonts and colours, paragraph style character links and latent
  styles remain unsupported.
- **Legacy `.doc` tables now split rows, follow exact heights and align as stored.**
  Supported legacy table rows that allow splitting continue their cell text,
  borders and shading across pages, while non-splitting rows stay whole and
  repeated header rows continue on later pages. Exact-height rows use their
  stored fixed height, minimum-height rows keep growing, and tables place
  themselves left, centred or right as stored without rescaling column widths.
  Vertical-merge row splitting, nested or floating tables, autofit width
  recalculation and table styles remain unsupported.
- **Legacy `.doc` header and footer pictures now draw with their stories.**
  Supported legacy header and footer inline PNG and JPEG pictures and no-wrap
  anchored pictures draw on every page that uses their header or footer story
  at their stored extents and page or margin positions, behind or in front of
  text, alongside stored header/footer text and `PAGE`/`NUMPAGES` fields,
  without changing layout positions or adding a skipped-content notice.
  Wrapped anchored header/footer pictures, other drawings or shapes,
  header/footer tables and malformed or unsupported pictures remain reported.
- **Legacy `.doc` body fields now draw their stored result text.**
  Supported legacy body `IF`, `HYPERLINK` and `QUOTE` fields keep their stored
  result text and run formatting in place without showing the field
  instruction or a skipped-content fields notice, while surrounding text and
  layout stay unchanged. Dynamic or structural fields (page and page-count,
  date/time, references, tables of contents, embedded objects, macros, forms,
  other field codes and fields without a stored result) remain reported in the
  skipped-content notice.
- **Legacy `.doc` paragraphs now apply their stored named paragraph styles.**
  Supported legacy paragraphs use stored paragraph style alignment, spacing,
  indents, line spacing and tab stops plus style character size, bold, italic,
  underline, strike and colour, inheriting unset properties through base-style
  chains and letting direct paragraph and character formatting override the
  style. Named character and table styles, theme fonts and colours, and latent
  styles remain unsupported.
- **Legacy `.doc` paragraphs now use their stored custom tab stops.**
  Supported legacy paragraphs advance tab characters to stored left, centre
  and right custom tab stops in order, fall back to default tab intervals when
  none are stored, and keep text wrapping, positions and notices unchanged
  across body, table, list and header/footer paragraphs. Decimal or bar tab
  stops and leader styles remain unsupported.
- **Legacy `.doc` text runs now draw with their stored colours.**
  Supported legacy runs use stored palette or explicit RGB colours alongside
  their stored font, size, bold, italic, underline and strike, across
  paragraphs, table cells, lists and headers/footers, without changing text
  layout or notices. Named style colours beyond the normal style, highlights,
  theme colours and underline colours remain out of scope.
- **Legacy `.doc` square-wrapped pictures now wrap text beside them.**
  Supported legacy anchored PNG and JPEG pictures with stored square wrapping
  draw at their stored extents and clearances, narrowing lines beside left and
  right margin pictures and splitting lines across free segments around
  mid-column pictures for centered, right-aligned and justified paragraphs,
  while following paragraphs and later pages return to full width. Tight or
  through wrapped pictures, other shapes and text boxes, pictures in headers or
  footers, unsupported image formats and malformed picture records remain in
  the skipped-content notice.
- **Legacy `.doc` top-and-bottom wrapped pictures now move text below their band.**
  Supported legacy anchored PNG and JPEG pictures with stored top-and-bottom
  wrap draw at their stored extents and clearances, keep lines that fit above
  in place, move overlapping lines and following paragraphs below the picture
  band, and leave later pages at their reference positions. Square, tight or
  through wrapped pictures, other shapes and text boxes, pictures in headers or
  footers, unsupported image formats and malformed picture records remain in
  the skipped-content notice.
- **Legacy `.doc` anchored PNG and JPEG pictures now draw at their stored positions.**
  Supported legacy anchored pictures with no text wrap draw at their stored
  page or margin offsets or alignments, behind or in front of text, without
  changing the flow of surrounding text. Wrapped or floating legacy pictures,
  other shapes and text boxes, pictures in headers or footers, unsupported
  image formats and malformed picture records remain in the skipped-content
  notice.
- **Legacy `.doc` tables now keep their stored padding, borders, shading, merges and row layout.**
  Supported top-level legacy tables draw their stored cell padding, borders,
  shading colours, vertical alignment, minimum row heights, repeated header
  rows, horizontal spans and vertical merges, with rows at the reference
  positions and header rows repeated on continuation pages. Floating and
  nested legacy tables, row splitting, exact-height row rules and table
  alignment remain unsupported or skipped.
- **Legacy `.doc` inline PNG and JPEG pictures now draw in their paragraphs.**
  Supported legacy inline pictures use their stored extents and embedded PNG
  or JPEG bytes, register their image assets, and let surrounding text and
  lines flow around them. Anchored or floating shapes, pictures in
  headers/footers, other image formats and malformed or missing picture records
  remain in the skipped-content notice.
- **Legacy `.doc` next-page sections now keep their own page layout and headers.**
  Supported multi-section legacy documents draw each next-page section with its
  stored page size, orientation, margins and header/footer distances, draw that
  section's stored headers and footers (using the previous section's when a
  section stores none), and count `PAGE` and `NUMPAGES` fields across the whole
  document. Unsupported section break types remain in the skipped-content
  notice.
- **Legacy `.doc` headers and footers now show their stored text and page numbers.**
  Supported single-section legacy documents draw default, first-page and
  even-page headers and footers at their stored distances with stored paragraph
  and character formatting, and resolve `PAGE` and `NUMPAGES` fields on every
  page. Other fields and unsupported header/footer content remain in the
  skipped-content notice.
- **Legacy `.doc` lists now keep nested levels and letter or Roman numbering.**
  Supported legacy lists at any stored level use their stored bullet, decimal,
  upper or lower letter, or upper or lower Roman markers, resolve parent
  placeholders from running counters, restart deeper levels when a higher
  level advances, and apply each level's marker style, indent and tab stop.
  Unsupported legacy list forms remain in the skipped-content notice.
- **Legacy `.doc` bullet and decimal lists now show their markers.** Supported
  single-level legacy list paragraphs draw their stored bullet or decimal
  marker starting at the stored number at the stored indent, with marker run
  properties merged over the base style and text aligned by the stored tab.
  Unsupported legacy list forms remain in the skipped-content notice.
- **Legacy `.doc` tables now keep their cells and columns.** Cells of a
  supported top-level legacy table appear side by side in their stored columns
  with wrapping cell text, default cell margins, stored paragraph and
  character formatting and paragraphs before and after in place. The existing
  legacy fixture's table is now laid out, leaving its unsupported list in the
  skipped-content notice. Merged cells, borders, shading, custom margins,
  stored row heights, nested and floating legacy tables are not applied.
- **Legacy `.doc` files now open.** A Word 97-2003 binary `.doc` now shows its
  stored pages with paragraph text, stored page size and margins, alignment,
  spacing, line spacing, indents and basic font family, size, bold, italic,
  underline and strike runs. OOXML files named `.doc` open as `.docx`. Legacy
  tables, lists, pictures, fields, headers/footers, columns, notes, comments,
  tracked changes and extra sections are named in the skipped-content notice.
  Named paragraph styles beyond the default style, colours, borders and other
  formatting are not applied.
- **Text now splits around mid-column anchored pictures.** A square-wrapped
  picture inside the text column now lets lines and following paragraphs fill
  the free space on its left and continue on its right on the same baseline,
  honoring stored side distances and per-side alignment or justification.
  Full-width lines above and below and later pages keep their layout. One-sided
  and largest square wrap, tight and through wrapping stay in the
  skipped-content notice.
- **Text wraps beside margin-edge anchored pictures.** A square-wrapped picture
  against the left or right margin now lets lines and following paragraphs wrap
  beside it in the free space, respecting stored side, top and bottom
  distances. Lines above and below it and later pages keep their normal width.
  Tight, through, one-sided and mid-column square wrapping stay in the
  skipped-content notice.
- **Text wraps around top-and-bottom anchored pictures.** A supported picture
  stored with top-and-bottom wrapping now pushes lines that reach it and the
  paragraphs that follow below its vertical band, keeping the stored clearances
  above and below. Lines that fit above it and later pages keep their layout.
- **Anchored pictures are now drawn.** Embedded PNG/JPEG pictures anchored to
  a page with no text wrap appear at their stored offset or alignment relative
  to the page or margins, behind the text when stored behind it and in front
  otherwise, without changing text flow. Wrapped or unsupported anchors stay
  in the skipped-content notice.
- **Multiple sections now open with their own page layout and headers.** A
  next-page section break starts a new section with its own page size and
  orientation, margins, header/footer distances and headers/footers, including
  first-page and even-page variants per section. Sections without their own
  header/footer inherit the previous section's, and `PAGE` and `NUMPAGES`
  count pages across the whole document. Unsupported section break types stay
  in the skipped-content notice.
- **First-page and even-page headers and footers are selected per page.** A
  document can now show its stored first-page header and footer on page 1 when
  a different first page is requested, and use even-page headers and footers
  on even pages when alternating headers are enabled, keeping the default
  variant on the remaining pages. `PAGE` and `NUMPAGES` fields resolve in every
  selected variant. Missing, malformed or unknown header/footer references stay
  in the skipped-content notice.
- **Inline pictures are now drawn.** A supported inline PNG or JPEG picture is
  drawn from the document's embedded media at its stored width and height,
  follows text flow, wraps with its line and moves with it across pages. The
  viewer keeps image data in memory and revokes its URLs when the document
  changes or closes. Anchored or floating drawings, unsupported or missing
  images and pictures inside headers or footers stay in the skipped-content
  notice.
- **Headers, footers and page numbers are now drawn.** Default headers and
  footers appear on every page at their stored distances and keep their
  alignment and formatting. `PAGE` and `NUMPAGES` fields in simple or complex
  form show the current page and total page count, updating on every page.
  Page-specific headers and footers, unsupported fields and header/footer
  tables or drawings stay in the skipped-content notice.
- **Bulleted and numbered lists now show their markers.** List paragraphs keep
  their stored numbering instead of appearing as plain text: bullets, decimal,
  letter and Roman formats, multi-level patterns, starting values and
  overrides, nested indentation, wrapped lines aligned with the list text,
  lists inside table cells, and numbering continued across page breaks.
  Unsupported or missing list definitions still draw their text and are named
  in the skipped-content notice.
- **Tables in a Word document are drawn.** A document with top-level tables
  now shows them on its pages instead of only naming them as skipped: stored
  column widths, wrapping cell text, cell margins, vertical alignment,
  shading, borders, stored row heights, horizontal spans, vertical merges,
  rows that continue on the next page and header rows repeated at the top of
  that page. Nested tables and floating tables are still listed in the
  skipped-content notice.
- **The demo uses the same shell as opencell.** A 44px header holds the
  `opendoc` title, an Open document button and a disabled Save document button
  (the viewer is read-only), with the empty state centred in the remaining
  space.
- **A simple Word document now opens as pages.** `OpendocViewer` reads a `.docx`
  in the browser and draws its pages positioned to match the LibreOffice 26.8
  reference: page size and margins, aligned and justified paragraphs,
  bold/italic/underline/strike, spacing, line spacing, indents, tab stops,
  explicit and automatic page breaks. Tables and other unsupported content does
  not stop the document opening; the viewer says what it skipped.
  Unreadable files and unsupplied fonts are refused with a reason. The file
  never leaves the tab.
- **opendoc starts.** A new Word document component for React apps: it will open
  `.docx` and legacy `.doc` files by reading and laying out the pages itself in
  the browser, against a LibreOffice 26.8 reference. The repository is set up on
  a Vite+ toolchain, and the first layout work arrives in the next change.
