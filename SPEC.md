# Docs: features, controls and accessors

Status: **have** = built and tested, **now** = built in this round, **next** = planned, **no** = deliberately left out.
Goal: whatever a person does in Google Docs or Word on a `.docx`, the Copilot can do through a named tool, and
it can first *look* at the document through a named accessor, without a terminal or a script.

## Rules for every tool
1. Works only inside the folders the person allowed; read-only folders refuse a change with a plain sentence.
2. A change patches the file in place (what the app does not touch stays byte for byte), is saved through the SDK so it can be kept or undone, and says what it did and what it could not do.
3. Paragraph numbers are the ones from `doc_read` / `doc_outline` as the file was *before* the call.
4. A tool never guesses: unsupported input (merged cells, a table inside a table) is reported, not half done.

## Accessors (the Copilot reads)
| Tool | Gives | Status |
|---|---|---|
| `docs_list` | the .docx files in allowed folders | have |
| `doc_read` | numbered paragraphs with kind, table cell, pictures, notes and comments | have |
| `doc_read` with `formatting: true` | the same, plus each paragraph's font, size, colour, alignment, spacing | now |
| `doc_outline` | headings and the Title as a tree: level, text, paragraph number | now |
| `doc_find` | every place a word or phrase occurs: paragraph number and a line of context; case option | now |
| `doc_stats` | words, characters, paragraphs, headings, tables, pictures, links, comments, footnotes, page size | now |
| `doc_tables` | a table as a grid of cell text, with the paragraph number of each cell | now |
| `doc_comments` | each comment: id, author, text, the paragraph it is on | now |
| `doc_changes`, `doc_history`, `doc_version` | the Copilot's pending changes, undo state, file version | have |
| `doc_media` | one picture's bytes for the screen | have |

## Controls (the Copilot changes) — `doc_apply` operations
| Area | Operations | Status |
|---|---|---|
| Text | set, replace, insert, delete | have |
| Character | bold, italic, underline, strike, font, size, colour, highlight, super/subscript, caps, small caps, clear | have |
| Paragraph | alignment, space before/after, line spacing, indents, first line, keep with next; indent step | have |
| Styles | Title, Heading 1-6, normal | have |
| Lists | bullet, number, none, levels | have |
| Links | web link | have |
| Links to a place in the document | `bookmark`, `link` with `anchor` | have |
| Table of contents | `toc` (a real Word field, built from the headings, updated when Word opens it) | have |
| Tables | insert, add or remove row or column, delete | have |
| Table cells | `cellfmt`: shading and vertical align of a cell, row, column or table and a bold repeating header row | have |
| Merge cells, column widths | `cellmerge` (cells to the right become one), `colwidth` | have |
| Pictures | insert, size, alt text, delete | have |
| Footnotes, comments | add, edit text, delete | have |
| Page | size, margins, orientation; header, footer, page numbers; page break; horizontal line | have |
| Columns, section break | `page` with `columns` 1 to 4 (whole document) and `sectionbreak` (continuous or next page, with columns for what follows) | have |
| Document properties | `props`: title, author, subject | have |
| New document | `doc_create` from markdown in an allowed folder | now |
| Suggestions / tracked changes | `suggest: true` on `doc_apply` (set, replace, insert, delete become tracked changes), `doc_suggestions`, `accept` and `reject` | have |
| Export (PDF, Markdown) | `doc_export` to Markdown or a simple PDF (text, headings, lists, tables; no pictures) | have |
| Drawings, equations, macros, mail merge | | no |

## Editor screen controls (what a person uses)
Opening: file list with search, sort, folder chips. Document: formatting bar, find and replace, outline, comments, Copilot changes (opens only when asked), zoom, undo and redo.
Planned look: shadcn/ui (preset nova, as the Sheets screen and the panel), Tailwind 4, Geist.

## Identifiers (so the Copilot and tests can find a control without guessing)
Every control has `data-testid="docs-<thing>"` plus an accessible name (`aria-label`) and a role.
`docs-back`, `docs-search`, `docs-sort`, `docs-file-<n>`, `docs-bold`, `docs-italic`, `docs-underline`, `docs-style`, `docs-font`, `docs-size`, `docs-color`, `docs-align-<left|center|right|justify>`, `docs-list-<bullet|number>`, `docs-link`, `docs-table`, `docs-image`, `docs-find`, `docs-outline-toggle`, `docs-comments-toggle`, `docs-changes-toggle`, `docs-zoom`, `docs-page`, `docs-keep`, `docs-undo` (on each Copilot change card). A paragraph is `data-para="<n>"` (the same number `doc_read` uses).

## Address
An opened file lives at `/open/docs?file=at:<path>` (the screen tells its window through `setFile`), so a reload returns to the same file.
