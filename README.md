# Docs for Sqiril Copilot

A Word document editor app for [Sqiril Copilot](https://github.com/devaraj764/SqirilCopilot). Open a `.docx` in Sqiril, edit it yourself, and watch the Copilot change paragraphs live, with **Keep** and **Undo** for each change.

## How it works

The Copilot reads and changes the text of `.docx` files in the folders you chose, using this app's tools. You open the same file in the editor (the app's screen) and see:

- the document as the file says it looks: fonts, sizes, colours, alignment, spacing, borders, lists, links and tables, on a page of its size;
- the Copilot's changes marked in the text, with the old and new wording in a panel, and **Keep** or **Undo** for each change (Undo puts the file back exactly as it was);
- your own typing saved into the same file a moment after you stop.

**Only what changes is touched.** The app patches the document's XML, so pictures you do not change, styles, headers and footers you do not edit, comments, tables you did not edit and the formatting of every other word stay byte for byte as Word wrote them. Text typed at the end of a bold word is bold; a word replaced inside an italic run stays italic.

## In the editor

- Type in any paragraph. **Enter** splits it at the caret (the second half becomes a new paragraph like it); **Backspace** at the start joins it to the one before; **Shift+Enter** makes a new line inside a paragraph.
- **A formatting bar** like the one in Google Docs: paragraph style, font, size, bold, italic, underline, strikethrough, text and highlight colour, alignment, line spacing, bulleted and numbered lists, indent, link, Insert (table, horizontal line, page break) and clear formatting. Ctrl+B, Ctrl+I, Ctrl+U and Ctrl+K work too.
- Select words and press a button: the change is written into the file's own XML (the run is split around the words, both halves keeping what they had) and the page shows the file as it is after. With only a caret in a word, the word is formatted.
- **Shift+click** picks several paragraphs (Ctrl+A picks them all): the paragraph buttons, the style box and the character buttons apply to every one of them whole.
- **Tables:** Insert > Table adds one; while the caret is in a table, Row above or below, Column left or right and Delete row, column or table appear under the bar.
- **Undo and redo** (the arrows in the bar, Ctrl+Z, Ctrl+Y): your own edits, typing included, one step at a time, up to 40. Each step is a snapshot of the file, so going back restores it exactly. If something else changed the file since (the Copilot, or Word), the history says so and starts again at your next edit. The Copilot's changes have their own Keep and Undo.
- **Pictures:** shown in the page at their size. Insert > Picture (PNG, JPEG or GIF) adds one in its own paragraph, as does pasting an image or dropping a file on the page; big photos are brought down to fit. Click a picture to select it: 25%, 50%, 75% or 100% of the text width, Smaller, Larger, Description (the alt text), or Delete (the Delete key too; a picture that shares its paragraph with text goes alone). The paragraph's alignment buttons place it left, centre or right.
- **Header and footer:** shown at the top and bottom of the page and editable when they hold only text (one with a picture or table is left to Word). `{page}` is the page number and `{pages}` the page count; Insert > Page number puts `{page}` in the footer, centred or right.
- **Several paragraphs:** drag from one into another, Shift+click, or Ctrl+A. Delete or cut removes them (a table cell is emptied; if it is everything, one empty paragraph is left); copy gives their text. Pasting several lines makes several paragraphs.
- **Footnotes:** Insert > Footnote puts a numbered mark after the caret and a note under the page, where you type its words (or delete it with ×). Numbers follow the order of the marks, as in Word. A footnote with more than one paragraph is shown but left to Word.
- **Comments:** select words, Insert > Comment. Comments sit in a panel beside the page with their author, date and the words they are about; click the highlighted words or Show in text to jump between them, Delete removes one. The Copilot comments to suggest or ask without changing the text.
- **Page setup:** Insert > Page setup sets paper (Letter, A4, Legal, A5), orientation and margins of the document's last section.
- **Outline, zoom, symbols and date:** an Outline panel lists the headings and jumps to them; a zoom box (Fit, 50% to 200%); Insert > Symbols and Insert > Date.
- **Tables are drawn as the file lays them out:** column widths, cells merged across and down, cell shading, and borders only where the file has them (its own or its table style's).
- **Text boxes** are kept as they are; the page says how many the document has.
- **Superscript and subscript** buttons.
- **Find and replace** (Ctrl+F): matches are counted and highlighted, Replace changes the current one and Replace all every one; the formatting around them is kept.
- A word count, and search and sort in the file list, narrowed to a folder.

## Tools for the Copilot

| Tool | What it does |
| --- | --- |
| `doc_read` | the document as numbered paragraphs (`[3] (Heading 1) text`), whole or a part |
| `doc_apply` | text edits (`set`, `replace`, `insert`, `delete`, `style`) and look edits (`format` a word's font, size, colour, bold…; `paragraph` alignment, spacing, indent; `list`; `link`; `pagebreak`, `hr`, `table`, `image` (a PNG, JPEG or GIF file by path), `imagesize`, `imagealt`, `imagedelete`, `footnote`, `footnotetext`, `footnotedelete`, `comment`, `commentdelete`, `page`, `header`, `footer` (with `{page}`), `tablerow`, `tablecol`, `tabledelete`), in place, undoable |
| `doc_changes`, `doc_undo`, `doc_keep` | review the Copilot's changes |
| `docs_list`, `doc_load`, `doc_version`, `doc_save_edits`, `doc_media`, `doc_history`, `doc_step_back`, `doc_step_forward` | what the editor screen uses |

Paragraph numbers in one `doc_apply` call always mean the paragraphs as they were before the call, so inserts and deletes in the same call never shift later edits. Every tool can be switched off, or set to ask each time, on the app's page in Sqiril.

## What it does not do yet

- **Pictures:** only PNG, JPEG and GIF can be added; a picture that shares a paragraph with text is shown before the text; floating pictures are shown in line. Text boxes are not shown or changed, and a header or footer with a picture or table cannot be edited here.
- **Undo and redo** follow your edits, not the Copilot's, and stop at 40 steps; Ctrl+Z while something typed is still waiting to be saved is the browser's own undo of the typing.
- A selection across paragraphs is made by dragging, Shift+click or Ctrl+A, and then only whole paragraphs can be formatted, deleted or copied; the browser's own text selection stays inside one paragraph.
- **Tables:** merged cells, widths and shading are shown but cannot be changed here; rows and columns cannot be added to a table that has merged cells or a table inside it.
- A table style's borders are read, but its banded-row shading and fonts are not. Theme fonts and colours (with tint and shade) are read.
- **Footnotes and comments:** footnote and comment text is plain (no formatting inside it), at most 4,000 characters; endnotes, replies to comments and resolving a comment are not supported; a comment's author and date are those of whoever left it.
- Changes already tracked inside the file (Word's Track Changes) are not shown: inserted text counts as text, deleted text is ignored.
- Only `.docx`; `.doc` and `.odt` do not open.

## Safety

The app runs in Sqiril's sandbox: it can read and write only the folders you gave it, cannot reach the network, and cannot start other programs. The editor screen runs in a sandboxed frame with no network. Each Copilot change keeps the previous version in a `Sqiril undo` folder next to the file until you keep it.

## Build and test

```bash
npm install
npm run check     # build the app into dist/ and run the tests
npm run compat    # does LibreOffice open and draw what the app writes? needs soffice, pdftotext, pdfimages
npm run e2e       # real Sqiril + headless Chrome; needs SQIRIL_REPO (a built Sqiril checkout) and CHROME
```

Install it in Sqiril from the Apps page ("Install from a folder": `dist/`), or from the apps list once a release is published. A release is made by pushing a `v<version>` tag; the workflow builds, tests, attests and registers it on the Sqiril site.

MIT licence.
