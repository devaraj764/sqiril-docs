# Docs for Sqiril Copilot

A Word document editor app for [Sqiril Copilot](https://github.com/devaraj764/SqirilCopilot). Open a `.docx` in Sqiril, edit it yourself, and watch the Copilot change paragraphs live, with **Keep** and **Undo** for each change.

## How it works

The Copilot reads and changes the text of `.docx` files in the folders you chose, using this app's tools. You open the same file in the editor (the app's screen) and see:

- the document as the file says it looks: fonts, sizes, colours, alignment, spacing, borders, lists, links and tables, on a page of its size;
- the Copilot's changes marked in the text, with the old and new wording in a panel, and **Keep** or **Undo** for each change (Undo puts the file back exactly as it was);
- your own typing saved into the same file a moment after you stop.

**Only the text that changes is touched.** The app patches the document's XML, so pictures, styles, headers, footers, comments, tables you did not edit and the formatting of every other word stay byte for byte as Word wrote them. Text typed at the end of a bold word is bold; a word replaced inside an italic run stays italic.

## In the editor

- Type in any paragraph. **Enter** splits it at the caret (the second half becomes a new paragraph like it); **Backspace** at the start joins it to the one before; **Shift+Enter** makes a new line inside a paragraph.
- **A formatting bar** like the one in Google Docs: paragraph style, font, size, bold, italic, underline, strikethrough, text and highlight colour, alignment, line spacing, bulleted and numbered lists, indent, link, Insert (table, horizontal line, page break) and clear formatting. Ctrl+B, Ctrl+I, Ctrl+U and Ctrl+K work too.
- Select words and press a button: the change is written into the file's own XML (the run is split around the words, both halves keeping what they had) and the page shows the file as it is after. With only a caret in a word, the word is formatted.
- **Shift+click** picks several paragraphs (Ctrl+A picks them all): the paragraph buttons, the style box and the character buttons apply to every one of them whole.
- **Tables:** Insert > Table adds one; while the caret is in a table, Row above or below, Column left or right and Delete row, column or table appear under the bar.
- **Find and replace** (Ctrl+F): matches are counted and highlighted, Replace changes the current one and Replace all every one; the formatting around them is kept.
- A word count, and search and sort in the file list, narrowed to a folder.

## Tools for the Copilot

| Tool | What it does |
| --- | --- |
| `doc_read` | the document as numbered paragraphs (`[3] (Heading 1) text`), whole or a part |
| `doc_apply` | text edits (`set`, `replace`, `insert`, `delete`, `style`) and look edits (`format` a word's font, size, colour, bold…; `paragraph` alignment, spacing, indent; `list`; `link`; `pagebreak`, `hr`, `table`, `tablerow`, `tablecol`, `tabledelete`), in place, undoable |
| `doc_changes`, `doc_undo`, `doc_keep` | review the Copilot's changes |
| `docs_list`, `doc_load`, `doc_version`, `doc_save_edits` | what the editor screen uses |

Paragraph numbers in one `doc_apply` call always mean the paragraphs as they were before the call, so inserts and deletes in the same call never shift later edits. Every tool can be switched off, or set to ask each time, on the app's page in Sqiril.

## What it does not do yet

- **Undo and redo** inside the editor: Ctrl+Z works while you type in a paragraph, but a change from a button is not undone by it. (The Copilot's changes can be undone from the panel.)
- **Pictures:** they are kept and shown as a `[Picture]` marker, but not displayed, inserted or resized. Headers, footers, footnotes, comments and text boxes are not shown or changed.
- **Selecting across paragraphs by dragging** is not possible (each paragraph is its own box): use Shift+click. Deleting or cutting several selected paragraphs is not supported.
- **Tables:** no merged cells, column widths or cell shading in the editor; rows and columns cannot be added to a table that has merged cells or a table inside it.
- Theme fonts and colours, table styles and numbering styles that come from a theme are not read, so such a document is drawn with fallbacks; the file itself is not changed by that.
- Changes already tracked inside the file (Word's Track Changes) are not shown: inserted text counts as text, deleted text is ignored.
- Only `.docx`; `.doc` and `.odt` do not open.

## Safety

The app runs in Sqiril's sandbox: it can read and write only the folders you gave it, cannot reach the network, and cannot start other programs. The editor screen runs in a sandboxed frame with no network. Each Copilot change keeps the previous version in a `Sqiril undo` folder next to the file until you keep it.

## Build and test

```bash
npm install
npm run check     # build the app into dist/ and run the tests
npm run e2e       # real Sqiril + headless Chrome; needs SQIRIL_REPO (a built Sqiril checkout) and CHROME
```

Install it in Sqiril from the Apps page ("Install from a folder": `dist/`), or from the apps list once a release is published. A release is made by pushing a `v<version>` tag; the workflow builds, tests, attests and registers it on the Sqiril site.

MIT licence.
