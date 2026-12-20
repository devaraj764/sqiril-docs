# Docs for Sqiril Copilot

A Word document editor app for [Sqiril Copilot](https://github.com/devaraj764/SqirilCopilot). Open a `.docx` in Sqiril, edit it yourself, and watch the Copilot change paragraphs live, with **Keep** and **Undo** for each change.

## How it works

The Copilot reads and changes the text of `.docx` files in the folders you chose, using this app's tools. You open the same file in the editor (the app's screen) and see:

- the document as it is: headings, lists, bold, italic, underline, and tables;
- the Copilot's changes marked in the text, with the old and new wording in a panel, and **Keep** or **Undo** for each change (Undo puts the file back exactly as it was);
- your own typing saved into the same file a moment after you stop.

**Only the text that changes is touched.** The app patches the document's XML, so pictures, styles, headers, footers, comments, tables you did not edit and the formatting of every other word stay byte for byte as Word wrote them. Text typed at the end of a bold word is bold; a word replaced inside an italic run stays italic.

## In the editor

- Type in any paragraph. **Enter** splits it at the caret (the second half becomes a new paragraph like it); **Backspace** at the start joins it to the one before; **Shift+Enter** makes a new line inside a paragraph.
- The style box in the top bar turns the paragraph you are in into a heading, a title or normal text.
- Search and sort the file list, and narrow it to a folder.

## Tools for the Copilot

| Tool | What it does |
| --- | --- |
| `doc_read` | the document as numbered paragraphs (`[3] (Heading 1) text`), whole or a part |
| `doc_apply` | `set`, `replace`, `insert`, `delete` or `style` edits, in place, undoable |
| `doc_changes`, `doc_undo`, `doc_keep` | review the Copilot's changes |
| `docs_list`, `doc_load`, `doc_version`, `doc_save_edits` | what the editor screen uses |

Paragraph numbers in one `doc_apply` call always mean the paragraphs as they were before the call, so inserts and deletes in the same call never shift later edits. Every tool can be switched off, or set to ask each time, on the app's page in Sqiril.

## What it does not do yet

- Formatting you apply in the editor (bold, colours, fonts) is not saved; the Copilot cannot format text either. Only text, headings and lists structure are.
- It does not show pictures, headers, footers, footnotes or text boxes, and does not change them.
- Tables: the text of cells can be edited, but rows and columns cannot be added or removed.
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
