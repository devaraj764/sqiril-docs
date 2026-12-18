# Docs for Sqiril Copilot

A Word document editor app for [Sqiril Copilot](https://github.com/devaraj764/SqirilCopilot): open a `.docx` in Sqiril, edit it yourself, and review the Copilot's edits as tracked changes.

## What it will do

**Files:** `.docx`. `.doc` and `.odt` open as an editable `.docx` copy; the original is never changed.

**Tools for the Copilot** (planned, names may change):

- `docs_read`: the document as blocks (headings, paragraphs, tables, images), each with a stable id
- `docs_apply`: operations on blocks (replace, insert, delete, format), saved as Word tracked changes
- `docs_check`: what the change did, and anything that did not apply

**Your control:**

- Every Copilot edit arrives as a Word tracked change: accept or reject each one, here or in Word
- **Undo** for each Copilot turn
- Sections the Copilot may not change, and text hidden from the AI

**Built on:** To be chosen in a prototype: [Univer Docs](https://github.com/dream-num/univer) (Apache-2.0) or a [Tiptap](https://github.com/ueberdosis/tiptap) (MIT) editor with `.docx` import and export. Saving patches only the changed paragraphs, as Sqiril already does.

## Who does what

| | This app | [File tools](https://github.com/devaraj764/sqiril-file-tools) |
|---|---|---|
| Job | Editing inside one document, by you and by the Copilot, with a screen | Work on files and folders in the background, no screen |
| Examples | Rewrite a paragraph, add a section, fix a table, restyle headings | Find, copy, move, rename, delete; make a new file from a request; convert between formats; PDF pages; pictures; zip |
| Your control | You see each Copilot change, keep it or undo it, and edit by hand | Changes are saved as a copy unless you say otherwise; anything that changes a file asks first |

Editing tools that File tools has today for these files (`docx_replace_text`) move here when this app ships.

## Status

Planned. Nothing here is installable yet, and the app is not on Sqiril's apps list.

It needs two things first:

1. **App screens in Sqiril Copilot**, so an app can show its editor in Sqiril's window (in a sandboxed frame) and its tools can act on the open document.
2. **[sqiril-app-sdk](https://github.com/devaraj764/sqiril-app-sdk)**, the shared code every Sqiril app uses: the folder rules, safe saving, a snapshot and undo for every Copilot turn, and the link between the editor screen and the Copilot.

## Licence

MIT, unless a part it is built on needs otherwise; that will be decided before the first release.
