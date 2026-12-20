# The two patches we apply to the document engine

The engine (`@docx-editor.dev/core`, Apache-2.0) is used as installed from npm. Two behaviours
are corrected by rewriting the installed code at build time, in `web/scripts/patch-engine.mjs`,
which runs from `postinstall` and again from `build`.

A patch is a **string replacement against the compiled bundle**, not a fork: `npm ci && npm run
build` on a clean checkout has to reproduce the shipped page, so the engine package itself is
never rebuilt or vendored. Each patch looks for an exact string and **fails the build** when it
is not there, so an engine upgrade that moves the code stops the build instead of shipping a
quietly broken page.

## 1. Arabic list markers

**What it fixes:** numbered and bulleted Arabic lists lost their markers, and the list geometry
was computed with Latin assumptions.

**Where:** the RTL marker path in the engine's layout code.

**How to check it still works:** open `test/fixtures/ar-report-real.docx`, then read the saved
`document.xml` and confirm the markers sit where the text expects them (measured on this build:
markers at 157..164, 171..178 and 202..209 against text ending at 140, 154 and 185).

## 2. The heading outline behind the table of contents

**What it fixes:** the contents was built from an outline that counted only body paragraphs
carrying a heading *style*, so a Heading 1 inside a table cell and a paragraph whose own
`w:outlineLvl` makes it a heading were dropped. The navigation pane counts them, and so does
Word; the contents did not.

**Where:** `collectDocumentOutline` in the engine's store code. The patch makes the body walk
descend into tables (rows, cells, nested tables, document order) and read a paragraph's own
`w:outlineLvl` (0..8) when no heading style names one.

**How to check it still works:** `bash test/check_outline_panels.sh`. On
`test/fixtures/seven-headings.docx` the pane must list seven headings and the inserted contents
must have seven rows, including "Gamma in table" and "Epsilon outline only".

## 3. The horizontal rule (not a patch: a runtime path through the automation API)

**What it fixes:** the engine has no command that writes a paragraph border, so Insert > Horizontal
rule had nothing to call. The border is written at runtime instead, through the engine's own
automation host, which is public but undocumented in this respect.

**How it works** (`insertRuleWith` in `web/src/App.jsx`): the automation host names objects with
handles it mints, and nothing published goes from the caret to a paragraph handle. So the caret is
marked with an invisible character, and the paragraph is found from the mark:

1. `insertText` the mark (U+200B) at the caret.
2. `getDocument` -> `getBody(document)` -> a body handle.
3. `search({ scope: { body }, text: mark })` -> `{ kind: 'spans', spans: [...] }`.
4. `getSpanParagraphs(span)` -> `{ kind: 'handles', handles: [{ kind: 'paragraph', ref }] }`.
5. `setParagraphFormat({ paragraph: { paragraph: handle } }, { borders: [...] })` writes
   `w:pBdr/w:bottom`, then `replaceSpan(span, '')` removes the mark.

Four batches, because a handle answered by a query in one batch cannot be used by a command in the
same batch. Every step is checked; if any fails the mark is removed and the document is left as it
was. The host is created per use and disposed straight after.

**Gotchas, learned the hard way:** `getBody` needs the *document* handle as an argument; results
wrap arrays under `handles` and `spans` (not `handle`); a paragraph reference is
`{ paragraph: { kind: 'paragraph', ref } }`, one level deeper than the handle itself. Wrong shapes
come back as `invalid-handle`, which does not say which of the four was wrong.

**Where it differs from Word:** Word puts the line on a new empty paragraph below the text; this
path puts it on the paragraph the caret is in. Making it create its own paragraph is the next step.

**How to check it still works:** `bash test/check_insert.sh`. The saved file must carry
`<w:bottom w:val="single" w:sz="6" w:color="000000"/>` and no U+200B anywhere.

## After an engine upgrade

1. `npm ci` in `web/` — the install runs the patch and will fail loudly if a target moved.
2. If it failed, find the new shape of the code, update the before/after strings in
   `web/scripts/patch-engine.mjs`, and keep the failure behaviour.
3. Run both checks above on a real document, not only on fixtures: `ar-report-real.docx` for the
   markers, `seven-headings.docx` for the outline.
4. Only then cut a release. A build that passed because a patch silently did nothing is the
   failure this guard exists to prevent.
