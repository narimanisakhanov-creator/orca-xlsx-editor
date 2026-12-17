[Русский](README.md) · [Changelog](CHANGELOG.md) · [Security](SECURITY.md)

# XLSX Editor for Orca

Find a row on any sheet, correct a value, or copy a range as Markdown for an issue or report. The editor opens `.xlsx` and `.xlsm` workbooks in an Orca tab with the formatting from the file.

**[Install XLSX Editor from the Orca catalog](https://orca.dev/plugins/narimanisakhanov-creator/orca-xlsx-editor)** · Orca desktop **1.4.248+** · [MIT](LICENSE)

## Install or update

1. On the plugin page, select **Open in Orca**. Check the publisher `narimanisakhanov-creator` and the **Full access** request. Install only if you trust the source.
2. For manual installation, open **Settings → Plugins → Add marketplace**, enter `https://github.com/stablyai/orca-community-plugins.git` and ref `main`. Search for **XLSX Editor** and select **Install**. Skip adding the catalog if it is already there.
3. For an update, open **Settings → Plugins → Updates** and select **Update**. If you see **Review update**, compare the permissions first. [How Orca updates plugins](https://orca.dev/docs/plugins/overview).

A catalog install needs no separate Node.js installation, npm, or build step. Orca provides the worker runtime. The interface follows Orca's language: Russian for a Russian locale, English otherwise.

## First run: from search to Markdown

1. Open a **copy** of a simple `.xlsx` workbook in Orca. Edits save back to the open file. Searching and copying require no edits.
2. Click the grid, press **Ctrl+F**, enter a familiar value or part of a formula, and press **Enter**. The editor shows the first match's address and selects the cell if visible. Here `Mint` is at `Stock!A4`. **Next** takes you to `Transit!A4`. Choose **Find more** if the search is incomplete.
3. Press **Esc**, select a few rows including their headers, then choose **Copy → As Markdown**. Paste into a text editor. The first row becomes the header. For `Stock!A1:B4`, expect:

```md
| Tea | Units |
| --- | ---: |
| Jasmine | 48 |
| Earl Grey | 72 |
| Mint | 36 |
```

![Search for Mint selects Stock!A4, the first of two matches](images/search.png)

## Insert a row

In an unprotected copy, select **one cell**, `A4`, and choose **Rows → Insert rows above**. Row 4 becomes blank and `Mint` moves to `A5`. **Undo** restores the original layout. The size of your selection determines how many rows or columns are inserted or deleted.

![The new blank row 4, Mint at A5 and the recalculation warning above the grid](images/insert-row.png)

Both images show the editor running in isolated Chromium with synthetic data. [Capture details and a screenshot from Orca](docs/screenshots.md).

## What you can change

- **Cells.** Edit values and formulas, clear cells, paste blocks of text, undo and redo. Edit a merged range through its top-left cell.
- **Formatting.** The editor displays existing fills, fonts, borders, alignment, number formats, merges and frozen panes. Replacing a value keeps the cell's style. **There are no controls for changing styles.**
- **Structure.** Inserting or deleting rows and columns updates supported references, including formulas on other sheets. The editor checks the entire operation first and refuses it if it cannot complete it safely. Undo survives a save, but not a reload.
- **Copy and export.** Copy a selection as TSV, CSV, Markdown or formatted HTML. Formatted copy checks the 200,000-cell limit and estimates text size first. If either limit is exceeded, the editor stops without trying TSV. Once those checks pass, it tries TSV if the HTML exceeds 8 MiB, merged cells exceed browser limits or writing HTML to the clipboard fails. Sheet export to CSV or Markdown is limited to 200,000 cells.

## Access and optional agent hand-off

**Full access** means more than the two Orca permissions below. The isolated editor frame receives workbook bytes from Orca. A separate `trusted-worker` can read files, use the network and start programs with your privileges. The current worker does not upload the workbook. It handles two actions:

| Permission | What the plugin does |
| --- | --- |
| `agent:read` | Opening **To agent** lists agents in the focused workspace. |
| `terminal:send` | Pressing **Send** types the sheet name, range and selected data into the chosen terminal as Markdown or TSV. It's text, not an attachment. |

Check the recipient (one may be preselected), the terminal's current input and the preview. **The message includes hidden rows and columns within the selection.** **Formulas as text** affects the hand-off too. **Send immediately (Enter)** is off by default, but typing into a terminal, including a remote shell, can itself have effects. The agent may forward text to its provider.

The limit is **4,096 UTF-16 code units** including the header. Longer messages are neither split nor truncated: reduce the selection or copy manually if available. If the result is uncertain, check the terminal first. The plugin does not retry automatically. [Details and limits](SECURITY.md).

## Before working on an original

- The editor **does not recalculate formulas**. It shows a cached value or formula text. After editing, open the copy in Excel, recalculate and verify the results. The warning above the grid can cover the second item when you reopen the **Rows** menu.
- Structural edits may be refused for protection (even an empty `workbookProtection` element), extensions, charts, external or 3D references, `INDIRECT` or `OFFSET`.
- Charts, drawings, pivot tables and conditional formatting are not rendered as in Excel. Untouched ZIP entries keep their original compressed bytes on save. The editor does not run `.xlsm` macros or rewrite references inside VBA.
- `.xls`, `.xlsb` and `.ods` are not supported. Search can report a hidden cell's address without navigating to it.

## Development from a clone

For developers only: Node.js `>=20.6` per [package.json](package.json), npm and the Orca CLI. For catalog generation use a current Node.js LTS with `import.meta.dirname`.

```sh
npm ci
npm test
npm run build
npm run check:dist
orca plugin validate .
orca plugin inspect .
```

`npm test` builds synthetic workbooks under `test/fixtures`. The build updates `editor/assets/`. To run a trusted clone in Orca, review its permissions before using `orca plugin dev load .`. [Release order](scripts/write-catalog.mjs): commit and tag the content, then generate `orca-catalog.json` in a separate commit.

[Module contract](docs/CONTRACT.md) · [Release template](.github/RELEASE_TEMPLATE.md) · [Third-party notices](THIRD_PARTY_NOTICES.md)
