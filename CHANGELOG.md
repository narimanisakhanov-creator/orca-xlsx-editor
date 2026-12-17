# Changelog

## 1.1.6

Find a cell and copy a Markdown table: a clearer first run.

- The catalog now has a shorter description and examples of workbook search and row insertion.
- Both guides link to the HTTPS install page, separate development from installation, and explain full access, terminal hand-off and editing limits.
- No changes to the editor, worker, permissions or minimum Orca version.

Поиск ячейки и копирование таблицы в Markdown: обновлённый пример первого запуска.

- В карточке — короткое описание и снимки поиска по книге и вставки строки.
- Обе инструкции ведут на страницу установки по HTTPS. Разработка вынесена отдельно, описаны полный доступ, передача в терминал и ограничения правок.
- Редактор, фоновый процесс, разрешения и минимальная версия Orca не изменились.

## 1.1.5

Automatic UI language and a shorter README.

- The interface follows Orca's UI language (`orca.locale`): a `ru` tag gives Russian, every other tag
  gives English. The worker receives the same locale, so send refusals, agent states and the
  hand-off context header use the same language as the editor.
- README and README.en.md are rewritten as a short overview: install, capabilities, how reading,
  saving, structural edits and the hand-off work, limitations, development.
- The test suite no longer references a workbook outside the repository; all fixtures are generated
  from OOXML strings, so the repository carries no machine-specific paths.

## 1.1.4

A more tolerant reader, structural row and column edits, search, and a hand-off that refuses instead
of truncating.

- Insert and delete whole rows or columns from the **Строки** toolbar menu. The operation is
  transactional: formulas on every sheet, defined names, merged ranges, tables, drawings, filters,
  selections, validations, hyperlinks and column geometry are translated together before anything
  changes, and an unsupported reference or object refuses the whole edit instead of leaving a
  partially rewritten package. Undo and redo cover structural edits, including after the host
  accepted a save, because the history keeps the package snapshots.
- Book search (`Найти`, Ctrl+F) walks cells and formulas across sheets in bounded pages. A
  truncated page says so and offers **Искать дальше**; a stale cursor is discarded when the model
  changes instead of replaying old values. Results navigate to the sheet and cell, and hidden
  matches are named as hidden rather than silently replaced by a neighbouring cell.
- **Копировать → С форматированием** puts an HTML table with fonts, fills, alignment and borders on
  the clipboard, with TSV as the plain fallback. A selection too large for HTML is reported and can
  still be copied as plain text when it fits the text budget.
- After an accepted edit, undo or redo, formula cells are marked and the grid says that cached
  results may be out of date: the editor never recalculates formulas. The notice is workbook-wide,
  survives sheet changes and saving, and is cleared only when a genuinely fresh workbook is opened.
- A hand-off uses one `terminal.sendText` call. Text longer than 4096 characters is refused, not
  truncated or split: nothing is sent. Full manual copying is subject to a 200,000-cell selection
  limit and a conservative 8 × 1024 × 1024 UTF-16-code-unit estimate including a header allowance;
  the estimate can reject a smaller actual output. Exceeding either copy limit copies nothing and
  asks the person to reduce the selection. A second request to the same terminal while one is in
  flight is also refused.
- `agent.send` reports `unknown: true` when a host failure (a timeout, for example) cannot prove
  that nothing was typed. The plugin does not retry automatically, so the terminal should be
  inspected before pressing again. Enter remains opt-in and rides with that one call; the plugin
  still asks for the same two capabilities, `agent:read` and `terminal:send`.
- A TSV hand-off uses a fence at least three backticks long and one longer than any run at the
  start of a body line, so a cell made of backticks cannot close the block early.
- For workbooks that need it, ExcelJS reads an in-memory, parser-only copy: namespace prefixes and
  declarations stripped, `xl/drawings/*` (except `.vml`) and `xl/tables/*` removed, `<drawing>` and
  `<tableParts>` references removed from the sheet XML, and sheet relationship targets normalized
  to paths relative to the sheet (absolute and `.`/`..` targets included). Saving still starts from
  the accepted file's own ZIP entries, so the normalized copy is never written back.
- A sheet with conditional formatting shows a warning above the grid: the rules are preserved but
  not displayed. An unreadable archive, or a workbook where ExcelJS returns a different number of
  sheets than `xl/workbook.xml` declares, fails with an error instead of showing a partial workbook.
- Manifest version is 1.1.4.

## 1.1.3

- No behaviour change: the editor and the worker are the ones shipped in 1.1.2.
- Documents what the two capabilities are used for. `SECURITY.md` names the host calls the
  `trusted-worker` makes, their handlers, the 4096-character cut and the fact that Enter is off by
  default; both READMEs gain an **Access and security** section that says the same in one screen. The
  1.1.2 release does not carry these docs: they landed after its tag, so this version is the first
  one a reviewer can read them in.

## 1.1.2

- Test workbooks are generated by `test/helpers/build-fixtures.mjs` instead of being committed, so the
  repository ships no binary files. The community directory refuses archives and executables; a
  `.xlsx` is a zip archive. `npm test` builds them on first use, byte-identically on every run.


## 1.1.1

- The hand-off popup opens leftwards from its button, so the editor frame no longer clips the
  preview of the text that will be sent.


## 1.1.0

Hand the table to an agent.

- New **В агента** control in the toolbar: pick an agent of the focused workspace, choose a Markdown
  table or TSV, read the exact text that will be sent, and pass it on. Nothing is sent without a
  press.
- The plugin now runs a Node worker (`trusted-worker`) with two capabilities: `agent:read` to list
  the workspace's agents and `terminal:send` to type into one terminal. Orca asks for both when the
  plugin is enabled, and every send is a single `terminal.sendText` call of at most 4096
  characters — text over that is cut on a line boundary and the reply says so.
- The hand-off text is built by the same formatters as the clipboard, so the preview and what leaves
  the plugin cannot drift apart.

## 1.0.0

First public release.

- Custom editor for `.xlsx` and `.xlsm` that draws what the file carries: fills, fonts, borders,
  alignment, number formats, merged cells, frozen panes, column widths and row heights, on every
  sheet.
- Editing: type a value, overwrite a cell, clear a selection, paste a block of text, undo and redo.
  Numbers, text, booleans, formulas, dates and error values round-trip with their type.
- Saving rewrites only the cells that changed inside the sheets that changed. Every other part of
  the package — styles, shared strings, drawings, charts, macros, pivot caches — keeps its exact
  compressed bytes, so a workbook with a macro project opens and saves without touching it.
- Copy the selection as TSV, CSV or a Markdown table, and export a whole sheet to a file.
- Read-only documents, outside writes and refusals by the writer are reported instead of being
  quietly ignored; an edit the writer cannot take never blocks the rest of the save.
