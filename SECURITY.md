# Security

## What this plugin can do

XLSX Editor runs in two parts, and they hold different power.

**The isolated editor frame** receives workbook bytes from Orca and returns edited bytes through
Orca's document session. It does not need the file path. Copy uses the document's copy event;
export asks Orca to show a save dialog. The frame's content policy restricts external requests.

**The worker** (`trusted-worker`, `worker/main.js`) runs outside that frame with **full access**.
Like other programs running as you, it can read files, use the network and start processes. The
capabilities below govern Orca APIs, not operating system access. Only install code you trust.
The current worker implements the **To agent** hand-off; it does not open network connections.

## The two capabilities

| Capability | What it is used for | Exact call |
| --- | --- | --- |
| `agent:read` | listing the agents of the focused workspace, so the hand-off can offer a target | `agents.list`, nothing else |
| `terminal:send` | typing the chosen text into the chosen terminal | `terminal.sendText({ terminalId, text, enter })`, one call per accepted request |

Both are used only from `worker/main.js`, only inside its two panel handlers, and only after a press.

## Before you send

- Opening **To agent** requests the agent list, not a transfer. The menu can preselect the first
  available terminal. Check the recipient, current terminal input and preview before pressing **Send**.
- `terminal:send` can type into terminals, including remote shells. Text can have effects even without
  an extra Enter. Treat cell contents as untrusted input. An agent may forward text to its provider.
- The current worker handles only the two requests above. File changes go through Orca, not the worker.

## What the hand-off sends

`agent.send` takes `{ terminalId, text, enter?, locale? }`. `locale` only selects the language of
refusals; it is not part of the message. It is refused before any host call when the
`terminalId` is empty or too long, `text` is missing or empty, `enter` is not a boolean, or `text`
is longer than 4096 characters. That limit is Orca's on `terminal.sendText`; the hand-off is never
split or truncated, because Orca offers no atomicity or idempotency across calls. For text over the
message limit, the popup offers a button to copy the full hand-off for manual pasting. A selection
over 200,000 cells exceeds the frame's separate limit: both sending and copying are refused. Before
materializing the copy, a conservative estimate including a header allowance is limited to
8 × 1024 × 1024 UTF-16 code units; it may refuse a smaller actual output. If either copy limit is
exceeded, nothing is copied and the person is asked to reduce the selection.

A valid request makes exactly one `terminal.sendText` call, with `enter: true` only when the person
asked for it. One send per terminal is allowed at a time: a second request while the first is in
flight is refused. The answer is `{ accepted, sent, unknown, reason? }`. On success `sent` is the
message the host accepted. A non-accepting host result is a refusal with `unknown: false`. A thrown
host call returns `unknown: true` unless its code proves the host refused before typing
(`invalid_request`, `invalid_params`, `unknown_method`, `capability_denied`, `consent_required`,
`not_permitted`, `rate_limited`, `too_large`); after an unknown outcome the person must inspect the
terminal, and nothing is retried automatically.

`enter` defaults to **false**: the worker requests no extra Enter. When "Send immediately (Enter)"
is ticked, that one call carries `enter: true`. For a sendable selection, the preview in the popup
is exactly the text that call will contain.

The text is a one-line context header (sheet name and range) followed by the selection as a Markdown
table or TSV, not a workbook attachment. Check hidden rows and columns within the rectangle. The
**Formulas as text** setting also applies here. Even with it off, a displayed value can be the
formula text when there is no cached result.

## The reading copy

Some workbooks need a parser-only compatibility pass before ExcelJS can read them. That pass builds
a copy in memory: XML namespace prefixes and their declarations are stripped, `xl/drawings/*`
(except `.vml`) and `xl/tables/*` parts are removed, `<drawing>` and `<tableParts>` references are
removed from the sheet XML, and sheet relationship targets are normalized to paths relative to the
sheet (absolute targets and `.`/`..` segments included). The copy is never written to a file and is
never the base of a save — saving starts from the accepted file's own ZIP entries. When a sheet
carries conditional formatting, the editor shows a visible warning that the rules are preserved but
not displayed. An unreadable archive, or a workbook where ExcelJS returns a different number of
sheets than `xl/workbook.xml` declares, is an error rather than a partial workbook.

## Structural edits

Inserting or deleting rows or columns rewrites the original package entries atomically: every sheet,
defined name, merged range, table, drawing, filter, selection, validation, hyperlink and column
definition is translated before any entry is replaced. Unsupported formulas (dynamic, 3D or external
references), protected sheets, extensions, charts and unresolved object relationships refuse the
whole operation; no partial package is ever recorded. The history keeps the before/after entry
snapshots in memory so undo and redo work even after the host accepted a save. Macro projects
(`xl/vbaProject.bin`) are opaque and copied byte-for-byte; VBA code is not rewritten. Structural
history is lost when the document is reloaded or replaced, as is ordinary undo.

## Reporting a problem

Open an issue at https://github.com/narimanisakhanov-creator/orca-xlsx-editor/issues, or write
privately through GitHub's security advisory form on that repository:
https://github.com/narimanisakhanov-creator/orca-xlsx-editor/security/advisories/new