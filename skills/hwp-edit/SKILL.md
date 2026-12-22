---
name: hwp-edit
description: Read, edit, and create HWP and HWPX documents through Hancom COM on Windows, including body text, formatting, and complex table forms, then verify saved content and rendered page images.
---

# Edit existing HWP documents

No Markdown manuscript, Pandoc, IR, or report template is required. Work from the user's supplied HWP and facts. Do not invent missing answers.

Both `.hwp` and `.hwpx` are accepted; "HWP" below covers both. Hancom opens, saves, and reopens the document in its own format, so the edited output must keep the input's extension (no format conversion).

## Read only

To answer from a document's content without editing it, run `scripts/hwp-read.ps1` on the `.hwp` or `.hwpx`. It reads through rhwp without starting Hancom and writes `document.md`, tables included:

```powershell
pwsh.exe -NoProfile -File "<skill>/scripts/hwp-read.ps1" -InputPath "C:\work\document.hwp" -OutputPath "C:\work\reading"
```

- Exit code 2 means rhwp would get this document's text wrong (tracked changes, whose deleted text it shows as current, or unfilled 누름틀) and nothing was written: run `-Mode Inspect` and read its `document.txt`. Do the same when rhwp cannot open the file.
- When rhwp is not installed: for a `.hwp`, use Inspect. For a `.hwpx`, unzip it and read the `<hp:t>` elements of `Contents/section*.xml` only (`Preview/PrvText.txt` repeats the text), leaving out everything from each `<hp:deleteBegin>` to its `<hp:deleteEnd>`.
- `document.md` breaks lines where the page does, often inside a word, repeats headers on every page, puts footnotes at the foot of their page (inside a paragraph that runs on to the next), and leaves out bullet characters. To find a phrase, ignore whitespace and line breaks in the match.
- Nothing read this way is the basis of an edit. As soon as the task turns into an edit, start from `-Mode Inspect`: original passages, occurrence counts, paragraph numbers, field names, line and page counts all come from Hancom.

## Machine setup

Finish this before the first edit on a machine; repeat step 4 whenever a runner reports a Hancom build that no ledger entry lists.

1. Hancom COM registration and security module: `scripts/setup-security-module.ps1 -Mode Check` reports both (`ComRegistered`, `Registered`); for anything missing, follow [security-module.md](references/security-module.md).
2. API manuals and the HWP 5.0 format document: `scripts/setup-api-manuals.ps1 -Mode Check`. For any file not `Verified`, ask the user either for a folder holding copies (`-Mode Install -From <folder>`) or for approval to download from the official archive (names, source, and sizes in [api-sources.md](references/api-sources.md); `-Mode Install -Download`). Reading them needs poppler: `pdftotext -layout` into a scratch folder for searching, and `pdftoppm` for viewing pages with Read. If `pdftotext` is missing, ask the user to approve installing poppler (for example `scoop install poppler`).
3. rhwp, optional, for reading without Hancom (Read only above): `scripts/setup-rhwp.ps1 -Mode Check`. If it is not `Verified`, ask the user to approve the download from the project's GitHub release (32.5 MB, MIT licence; the program is not code-signed, so the script pins its SHA-256), then run `-Mode Install -Download`, or `-From <folder>` for a copy they have.
4. Probes: `scripts/hwp-probe.ps1 -All -OutputPath <scratch folder>` runs every `scripts/probes/*.ps1` and prints a summary (about a minute per probe; `-All -FailedOnly` reruns the failures). Update [verified-api.md](references/verified-api.md) for this build.

Setup is done when the security check passes, all five files from `setup-api-manuals.ps1` report `Verified`, `pdftotext` runs, and every ledger entry lists the current build.

## Workflow

1. Inspect the supplied HWP using `scripts/hwp-edit.ps1 -Mode Inspect` to export HWPML, text, indexed fields, nested table/cell inventory, and each body paragraph's laid-out line count and last-line width ratio (`paragraphLines`; a ratio of 0.3 or less is a short last line). Read the relevant paragraphs, styles, controls, and surrounding context; use rendered pages where layout matters. Inventory XML paths are not COM cursor coordinates.
2. Identify the exact requested changes and protected content. For text edits, confirm the original passage and occurrence count. For table forms, map labels to their actual cells; account for merged and nested cells. Do not invent missing facts.
3. Use `-Mode Edit -TaskScript ...` for general text, paragraph, character-formatting, or native table operations. Read [native-edit.md](references/native-edit.md) and create task-specific COM callbacks `Invoke-HwpEdit` and `Test-HwpEdit`. Build it from the helpers of `scripts/hwp-document.ps1` and COM names with an entry in [verified-api.md](references/verified-api.md). A name with no entry is allowed (lint warns) only when `Test-HwpEdit` checks its effect; look it up, and once it is confirmed record it with a probe (verified-api.md, Recording a feature). The ledger lists the builds its probes ran on; when the runner reports a build none lists, rerun the probes (machine setup step 4). Use `-Mode Fill` with a JSON plan when indexed named fields suffice. Duplicate field names require the explicit `{{n}}` suffix from inspection.
4. The runner edits a temporary snapshot of the source, saves, closes, reopens, verifies intended edits, checks the source hash, and publishes a separate HWP only on success. It preserves table geometry by default. When the user requests table structure/width changes, use `-AllowTableGeometryChange` in Edit mode and make the task verifier assert the requested geometry and protected surrounding structure. Do not disable preservation checks just to make an unexpected change pass.
5. Render the saved output with `-Mode Render`, inspect the affected PNG pages and spillover pages, and enlarge relevant regions when necessary. Check text clipping, wrapping, spacing, fonts, alignment, cell overflow, object overlap, and pagination. Correct through COM and repeat if needed. PDF is unnecessary.
6. Deliver the edited HWP and a concise account of changes or unresolved entries, naming each change by its 한글 UI option and menu path (the ledger's `UI` lines) beside any COM name. State which pages were visually checked. Syntax checks, XML comparisons, and successful saving alone are not visual verification.
7. When the user revises the delivered file and comes back: keep a backup of each delivered version, then Inspect the backup and the user's current file into separate folders and compare their `document.txt` (`Compare-Object`) to see exactly what the user changed before editing again.

A file the user has open in 한글 can still be overwritten (`Copy-Item` succeeds, though `Get-FileHash` fails on the lock), but that window keeps showing the old content: whenever you replace a file the user may have open, tell them to close that window without saving and reopen the file.

## Execution

Use Windows PowerShell 7 x64 in STA and an interactive desktop session. Windows PowerShell 5.1 can be used where local execution policy permits, but was not execution-tested here. Do not change machine/user execution policies to run the skill. Where the agent's own shell writes current-user registry changes to a private copy (the Claude desktop app does), run `setup-security-module.ps1 -Mode Install` in the user's terminal, or the registration reaches neither Hancom nor later runs; the runners and probes only read the registry and run from the agent's shell.

Several agent sessions may run the scripts at the same time, on different documents or the same source: each run works on its own snapshot and its own Hancom, starts of new Hancom processes take turns, and a kept Hancom goes to one run only. Give each concurrent run its own output path.

Each run stops its own Hancom after `-TimeoutSeconds` (hwp-edit.ps1 900, hwp-probe.ps1 300; 0 = no limit) and fails without publishing, because a dialog Hancom raises blocks the run until someone answers it. A timeout message therefore usually means a dialog was waiting; find what raised it rather than raising the limit.

```powershell
pwsh.exe -NoProfile -STA -File "<skill>/scripts/hwp-edit.ps1" -Mode Inspect -InputPath "C:\work\form.hwp" -OutputPath "C:\work\inspection"
pwsh.exe -NoProfile -STA -File "<skill>/scripts/hwp-edit.ps1" -Mode Edit -InputPath "C:\work\document.hwp" -OutputPath "C:\work\edited.hwp" -TaskScript "C:\work\edit-task.ps1"
pwsh.exe -NoProfile -STA -File "<skill>/scripts/hwp-edit.ps1" -Mode Create -OutputPath "C:\work\new.hwpx" -TaskScript "C:\work\build-task.ps1"
pwsh.exe -NoProfile -STA -File "<skill>/scripts/hwp-edit.ps1" -Mode Fill -InputPath "C:\work\form.hwp" -OutputPath "C:\work\filled.hwp" -PlanPath "C:\work\plan.json"
pwsh.exe -NoProfile -STA -File "<skill>/scripts/hwp-edit.ps1" -Mode Render -InputPath "C:\work\filled.hwp" -OutputPath "C:\work\pages" -Dpi 150
```

`-Mode Create` builds a new document: the same `Invoke-HwpEdit`/`Test-HwpEdit` callbacks run on Hancom's blank document, and the output extension (`.hwp` or `.hwpx`) sets the format; it takes no `-InputPath`. `-Mode ValidatePlan -PlanPath ...` validates plan syntax without launching Hancom. `-Mode Lint -TaskScript ...` checks a task script without launching Hancom, and Edit and Create run the same check first and stop on any error: missing UTF-8 BOM, syntax errors, renamed helpers (`Read-HwpMarkup`), calls to the runner's own functions, direct `GetTextFile` calls, opening/saving/closing documents. COM names with no entry in the [verified-api.md](references/verified-api.md) index are only a warning, since the ledger does not cover every feature yet: verify their effect in `Test-HwpEdit` and record them once confirmed. Render defaults to all pages; `-Pages 1,3` uses human page numbers (also accepted as one string, `-Pages "1,3"`). Inspect and Render refuse an existing output folder unless `-Overwrite` is given, which first removes the earlier page images and records there; Edit, Fill, and Create always need a new output path. Internally `CreatePageImage` uses zero-based pages, 24-bit BMP, then converts to PNG without a PDF step.

Plan shape (replace these names and values using the inspected document):

```json
{
  "sourceSha256": "64 hexadecimal characters from inspection.json",
  "fields": [
    {"name": "applicant{{0}}", "expected": "", "text": "Provided applicant name"}
  ]
}
```

`expected` must match existing field text, including whitespace (line endings are normalized). Multi-line answers are allowed. Values containing the COM field separator U+0002 are rejected. Prior content is checked for **every** target before any field write.

## Preservation and prerequisites

- Keep the source unchanged. Preserve content, controls, and formatting outside the requested change. Apply requested body-text and formatting edits directly through COM. Avoid rebuilding tables, flattening merged cells, or full-document XML reimport as a shortcut. In form-filling tasks, retain the supplied layout and shorten wording within the user's meaning before changing fonts or dimensions; resolve material content/layout choices from the user's request.
- Use documented Hancom COM actions. Do not use keyboard/mouse automation or terminate user-owned Hancom processes. The runner works while the user's Hancom is open: each run starts its own hidden Hwp process, records the Hwp/Hwp64 processes that already existed, refuses to continue if COM hands back one of those, and closes only its own process (PID plus start time; forced stop only for that process, and then nothing is published). A run that went well leaves its Hancom running for `-KeepHancomSeconds` (default 600; 0 = quit at once) with a blank document, and the next run takes it instead of starting another; an idle watchdog process ends it when no run comes in that time (quits it if it holds only that blank document, otherwise stops it). Starting Hancom takes the user's foreground (the caret disappears) until they click back, so a kept Hancom spares the runs after the first. A failed run always quits its Hancom. The source is read through a shared read into a private snapshot, so it may be open in the user's Hancom; unsaved changes in that window are not included. Ask the user to save first when those edits matter.
- Require installed Hancom, the user's registered `FilePathCheckerModuleExample` DLL, and successful `RegisterModule` before opening a document. For a missing module or an installation/migration request, read [security-module.md](references/security-module.md). The skill distributes no Hancom DLL. Document-edit commands never install modules or alter registry settings; use the separate setup helper only within an explicit setup request. An environment/permission failure is not evidence the document is invalid.
- HWPX has been checked live on documents with merged cells, named cell fields, pictures, and a drawing object (see validation.md); verify nested tables, 누름틀 fields, and `-Mode Fill` in HWPX before relying on them. Password, repair, and data-loss prompts require stopping rather than accepting dialogs. One of them: a document holding 숨은 설명 can make Hancom ask on opening whether to open it without them (문서 보안 설정 [높음]; saving then loses them), and the run waits until its time limit; tell the user, and leave the security setting to them.
- Scripts are an initial implementation; verify with a disposable representative document before relying on live COM behavior. Read [validation.md](references/validation.md) for the actual validation status.
