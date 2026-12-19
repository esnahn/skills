# Native HWP editing

## Body text and formatting

The Edit runner accepts document-specific COM callbacks; it is not a fixed report generator. Locate paragraphs by verified text and context, inspect their current styles, and apply only the requested change. Confirm occurrence counts before global replacement. Use native search/selection and InsertText for text changes; use documented CharShape/ParagraphShape actions for formatting. Before constructing an action, check [verified-api.md](verified-api.md) for the current build; anything missing there gets looked up, probed, and recorded as that file describes. Do not assume document positions survive an earlier insertion or deletion.

The verification callback must independently re-locate the targets and check the intended text, formatting, or structure before saving and again after reopen; `Read-HwpXmlDocument $Hwp` returns the open document as HWPML for checking shapes and structure. Read text with `Get-HwpTextExport $Hwp 'TEXT' ''` (or `'saveblock'`) rather than calling `GetTextFile` directly, and pass it through `ConvertFrom-HwpTextReference` before comparing it with document text: the TEXT export writes some characters as numeric references (`•` as `&#8226;`; Inspect's `document.txt` is already decoded). The direct call is avoided because on a document that has used 변경 내용 추적, a direct call raises a "선택한 파일 형식으로 저장할까요?" prompt that blocks the hidden Hancom process. Preserve unrelated sections, headers, footers, images, fields, and native controls. For requested table geometry edits, `-AllowTableGeometryChange` suppresses only the default geometry equality check; the callback must assert the expected replacement geometry and unaffected tables.

`paragraphLines` lists each body paragraph with text (`para`, `lineCount`, `lastLineRatio`, `lastLine`, and `source`: `hwpx` when read from the layout Hancom saved, `caret` when measured with `Measure-HwpParagraphLines`). `para` is the paragraph number in list 0, counted on across sections, so it can be passed to `Measure-HwpParagraphLines` as it is. To shorten paragraphs whose last line is short, pick them from it, edit, then call `Measure-HwpParagraphLines $Hwp <para>` in the verification callback for every paragraph of the affected stretch, since a shortened paragraph can make another one overflow; render only to confirm (verified-api.md, Measuring laid-out lines). For a paragraph in a table cell, put the caret in the cell and pass `-List ([int]$Hwp.GetPosBySet().Item('List'))`.

### Restructuring a block

When an edit adds, removes, or reorders paragraphs, paragraph numbers below the change shift:

1. Edit from the bottom of the document upward, so the paragraph numbers of targets not yet reached stay valid.
2. To rebuild a block (for example a list whose items change), build the new block right after the old one from template paragraphs of the old block: export each template with `Export-HwpBlock` as HWPML, set its `CHAR` text in the XML, and insert it with `Import-HwpBlock` (verified-api.md, Moving blocks without the clipboard); each copy keeps its template's paragraph and character shapes and bullet. Do not use Copy/Paste, which overwrite the user's clipboard. Then delete the old block. Re-locate paragraphs by text after each structural step.
3. For a paragraph that mixes character sizes, set the sizes explicitly after retyping it (verified-api.md, CharShape).

## Unnamed, merged, and nested cells

The inventory records each table's XML path and each directly owned cell's attributes, paragraph text, text runs with their colour (`runs`: `text`, `textColor` as 0x00BBGGRR, so blue = 16711680 and red = 255; checked against the rendered page of a real form on 12.0.0.4645), and nested-table count. `document.txt` flattens table cells into lines, so it cannot pair a calendar-style table's dates with their entries: map each entry to its day through the cell's `RowAddr`/`ColAddr` in `inspection.json`. Read colour-coded meaning (for example added versus tentative schedule entries) from `runs`. The row/column attributes describe native geometry. XML order and COM list IDs are different namespaces; never pass an inventory index to `SetPos`.

For task-specific editing, create a UTF-8-with-BOM PowerShell script defining:

```powershell
function Invoke-HwpEdit {
    param($Hwp)
    # Locate the exact cell using native controls, nearby labels, and/or
    # positions discovered in THIS document session; assert its old content.
    # Then insert only the requested text through COM.
}
function Test-HwpEdit {
    param($Hwp)
    # Re-locate targets after reopen, verify their values and context.
    # Return exactly one Boolean; suppress incidental COM output.
    return $true # Replace with actual assertions before use.
}
```

The task script runs in a module of its own: it sees `$Hwp` and the functions of `scripts/hwp-document.ps1`, and nothing of the runner's, so names cannot collide with it; lint rejects a call to any other function of the skill's scripts. `Invoke-HwpEdit` and `Test-HwpEdit` share the script's `$script:` variables, also in the check after reopening. Those functions read text and HWPML back, measure lines, select a paragraph's text and move blocks, and carry out the edits the ledger records, each checking its own result and throwing when the check fails: `Add-HwpText` (type text), `Invoke-HwpReplaceAll` (replace all after confirming the count), `Enter-HwpCellFromField` and `Set-HwpListText` (reach an unnamed cell from a named one and rewrite its text after confirming it), `Get-HwpDrawingObjects` and `Set-HwpPicture` (replace pictures in place), `New-HwpTable`; their comments in that file say how to call them. Use them instead of writing those COM calls again. A function that returns several items writes them to the pipeline, as these helpers do, and PowerShell hands back a single item as the item itself, so wrap a call in `@(...)` before counting or indexing (`@(Get-HwpDrawingObjects $Hwp)`); do not also return a list as `return ,$list`, which `@(...)` then counts as one item. PowerShell also treats curly quotes (‘ ’ “ ”) as string delimiters, and Korean prose is full of them: keep document text in a UTF-8 JSON file beside the task script and read it with `ConvertFrom-Json`. The runner uses `Set-StrictMode -Version Latest`, so reading a JSON property that an entry leaves out stops the run; test optional properties first with `if ($entry.PSObject.Properties['note']) { ... }`.

Check it with `-Mode Lint -TaskScript <path>` (no Hancom; Edit and Create also run this first), then run it with `-Mode Edit -TaskScript <path>`. The runner supplies the open working document. The task adapter must not save, open, close, quit, or publish documents itself. It must define BOTH callbacks. `Test-HwpEdit` runs before saving and after reopening; a dummy true callback does not constitute verification.

Useful native APIs, subject to checking against the sources in [api-sources.md](api-sources.md):

- `GetFieldList(1,0)`, `GetFieldList(1,1)`: all indexed fields / named cell fields.
- `MoveToField(name, $true, $true, $false)`: enter the particular indexed field.
- `GetFieldText`, `PutFieldText`: inspect and fill a field; unindexed PutFieldText can update ALL same-name fields, so always index.
- `GetPos` / `SetPos`: native list, paragraph, character positions discovered from the current document. Re-discover after operations that change structure.
- `InitScan` / `GetText` / `MovePos(201,0,0)` / `ReleaseScan`: discover scanned-text positions; confirm exact signatures in the local API docs before implementing by-ref calls.
- `MovePos(100..107,0,0)`: documented cell-direction movements; merged cells are not a rectangular spreadsheet, and transitions need postcondition checks.
- `AllReplace`: whole-document replacement after confirming the occurrence count; its return value does not report success (see [verified-api.md](verified-api.md)).
- `SelectText`: select a verified range within its current list; do not select across a cell boundary or a table control. Insert through the `InsertText` action, inheriting the target formatting.

Before editing an unnamed blank cell, prove its owning table and adjacent label from native control/cell context and the rendered page. Blank text alone is never a unique selector. If multiple paragraphs or controls are present, preserve them; do not select the whole cell casually. For checkbox glyphs, inspect the document's actual glyph/font rather than replacing controls with an assumed Unicode mark.

The bundled geometry check compares table nesting and row/column/span/width attributes; it does NOT prove that all unrelated text, images, borders, numbering, or native controls survived. The task-specific verifier must check protected content relevant to its edits. Visually inspect every affected page plus spillover pages. `CreatePageImage(path,pageIndex,dpi,24,'bmp')` renders directly in Hancom, including with its window hidden.

Keep the skill self-contained: bundle the editing instructions and helpers, while keeping Hancom DLLs, fonts, and proprietary API manuals outside the distributed skill.
