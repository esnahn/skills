# Verified API ledger

One entry per Hancom action, parameter set, or COM member that a probe has confirmed on a named build. An entry counts as verified only for the builds it lists; on any other build, re-run its probe first.

## Index

Find a COM name here, then read its `###` entry under Entries. A name that is not listed has no entry yet: record it first (Recording a feature).

| COM name | Entry |
|---|---|
| `AllReplace`, `HFindReplace`, `MovePos`, `Invoke-HwpReplaceAll`, `Get-HwpTextCount` | AllReplace |
| `BreakLine`, `BreakPage`, `BreakPara`, `InsertFixedWidthSpace`, `InsertNonBreakingSpace`, `InsertText`, `HInsertText`, `PageCount`, `Add-HwpText`, `Get-HwpDocumentText` | Text input and breaks |
| `Cancel`, `Delete`, `GetTextFile('TEXT','saveblock')`, `MoveDocBegin`, `MoveLeft`, `MoveListBegin`, `MoveSelDocEnd`, `MoveSelListEnd`, `SelectText`, `Set-HwpListText` | Selecting and deleting ranges |
| `CellBorderFill`, `HCellBorderFill` | CellBorderFill |
| `CharShape`, `HCharShape` | CharShape |
| `Export-HwpBlock`, `Import-HwpBlock`, `SetTextFile`, `SetPos` | Moving blocks without the clipboard |
| `Measure-HwpParagraphLines`, `Get-HwpTextWidth`, `Get-HwpLineSummary`, `GetPosBySet`, `MoveLineBegin`, `MoveLineDown`, `MoveLineEnd` | Measuring laid-out lines |
| `SaveAs('HWPX')`, `BreakSection`, `Read-HwpxParagraphLines` | Laid-out lines from a saved HWPX |
| `CreatePageImage` | CreatePageImage |
| `CreateAction`, `CreateItemArray`, `HTableCreation`, `MoveDocEnd`, `TableCreate`, `TableLowerCell`, `New-HwpTable` | TableCreate |
| `GetFieldList`, `SetCurFieldName` | SetCurFieldName |
| `InsertPicture` | InsertPicture |
| `HeadCtrl`, `Next`, `CtrlID`, `GetAnchorPos`, `DeleteCtrl`, `Get-HwpDrawingObjects`, `Set-HwpPicture` | Replacing a picture in place |
| `IsTrackChange`, `TrackChangeApplyAll` | IsTrackChange, TrackChangeApplyAll |
| `MoveToField`, `PutFieldText`, `GetFieldText`, `Enter-HwpCellFromField` | PutFieldText and MoveToField |
| `PageHiding`, `PageNumPos`, `HPageHiding`, `HPageNumPos` | PageNumPos, PageHiding |
| `PageSetup`, `HSecDef` | PageSetup |
| `ParagraphShape`, `HParaShape`, `PutBullet` | ParagraphShape |
| `TableCellBlock`, `TableCellBlockExtend`, `TableColBegin`, `TableColPageUp`, `TableLeftCell`, `TableMergeCell`, `TableRightCell`, `TableUpperCell` | Cell navigation and merging |
| `TableDeleteRow` | TableDeleteRow |
| `TablePropertyDialog`, `HShapeObject`, `ShapeTableCell` | TablePropertyDialog |
| `HSet.SetItem`, `HAction.GetDefault`, `HAction.Execute`, `Read-HwpXmlDocument`, `Select-HwpParagraphText`, `ConvertFrom-HwpTextReference`, `Get-HwpTextExport` | Calling from PowerShell |

## Recording a feature

When an edit relies on an action, parameter set, or COM member with no entry here for the current build:

1. Look it up in the installed manuals (machine setup, [api-sources.md](api-sources.md)): action in `ActionTable_2504`, items in `ParameterSetTable_2504`, member in `HwpAutomation_2504` or the installed type library.
2. Write `scripts/probes/<feature>.ps1` defining `Invoke-HwpProbe -Hwp`, which builds what it needs (text, a table) with generic sample content on the blank document the probe runner provides, exercises the feature, and returns one ordered dictionary of observations. Keep it small and ASCII where possible, so it reruns on any machine, and save it, like every script in the skill, as UTF-8 with BOM (Windows PowerShell 5.1 misreads Korean without one). Build with the document helpers of `scripts/hwp-document.ps1` (`Add-HwpText`, `New-HwpTable`, ...) rather than copying their COM calls, and follow the shape of the existing probes: any helper of the probe's own as a named function with typed parameters, every COM call whose result is not used piped to `Out-Null`, and COM return values cast with `[bool]` before they go into the dictionary. A probe that called a scriptblock instead (`& $insert 'x'`) failed with "Unable to cast Int32 to String"; the cause was not pinned down. Put the expected observations, the ones this entry records, in a `checks` dictionary of Booleans inside the result: the runner fails the probe and lists `failedChecks` when any is false, so `ok: true` means the recorded behaviour still holds, not just that nothing threw. Read text with `Get-HwpTextExport`, never `GetTextFile` directly (native-edit.md).
3. Run it:

   ```powershell
   pwsh.exe -NoProfile -STA -File "<skill>/scripts/hwp-probe.ps1" -ProbeScript "<skill>/scripts/probes/<feature>.ps1" -OutputPath "<scratch>/<feature>.json"
   ```

   Add `-Overwrite` to replace an earlier JSON at the same path. The runner uses its own Hancom process and saves nothing; the JSON records the build, observations, and any error. (`-InputPath` runs a probe on a copy of a document for one-off investigation; the JSON then names that document, so it stays in scratch.)
4. Add or update the entry below: how to call it, what was observed (including surprises), `verified: <build>, <date>`, the probe file, the manual sections consulted, and the UI name with its menu path and shortcut from the installed help (api-sources.md), or "none (COM only)". Entries and probe files describe Hancom behavior only; the user's document paths, file names, and content stay out of them.
5. Tell the user which skill files changed; they live in the skills repository and stay uncommitted until the user says otherwise.

Recording is done when the probe file exists, its JSON reports `ok: true` on the current build, and the entry names that build.

Re-verifying on a new build (machine setup step 3): `hwp-probe.ps1 -All -OutputPath <scratch folder>` runs every probe in `scripts/probes/`; append the build to entries whose probes pass (each entry lists only the builds its probe actually ran on; nothing more is expected), and for a probe whose `failedChecks` lists a check, read its result, rewrite the entry and the check for what this build does, and note the difference by build. A failure with no `hancomBuild` happened while starting Hancom; `errorDetail` holds the position and stack trace.

## Calling from PowerShell

- Most actions: `$set = $Hwp.HParameterSet.H<SetName>`, `$Hwp.HAction.GetDefault('<Action>', $set.HSet)`, set items through wrapper properties or `$set.HSet.SetItem('<Item>', value)`, then `$Hwp.HAction.Execute('<Action>', $set.HSet)`.
- `HSet` exposes no `Item` or `CreateItemArray` to PowerShell, and some wrappers lack properties for documented items (`HShapeObject` has no `ShapeType`); set those with `HSet.SetItem` and read results back from markup with `Read-HwpXmlDocument $Hwp` (from `hwp-document.ps1`, available to task scripts and probes). It returns an `XmlDocument`: query it with `SelectNodes`, and match regular expressions against its `.OuterXml`.
- To select one paragraph's whole text, call `Select-HwpParagraphText $Hwp <para> '<expected text>'` (also from `hwp-document.ps1`). HWPML's `CHAR` text leaves out inline elements such as `<LINEBREAK/>`, which still take a position each, so the end position is not simply the text length. The helper tries the text length plus 0–8 (`-MaxExtra`), compares each block's `saveblock` text with line breaks removed against the expected text, and returns the end position that matches, leaving the block selected; it throws when none matches. Pass `-Start 16` for a document's first paragraph. The `saveblock` text of a block from position 0 starts with the paragraph's bullet or number (`○ `), which is not `CHAR` text, and the TEXT export writes some characters as numeric references (`•` as `&#8226;`); the helper decodes those and, from position 0, accepts a prefix of up to 16 characters before the whole expected text. Verified: 12.0.0.4645, 2026-12-16, on two real documents (an HWPX with bullets and a line break, an HWP with `•`): all 68 plain body paragraphs selected; the line-break paragraph ended at text length + 1.
- Array items need the action-object route; see TableCreate.
- verified: 11.0.0.9166, 2026-11-25; 12.0.0.4645, 2026-12-16

## Entries

### AllReplace

- Call: `$set = $Hwp.HParameterSet.HFindReplace; $Hwp.HAction.GetDefault('AllReplace', $set.HSet)`; set `FindString`, `ReplaceString`, `IgnoreMessage = 1`, `Direction = 2` (whole document); then `$Hwp.HAction.Execute('AllReplace', $set.HSet)`. The probe places the cursor with `$Hwp.MovePos(2, 0, 0)` (document start) or `MovePos(3, 0, 0)` (document end).
- Observed: every occurrence is replaced regardless of cursor position. The return value follows the cursor, not the result: from the document start it returned `False` even after replacing; from the document end it returned `True`; with no occurrence it returned `False`. Confirm success by counting occurrences in `GetTextFile('TEXT','')` before and after; `Invoke-HwpReplaceAll $Hwp '<find>' '<with>' <expected count>` (hwp-document.ps1) does both and throws, changing nothing, when the count before differs (verified 12.0.0.4645, 2026-12-19).
- verified: 11.0.0.9166, 2026-11-25; 12.0.0.4645, 2026-12-16
- Probe: `scripts/probes/allreplace.ps1`
- Manual: `ParameterSetTable_2504` § 57 FindReplace (`Direction` 2 = whole document; `IgnoreMessage` suppresses message boxes).
- UI: 찾아 바꾸기 [편집-찾아 바꾸기] (Ctrl+F2), 모두 바꾸기.

### Text input and breaks (InsertText, BreakLine, BreakPara, BreakPage, special spaces)

- Call: `Add-HwpText $Hwp '<text>'` (hwp-document.ps1: `HInsertText.Text` with `GetDefault` and `Execute('InsertText')`; every probe types this way since 2026-12-19); `$Hwp.HAction.Run('BreakLine' | 'BreakPara' | 'BreakPage' | 'InsertFixedWidthSpace' | 'InsertNonBreakingSpace')`.
- Observed: `BreakLine` puts `<LINEBREAK/>` inside the paragraph, which `GetTextFile('TEXT','')` drops (the two lines run together). `BreakPara` starts a paragraph that inherits the current char and paragraph shape. `BreakPage` starts a paragraph marked `PageBreak="true"`, and `$Hwp.PageCount` then reads 2. `InsertFixedWidthSpace` and `InsertNonBreakingSpace` put `<FWSPACE/>` and `<NBSPACE/>` into the text. Each `Run` returned `True`.
- verified: 11.0.0.9166, 2026-11-25; 12.0.0.4645, 2026-12-16
- Probe: `scripts/probes/text-input.ps1`
- Manual: `ActionTable_2504` (InsertText, BreakLine, BreakPara, BreakPage); `ParameterSetTable_2504` § 72 InsertText.
- UI: typing; Enter (문단 나누기); Shift+Enter (강제 줄 나눔); 쪽 나누기 [쪽-쪽 나누기] (Ctrl+Enter); 고정폭 빈칸 (Alt+Space); 묶음 빈칸 (Ctrl+Alt+Space).

### PageSetup

- Call: `HSecDef`; set `PageDef.PaperWidth`, `PaperHeight`, `LeftMargin`, `RightMargin`, `TopMargin`, `BottomMargin`, `HeaderLen`, `FooterLen`, `GutterLen` (HWPUNIT, 1 mm = 283.465); `HSet.SetItem('ApplyClass', 24)`, `HSet.SetItem('ApplyTo', 3)` (whole document).
- Observed: `PAGEDEF`/`PAGEMARGIN` hold exactly the values set. A blank document starts with left/right 8504, top 5668, bottom 4252, header/footer 4252.
- verified: 11.0.0.9166, 2026-11-25; 12.0.0.4645, 2026-12-16
- Probe: `scripts/probes/page-setup.ps1`
- Manual: `ActionTable_2504` PageSetup (SecDef); `ParameterSetTable_2504` § 87 PageDef, § 102 SecDef.
- UI: 편집 용지 [파일-편집 용지] (F7), [기본] tab: 용지 종류, 용지 방향, 용지 여백.

### PageNumPos, PageHiding

- Call: `HPageNumPos` with `DrawPos = 5` (bottom centre), `NumberFormat = 0`, `SideChar = [int][char]'-'`; `HPageHiding.Fields = 0x20` (page number) with the caret on the page to hide.
- Observed: `<PAGENUM FormatType="Digit" Pos="BottomCenter" SideChar="-"/>`, rendered as `- n -`; `<PAGEHIDING HidePageNum="true"/>` hides the number on that page.
- verified: 11.0.0.9166, 2026-11-25; 12.0.0.4645, 2026-12-16
- Probe: `scripts/probes/page-number.ps1`
- Manual: `ParameterSetTable_2504` § 88 PageHiding, § 90 PageNumPos.
- UI: 쪽 번호 매기기 [쪽-쪽 번호 매기기] (Ctrl+N,P); 감추기 [쪽-감추기] (Ctrl+N,S).

### CharShape

- Call: `HCharShape`; for each language (`Hangul`, `Latin`, `Hanja`, `Japanese`, `Other`, `Symbol`, `User`) `HSet.SetItem` `FaceName<Lang>`, `FontType<Lang>`, `Ratio<Lang>`, `Spacing<Lang>`, `Size<Lang>` (relative size, `RELSIZE`), `Offset<Lang>` (`CHAROFFSET`); `Height` (HWPUNIT, 100 = 1 pt), `Bold`, `Italic`, `UnderlineType` (1 bottom, 2 centre, 3 top) with `UnderlineShape = 0` (solid) and `UnderlineColor`, `SuperScript`, `SubScript`, `TextColor` (0x00BBGGRR); execute before typing, or with a block selected (see Selecting and deleting ranges) to change existing text.
- Observed: applies to text typed afterwards and carries into new paragraphs. On a selected block, `Execute` applies only the items set and splits runs at the block's edges: `Bold` on three letters made one bold run, `SuperScript` on one letter one superscript run, and `Spacing<Lang>` over a block holding normal, bold and superscript runs changed the spacing of all three and kept bold and superscript. `FontType` 1 records a TrueType font (`Type="ttf"` in the font list), 2 a Hancom HFT font (`Type="hft"`, e.g. HCI Poppy); copy the type an inspected document shows. `TextColor` is stored as the same integer. Each of the items above shows up as the matching markup (`<ITALIC/>`, `<UNDERLINE Shape="Solid" Type="Bottom"/>`, `<SUPERSCRIPT/>`, `RELSIZE`, `CHAROFFSET`). Some downloaded documents carry `<STRIKEOUT Type="Continuous" Shape="3D"/>` on every shape and render no strikeout; a blank document's shapes carry none, so leave it unset when rebuilding. Retyping a paragraph that mixes sizes (for example body text with a smaller parenthetical): after deleting its whole text and typing the new text, select the whole paragraph and set `Height` explicitly, then select only the part that differs and set its `Height`; relying on the inherited shape gave unstable sizes (observed on a real document, 2026-12-16).
- verified: 11.0.0.9166, 2026-11-25; on a block 2026-11-26; 12.0.0.4645, 2026-12-16
- Probes: `scripts/probes/char-shape.ps1`, `scripts/probes/char-shape-selection.ps1`
- Manual: `ParameterSetTable_2504` § 13 CharShape.
- UI: 글자 모양 [서식-글자 모양] (Alt+L); [기본] tab: 글꼴, 크기, 상대 크기 (`Size<Lang>`), 장평 (`Ratio`), 자간 (`Spacing`), 글자 위치 (`Offset`), 진하게, 기울임, 밑줄, 글자 색; [확장] tab: 밑줄 모양. On a block: 진하게 (Ctrl+B, Alt+Shift+B), 위 첨자 (Alt+Shift+P).

### ParagraphShape

- Call: `HParaShape`: `AlignType` (0 justify, 1 left, 2 right, 3 centre, 4 distribute, 5 divide), `LineSpacingType = 0` with `LineSpacing` in percent, `LeftMargin`, `RightMargin`, `Indentation`, `PrevSpacing`, `NextSpacing`, `Condense`, `WidowOrphan`, `BreakNonLatinWord`, `LineWrap`.
- Observed: margins and spacing (the manual's "URC") are stored unchanged, as the same numbers `PARAMARGIN` shows, so values from an inspected document copy across directly. `LineWrap`, which the manual mislabels as a line-height flag: 0 = `Break`, 1 = `Squeeze` (letter spacing tightens to keep the paragraph on one line), 2 = shown empty in HWPML. In the 한글 2020 UI, `Squeeze` is "한 줄로 입력" on the [확장] tab of 문단 모양, stored in `PARASHAPE`. The [셀] tab of 표/셀 속성 has an option with the same name that is stored on the cell's `PARALIST` instead (see TablePropertyDialog). Copy whichever one the inspected document uses. A negative `Indentation` is a hanging indent and is stored unchanged (`Indent="-3964"`). `PutBullet` sets `HeadingType` 3 (bullet); `HeadingType = 0` removes a bullet or number heading. `BreakNonLatinWord` 1 is stored as `true` (Korean words may split across lines) and 0 as `false` (lines break between words, and justified lines spread the spaces instead). Applies to the caret paragraph and carries into following ones.
- verified: 11.0.0.9166, 2026-11-26; 12.0.0.4645, 2026-12-16
- Probe: `scripts/probes/para-shape.ps1`
- Manual: `ParameterSetTable_2504` § 91 ParaShape.
- UI: 문단 모양 [서식-문단 모양] (Alt+T); [기본] tab: 정렬 방식, 여백, 첫 줄 들여쓰기/내어쓰기 (`Indentation`), 간격 (줄 간격, 문단 위/아래), 줄 나눔 기준 한글 단위 글자 (1) / 어절 (0) (`BreakNonLatinWord`), 최소 공백 (`Condense`); [확장] tab: 외톨이줄 보호, 한 줄로 입력 (`LineWrap`). Bullets: 글머리표 적용/해제 [서식-글머리표 적용/해제] (Ctrl+Shift+Delete).

### TableCreate (with TableLowerCell, MoveDocEnd)

- Call: arrays need the action-object route: `$action = $Hwp.CreateAction('TableCreate'); $set = $action.CreateSet(); $action.GetDefault($set)`; `SetItem` `Rows`, `Cols`, `WidthType = 2`, `HeightType = 1`; `$set.CreateItemArray('ColWidth', n)` and `'RowHeight'`, each filled with `.SetItem(index, value)`; `$table = $set.CreateItemSet('TableProperties', 'Table')` with `TreatAsChar = 1`, `CellMargin<Side>`, `OutsideMargin<Side>`; `$action.Execute($set)`. Through `HParameterSet.HTableCreation`, `CreateItemArray` returns nothing and the arrays cannot be filled; that route still makes a table of default cell sizes, treated as a character: `New-HwpTable $Hwp <rows> <cols>` (hwp-document.ps1), which the cell probes use.
- Observed: cell width = `ColWidth` + 2 × `CellMargin` (stored as the table's `INSIDEMARGIN`); cell height = `RowHeight` + 2 × the same margin. The caret starts in the first cell; `TableLowerCell` moves down; `MoveDocEnd` leaves the table into an empty paragraph that table creation adds after it. New cells store their own 510/141 `CELLMARGIN` with `HasMargin="false"`. Cells normally follow the table's common inner margin; "안 여백 지정" (`HasMargin`) is turned on only for a cell whose margin should differ from it, and only then is `CELLMARGIN` used (changing `CELLMARGIN` alone left the render unchanged). A second table in the same document received the previous table's outside margin instead of the requested one; set it again with TablePropertyDialog.
- verified: 11.0.0.9166, 2026-11-25; 12.0.0.4645, 2026-12-16
- Probe: `scripts/probes/table.ps1`
- Manual: `ActionTable_2504` (TableCreate, TableLowerCell, MoveDocEnd); `ParameterSetTable_2504` § 115 Table, § 116 TableCreation; `HwpAutomation_2504` CreateItemArray.
- UI: 표 만들기 [입력-표-표 만들기] (Ctrl+N,T), with 글자처럼 취급 (`TreatAsChar`).

### TablePropertyDialog

- Call, caret inside the table: `$set = $Hwp.HParameterSet.HShapeObject; $Hwp.HAction.GetDefault('TablePropertyDialog', $set.HSet)`. Table outside margin: `HSet.SetItem('OutsideMargin<Side>', value)`. Margins of the caret cell: `HSet.SetItem('ShapeType', 3)`, `HSet.SetItem('ShapeCellSize', 0)`, `ShapeTableCell.HasMargin = 0`, `ShapeTableCell.Margin<Side> = value`. Then `Execute`.
  The cell option "한 줄로 입력": `HSet.SetItem('ShapeType', 3)` and `ShapeTableCell.LineWrap = 1` or `2`.
- Observed: the first form changes that table's `OUTSIDEMARGIN`; the second changes only the caret cell's `CELLMARGIN`, with `HasMargin` staying `false`, so the cell keeps following the table's inner margin; set `HasMargin = 1` only when the cell's margin should differ from the table's. `ShapeTableCell.LineWrap` sets the caret cell's `PARALIST` `LineWrap`: 1 = `Squeeze`, 2 = `Keep`; the cell's paragraph shapes stay `Break`. The manual lists no `ShapeType` values; 3 is the cell case observed here.
- verified: 11.0.0.9166, 2026-11-25; 12.0.0.4645, 2026-12-16
- Probes: `scripts/probes/cell-margin.ps1`, `scripts/probes/table.ps1`
- Manual: `ActionTable_2504` TablePropertyDialog (ShapeObject); `ParameterSetTable_2504` § 105 ShapeObject (`ShapeTableCell`, `ShapeType`), § 10 Cell, § 77 ListProperties (`LineWrap`: 0 normal, 1 no wrap, 2 keep one line by adjusting spacing; HWPML names 1 `Squeeze` and 2 `Keep`, so the manual's order and the markup names disagree — confirm by rendering before relying on either).
- UI: 표/셀 속성 [표 디자인-표/셀 속성] (P); [여백/캡션] tab: 바깥 여백 (`OutsideMargin`); [셀] tab: 안 여백 지정 (`HasMargin`, `Margin<Side>`), 한 줄로 입력 (`ShapeTableCell.LineWrap`).

### CellBorderFill

- Call, caret in a cell (no block selection needed): `HCellBorderFill`; `HSet.SetItem` `BorderType<Side>` (line type code), `BorderWidth<Side>` (width code), colours `BorderCorlorLeft` (spelled as in the manual), `BorderColorRight`, `BorderColorTop`, `BorderColorBottom`; solid fill `FillAttr.Type = 1`, `FillAttr.WinBrushFaceColor`, `FillAttr.WinBrushHatchColor = 0`, `FillAttr.WinBrushFaceStyle = -1`; no fill `FillAttr.Type = 0`.
- Observed: applies to the caret cell. The left colour follows `BorderCorlorLeft`; `BorderColorLeft` is accepted and ignored. Width codes 1 = 0.12 mm and 9 = 0.7 mm appear as those widths in `BORDERFILL`.
- verified: 11.0.0.9166, 2026-11-25; 12.0.0.4645, 2026-12-16
- Probe: `scripts/probes/cell-border-fill.ps1`
- Manual: `ParameterSetTable_2504` § 5 BorderFill, § 11 CellBorderFill, § 32 DrawFillAttr, "기타 정보" 1) 선 종류, 2) 선 굵기.
- UI: 셀 테두리/배경 [표 디자인-셀 테두리/배경], 각 셀마다 적용; [테두리] and [배경] tabs.

### Cell navigation and merging

- Call, caret in a table: first cell `Run('TableColPageUp')` then `Run('TableColBegin')`; moves `TableRightCell`, `TableLeftCell`, `TableLowerCell`, `TableUpperCell`; merge: caret in the block's top-left cell, `TableCellBlock`, `TableCellBlockExtend`, move to the bottom-right cell, `TableMergeCell`, then `Cancel`.
- Observed: `TableRightCell` walks grid positions row by row, wrapping to the next row, and returns `False` at the last cell. A merged cell is entered again on every row it spans (a 3-row merge collected text from three visits), so fill a merged table by simulating that walk and writing each cell on its first visit. Merging cells that hold text concatenates their text, so merge while the cells are empty; merging bottom-right spans first keeps the moves from the first cell regular.
- verified: 11.0.0.9166, 2026-11-25; 12.0.0.4645, 2026-12-16
- Probe: `scripts/probes/table-cells.ps1`
- Manual: `ActionTable_2504` (TableColPageUp, TableColBegin, TableRightCell, TableLeftCell, TableCellBlock, TableCellBlockExtend, TableMergeCell).
- UI: 셀 블록 (F5), 셀 블록 연장 (F5 twice); 셀 합치기 [표 디자인-셀 합치기] (M). The moves are ActionTable's 셀 이동 actions.

### SetCurFieldName (cell names)

- Call, caret in the cell: `$Hwp.SetCurFieldName('<name>', 1, '', '')` (option 1 = cell).
- Observed: the cell gets `Name="<name>"` in markup and appears in `GetFieldList(1, 1)` as `<name>{{0}}`.
- verified: 11.0.0.9166, 2026-11-25; 12.0.0.4645, 2026-12-16
- Probe: `scripts/probes/table-cells.ps1`
- Manual: `HwpAutomation_2504` SetCurFieldName, GetCurFieldName (`hwpFieldCell` = 1).
- UI: 표/셀 속성 [셀] tab, 필드 이름.

### TableDeleteRow

- Call, caret in the row: `Run('TableDeleteRow')`.
- Observed: deletes the caret's row (also with a single-cell block). With a block extended over two rows beside a merged cell it returned `False` and deleted nothing, so delete such rows one at a time and check `RowCount`. A merged cell loses the deleted rows from its span.
- verified: 11.0.0.9166, 2026-11-25; 12.0.0.4645, 2026-12-16
- Probe: `scripts/probes/table-cells.ps1`
- Manual: `ActionTable_2504` TableDeleteRow (TableDeleteLine); `ParameterSetTable_2504` § 117 TableDeleteLine.
- UI: 줄/칸 지우기 [표 디자인-줄/칸 지우기] (Alt+Delete).

### PutFieldText and MoveToField

- Call: `$Hwp.PutFieldText('<name>{{n}}', 'text')`; `$Hwp.MoveToField('<name>{{n}}', $true, $true, $false)` puts the caret at the start of the field without selecting.
- Observed: on a cell field, `PutFieldText` replaces all of the cell's paragraphs with one paragraph that keeps the shape of the cell's last paragraph (a left- then right-aligned cell came out right-aligned); reset the paragraph shape afterwards when the first and last differ. `MoveToField` returned `True` and is a dependable way into a named cell, from which `Table*Cell` moves reach unnamed neighbours: `Enter-HwpCellFromField $Hwp '<name>{{n}}' @('TableRightCell', ...)` (hwp-document.ps1) does both and throws when one fails, and `Set-HwpListText $Hwp '<expected>' '<new>'` then replaces the cell's whole text after confirming it, throwing and changing nothing when it differs (verified 12.0.0.4645, 2026-12-19). `GetFieldText('<name>{{n}}')` reads a field back; strip a trailing U+0002, which some builds add.
- verified: 11.0.0.9166, 2026-11-25; 12.0.0.4645, 2026-12-16
- Probe: `scripts/probes/fields-and-ranges.ps1`
- Manual: `HwpAutomation_2504` PutFieldText, MoveToField.
- UI: none (COM only); the field is the cell's 필드 이름 (see SetCurFieldName).

### Selecting and deleting ranges

- Call: root-list paragraphs: `Run('MoveDocBegin')`, `$Hwp.SelectText(startPara, startPos, endPara, endPos)` (end position excluded), `Run('Delete')`. To the end of the document: caret at a paragraph start, `Run('MoveLeft')` to the previous paragraph's end, `Run('MoveSelDocEnd')`, `Run('Delete')`. A cell's contents: `Run('MoveListBegin')`, `Run('MoveSelListEnd')`, `Run('Delete')`, then type. Part of a paragraph: `SelectText(para, start, para, end)`, confirm the block with `[string]$Hwp.GetTextFile('TEXT', 'saveblock')` before acting on it, and drop it with `Run('Cancel')`.
- Observed: `SelectText(1, 0, 3, 0)` + `Delete` removed paragraphs 1–2 whole. `MoveLeft` at a paragraph start lands at the end of the previous paragraph, so deleting from there to the document end leaves no empty paragraph; deleting from the paragraph start and then `DeleteBack` left one behind on a real document. The cell sequence empties the cell and keeps its first character shape for the new text. Positions count each control as 8 (the section and column definitions at the start of a document's first paragraph put its first character at 16) and each inline element as 1 (고정폭 빈칸 `<FWSPACE/>`, 강제 줄 나눔 `<LINEBREAK/>`); `InnerText` of the markup skips those elements, so count them when computing positions from HWPML, or let `Select-HwpParagraphText` find the end of a whole paragraph (Calling from PowerShell). When its positions select nothing, `SelectText` returned `True` on 11.0.0.9166 and `False` on 12.0.0.4645; `saveblock` then returns empty text on both, so confirm a block by its `saveblock` text, not by the return value. Text typed after deleting part of a paragraph takes the shape of the character before the caret, not that of the deleted text. `saveblock` text kept curly quotes and 「」 intact.
- verified: 11.0.0.9166, 2026-11-25; within a paragraph 2026-11-26; 12.0.0.4645, 2026-12-16
- Probes: `scripts/probes/fields-and-ranges.ps1`, `scripts/probes/char-shape-selection.ps1`
- Manual: `HwpAutomation_2504` SelectText, GetTextFile (`saveblock`: the selected block only; not while an object is selected); `ActionTable_2504` (MoveSelDocEnd, MoveListBegin, MoveSelListEnd, Delete, MoveLeft, Cancel).
- UI: 블록 설정 (F3, or drag), then Delete; 블록 해제 (Esc).

### Measuring laid-out lines (Measure-HwpParagraphLines)

- Call: `Measure-HwpParagraphLines $Hwp <para> [-List <list>]` (`hwp-document.ps1`). It sets the caret to the paragraph start, then per line reads `$Hwp.GetPosBySet()` (`List`, `Para`, `Pos`), runs `MoveLineEnd`, reads the end, and goes on with `MoveLineDown` + `MoveLineBegin` until the caret leaves the paragraph; each line's text is read afterwards by `SelectText` + `saveblock`. It returns `lineCount`, `lastLineRatio` (last line width / widest line, `$null` for one line) and `lines` (`begin`, `end`, `text`, `width`). Widths are rough (`Get-HwpTextWidth`: Hangul and other wide characters 1, the rest 0.5), not measured glyph widths.
- Observed: line boundaries follow the layout: consecutive lines share a boundary (one line's end position is the next one's start), the lines join to the paragraph text, and a paragraph that runs onto the next page is measured whole. A boundary position also counts as the next line's start, so the caret is never set back to one while walking (that would skip a line). `KeyIndicator` (which reports the line on the page) cannot be called from PowerShell: its out parameters do not bind (`Cannot convert ... to type "ref"`).
- Use: finding paragraphs whose last line is short (for example a last line at 30 % of the width or less, to be shortened), without rendering and reading pages; `-Mode Inspect` writes `paragraphLines` for body paragraphs. Confirm the paragraphs you change on the rendered page.
- verified: 12.0.0.4645, 2026-12-16 (probe; and on a copy of a real 6-page HWP manuscript: line counts and last lines of the body paragraphs on pages 1–2 matched the rendered pages, including one that ran onto page 2)
- Probe: `scripts/probes/paragraph-lines.ps1`
- Manual: not checked (the manuals were not installed); `MoveLineBegin`/`MoveLineEnd`/`MoveLineDown` and `GetPosBySet` behaved as their names say.
- UI: Home/End (줄 처음/끝), ↓ (아래 줄).

### Laid-out lines from a saved HWPX (Read-HwpxParagraphLines)

- Call (runner only; a task script cannot save): `Save-HwpxLayoutCopy $Hwp <path>` (`$Hwp.SaveAs(<path>, 'HWPX', '')` with prompts answered, `hwp-reading.ps1`), then `Read-HwpxParagraphLines <path>`. `-Mode Inspect` does this for `paragraphLines`.
- Observed: each body paragraph's `hp:linesegarray` has one `hp:lineseg` per laid-out line, and its `textpos` is the line's start in COM positions: a character 1, `hp:tab` 8, `hp:lineBreak` 1, and 8 for `hp:secPr`, each child of `hp:ctrl` (`hp:colPr`, `hp:fieldBegin`, `hp:fieldEnd`, `hp:bookmark`) and `hp:tbl`. The first line's `textpos` is 0 even where COM starts it after a section's 16 positions of controls. `section0.xml`, `section1.xml`, … number paragraphs from 0 each, while COM (`SetPos`, `GetPosBySet`) and HWPML number them on across sections, so the sections are read in order. Hancom stores no page count in the file; `PageCount` was right without moving the caret (22 pages, at open and after `SaveAs`). After `SaveAs` the open document is the saved file, which Hancom holds: it can be read (shared) but not deleted until Hancom opens or clears another document. No prompt was raised, tracked changes included. On a paragraph holding a bookmark, `Measure-HwpParagraphLines` found the right line starts but empty line text; the HWPX gives the text.
- Use: `paragraphLines` without walking the caret (80 paragraphs: 9.2 s with the caret, about 0.3 s to save and read). A paragraph holding an element not listed above (a picture, an equation, a footnote, a tracked-change mark) is measured with the caret.
- verified: 12.0.0.4645, 2026-12-18 (fixtures: line starts and text of every body paragraph matched the caret on a two-section document with a tab, a line break, a field, a bookmark and a table; and on an 80-paragraph text document)
- Probe: `tests/hwp-edit/make-fixtures.ps1`, checked by `tests/hwp-edit/run-tests.ps1` (no Hancom needed)
- Manual: `GetTextFile` takes only `HWP`, `HWPML2X`, `HTML`, `UNICODE` and `TEXT` (HwpAutomation_2504, pp. 24–25), so HWPX has to be saved to a file. The HWP 5.0 format document describes the same line records (`HWPTAG_PARA_LINE_SEG`).

### Moving blocks without the clipboard (Export-HwpBlock, Import-HwpBlock)

- Call: `$Hwp.SelectText(p, 0, p + 1, 0)` (paragraph p with its paragraph end), `$data = Export-HwpBlock $Hwp 'HWPML2X'`, `Run('Cancel')`, `$Hwp.SetPos(0, q, 0)`, `Import-HwpBlock $Hwp $data 'HWPML2X'`. The helpers (`hwp-document.ps1`) wrap `GetTextFile(format, 'saveblock')` and `SetTextFile(data, format, 'insertfile')`; the format is `'HWPML2X'` (UTF-16 XML text) or `'HWP'` (base64 of the binary).
- Observed: the block goes in as new paragraphs before paragraph q and keeps the source's paragraph shape, character shapes per run, and bullet (`○`). `HWPML2X` reuses the existing shape IDs, so the shape lists do not grow. `HWP` gave the copy a new paragraph shape with the same content under a new ID in the probe document (not in the real HWPX), so prefer `HWPML2X`. An HWPML block can be edited as XML before it goes in (for example `CHAR` text), so a template paragraph can be filled before insertion. `SetTextFile` returns 1 on success. The system clipboard is not touched. `SelectText(p, 0, p, 9999)` does not clamp the end to the paragraph end: it selects nothing (`saveblock` is empty; the return value differs by build, see Selecting and deleting ranges); use `Select-HwpParagraphText` (Calling from PowerShell) to select a paragraph's text.
- Use: building a block of new paragraphs from template paragraphs (native-edit.md, Restructuring a block). Do not use `Copy`/`Paste` for this: they go through the system clipboard, overwrite what the user copied, and `Paste` once returned False with nothing pasted in a probe run on 12.0.0.4645.
- verified: 12.0.0.4645, 2026-12-16 (probe, both formats; and on a copy of a real HWPX with a bulleted paragraph: both formats kept the bullet and shapes, shape-list sizes unchanged, edited HWPML text inserted)
- Probe: `scripts/probes/block-transfer.ps1`
- Manual: `HwpAutomation_2504` GetTextFile (`saveblock`), SetTextFile (`insertfile`), SelectText, SetPos.

### InsertPicture

- Call: `$ctrl = $Hwp.InsertPicture('<path>', $true, 0, $false, $false, 0, 0, 0)` (all eight arguments; width and height are whole millimetres), then `$props = $ctrl.Properties`, `SetItem('Width'|'Height', HWPUNIT)`, `SetItem('TreatAsChar', 1)`, `SetItem('OutsideMargin<Side>', value)`, `$ctrl.Properties = $props`.
- Observed: six arguments fail ("Cannot find an overload"). The control's `CtrlID` is `gso`. Real size follows the pixels at 96 dpi (200 px = 15000 HWPUNIT); the properties then set the exact `SIZE`. A picture whose markup shows an original size (`OriWidth`/`OriHeight`) different from `IMAGEDIM` or non-zero `XPos`/`YPos` was scaled or cropped in an earlier edit; inserting the same file at the same `SIZE` places it identically but resamples slightly differently (JPG logos differed only inside their boxes).
- verified: 11.0.0.9166, 2026-11-25; 12.0.0.4645, 2026-12-16
- Probe: `scripts/probes/picture.ps1`
- Manual: `HwpAutomation_2504` InsertPicture; `ParameterSetTable_2504` § 105 ShapeObject.
- UI: 그림 [입력-그림] (Ctrl+N,I), then the size in the picture's properties.

### Replacing a picture in place

- Call: walk the controls from `$ctrl = $Hwp.HeadCtrl` with `$ctrl = $ctrl.Next` until `$null`, keeping those whose `[string]$ctrl.CtrlID` is `gso`; for each, `$anchor = $ctrl.GetAnchorPos(0)` (`Item('List')`, `Item('Para')`, `Item('Pos')`) and `$props = $ctrl.Properties`. Replace them last first: `$Hwp.DeleteCtrl($ctrl)`, `$Hwp.SetPos(list, para, pos)`, `$new = $Hwp.InsertPicture(...)` (InsertPicture), then copy the placement items one by one onto `$new.Properties` with `SetItem(item, $props.Item(item))` and assign it back. Items: `TreatAsChar`, `AffectsLine`, `VertRelTo`, `VertAlign`, `VertOffset`, `HorzRelTo`, `HorzAlign`, `HorzOffset`, `FlowWithText`, `AllowOverlap`, `WidthRelTo`, `Width`, `HeightRelTo`, `Height`, `ProtectSize`, `TextWrap`, `TextFlow`, `OutsideMargin<Side>`.
- Observed: the walk reaches pictures inside table cells too; a picture in a cell is anchored in the cell's list (`List` above 0). `DeleteCtrl` and `SetPos` returned `True`, and the new picture took the old one's anchor, size and placement, a floating one (`TreatAsChar` 0, offsets from paragraph and column) included. Assigning the old `Properties` set whole (`$new.Properties = $props`) brings the old image back as well as its placement, so copy the items instead. A deleted picture's `BinItem` number is reused by the next inserted one, so compare image data, not `BinItem`, to tell old from new. Pictures are distinguished by `Width`x`Height` when no two share a size. On a five-page press release (HWPX, nine pictures: logos, one floating, three full-width images) every picture was replaced with nothing else moving.
- verified: 12.0.0.4645, 2026-12-19
- Helpers: `Get-HwpDrawingObjects $Hwp` lists the drawing objects (Ctrl, List, Para, Pos, Width, Height, Size) and `Set-HwpPicture $Hwp <object> '<image path>'` replaces one this way (hwp-document.ps1); the probe replaces two pictures with it.
- Probe: `scripts/probes/picture-replace.ps1`
- Manual: `HwpAutomation_2504` HeadCtrl, Ctrl (Next, CtrlID, Properties, GetAnchorPos), DeleteCtrl, SetPos; `ParameterSetTable_2504` § 105 ShapeObject.
- UI: 그림 바꾸기 ([그림] 탭 > 바꾸기/저장 > 그림 바꾸기, keeping the picture's size; also in [문서 정보] > 그림 정보).

### IsTrackChange, TrackChangeApplyAll (tracked changes)

- Call: `$Hwp.IsTrackChange = $false` (read/write property; reads back `1`/`0`); `$Hwp.HAction.Run('TrackChangeApplyAll')`.
- Observed: `Read-HwpXmlDocument` shows no tracked-change marks at all; observe them by saving an HWPX copy and counting `<hp:insertBegin>`/`<hp:deleteBegin>` in `Contents/section0.xml` and `<hh:trackChanges>` in `header.xml`. Tracking state is bit 1 of `<hh:trackchageConfig flags>` (spelled so in HWPX): 56 → 57 when turned on, 61 → 60 when turned off. Turning tracking off leaves existing marks in place. `TrackChangeApplyAll` returned `False` yet removed every insert/delete mark and the `trackChanges` records, keeping the displayed final text unchanged; text typed afterwards created no new marks. A document saved with marks still pending is what prompts Hancom's tracked-change dialog on save. Once tracking has been used, a direct `GetTextFile` call raises a "선택한 파일 형식으로 저장할까요?" prompt that blocks the hidden process (seen on 12.0.0.4645); read text through `Get-HwpTextExport`, which answers it.
- verified: 11.0.0.9166, 2026-12-03; 12.0.0.4645, 2026-12-16
- Probe: `scripts/probes/track-change.ps1`
- Manual: `HwpAutomation_2504` IsTrackChange; `ActionTable_2504` TrackChangeApplyAll (변경추적: 문서에서 변경내용 모두 적용).
- UI: 변경 내용 추적 [검토-변경 내용 추적] (on/off); 문서의 모든 변경 내용 적용 [검토-적용-문서에서 변경 내용 모두 적용].

### CreatePageImage

- Call: `$Hwp.CreatePageImage('<file>.bmp', pageIndex, dpi, 24, 'bmp')` after `Run('MoveDocEnd')`.
- Observed: on a freshly opened five-page press release with tables, pictures and a drawing object, pages 2–5 returned `False` until the caret had visited the document end; a plain 20-page document rendered every page either way. The Render runner therefore moves to the end first.
- verified: 11.0.0.9166, 2026-11-25; 12.0.0.4645, 2026-12-16
- Probe: `scripts/probes/page-image.ps1` (plain document; the failure needs a richer document to reproduce)
- Manual: `HwpAutomation_2504` CreatePageImage.
- UI: none (COM only).
