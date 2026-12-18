# Hancom automation API sources

Where facts about Hancom actions, parameter sets, and COM members come from, and which source wins when they disagree. Sources checked 2026-11-25.

## Precedence

1. **Live probe** on the installed Hancom with `scripts/hwp-probe.ps1`, recorded in [verified-api.md](verified-api.md). Only a probe proves behavior.
2. **Installed type library**: exact COM method/property names and argument types for the installed build. It lists no action IDs and no valid values.
3. **Official 2504 manuals**: action IDs, parameter-set items, value meanings. They name no 한글 version, and the installed build can behave in ways they do not describe; on 한글 2020, for example, `AllReplace`'s return value follows the cursor rather than the result ([verified-api.md](verified-api.md)).
4. **Older unversioned manuals**: background only.

## Version policy

Work against one Hancom build per machine: the one `HWPFrame.HwpObject` launches. Verified facts carry that build in [verified-api.md](verified-api.md) (`verified: 11.0.0.9166, 2026-11-25`). A fact verified on another build counts as unverified here until a probe re-confirms it. Other builds installed on the same machine stay out of scope.

Every runner records the build it used (`hancomBuild` in `inspection.json`, `pages.json`, and probe JSON; the final line of Edit and Fill). To look it up without starting Hancom (read-only; a 32-bit Hancom registers its server under `WOW6432Node`):

```powershell
$clsid = (Get-ItemProperty 'Registry::HKEY_CLASSES_ROOT\HWPFrame.HwpObject\CLSID').'(default)'
$server = foreach ($view in 'CLSID','WOW6432Node\CLSID') {
    $key = "Registry::HKEY_CLASSES_ROOT\$view\$clsid\LocalServer32"
    if (Test-Path $key) { (Get-ItemProperty $key).'(default)'; break }
}
$exe = $server -replace '\s+-Automation$',''
(Get-Item $exe).VersionInfo.FileVersion
```

## Official manuals

The official page https://developer.hancom.com/hwpautomation (section "1. API 매뉴얼") links to files in the GitHub repository `hancom-io/devcenter-archive`, whose README describes it as the store for files the Hancom Developer Center provides. Download base: `https://github.com/hancom-io/devcenter-archive/raw/main/hwp-automation/<file>`.

| File | Covers | On official page | Bytes | Git blob SHA-1 |
| --- | --- | --- | --- | --- |
| `ActionTable_2504.pdf` | Action IDs, their parameter sets, descriptions | yes | 1,836,391 | `162e5e70f812515d9a90e3fd888f328e6f80e26f` |
| `ParameterSetTable_2504.pdf` | Parameter-set items, types, values | yes | 2,296,519 | `50ff092e81c81f8bba54a17d98b6aa4d909e6f87` |
| `HwpAutomation_2504.pdf` | `HwpObject` methods and properties | yes | 988,629 | `9985830b299ee1958ed41ab89e57fb8fc531bca7` |
| `한글오토메이션EventHandler추가_2504.pdf` | Automation events | yes | 117,892 | `a46b8a88c844ff2a638b42645ea8fc8334c2e42d` |
| `HwpAutomation.pdf` | Older object manual | archive only | 1,376,810 | `aba0ead7e0ef6f2f76fab3a8e849bbb86d211553` |
| `ActionObject.pdf` | Action object | archive only | 177,287 | `20c091c89aebe2867110652dc16e0c0ad1ce8870` |
| `ParameterSetObject.pdf` | Parameter-set object | archive only | 390,822 | `6e6618964229b4350a62c54b72576186a591d1ac` |

The 2504 files were uploaded 2025-04-21; nothing newer than 2504 existed on 2026-11-25. The security module ZIP is on the same page; see [security-module.md](security-module.md).

Check a copy: `git hash-object --no-filters -- <file>` must equal the blob SHA above. Check for newer releases with `https://api.github.com/repos/hancom-io/devcenter-archive/contents/hwp-automation` (lists name, size, blob SHA).

Terms: the page allows free personal non-commercial use and requires a Hancom license for commercial use. The manuals therefore stay outside this skill and its repository.

Installed copies: `scripts/setup-api-manuals.ps1` keeps the four official files, and the file format document below, in `%LOCALAPPDATA%\Hancom\HwpAutomation\manuals\` and accepts a file only when its blob SHA matches; it pins the same SHAs as the tables in this file, so update both together. It copies from a folder the user names (`-From`) or downloads from the official source (`-Download`) after the user approves. Search them through `pdftotext -layout` output kept in a scratch folder; section headings such as `57) FindReplace :` locate parameter sets.

## File format

Hancom's download center (https://www.hancom.com/support/downloadCenter/hwpOwpml, "HWP/OWPML 형식") publishes the `.hwp` format documents. It offers no OWPML (`.hwpx`) specification; that format is the national standard KS X 6101 (개방형 워드프로세서 마크업 언어(OWPML) 문서 구조).

| File | Covers | Bytes | Git blob SHA-1 |
| --- | --- | --- | --- |
| `한글문서파일형식_5.0_revision1.3.pdf` | HWP 5.0 binary format, revision 1.3 (2018-11-08) | 830,986 | `00f6449b984ef5fd4131bad2ea1059e33a971567` |

Download: `https://cdn.hancom.com/link/docs/<file>`. Checked 2026-12-18.

What it says about versions: format 5.0 is written by 한글 products released from October 2000 on (한글 워디안, 2002, 2005, 2007, 2010, 2014, 2018 and later); 한글 3.0 to 97 wrote the older 3.x format. A 5.0 file is a Windows compound file whose `FileHeader` stream starts with `HWP Document File` followed by the version `0xMMnnPPrr` (for example 5.0.3.0); some records need a minimum version, such as tracked changes from 5.0.3.2. `.hwpx` is a separate format (XML in a ZIP, from 한글 2010) that holds the same document model: 5.0's `HWPTAG_PARA_LINE_SEG` record corresponds to OWPML's `hp:lineseg`.

Terms (the document's own copyright page): anyone may read, copy, distribute, publish and use it; distribution is limited to unmodified originals or copies that include the latest version.

## UI help

The help that ships with the installed build names the options users see and says what they do, which maps a user's wording to the setting behind it. It documents the UI, not COM names, so the setting still needs a probe. The same name can label different settings: "한 줄로 입력" appears on both 문단 모양 [확장] and 표/셀 속성 [셀].

It is `Resource\Hwp\Help\ko-KR\Hwp.chm` beside the `hwp.exe` that COM launches (version policy above). Copy it to a scratch folder without spaces in its path and run `hh.exe -decompile out Hwp.chm` there; pages are HTML in code page 949, e.g. `table\tableattribute\table(cellattribute).htm`, `format\paragraph\paragraph_expanded.htm`.

## Installed type library

The type library registered as `{7D2B6F3C-1D95-4E0C-BF5A-5EE564186FBC}` (HwpObject 1.0) gives the installed build's interfaces, including parameter-set object properties such as `HFindReplace.FindString`. Its path is under `HKEY_CLASSES_ROOT\TypeLib\{7D2B6F3C-1D95-4E0C-BF5A-5EE564186FBC}\1.0\0\win32`; `HwpAutomation.tlb` sits in the same `Bin` folder. Read it with `LoadTypeLibEx(path, REGKIND_NONE)`, which neither starts Hancom nor registers anything.
