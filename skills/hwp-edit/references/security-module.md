# Hancom security module setup

The skill contains no Hancom DLL or ZIP. Download the security module from the official page and retain the accompanying notices/instructions:

https://developer.hancom.com/hwpautomation

Choose **보안모듈(Automation).zip**, extract it, and find `FilePathCheckerModuleExample.dll`. The page explains the current-user registry entry and the `RegisterModule` call. Follow Hancom's usage/licensing terms; downloading from the official source is not a grant of additional redistribution or commercial rights.

## Hancom COM registration

The module test, and every runner, starts Hancom through the `HWPFrame.HwpObject` COM class. A Hancom install sometimes leaves that registration out; COM then fails with 0x80040154 (REGDB_E_CLASSNOTREG) and updating Hancom does not add it. The registration lives at `HKEY_CLASSES_ROOT\WOW6432Node\CLSID\{2291CF00-64A1-4877-A9B4-68CFE89612D6}\LocalServer32`, whose default value is `...\Hwp.exe -Automation`, and `Hwp.exe -Regserver` writes it (Hancom developer forum, topic 1689, answered by a Hancom developer).

`Start-OwnedHwp` reads the `Hwp.exe` path from that registration, starts `Hwp.exe -Automation` itself with a hidden window, waits until it has registered its class (it then creates an `ATL:` window, about 3 s on 12.0.0.4645), and connects through COM, which attaches to that process. However Hancom is started (by COM, by `Start-Process` or by `CreateProcess`), an invisible window of it (`HwndWrapper[Hwp.exe;;...]`) takes the foreground about 2–5 s after start and keeps it until Hancom quits or the user clicks back into their window: the user's caret disappears meanwhile. Hancom has no option against this (its forum: automation cannot be kept from taking focus), so runs reuse a kept Hancom instead of starting one each time (`Use-KeptHwp`, `Save-KeptHwp`; observed on 12.0.0.4645, 2026-12-16). COM may still launch a second `Hwp.exe -Automation -Embedding` that holds no document; `Stop-OwnedHwp` stops it with the owned process. Do not set `XHwpWindows.Item(0).Visible = $false`: the window is already hidden, and the call moves the focus.

`setup-security-module.ps1 -Mode Check` reports it as `ComRegistered` and `ComServer` (the Hwp.exe it names, read from either registry view the way the runners read it). When it is missing, or points to a Hwp.exe other than the installed one, do not register it yourself: it needs administrator rights, the only setup step that does. Find the installed Hwp.exe (`<Program Files (x86)>\Hnc\<Office ...>\HOffice<nnn>\Bin\Hwp.exe`, highest version) and give the user this line for an ordinary PowerShell, which raises the UAC prompt:

```powershell
Start-Process '<path to Hwp.exe>' -ArgumentList '-Regserver' -Verb RunAs -Wait
```

A Hancom window may flash or none may appear. When the user reports it done, run the check again before installing the module.

## Check the current registration

```powershell
pwsh.exe -NoProfile -STA -File "<skill>/scripts/setup-security-module.ps1" -Mode Check
```

This only reads the registry, file existence, and hash. It does not start Hancom, copy files, or change settings. In a sandbox the registry read may need the appropriate execution permission; do not interpret access denied as a missing module.

## Explicit setup from a user-downloaded DLL

Open Hancom windows may stay open; the helper tests the module in its own separate Hancom process and closes only that one. Preview the operation:

```powershell
pwsh.exe -NoProfile -STA -File "<skill>/scripts/setup-security-module.ps1" -Mode Install -ModulePath "C:\downloads\security-module\FilePathCheckerModuleExample.dll" -WhatIf
```

To install, execute the same command without `-WhatIf`.

With the user's approval to download (file `보안모듈(Automation).zip`, about 140 KB, from the official archive the page links to), `-Download` replaces `-ModulePath`: the helper downloads the ZIP into a new temporary folder, extracts it, and uses only a `FilePathCheckerModuleExample.dll` inside it that matches the pinned SHA-256 below, then deletes the temporary folder.

```powershell
pwsh.exe -NoProfile -STA -File "<skill>/scripts/setup-security-module.ps1" -Mode Install -Download
```

Run setup from the user's own terminal when the agent's shell keeps a private copy of the current-user registry (as the Claude desktop app does); otherwise the registration is not visible to Hancom or to later runs. Run this only when the user requests module setup/migration; ordinary document editing does not implicitly authorize registry changes.

The helper verifies the known DLL SHA-256, copies it into a versioned directory under `%LOCALAPPDATA%\Hancom\HwpAutomation\`, sets the single named current-user registry value, and checks Hancom's `RegisterModule` return value. It does not delete the old DLL, alter unrelated settings, use regsvr32, or install into the skill/Git directory. A registration/COM-check failure restores the prior named registry value; the copied DLL is retained for diagnosis. An unsuccessful rollback is reported explicitly.

Known DLL SHA-256 (the DLL, not the ZIP):

```text
9AC5B97C47AC8AED1E8BCA27A3EEF39411361D8F68C262509F0C40A8F9D21BB6
```

This pin matches the installed DLL checked during setup-helper validation. The current official ZIP has not been freshly downloaded and independently hashed. If an official newer DLL differs, stop and verify the new release before updating the pin; do not silently skip validation.

## Manual registration alternative

Keep the downloaded DLL in a stable folder outside a disposable repository. Register:

- Key: `HKEY_CURRENT_USER\Software\HNC\HwpAutomation\Modules`
- Value name: `FilePathCheckerModuleExample`
- Type: `REG_SZ`
- Data: the DLL's full absolute path

The edit runner calls `RegisterModule('FilePathCheckDLL','FilePathCheckerModuleExample')` before opening a file. Installation of Hancom itself is separate. Keep the DLL at its registered path.

Before deleting or moving any folder containing the registered DLL, migrate the module to a stable location and verify registration. Merely adding this guide or helper does not migrate an existing registration.

A kept Hancom cannot be reached through `New-Object -ComObject HWPFrame.HwpObject` again: once its first client has released it, a new COM object starts another Hancom. `Use-KeptHwp` therefore binds it from the Running Object Table (`!HwpObject.120.<n>`; the name is recorded when the run that started it ends) and checks its window's process (PID plus start time) and that it holds one blank, unsaved document; the user's own Hancom registers there too and is never bound by name. Its idle watchdog (`hwp-watchdog.ps1 -Mode Idle`, a hidden process whose arguments name the kept process) is stopped when a run takes it; when its time runs out it quits that Hancom if the same checks pass, and otherwise stops it (exit codes in the script's header), so a kept Hancom never outlives its watchdog. The same script with `-Mode Run` is each run's watchdog, which stops the run's Hancom when a dialog has blocked the run past `-TimeoutSeconds`. `RegisterModule` is called only once per process: on a kept Hancom it returns false, and the module stays accepted (a reused Hancom opens files without the security dialog). A `.hwp` the user opens from Explorer while one is kept opens in a new Hancom, not in the kept one (observed on 12.0.0.4645, 2026-12-16).