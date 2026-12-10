---
name: claude-browser-private-network
description: Guide the user through turning off the Claude built-in browser's JS confirmation prompt on private-network (internal IP) sites.
disable-model-invocation: true
---

# Turn off the JS prompt on private-network sites

On a site that resolves to an internal IP, the Claude desktop built-in browser asks for confirmation before running JS, which blocks navigation. Only two keys under `preferences` in `claude_desktop_config.json` turn this prompt off. The app's allowed-sites list and `settings.local.json` have no effect on it.

The user edits the file and restarts the app. Edits made while Claude is still running in the tray do not take effect, and quitting Claude ends this session too. This skill's job is to prepare the exact values the user pastes in, and to walk them through the steps.

## 1. Pick the origins

Take the origin (`https://host`, no trailing `/`) from the address the user gives, or else from the built-in browser tab that is blocked. If the site is used both with and without `www`, each form is its own origin.

Done: the list of origins to add is settled.

## 2. Look up the internal IPs

Resolve each origin's host:

```powershell
Resolve-DnsName <host> -Type A | Where-Object IPAddress | Select-Object -ExpandProperty IPAddress
```

A private-range address (`10.*`, `172.16–31.*`, `192.168.*`) is the pin value. If a host resolves to no private address, this prompt is not the cause: tell the user so and stop.

Done: every origin has its private IP.

## 3. Read the current settings

The file is `%LOCALAPPDATA%\Claude-Data\<account folder>\claude_desktop_config.json`, where the account folder starts with `claude_`. It holds other settings too, so read only the two keys:

```powershell
$f = Get-ChildItem "$env:LOCALAPPDATA\Claude-Data\*\claude_desktop_config.json" | Select-Object -First 1
$p = (Get-Content $f.FullName -Raw | ConvertFrom-Json).preferences
$f.FullName
$p.launchPreviewPrivateNetworkTrustedOrigins | ConvertTo-Json -AsArray
$p.launchPreviewPrivateNetworkTrustPins | ConvertTo-Json
```

For an origin already listed, compare its pinned IPs with step 2. If the IP changed, fixing that pin is the job.

Done: each origin is classed as "add", "replace IP", or "already correct".

## 4. Guide the user

Walk the user through these steps, filling in the real file path and values:

1. Right-click the tray icon and **quit Claude completely**. Closing the window leaves it running in the tray.
2. Open the settings file in Notepad.
3. Add the values to the two keys inside `preferences`, creating a key inside `preferences` if it is missing. Keep the existing entries and append after a comma.
   - `launchPreviewPrivateNetworkTrustedOrigins`: an array of origin strings
     `"https://example.go.kr"`
   - `launchPreviewPrivateNetworkTrustPins`: an object mapping each origin to an array of IPs
     `"https://example.go.kr": ["10.0.0.1"]`
4. Save, and start Claude again.
5. Reopen the site and check that clicks and navigation work with no prompt.

Show the lines to add for each key in a separate code block the user can copy as is. Remind them that the whole file is JSON: entries are separated by commas, with no comma after the last one.

Done: the user has the file path, the values for both keys, and the quit → edit → restart order.
