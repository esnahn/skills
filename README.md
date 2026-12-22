# skills

Agent skills for Claude Code, Codex, and other agents that read `SKILL.md` folders.

| Skill | Description |
| --- | --- |
| [hwp-edit](skills/hwp-edit/SKILL.md) | Windows에서 한컴 COM으로 HWP·HWPX 문서의 본문·서식·표를 읽고 편집하고 새로 만들며, 저장 결과와 렌더링된 페이지를 검증합니다. Read, edit, and create HWP/HWPX documents through Hancom COM on Windows, then verify the saved file and rendered pages. |
| [calendar-from-text](skills/calendar-from-text/SKILL.md) | 자연어 텍스트에서 일정을 추출해 캘린더에 등록합니다. Turn natural-language text into a calendar event and add it to the user's calendar. |
| [claude-browser-private-network](skills/claude-browser-private-network/SKILL.md) | 사설 네트워크(내부 IP) 사이트에서 Claude 데스크톱 내장 브라우저의 JS 확인 창을 끄는 설정을 안내합니다. Guide the user through turning off the Claude desktop built-in browser's JS confirmation prompt on private-network sites. |

## Install

With the [skills CLI](https://github.com/vercel-labs/skills) (Node.js 22.20 or later):

```powershell
npx skills add esnahn/skills -l                     # List the skills in this repository
npx skills add esnahn/skills -g -s hwp-edit         # Install one skill globally
```

Or copy a folder under `skills/` into your agent's skills directory (for example `~/.claude/skills` or `~/.agents/skills`).

## Requirements

- **hwp-edit:** Windows, Hancom Office 한글 with COM automation, and Windows PowerShell. The skill's *Machine setup* section walks through the security module and the official Hancom API manuals; neither is bundled here. Optionally, [rhwp](https://github.com/edwardkim/rhwp) reads documents without starting Hancom; the same section installs it separately.
- **calendar-from-text:** a calendar tool or connector in the agent's session. Without one, the skill reports the extracted event for you to add by hand.
- **claude-browser-private-network:** Windows and the Claude desktop app. User-invoked only (`/claude-browser-private-network`).

## Tests

`tests/` holds tests that need no Hancom; they are not part of the skills.

```powershell
pwsh -NoProfile -File tests/hwp-edit/run-tests.ps1   # hwp-edit document reading, on saved fixtures
```

## License

[MIT](LICENSE)
