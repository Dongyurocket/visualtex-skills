# VisualTeX Agent Skills

Portable Agent Skills for driving a local [VisualTeX](https://github.com/paulhe666/visualtex) MCP server (`visualtex-mcp.exe`, 22 tools) across Word, PowerPoint, WPS Office, and standalone LaTeX rendering / formula OCR workflows.

## Included Skills

| Skill | Purpose | Reference Modules |
| --- | --- | --- |
| [`visualtex-formulas`](skills/visualtex-formulas/SKILL.md) | Live Word / PowerPoint / WPS formula authoring, editing, batch conversion (MathType / VisualTeX OLE / Office OMML / picture), numbering, cross-references, font sizing, display layout repair, large-document Windows troubleshooting, plus standalone LaTeX rendering and screenshot formula OCR. | `references/word-workflow.md`, `references/windows-word-pitfalls.md`, `references/ppt-layout.md`, `references/ocr-and-render.md` |

## Prerequisites

1. VisualTeX `1.3.3+` installed locally with **Settings → AI Assistant (MCP)** enabled.
2. `visualtex` MCP server registered in the host client (`%LOCALAPPDATA%\VisualTeX\visualtex-mcp.exe`).

## Distribution (`stack` v2)

Registered in `stack/stack.json` under `skills.sources` (`id: "visualtex"`, `mode: "subdir"`, `sourceRoot: "skills"`). Sync across canonical, Proma workspaces, and CLI/IDE hosts via:

```powershell
stack skills sync --only visualtex
```
