# Permissions

## What the plugin approves by itself

`plugins/office-skills/hooks/permissions.py` is a `PreToolUse` hook. It auto-approves only these
exact, single, read-only commands (no `;`, `&&`, pipes, redirections or substitutions), and only
when the script path resolves to this plugin's own copy:

| Command | Why it is safe |
|---|---|
| `…/scripts/env_detect [app]` | Environment detection |
| `…/scripts/office-config path\|show\|get KEY\|setup-status SKILL\|learnings-path` | Reads the configuration |
| `…/scripts/open_guard FILE` | Reads lock files and process information |
| `…/skills/office-convert/scripts/docbuilder.sh check\|path` | Version report (at most one cached version query) |
| `…/skills/<skill>/scripts/check` | Status report |
| `[uv run -q --script] …/skills/word/scripts/docx_ops.py dump FILE [--json]` | Reads a .docx |
| `[uv run -q --script] …/skills/slides/scripts/pptx_ops.py dump FILE [--json]` | Reads a .pptx |
| `[uv run -q --script] …/skills/slides/scripts/images.py credits DIR` | Reads `credits.json` |
| `[uv run -q --script] …/skills/sheets/scripts/xlsx_ops.py dump FILE [--json] [--sheet NAME] [--rows N]` | Reads a workbook |
| `[uv run -q --script] …/skills/sheets/scripts/tables_extract.py FILE --list` | Lists the tables of a file |
| `[uv run -q --script] …/skills/pdf/scripts/pdf_ops.py info FILE [--json]` / `form FILE` / `audit FILE` | Reads a PDF (PdfCraft opens a staged copy; nothing is written next to the file) |

Everything else gets no decision from the hook, so Claude Code asks as usual: renders,
conversions, edits, installs, downloads (`docbuilder.sh install|update`), `office-config set`, and
the write tools of the MCP servers. Your own `deny` and `ask` rules always win over the hook.

## MCP servers

The plugin starts four MCP servers (WordCraft, GridCraft, DeckCraft, PdfCraft) through
`scripts/mcp-launch`. Each one is confined to:

- **read and write:** the project folder of the session, plus `OFFICE_MCP_READ_ROOTS` /
  `OFFICE_MCP_WRITE_ROOTS` from your configuration;
- if the app's Flatpak sandbox cannot see those folders, `OFFICE_WORK_DIR` instead (a warning is
  logged).

GridCraft's server has no folder confinement of its own; its Flatpak sandbox (the folders you
granted to the app) is the only limit.

## Optional rules you may add

```json
{
  "permissions": {
    "allow": [
      "Bash(*/office-skills/scripts/oo_render *)",
      "Bash(*/office-skills/scripts/fidelity_check *)"
    ],
    "ask": [
      "Bash(*/office-skills/skills/office-convert/scripts/docbuilder.sh install*)",
      "Bash(*/office-skills/skills/office-convert/scripts/docbuilder.sh update*)"
    ]
  }
}
```

`oo_render` and `fidelity_check` never modify their input; they write a new file or nothing.
