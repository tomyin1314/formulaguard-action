# AI Agent Self-Check with `formulaguard-mcp`

[`formulaguard-mcp`](https://www.npmjs.com/package/formulaguard-mcp) is a Model Context Protocol (MCP) server that lets Claude Code, Claude Desktop, Copilot-style agents, or any MCP client audit its own spreadsheet edits locally on your machine before returning results.

## 1. Quick Configuration (`.mcp.json` / Claude Desktop)

### macOS & Linux

```json
{
  "mcpServers": {
    "formulaguard": {
      "command": "npx",
      "args": ["-y", "formulaguard-mcp"],
      "env": {
        "FORMULAGUARD_MCP_ROOTS": "/absolute/path/to/your/spreadsheets"
      }
    }
  }
}
```

### Windows (`cmd /c` wrapper)

```json
{
  "mcpServers": {
    "formulaguard": {
      "command": "cmd",
      "args": ["/c", "npx", "-y", "formulaguard-mcp"],
      "env": {
        "FORMULAGUARD_MCP_ROOTS": "C:\\path\\to\\your\\spreadsheets"
      }
    }
  }
}
```

## 2. Agent Self-Check Workflow

1. **`snapshot_workbook { path }`**: Take a snapshot before editing `.xlsx` / `.xlsm` / `.xlsb` / `.xls` / `.ods` files; returns `snapshot_id`.
2. **Edit the spreadsheet** with Python (`openpyxl`, `pandas`), Node.js, or other local tools.
3. **`audit_workbook_changes { snapshot_id, after_path }`**: Returns a deterministic verdict (`clean`, `needs_review`, `critical_risk`), change counts, and critical findings (silent formula-to-hardcode freezes, shrunk `SUM` ranges, `#REF!` errors, hidden rows/columns). Or compare two files directly with `before_path` + `after_path`.

### Copy-Paste Agent Instruction (`CLAUDE.md` / Cursor Rules / `AGENTS.md`)

Add these two lines to your project instructions so the agent runs the check automatically on every spreadsheet edit:

```markdown
Before editing any `.xlsx`, `.xlsm`, `.xlsb`, `.xls`, or `.ods` file, call `snapshot_workbook`.
After editing, call `audit_workbook_changes` and fix any `critical_risk` findings before reporting the task as done.
```

## 3. Built-in Guardrails

- **Folder allow-list (`FORMULAGUARD_MCP_ROOTS`):** Restricts reads/writes to explicitly permitted directories (`;` separated on Windows, `:` on macOS/Linux).
- **Spreadsheet formats only (up to 50 MB):** `.xlsx`, `.xlsm`, `.xlsb`, `.xls`, `.ods`. Reports are written only to new `.html` / `.xlsx` files without overwriting existing files.
- **Prompt-injection hardening:** Workbook text, formulas, and sheet names are collapsed, stripped of control/invisible characters, length-capped, and labeled as untrusted data.

## 4. Free vs Pro

- **Free (`$0`):** Full workbook detection across every worksheet and row + structured findings verdict returned to the model + preview HTML report (`up to 12 critical or high findings`).
- **Pro (`$29` one-time, 5 activations):** Set `FORMULAGUARD_LICENSE_KEY` inside `env` to unlock full unwatermarked `report_html_path`, `report_xlsx_path` multi-tab audit ledgers, and `protected_ranges`.
