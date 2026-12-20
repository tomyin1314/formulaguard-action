# FormulaGuard — Excel Formula Diff CLI, GitHub Action & MCP Server

**Audit `.xlsx`, `.xlsm`, `.xlsb`, `.xls`, and `.ods` formula changes locally or in CI pipelines—with zero Excel COM, zero Java/JVM, zero .NET, and no workbook upload by FormulaGuard itself.**

- **Try 3-Second Live Demo (Zero Upload):** [**Inspect an AI-broken SaaS P&L workbook in your browser →**](https://formulaguard.tabwright.dev/?demo=ai-saas-pnl)
- **Live Web App (Offline PWA for Mac, Windows & Linux):** https://formulaguard.tabwright.dev/
- **Guides:** [Check AI-Edited Excel Formulas](https://formulaguard.tabwright.dev/check-ai-excel-formulas) · [Mac Spreadsheet Compare Alternative](https://formulaguard.tabwright.dev/spreadsheet-compare-mac) · [Compare Excel Formulas](https://formulaguard.tabwright.dev/compare-excel-formulas)
- **Machine Context (`llms.txt`):** https://formulaguard.tabwright.dev/llms.txt
- **npm Packages:** [`formulaguard`](https://www.npmjs.com/package/formulaguard) (CLI) · [`formulaguard-mcp`](https://www.npmjs.com/package/formulaguard-mcp) (MCP Server)
- **Demo Video (YouTube):** https://www.youtube.com/watch?v=J0AN9uPpLMM
- **MCP Server Directories:** [![FormulaGuard MCP server](https://glama.ai/mcp/servers/tomyin1314/formulaguard-action/badges/score.svg)](https://glama.ai/mcp/servers/tomyin1314/formulaguard-action) [![Listed on mcpservers.org](https://mcpservers.org/badge.svg)](https://mcpservers.org/servers/tomyin1314/formulaguard-action)
[![Indexed on TensorBlock MCP Index](https://mcp-index.tensorblock.co/v1/servers/github-tomyin1314-formulaguard-action-e9ec37e2/badge.svg)](https://www.tensorblock.co/mcp/servers/github-tomyin1314-formulaguard-action-e9ec37e2)

- **Software Directories:** [G2](https://www.g2.com/products/formulaguard/reviews) · [Capterra](https://www.capterra.com/p/10301562/FormulaGuard/) · [GetApp](https://www.getapp.com/all-software/a/formulaguard/) · [Software Advice](https://www.softwareadvice.com/product/808885-FormulaGuard/)

[![FormulaGuard 14s Interactive Demo — Catching a Silent AI Formula Freeze](assets/formulaguard-demo-en.gif)](https://formulaguard.tabwright.dev/?demo=ai-saas-pnl)

*Click the demo above to run the preloaded `Q4 P&L` audit 100% locally in your browser (`C10` silent formula freeze `=SUM(C6:C9)` → `142800`, `C5` shrunk `SUM` range, `C12` `#REF!`).*

---

## Why Teams Use FormulaGuard in CI & AI Workflows

Standard `git diff` treats `.xlsx` and `.xlsm` files as opaque binary ZIP archives. Existing diff utilities either require Windows desktop Excel COM, a Java JVM, or `.NET`—and still flood reviewers with raw numeric changes when one tax/FX assumption recalculates 300 downstream cells.

FormulaGuard inspects workbook formulas and cell graphs directly on **Node.js 18+**:

- **Silent Formula Freeze Detection:** Catches `=SUM(...)` or model formulas overwritten with hardcoded static numbers—even when the displayed number did not change.
- **Shortened Aggregate Ranges & New Errors:** Flags `SUM(B2:B50) -> SUM(B2:B48)`, newly hidden rows/columns, sheet mismatches, and `#REF!`, `#NAME?`, `#VALUE!`, `#DIV/0!` errors.
- **Root-Cause vs Cascaded Recalc Isolation:** Separates direct logic/assumption edits from downstream recalculated cells across Defined Names and Excel Structured Tables.
- **`openpyxl` Uncached Formula Distinction:** Separates intact formulas missing `<v>` cached tags from deleted values.
- **CI-Ready PR Gates:** Exits cleanly (`0` pass, `1` risk threshold reached, `2` unauditable file such as Git LFS pointer) with Markdown summaries for `$GITHUB_STEP_SUMMARY`.

---

## Quickstart CLI (`npx formulaguard`)

```bash
# Audit a single workbook pair (exits with code 1 if critical risks are found)
npx --yes formulaguard before.xlsx after.xlsx --fail-on critical --markdown

# Audit changed spreadsheets across two folders with smart row/column alignment
npx --yes formulaguard batch ./baseline ./edited --align smart --fail-on high --markdown
```

---

## GitHub Actions Pull Request Gate

Copy [`examples/formulaguard-audit.yml`](examples/formulaguard-audit.yml) to `.github/workflows/formulaguard-audit.yml` in your repository. It automatically detects changed `.xlsx`, `.xlsm`, and `.xlsb` files against the PR base commit, runs `npx --yes formulaguard batch ... --align smart --fail-on critical --markdown`, and posts the findings into the GitHub Step Summary.

No Excel desktop license, Java JVM, or `.NET` runtime is needed—runs cleanly on `ubuntu-latest`.

Read this before you rely on it:

- **Workbooks are paired by file path, so a renamed, new or deleted workbook is not compared.** A rename shows up as one deleted and one new file; nothing is compared and the check can still pass. The workflow prints how many workbook pairs it actually audited. When changed workbooks were skipped it adds a "Manual review needed" note to the step summary and a warning annotation, but the check stays green, so review those files by hand. Workbooks inside a folder whose name starts with a dot are skipped too.
- **This is not the local-only mode.** The workflow runs on a GitHub-hosted runner, which receives the workbooks from your repository. By default nothing is uploaded: the step summary lists file names, verdicts and counts. The per-file HTML reports contain formulas and displayed cell values, so they are uploaded as a workflow artifact only if you add the repository variable `FORMULAGUARD_UPLOAD_REPORTS` with the value `true`. GitHub stores artifacts with the workflow run, so check who can read them in your repository before you turn that on.
- **Not yet run on a GitHub-hosted runner.** The shell logic was exercised locally against synthetic workbooks (changed, renamed, new, deleted and dot-folder cases). The `if:` condition on the upload step and the `npx` call have not been run in a real workflow.

---

## AI Agent Self-Check (`npx formulaguard-mcp`)

Let Claude Desktop, Claude Code, Cursor, Codex, or any MCP client snapshot a workbook before editing and verify its own edits afterward (`snapshot_workbook` → edit → `audit_workbook_changes`):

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

**Auto-trigger rule for `CLAUDE.md` / Cursor Rules / `AGENTS.md`:**

```markdown
Before editing any `.xlsx`, `.xlsm`, `.xlsb`, `.xls`, or `.ods` file, call `snapshot_workbook`.
After editing, call `audit_workbook_changes` and fix any `critical_risk` findings before reporting the task as done.
```

See [docs/mcp-setup.md](docs/mcp-setup.md) for Windows (`cmd /c`) config, folder allow-list safety (`FORMULAGUARD_MCP_ROOTS`), and prompt-injection hardening.

You can also browse `formulaguard-mcp`'s tools, inspect its quality score, or test it online with MCP Inspector via its [Glama MCP server listing](https://glama.ai/mcp/servers/tomyin1314/formulaguard-action), or view it on [mcpservers.org](https://mcpservers.org/servers/tomyin1314/formulaguard-action).

---

## How FormulaGuard Compares

| Tool | macOS / Linux CI | Runtime Required | AI Formula Freeze Detection | Root vs Cascade Isolation | Output & Automation |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **FormulaGuard (`formulaguard`)** | Yes (`ubuntu-latest`, macOS, Win) | Node.js 18+ (or Browser PWA) | Built-in (`=SUM` freezes, shrunk ranges, uncached `openpyxl`) | Yes (traces cells, Defined Names, Tables) | Markdown PR summary, JSON, exit codes, HTML / `.xlsx` ledger (Pro) |
| **Microsoft Spreadsheet Compare** | Windows only | Office Pro Plus / Enterprise | Manual diff only | Flat cell diff | Windows desktop GUI |
| **na-ka-na/ExcelCompare** | Linux/macOS/Win | Java (JVM) | Textual cell diff | No | Stdout diff text |
| **git-diff-xlsx** | Linux/macOS/Win | `.NET` runtime | Raw `textconv` dump | No | Terminal text diff |
| **xlCompare / PerfectXL** | Windows desktop | Windows Excel / desktop binary | Partial / risk rules | Varies by tier | Commercial Windows desktop |

---

## Pricing & Plan Limits

The web app, CLI and MCP server run on your own machine and never upload spreadsheet contents. The GitHub Actions workflow runs on a GitHub-hosted runner instead (see above).

| Capability | Free (`$0`) | Pro (`$29` one-time, 5 activations) |
| :--- | :--- | :--- |
| **CLI (`npx formulaguard`) & MCP (`npx formulaguard-mcp`)** | **Full detection across every worksheet & row**, exit codes, JSON & Markdown outputs | Everything in Free + full unwatermarked HTML reports, `.xlsx` diff ledger (`--xlsx`), and custom Protected Ranges (`--protect`) |
| **Web App (`formulaguard.tabwright.dev`)** | Up to **2 worksheets / 500 rows per sheet**; watermarked preview report (up to **12 critical or high findings**) | Full workbooks, unwatermarked HTML sign-off reports, `.xlsx` diff ledger, and saved Protected Ranges |

Contact: `tabwright.dev@gmail.com`
