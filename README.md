# FormulaGuard — Excel Formula Diff CLI, GitHub Action & MCP Server

**Audit `.xlsx`, `.xlsm`, `.xlsb`, `.xls`, and `.ods` formula changes locally or in CI pipelines—with zero Excel COM, zero Java/JVM, zero .NET, and zero workbook uploads.**

- **Live Web App (Offline PWA for Mac, Windows & Linux):** https://formulaguard.tabwright.dev/
- **Mac Alternative Guide:** https://formulaguard.tabwright.dev/spreadsheet-compare-mac
- **Formula Comparison Guide:** https://formulaguard.tabwright.dev/compare-excel-formulas
- **Machine Context (`llms.txt`):** https://formulaguard.tabwright.dev/llms.txt
- **npm Packages:** [`formulaguard`](https://www.npmjs.com/package/formulaguard) (CLI) · [`formulaguard-mcp`](https://www.npmjs.com/package/formulaguard-mcp) (MCP Server)

![FormulaGuard Root-Cause vs Cascade Risk Triage](assets/formulaguard-triage-preview.png)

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

Copy [`examples/formulaguard-audit.yml`](examples/formulaguard-audit.yml) to `.github/workflows/formulaguard-audit.yml` in your repository. It automatically detects changed `.xlsx`, `.xlsm`, and `.xlsb` files against the PR base commit, runs `npx --yes formulaguard batch ... --align smart --fail-on critical --markdown`, posts findings into the GitHub Step Summary, and uploads audit artifacts.

No Excel desktop license, Java JVM, or `.NET` runtime is needed—runs cleanly on `ubuntu-latest`.

---

## AI Agent Self-Check (`npx formulaguard-mcp`)

Let Claude Desktop, Claude Code, or any MCP client snapshot a workbook before editing and verify its own edits afterward (`snapshot_workbook` → edit → `audit_workbook_changes`). See [docs/mcp-setup.md](docs/mcp-setup.md) for `.mcp.json` configuration and folder allow-list safety (`FORMULAGUARD_MCP_ROOTS`).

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

Everything runs on your own machine—spreadsheet contents are never uploaded.

| Capability | Free (`$0`) | Pro (`$29` one-time, 5 activations) |
| :--- | :--- | :--- |
| **CLI (`npx formulaguard`) & MCP (`npx formulaguard-mcp`)** | **Full detection across every worksheet & row**, exit codes, JSON & Markdown outputs | Everything in Free + full unwatermarked HTML reports, `.xlsx` diff ledger (`--xlsx`), and custom Protected Ranges (`--protect`) |
| **Web App (`formulaguard.tabwright.dev`)** | Up to **2 worksheets / 500 rows per sheet**; watermarked preview report (up to **12 critical or high findings**) | Full workbooks, unwatermarked HTML sign-off reports, `.xlsx` diff ledger, and saved Protected Ranges |

Contact: `tabwright.dev@gmail.com`
