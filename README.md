# Folira

Folira is a local Model Context Protocol (MCP) server for Excel and Word files on Windows. Connect it to a compatible MCP client to find spreadsheet rows, compare document content, edit a working copy, and inspect the result.

**Release status** · `0.1.0-preview.15` is an unsigned Windows x64 preview that can be built from source. The portable ZIP is the current evaluation package. Releases also carry the Windows installer with the desktop companion; both are in development, and the installer's per-user mode has been piloted on one host while the all-users mode awaits validation. [Validation and release status](docs/VALIDATION.md)

## What you can do

| Workflow | Capabilities |
| --- | --- |
| Read and search Excel | Inspect sheets and structures, read selected ranges, find rows by key or date, search values without knowing the headers, and read notes and threaded comments. |
| Read and search Word | Read body blocks with tables, runs and tracked changes, list the heading outline, search text, and read headers, footers, notes and comments. |
| Compare | Compare saved values or effective formulas of two ranges, or the extracted content of two Word documents. |
| Create and revise | Create workbooks and documents from structured input, then edit a working copy: cells, styles, validations, conditional formats and hyperlinks, appended rows and text replacements in Excel; blocks, table cells, in-place text and template placeholders in Word. Files saved by Excel or Word are supported within documented limits, and same-file revisions keep checkpoints. |
| Calculate and review | With desktop Excel or Word installed, recalculate formulas, restructure sheets, rows and columns, inspect native display values, preview Word pages or Excel ranges, and export to PDF. |
| Preview PDFs | Render selected PDF pages as images using Windows. |

Folira targets saved `.xlsx` and `.docx` files and supports a bounded set of document features. Direct reads, searches, comparisons, formula-free authoring and editing, and PDF previews run without starting Office. The same four read tools (`inspect`, `read`, `search`, `compare`) serve workbooks and Word documents; `summarize` counts, sums and groups a table without reading its rows into the agent's context. With `find_rows` they also read more formats. Whether agents need fewer steps and tokens this way than with a script is [measured](docs/AGENT-EVAL.md) in every build.

| Format | How it is read |
| --- | --- |
| `.xlsx`, `.docx` | Directly; every tool. |
| `.xlsm`, `.docm` | Directly, without Office; macros are never read or run. Read tools and `export_word_markdown` only. |
| `.xls`, `.xlsb`, `.doc` | A Folira-owned Excel or Word converts a private copy to `.xlsx`/`.docx`; the original is never opened by Office. Read tools and `export_word_markdown` only; needs desktop Office. An `.xlsx`/`.docx` package under one of these names is read directly, and HTML (web exports) as below. |
| `.htm`, `.html`, and HTML saved as `.xls`/`.doc` | As a document (headings, paragraphs, lists, tables, embedded images), without Office; its tables also as sheets `table1`, `table2`, ... for `ranges`, `find_rows` and `search`. Nothing is fetched. Read tools and `export_word_markdown` only. |
| `.csv`, `.tsv` | Directly, as one text-only sheet. Read tools only. |

Tools carry MCP annotations that mark read-only and destructive operations, and `serve --toolsets read` (or any subset of `read`, `write`, `native`, `render`, `support`) offers only the tools a client needs. See the [tool reference](docs/TOOLS.md) for supported inputs and limits.

## Get started

1. Download the portable Windows x64 ZIP and its `.sha256` from [GitHub Releases](https://github.com/quenzvezda/folira/releases), or build it from source, then verify and extract it using the [installation guide](docs/INSTALL.md). The ZIP includes the .NET runtime. Each release also has the Windows installer `Folira-Setup-<version>-win-x64.exe`, which installs the same engine with Folira Setup; see its [validation status](docs/INSTALL.md#windows-installer) before using it. Microsoft Office desktop is required for native Office features and for reading `.xls`, `.xlsb` and `.doc`.
2. Run the commands below from the extracted directory. Replace the example path with an existing folder you want the client to access.
3. Apply the launch descriptor in a [compatible MCP client](docs/CLIENT-COMPATIBILITY.md). Try asking: “Open `tracker.xlsx`, find `CASE-001` in the `Key` column on the `Cases` sheet, and show me its status and cell references.”

```powershell
.\folira.exe doctor
.\folira.exe config --root 'D:\Documents\Working'
```

`--root` restricts file access to the selected folder. Without an explicit restriction, Folira uses local access under the Windows account. Folira processes documents locally. Your MCP client may send returned document content to its model provider. [Access and registration](docs/ACCESS.md)

## Development

The repository includes the C# MCP engine in `src/Folira`, its verification tool in `src/Folira.Verification` (not distributed), the optional Windows companion in `src/Folira.Desktop` (Folira Setup: diagnostics and per-client Enable/Disable of the MCP registration), the installer definition in `installer`, and build and verification scripts in `scripts`. The MCP engine runs independently over stdio.

[Build and verification](CONTRIBUTING.md) · [Roadmap](ROADMAP.md)

## License

[Apache License 2.0](LICENSE) · [Third-party notices](THIRD-PARTY-NOTICES.txt)
