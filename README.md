# Folira

Folira is a local Model Context Protocol (MCP) server for Excel and Word files on Windows. Connect it to a compatible MCP client to find spreadsheet rows, compare document content, edit a working copy, and inspect the result.

**Release status** · `0.1.0-preview.6` is an unsigned Windows x64 preview that can be built from source. The portable ZIP is the current evaluation package. The desktop companion and Windows installer are in development and await lifecycle validation. [Validation and release status](docs/VALIDATION.md)

## What you can do

| Workflow | Capabilities |
| --- | --- |
| Inspect and compare | Read selected Excel ranges, look up rows by key or date, and compare saved values, formulas, or Word content. |
| Create and revise | Create supported workbooks and documents, edit a working copy, and retain checkpoints for revision. |
| Calculate and review | With desktop Excel or Word installed, recalculate Excel formulas, inspect native display values, preview Word pages or bounded Excel print areas, and export to PDF. |
| Preview PDFs | Render selected PDF pages as images using Windows. |

Folira targets saved `.xlsx` and `.docx` files and supports a bounded set of document features. Direct reads, supported formula-free authoring, and PDF previews run without starting Office. See the [tool reference](docs/TOOLS.md) for supported inputs and limits.

## Get started

1. Build and extract the portable Windows x64 ZIP using the [installation guide](docs/INSTALL.md). The ZIP includes the .NET runtime. Microsoft Office desktop is required for native Office features.
2. Run the commands below from the extracted directory. Replace the example path with an existing folder you want the client to access.
3. Apply the launch descriptor in a [compatible MCP client](docs/CLIENT-COMPATIBILITY.md). Try asking: “Open `tracker.xlsx`, find `CASE-001` in the `Key` column on the `Cases` sheet, and show me its status and cell references.”

```powershell
.\folira.exe doctor
.\folira.exe config --root 'D:\Documents\Working'
```

`--root` restricts file access to the selected folder. Without an explicit restriction, Folira uses local access under the Windows account. Folira processes documents locally. Your MCP client may send returned document content to its model provider. [Access and registration](docs/ACCESS.md)

## Development

The repository includes the C# MCP engine in `src/Folira`, its verification tool in `src/Folira.Verification` (not distributed), the optional Windows companion in `src/Folira.Desktop`, the installer definition in `installer`, and build and verification scripts in `scripts`. The MCP engine runs independently over stdio.

[Build and verification](CONTRIBUTING.md) · [Roadmap](ROADMAP.md)

## License

[Apache License 2.0](LICENSE) · [Third-party notices](THIRD-PARTY-NOTICES.txt)
