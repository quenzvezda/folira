# Contributing

Use Windows x64 with the .NET SDK pinned in global.json (10.0.402). Microsoft Office desktop is optional for direct tests and required for native tests. Office is not bundled. No Python, Node.js or Git is required by packaged users; Git and PowerShell7 are build tooling.

```powershell
dotnet restore src/Folira/Folira.csproj -r win-x64 --locked-mode
dotnet build src/Folira/Folira.csproj -c Release --no-restore
dotnet format src/Folira/Folira.csproj --no-restore --verify-no-changes
./scripts/build.ps1 -Output artifacts/publish/review-candidate
./scripts/verify.ps1 -Binary artifacts/publish/review-candidate/folira.exe
artifacts/publish/review-candidate/folira.exe readiness-test artifacts/readiness-review --office
artifacts/publish/review-candidate/folira.exe hardening-test artifacts/hardening-review --office --load
./scripts/package.ps1 -Output artifacts/publish/release-candidate
./scripts/verify-package.ps1 -Zip artifacts/folira-0.1.0-preview.6-win-x64.zip -Destination artifacts/extracted-review
git diff --check
```

Choose fresh output/test/extraction directories. Build outputs must be absent. Packaging refuses an existing ZIP/checksum unless explicitly passed `-Force`; it never deletes existing build directories. The runtime/apphost pack is pinned separately to .NET10.0.15 without modifying the installed SDK. Windows SDK WinRT redistribution remains on its independently resolved version. Restore uses the committed dependency lock file. Only synthetic fixtures may be submitted publicly.

`verify.ps1` exercises foundation policy, selected reading, controlled native fault/lifecycle simulations, creation/edit/checkpoint and PDF rendering/cache contracts, local issue reporting, SDK protocol checks, the M6 two-instance integration harness, and the direct baseline benchmark (since the M0 `read_document` prototype was removed, it times the supported `read_ranges` reader in process, which also hashes the source, so its timings are not directly comparable with M0 results). `-Office` also activates isolated disposable Office sessions. `readiness-test` adds two independent SDK stdio instances, full workflows, bounded load and measured memory batches; its `--office` mode waits for actual default idle cleanup. An SDK test is not named product-client compatibility. Record failed or pending Office activation, modal, and clean-host scenarios in the validation summary. Verification commands set `FOLIRA_REPORTS=off` for themselves and the servers they start, so test failures never reach the real `%LOCALAPPDATA%\Folira\reports`; `reports-test` uses its own fresh directories.

`hardening-test <fresh-directory>` adds compound-container refusals across direct/native/write/render/export routes and separate sheet/Word editing-protection regressions. `--office` deliberately activates owned Excel/Word to save real open-password fixtures; their encrypted results are never opened in Office. `--load` adds twelve paced batches totaling 300 direct reads and 300 PDF renders (plus 300 native reads with `--office`), three workbook sources against the two-source cache, process counters and settled default idle cleanup. It takes several minutes and is opt-in; `verify.ps1` runs the refusal/protection coverage without this longer load. Failed checks return nonzero and retain their evidence. CFB magic identifies an unsupported container, not proof that every compound file is encrypted.

Preserve revision checks, root/reparse/ancestor read guards, nonoverwrite publication, retained failure checkpoints, immutable native snapshots, true encoded image bounds, quarantine, and exact PID/start/executable/process-handle ownership. Do not attach to user Office sessions or terminate Office by executable name. Never weaken a content refusal merely to make a fixture pass. Every MCP tool declares a title and read-only, destructive, idempotent and open-world annotations, and keeps its description short: `selftest` fails above 360 characters per description or 12,000 in total. Put numeric limits and edge-case rules in docs/TOOLS.md and `capabilities` instead.

The local build produces a version, commit plus dirty marker, hashes of source files, resolved dependency/license inventory, file checksums and an unsigned build manifest. This records local provenance, not a signed CI attestation or bit-identical ZIP reproducibility. Review source changes and licensing before any publication. Contributions are under Apache-2.0; preserve third-party terms.

Distribution packaging requires a clean committed tree by default. `scripts/build.ps1` still permits dirty development builds and labels them accurately; `scripts/package.ps1 -AllowDirty` is an explicit exception for experimental local packages. The default verification script includes compact reading, date lookup, and native output checks.

For an optional clean-host check, verify the ZIP on a fresh Windows x64 environment. Record whether Office and a separate .NET runtime are installed, then run `doctor`, `selftest`, and `readiness-test` with fresh report directories. The readiness harness disables Office by default, so record the host inventory separately when verifying actual absence.

Continuous integration (`.github/workflows/ci.yml`) runs on `windows-latest` for pushes and pull requests. It installs the SDK from global.json, restores in locked mode for `win-x64`, builds Release, checks `dotnet format`, refuses a dirty tree, publishes with `scripts/build.ps1 -Output artifacts/publish/ci` and runs `scripts/verify.ps1` in its default direct-only mode. Failed runs upload `artifacts/check-*` as evidence. The job points `TEMP`/`TMP` at the runner temp directory so internal caches do not depend on the user profile layout. CI does not run `-Office`/`--office`, `hardening-test --load`, packaging or clean-host checks. It records no Office inventory for the hosted image, so a CI pass is not evidence of behavior without Office, of Office activation or of product-client compatibility. CI builds are unsigned and carry the same local-provenance manifest, not a signed attestation.

Summarize release validation in [validation status](docs/VALIDATION.md) and product-client results in [client compatibility](docs/CLIENT-COMPATIBILITY.md). Include the tested versions, scenario, result, and limits. Keep raw run logs and local paths in ignored `artifacts/`.
