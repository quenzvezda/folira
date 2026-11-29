# Preview.3 reading ergonomics

Recorded2026-11-29. Unsigned local Windows x64 candidate, .NET10.0.15; M6 remains in progress. This follows the maintainer's preview.2 Code-desktop report. Synthetic fixtures only; no user document contents are included. Previous preview.1/preview.2 ZIPs and checksums remain frozen.

## Contract changes and migration

`read_ranges` and `read_native_range` now default to `format: "compact"`. Request `format: "detailed"` for the full legacy cell records. Compact range items keep selection index and typed cell fields; shared sheet names, locator prefixes, value/cache meanings and reconstruction defaults are in `data.result.metadata`. Non-null formula/shared-formula/raw/date fields remain available; raw values equal to decoded values and common defaults are represented by explicit shared rules. Absent raw values/number formats have explicit markers when a shared default would otherwise be incorrect. Null fields and per-cell repeated semantics/locators are omitted.

Native compact output retains addresses, native values/types/formulas and display fields. `data.native.schema` contains common semantics/OLE color encoding, column widths and row heights. Per-cell unavailable flags override shared dimensions/formats. Hash-only display text remains literal native display evidence; it is not changed into an invented date or classified as a formula error. Native activation, immutable snapshots, ownership proof, idle policy and cleanup are unchanged.

Both tools support optional `skipBlanks` (defaultfalse), which excludes only no-value/no-formula cells. Zero, false, empty text, errors, uncached formulas and shared-formula followers remain. Default coordinate-preserving reads therefore retain the requested shape. The original coordinate/selection limits remain unchanged.

`maxPageBytes` defaults to20000 and accepts1024..220000; the bound counts UTF-8 JSON bytes of the complete items array, including brackets and commas. Envelope, shared metadata and native diagnostic arrays add bytes: this is not a whole-response or model-token guarantee. `pageSize` remains1..200 (direct default100; native default200). A single oversized item returns actionable `item_limit`, without truncation or a nonprogressing empty page. Increase the budget and restart the query if needed.

Continue through `data.result.pagination.next` for direct reads, or `data.native.pagination.next` for native reads. Repeat all options. Signed cursor digests bind effective format, blank policy, selection, pageSize, byte budget and saved source revision; foreign/tampered/changed-query/stale cursors are refused. Native cursor validation occurs under the source lease before Office activation. Native pages re-observe the selected saved snapshot on each call; they are not one atomic live Excel observation across pages. Restart loses server-local cursors.

## Typed calendar-date lookup

`find_rows` adds `keyType: "date"`; the default `stored` mode retains exact ordinal decoded stored/cache matching. Date keys must be real Gregorian `yyyy-MM-dd`. Matching uses the workbook's supported1900/1904 serial interpretation or timezone-free typed ISO dates, and covers the whole calendar day including fractional time. Formula caches can match but are not recalculated or certified fresh.

Numeric General values, date-looking strings, time-only values, durations, unsupported formats and fictional1900-02-29 do not match. Typed ISO cells support `yyyy-MM-dd` or `yyyy-MM-ddTHH:mm:ss` with optional1..7fractional digits. Offset/Z timestamps, missing seconds, whitespace, invalid dates/clocks and unsupported precision are excluded; no timezone or machine-locale conversion is performed. Exact header resolution, duplicate counting, bounded full scans, sessions and SHA256 guards remain.

Example:

```json
{
  "path": "D:\\Documents\\Working\\tracker.xlsx",
  "sheets": ["Data"],
  "keyHeader": "Date",
  "key": "2026-11-26",
  "keyType": "date",
  "columns": ["Status"]
}
```

## Verification and observed output size

The complete default regression passed on `artifacts/publish/m6-preview3-check2/folira.exe`, report `artifacts/check-32f946a29ed84806b7b69cc6c9be6940`. This includes foundation/root/revision/lifecycle checks, existing read/write/render/SDK tests, readiness/hardening, the retained direct benchmark and all three new reading suites. Legacy detail assertions explicitly request detailed mode rather than being removed.

A synthetic192-coordinate range with37populated cells produced full contract text around66.4KB detailed,18.8KB compact and5.4KB compact with blank omission (approximately72%/92% reduction). Counts include the serialized success envelope/metadata, not only the pagination counter. Exact bytes vary with temporary paths and metadata. Eighteen1024-byte item pages recovered all192coordinates exactly once. Rich fixtures verify reconstruction parity for types/raw values/formulas/shared followers/date interpretations, zero/false/empty strings/errors, missing caches, omitted blank ranges and oversized items. Official SDK calls discover the options and observe compact as the omitted default.

Date tests passed in both date systems, under Indonesian culture, with fractional days, typed ISO dates/local timestamps, cached/uncached formulas, serial59/60/61, exclusions, duplicate/header ambiguity and exact stored-mode compatibility. Actual SDK pagination returned the expected rows once; keyType/query changes and stale revisions were refused. Sources remained unchanged.

Native projection tests check full value-type parity, literal hash display, shared dimensions, byte-page coverage, cursor option binding and oversized-item refusal. Synthetic192-cell native full-envelope output was approximately83.8KB detailed,30.4KB compact and7.8KB with blank omission using an explicit220000-byte budget; ordinary default-budget native output is paginated. Live official SDK checks passed on `m6-preview3-check3`: four compact pages reused the same exact owned Excel identity, detailed fallback retained full appearance fields, explicit close exited that owner and source bytes were unchanged. Subsequent unavailable-format/dimension flags have focused synthetic assertions and are included in final regression verification.

An actual Claude Code CLI session also passed five synthetic read-only calls against check3: default compact192cells, opt-in sparse37cells, direct typed-date lookup (rows2/3/6/7/13) and explicit detailed fallback, plus capabilities. All five results arrived as complete inline JSON; no other tools/spill-file parsing were used. Exact full response sizes in that session were18752bytes compact,5371sparse and3372date lookup. A subsequent metadata cleanup removes compact-only rules in detailed mode and explicitly distinguishes default/max byte budgets in capabilities. This is CLI evidence, not a new desktop GUI certification.

## Distribution and remaining scope

Packaging now requires a clean committed source tree by default. Development builds still report `.dirty` honestly; experimental local packages require explicit `-AllowDirty`. The normal preview.3 ZIP is built after committing reviewed changes, with the version/commit, bundled runtime, source inventory, SHA256 file manifest, dependency/licenses and adjacent ZIP checksum. Post-build verification receipts remain in ignored artifacts rather than modifying already hashed documentation.

The Office-free host requirement remains WAIVED, not passed. Preview.2's Code-desktop read/render report is operator-reported evidence and does not certify preview.3 desktop writes, cancellation/adverse lifecycle, other desktop surfaces, Gemini/Antigravity, real hostile-modal/activation/crash behavior or privileged symlink fixtures. Content crop, unrestricted Office transformations and multi-hour memory guarantees are outside this change.

Final precommit regression passed against `artifacts/publish/m6-preview3-precommit/folira.exe`, report `artifacts/check-6ecd573b0a6348678784af77736c285f`. This includes the final unavailable-format/dimension assertions and detailed-metadata cleanup. Formatting and whitespace checks passed. Dirty-source packaging refusal was checked before commit and created no build output; ordinary packaging proceeds only from the committed clean state. Final ZIP extraction/hash/startup and focused packaged-tool checks are recorded separately in ignored local verification receipts.
