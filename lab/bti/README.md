# BTI conversion

This folder contains the BTI inputs, generated workbook, audit report, reviewed mapping and BTI-specific inspection/mapping scripts. Shared utilities live two directories up at the project root.

The completed export contains 137 countries across the 2024 and 2026 releases: 274 rows and 22 aggregate scores. All 75 framework components were retained. There were no new components; the `BTI` umbrella row is red because it has no source column. Six indicator names were updated using published question identifiers and the base hierarchy; Governance Performance also had excess whitespace removed.

All 6,028 exported scores were checked. All 3,014 overlapping 2024 scores matched the base. Gambia and Türkiye use the base lookup's GMB and TUR codes; Kosovo retains XXK. Other sheets, including metadata and hidden `data scaled`, remain from the base.

From the project root:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\lab\bti\make-bti-mapping.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File .\export-indicator.ps1 -Mapping .\lab\bti\bti-mapping.json
```

The exporter refuses to overwrite the existing result. Specify another output filename inside this folder when intentionally retaining multiple runs.

`test-export.ps1` uses the BTI base for synthetic tests of wide, long and normalized layouts, additions/removals, missing values, duplicate rejection and reuse of a previous export. Run it from the root with:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\lab\bti\test-export.ps1
```

Test fixtures and prior test runs are retained under `tests`. Their old reports may contain historical absolute paths from before the project reorganization; rerunning the test script creates fixtures using the current paths. Do not use these synthetic workbooks as conversion inputs.
