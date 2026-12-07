# Performance verification v2.5.1

The Config, wafer, List, Map and audit-sheet structure is unchanged. Parser checks and failure handling remain in place.

## Changes

- Build contiguous horizontal chip spans once per LOT and reuse them across Map outputs.
- Apply borders in batches of at most 64 spans instead of three border-property writes per chip. Existing blank chip outlines and holes are preserved.
- Skip a field regex when its literal field name is absent. Use the same regex and validation when the name occurs. Skip section-header regex work on lines without TNO.
- Retain disk-backed RecordStore and bounded data arrays. No full ASC load or unbounded output array is introduced.

## Measurement

Local 64-bit desktop Excel, synthetic DEMO.P ASC only. Six files, three wafers, two WT, six TNO, 30 × 20 coordinates, 21,600 measurements. CURRENT, FCNTD and VMIN are included. File parsing, List, Map, audit output and saving are included; opening the finished report is disabled in both versions. Instrumentation is inserted in memory and is never saved in the downloadable tool.

| Stage | v2.5.0 mean (s) | v2.5.1 mean (s) | Reduction |
|---|---:|---:|---:|
| Total | 20.123 | 12.755 | 36.6% |
| Map output | 6.949 | 1.283 | 81.5% |
| List output | 1.547 | 1.627 | No demonstrated improvement |

Two sequential runs per version, same source paths and workbook configuration. Timing includes Excel and disk variability; this is a local benchmark, not a guarantee for equipment data. See [baseline](Performance-baseline.txt) and [optimized](Performance-optimized.txt).

## Output equivalence

[Comparison result](Performance-equivalence.txt): 24 sheets, 336,874 serialized cells. Compare values, resolved style definitions, border colors and edges, number formats, fills, fonts, alignment, comments, names, row/column settings, merges, filters, views and conditional rules. Ignore only Excel-generated filter revision GUIDs. Compare saved OOXML directly so styled empty rows are not expanded into a huge memory grid. Numeric comparison tolerance is 1e-14 relative with no absolute tolerance.

Native Excel regression checks cover exact TNO and chunk boundaries, missing measurements, duplicate/subLOT handling, error recovery, List-to-wafer reconciliation, eight colors and special values, bounded transfer arrays and temporary-store cleanup. A separate 260-span fragmented map verifies border batch boundaries and preserves ungridded interior holes.

## Reproduce

Run from the repository directory using desktop Excel with VBA project access configured for the existing builder workflow:

```powershell
./check_performance.ps1 -Workbook '<path-to-v2.5.0.xlsm>' -Label baseline
./check_performance.ps1 -Workbook '<path-to-v2.5.1.xlsm>' -Label optimized
python compare_performance.py
```

The comparison script uses only the Python standard library and reads XLSX files without rewriting them. Generated ASC inputs and reports are isolated in the ignored performance-work directory. Previous version downloads remain on GitHub Releases.

For the exact v2.5.1 equivalence benchmark, use its release workbook. Subsequent releases intentionally change Map display styles and should not be expected to match the v2.5.0 style snapshot.
