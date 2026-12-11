# ��������

## v2.8.12

Save staged reports under a unique workbook name to avoid Excel error 1004 on line 13940 when a same-named workbook is already open. Apply the final versioned filename after closing the staged workbook, and skip final names already in use in the Excel instance.

## v2.8.11

Append a per-report, per-day version suffix to output folders and XLSX filenames. Start at v001 and increment above the latest existing report for the same basename. Publish only after saving, and retry a version collision without overwriting the existing report.

## v2.8.10

Accept ASC CURRENT in A, mA, and uA. Convert A to the configured mA or uA output. Accept ASC VMIN in V, mV, and uV and normalize to V. Preserve unavailable values, over-range CURRENT and VMIN sentinels.

Replace Back to Index and Go to List drawing and form controls with worksheet-cell hyperlinks. Reuse the navigation column on repeated Sort Maps. Resolve Go to List by LOT, TNO, WT and measurement type. Repackage the VBA workbook and update the multi-LOT example.

Verified the conversion rules, embedded VBA source and workbook-local locations in the example. Native Excel macro execution and mouse clicks are pending.

## v2.8.9

Replace macro-dependent Go to List / Back to Index controls with internal workbook shape hyperlinks and empty OnAction callbacks. Resolve matching LOT/TNO/WT/type List targets from Import Index; Index links always remain in the originating report. Navigation works with the VBA tool closed and cannot launch a Config workbook.

Sort Maps repairs legacy navigation controls and saves the new links without reimporting data. Verify fresh/migrated reports after saving/reopening with the tool unloaded, correct LOT/WT targets and unchanged workbook counts. Analysis buttons retain their existing VBA dependencies.

## v2.8.8

Use short worksheet-range references for every Box Plot series instead of embedded point arrays. Maintain two reusable VeryHidden snapshot sheets per chart, retaining stable worksheet identities across refresh rather than deleting sources referenced by Excel caches. Deselect chart objects before replacement; block refresh re-entry and restore event/status settings on completion or error. List edits remain independent until explicit refresh.

Validate native 64-bit Excel table editing, chart title/axis/size changes, 11,101 samples with 2,000 displayed numeric outliers, save/reopen, snapshot reuse and empty refresh. Preserve separate over-range Fail markers and exact statistics. Original interactive crash was not reproduced; this is targeted stability hardening, not a confirmed diagnosis of the user's crash.

## v2.8.7

Reproduce v2.8.6 writeWaferHeaders line 9880 with a legacy 256-column worksheet. Ensure every LOT report has modern XLSX capacity before writing, converting and reopening legacy workbooks when necessary. Remove capacity-conversion scratch files before publishing the single final report. Split genuine row/column-limit errors and report required/available dimensions, WT, series count and workbook format; use distinct local header variable names.

Verify the old failure, 455-column header recovery, three LOTs sharing wafer numbers with WT1-WT3, independent values and one-file publication. Limit wide tests to header writes. Actual device ASC was not supplied, so the user's precise cause remains unconfirmed; new diagnostics identify genuine over-limit cases.

## v2.8.6

Recognize CURRENT star placeholders as over-range failures, retain an explicit nonnumeric audit marker, display a dash and render Maps red with white text, including after recoloring. Keep unrelated unavailable symbols unchanged.

Include over-range failures in total sample N and total outliers while auditing numeric N, over-range Fail N and finite outliers separately. Preserve existing numeric outlier circles; show over-range failures as separate red triangles with per-wafer count labels at an illustrative chart-top position. Compute numeric quartiles/medians only from measured values, never fabricated currents. Retain all-fail wafers with blank numeric statistics. Focused native Excel checks verify rendering, mixed/all-fail counts, exact numeric median and distinct marker series.

## v2.8.5

Order Map Y coordinates ascending from top to bottom. Align bounded row-band writes, chip values and dashed shape-border spans with the same ascending transform, including negative Y values. Preserve X order and source/List values. Focused native Excel checks cover ascending labels, numeric alignment and CAT-only blank borders.

## v2.8.4

Fix every Box Plot Y-axis minimum at zero, including log display; retain negative raw values/statistics outside the visible range. Position charts beyond frozen coordinate columns plus 12 pt spacing. Add Go to List buttons on Maps, resolving the same LOT/TNO/WT/type block through Import Index. Verify only navigation, zero axis bounds and chart offset.

## v2.8.3

Display FCNTD/FBC Map values with integer format 0, including after Apply Colors. Preserve integer List values and existing Current/VMIN display behavior. Verify only the affected integer display and recoloring paths in native Excel.

## v2.8.2

Generate Box Plots only when the user selects a List and clicks Generate / Refresh Box Plots. Keep imports chart-free, update Index plot links on demand, remove the X-axis title, and pin Y-axis crossing and tick labels to the left boundary. Use only item name as chart title, falling back to TNO when blank. Preserve raw medians, units, auto log display and hidden audit statistics.

Normalize ASC FCNTD measurements to FBC output names, auto-fit all Index data columns after links are written, and add Back to Index controls on visible output sheets. Run one focused native Excel check for these changes; retain prior-version tests as historical evidence.

## v2.8.1

Compact wafer sheets to two heading rows. Merge A1:C1 into LOT6#Wafer_WT (all imported WTs when applicable); remove the separate WT and current-unit rows. Keep TNO numbers in filter row 2 and place WT/type/current unit/item description in their comments. Start data at row 3, widen X/Y to 8 and CAT to 9, increase filter row height to 24, and freeze the first two rows plus coordinate/CAT columns. Preserve Map/List statistics, exact values and header-write recovery.

## v2.8.0

Add an output Index with ordered TNO/List/Map/Plot links while preserving the tool Config. Validate two LOTs sharing wafer numbers with three numeric STEP-ranked WTs and sublot merging. Harden the v2.6.2 WT-header write site with unmerge, bounded arrays, adaptive 1004 retries and source/range diagnostics; baseline simulations did not reproduce the original device error. Verify injected failures publish no partial report.

Move Box Plots from Maps to automatic List output, aggregate continuation pages, and refresh from current List data with stale-chart/link cleanup. Add raw median labels, wafer separators and Current(unit), Fail Bit Count(ea), Vmin(V) axes. Automatically select positive log10 or signed log10 at a 100-fold nonzero magnitude range, retaining raw statistics and original-unit labels. Handle blank wafer-order settings and FALSE status resets. Verify native Office 16.0 64-bit output, saving/reopening and fault recovery; standalone Excel 2016/32-bit remains untested.

## v2.7.0

Bold all Map text and buttons; set the first title row to 20 pt with a complete medium solid frame. Add a per-Map Box Plot button implemented with standard XY chart series for Excel 2016 compatibility. Compute inclusive quartiles, median, Tukey 1.5-IQR whiskers and outliers from current numeric Map values, preserving zero/negative values and excluding unavailable values. Dynamically size axes/groups, replace existing plots, persist auditable hidden statistics, and preserve saved XLSX charts. Bound outlier drawing to 2,000 evenly sampled points per wafer while retaining exact full-data statistics and visible sampling disclosure. Verify known statistics, all 25 wafers, 13,000 values, refresh, saving/reopening and empty/single-value cases on local Office 16.0 64-bit Excel; a native Excel 2016/32-bit installation remains untested.

## v2.6.2

Add a complete medium solid dark-gray outer frame to each populated wafer Map, enclosing wafer title, axes and chip matrix, including blank corners. Preserve internal dashed chip grids, holes, packed layout, formula-linked ranges and adaptive number display. Verify all four frame edges and fragmented interior outlines in native Excel.

## v2.6.1

Put ROUND formulas in Color Range cells and directly link each From to the preceding To. Editing To=5 immediately updates the next From to 5 and cascades later defaults. Recalculate and validate before Apply Colors; new linked ranges use half-open boundaries with the final upper limit included, including FCNTD. Preserve legacy inclusive-count reports. Map numbers display no decimals at >=100, one at >=1 and <100, and meaningful fractional digits below 1, with zero/tiny-value handling. Retain raw values, color comparisons, layout and ShrinkToFit recovery. Verify live edits, saved/reopened formulas, shared boundaries and threshold displays in native 64-bit Excel.

## v2.6.0

Transpose each TNO List into X/Y rows and measured-wafer columns, with separate WT/type blocks in the same sheet and bounded continuation pages. Order tabs as wafer, Map, List, then logs. Merge wafer LOT/title at A1:C1 and WT summary at A2:C2, and enable row-four filters. Save Maps at 100% zoom. Round automatic continuous color ranges to two-decimal endpoints while covering all raw values. Keep progress monotonic and recover both Boolean False and literal FALSE status resets. Verify aligned values, missing records, page boundaries, headers, tab order and progress recovery in native 64-bit Excel; retain optional display-formatting failure handling.

## v2.5.4

Handle ShrinkToFit as optional display formatting throughout report generation and recoloring. Avoid setting it across mixed merged cells. If Excel raises 1004, retain the existing font and continue valid output; data and save errors still propagate. Verify injected 1004 at every shrink attempt, protected/mixed-merge cases, complete audit output and unchanged Map behavior on local 64-bit Excel. Native 32-bit validation remains pending.

## v2.5.3

Standardize Map title rows at 30 pt, axis rows at 15 pt, axis columns at requested width 2.75 and chip columns at 3.63 (native Excel pixel rounding applies). Use title/axis/chip fonts 26/11/10. Draw dashed chip grids and solid title, axis and legend grids, retaining solid shared axis boundaries and empty wafer shape outlines. Preserve 70% zoom, two-decimal display and packed wafer layout.

## v2.5.2

Limit Map and legend display to two decimal places for CURRENT/VMIN and integer FCNTD. Preserve stored precision and color comparisons. Save every Map at 70% zoom with the existing frozen title. Keep wafer, List and Records formatting unchanged.

## v2.5.1

Keep the current workbook layout and output behavior. Cache contiguous wafer-shape spans per LOT and batch map border formatting. Avoid regex work for absent field names. Synthetic 21,600-record benchmark averages improve from 20.123 s to 12.755 s (36.6% less elapsed time). Verify all 24 saved sheets and 336,874 serialized cells against v2.5.0, including values, styling, named ranges and conditional formatting. Add fragmented border-batch regression coverage.

## v2.5.0

Add automatic per-TNO List sheets combining measured wafers #01 through #25. Show wafer, X/Y, CAT and side-by-side WT measurements, preserve missing values and sentinels, and provide filters and frozen identifiers. Use bounded reads, disk-backed records and continuation pages. Verify every synthetic List value against the source wafer sheets.

## v2.4.0

Apply the requested peach wafer titles, gray axes and eight RGB bands with white text in the lowest band. Keep decimal formatting consistent per map and legend, preserve tiny values with scientific notation and enable text shrink-to-fit. Format merged range cells individually to preserve editable bounds. Retain legacy seven-band support.

## v2.3.0

Add seven editable per-map color bands with data-derived defaults and an Apply Colors button. Validate bounds before changing applied snapshots, retain special VMIN fills, report unmatched values, and reconnect callbacks when sorting maps.

## v2.2.1

Compact X, Y and CAT columns on wafer detail tabs to width 6.

## v2.2.0

Keep blank-cell outlines at known chip coordinates, including CATLST-only locations. Remove empty Map rows 2-3, compact coordinate headers and value columns, and fit the saved view to the report window.

## v2.1.0

Spool parsed records and audit rows to temporary Unicode disk stores. Bound wafer and map transfer arrays, stream ASC input with TextStream, release temporary stores on completion and failure, and reuse the single-LOT workbook instead of copying it. Include measured memory and integrity checks.

## v2.0.4

Paginate Records across worksheet row limits with repeated headings. Enumerate records sequentially and write in bounded batches. Identify current table before range checks and link oversized raw text to its Records sheet and row.

## v2.0.3

Write Records in batches of 2,000 rows, preserve oversized raw text in indexed continuation rows, replace full raw-column AutoFit with bounded widths, and capture writeRows error context. Verified 77,494 by 10 Records cells and lossless reconstruction of a 70,000-character raw payload.

## v2.0.2

Preserve native error codes, number VBA source statements for Erl, and log procedure, processing stage and ASC source context in Error Log and a temp text log.

## v2.0.1

Group sublots by six-character LOT prefix. Rank WT by distinct numeric STEP across sublot files for each wafer. Keep original full LOT IDs in source metadata.

## v2.0.0

One combined workbook per import, including multiple LOTs with distinct sheet prefixes. Wafer priority defaults to blank. Maps compact measured wafers in manual priority order followed by ascending wafer number. Missing wafer positions are skipped.

## v1.9.2

Extend unavailable symbol handling to FCNTD and VMIN with dash output.

## v1.9.1

Render unavailable CURRENT symbol values as dashes and continue importing valid records.

## v1.9.0

Custom wafer position order in Config D5:D29 for the five-by-five map. Unmeasured wafer positions remain blank.

## v1.8.2

Use only the first six LOT ID characters in output filenames. Add a trailing suffix for same-prefix filename collisions.

## v1.8.1

Freeze wafer headers and coordinate/category columns, map titles and log headings for scrolling.

## v1.8.0

Open all completed LOT reports and name them with full lot ID, WT range, measured wafer count, TNOdata and current date.

## v1.7.0

Status bar progress and elapsed time, explicit completion runtime, and log-related tabs grouped last.

## v1.6.1

Sort Maps button orders open report maps by numeric TNO and WT. New reports use ascending map order. Config title rows span all four columns.

## v1.6.0

Compact observed-wafer maps with no spacer cells and configurable Data, All or None borders per TNO.

## v1.5.0

Compact wafer headers, CAT columns starting in C, six-character map titles, explicit chip borders, and VMIN status labels.

## v1.4.1

Normalize VMIN millivolt inputs to numeric volts, including attached MV suffixes.

## v1.4.0

Config now contains TNO, Unit and Item name. The importer detects types from ASC labels. Item name is 120 characters wide and the import button sits above the table.

## v1.3.0

Select by exact TNO and read CURRENT, FCNTD and VMIN from raw labels. Item descriptions are optional display text. Each observed measurement has its own column and map.

## v1.2.1

Allow blank item names, merge compatible repeated TNO definitions, and identify conflicting rows explicitly.

## v1.2.0

DC-only unit conversion, direct scalar results for all other types, per-WT CATLST decoding, and numeric TNO headers with item-name notes. Removed row 2 scale controls.

## v1.1.1

Missing TNO measurements generate per-file warnings. Reports include only observed WT/TNO combinations and preserve metadata for unmatched lots.

## v1.1.0

Only measured wafers receive worksheets. Import Info groups source files by wafer and WT with a lot summary, filters and centered headers. Report and Config cells use centered alignment.

## v1.0.1

ASC import now uses one multi-select dialog. Reports are saved beside the first selected ASC. Config instructions and the import button use English. The workbook and generated reports use Calibri 11 for body text.

## v1.0.0

�����W�ߵo��C���� Config �|��]�w�B�h LOT ���ɡB�C�� wafer �̦h�T�� WT�BFCNTD��CURRENT��Vmin �פJ�B25 �� wafer �a�Ϥγv���ⶥ�C����]�t�w���O VBA �� Excel�B�ܽd�����P����M��C

����o��ϥηs�������һP�t�����������ɦW�CREADME ���U���ϫ��V�������������A���v�����O�d�b [Releases](https://github.com/LienHC/sram-wafer-measurement/releases)�C



