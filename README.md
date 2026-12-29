# Data Studio — Adaptive Excel VBA Analytics

A reusable, bilingual Excel VBA workspace for exploring structured tables, designed by Allen Su as a portfolio project. It evolved from a coursework retail analytics tool into a schema-driven analysis interface that does not require the original retail template.

![Data Studio demonstration](Preview.png)

## Demo

[Watch the English walkthrough (1080p, 1:23)](Data%20Studio%20V6%20-%20Tutorial.mp4) · [English captions](Data%20Studio%20V6%20-%20English.vtt)

The demo uses synthetic retail transactions and student scores to show how the same workbook adapts to different datasets.

## Get started

1. Download [Data Studio V6.xlsm](Data%20Studio%20V6.xlsm) using GitHub's Download raw file option.
2. Open it in desktop Microsoft Excel. The workbook includes VBA; enable macros for this file if you trust its source. Do not change global macro security settings.
3. Open Data Studio from the Start sheet if it does not launch automatically.
4. Select **Add file**, choose a structured Excel/CSV table, review detected field types and click **Start analysis**.
5. Use filters, the date picker, the measure/group selectors, or click chart bars to inspect matching rows. Export reports or filtered detail when needed.

Try the included synthetic [retail CSV](Retail_Demo.csv) or [school grades workbook](School_Demo.xlsx). The downloadable tool starts empty; no real customer or transaction records are included.

## Features

- Schema-aware field detection, editable header/field review, and data-quality indicators
- Adaptive summary statistics, date trends, numeric distributions and categorical rankings
- Combined category, numeric, identifier and calendar date filters; drill-through to underlying rows
- Multi-dataset import and switching; original source files remain unchanged
- Report and detail exports; English and Traditional Chinese interface

## Validation and scope

Tested in native Excel on macOS with 20 synthetic table structures and 92 passing regression assertions. See [testing notes](TESTING.md). Desktop Excel with VBA is required; Excel for the web cannot execute VBA. Windows Excel compatibility has not been independently verified. Designed for structured tables up to 50,000 rows and 128 columns, with up to 30 imported datasets; manual field review may be necessary. Complex joins and cross-tab reshaping are out of scope.

## Source

[DataStudioV6.bas](DataStudioV6.bas) contains the main VBA module for inspection. The macro-enabled workbook is the runnable distribution.

---

Allen Su · Business Decision Analytics · Portfolio project
