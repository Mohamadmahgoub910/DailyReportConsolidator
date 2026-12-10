# DailyReportConsolidator

A UiPath automation that consolidates multiple daily team reports into one dataset and produces a per-agent performance summary.

## What it does

1. Loops through every sheet in the workbook (each sheet is one day).
2. Reads all data rows from each sheet and merges them into a single `DataTable` with a normalised schema.
3. Writes the merged data to a `Consolidated` sheet.
4. Groups by agent and calculates, per agent: total tickets handled, total tickets resolved, and the resolution rate (resolved / handled, two decimals).
5. Writes the result to a `Summary` sheet, sorted by total handled, highest first.
6. Logs the number of sheets processed, rows consolidated and the top agent.

The schema is normalised explicitly (`DateTime`, `String`, `Int32`, `Double`) before merging, so sheets with mixed cell types do not break the run.

## Input

Excel workbook with one sheet per day (`Day1`, `Day2`, `Day3`, ...), each with:

| Date | Agent | TicketsHandled | TicketsResolved | AvgResponseMinutes |
|---|---|---|---|---|

## Output

`Consolidated` - every row from every day, in one place.

`Summary` - one row per agent:

| Agent | TotalHandled | TotalResolved | ResolutionRate |
|---|---|---|---|

Sample run: 3 sheets, 12 rows consolidated, top agent 87 tickets handled.

## How to run

1. Open the project in UiPath Studio.
2. Set the workbook path (input argument).
3. Run `Main.xaml`.

## Built with

- UiPath Studio, Windows / VB.NET
- `UiPath.Excel.Activities` (Excel Process Scope, Use Excel File, Read Data Rows, Merge Data Table)
- `Invoke Code` for the schema normalisation and merge
