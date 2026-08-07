import type { ActionResult, ChartKind, LoanInput } from "../types";

export function isExcelHost(): boolean {
  return (
    typeof Office !== "undefined" &&
    Office.context?.host === Office.HostType.Excel
  );
}

function friendlyError(error: unknown): Error {
  if (error instanceof Error) return error;
  return new Error("Excel could not complete that action. Check the selected cells and try again.");
}

export async function selectionSummary(): Promise<ActionResult> {
  try {
    return await Excel.run(async (context) => {
      const range = context.workbook.getSelectedRange();
      range.load(["address", "rowCount", "columnCount"]);
      await context.sync();
      return {
        title: "Selection connected",
        detail: `${range.address} · ${range.rowCount} rows × ${range.columnCount} columns`,
      };
    });
  } catch (error) {
    throw friendlyError(error);
  }
}

export async function insertFormula(
  name: string,
  makeFormula: (address: string) => string,
  numberFormat = "General",
): Promise<ActionResult> {
  try {
    return await Excel.run(async (context) => {
      const range = context.workbook.getSelectedRange();
      range.load(["address", "rowIndex", "columnIndex", "rowCount"]);
      await context.sync();

      const sheet = range.worksheet;
      const output = sheet.getCell(range.rowIndex + range.rowCount + 1, range.columnIndex);
      const label = output.getOffsetRange(0, 0);
      const value = output.getOffsetRange(0, 1);
      label.values = [[name]];
      value.formulas = [[makeFormula(range.address)]];
      value.numberFormat = [[numberFormat]];
      label.format.font.bold = true;
      label.format.font.color = "#0B5D3B";
      label.format.autofitColumns();
      value.format.autofitColumns();
      value.select();
      await context.sync();

      return {
        title: `${name} inserted`,
        detail: `Formula added beside ${label.address} using ${range.address}.`,
      };
    });
  } catch (error) {
    throw friendlyError(error);
  }
}

export async function writeLoanAnalysis(input: LoanInput): Promise<ActionResult> {
  try {
    return await Excel.run(async (context) => {
      const sheets = context.workbook.worksheets;
      const existing = sheets.getItemOrNullObject("LedgerLens Loan");
      existing.load("isNullObject");
      await context.sync();
      const sheet = existing.isNullObject ? sheets.add("LedgerLens Loan") : existing;
      sheet.getRange("A:Z").clear();

      const data = [
        ["LedgerLens Credit Analysis", "Value"],
        ["Loan principal", input.principal],
        ["Annual interest rate", input.annualRate / 100],
        ["Term (years)", input.years],
        ["Collateral value", input.collateralValue],
        ["Annual income", input.annualIncome],
        ["Annual debt obligations", input.annualDebt],
        ["Monthly payment", ""],
        ["Total interest", ""],
        ["Loan-to-value", ""],
        ["Debt-service coverage", ""],
        ["Risk signal", ""],
      ];
      const block = sheet.getRange("A1:B12");
      block.values = data;
      sheet.getRange("B8").formulas = [["=-PMT(B3/12,B4*12,B2)"]];
      sheet.getRange("B9").formulas = [["=B8*B4*12-B2"]];
      sheet.getRange("B10").formulas = [["=IFERROR(B2/B5,0)"]];
      sheet.getRange("B11").formulas = [["=IFERROR(B6/B7,0)"]];
      sheet.getRange("B12").formulas = [["=IF(OR(B10>0.8,B11<1.25),\"Review\",\"Within policy\")"]];
      sheet.getRange("B2").numberFormat = [["$#,##0.00"]];
      sheet.getRange("B3").numberFormat = [["0.00%"]];
      sheet.getRange("B5:B9").numberFormat = [["$#,##0.00"], ["$#,##0.00"], ["$#,##0.00"], ["$#,##0.00"], ["$#,##0.00"]];
      sheet.getRange("B10").numberFormat = [["0.00%"]];
      sheet.getRange("B11").numberFormat = [["0.00x"]];
      const header = sheet.getRange("A1:B1");
      header.format.fill.color = "#0B5D3B";
      header.format.font.color = "#FFFFFF";
      header.format.font.bold = true;
      block.format.borders.getItem(Excel.BorderIndex.edgeBottom).style = Excel.BorderLineStyle.continuous;
      block.format.autofitColumns();
      sheet.activate();
      await context.sync();
      return {
        title: "Credit analysis created",
        detail: "A formula-driven loan review was written to the LedgerLens Loan sheet.",
      };
    });
  } catch (error) {
    throw friendlyError(error);
  }
}

export async function createSelectionChart(kind: ChartKind): Promise<ActionResult> {
  try {
    return await Excel.run(async (context) => {
      const range = context.workbook.getSelectedRange();
      range.load(["address", "rowCount", "columnCount"]);
      await context.sync();
      if (range.rowCount < 2 || range.columnCount < 2) {
        throw new Error("Select a table with headers and at least two columns before creating a chart.");
      }
      const type =
        kind === "line"
          ? Excel.ChartType.line
          : kind === "pie"
            ? Excel.ChartType.pie
            : Excel.ChartType.columnClustered;
      const chart = range.worksheet.charts.add(type, range, Excel.ChartSeriesBy.auto);
      chart.title.text = `LedgerLens ${kind[0].toUpperCase()}${kind.slice(1)} View`;
      chart.legend.position = Excel.ChartLegendPosition.bottom;
      chart.setPosition(range.getOffsetRange(0, range.columnCount + 1), range.getOffsetRange(15, range.columnCount + 8));
      await context.sync();
      return {
        title: "Chart created",
        detail: `${kind} chart added from ${range.address}.`,
      };
    });
  } catch (error) {
    throw friendlyError(error);
  }
}

export async function cleanSelection(): Promise<ActionResult> {
  try {
    return await Excel.run(async (context) => {
      const range = context.workbook.getSelectedRange();
      range.load(["address", "columnCount"]);
      await context.sync();
      range.removeDuplicates(Array.from({ length: range.columnCount }, (_, index) => index), true);
      range.format.autofitColumns();
      range.format.autofitRows();
      await context.sync();
      return {
        title: "Selection cleaned",
        detail: `Duplicate rows removed and ${range.address} resized for readability.`,
      };
    });
  } catch (error) {
    throw friendlyError(error);
  }
}

export async function flagRiskValues(): Promise<ActionResult> {
  try {
    return await Excel.run(async (context) => {
      const range = context.workbook.getSelectedRange();
      range.load(["address", "values", "rowCount", "columnCount"]);
      await context.sync();
      let flagged = 0;
      for (let row = 0; row < range.rowCount; row += 1) {
        for (let column = 0; column < range.columnCount; column += 1) {
          const value = range.values[row][column];
          if (typeof value === "number" && value < 0) {
            const cell = range.getCell(row, column);
            cell.format.fill.color = "#FEE2E2";
            cell.format.font.color = "#991B1B";
            flagged += 1;
          }
        }
      }
      await context.sync();
      return {
        title: "Risk scan complete",
        detail: `${flagged} negative value${flagged === 1 ? "" : "s"} highlighted in ${range.address}.`,
      };
    });
  } catch (error) {
    throw friendlyError(error);
  }
}

export async function buildExecutiveSummary(): Promise<ActionResult> {
  try {
    return await Excel.run(async (context) => {
      const selection = context.workbook.getSelectedRange();
      selection.load(["address", "values"]);
      await context.sync();
      const values = selection.values.flat().filter((value): value is number => typeof value === "number" && Number.isFinite(value));
      if (values.length === 0) throw new Error("Select a range containing numeric values first.");
      const sheets = context.workbook.worksheets;
      const existing = sheets.getItemOrNullObject("LedgerLens Summary");
      existing.load("isNullObject");
      await context.sync();
      const sheet = existing.isNullObject ? sheets.add("LedgerLens Summary") : existing;
      sheet.getRange("A:Z").clear();
      const total = values.reduce((sum, value) => sum + value, 0);
      const rows = [
        ["LedgerLens Executive Summary", "Result"],
        ["Source selection", selection.address],
        ["Numeric records", values.length],
        ["Total", total],
        ["Average", total / values.length],
        ["Minimum", Math.min(...values)],
        ["Maximum", Math.max(...values)],
        ["Negative values", values.filter((value) => value < 0).length],
        ["Generated", new Date().toLocaleString()],
      ];
      const block = sheet.getRange("A1:B9");
      block.values = rows;
      sheet.getRange("A1:B1").format.fill.color = "#0B5D3B";
      sheet.getRange("A1:B1").format.font.color = "#FFFFFF";
      sheet.getRange("A1:B1").format.font.bold = true;
      sheet.getRange("B4:B7").numberFormat = [["$#,##0.00"], ["$#,##0.00"], ["$#,##0.00"], ["$#,##0.00"]];
      block.format.autofitColumns();
      sheet.activate();
      await context.sync();
      return {
        title: "Executive summary ready",
        detail: `A nine-row management summary was created from ${selection.address}.`,
      };
    });
  } catch (error) {
    throw friendlyError(error);
  }
}
