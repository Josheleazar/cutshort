/* global Excel, console */

// ─── Reusable helpers ───────────────────────────────────────────

function getActiveSheet(context: Excel.RequestContext): Excel.Worksheet {
  return context.workbook.worksheets.getActiveWorksheet();
}

function getSelectedRange(context: Excel.RequestContext): Excel.Range {
  return context.workbook.getSelectedRange();
}

// ─── View ───────────────────────────────────────────────────────

/**
 * Zoom In — increase worksheet zoom level.
 *
 * ⚠️ NOTE: The Excel JavaScript API currently does NOT expose a
 * public API for programmatic zoom control. If/when Microsoft adds
 * `sheet.pageLayout.zoom` or similar, update this implementation.
 * For now, this is a no-op with a console warning.
 */
export async function zoomIn(event: Office.AddinCommands.Event): Promise<void> {
  try {
    console.warn(
      "zoomIn: Programmatic zoom is not supported by the current Excel JavaScript API. " +
        "Use Ctrl+Mouse Wheel or the Excel zoom slider instead."
    );
  } finally {
    event.completed();
  }
}

/**
 * Zoom Out — decrease worksheet zoom level.
 *
 * ⚠️ Same limitation as zoomIn — no public API available.
 */
export async function zoomOut(event: Office.AddinCommands.Event): Promise<void> {
  try {
    console.warn(
      "zoomOut: Programmatic zoom is not supported by the current Excel JavaScript API. " +
        "Use Ctrl+Mouse Wheel or the Excel zoom slider instead."
    );
  } finally {
    event.completed();
  }
}

/**
 * Toggle Gridlines — show or hide worksheet gridlines.
 */
export async function toggleGridlines(event: Office.AddinCommands.Event): Promise<void> {
  try {
    await Excel.run(async (context) => {
      const sheet = getActiveSheet(context);
      sheet.load("showGridlines");
      await context.sync();
      sheet.showGridlines = !sheet.showGridlines;
      await context.sync();
    });
  } catch (error) {
    console.error("toggleGridlines error:", error);
  } finally {
    event.completed();
  }
}

/**
 * Hide Page Breaks — removes all manual page breaks from the active worksheet.
 * Iterates through horizontal and vertical page break collections and deletes each.
 */
export async function hidePageBreaks(event: Office.AddinCommands.Event): Promise<void> {
  try {
    await Excel.run(async (context) => {
      const sheet = getActiveSheet(context);

      // Load page break collections
      const hBreaks = sheet.horizontalPageBreaks;
      const vBreaks = sheet.verticalPageBreaks;
      hBreaks.load("items");
      vBreaks.load("items");
      await context.sync();

      // Delete each horizontal page break
      for (const hb of hBreaks.items) {
        hb.delete();
      }

      // Delete each vertical page break
      for (const vb of vBreaks.items) {
        vb.delete();
      }

      await context.sync();
    });
  } catch (error) {
    console.error("hidePageBreaks error:", error);
  } finally {
    event.completed();
  }
}

// ─── Alignment ──────────────────────────────────────────────────

/**
 * Center Cycle — cycles through center alignment options.
 * Order: General/other → Center → CenterAcrossSelection → General
 */
export async function centerCycle(event: Office.AddinCommands.Event): Promise<void> {
  try {
    await Excel.run(async (context) => {
      const range = getSelectedRange(context);
      range.format.load("horizontalAlignment");
      await context.sync();

      const current = range.format.horizontalAlignment;
      let next: Excel.HorizontalAlignment;

      if (current === Excel.HorizontalAlignment.center) {
        next = Excel.HorizontalAlignment.centerAcrossSelection;
      } else if (current === Excel.HorizontalAlignment.centerAcrossSelection) {
        next = Excel.HorizontalAlignment.general;
      } else {
        next = Excel.HorizontalAlignment.center;
      }

      range.format.horizontalAlignment = next;
      await context.sync();
    });
  } catch (error) {
    console.error("centerCycle error:", error);
  } finally {
    event.completed();
  }
}

/**
 * Horizontal Cycle — cycles through horizontal alignment options.
 * Order: General → Left → Center → Right → General
 */
export async function horizontalCycle(event: Office.AddinCommands.Event): Promise<void> {
  const CYCLE: Excel.HorizontalAlignment[] = [
    Excel.HorizontalAlignment.general,
    Excel.HorizontalAlignment.left,
    Excel.HorizontalAlignment.center,
    Excel.HorizontalAlignment.right,
  ];

  try {
    await Excel.run(async (context) => {
      const range = getSelectedRange(context);
      range.format.load("horizontalAlignment");
      await context.sync();

      const current = range.format.horizontalAlignment as Excel.HorizontalAlignment;
      const currentIndex = CYCLE.indexOf(current);
      const nextIndex = currentIndex < 0 ? 1 : (currentIndex + 1) % CYCLE.length;

      range.format.horizontalAlignment = CYCLE[nextIndex];
      await context.sync();
    });
  } catch (error) {
    console.error("horizontalCycle error:", error);
  } finally {
    event.completed();
  }
}

/**
 * Left Indent Cycle — cycles through left-indent levels.
 * Order: 0 → 1 → 2 → 3 → 4 → 5 → 0
 */
export async function leftIndentCycle(event: Office.AddinCommands.Event): Promise<void> {
  const CYCLE = [0, 1, 2, 3, 4, 5];

  try {
    await Excel.run(async (context) => {
      const range = getSelectedRange(context);
      range.format.load("indentLevel");
      await context.sync();

      const current = range.format.indentLevel;
      const currentIndex = CYCLE.indexOf(current);
      const nextIndex = currentIndex < 0 ? 0 : (currentIndex + 1) % CYCLE.length;

      range.format.indentLevel = CYCLE[nextIndex];
      await context.sync();
    });
  } catch (error) {
    console.error("leftIndentCycle error:", error);
  } finally {
    event.completed();
  }
}

// ─── Pre-existing actions (imported by commands.ts) ─────────────

/**
 * Bold — toggles bold on the current selection.
 */
export async function boldSelection(event: Office.AddinCommands.Event): Promise<void> {
  try {
    await Excel.run(async (context) => {
      const range = getSelectedRange(context);
      range.format.font.load("bold");
      await context.sync();
      range.format.font.bold = !range.format.font.bold;
      await context.sync();
    });
  } catch (error) {
    console.error("boldSelection error:", error);
  } finally {
    event.completed();
  }
}

/**
 * Italic — toggles italic on the current selection.
 */
export async function italicSelection(event: Office.AddinCommands.Event): Promise<void> {
  try {
    await Excel.run(async (context) => {
      const range = getSelectedRange(context);
      range.format.font.load("italic");
      await context.sync();
      range.format.font.italic = !range.format.font.italic;
      await context.sync();
    });
  } catch (error) {
    console.error("italicSelection error:", error);
  } finally {
    event.completed();
  }
}

/**
 * Underline — toggles underline on the current selection.
 */
export async function underlineSelection(event: Office.AddinCommands.Event): Promise<void> {
  try {
    await Excel.run(async (context) => {
      const range = getSelectedRange(context);
      range.format.font.load("underline");
      await context.sync();
      range.format.font.underline = range.format.font.underline === "Single" ? "None" : "Single";
      await context.sync();
    });
  } catch (error) {
    console.error("underlineSelection error:", error);
  } finally {
    event.completed();
  }
}

/**
 * Insert Table — converts the current selection into a table.
 */
export async function insertTable(event: Office.AddinCommands.Event): Promise<void> {
  try {
    await Excel.run(async (context) => {
      const range = getSelectedRange(context);
      const sheet = getActiveSheet(context);
      const table = sheet.tables.add(range, true /* hasHeaders */);
      table.name = `Table_${Date.now()}`;
      await context.sync();
    });
  } catch (error) {
    console.error("insertTable error:", error);
  } finally {
    event.completed();
  }
}

/**
 * AutoFit Columns — auto-fits column widths for the selected range.
 */
export async function autoFitColumns(event: Office.AddinCommands.Event): Promise<void> {
  try {
    await Excel.run(async (context) => {
      const range = getSelectedRange(context);
      range.format.autofitColumns();
      await context.sync();
    });
  } catch (error) {
    console.error("autoFitColumns error:", error);
  } finally {
    event.completed();
  }
}

/**
 * Clear Formatting — clears all formatting from the selected range.
 */
export async function clearFormatting(event: Office.AddinCommands.Event): Promise<void> {
  try {
    await Excel.run(async (context) => {
      const range = getSelectedRange(context);
      range.clear(Excel.ClearApplyTo.all);
      await context.sync();
    });
  } catch (error) {
    console.error("clearFormatting error:", error);
  } finally {
    event.completed();
  }
}

/**
 * Insert Sum Formula — inserts a SUM formula below/above the selected range.
 */
export async function insertSumFormula(event: Office.AddinCommands.Event): Promise<void> {
  try {
    await Excel.run(async (context) => {
      const range = getSelectedRange(context);
      range.load("rowCount, columnCount, rowIndex, columnIndex");
      await context.sync();

      // Determine the cell below the selection to place the SUM
      const sheet = getActiveSheet(context);
      const startRow = range.rowCount + range.rowIndex;
      const startCol = range.columnIndex;
      // Convert column index to letter (supports A-Z only; AA+ needs extended logic)
      const colLetter = String.fromCharCode(65 + startCol);
      const sumRange = `${colLetter}${range.rowIndex + 1}:${colLetter}${range.rowIndex + range.rowCount}`;
      const targetCell = sheet.getCell(startRow, startCol);
      targetCell.formulas = [[`=SUM(${sumRange})`]];
      await context.sync();
    });
  } catch (error) {
    console.error("insertSumFormula error:", error);
  } finally {
    event.completed();
  }
}

/**
 * Apply Percentage Format — formats selected cells as percentages.
 */
export async function applyPercentageFormat(event: Office.AddinCommands.Event): Promise<void> {
  try {
    await Excel.run(async (context) => {
      const range = getSelectedRange(context);
      range.load("rowCount, columnCount");
      await context.sync();
      const fmt = Array.from({ length: range.rowCount }, () =>
        Array(range.columnCount).fill("0.00%")
      );
      range.numberFormat = fmt;
      await context.sync();
    });
  } catch (error) {
    console.error("applyPercentageFormat error:", error);
  } finally {
    event.completed();
  }
}

/**
 * Apply Currency Format — formats selected cells as currency.
 */
export async function applyCurrencyFormat(event: Office.AddinCommands.Event): Promise<void> {
  try {
    await Excel.run(async (context) => {
      const range = getSelectedRange(context);
      range.load("rowCount, columnCount");
      await context.sync();
      const fmt = Array.from({ length: range.rowCount }, () =>
        Array(range.columnCount).fill("$#,##0.00")
      );
      range.numberFormat = fmt;
      await context.sync();
    });
  } catch (error) {
    console.error("applyCurrencyFormat error:", error);
  } finally {
    event.completed();
  }
}

/**
 * Toggle Wrap Text — toggles text wrapping on the selected range.
 */
export async function toggleWrapText(event: Office.AddinCommands.Event): Promise<void> {
  try {
    await Excel.run(async (context) => {
      const range = getSelectedRange(context);
      range.format.load("wrapText");
      await context.sync();
      range.format.wrapText = !range.format.wrapText;
      await context.sync();
    });
  } catch (error) {
    console.error("toggleWrapText error:", error);
  } finally {
    event.completed();
  }
}
