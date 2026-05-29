/* global Office */

import {
  boldSelection,
  italicSelection,
  underlineSelection,
  insertTable,
  autoFitColumns,
  clearFormatting,
  insertSumFormula,
  applyPercentageFormat,
  applyCurrencyFormat,
  toggleWrapText,
  zoomIn,
  zoomOut,
  toggleGridlines,
  hidePageBreaks,
  centerCycle,
  horizontalCycle,
  leftIndentCycle,
} from "../taskpane/excelActions";

Office.onReady(() => {
  try {
    console.log("[Cutshort] commands.js registering keyboard shortcut handlers...");
    // Register all keyboard shortcut action handlers.
    // These map the action IDs defined in shortcuts.json to their JavaScript functions.
    Office.actions.associate("boldSelection", boldSelection);
    Office.actions.associate("italicSelection", italicSelection);
    Office.actions.associate("underlineSelection", underlineSelection);
    Office.actions.associate("insertTable", insertTable);
    Office.actions.associate("autoFitColumns", autoFitColumns);
    Office.actions.associate("clearFormatting", clearFormatting);
    Office.actions.associate("insertSumFormula", insertSumFormula);
    Office.actions.associate("applyPercentageFormat", applyPercentageFormat);
    Office.actions.associate("applyCurrencyFormat", applyCurrencyFormat);
    Office.actions.associate("toggleWrapText", toggleWrapText);
    Office.actions.associate("zoomIn", zoomIn);
    Office.actions.associate("zoomOut", zoomOut);
    Office.actions.associate("toggleGridlines", toggleGridlines);
    Office.actions.associate("hidePageBreaks", hidePageBreaks);
    Office.actions.associate("centerCycle", centerCycle);
    Office.actions.associate("horizontalCycle", horizontalCycle);
    Office.actions.associate("leftIndentCycle", leftIndentCycle);
    console.log("[Cutshort] commands.js handlers registered.");
  } catch (err) {
    console.error("[Cutshort] Failed to register handlers:", err);
  }
});
