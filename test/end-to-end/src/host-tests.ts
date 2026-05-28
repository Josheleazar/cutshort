import { insertText as insertExcelText } from "../../../src/taskpane/excel";
import * as testHelpers from "./test-helpers";
import { sendTestResults } from "office-addin-test-helpers";

/* global Excel */

let testValues: any = [];

export const testExcelEnd2End = async (testServerPort: number): Promise<void> => {
  try {
    // Execute taskpane code
    await insertExcelText("Hello Excel End2End Test");
    await testHelpers.sleep(2000);

    // Get output of executed taskpane code
    await Excel.run(async (context) => {
      const range = context.workbook.getSelectedRange();
      range.load("values");
      await context.sync();
      await testHelpers.sleep(2000);

      // send test results
      testHelpers.addTestResult(testValues, "output-message", range.values[0][0], "Hello Excel End2End Test");
      await sendTestResults(testValues, testServerPort);
      testValues.pop();
      await testHelpers.closeWorkbook();
      Promise.resolve();
    });
  } catch (error) {
    testHelpers.addTestResult(testValues, "output-message", getErrorMessage(error), "");
    await sendTestResults(testValues, testServerPort);
    testValues.pop();
    Promise.reject();
  }
};

const getErrorMessage = (error: any): string => {
  if (error instanceof Error) {
    if ("stack" in error) {
      return error.stack;
    } else {
      return `${error.name}: ${error.message}`;
    }
  } else {
    return error;
  }
};
