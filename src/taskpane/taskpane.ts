import { insertText as insertTextInExcel } from "./excel";

export async function insertText(text: string) {
  await insertTextInExcel(text);
}

