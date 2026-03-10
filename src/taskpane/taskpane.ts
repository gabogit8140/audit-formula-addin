/* global Office */

export async function insertText(text: string) {
  // This function is kept to prevent undefined imports in inherited boilerplate files if any remain,
  // but it is not used in the formula auditor logic which handles its own Excel.run.
  console.log("insertText called with", text);
}
