/**
 * Robustly parses a full Excel address like `'Sheet Name'!A1:B2` or `Sheet1!A1`.
 * Returns { sheetName, rangeAddress } or null if there is no sheet prefix.
 */
export const parseExcelAddress = (
  fullAddress: string
): { sheetName: string; rangeAddress: string } | null => {
  const match = fullAddress.match(/^(?:'([^']+)'|([^!]+))!(.+)$/);
  if (match) {
    const sheetName = match[1] ?? match[2]; // quoted or unquoted sheet name
    const rangeAddress = match[3];
    return { sheetName, rangeAddress };
  }
  return null;
};

/**
 * Resolves a full Excel address to an Excel.Range, switching to the correct sheet.
 * Falls back to the active worksheet if no sheet prefix is present.
 */
export const navigateToRange = async (
  context: Excel.RequestContext,
  fullAddress: string
): Promise<Excel.Range> => {
  const parsed = parseExcelAddress(fullAddress);
  if (parsed) {
    const sheet = context.workbook.worksheets.getItem(parsed.sheetName);
    sheet.activate();
    return sheet.getRange(parsed.rangeAddress);
  }
  return context.workbook.worksheets.getActiveWorksheet().getRange(fullAddress);
};
