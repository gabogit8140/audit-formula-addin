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

export interface ParsedCleanAddress {
  hasHash: boolean;
  sheetName: string | null;
  cleanRangeAddress: string;
}

/**
 * Parses a full Excel address, removing any spill reference '#' characters and
 * absolute reference '$' characters from the range address portion.
 */
export const parseAndCleanExcelAddress = (fullAddress: string): ParsedCleanAddress => {
  const hasHash = fullAddress.endsWith("#");
  const addressWithoutHash = hasHash ? fullAddress.slice(0, -1) : fullAddress;

  const parsed = parseExcelAddress(addressWithoutHash);
  if (parsed) {
    return {
      hasHash,
      sheetName: parsed.sheetName,
      cleanRangeAddress: parsed.rangeAddress.replace(/\$/g, ""),
    };
  }

  return {
    hasHash,
    sheetName: null,
    cleanRangeAddress: addressWithoutHash.replace(/\$/g, ""),
  };
};

/**
 * Resolves a full Excel address to an Excel.Range, switching to the correct sheet.
 * Falls back to the active worksheet if no sheet prefix is present.
 */
export const navigateToRange = async (
  context: Excel.RequestContext,
  fullAddress: string,
  defaultSheetName?: string
): Promise<Excel.Range> => {
  const { hasHash, sheetName, cleanRangeAddress } = parseAndCleanExcelAddress(fullAddress);
  let baseRange: Excel.Range;

  const targetSheetName = sheetName || defaultSheetName;

  if (targetSheetName) {
    const sheet = context.workbook.worksheets.getItem(targetSheetName);
    sheet.activate();
    baseRange = sheet.getRange(cleanRangeAddress);
  } else {
    baseRange = context.workbook.worksheets.getActiveWorksheet().getRange(cleanRangeAddress);
  }

  if (hasHash) {
    const spilledRange = baseRange.getSpillingToRangeOrNullObject();
    spilledRange.load("isNullObject");
    await context.sync();
    if (!spilledRange.isNullObject) {
      return spilledRange;
    }
  }

  return baseRange;
};

/**
 * Checks if a reference string is a standard Excel cell or range reference.
 */
export const isCellReference = (ref: string): boolean => {
  return /^(?:(?:'[^']+'|[A-Za-z0-9_.]+)!)?\$?[A-Za-z]{1,3}\$?[0-9]+(?::\$?[A-Za-z]{1,3}\$?[0-9]+)?#?$/i.test(ref);
};
