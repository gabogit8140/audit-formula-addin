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

/**
 * Helper to fetch both workbook-scoped and active-sheet-scoped defined names from Excel.
 */
export const fetchDefinedNames = async (context: Excel.RequestContext): Promise<string[]> => {
  const nameList: string[] = [];
  try {
    const workbookNames = context.workbook.names;
    workbookNames.load("items/name");

    const activeSheet = context.workbook.worksheets.getActiveWorksheet();
    const sheetNames = activeSheet.names;
    sheetNames.load("items/name");

    await context.sync();

    for (const item of workbookNames.items) {
      if (!nameList.includes(item.name)) {
        nameList.push(item.name);
      }
    }
    for (const item of sheetNames.items) {
      if (!nameList.includes(item.name)) {
        nameList.push(item.name);
      }
    }
  } catch (e) {
    console.error("Error fetching defined names:", e);
  }
  return nameList;
};

/**
 * Resolves a full Excel address without activating the worksheet (useful for background formatting).
 */
export const getRangeWithoutActivation = (context: Excel.RequestContext, fullAddress: string): Excel.Range => {
  const { sheetName, cleanRangeAddress } = parseAndCleanExcelAddress(fullAddress);
  if (sheetName) {
    return context.workbook.worksheets.getItem(sheetName).getRange(cleanRangeAddress);
  }
  return context.workbook.worksheets.getActiveWorksheet().getRange(cleanRangeAddress);
};

export const columnLetterToNumber = (letter: string): number => {
  let num = 0;
  for (let i = 0; i < letter.length; i++) {
    num = num * 26 + (letter.charCodeAt(i) - 64);
  }
  return num - 1;
};

export const columnNumberToLetter = (num: number): string => {
  let letter = "";
  let temp = num;
  while (temp >= 0) {
    letter = String.fromCharCode((temp % 26) + 65) + letter;
    temp = Math.floor(temp / 26) - 1;
  }
  return letter;
};

export const parseCellCoords = (cellRef: string): { row: number; colName: string; colIndex: number } | null => {
  const match = cellRef.replace(/\$/g, "").match(/^([A-Za-z]+)([0-9]+)$/);
  if (!match) return null;
  const colName = match[1].toUpperCase();
  const row = parseInt(match[2], 10);
  const colIndex = columnLetterToNumber(colName);
  return { row, colName, colIndex };
};

export const getCellsInRange = (rangeAddress: string): string[] => {
  if (rangeAddress.startsWith("Name: ")) {
    return [rangeAddress];
  }

  const cleanAddr = parseAndCleanExcelAddress(rangeAddress);
  const sheetPrefix = cleanAddr.sheetName ? `'${cleanAddr.sheetName}'!` : "";
  const rangePart = cleanAddr.cleanRangeAddress;

  if (!rangePart.includes(":")) {
    return [rangeAddress];
  }

  const parts = rangePart.split(":");
  const topLeftCoords = parseCellCoords(parts[0]);
  const bottomRightCoords = parseCellCoords(parts[1]);

  if (!topLeftCoords || !bottomRightCoords) {
    return [rangeAddress];
  }

  const cells: string[] = [];
  const minRow = Math.min(topLeftCoords.row, bottomRightCoords.row);
  const maxRow = Math.max(topLeftCoords.row, bottomRightCoords.row);
  const minCol = Math.min(topLeftCoords.colIndex, bottomRightCoords.colIndex);
  const maxCol = Math.max(topLeftCoords.colIndex, bottomRightCoords.colIndex);

  const totalCells = (maxRow - minRow + 1) * (maxCol - minCol + 1);
  if (totalCells > 100) {
    return [];
  }

  for (let r = minRow; r <= maxRow; r++) {
    for (let c = minCol; c <= maxCol; c++) {
      const colName = columnNumberToLetter(c);
      cells.push(`${sheetPrefix}${colName}${r}`);
    }
  }

  return cells;
};

