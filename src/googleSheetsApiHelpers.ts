// src/googleSheetsApiHelpers.ts
import { drive_v3, google, sheets_v4 } from 'googleapis';
import { UserError } from 'fastmcp';

type Sheets = sheets_v4.Sheets; // Alias for convenience

// --- Core Helper Functions ---

/**
 * Converts A1 notation to row/column indices (0-based)
 * Example: "A1" -> {row: 0, col: 0}, "B2" -> {row: 1, col: 1}
 */
export function a1ToRowCol(a1: string): { row: number; col: number } {
  const match = a1.match(/^([A-Z]+)(\d+)$/i);
  if (!match) {
    throw new UserError(`Invalid A1 notation: ${a1}. Expected format like "A1" or "B2"`);
  }

  const colStr = match[1].toUpperCase();
  const row = parseInt(match[2], 10) - 1; // Convert to 0-based

  let col = 0;
  for (let i = 0; i < colStr.length; i++) {
    col = col * 26 + (colStr.charCodeAt(i) - 64);
  }
  col -= 1; // Convert to 0-based

  return { row, col };
}

/**
 * Converts row/column indices (0-based) to A1 notation
 * Example: {row: 0, col: 0} -> "A1", {row: 1, col: 1} -> "B2"
 */
export function rowColToA1(row: number, col: number): string {
  if (row < 0 || col < 0) {
    throw new UserError(`Row and column indices must be non-negative. Got row: ${row}, col: ${col}`);
  }

  let colStr = '';
  let colNum = col + 1; // Convert to 1-based for calculation
  while (colNum > 0) {
    colNum -= 1;
    colStr = String.fromCharCode(65 + (colNum % 26)) + colStr;
    colNum = Math.floor(colNum / 26);
  }

  return `${colStr}${row + 1}`;
}

/**
 * Validates and normalizes a range string
 * Examples: "A1" -> "Sheet1!A1", "A1:B2" -> "Sheet1!A1:B2"
 */
export function normalizeRange(range: string, sheetName?: string): string {
  // If range already contains '!', assume it's already normalized
  if (range.includes('!')) {
    return range;
  }

  // If sheetName is provided, prepend it
  if (sheetName) {
    return `${sheetName}!${range}`;
  }

  // Default to Sheet1 if no sheet name provided
  return `Sheet1!${range}`;
}

/**
 * Reads values from a spreadsheet range
 */
export async function readRange(
  sheets: Sheets,
  spreadsheetId: string,
  range: string
): Promise<sheets_v4.Schema$ValueRange> {
  try {
    const response = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
    });
    return response.data;
  } catch (error: any) {
    if (error.code === 404) {
      throw new UserError(`Spreadsheet not found (ID: ${spreadsheetId}). Check the ID.`);
    }
    if (error.code === 403) {
      throw new UserError(`Permission denied for spreadsheet (ID: ${spreadsheetId}). Ensure you have read access.`);
    }
    throw new UserError(`Failed to read range: ${error.message || 'Unknown error'}`);
  }
}

/**
 * Writes values to a spreadsheet range
 */
export async function writeRange(
  sheets: Sheets,
  spreadsheetId: string,
  range: string,
  values: any[][],
  valueInputOption: 'RAW' | 'USER_ENTERED' = 'USER_ENTERED'
): Promise<sheets_v4.Schema$UpdateValuesResponse> {
  try {
    const response = await sheets.spreadsheets.values.update({
      spreadsheetId,
      range,
      valueInputOption,
      requestBody: {
        values,
      },
    });
    return response.data;
  } catch (error: any) {
    if (error.code === 404) {
      throw new UserError(`Spreadsheet not found (ID: ${spreadsheetId}). Check the ID.`);
    }
    if (error.code === 403) {
      throw new UserError(`Permission denied for spreadsheet (ID: ${spreadsheetId}). Ensure you have write access.`);
    }
    throw new UserError(`Failed to write range: ${error.message || 'Unknown error'}`);
  }
}

/**
 * Appends values to the end of a sheet
 */
export async function appendValues(
  sheets: Sheets,
  spreadsheetId: string,
  range: string,
  values: any[][],
  valueInputOption: 'RAW' | 'USER_ENTERED' = 'USER_ENTERED'
): Promise<sheets_v4.Schema$AppendValuesResponse> {
  try {
    const response = await sheets.spreadsheets.values.append({
      spreadsheetId,
      range,
      valueInputOption,
      insertDataOption: 'INSERT_ROWS',
      requestBody: {
        values,
      },
    });
    return response.data;
  } catch (error: any) {
    if (error.code === 404) {
      throw new UserError(`Spreadsheet not found (ID: ${spreadsheetId}). Check the ID.`);
    }
    if (error.code === 403) {
      throw new UserError(`Permission denied for spreadsheet (ID: ${spreadsheetId}). Ensure you have write access.`);
    }
    throw new UserError(`Failed to append values: ${error.message || 'Unknown error'}`);
  }
}

/**
 * Clears values from a range
 */
export async function clearRange(
  sheets: Sheets,
  spreadsheetId: string,
  range: string
): Promise<sheets_v4.Schema$ClearValuesResponse> {
  try {
    const response = await sheets.spreadsheets.values.clear({
      spreadsheetId,
      range,
    });
    return response.data;
  } catch (error: any) {
    if (error.code === 404) {
      throw new UserError(`Spreadsheet not found (ID: ${spreadsheetId}). Check the ID.`);
    }
    if (error.code === 403) {
      throw new UserError(`Permission denied for spreadsheet (ID: ${spreadsheetId}). Ensure you have write access.`);
    }
    throw new UserError(`Failed to clear range: ${error.message || 'Unknown error'}`);
  }
}

/**
 * Gets spreadsheet metadata including sheet information
 */
export async function getSpreadsheetMetadata(
  sheets: Sheets,
  spreadsheetId: string
): Promise<sheets_v4.Schema$Spreadsheet> {
  try {
    const response = await sheets.spreadsheets.get({
      spreadsheetId,
      includeGridData: false,
    });
    return response.data;
  } catch (error: any) {
    if (error.code === 404) {
      throw new UserError(`Spreadsheet not found (ID: ${spreadsheetId}). Check the ID.`);
    }
    if (error.code === 403) {
      throw new UserError(`Permission denied for spreadsheet (ID: ${spreadsheetId}). Ensure you have read access.`);
    }
    throw new UserError(`Failed to get spreadsheet metadata: ${error.message || 'Unknown error'}`);
  }
}

/**
 * Creates a new sheet/tab in a spreadsheet
 */
export async function addSheet(
  sheets: Sheets,
  spreadsheetId: string,
  sheetTitle: string
): Promise<sheets_v4.Schema$BatchUpdateSpreadsheetResponse> {
  try {
    const response = await sheets.spreadsheets.batchUpdate({
      spreadsheetId,
      requestBody: {
        requests: [
          {
            addSheet: {
              properties: {
                title: sheetTitle,
              },
            },
          },
        ],
      },
    });
    return response.data;
  } catch (error: any) {
    if (error.code === 404) {
      throw new UserError(`Spreadsheet not found (ID: ${spreadsheetId}). Check the ID.`);
    }
    if (error.code === 403) {
      throw new UserError(`Permission denied for spreadsheet (ID: ${spreadsheetId}). Ensure you have write access.`);
    }
    throw new UserError(`Failed to add sheet: ${error.message || 'Unknown error'}`);
  }
}

/**
 * Parses A1 notation range to extract sheet name and cell range
 * Returns {sheetName, a1Range} where a1Range is just the cell part (e.g., "A1:B2")
 */
export function parseRange(range: string): { sheetName: string | null; a1Range: string } {
  const idx = range.indexOf('!');
  if (idx !== -1) {
    return {
      sheetName: range.slice(0, idx).replace(/^'|'$/g, ''),
      a1Range: range.slice(idx + 1),
    };
  }
  return {
    sheetName: null,
    a1Range: range,
  };
}

/**
 * Resolves a sheet name to a numeric sheet ID.
 * If sheetName is null/undefined, returns the first sheet's ID.
 */
export async function resolveSheetId(
  sheets: Sheets,
  spreadsheetId: string,
  sheetName?: string | null
): Promise<number> {
  const metadata = await getSpreadsheetMetadata(sheets, spreadsheetId);

  if (sheetName) {
    const sheet = metadata.sheets?.find((s) => s.properties?.title === sheetName);
    if (!sheet || sheet.properties?.sheetId === undefined || sheet.properties?.sheetId === null) {
      throw new UserError(`Sheet "${sheetName}" not found in spreadsheet.`);
    }
    return sheet.properties.sheetId;
  }

  const firstSheet = metadata.sheets?.[0];
  if (firstSheet?.properties?.sheetId === undefined || firstSheet?.properties?.sheetId === null) {
    throw new UserError('Spreadsheet has no sheets.');
  }
  return firstSheet.properties.sheetId;
}

/**
 * Converts column letters to a 0-based column index.
 * Example: "A" -> 0, "B" -> 1, "Z" -> 25, "AA" -> 26
 */
export function colLettersToIndex(col: string): number {
  const upper = col.toUpperCase();
  if (!/^[A-Z]+$/.test(upper)) {
    throw new UserError(`Invalid column letters: "${col}".`);
  }
  let index = 0;
  for (let i = 0; i < upper.length; i++) {
    index = index * 26 + (upper.charCodeAt(i) - 64);
  }
  return index - 1;
}

/**
 * Parses an A1-notation cell range string into a Google Sheets GridRange object.
 * Supports standard "A1:B2", whole rows "1:1", and whole columns "A:A".
 */
function assertGridRangeOrder(
  a1Range: string,
  start: number,
  end: number,
  kind: 'row' | 'column'
): void {
  if (start < 0 || end <= start) {
    throw new UserError(
      `Invalid ${kind} range: "${a1Range}". Start must be >= 1 and not inverted.`
    );
  }
}

export function parseA1ToGridRange(a1Range: string, sheetId: number): sheets_v4.Schema$GridRange {
  const rowOnlyMatch = a1Range.match(/^(\d+)(?::(\d+))?$/);
  if (rowOnlyMatch) {
    const startRow = parseInt(rowOnlyMatch[1], 10) - 1;
    const endRow = rowOnlyMatch[2] ? parseInt(rowOnlyMatch[2], 10) : startRow + 1;
    assertGridRangeOrder(a1Range, startRow, endRow, 'row');
    return {
      sheetId,
      startRowIndex: startRow,
      endRowIndex: endRow,
    };
  }

  const colOnlyMatch = a1Range.match(/^([A-Z]+)(?::([A-Z]+))?$/i);
  if (colOnlyMatch && !/\d/.test(a1Range)) {
    const startCol = colLettersToIndex(colOnlyMatch[1]);
    const endCol = colOnlyMatch[2] ? colLettersToIndex(colOnlyMatch[2]) + 1 : startCol + 1;
    assertGridRangeOrder(a1Range, startCol, endCol, 'column');
    return {
      sheetId,
      startColumnIndex: startCol,
      endColumnIndex: endCol,
    };
  }

  const standardMatch = a1Range.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/i);
  if (!standardMatch) {
    throw new UserError(
      `Invalid range format: "${a1Range}". Expected "A1:B2", "1:1" (whole row), or "A:A" (whole column).`
    );
  }

  const startCol = colLettersToIndex(standardMatch[1]);
  const startRow = parseInt(standardMatch[2], 10) - 1;
  const endCol = standardMatch[3] ? colLettersToIndex(standardMatch[3]) + 1 : startCol + 1;
  const endRow = standardMatch[4] ? parseInt(standardMatch[4], 10) : startRow + 1;
  assertGridRangeOrder(a1Range, startRow, endRow, 'row');
  assertGridRangeOrder(a1Range, startCol, endCol, 'column');

  return {
    sheetId,
    startRowIndex: startRow,
    endRowIndex: endRow,
    startColumnIndex: startCol,
    endColumnIndex: endCol,
  };
}

/**
 * Formats cells in a range
 * Note: This function requires the sheetId. For simplicity, we'll get it from the spreadsheet metadata.
 */
export async function formatCells(
  sheets: Sheets,
  spreadsheetId: string,
  range: string,
  format: {
    backgroundColor?: { red: number; green: number; blue: number };
    textFormat?: {
      foregroundColor?: { red: number; green: number; blue: number };
      fontSize?: number;
      bold?: boolean;
      italic?: boolean;
    };
    horizontalAlignment?: 'LEFT' | 'CENTER' | 'RIGHT';
    verticalAlignment?: 'TOP' | 'MIDDLE' | 'BOTTOM';
    wrapStrategy?: 'OVERFLOW_CELL' | 'CLIP' | 'WRAP';
    numberFormat?: { type: string; pattern?: string };
  }
): Promise<sheets_v4.Schema$BatchUpdateSpreadsheetResponse> {
  try {
    const { sheetName, a1Range } = parseRange(range);
    const sheetId = await resolveSheetId(sheets, spreadsheetId, sheetName);
    const gridRange = parseA1ToGridRange(a1Range, sheetId);

    const userEnteredFormat: sheets_v4.Schema$CellFormat = {};

    if (format.backgroundColor) {
      userEnteredFormat.backgroundColor = {
        red: format.backgroundColor.red,
        green: format.backgroundColor.green,
        blue: format.backgroundColor.blue,
        alpha: 1,
      };
    }

    if (format.textFormat) {
      userEnteredFormat.textFormat = {};
      if (format.textFormat.foregroundColor) {
        userEnteredFormat.textFormat.foregroundColor = {
          red: format.textFormat.foregroundColor.red,
          green: format.textFormat.foregroundColor.green,
          blue: format.textFormat.foregroundColor.blue,
          alpha: 1,
        };
      }
      if (format.textFormat.fontSize !== undefined) {
        userEnteredFormat.textFormat.fontSize = format.textFormat.fontSize;
      }
      if (format.textFormat.bold !== undefined) {
        userEnteredFormat.textFormat.bold = format.textFormat.bold;
      }
      if (format.textFormat.italic !== undefined) {
        userEnteredFormat.textFormat.italic = format.textFormat.italic;
      }
    }

    if (format.horizontalAlignment) {
      userEnteredFormat.horizontalAlignment = format.horizontalAlignment;
    }

    if (format.verticalAlignment) {
      userEnteredFormat.verticalAlignment = format.verticalAlignment;
    }

    if (format.wrapStrategy) {
      userEnteredFormat.wrapStrategy = format.wrapStrategy;
    }

    if (format.numberFormat) {
      userEnteredFormat.numberFormat = {
        type: format.numberFormat.type,
        ...(format.numberFormat.pattern !== undefined ? { pattern: format.numberFormat.pattern } : {}),
      };
    }

    const formatFields = [
      ...(userEnteredFormat.backgroundColor ? ['backgroundColor'] : []),
      ...(userEnteredFormat.textFormat ? ['textFormat'] : []),
      ...(userEnteredFormat.horizontalAlignment ? ['horizontalAlignment'] : []),
      ...(userEnteredFormat.verticalAlignment ? ['verticalAlignment'] : []),
      ...(userEnteredFormat.wrapStrategy ? ['wrapStrategy'] : []),
      ...(userEnteredFormat.numberFormat ? ['numberFormat'] : []),
    ];

    const response = await sheets.spreadsheets.batchUpdate({
      spreadsheetId,
      requestBody: {
        requests: [
          {
            repeatCell: {
              range: gridRange,
              cell: {
                userEnteredFormat,
              },
              fields: `userEnteredFormat(${formatFields.join(',')})`,
            },
          },
        ],
      },
    });

    return response.data;
  } catch (error: any) {
    if (error.code === 404) {
      throw new UserError(`Spreadsheet not found (ID: ${spreadsheetId}). Check the ID.`);
    }
    if (error.code === 403) {
      throw new UserError(`Permission denied for spreadsheet (ID: ${spreadsheetId}). Ensure you have write access.`);
    }
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to format cells: ${error.message || 'Unknown error'}`);
  }
}

/**
 * Helper to convert hex color to RGB (0-1 range)
 */
export function hexToRgb(hex: string): { red: number; green: number; blue: number } | null {
  if (!hex) return null;
  let hexClean = hex.startsWith('#') ? hex.slice(1) : hex;

  if (hexClean.length === 3) {
    hexClean = hexClean[0] + hexClean[0] + hexClean[1] + hexClean[1] + hexClean[2] + hexClean[2];
  }
  if (hexClean.length !== 6) return null;
  const bigint = parseInt(hexClean, 16);
  if (isNaN(bigint)) return null;

  return {
    red: ((bigint >> 16) & 255) / 255,
    green: ((bigint >> 8) & 255) / 255,
    blue: (bigint & 255) / 255,
  };
}

export async function setCellNote(
  sheets: Sheets,
  spreadsheetId: string,
  range: string,
  note: string | null
): Promise<sheets_v4.Schema$BatchUpdateSpreadsheetResponse> {
  try {
    const { sheetName, a1Range } = parseRange(range);
    const sheetId = await resolveSheetId(sheets, spreadsheetId, sheetName);
    const gridRange = parseA1ToGridRange(a1Range, sheetId);

    const response = await sheets.spreadsheets.batchUpdate({
      spreadsheetId,
      requestBody: {
        requests: [
          {
            repeatCell: {
              range: gridRange,
              cell: { note },
              fields: 'note',
            },
          },
        ],
      },
    });

    return response.data;
  } catch (error: any) {
    if (error.code === 404) {
      throw new UserError(`Spreadsheet not found (ID: ${spreadsheetId}). Check the ID.`);
    }
    if (error.code === 403) {
      throw new UserError(`Permission denied for spreadsheet (ID: ${spreadsheetId}). Ensure you have write access.`);
    }
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to set cell note: ${error.message || 'Unknown error'}`);
  }
}

export async function freezeRowsAndColumns(
  sheets: Sheets,
  spreadsheetId: string,
  sheetName?: string | null,
  frozenRows?: number,
  frozenColumns?: number
): Promise<sheets_v4.Schema$BatchUpdateSpreadsheetResponse> {
  try {
    const sheetId = await resolveSheetId(sheets, spreadsheetId, sheetName);

    const gridProperties: sheets_v4.Schema$GridProperties = {};
    const fieldParts: string[] = [];

    if (frozenRows !== undefined) {
      gridProperties.frozenRowCount = frozenRows;
      fieldParts.push('gridProperties.frozenRowCount');
    }
    if (frozenColumns !== undefined) {
      gridProperties.frozenColumnCount = frozenColumns;
      fieldParts.push('gridProperties.frozenColumnCount');
    }

    const response = await sheets.spreadsheets.batchUpdate({
      spreadsheetId,
      requestBody: {
        requests: [
          {
            updateSheetProperties: {
              properties: {
                sheetId,
                gridProperties,
              },
              fields: fieldParts.join(','),
            },
          },
        ],
      },
    });

    return response.data;
  } catch (error: any) {
    if (error.code === 404) {
      throw new UserError(`Spreadsheet not found (ID: ${spreadsheetId}). Check the ID.`);
    }
    if (error.code === 403) {
      throw new UserError(`Permission denied for spreadsheet (ID: ${spreadsheetId}). Ensure you have write access.`);
    }
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to freeze rows/columns: ${error.message || 'Unknown error'}`);
  }
}

export async function setDropdownValidation(
  sheets: Sheets,
  spreadsheetId: string,
  range: string,
  values?: string[],
  strict: boolean = true,
  inputMessage?: string
): Promise<sheets_v4.Schema$BatchUpdateSpreadsheetResponse> {
  try {
    const { sheetName, a1Range } = parseRange(range);
    const sheetId = await resolveSheetId(sheets, spreadsheetId, sheetName);
    const gridRange = parseA1ToGridRange(a1Range, sheetId);

    const rule =
      values && values.length > 0
        ? {
            condition: {
              type: 'ONE_OF_LIST' as const,
              values: values.map((v) => ({ userEnteredValue: v })),
            },
            showCustomUi: true,
            strict,
            inputMessage: inputMessage || null,
          }
        : undefined;

    const response = await sheets.spreadsheets.batchUpdate({
      spreadsheetId,
      requestBody: {
        requests: [
          {
            setDataValidation: {
              range: gridRange,
              rule,
            },
          },
        ],
      },
    });

    return response.data;
  } catch (error: any) {
    if (error.code === 404) {
      throw new UserError(`Spreadsheet not found (ID: ${spreadsheetId}). Check the ID.`);
    }
    if (error.code === 403) {
      throw new UserError(`Permission denied for spreadsheet (ID: ${spreadsheetId}). Ensure you have write access.`);
    }
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to set dropdown validation: ${error.message || 'Unknown error'}`);
  }
}

export async function setColumnWidths(
  sheets: Sheets,
  spreadsheetId: string,
  sheetName: string | null | undefined,
  columnWidths: Array<{ column: string; width: number }>
): Promise<sheets_v4.Schema$BatchUpdateSpreadsheetResponse> {
  try {
    const sheetId = await resolveSheetId(sheets, spreadsheetId, sheetName);

    const requests: sheets_v4.Schema$Request[] = columnWidths.map(({ column, width }) => {
      const colonIdx = column.indexOf(':');
      let startIndex: number;
      let endIndex: number;

      if (colonIdx !== -1) {
        startIndex = colLettersToIndex(column.slice(0, colonIdx).trim());
        endIndex = colLettersToIndex(column.slice(colonIdx + 1).trim()) + 1;
      } else {
        startIndex = colLettersToIndex(column.trim());
        endIndex = startIndex + 1;
      }
      if (startIndex < 0 || endIndex <= startIndex) {
        throw new UserError(`Invalid column range: "${column}".`);
      }

      return {
        updateDimensionProperties: {
          range: {
            sheetId,
            dimension: 'COLUMNS',
            startIndex,
            endIndex,
          },
          properties: {
            pixelSize: width,
          },
          fields: 'pixelSize',
        },
      };
    });

    const response = await sheets.spreadsheets.batchUpdate({
      spreadsheetId,
      requestBody: { requests },
    });

    return response.data;
  } catch (error: any) {
    if (error.code === 404) {
      throw new UserError(`Spreadsheet not found (ID: ${spreadsheetId}). Check the ID.`);
    }
    if (error.code === 403) {
      throw new UserError(`Permission denied for spreadsheet (ID: ${spreadsheetId}). Ensure you have write access.`);
    }
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to set column widths: ${error.message || 'Unknown error'}`);
  }
}

export async function addConditionalFormatRule(
  sheets: Sheets,
  spreadsheetId: string,
  ranges: sheets_v4.Schema$GridRange[],
  conditionType: string,
  conditionValues: Array<{ userEnteredValue: string }>,
  format: Record<string, unknown>
): Promise<void> {
  try {
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId,
      requestBody: {
        requests: [
          {
            addConditionalFormatRule: {
              rule: {
                ranges,
                booleanRule: {
                  condition: {
                    type: conditionType,
                    values: conditionValues,
                  },
                  format,
                },
              },
              index: 0,
            },
          },
        ],
      },
    });
  } catch (error: any) {
    if (error.code === 404) {
      throw new UserError(`Spreadsheet not found (ID: ${spreadsheetId}). Check the ID.`);
    }
    if (error.code === 403) {
      throw new UserError(`Permission denied for spreadsheet (ID: ${spreadsheetId}). Ensure you have write access.`);
    }
    throw new UserError(
      `Failed to add conditional format rule: ${error.message || 'Unknown error'}`
    );
  }
}

export async function resolveTableIdentifier(
  sheets: Sheets,
  spreadsheetId: string,
  tableIdentifier: string
): Promise<{
  table: sheets_v4.Schema$Table;
  sheetId: number;
  sheetName: string;
}> {
  const metadata = await getSpreadsheetMetadata(sheets, spreadsheetId);

  for (const sheet of metadata.sheets || []) {
    if (sheet.properties?.sheetId === null || sheet.properties?.sheetId === undefined) {
      continue;
    }

    const sheetName = sheet.properties.title || 'Unknown';
    const tables = sheet.tables || [];

    for (const table of tables) {
      if (!table) continue;

      const idMatch = table.tableId === tableIdentifier;
      const nameMatch = table.name
        ? table.name.toLowerCase() === tableIdentifier.toLowerCase()
        : false;

      if (idMatch || nameMatch) {
        if (sheet.properties.sheetId === null || sheet.properties.sheetId === undefined) {
          throw new UserError(`Sheet "${sheetName}" has invalid ID.`);
        }
        return {
          table,
          sheetId: sheet.properties.sheetId,
          sheetName,
        };
      }
    }
  }

  throw new UserError(
    `Table "${tableIdentifier}" not found in spreadsheet. Use listTables to see available tables.`
  );
}

export async function listAllTables(
  sheets: Sheets,
  spreadsheetId: string,
  sheetNameFilter?: string
): Promise<
  Array<{
    table: sheets_v4.Schema$Table;
    sheetName: string;
    sheetId: number;
  }>
> {
  const metadata = await getSpreadsheetMetadata(sheets, spreadsheetId);
  const result: Array<{
    table: sheets_v4.Schema$Table;
    sheetName: string;
    sheetId: number;
  }> = [];

  for (const sheet of metadata.sheets || []) {
    if (sheet.properties?.sheetId === null || sheet.properties?.sheetId === undefined) {
      continue;
    }

    if (sheetNameFilter && sheet.properties.title !== sheetNameFilter) continue;

    const sheetName = sheet.properties.title || 'Unknown';
    const tables = sheet.tables || [];

    for (const table of tables) {
      if (table) {
        result.push({
          table,
          sheetName,
          sheetId: sheet.properties.sheetId,
        });
      }
    }
  }

  return result;
}

export async function createTableHelper(
  sheets: Sheets,
  spreadsheetId: string,
  tableDefinition: {
    name: string;
    range: sheets_v4.Schema$GridRange;
    columnProperties?: sheets_v4.Schema$TableColumnProperties[];
    rowsProperties?: sheets_v4.Schema$TableRowsProperties;
  }
): Promise<sheets_v4.Schema$Table> {
  try {
    const response = await sheets.spreadsheets.batchUpdate({
      spreadsheetId,
      requestBody: {
        requests: [
          {
            addTable: {
              table: {
                name: tableDefinition.name,
                range: tableDefinition.range,
                columnProperties: tableDefinition.columnProperties,
                rowsProperties: tableDefinition.rowsProperties,
              },
            },
          },
        ],
      },
    });

    const reply = response.data.replies?.[0]?.addTable;
    if (!reply?.table) {
      throw new UserError('Failed to create table - no table returned in response.');
    }

    return reply.table;
  } catch (error: any) {
    if (error.code === 400) {
      throw new UserError(`Invalid table definition: ${error.message}`);
    }
    if (error.code === 403) {
      throw new UserError(`Permission denied. Ensure you have write access to this spreadsheet.`);
    }
    throw error;
  }
}

export async function deleteTableHelper(
  sheets: Sheets,
  spreadsheetId: string,
  tableId: string
): Promise<void> {
  try {
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId,
      requestBody: {
        requests: [
          {
            deleteTable: {
              tableId,
            },
          },
        ],
      },
    });
  } catch (error: any) {
    if (error.code === 404) {
      throw new UserError(`Table not found (ID: ${tableId}).`);
    }
    if (error.code === 403) {
      throw new UserError(`Permission denied. Ensure you have write access to this spreadsheet.`);
    }
    throw error;
  }
}

export async function updateTableRangeHelper(
  sheets: Sheets,
  spreadsheetId: string,
  tableId: string,
  newRange: sheets_v4.Schema$GridRange
): Promise<sheets_v4.Schema$Table> {
  try {
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId,
      requestBody: {
        requests: [
          {
            updateTable: {
              table: {
                tableId,
                range: newRange,
              },
              fields: 'range',
            },
          },
        ],
      },
    });

    const { table } = await resolveTableIdentifier(sheets, spreadsheetId, tableId);
    return table;
  } catch (error: any) {
    if (error.code === 404) {
      throw new UserError(`Table not found (ID: ${tableId}).`);
    }
    if (error.code === 400) {
      throw new UserError(`Invalid range: ${error.message}`);
    }
    if (error.code === 403) {
      throw new UserError(`Permission denied. Ensure you have write access to this spreadsheet.`);
    }
    throw error;
  }
}

export async function appendToTableHelper(
  sheets: Sheets,
  spreadsheetId: string,
  tableId: string,
  values: any[][],
  valueInputOption: 'RAW' | 'USER_ENTERED' = 'USER_ENTERED'
): Promise<{ rowsAppended: number; updatedRange: string }> {
  try {
    const { table, sheetName } = await resolveTableIdentifier(sheets, spreadsheetId, tableId);

    if (!table.range) {
      throw new UserError('Table does not have a range defined.');
    }

    const startRowIndex = table.range.endRowIndex || 0;
    const startColumnIndex = table.range.startColumnIndex || 0;
    const endColumnIndex = table.range.endColumnIndex || 0;
    const quotedSheet = "'" + sheetName.replace(/'/g, "''") + "'";

    const range = `${quotedSheet}!${rowColToA1(startRowIndex, startColumnIndex)}:${rowColToA1(
      startRowIndex + values.length - 1,
      endColumnIndex - 1
    )}`;

    const response = await sheets.spreadsheets.values.append({
      spreadsheetId,
      range,
      valueInputOption,
      insertDataOption: 'INSERT_ROWS',
      requestBody: {
        values,
      },
    });

    return {
      rowsAppended: values.length,
      updatedRange: response.data.updates?.updatedRange || range,
    };
  } catch (error: any) {
    if (error.code === 404) {
      throw new UserError(`Table or spreadsheet not found (ID: ${tableId}).`);
    }
    if (error.code === 400) {
      throw new UserError(`Invalid data: ${error.message}`);
    }
    if (error.code === 403) {
      throw new UserError(`Permission denied. Ensure you have write access to this spreadsheet.`);
    }
    throw error;
  }
}

// --- Row insertion and deletion ---
export async function insertRows(
  sheets: Sheets,
  spreadsheetId: string,
  sheetId: number,
  startRow: number,
  count: number,
  inheritFromBefore?: boolean
): Promise<void> {
  await sheets.spreadsheets.batchUpdate({
    spreadsheetId,
    requestBody: {
      requests: [
        {
          insertDimension: {
            range: { sheetId, dimension: 'ROWS', startIndex: startRow - 1, endIndex: startRow - 1 + count },
            inheritFromBefore: inheritFromBefore ?? startRow > 1,
          },
        },
      ],
    },
  });
}

export async function deleteRows(
  sheets: Sheets,
  spreadsheetId: string,
  sheetId: number,
  startRow: number,
  endRow: number
): Promise<void> {
  await sheets.spreadsheets.batchUpdate({
    spreadsheetId,
    requestBody: {
      requests: [
        {
          deleteDimension: {
            range: { sheetId, dimension: 'ROWS', startIndex: startRow - 1, endIndex: endRow },
          },
        },
      ],
    },
  });
}

// --- Spreadsheet comments ---
export interface CommentLocation {
  sheetId: number;
  row: number;
  col: number;
}

/**
 * Finds which cell a comment is on, from a readable Drive anchor or from the cell
 * link createSheetsComment writes. Comments made in the Sheets UI can carry an
 * anchor that does not name a cell; those return null.
 */
export function extractCommentLocation(comment: { anchor?: string | null; content?: string | null }): CommentLocation | null {
  if (comment.anchor) {
    try {
      const actions = JSON.parse(comment.anchor)?.a;
      if (Array.isArray(actions)) {
        for (const action of actions) {
          const sid = action?.sht?.sid;
          const rng = action?.sht?.rng;
          if (sid !== undefined && rng) return { sheetId: Number(sid), row: rng.r || 0, col: rng.c || 0 };
        }
      }
    } catch {
      // Not JSON: fall through to the cell link.
    }
  }
  const link = comment.content?.match(/#gid=(\d+)&range=([^&\s)]+)/);
  if (!link) return null;
  try {
    const range = decodeURIComponent(link[2]);
    const { row, col } = a1ToRowCol(range.slice(range.lastIndexOf('!') + 1).split(':')[0]);
    return { sheetId: Number(link[1]), row, col };
  } catch {
    return null;
  }
}

export async function listSheetsComments(
  drive: drive_v3.Drive,
  sheets: Sheets,
  options: { spreadsheetId: string; sheetName?: string; range?: string; includeResolved?: boolean }
): Promise<Record<string, unknown>> {
  const comments: drive_v3.Schema$Comment[] = [];
  let pageToken: string | undefined;
  do {
    const response = await drive.comments.list({
      fileId: options.spreadsheetId,
      fields:
        'nextPageToken,comments(id,content,anchor,quotedFileContent,author(displayName),createdTime,resolved,replies(id))',
      pageSize: 100,
      pageToken,
    });
    comments.push(...(response.data.comments ?? []));
    pageToken = response.data.nextPageToken || undefined;
  } while (pageToken);

  const metadata = await getSpreadsheetMetadata(sheets, options.spreadsheetId);
  const titles = new Map<number, string>();
  for (const sheet of metadata.sheets ?? []) {
    if (sheet.properties?.sheetId != null) titles.set(sheet.properties.sheetId, sheet.properties.title ?? '');
  }

  let { sheetName, range } = options;
  if (range?.includes('!')) {
    const bang = range.lastIndexOf('!');
    sheetName = range.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'");
    range = range.slice(bang + 1);
  }
  if (sheetName && ![...titles.values()].includes(sheetName)) {
    throw new UserError(`Sheet "${sheetName}" not found in spreadsheet.`);
  }
  const grid = range ? parseA1ToGridRange(range, 0) : null;
  const filtering = !!sheetName || !!grid;

  const matched: Record<string, unknown>[] = [];
  const unknownLocation: Record<string, unknown>[] = [];
  for (const comment of comments) {
    if (comment.resolved && !options.includeResolved) continue;
    const location = extractCommentLocation(comment);
    const entry = {
      id: comment.id,
      author: comment.author?.displayName,
      content: comment.content,
      sheet: location ? titles.get(location.sheetId) : undefined,
      cell: location ? rowColToA1(location.row, location.col) : undefined,
      quotedText: comment.quotedFileContent?.value,
      resolved: comment.resolved || undefined,
      created: comment.createdTime,
      replies: comment.replies?.length ?? 0,
    };
    if (!filtering) {
      matched.push(entry);
    } else if (!location) {
      unknownLocation.push(entry);
    } else if (
      (!sheetName || titles.get(location.sheetId) === sheetName) &&
      (!grid ||
        (location.row >= (grid.startRowIndex ?? 0) &&
          location.row < (grid.endRowIndex ?? Infinity) &&
          location.col >= (grid.startColumnIndex ?? 0) &&
          location.col < (grid.endColumnIndex ?? Infinity)))
    ) {
      matched.push(entry);
    }
  }
  return {
    comments: matched,
    total: matched.length,
    ...(unknownLocation.length
      ? { unknownLocation, note: 'Google does not say which cell the unknownLocation comments are on, so they may or may not match the filter.' }
      : {}),
  };
}

// --- Sort, find and replace, merge ---

async function updateSpreadsheet(
  sheets: Sheets,
  spreadsheetId: string,
  request: sheets_v4.Schema$Request,
  action: string
): Promise<sheets_v4.Schema$Response> {
  try {
    const response = await sheets.spreadsheets.batchUpdate({ spreadsheetId, requestBody: { requests: [request] } });
    return response.data.replies?.[0] ?? {};
  } catch (error: any) {
    if (error.code === 404) {
      throw new UserError(`Spreadsheet not found (ID: ${spreadsheetId}). Check the ID.`);
    }
    if (error.code === 403) {
      throw new UserError(`Permission denied for spreadsheet (ID: ${spreadsheetId}). Ensure you have write access.`);
    }
    throw new UserError(`Failed to ${action}: ${error.message || 'Unknown error'}`);
  }
}

async function resolveGridRange(
  sheets: Sheets,
  spreadsheetId: string,
  range: string
): Promise<sheets_v4.Schema$GridRange> {
  const { sheetName, a1Range } = parseRange(range);
  return parseA1ToGridRange(a1Range, await resolveSheetId(sheets, spreadsheetId, sheetName));
}

/**
 * Sorts the rows of a range by one or more columns
 */
export async function sortRange(
  sheets: Sheets,
  spreadsheetId: string,
  range: string,
  sortBy: { column: string; descending?: boolean }[]
): Promise<void> {
  const gridRange = await resolveGridRange(sheets, spreadsheetId, range);
  const sortSpecs = sortBy.map(({ column, descending }) => {
    // The API counts from column A, not from the start of the range.
    const dimensionIndex = colLettersToIndex(column);
    if (dimensionIndex < (gridRange.startColumnIndex ?? 0) || dimensionIndex >= (gridRange.endColumnIndex ?? Infinity)) {
      throw new UserError(`Column ${column} is outside ${range}. Nothing was sorted.`);
    }
    return { dimensionIndex, sortOrder: descending ? 'DESCENDING' : 'ASCENDING' };
  });
  await updateSpreadsheet(sheets, spreadsheetId, { sortRange: { range: gridRange, sortSpecs } }, 'sort range');
}

/**
 * Finds and replaces text in a range, a sheet or the whole spreadsheet
 */
export async function findReplace(
  sheets: Sheets,
  spreadsheetId: string,
  options: {
    find: string;
    replacement: string;
    range?: string;
    sheetName?: string;
    allSheets?: boolean;
    matchCase?: boolean;
    matchEntireCell?: boolean;
    searchByRegex?: boolean;
    includeFormulas?: boolean;
  }
): Promise<sheets_v4.Schema$FindReplaceResponse> {
  const { range, sheetName, allSheets, ...search } = options;
  if ([range, sheetName, allSheets].filter(Boolean).length !== 1) {
    throw new UserError('Pass exactly one of range, sheetName or allSheets: true. Nothing was changed.');
  }
  const scope = range
    ? { range: await resolveGridRange(sheets, spreadsheetId, range) }
    : sheetName
      ? { sheetId: await resolveSheetId(sheets, spreadsheetId, sheetName) }
      : { allSheets: true };
  const reply = await updateSpreadsheet(sheets, spreadsheetId, { findReplace: { ...search, ...scope } }, 'find and replace');
  return reply.findReplace ?? {};
}

export type MergeType = 'MERGE_ALL' | 'MERGE_ROWS' | 'MERGE_COLUMNS';

/** Cells whose contents a merge would throw away: all but the first cell of each merged block. */
function cellsLostInMerge(
  values: unknown[][],
  gridRange: sheets_v4.Schema$GridRange,
  mergeType: MergeType
): string[] {
  const lost: string[] = [];
  values.forEach((row, rowOffset) => {
    row.forEach((value, columnOffset) => {
      const isKept =
        (mergeType === 'MERGE_ROWS' || rowOffset === 0) && (mergeType === 'MERGE_COLUMNS' || columnOffset === 0);
      if (isKept || value === '' || value == null) return;
      lost.push(rowColToA1((gridRange.startRowIndex ?? 0) + rowOffset, (gridRange.startColumnIndex ?? 0) + columnOffset));
    });
  });
  return lost;
}

/**
 * Merges cells, refusing first if that would throw values away
 * @returns The cells whose contents may have been discarded. When the first cell is empty Google
 * usually keeps the next value, but not if that cell holds an empty string, which reads the same.
 */
export async function mergeCells(
  sheets: Sheets,
  spreadsheetId: string,
  range: string,
  mergeType: MergeType,
  allowDataLoss: boolean
): Promise<string[]> {
  const gridRange = await resolveGridRange(sheets, spreadsheetId, range);
  let values: unknown[][];
  try {
    // Read the very range that gets merged, as formulas, so a formula that shows nothing still counts.
    const response = await sheets.spreadsheets.values.batchGetByDataFilter({
      spreadsheetId,
      requestBody: { dataFilters: [{ gridRange }], valueRenderOption: 'FORMULA' },
    });
    values = response.data.valueRanges?.[0]?.valueRange?.values ?? [];
  } catch (error: any) {
    throw new UserError(`Could not check ${range} for values that would be lost, so nothing was merged: ${error.message || 'Unknown error'}`);
  }
  const lost = cellsLostInMerge(values, gridRange, mergeType);
  if (lost.length > 0 && !allowDataLoss) {
    const shown = lost.slice(0, 10).join(', ') + (lost.length > 10 ? ` and ${lost.length - 10} more` : '');
    throw new UserError(
      `Merging ${range} could permanently discard the contents of ${lost.length} cell(s): ${shown}. Nothing was merged. Move them first, or pass allowDataLoss: true if the user agrees to lose them.`
    );
  }
  await updateSpreadsheet(sheets, spreadsheetId, { mergeCells: { range: gridRange, mergeType } }, 'merge cells');
  return lost;
}

/**
 * Splits every merged cell inside a range
 */
export async function unmergeCells(sheets: Sheets, spreadsheetId: string, range: string): Promise<void> {
  const gridRange = await resolveGridRange(sheets, spreadsheetId, range);
  await updateSpreadsheet(sheets, spreadsheetId, { unmergeCells: { range: gridRange } }, 'unmerge cells');
}

// --- Charts ---

/**
 * Picks the chart to use: the given one, or the only one in the spreadsheet
 */
export async function resolveChartId(sheets: Sheets, spreadsheetId: string, chartId?: number): Promise<number> {
  if (chartId !== undefined) return chartId;
  let found: sheets_v4.Schema$Sheet[];
  try {
    const response = await sheets.spreadsheets.get({
      spreadsheetId,
      fields: 'sheets(properties(title),charts(chartId,spec(title)))',
    });
    found = response.data.sheets ?? [];
  } catch (error: any) {
    if (error.code === 404) {
      throw new UserError(`Spreadsheet not found (ID: ${spreadsheetId}). Check the ID.`);
    }
    if (error.code === 403) {
      throw new UserError(`Permission denied for spreadsheet (ID: ${spreadsheetId}). Ensure you have read access.`);
    }
    throw new UserError(`Failed to list charts: ${error.message || 'Unknown error'}`);
  }
  const charts = found.flatMap((sheet) => (sheet.charts ?? []).map((chart) => ({ chart, sheet: sheet.properties?.title })));
  if (charts.length === 0) throw new UserError('This spreadsheet has no charts.');
  if (charts.length > 1) {
    const list = charts
      .map(({ chart, sheet }) => `- ${chart.chartId}: ${chart.spec?.title || '(no title)'} (sheet "${sheet}")`)
      .join('\n');
    throw new UserError(`This spreadsheet has ${charts.length} charts. Pass one as chartId:\n${list}`);
  }
  return charts[0].chart.chartId!;
}
