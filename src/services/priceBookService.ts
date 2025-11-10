import path from 'path';
import ExcelJS from 'exceljs';
import { sanitizeCellValue } from './utilities';
import { generateExcelFromDiff, getDiffData } from './diffService';

const readPricebook = async (
  filePath: string,
  sheetName: string,
  headerMarker: string | null,
  headerMarkerColumn: number = 1,
) => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(filePath);
  workbook.clearThemes();
  const worksheet = workbook.getWorksheet(sheetName) as ExcelJS.Worksheet;

  console.log(`Reading sheet "${sheetName}" from file: ${path.parse(filePath).base}`);
  console.log(`Looking for header marker: "${headerMarker}"`);
  console.log(`Sheet has ${worksheet.rowCount} rows`);

  // Find header row by looking for the header marker in ANY column
  let headerRowNumber = -1;
  
  for (let i = 1; i <= worksheet.rowCount; i++) {
    const row = worksheet.getRow(i);
    // Search across all columns in this row
    for (let col = 1; col <= row.cellCount; col++) {
      const cellValue = row.getCell(col).value;
      if (cellValue === headerMarker) {
        headerRowNumber = i;
        console.log(`Found header marker at row ${i}, column ${col}`);
        break;
      }
    }
    if (headerRowNumber !== -1) break;
  }
  
  if (headerRowNumber === -1) {
    console.error(`ERROR: Could not find header marker "${headerMarker}" in any column of sheet "${sheetName}"`);
    throw new Error('Excel could not be parsed: Header row is missing');
  }

  // Extract headers
  const headerRow = worksheet.getRow(headerRowNumber);
  const headers: string[] = [];
  const headerRowLength = headerRow.cellCount;
  
  for (let i = 1; i <= headerRowLength; i++) {
    const headerValue = sanitizeCellValue(headerRow.getCell(i).value);
    headers.push(headerValue || '');
  }

  const data: any = [];
  data.push(headers); // First row is headers

  worksheet.eachRow((row, rowNumber) => {
    if (rowNumber <= headerRowNumber) return; // Skip header and rows before it

    const rowArray: any = [];
    for (let i = 1; i <= headerRowLength; i++) {
      rowArray.push(sanitizeCellValue(row.getCell(i).value));
    }
    data.push(rowArray);
  });

  const dimensions = [
    data.length,
    data.reduce(
      (accumulator: number, currentValue: any) => Math.min(accumulator, currentValue.length),
      Infinity,
    ),
  ];

  console.table({
    File: path.parse(filePath).base,
    Sheet: sheetName,
    Dimensions: `${dimensions[0]}x${dimensions[1]}`,
  });

  return { data, headers };
};

const compareSheets = async (
  oldFilePath: string,
  newFilePath: string,
  changeSummaryPath: string,
  sheetName: string,
  headerMarker: string | null,
  headerMarkerColumn: number = 1,
) => {
  const oldResult = await readPricebook(oldFilePath, sheetName, headerMarker, headerMarkerColumn);
  const newResult = await readPricebook(newFilePath, sheetName, headerMarker, headerMarkerColumn);

  // Align columns by header names
  const oldHeaders = oldResult.headers;
  const newHeaders = newResult.headers;
  
  // Create a union of all column names from both files
  const allColumns = [...new Set([...oldHeaders, ...newHeaders])];
  
  // Reindex old data to match the unified column order
  const oldData = [allColumns]; // Start with unified headers
  for (let i = 1; i < oldResult.data.length; i++) {
    const row = oldResult.data[i];
    const reindexedRow = allColumns.map(colName => {
      const oldIndex = oldHeaders.indexOf(colName);
      return oldIndex >= 0 ? row[oldIndex] : '';
    });
    oldData.push(reindexedRow);
  }
  
  // Reindex new data to match the unified column order
  const newData = [allColumns]; // Start with unified headers
  for (let i = 1; i < newResult.data.length; i++) {
    const row = newResult.data[i];
    const reindexedRow = allColumns.map(colName => {
      const newIndex = newHeaders.indexOf(colName);
      return newIndex >= 0 ? row[newIndex] : '';
    });
    newData.push(reindexedRow);
  }

  const diffData = getDiffData(oldData, newData);

  await generateExcelFromDiff(diffData, changeSummaryPath, sheetName);
};

export { compareSheets };
