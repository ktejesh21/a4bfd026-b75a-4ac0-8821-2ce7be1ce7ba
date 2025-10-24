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

  // Find header row by looking for the header marker
  let headerRowNumber = -1;
  for (let i = 1; i <= worksheet.rowCount; i++) {
    const row = worksheet.getRow(i);
    if (row.getCell(headerMarkerColumn).value === headerMarker) {
      headerRowNumber = i;
      break;
    }
  }
  if (headerRowNumber === -1) throw new Error('Excel could not be parsed: Header row is missing');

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
  const oldData = await readPricebook(oldFilePath, sheetName, headerMarker, headerMarkerColumn);
  const newData = await readPricebook(newFilePath, sheetName, headerMarker, headerMarkerColumn);

  const diffData = getDiffData(oldData, newData);

  await generateExcelFromDiff(diffData, changeSummaryPath, sheetName);
};

export { compareSheets };
