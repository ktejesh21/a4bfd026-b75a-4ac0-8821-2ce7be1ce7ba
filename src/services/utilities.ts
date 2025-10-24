import ExcelJS from 'exceljs';
import { CellValue } from 'exceljs';

const sanitizeCellValue = (value: CellValue) => {
  if (value == undefined) return null;
  if (typeof value === 'string' || value instanceof String) value = value.trim();
  if (value instanceof Date)
    value = value.toLocaleString('en-US', { dateStyle: 'medium', timeZone: 'UTC' });

  return value.toString().trim();
};

const createExcelFile = async (filePath) => {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'David, Mitul';
  workbook.lastModifiedBy = 'David, Mitul';
  workbook.clearThemes();

  await workbook.xlsx.writeFile(filePath);
};

const getSheetNameByIndex = async (filePath: string, index: number) => {
  // Open Excel file and create sheet
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(filePath);
  workbook.clearThemes();
  return workbook.worksheets[index].name;
};

export { sanitizeCellValue, createExcelFile, getSheetNameByIndex };
