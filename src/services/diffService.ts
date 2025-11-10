const daff = require('daff');
import ExcelJS from 'exceljs';

const getDiffData = (oldData: any[][], newData: any[][]) => {
  const oldTable = new daff.TableView(oldData);
  const newTable = new daff.TableView(newData);

  const alignment = daff.compareTables(oldTable, newTable).align();

  const diffData: any = [];
  const diffTable = new daff.TableView(diffData);

  const flags = new daff.CompareFlags();
  flags.show_unchanged = true;
  flags.show_unchanged_columns = true;

  const highlighter = new daff.TableDiff(alignment, flags);
  highlighter.hilite(diffTable);

  return diffData;
};

const getHtmlDiffTable = (diffData: any) => {
  const diffTable = new daff.TableView(diffData);
  const diffRender = new daff.DiffRender();
  diffRender.render(diffTable);
  const htmlDiffTable: any = diffRender.html();

  return htmlDiffTable;
};

const fillRowBackground = (worksheet, rowNumber, rowLength, color) => {
  for (let i = 1; i <= rowLength; i++) {
    worksheet.getRow(rowNumber).getCell(i).fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: color },
    };
  }
};

const autoFitColumn = (worksheet, columnNumber, contentLength) => {
  const minLength = 10;
  const maxLength = Infinity;

  const currentColumnWidth = worksheet.getColumn(columnNumber).width || 0;

  let length;
  length = Math.max(currentColumnWidth, contentLength + 2, minLength);
  length = Math.min(length, maxLength);
  worksheet.getColumn(columnNumber).width = length;
};

const autoFitRow = (row, worksheet) => {
  row.forEach((value: any, index: number) => {
    if (value != null && value != undefined) {
      autoFitColumn(worksheet, index + 1, value.toString().length);
    }
  });
};

const generateExcelFromDiff = async (diffData: any, filePath: string, sheetName: string) => {
  // Open Excel file and create sheet
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(filePath);
  workbook.clearThemes();
  workbook.addWorksheet(sheetName);
  const worksheet = workbook.getWorksheet(sheetName) as ExcelJS.Worksheet;

  // Filter to only show header and added rows (ignore unchanged, removed, modified, reordered)
  diffData = diffData.filter((row) => {
    const firstCell = row[0];
    return firstCell === '@@' || firstCell === '+++'; // Only header and added rows
  });

  // Handle case where no changes were detected
  if (diffData.length === 1 && diffData[0][0] === '@@')
    diffData = [['@@'], ['No new rows added']];

  let headerRowLength;
  diffData.forEach((row: any) => {
    const firstCell = row[0];
    let changelogColor;
    let bold;

    if (firstCell === '@@') {
      row[0] = 'New Rows Added';
      bold = true;
      changelogColor = 'bfbfbf';
      headerRowLength = row.length;
    } else if (firstCell === '+++') {
      row[0] = 'Row Added';
      changelogColor = 'c6efce';
    }

    // Write row
    worksheet.addRow(row).commit();

    // Set row formatting
    if (bold) worksheet.getRow(worksheet.rowCount).font = { bold: true };
    if (changelogColor)
      fillRowBackground(worksheet, worksheet.rowCount, headerRowLength, changelogColor);

    // Auto-fit all columns in the row
    autoFitRow(row, worksheet);
  });

  await workbook.xlsx.writeFile(filePath);
  return filePath;
};

export { getDiffData, getHtmlDiffTable, generateExcelFromDiff };
