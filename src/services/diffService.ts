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

const fillCellBackground = (worksheet, rowNumber, columnNumber, color) => {
  worksheet.getRow(rowNumber).getCell(columnNumber).fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: color },
  };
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

const addModifiedRowDiff = (row, worksheet, changelogColor) => {
  const modifiedColumns = [1];

  row.forEach((cell: any, index: any) => {
    if ((typeof cell === 'string' || cell instanceof String) && cell.includes('->')) {
      const regex = /-+>/g;
      row[index] = cell.replace(regex, ' ---> ');
      modifiedColumns.push(index + 1);
    }
  });

  worksheet.addRow(row).commit();

  modifiedColumns.forEach((index: any) => {
    fillCellBackground(worksheet, worksheet.rowCount, index, changelogColor);
  });

  // Auto-fit all columns in the row
  autoFitRow(row, worksheet);
};

const generateExcelFromDiff = async (diffData: any, filePath: string, sheetName: string) => {
  // Open Excel file and create sheet
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(filePath);
  workbook.clearThemes();
  workbook.addWorksheet(sheetName);
  const worksheet = workbook.getWorksheet(sheetName) as ExcelJS.Worksheet;

  // Ignore unchanged rows and skipped rows
  diffData = diffData.filter((row) => row[0] && row[0] != '...');

  // Handle case where no changes were detected
  if (diffData.length === 1 && diffData[0][0] === '@@')
    diffData = [['@@'], ['No changes detected']];

  let headerRowLength;
  diffData.forEach((row: any) => {
    const firstCell = row[0];
    let changelogColor;
    let bold;

    if (firstCell === '@@') {
      row[0] = 'Change Summary';
      bold = true;
      changelogColor = 'bfbfbf';
      headerRowLength = row.length;
    } else if (firstCell === '+++') {
      row[0] = 'Row Added';
      changelogColor = 'c6efce';
    } else if (firstCell === '---') {
      row[0] = 'Row Removed';
      changelogColor = 'ffc7ce';
    } else if (firstCell === ':') {
      row[0] = 'Row Re-ordered';
      changelogColor = 'dce6f1';
    } else if (firstCell === '+') {
      row[0] = 'Row cells changed';
      changelogColor = 'ffcc99';
    } else if (/-+>/g.test(firstCell)) {
      row[0] = 'Row Modified';
      changelogColor = 'ffeb9c';
      addModifiedRowDiff(row, worksheet, changelogColor);
      return;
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
