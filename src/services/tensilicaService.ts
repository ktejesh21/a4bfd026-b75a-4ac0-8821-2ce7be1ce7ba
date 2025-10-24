import path from 'path';
import { createExcelFile } from './utilities';
import { compareSheets } from './priceBookService';

const compareTensilica = async () => {
  const oldFilePath = path.resolve(__dirname, `../../data/Old Tensilica.xlsx`);
  const newFilePath = path.resolve(__dirname, `../../data/New Tensilica.xlsx`);
  const changeSummaryPath = path.resolve(
    __dirname,
    `../../data/Tensilica PriceBook Change Summary.xlsx`,
  );

  await createExcelFile(changeSummaryPath);

  // Compare Sheet 1: ChangeLog
  await compareSheets(oldFilePath, newFilePath, changeSummaryPath, 'ChangeLog', 'Date');

  // Compare Sheet 2: Import
  await compareSheets(oldFilePath, newFilePath, changeSummaryPath, 'Import', 'Product');

  // Compare Sheet 3: XtnsaLX7_USD_Product
  await compareSheets(
    oldFilePath,
    newFilePath,
    changeSummaryPath,
    'XtnsaLX7_USD_Product',
    'Product Number',
  );

  // Compare Sheet 4: Codecs_USD_Product
  await compareSheets(
    oldFilePath,
    newFilePath,
    changeSummaryPath,
    'Codecs_USD_Product',
    'Product Number',
  );

  // Compare Sheet 5: Other_USD_Product
  await compareSheets(
    oldFilePath,
    newFilePath,
    changeSummaryPath,
    'Other_USD_Product',
    'Product Number',
  );

  // Compare Sheet 6: Codec_Cheatsheet
  await compareSheets(oldFilePath, newFilePath, changeSummaryPath, 'Codec_Cheatsheet', null);

  // Compare Sheet 7: EOL Record
  await compareSheets(oldFilePath, newFilePath, changeSummaryPath, 'EOL Record', 'Product');

  console.info('TENSILICA COMPARISON COMPLETED');
  return changeSummaryPath;
};

export default compareTensilica;
