import path from 'path';
import { compareSheets } from './priceBookService';
import { createExcelFile } from './utilities';

const compareCadence = async () => {
  const oldFilePath = path.resolve(__dirname, `../../data/Old Cadence.xlsx`);
  const newFilePath = path.resolve(__dirname, `../../data/New Cadence.xlsx`);
  const changeSummaryPath = path.resolve(
    __dirname,
    `../../data/Cadence PriceBook Change Summary.xlsx`,
  );

  await createExcelFile(changeSummaryPath);

  // Only compare the Pricebook sheet
  await compareSheets(
    oldFilePath,
    newFilePath,
    changeSummaryPath,
    'Pricebook',
    'Product Number',
    2,
  );

  console.log('CADENCE COMPARISON COMPLETED');
  return changeSummaryPath;
};

export default compareCadence;
