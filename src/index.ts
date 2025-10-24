import schedule from 'node-schedule';
// Modules
import connectDB from './database';
import runEmailParser from './mail/parser';

connectDB();

schedule.scheduleJob('*/3 * * * *', runEmailParser);
