// Runs on its own thread: turns the tables it is sent into the workbook file.
import { parentPort } from 'node:worker_threads';
import { SHEETS } from './schema.js';
import { writeWorkbook } from './sheets.js';

parentPort.on('message', async ({ id, file, tables }) => {
  try {
    await writeWorkbook(file, SHEETS, tables);
    parentPort.postMessage({ id });
  } catch (error) {
    parentPort.postMessage({ id, error: error.message });
  }
});
