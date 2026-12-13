const CONFIG = {
  SOURCE_FOLDER_ID: '1L5jy5EOCNj3tVlmqoW144RG8O69nCLOl',
  ARCHIVE_FOLDER_ID: '1DA424aWT18WHa60s-GDZiMppCANaSa2V',
  SHEET_NAME: 'mfrdata',
  CSV_DELIMITER: ';',
  TICKER_COL_INDEX: 0, // 0-based: 0 = Column A
  DATE_COLUMN_HEADER: 'SourceDate',
  PROCESSED_IDS_KEY: 'PROCESSED_CSV_FILE_IDS',
};


function importLatestCsvs() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    throw new Error('Another import is currently running.');
  }

  try {
    console.log(`Starting importLatestCsvs | SOURCE=${CONFIG.SOURCE_FOLDER_ID} | ARCHIVE=${CONFIG.ARCHIVE_FOLDER_ID}`);

    const sourceFolderId = extractFolderId_(CONFIG.SOURCE_FOLDER_ID);
    const archiveFolderId = extractFolderId_(CONFIG.ARCHIVE_FOLDER_ID);
    console.log(`Resolved IDs | source=${sourceFolderId} | archive=${archiveFolderId}`);

    const sourceFolder = DriveApp.getFolderById(sourceFolderId);
    const archiveFolder = DriveApp.getFolderById(archiveFolderId);
    console.log(`Opened folders | source="${sourceFolder.getName()}" | archive="${archiveFolder.getName()}"`);

    const props = PropertiesService.getScriptProperties();
    const seenIds = new Set(JSON.parse(props.getProperty(CONFIG.PROCESSED_IDS_KEY) || '[]'));
    console.log(`Loaded ${seenIds.size} previously processed file ID(s) from ScriptProperties.`);

    const csvFiles = collectCsvFiles_(sourceFolder, seenIds);
    console.log(`Queued ${csvFiles.length} CSV file(s) for import.`);
    if (csvFiles.length === 0) {
      console.log('Nothing to import. Check skipped file messages above.');
      return;
    }

    csvFiles.sort((a, b) => a.fileDate.localeCompare(b.fileDate));
    console.log(`Processing order: ${csvFiles.map(f => `${f.name} (${f.fileDate})`).join(', ')}`);

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(CONFIG.SHEET_NAME) || ss.insertSheet(CONFIG.SHEET_NAME);
    console.log(`Target sheet: "${sheet.getName()}" (lastRow=${sheet.getLastRow()}, lastCol=${sheet.getLastColumn()})`);

    const existing = sheet.getDataRange().getValues();
    let header = existing.length > 0 && existing[0].some(c => String(c).trim() !== '')
      ? existing[0].map(String)
      : [];
    const byTicker = new Map();

    if (header.length > 0) {
      let dateColIdx = header.indexOf(CONFIG.DATE_COLUMN_HEADER);
      if (dateColIdx === -1) {
        dateColIdx = header.length;
        header.push(CONFIG.DATE_COLUMN_HEADER);
      }

      for (let i = 1; i < existing.length; i++) {
        const row = existing[i].slice();
        while (row.length < header.length) row.push('');
        const ticker = normalizeTicker_(row[CONFIG.TICKER_COL_INDEX]);
        if (!ticker) continue;

        const rowDate = normalizeDateString_(row[dateColIdx]);
        upsertTicker_(byTicker, ticker, rowDate, row, 'existing-sheet');
      }
      console.log(`Loaded ${byTicker.size} existing ticker(s) from sheet.`);
    }

    for (const entry of csvFiles) {
      const content = entry.file.getBlob().getDataAsString('UTF-8').replace(/^\uFEFF/, '');
      const parsed = Utilities.parseCsv(content, CONFIG.CSV_DELIMITER)
        .filter(r => r.some(cell => String(cell).trim() !== ''));
      console.log(
        `File "${entry.name}": parsed ${parsed.length} non-empty row(s) using delimiter "${CONFIG.CSV_DELIMITER}" (${parsed[0]?.length || 0} col(s) in header).`
      );

      if (parsed.length < 2) {
        console.log(`File "${entry.name}" has fewer than 2 rows; archiving without data import.`);
        markProcessed_(entry.file, archiveFolder, seenIds);
        continue;
      }

      if (header.length === 0) {
        header = parsed[0].map(String);
        header.push(CONFIG.DATE_COLUMN_HEADER);
        console.log(`Initialized header (${header.length} cols): ${JSON.stringify(header)}`);
      }

      let fileUpdates = 0;
      let fileSkippedOlder = 0;

      for (let i = 1; i < parsed.length; i++) {
        const row = parsed[i].slice();
        const ticker = normalizeTicker_(row[CONFIG.TICKER_COL_INDEX]);
        if (!ticker) {
          console.log(`  Row ${i + 1} skipped: empty ticker at col index ${CONFIG.TICKER_COL_INDEX}. Raw row=${JSON.stringify(row)}`);
          continue;
        }

        const baseLen = header.length - 1;
        while (row.length < baseLen) row.push('');
        const fullRow = row.slice(0, baseLen).concat([entry.fileDate]);

        const updated = upsertTicker_(byTicker, ticker, entry.fileDate, fullRow, entry.name);
        if (updated) {
          fileUpdates++;
        } else {
          fileSkippedOlder++;
        }
      }

      console.log(`File "${entry.name}" summary: updated/inserted=${fileUpdates}, skippedOlder=${fileSkippedOlder}`);
      markProcessed_(entry.file, archiveFolder, seenIds);
    }

    const outputRows = [header];
    const sortedTickers = Array.from(byTicker.keys()).sort();
    for (const ticker of sortedTickers) {
      outputRows.push(byTicker.get(ticker).row);
    }

    sheet.clearContents();
    sheet.getRange(1, 1, outputRows.length, header.length).setValues(outputRows);
    props.setProperty(CONFIG.PROCESSED_IDS_KEY, JSON.stringify(Array.from(seenIds).slice(-500)));

    console.log(`Wrote ${sortedTickers.length} ticker row(s) + 1 header row to "${sheet.getName()}".`);
  } catch (err) {
    console.error(`importLatestCsvs failed: ${err.message}\n${err.stack}`);
    throw err;
  } finally {
    lock.releaseLock();
  }
}

function collectCsvFiles_(folder, seenIds) {
  const results = [];
  const files = folder.getFiles();
  let totalSeenInFolder = 0;

  while (files.hasNext()) {
    totalSeenInFolder++;
    const file = files.next();
    const id = file.getId();
    const name = file.getName();
    const mime = file.getMimeType();
    const isCsv = name.toLowerCase().endsWith('.csv') || mime === MimeType.CSV;

    if (!isCsv) {
      console.log(`SKIP "${name}" (id=${id}): not CSV (mimeType=${mime})`);
      continue;
    }
    if (seenIds.has(id)) {
      console.log(`SKIP "${name}" (id=${id}): already in PROCESSED_IDS_KEY`);
      continue;
    }

    const fileDate = extractDateFromFilename_(name);
    if (!fileDate) {
      console.log(`SKIP "${name}" (id=${id}): no recognizable date in filename`);
      continue;
    }

    console.log(`QUEUE "${name}" (id=${id}, mimeType=${mime}, extractedDate=${fileDate})`);
    results.push({ file, name, fileDate });
  }

  console.log(`Scanned ${totalSeenInFolder} total file(s) directly inside "${folder.getName()}".`);
  return results;
}

function upsertTicker_(map, ticker, dateStr, row, sourceLabel) {
  const current = map.get(ticker);
  if (!current || dateStr >= current.dateStr) {
    map.set(ticker, { dateStr, row });
    return true;
  }
  console.log(`  KEEP existing ${ticker} (${current.dateStr}) over ${sourceLabel} (${dateStr})`);
  return false;
}

function markProcessed_(file, archiveFolder, seenIds) {
  file.moveTo(archiveFolder);
  seenIds.add(file.getId());
  console.log(`Moved "${file.getName()}" (id=${file.getId()}) to "${archiveFolder.getName()}".`);
}

function extractFolderId_(input) {
  const value = String(input || '').trim();
  const match = value.match(/\/folders\/([a-zA-Z0-9_-]+)/);
  return match ? match[1] : value;
}

function extractDateFromFilename_(filename) {
  let m = filename.match(/(20\d{2})[-_](\d{2})[-_](\d{2})/);
  if (m) return `${m[1]}-${m[2]}-${m[3]}`;

  m = filename.match(/(20\d{2})(\d{2})(\d{2})/);
  if (m) return `${m[1]}-${m[2]}-${m[3]}`;

  m = filename.match(/(\d{2})[-_](\d{2})[-_](20\d{2})/);
  if (m) return `${m[3]}-${m[1]}-${m[2]}`;

  return null;
}

function normalizeDateString_(val) {
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(val || '').trim();
}

function normalizeTicker_(val) {
  return String(val || '').trim().toUpperCase();
}

function clearProcessedLog() {
  PropertiesService.getScriptProperties().deleteProperty(CONFIG.PROCESSED_IDS_KEY);
  console.log(`Cleared ScriptProperties key "${CONFIG.PROCESSED_IDS_KEY}".`);
}
