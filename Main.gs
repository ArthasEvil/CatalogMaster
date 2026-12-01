const CONFIG = loadPortfolioConfig_();

const BLACKLIST_SET = new Set(CONFIG.BLACKLIST);

const FORBIDDEN_RE = CONFIG.FORBIDDEN_PATTERN ? new RegExp(CONFIG.FORBIDDEN_PATTERN, 'i') : /(?!) /;
const SUPPLIER_FOUR_ID = CONFIG.SUPPLIER_FOUR_ID;

const STATE_KEYS = [
  "status", "prepStage", "prepTries", "sourceIndex", "sourceRow", "headers",
  "currentSheetId", "currentSheetRows", "outputFileIds", "outputFileNames", "totalRows",
  "skippedRowsBlacklist", "skippedRowsOutOfStock", "skippedRowsEmpty",
  "supplierCounts", "startedAt", "stockStatus", "sourceRowCounts",
  "finalizeStage", "finalizePlanId", "finalizeTargetId",
  "finalizeReadOffset", "finalizeWriteOffset",
];

const LEGACY_KEYS = ["inStockOnly", "supplierSkuSuffixes", "fileIndex", "badRowsLog", "stockSnapshotId"];

function startExport() {
  return withExportLock_(function () {
    const props = PropertiesService.getScriptProperties();
    const status = props.getProperty('status');
    const active = ['running', 'preparing', 'retrySourceChange'].indexOf(status) !== -1;
    const age = Date.now() - Date.parse(props.getProperty('startedAt') || '');
    const hasTrigger = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'continueExport_');

    if (active && hasTrigger && age < CONFIG.MAX_ALIVE_MIN * 60 * 1000) {
      console.log('Попередній експорт ще працює (status=' + status + '), пропускаємо старт');
      return;
    }
    if (active) console.warn('Попередній запуск завис (status=' + status + ', тригера немає або надто старий) — стартуємо заново');

    props.deleteProperty('sourceChangeRetries');
    startExportUnlocked_();
  });
}

function restartExport() {
  return withExportLock_(function () {
    PropertiesService.getScriptProperties().deleteProperty('sourceChangeRetries');
    startExportUnlocked_();
  });
}

function continueExport_() {
  return withExportLock_(function () {
    const props = PropertiesService.getScriptProperties();
    const status = props.getProperty('status');

    if (status === 'retrySourceChange') return startExportUnlocked_();

    if (status === 'preparing') {
      const tries = Number(props.getProperty('prepTries') || 0);
      if (tries >= 3) {
        failRun_(props, 'Підготовка експорту (етап ' + props.getProperty('prepStage') + ') не вклалась у ліміт часу 3 рази поспіль', props.getProperty('currentSheetId'));
        return;
      }
      props.setProperty('prepTries', String(tries + 1));
      setResumeTrigger_(CONFIG.SAFETY_TRIGGER_MIN);
      return prepareExportUnlocked_(Date.now());
    }

    return continueExportUnlocked_();
  });
}

function withExportLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) { console.log('Export already running'); return; }
  try { return fn(); } finally { lock.releaseLock(); }
}

function installHourlyExport() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'startExport') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('startExport').timeBased().everyHours(1).create();
  console.log('Hourly export trigger installed.');
}

function inventoryHealth() {
  const props = PropertiesService.getScriptProperties();
  console.log(JSON.stringify({
    status: props.getProperty('status'), startedAt: props.getProperty('startedAt'),
    totalRows: props.getProperty('totalRows'), finalizeStage: props.getProperty('finalizeStage'),
    triggers: ScriptApp.getProjectTriggers().map(t => ({ handler: t.getHandlerFunction(), event: String(t.getEventType()) })),
  }));
}

function startExportUnlocked_() {
  const t0 = Date.now();
  if (CONFIG.SPREADSHEET_IDS.length !== CONFIG.SUPPLIER_NAMES.length) {
    throw new Error("Кількість таблиць і назв постачальників має збігатися");
  }
  const props = PropertiesService.getScriptProperties();
  clearResumeTriggers_();
  setResumeTrigger_(CONFIG.SAFETY_TRIGGER_MIN);
  cleanupTempSheets_();

  let headers;
  try {
    const firstSS = openWithRetry_(CONFIG.SPREADSHEET_IDS[0]);
    const firstSheet = firstSS.getSheetByName("Лист1");
    headers = firstSheet.getRange(1, 1, 1, firstSheet.getLastColumn()).getValues()[0];
  } catch (e) {
    failRun_(props, "Не вдалося прочитати заголовки з першої таблиці: " + e.message, "");
    return;
  }

  STATE_KEYS.concat(LEGACY_KEYS).forEach(k => props.deleteProperty(k));

  const sourceCounts = CONFIG.SPREADSHEET_IDS.map(id => openWithRetry_(id).getSheetByName('Лист1').getLastRow());
  const rebuildingIndex = sourceCounts.findIndex(n => n < 2);
  if (rebuildingIndex !== -1) { retryChangedSource_(props, CONFIG.SUPPLIER_NAMES[rebuildingIndex], ''); return; }

  props.setProperties({
    status: "preparing",
    prepStage: "registry",
    prepTries: "0",
    sourceIndex: "0",
    sourceRow: "1",
    headers: JSON.stringify(headers),
    currentSheetId: "",
    currentSheetRows: "0",
    outputFileIds: JSON.stringify([]),
    outputFileNames: JSON.stringify([]),
    totalRows: "0",
    skippedRowsBlacklist: "0",
    skippedRowsOutOfStock: "0",
    skippedRowsEmpty: "0",
    supplierCounts: JSON.stringify(new Array(CONFIG.SPREADSHEET_IDS.length).fill(0)),
    sourceRowCounts: JSON.stringify(sourceCounts),
    startedAt: new Date().toISOString(),
  });
  console.log('Init готово за ' + Math.round((Date.now() - t0) / 1000) + ' с');

  prepareExportUnlocked_(t0);
}

function prepareExportUnlocked_(t0) {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('status') !== 'preparing') return;

  const s = Date.now();
  refreshPromIdentityRegistry_();
  console.log('Етап registry: ' + Math.round((Date.now() - s) / 1000) + ' с');
  props.setProperties({ status: 'running', prepStage: 'done', prepTries: '0' });
  if (Date.now() - t0 > CONFIG.PREP_LOOP_START_LIMIT_SEC * 1000) {
    setResumeTrigger_(CONFIG.PREP_DELAY_MIN);
    return;
  }
  continueExportUnlocked_(t0);
}

function continueExportUnlocked_(executionStartedAt) {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty("status") !== "running") return;
  setResumeTrigger_(CONFIG.SAFETY_TRIGGER_MIN);

  if (props.getProperty("finalizeStage")) return continueFinalization_(props);

  const runStart = executionStartedAt || Date.now();
  const maxMs = (CONFIG.MAX_RUN_SECONDS - 10) * 1000;

  let sourceIndex = parseInt(props.getProperty("sourceIndex"));
  let sourceRow = parseInt(props.getProperty("sourceRow"));
  const headers = JSON.parse(props.getProperty("headers"));
  let currentSheetId = props.getProperty("currentSheetId");
  let currentSheetRows = parseInt(props.getProperty("currentSheetRows"));
  const outputFileIds = JSON.parse(props.getProperty("outputFileIds"));
  const outputFileNames = JSON.parse(props.getProperty("outputFileNames"));
  let totalRows = parseInt(props.getProperty("totalRows"));

  let skippedRowsBlacklist = parseInt(props.getProperty("skippedRowsBlacklist") || "0");
  let skippedRowsOutOfStock = parseInt(props.getProperty("skippedRowsOutOfStock") || "0");
  let skippedRowsEmpty = parseInt(props.getProperty("skippedRowsEmpty") || "0");

  let supplierCounts = JSON.parse(props.getProperty("supplierCounts") || "[]");
  if (supplierCounts.length === 0) supplierCounts = new Array(CONFIG.SPREADSHEET_IDS.length).fill(0);

  let skuColIdx = headers.indexOf("Код_товару");
  if (skuColIdx === -1) skuColIdx = headers.indexOf("Артикул");
  if (skuColIdx === -1) skuColIdx = headers.indexOf("Код");

  const priceColIdx = headers.indexOf("Ціна");
  const discountColIdx = headers.indexOf("Знижка");
  const descColIdxs = ["Опис", "Опис_укр"].map(h => headers.indexOf(h)).filter(i => i >= 0);

  if (!currentSheetId) {
    currentSheetId = createTempSheet_(headers);
    currentSheetRows = 0;
  }

  const persist = () => saveState_(props, {
    sourceIndex, sourceRow, currentSheetId, currentSheetRows, totalRows,
    skippedRowsBlacklist, skippedRowsOutOfStock, skippedRowsEmpty, supplierCounts,
  });
  persist();

  const expectedRows = JSON.parse(props.getProperty('sourceRowCounts') || '[]');
  const identityRules = supplierIdentityRules_();

  let srcCache = null;
  let workCache = null;
  let supplierOneGate = null;

  while (sourceIndex < CONFIG.SPREADSHEET_IDS.length) {
    if (Date.now() - runStart > maxMs) {
      persist();
      setResumeTrigger_();
      return;
    }

    const name = CONFIG.SUPPLIER_NAMES[sourceIndex] || ("Постачальник " + (sourceIndex + 1));
    const isSupplierSeven = name === "SupplierSeven";
    if (isSupplierSeven && (priceColIdx < 0 || discountColIdx < 0)) {
      failRun_(props, "SupplierSeven: не знайдено колонки ціни або знижки", currentSheetId);
      return;
    }

    if (!srcCache || srcCache.index !== sourceIndex) {
      try {
        const ss = openWithRetry_(CONFIG.SPREADSHEET_IDS[sourceIndex]);
        const sh = ss.getSheetByName("Лист1");
        srcCache = { index: sourceIndex, sheet: sh, lastRow: sh.getLastRow(), lastCol: sh.getLastColumn() };
      } catch (e) {
        failRun_(props, "Не вдалося відкрити таблицю " + name + ": " + e.message, currentSheetId);
        return;
      }
      if (expectedRows[sourceIndex] !== srcCache.lastRow) {
        retryChangedSource_(props, name, currentSheetId); return;
      }
      if (srcCache.lastRow < 2) {
        failRun_(props, "Таблиця " + name + " порожня (можливо, зараз перебудовується).", currentSheetId);
        return;
      }
    }
    const sourceSheet = srcCache.sheet;
    const lastRow = srcCache.lastRow;
    const lastCol = srcCache.lastCol;

    if (sourceRow >= lastRow) {
      sourceIndex++; sourceRow = 1; continue;
    }

    const rowsToRead = Math.min(CONFIG.BATCH_SIZE, lastRow - sourceRow);
    const rawData = sourceSheet.getRange(sourceRow + 1, 1, rowsToRead, lastCol).getValues();
    if (name === "Постачальник 1") {
      if (!supplierOneGate) supplierOneGate = loadSupplierOneExportGate_();
      rawData.forEach(row => applySupplierOneExportGate_(row, supplierOneGate));
    }

    const identityRows = rawData.map(row => normalizeSupplierIds_(name, row[0], identityRules));
    const identitiesChanged = rawData.some((row, index) =>
      String(row[24] ?? '') !== identityRows[index][0] || String(row[25] ?? '') !== identityRows[index][1]);
    if (identitiesChanged && name !== 'Постачальник 1') sourceSheet.getRange(sourceRow + 1, 25, rowsToRead, 2).setNumberFormat('@').setValues(identityRows);
    rawData.forEach((row, index) => { [row[24], row[25]] = identityRows[index]; });

    const missingIdentities = [];
    rawData.forEach(row => {
      const externalId = String(row[25] || '');
      if (!externalId || identityRules.byExternal.has(externalId)) return;
      const sku = supplierPromSku_(name, row[0], externalId);
      const mappingRow = Array(identityRules.width).fill('');
      mappingRow[identityRules.externalColumn] = externalId;
      mappingRow[identityRules.skuColumn] = sku;
      missingIdentities.push(mappingRow);
      identityRules.byExternal.set(externalId, { promId: '', externalId, sku });
    });
    if (missingIdentities.length) {
      const mappingSheet = SpreadsheetApp.openById(CONFIG.PROM_MAPPING_SHEET_ID).getSheetByName('SecondFeedData');
      const firstRow = mappingSheet.getLastRow() + 1;
      const needed = firstRow + missingIdentities.length - 1 - mappingSheet.getMaxRows();
      if (needed > 0) mappingSheet.insertRowsAfter(mappingSheet.getMaxRows(), needed);
      mappingSheet.getRange(firstRow, 1, missingIdentities.length, identityRules.width).setNumberFormat('@').setValues(missingIdentities);
    }

    const batch = [];
    rawData.forEach(srcRow => {
      const row = srcRow.slice();

      if (sourceIndex === 0 && (row[11] === '' || row[11] === null || row[11] === undefined)) row[11] = 1;

      if (!String(row[0] ?? '').trim()) { skippedRowsEmpty++; return; }

      if (isSupplierSeven) {

        if (!String(row[14] ?? "").trim()) return;
        const price = Number(String(row[priceColIdx] ?? "").trim().replace(",", "."));
        const discount = Number(String(row[discountColIdx] ?? "").trim().replace(",", "."));
        const finalPrice = price - discount;
        if (!Number.isFinite(finalPrice) || discount < 0 || finalPrice <= 0 ||
            finalPrice > CONFIG.SUPPLIER_SEVEN_MAX_FINAL_PRICE_UAH) return;
      }

      const forbiddenText = [row[1], row[2], row[3], row[4], row[18]].map(v => String(v || '').toLowerCase()).join(' ');
      if (FORBIDDEN_RE.test(forbiddenText)) { skippedRowsBlacklist++; return; }

      if (CONFIG.SPREADSHEET_IDS[sourceIndex] === SUPPLIER_FOUR_ID && priceColIdx !== -1) {
        const price = Number(String(row[priceColIdx] ?? "").trim().replace(",", "."));
        if (!Number.isFinite(price) || price <= 0) return;
        row[priceColIdx] = Math.round(price);
      }

      if (skuColIdx !== -1) {
        const codeStr = String(row[skuColIdx] ?? '').trim();
        if (BLACKLIST_SET.has(codeStr)) { skippedRowsBlacklist++; return; }

        if (/gmt[+-]\d/i.test(codeStr) || /\/регулируемый-\d+$/.test(codeStr)) return;
      }

      const availability = String(row[15] ?? '').trim();
      const isSupplierSevenPreorder = isSupplierSeven && /^(3|21|!)$/.test(availability);
      if (name !== "Постачальник 1" && availability !== "+" && !isSupplierSevenPreorder) { skippedRowsOutOfStock++; return; }

      const aligned = Array(headers.length).fill("");
      for (let c = 0; c < Math.min(row.length, headers.length); c++) aligned[c] = row[c];

      if (isSupplierSeven) {
        const notes = String(aligned[32] || '').split(',').map(note => note.trim());
        aligned[32] = notes.filter(note => note && note !== 'Під замовлення: 1–3 робочі дні' &&
          note !== 'Під замовлення: 2–3 тижні').join(', ');
        if (isSupplierSevenPreorder) {
          aligned[15] = '+';
          aligned[16] = '';
          aligned[21] = '';
          aligned[37] = 'Постачальник 1–3 дні';
        }
      }

      [aligned[24], aligned[25]] = normalizeSupplierIds_(name, aligned[0], identityRules);
      aligned[0] = supplierPromSku_(name, aligned[0], aligned[25]);
      descColIdxs.forEach(c => { aligned[c] = trimDescription_(aligned[c]); });

      if (!/https?:\/\/[^\s,]+/i.test(String(row[14] || ''))) return;

      batch.push(aligned);
      supplierCounts[sourceIndex] = (supplierCounts[sourceIndex] || 0) + 1;
    });

    if (batch.length > 0) {
      const nextRows = currentSheetRows + batch.length;
      if (!workCache || workCache.id !== currentSheetId) {
        workCache = { id: currentSheetId, sheet: SpreadsheetApp.openById(currentSheetId).getSheets()[0] };
      }
      const workSheet = workCache.sheet;
      try {
        ensureExportCapacity_(workSheet, nextRows, headers.length);
      } catch (error) {
        failRun_(props, error.message, currentSheetId);
        return;
      }
      workSheet.getRange(currentSheetRows + 2, 1, batch.length, headers.length).setValues(batch);
      currentSheetRows += batch.length;
      totalRows += batch.length;
    }
    sourceRow += rowsToRead;
    persist();
    Logger.log("Табл " + (sourceIndex + 1) + " | Рядок " + sourceRow + " | Разом " + totalRows);
  }

  persist();
  props.setProperty('finalizeStage', 'plan');
  setResumeTrigger_(CONFIG.PREP_DELAY_MIN);
}

function finalizeExport_({ props, currentSheetRows, totalRows, supplierCounts, currentSheetId, headers, outputFileIds, outputFileNames, skippedRowsBlacklist, skippedRowsOutOfStock, skippedRowsEmpty, identityRules }) {
  if (props.getProperty('finalizeStage') === 'plan') {
    return prepareFinalizationPlan_(props, currentSheetId, currentSheetRows, headers,
      supplierCounts, identityRules);
  }

  if (currentSheetRows === 0) {
    failRun_(props, "Фінальний файл порожній. Нічого не опубліковано.", currentSheetId);
    return;
  }
  const problem = CONFIG.SANITY_CHECK ? sanityCheck_(props, totalRows, supplierCounts) : "";
  if (problem) {
    failRun_(props, problem, currentSheetId);
    return;
  }

  const idColumns = [
    ['Prom ID', headers.indexOf('Унікальний_ідентифікатор') + 1],
    ['зовнішній ID', headers.indexOf('Ідентифікатор_товару') + 1],
  ];
  if (idColumns.some(([, column]) => !column)) {
    failRun_(props, 'Не знайдено колонки ідентифікаторів товару. Файл не опубліковано.', currentSheetId);
    return;
  }
  const tv = Date.now();
  const exportSheet = SpreadsheetApp.openById(currentSheetId).getSheets()[0];

  const skuCol = exportSheet.getRange(2, 1, currentSheetRows, 1).getValues().map(r => String(r[0] ?? '').trim());
  const promCol = exportSheet.getRange(2, idColumns[0][1], currentSheetRows, 1).getValues().map(r => String(r[0] ?? '').trim());
  const extCol = exportSheet.getRange(2, idColumns[1][1], currentSheetRows, 1).getValues().map(r => String(r[0] ?? '').trim());
  console.log('Verify: колонки прочитано за ' + Math.round((Date.now() - tv) / 1000) + ' с');

  const dupCheck = [['Prom ID', promCol], ['зовнішній ID', extCol]];
  for (const [label, values] of dupCheck) {
    const firstRowById = new Map();
    for (let i = 0; i < values.length; i++) {
      const id = values[i];
      if (!id) continue;
      const firstRow = firstRowById.get(id);
      if (firstRow) {
        const describe = row => row + ' [SKU ' + skuCol[row - 2] + ', зовнішній ID ' + extCol[row - 2] + ']';
        failRun_(props, 'Повтор ' + label + ' ' + id + ' у рядках ' + describe(firstRow) +
          ' і ' + describe(i + 2) + '. Файл не опубліковано.', currentSheetId);
        return;
      }
      firstRowById.set(id, i + 2);
    }
  }
  try {
    verifyExportOwners_(skuCol, promCol, extCol, supplierCounts, identityRules);
  } catch (error) {
    failRun_(props, 'Перевірка власника Prom ID: ' + error.message, currentSheetId);
    return;
  }
  console.log('Verify: готово за ' + Math.round((Date.now() - tv) / 1000) + ' с');

  props.setProperty('finalizeStage', 'publish');
  setResumeTrigger_(CONFIG.PREP_DELAY_MIN);
}

function prepareFinalizationPlan_(props, sourceId, rowCount, headers, counts, rules) {
  if (!rowCount) return failRun_(props, 'Фінальний файл порожній.', sourceId);
  const t0 = Date.now();
  const source = SpreadsheetApp.openById(sourceId).getSheets()[0];
  const width = headers.length;

  const colSku = source.getRange(2, 1, rowCount, 1).getValues();
  const colUid = source.getRange(2, 25, rowCount, 1).getValues();
  const colExt = source.getRange(2, 26, rowCount, 1).getValues();
  const sparseRows = new Array(rowCount);
  for (let i = 0; i < rowCount; i++) {
    const r = [];
    r[0] = colSku[i][0]; r[24] = colUid[i][0]; r[25] = colExt[i][0];
    sparseRows[i] = r;
  }
  console.log('Plan: колонки прочитано за ' + Math.round((Date.now() - t0) / 1000) + ' с');

  const loadFullRows = indices => {
    if (indices.length > CONFIG.ISSUE_FULL_READ_THRESHOLD) {
      const all = source.getRange(2, 1, rowCount, width).getValues();
      indices.forEach(i => { sparseRows[i] = all[i]; });
      return;
    }
    indices.forEach(i => { sparseRows[i] = source.getRange(i + 2, 1, 1, width).getValues()[0]; });
  };

  const prepared = partitionExportIssues_(sparseRows, counts, rules, CONFIG.SPREADSHEET_IDS, loadFullRows);
  console.log('Plan: розбір дублів за ' + Math.round((Date.now() - t0) / 1000) + ' с, проблем: ' + prepared.issues.length);
  props.deleteProperty('lastExportIssueSummary');
  const journalUrl = recordExportIssues_(props, prepared);
  if (prepared.quarantined > Math.min(100, Math.max(1, Math.floor(rowCount * 0.01)))) {
    return failRun_(props, 'Масовий конфлікт ідентифікаторів; журнал: ' + journalUrl, sourceId);
  }
  const cleanCount = prepared.rows.length;
  const problem = CONFIG.SANITY_CHECK ? sanityCheck_(props, cleanCount, prepared.counts) : '';
  if (!cleanCount || problem) return failRun_(props, problem || 'Фінальний файл порожній.', sourceId);
  if (!prepared.removed) {
    props.setProperty('finalizeStage', 'verify');
    setResumeTrigger_(CONFIG.PREP_DELAY_MIN);
    return;
  }
  const excludedRows = [];
  prepared.issues.forEach(issue => issue.excludedRows.forEach(row => excludedRows.push(row)));
  const plan = {
    run: props.getProperty('startedAt'), sourceId, sourceRows: rowCount,
    width: headers.length, cleanRows: cleanCount, counts: prepared.counts, excludedRows,
  };
  validateFinalizationPlan_(plan);
  const planFile = getOrCreateFolder_().createFile('_prom_finalize_plan_' + Date.now() + '.json',
    JSON.stringify(plan), 'application/json');
  const targetId = createTempSheet_(headers);

  props.setProperties({ finalizeStage: 'copy', finalizePlanId: planFile.getId(),
    finalizeTargetId: targetId, finalizeReadOffset: '0', finalizeWriteOffset: '0' });
  setResumeTrigger_(CONFIG.PREP_DELAY_MIN);
}

function validateFinalizationPlan_(plan) {
  if (!Number.isInteger(plan.sourceRows) || plan.sourceRows < 1 ||
      !Number.isInteger(plan.cleanRows) || plan.cleanRows < 1 ||
      !Number.isInteger(plan.width) || plan.width < 26 || !Array.isArray(plan.excludedRows) ||
      !Array.isArray(plan.counts) || plan.counts.length !== CONFIG.SPREADSHEET_IDS.length ||
      plan.counts.some(n => !Number.isInteger(n) || n < 0)) throw new Error('Invalid finalization plan');
  const rejected = new Set(plan.excludedRows);
  if (rejected.size !== plan.excludedRows.length ||
      plan.excludedRows.some(n => !Number.isInteger(n) || n < 2 || n > plan.sourceRows + 1) ||
      plan.sourceRows - rejected.size !== plan.cleanRows ||
      plan.counts.reduce((a, b) => a + b, 0) !== plan.cleanRows) {
    throw new Error('Finalization plan row counts do not match');
  }
  return rejected;
}

function continueFinalization_(props) {
  const stage = props.getProperty('finalizeStage');
  console.log('Finalize stage: ' + stage);
  if (stage === 'copy') return copyFinalizationRows_(props);
  if (stage === 'publish') return publishFinalizedExport_(props);
  if (stage !== 'plan' && stage !== 'verify') throw new Error('Unknown finalization stage: ' + stage);
  return finalizeExport_({
    props, currentSheetRows: Number(props.getProperty('currentSheetRows')),
    totalRows: Number(props.getProperty('totalRows')),
    supplierCounts: JSON.parse(props.getProperty('supplierCounts')),
    currentSheetId: props.getProperty('currentSheetId'), headers: JSON.parse(props.getProperty('headers')),
    identityRules: supplierIdentityRules_(),
  });
}

function copyFinalizationRows_(props) {
  const t0 = Date.now();
  const plan = JSON.parse(DriveApp.getFileById(props.getProperty('finalizePlanId')).getBlob().getDataAsString());
  const rejected = validateFinalizationPlan_(plan);
  const targetId = props.getProperty('finalizeTargetId');
  if (plan.run !== props.getProperty('startedAt') || plan.sourceId !== props.getProperty('currentSheetId') ||
      !targetId || targetId === plan.sourceId) throw new Error('Finalization source/target mismatch');
  let read = Number(props.getProperty('finalizeReadOffset'));
  let written = Number(props.getProperty('finalizeWriteOffset'));
  const expectedWritten = read - plan.excludedRows.filter(row => row <= read + 1).length;
  if (!Number.isInteger(read) || read < 0 || read > plan.sourceRows ||
      !Number.isInteger(written) || written !== expectedWritten) throw new Error('Invalid finalization checkpoint');
  const source = SpreadsheetApp.openById(plan.sourceId).getSheets()[0];
  const target = SpreadsheetApp.openById(targetId).getSheets()[0];
  while (read < plan.sourceRows && Date.now() - t0 < CONFIG.FINALIZE_COPY_MAX_MS) {
    const n = Math.min(CONFIG.FINALIZE_COPY_CHUNK, plan.sourceRows - read);
    const rows = source.getRange(read + 2, 1, n, plan.width).getValues();
    const kept = rows.filter((_, i) => !rejected.has(read + i + 2));
    if (kept.length) {
      ensureExportCapacity_(target, written + kept.length, plan.width);
      target.getRange(written + 2, 1, kept.length, plan.width).setValues(kept);
      SpreadsheetApp.flush();
    }
    read += n; written += kept.length;
    props.setProperties({ finalizeReadOffset: String(read), finalizeWriteOffset: String(written) });
  }
  console.log('Final copy: read ' + read + '/' + plan.sourceRows + ', wrote ' + written);
  if (read < plan.sourceRows) {
    setResumeTrigger_(CONFIG.PREP_DELAY_MIN);
    return;
  }
  if (written !== plan.cleanRows) throw new Error('Final copy row count mismatch');

  props.setProperties({ currentSheetId: targetId, currentSheetRows: String(written),
    totalRows: String(written), supplierCounts: JSON.stringify(plan.counts), finalizeStage: 'verify' });
  setResumeTrigger_(CONFIG.PREP_DELAY_MIN);
}

function publishFinalizedExport_(props) {
  const sheetId = props.getProperty('currentSheetId');
  const totalRows = Number(props.getProperty('totalRows'));
  const counts = JSON.parse(props.getProperty('supplierCounts'));

  const expected = JSON.parse(props.getProperty('sourceRowCounts'));
  for (let i = 0; i < CONFIG.SPREADSHEET_IDS.length; i++) {
    if (openWithRetry_(CONFIG.SPREADSHEET_IDS[i]).getSheetByName('Лист1').getLastRow() !== expected[i]) {
      retryChangedSource_(props, CONFIG.SUPPLIER_NAMES[i], sheetId); return;
    }
  }
  let url;
  try {
    refreshSupplierOneBeforePublish_(sheetId, counts);
    url = uploadToGCS_(sheetId, CONFIG.GCS_BUCKET, CONFIG.GCS_FILE_NAME);
  } catch (error) {
    failRun_(props, 'Публікація не вдалась: ' + error.message, sheetId);
    return;
  }
  props.setProperties({ status: 'done', finalizeStage: 'done', lastInStockTotalRows: String(totalRows),
    lastInStockSupplierCounts: JSON.stringify(counts) });
  clearResumeTriggers_();
  try {
    sendSummaryEmail_([url], [CONFIG.GCS_FILE_NAME], totalRows, counts,
      Number(props.getProperty('skippedRowsBlacklist') || 0),
      Number(props.getProperty('skippedRowsOutOfStock') || 0),
      Number(props.getProperty('skippedRowsEmpty') || 0));
  } catch (error) { console.error('Файл опубліковано, але лист не надіслано: ' + error.message); }
  try { DriveApp.getFileById(sheetId).setTrashed(true); } catch (error) {}
  console.log('Готово: ' + totalRows + ' товарів, ' + url);
}

function supplierIdentityRules_() {
  const sheet = SpreadsheetApp.openById(CONFIG.PROM_MAPPING_SHEET_ID).getSheetByName('SecondFeedData');
  if (!sheet) throw new Error('SecondFeedData not found');
  const lastCol = sheet.getLastColumn();
  const lastRow = sheet.getLastRow();
  const headers = lastCol ? sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0] : [];
  const promColumn = headers.indexOf('Унікальний_ідентифікатор');
  const externalColumn = headers.indexOf('Ідентифікатор_товару');
  const skuColumn = headers.indexOf('Код_товару');
  if ([promColumn, externalColumn, skuColumn].some(column => column < 0)) throw new Error('SecondFeedData: required identity headers missing');

  const n = Math.max(lastRow - 1, 0);
  const readCol = col => n ? sheet.getRange(2, col + 1, n, 1).getDisplayValues() : [];
  const proms = readCol(promColumn);
  const exts = readCol(externalColumn);
  const skus = readCol(skuColumn);

  const byExternal = new Map();
  const byProm = new Map();
  for (let i = 0; i < n; i++) {
    const promId = String(proms[i][0] || '').trim();
    const externalId = String(exts[i][0] || '').trim();
    const sku = String(skus[i][0] || '').trim();
    if (!externalId && !promId && !sku) continue;
    if (!externalId.startsWith('supplier-v2-')) continue;
    if (byExternal.has(externalId)) throw new Error('SecondFeedData: duplicate external identifier ' + externalId);
    if (promId && byProm.has(promId)) throw new Error('SecondFeedData: duplicate Prom ID ' + promId);
    byExternal.set(externalId, { promId, externalId, sku });
    if (promId) byProm.set(promId, externalId);
  }
  return { byExternal, byProm, externalByKey: new Map(), promColumn, externalColumn, skuColumn, width: lastCol };
}

function trimDescription_(value) {
  const max = Number(CONFIG.DESCRIPTION_MAX_CHARS) || 0;
  const s = String(value ?? '');
  if (!max || s.length <= max) return value;
  const head = s.slice(0, max);
  const k = Math.max(head.lastIndexOf('</p>') + 4, head.lastIndexOf('</li>') + 5, head.lastIndexOf('<br') );
  return k > max * 0.5 ? head.slice(0, k) : head;
}

function supplierExternalId_(supplier, rawSku) {
  const index = CONFIG.SUPPLIER_NAMES.indexOf(supplier);
  const sku = String(rawSku ?? '').trim();
  if (index < 0 || !sku) throw new Error('Supplier or article is empty');
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, sku, Utilities.Charset.UTF_8)
    .map(value => ('0' + (value & 255).toString(16)).slice(-2)).join('');
  return 'supplier-v2-' + CONFIG.SPREADSHEET_IDS[index] + '-' + digest;
}

function normalizeSupplierIds_(supplier, rawSku, rules) {
  const sku = String(rawSku ?? '').trim();
  if (!sku) return ['', ''];
  const cacheKey = supplier + "\n" + sku;
  let externalId = rules.externalByKey.get(cacheKey);
  if (!externalId) {
    externalId = supplierExternalId_(supplier, sku);
    rules.externalByKey.set(cacheKey, externalId);
  }
  const saved = rules.byExternal.get(externalId);
  if (saved && saved.sku !== sku && saved.sku !== supplierPromSku_(supplier, sku, externalId)) throw new Error('SecondFeedData: article mismatch for ' + externalId);
  return [saved ? saved.promId : '', externalId];
}

function supplierPromSku_(supplier, rawSku, externalId) {
  const index = CONFIG.SUPPLIER_NAMES.indexOf(supplier);
  const prefix = 's' + CONFIG.SPREADSHEET_IDS[index].slice(0, 6) + '-';
  const sku = String(rawSku).trim();
  return prefix + (sku.length <= 25 - prefix.length ? sku : externalId.slice(-64).slice(0, 25 - prefix.length));
}

function verifyExportOwners_(skuCol, promCol, extCol, supplierCounts, rules) {
  const seenSkus = new Set();
  let offset = 0;
  CONFIG.SUPPLIER_NAMES.forEach((supplier, index) => {
    const prefix = 'supplier-v2-' + CONFIG.SPREADSHEET_IDS[index] + '-';
    for (let position = 0; position < supplierCounts[index]; position++, offset++) {
      const sku = skuCol[offset];
      const promId = promCol[offset];
      const externalId = extCol[offset];
      const saved = rules.byExternal.get(externalId);
      if (!externalId.startsWith(prefix) || !saved || sku !== saved.sku ||
          promId !== saved.promId) throw new Error('Identity mismatch at export row ' + (offset + 2));
      if (seenSkus.has(sku) || sku.length > 25) throw new Error('Invalid or duplicate exported article ' + sku);
      seenSkus.add(sku);
    }
  });
  if (offset !== skuCol.length) throw new Error('Supplier row count mismatch');
}

function xmlUnescape_(s) {
  return String(s)
    .replace(/^\s*<!\[CDATA\[([\s\S]*?)\]\]>\s*$/, '$1')
    .replace(/&#x([0-9a-fA-F]+);/g, (m, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (m, d) => String.fromCodePoint(parseInt(d, 10)))
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function refreshPromIdentityRegistry_() {
  const response = UrlFetchApp.fetch(CONFIG.PROM_FEED_URL, { muteHttpExceptions: true });
  if (response.getResponseCode() !== 200) throw new Error('Prom feed HTTP ' + response.getResponseCode());
  const xml = response.getContentText('UTF-8');
  if (!/<offers\b/.test(xml)) throw new Error('Prom feed: offers missing');

  const sheet = SpreadsheetApp.openById(CONFIG.PROM_MAPPING_SHEET_ID).getSheetByName('SecondFeedData');
  if (!sheet) throw new Error('SecondFeedData not found');
  const lastCol = sheet.getLastColumn();
  const lastRow = sheet.getLastRow();
  const headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  const promColumn = headers.indexOf('Унікальний_ідентифікатор');
  const externalColumn = headers.indexOf('Ідентифікатор_товару');
  const skuColumn = headers.indexOf('Код_товару');
  if ([promColumn, externalColumn, skuColumn].some(c => c < 0)) throw new Error('SecondFeedData: required identity headers missing');
  const n = lastRow - 1;
  if (n < 1) return;
  const skus = sheet.getRange(2, skuColumn + 1, n, 1).getDisplayValues();
  const exts = sheet.getRange(2, externalColumn + 1, n, 1).getDisplayValues();
  const oldProms = sheet.getRange(2, promColumn + 1, n, 1).getDisplayValues();

  const managedSkus = new Set();
  for (let i = 0; i < n; i++) {
    if (String(exts[i][0] || '').trim().startsWith('supplier-v2-')) managedSkus.add(String(skus[i][0] || '').trim());
  }

  const ids = new Set();
  const live = new Map();
  let ignored = 0;
  const chunks = xml.split('</offer>');
  for (let i = 0; i < chunks.length; i++) {
    const start = chunks[i].lastIndexOf('<offer');
    if (start < 0) continue;
    const body = chunks[i].slice(start);
    const attrs = body.slice(0, body.indexOf('>'));
    const idMatch = attrs.match(/(?:^|\s)id\s*=\s*(["'])(.*?)\1/);
    const id = idMatch ? idMatch[2].trim() : '';
    const vcMatch = body.match(/<(vendorCode|vendor_code)>([\s\S]*?)<\/\1>/);
    const sku = vcMatch ? xmlUnescape_(vcMatch[2]).trim() : '';
    if (!managedSkus.has(sku)) { ignored++; continue; }
    if (!/^\d+$/.test(id) || ids.has(id) || live.has(sku)) throw new Error('Prom feed: duplicate or invalid identity ' + sku);
    ids.add(id); live.set(sku, id);
  }

  const newValues = [];
  let changed = false;
  for (let i = 0; i < n; i++) {
    const v = live.get(String(skus[i][0] || '').trim()) || '';
    if (v !== String(oldProms[i][0] || '')) changed = true;
    newValues.push([v]);
  }
  if (changed) sheet.getRange(2, promColumn + 1, n, 1).setNumberFormat('@').setValues(newValues);
  console.log('Prom registry refreshed: linked ' + live.size + ', outside managed suppliers ' + ignored + (changed ? ' (колонку оновлено)' : ' (без змін)'));
}

function openWithRetry_(id) {
  let lastErr;
  for (let i = 0; i < 3; i++) {
    try {
      const ss = SpreadsheetApp.openById(id);
      ss.getSheets()[0].getLastRow();
      return ss;
    } catch (e) {
      lastErr = e;
      Utilities.sleep(2000 * (i + 1));
    }
  }
  throw lastErr;
}

function sanityCheck_(props, totalRows, supplierCounts) {
  const lastTotal = parseInt(props.getProperty("lastInStockTotalRows") || "0");
  if (lastTotal > 0 && totalRows < lastTotal * CONFIG.MIN_TOTAL_RATIO) {
    return "Рядків зараз " + totalRows + ", минулого разу було " + lastTotal + " (поріг " + Math.round(CONFIG.MIN_TOTAL_RATIO * 100) + "%).";
  }
  const lastCounts = JSON.parse(props.getProperty("lastInStockSupplierCounts") || "[]");
  for (let i = 0; i < CONFIG.SPREADSHEET_IDS.length; i++) {
    const prev = lastCounts[i] || 0;
    const now = supplierCounts[i] || 0;
    if (prev > 20 && now < prev * CONFIG.MIN_SUPPLIER_RATIO) {
      const name = CONFIG.SUPPLIER_NAMES[i] || ("Постачальник " + (i + 1));
      return "У постачальника " + name + " зараз " + now + " товарів, минулого разу було " + prev + ".";
    }
  }
  return "";
}

function retryChangedSource_(props, supplier, sheetId) {
  const attempts = Number(props.getProperty('sourceChangeRetries') || 0);
  if (attempts >= 2) {
    failRun_(props, 'Supplier row count kept changing during export: ' + supplier + '; file not published', sheetId);
    return;
  }
  props.setProperties({ status: 'retrySourceChange', sourceChangeRetries: String(attempts + 1) });
  console.log('Export will restart after source change: ' + supplier + ' (' + (attempts + 1) + '/2)');
  setResumeTrigger_();
}

function failRun_(props, message, sheetId) {
  clearResumeTriggers_();
  props.setProperty("status", "failed");
  if (sheetId) { try { DriveApp.getFileById(sheetId).setTrashed(true); } catch (e) {} }
  Logger.log("Помилка: " + message);
  if (!CONFIG.EMAIL_TO) return;
  MailApp.sendEmail({
    to: CONFIG.EMAIL_TO,
    subject: "[Prom.ua] Файл НЕ оновлено",
    body: "Файл у GCS залишився старим, щоб Prom не видалив товари.\n\nПричина: " + message +
          "\n\nСкидайте resetBaseline() лише для очікуваної зміни кількості товарів. Для конфлікту ідентифікаторів спершу виправте джерело."
  });
}

function resetBaseline() {
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty("lastInStockTotalRows");
  props.deleteProperty("lastInStockSupplierCounts");
}

function uploadToGCS_(sheetId, bucketName, fileName) {
  SpreadsheetApp.flush();
  const token = ScriptApp.getOAuthToken();
  const auth = { Authorization: 'Bearer ' + token };
  const mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  const cacheControl = 'no-cache, max-age=0, must-revalidate';
  const exportUrl = 'https://docs.google.com/spreadsheets/d/' + sheetId + '/export?format=xlsx';
  console.log('XLSX: starting spreadsheet export');
  const exported = UrlFetchApp.fetch(exportUrl, { headers: auth, muteHttpExceptions: true });
  if (exported.getResponseCode() !== 200) throw new Error('XLSX export failed: HTTP ' + exported.getResponseCode());
  const blob = exported.getBlob();
  if (blob.getContentType().split(';')[0] !== mime) throw new Error('Spreadsheet export did not return XLSX');

  const bytes = blob.getBytes();
  const tail = bytes.slice(Math.max(0, bytes.length - 100));
  let hasEnd = false;
  for (let i = 0; i + 3 < tail.length; i++) {
    if (tail[i] === 0x50 && tail[i + 1] === 0x4b && tail[i + 2] === 5 && tail[i + 3] === 6) { hasEnd = true; break; }
  }
  const mb = (bytes.length / 1048576).toFixed(1);
  if (!hasEnd || bytes.length > CONFIG.MAX_XLSX_BYTES) {
    throw new Error('XLSX обрізано або завеликий (' + mb + ' МБ, ліміт скачування Apps Script 50 МБ). ' +
      'Зменште DESCRIPTION_MAX_CHARS. Файл не опубліковано, старий у GCS залишився.');
  }
  console.log('XLSX: ready, ' + mb + ' MB; opening GCS upload session');

  const start = UrlFetchApp.fetch('https://storage.googleapis.com/upload/storage/v1/b/' +
    encodeURIComponent(bucketName) + '/o?uploadType=resumable', {
    method: 'post',
    headers: { Authorization: auth.Authorization, 'X-Upload-Content-Type': mime },
    contentType: 'application/json',
    payload: JSON.stringify({ name: fileName, contentType: mime, cacheControl: cacheControl }),
    muteHttpExceptions: true
  });
  if (start.getResponseCode() !== 200 && start.getResponseCode() !== 201) {
    throw new Error('GCS session initiation failed: HTTP ' + start.getResponseCode());
  }
  const headers = start.getAllHeaders();
  const locationKey = Object.keys(headers).find(key => key.toLowerCase() === 'location');
  const session = String(headers[locationKey] || '');
  if (!session.startsWith('https://storage.googleapis.com/')) throw new Error('GCS returned an invalid upload session');

  let response;
  try {
    response = UrlFetchApp.fetch(session, {
      method: 'put', headers: auth, contentType: mime, payload: blob,
      followRedirects: false, muteHttpExceptions: true
    });
  } catch (_) {
    throw new Error('GCS XLSX transfer failed');
  }
  if (response.getResponseCode() !== 200 && response.getResponseCode() !== 201) {
    throw new Error('GCS upload failed: HTTP ' + response.getResponseCode());
  }
  const actual = JSON.parse(response.getContentText());
  if (actual.name !== fileName || actual.cacheControl !== cacheControl || !actual.generation || !(Number(actual.size) > 0)) {
    throw new Error('GCS upload metadata verification failed');
  }
  console.log('XLSX published: generation ' + actual.generation + ', bytes ' + actual.size);
  return 'https://storage.googleapis.com/' + bucketName + '/' + fileName;
}

function deleteGCSFile_(bucketName, fileName) {
  const token = ScriptApp.getOAuthToken();
  const url = "https://storage.googleapis.com/storage/v1/b/" + bucketName + "/o/" + encodeURIComponent(fileName);
  const resp = UrlFetchApp.fetch(url, { method: "DELETE", headers: { Authorization: "Bearer " + token }, muteHttpExceptions: true });
  const code = resp.getResponseCode();
  if (code !== 200 && code !== 204 && code !== 404) {
    throw new Error("GCS Delete Failed (" + code + "): " + resp.getContentText());
  }
}

function createTempSheet_(headers) {
  const folder = getOrCreateFolder_();
  const ss = SpreadsheetApp.create("_prom_temp_chunk_" + Date.now());
  const driveFile = DriveApp.getFileById(ss.getId());
  folder.addFile(driveFile);
  try { DriveApp.getRootFolder().removeFile(driveFile); } catch (e) {}
  const sheet = ss.getSheets()[0];

  if (sheet.getMaxRows() > 1) sheet.deleteRows(2, sheet.getMaxRows() - 1);
  if (sheet.getMaxColumns() > headers.length) {
    sheet.deleteColumns(headers.length + 1, sheet.getMaxColumns() - headers.length);
  }
  ensureExportCapacity_(sheet, 0, headers.length);
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  SpreadsheetApp.flush();
  return ss.getId();
}

function exportRowLimit_(columnCount) {
  if (!Number.isInteger(columnCount) || columnCount < 1) {
    throw new Error('Некоректна кількість колонок експорту: ' + columnCount);
  }
  const budget = Number(CONFIG.MAX_EXPORT_CELLS);
  const manual = Number(CONFIG.MAX_ROWS_PER_FILE);
  if (!Number.isInteger(budget) || budget < columnCount ||
      !Number.isInteger(manual) || manual < 0) {
    throw new Error('Некоректні налаштування місткості експорту');
  }
  const byCells = Math.floor(budget / columnCount) - 1;
  return Math.min(byCells, CONFIG.MAX_XLSX_DATA_ROWS, manual || Infinity);
}

function ensureExportCapacity_(sheet, dataRows, columnCount) {
  if (!Number.isInteger(dataRows) || dataRows < 0) {
    throw new Error('Некоректна кількість рядків експорту: ' + dataRows);
  }
  const width = Math.max(sheet.getMaxColumns(), columnCount);
  const limit = exportRowLimit_(width);
  if (dataRows > limit) {
    throw new Error('Експорт містить щонайменше ' + dataRows +
      ' товарів; бюджет одного файлу — ' + limit + ' товарів при ' + width +
      ' колонках (' + CONFIG.MAX_EXPORT_CELLS + ' клітинок). ' +
      'Товари не обрізано; файл не опубліковано. resetBaseline() не усуває цю помилку.');
  }
  const rowsNeeded = dataRows + 1;
  if (Math.max(sheet.getMaxRows(), rowsNeeded) * width > CONFIG.MAX_EXPORT_CELLS) {
    throw new Error('Сітка робочого листа перевищує бюджет клітинок; файл не опубліковано.');
  }
  if (sheet.getMaxColumns() < columnCount) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), columnCount - sheet.getMaxColumns());
  }
  if (sheet.getMaxRows() < rowsNeeded) {
    sheet.insertRowsAfter(sheet.getMaxRows(), rowsNeeded - sheet.getMaxRows());
  }
}

function getOrCreateFolder_() {
  const iter = DriveApp.getFoldersByName(CONFIG.OUTPUT_FOLDER_NAME);
  return iter.hasNext() ? iter.next() : DriveApp.createFolder(CONFIG.OUTPUT_FOLDER_NAME);
}

function cleanupTempSheets_() {
  const files = getOrCreateFolder_().getFilesByType(MimeType.GOOGLE_SHEETS);
  while (files.hasNext()) { const f = files.next(); if (f.getName().startsWith("_prom_temp_chunk_")) f.setTrashed(true); }
}

function setResumeTrigger_(minutes) {
  clearResumeTriggers_();
  const ms = Math.round((minutes || CONFIG.TRIGGER_DELAY_MIN) * 60 * 1000);
  ScriptApp.newTrigger("continueExport_").timeBased().after(ms).create();
}

function clearResumeTriggers_() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === "continueExport_") ScriptApp.deleteTrigger(t); });
}

function saveState_(props, s) {
  props.setProperties({
    sourceIndex: String(s.sourceIndex),
    sourceRow: String(s.sourceRow),
    currentSheetId: s.currentSheetId,
    currentSheetRows: String(s.currentSheetRows),
    totalRows: String(s.totalRows),
    skippedRowsBlacklist: String(s.skippedRowsBlacklist),
    skippedRowsOutOfStock: String(s.skippedRowsOutOfStock),
    skippedRowsEmpty: String(s.skippedRowsEmpty),
    supplierCounts: JSON.stringify(s.supplierCounts),
  });
}

function manualCleanup() {
  const props = PropertiesService.getScriptProperties();
  clearResumeTriggers_();
  const files = getOrCreateFolder_().getFiles();
  while (files.hasNext()) files.next().setTrashed(true);
  STATE_KEYS.concat(LEGACY_KEYS).forEach(k => props.deleteProperty(k));
  props.deleteProperty("lastInStockTotalRows");
  props.deleteProperty("lastInStockSupplierCounts");
  try {
    deleteGCSFile_(CONFIG.GCS_BUCKET, CONFIG.GCS_FILE_NAME);
  } catch (e) {
    Logger.log("Не вдалося видалити файл GCS: " + e.message);
  }
}

function sendSummaryEmail_(fileIds, fileNames, totalRows, supplierCounts, skippedBlacklist, skippedOutOfStock, skippedEmpty) {
  const props = PropertiesService.getScriptProperties();
  let fileList = (props.getProperty("supplierOneStockExportSummary") || "") + "\n" + (props.getProperty("lastExportIssueSummary") || "") + "\n\n";
  fileIds.forEach((link, i) => { fileList += fileNames[i] + "\n" + link + "\n\n"; });

  let supplierStats = "По постачальниках (рядків у файлі):\n";
  CONFIG.SPREADSHEET_IDS.forEach((id, index) => {
    const name = CONFIG.SUPPLIER_NAMES[index] || ("Постачальник " + (index + 1));
    supplierStats += name + ": " + (supplierCounts[index] || 0) + " шт.\n";
  });

  const body = "Скрипт закінчив роботу.\n\n" +
    "Потрапить на Prom: " + totalRows + " рядків (Постачальник 1 включає явне зняття відсутніх товарів; інші — в наявності та під замовлення)\n\n" +
    supplierStats +
    "\nПропущено: чорний список/заборонені — " + skippedBlacklist +
    ", немає в наявності — " + skippedOutOfStock +
    ", порожній артикул — " + skippedEmpty + "\n" +
    "\n" + fileList;

  if (!CONFIG.EMAIL_TO) return;
  MailApp.sendEmail({
    to: CONFIG.EMAIL_TO,
    subject: "[Prom.ua] Збір завершено, " + totalRows + " товарів",
    body: body
  });
}

function partitionExportIssues_(rows, counts, rules, supplierIds, loadFullRows) {
  const owners = [], parent = rows.map((_, i) => i), nextCounts = counts.map(() => 0), issues = [], clean = [];
  let offset = 0;
  counts.forEach((n, s) => { for (let j = 0; j < n; j++) owners[offset++] = s; });
  if (offset !== rows.length) throw new Error('Supplier count mismatch before quarantine');

  const root = i => {
    while (parent[i] !== i) { parent[i] = parent[parent[i]]; i = parent[i]; }
    return i;
  };

  const seen = new Map();
  rows.forEach((r, i) => [0, 24, 25].forEach(c => {
    const v = String(r[c] ?? '').normalize('NFKC').trim().replace(/[\u2010-\u2015\u2212]/g, '-');
    if (!v) return;
    const k = c + ':' + (c === 0 ? v.toUpperCase() : v);
    if (seen.has(k)) parent[root(i)] = root(seen.get(k)); else seen.set(k, i);
  }));

  const groups = new Map();
  rows.forEach((_, i) => {
    const k = root(i);
    if (!groups.has(k)) groups.set(k, []);
    groups.get(k).push(i);
  });

  const isInvalid = i => {
    const r = rows[i], sku = String(r[0] ?? '').trim(), uid = String(r[24] ?? '').trim(), ext = String(r[25] ?? '').trim();
    if (!sku || sku.length > 25 || !ext || (uid && !/^[1-9][0-9]*$/.test(uid))) return true;
    if (!rules) return false;
    const saved = rules.byExternal.get(ext);
    return !saved || !ext.startsWith('supplier-v2-' + supplierIds[owners[i]]) || sku !== saved.sku || uid !== saved.promId;
  };

  const pending = [];
  groups.forEach(indices => {
    if (indices.length === 1 && !isInvalid(indices[0])) return;
    pending.push(indices);
  });

  if (pending.length && loadFullRows) {
    const need = [];
    pending.forEach(g => g.forEach(i => need.push(i)));
    loadFullRows(need);
  }

  const rejected = new Set();
  let quarantined = 0, collapsed = 0;
  pending.forEach(indices => {
    const invalid = indices.some(isInvalid);
    const first = indices[0], sig = JSON.stringify(rows[first]);
    const exact = !invalid && indices.every(i => owners[i] === owners[first] && JSON.stringify(rows[i]) === sig);
    const excluded = exact ? indices.slice(1) : indices;
    excluded.forEach(i => rejected.add(i));
    if (exact) collapsed += excluded.length; else quarantined += excluded.length;
    issues.push({
      kind: exact ? 'EXACT_COPY_COLLAPSED' : 'IDENTITY_CONFLICT_QUARANTINED',
      exportRows: indices.map(i => i + 2),
      excludedRows: excluded.map(i => i + 2),
      supplierIndices: Array.from(new Set(indices.map(i => owners[i]))),
      skus: Array.from(new Set(indices.map(i => String(rows[i][0] ?? '')))),
      promIds: Array.from(new Set(indices.map(i => String(rows[i][24] ?? '')))),
      rows: indices.map(i => rows[i]),
    });
  });

  rows.forEach((r, i) => {
    if (!rejected.has(i)) { clean.push(r); nextCounts[owners[i]]++; }
  });
  return { rows: clean, counts: nextCounts, issues, quarantined, collapsed, removed: rejected.size };
}

function prepareExportIssueLog() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('exportIssueLogId');
  if (!id) {
    const book = SpreadsheetApp.create('Prom — журнал помилок експорту');
    id = book.getId();
    book.getSheets()[0].getRange(1, 1, 1, 8).setValues([['Час', 'Запуск', 'Тип', 'Постачальники', 'SKU', 'Prom ID', 'Рядки експорту', 'Повні дані для виправлення']]);
    props.setProperty('exportIssueLogId', id);
  }
  const url = SpreadsheetApp.openById(id).getUrl();
  console.log('Журнал помилок: ' + url);
  return url;
}

function recordExportIssues_(props, result) {
  const url = prepareExportIssueLog();
  if (!result.issues.length) return url;
  const cap = CONFIG.ISSUE_LOG_MAX;
  const logged = result.issues.slice(0, cap);
  const truncated = result.issues.length - logged.length;
  const run = props.getProperty('startedAt') || new Date().toISOString();
  const now = new Date().toISOString();
  const cut = (arr, n) => arr.slice(0, n).join(', ') + (arr.length > n ? ' … (+' + (arr.length - n) + ')' : '');

  let archiveUrl = '';
  try {

    const compact = logged.map(x => ({
      kind: x.kind, supplierIndices: x.supplierIndices,
      exportRowsCount: x.exportRows.length, exportRows: x.exportRows.slice(0, 50),
      excludedRowsCount: x.excludedRows.length,
      skus: x.skus.slice(0, 20), promIds: x.promIds.slice(0, 20),
      sampleRows: x.rows.slice(0, 3),
    }));
    let json = JSON.stringify({ run, total: result.issues.length, truncated, issues: compact });
    if (json.length > 8000000) {
      json = JSON.stringify({ run, total: result.issues.length, truncated, note: 'sampleRows опущено из-за размера',
        issues: compact.map(x => Object.assign({}, x, { sampleRows: [] })) });
    }
    archiveUrl = DriveApp.createFile(Utilities.newBlob(json, 'application/json',
      'prom-export-issues-' + Utilities.getUuid() + '.json')).getUrl();
  } catch (e) {
    console.error('Архів проблем не збережено: ' + e.message);
  }

  try {
    const book = SpreadsheetApp.openById(props.getProperty('exportIssueLogId'));
    const sheet = book.getSheets()[0];
    const values = logged.map(x => [
      now, run, x.kind,
      x.supplierIndices.map(i => CONFIG.SUPPLIER_NAMES[i]).join(', '),
      cut(x.skus, 20).slice(0, 2000),
      cut(x.promIds, 20).slice(0, 2000),
      cut(x.exportRows, 50).slice(0, 2000),
      archiveUrl,
    ]);
    Sheets.Spreadsheets.Values.append({ values }, book.getId(),
      "'" + sheet.getName().replace(/'/g, "''") + "'!A:H",
      { valueInputOption: 'RAW', insertDataOption: 'INSERT_ROWS' });
  } catch (e) {
    console.error('Журнал проблем не записано: ' + e.message);
  }

  props.setProperty('lastExportIssueSummary', 'Журнал: ' + url +
    '\nОб’єднано точних копій: ' + result.collapsed + '; конфліктних рядків: ' + result.quarantined +
    (truncated > 0 ? '\nУ журнал записано перші ' + cap + ' проблем, ще ' + truncated + ' пропущено' : ''));
  return url;
}

function loadSupplierOneExportGate_() {
  const gate = { ok: false, flags: {}, stock: new Map(), reason: '' };
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_IDS[0]);
    const entries = ss.getDeveloperMetadata().filter(m => m.getKey() === 'SUPPLIER_ONE_STOCK_HEALTH_V1');
    if (entries.length !== 1) throw new Error('нет подтверждения свежести остатков');
    const health = JSON.parse(entries[0].getValue());
    const age = Date.now() - Date.parse(health.at);
    if (health.status !== 'ok' || !Number.isFinite(age) || age < 0 || age > 2 * 60 * 60 * 1000)
      throw new Error('остатки не подтверждены или старше 2 часов');
    const response = UrlFetchApp.fetch(CONFIG.SUPPLIER_ONE_FEED_URL, { muteHttpExceptions: true });
    if (response.getResponseCode() !== 200) throw new Error('XML HTTP ' + response.getResponseCode());
    gate.flags = parseSupplierOneExportFlags_(response.getContentText('UTF-8'));
    const sh = ss.getSheetByName('Лист1');
    const n = sh.getLastRow() - 1;
    if (n < 1) throw new Error('пустая таблица Постачальник 1');

    const skus = sh.getRange(2, 1, n, 1).getValues();
    const stock = sh.getRange(2, 16, n, 2).getValues();
    skus.forEach((r, i) => {
      const sku = String(r[0] ?? '').trim();
      const qty = Number(stock[i][1]);
      const safeQty = stock[i][0] === '+' && Number.isFinite(qty) && qty >= 1 ? Math.floor(qty) : 0;
      gate.stock.set(sku, gate.stock.has(sku) ? Math.min(gate.stock.get(sku), safeQty) : safeQty);
    });
    const latestEntries = ss.getDeveloperMetadata().filter(m => m.getKey() === 'SUPPLIER_ONE_STOCK_HEALTH_V1');
    if (latestEntries.length !== 1) throw new Error('подтверждение остатков изменилось');
    const latest = JSON.parse(latestEntries[0].getValue());
    if (latest.status !== 'ok' || latest.at !== health.at) throw new Error('остатки изменились во время проверки');
    gate.ok = true;
  } catch (e) {
    gate.reason = String(e.message);
    console.error('Постачальник 1: наличие закрыто в экспорте: ' + gate.reason);
  }
  return gate;
}

function parseSupplierOneExportFlags_(xml) {
  if (!xml || !/<\/offers>/.test(xml) || !/<\/yml_catalog>\s*$/.test(xml)) throw new Error('неполный XML Постачальник 1');
  const flags = {}; let match, count = 0;
  const offers = /<offer\b([^>]*)>/g;
  while ((match = offers.exec(xml)) !== null) {
    const attrs = {}; let attr;
    const pattern = /([\w:-]+)\s*=\s*(["'])(.*?)\2/g;
    while ((attr = pattern.exec(match[1])) !== null) attrs[attr[1]] = attr[3];
    const id = String(attrs.id || '').trim();
    if (!/^\d+$/.test(id) || Object.prototype.hasOwnProperty.call(flags, id)) throw new Error('некорректный ID XML Постачальник 1');
    flags[id] = attrs.available === 'true'; count++;
  }
  if (!count) throw new Error('пустой XML Постачальник 1');
  return flags;
}

function applySupplierOneExportGate_(row, gate) {
  const sku = String(row[0] ?? '').trim();
  const qty = Math.min(Math.floor(Number(row[16]) || 0), gate.stock.get(sku) || 0);
  if (!gate.ok || gate.flags[sku] !== true || String(row[15]).trim() !== '+' || qty < 1) {
    row[15] = '-'; row[16] = 0;
  } else { row[15] = '+'; row[16] = qty; }
}

function refreshSupplierOneBeforePublish_(sheetId, counts) {
  const n = counts[0] || 0;
  if (!n) return;
  const gate = loadSupplierOneExportGate_();
  const sh = SpreadsheetApp.openById(sheetId).getSheets()[0];
  const skus = sh.getRange(2, 1, n, 1).getValues();
  const stock = sh.getRange(2, 16, n, 2).getValues();
  const externalIds = sh.getRange(2, 26, n, 1).getValues();
  const rows = stock.map((pq, i) => {
    const row = Array(26).fill('');
    row[0] = skus[i][0]; row[15] = pq[0]; row[16] = pq[1]; row[25] = externalIds[i][0];
    return row;
  });
  const prefix = 's' + CONFIG.SPREADSHEET_IDS[0].slice(0, 6) + '-';
  let available = 0;
  rows.forEach(row => {
    if (!String(row[25]).startsWith('supplier-v2-' + CONFIG.SPREADSHEET_IDS[0] + '-') || !String(row[0]).startsWith(prefix))
      throw new Error('Постачальник 1: неверный владелец строки перед публикацией');
    row[0] = String(row[0]).slice(prefix.length);
    applySupplierOneExportGate_(row, gate);
    if (row[15] === '+') available++;
  });
  sh.getRange(2, 16, n, 2).setValues(rows.map(r => [r[15], r[16]]));
  SpreadsheetApp.flush();
  PropertiesService.getScriptProperties().setProperty('supplierOneStockExportSummary',
    'Постачальник 1: подтверждено наличие ' + available + ', нет в наличии ' + (n - available) +
    (gate.ok ? '' : '; защита: ' + gate.reason));
}
