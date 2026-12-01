function exportProgress() {
  const p = PropertiesService.getScriptProperties();
  const keys = ['status', 'startedAt', 'prepStage', 'prepTries', 'sourceIndex', 'sourceRow', 'currentSheetRows', 'totalRows', 'supplierCounts', 'finalizeStage', 'finalizeReadOffset', 'finalizeWriteOffset', 'supplierOneStockExportSummary'];
  const state = {};
  keys.forEach(k => { state[k] = p.getProperty(k); });
  console.log(JSON.stringify(state));
  return state;
}

function continueExportNow() {
  return continueExport_();
}
