function loadPortfolioConfig_() {
  const raw = PropertiesService.getScriptProperties().getProperty('PORTFOLIO_CONFIG_JSON');
  if (!raw) throw new Error('Заповніть PORTFOLIO_CONFIG_JSON у властивостях окремого проєкту');
  const config = JSON.parse(raw);
  for (const key of ['PROM_FEED_URL', 'PROM_MAPPING_SHEET_ID', 'GCS_BUCKET', 'GCS_FILE_NAME', 'OUTPUT_FOLDER_NAME', 'SUPPLIER_FOUR_ID', 'SUPPLIER_ONE_FEED_URL']) {
    if (!config[key] || typeof config[key] !== 'string') throw new Error('Налаштуйте ' + key);
  }
  if (!Array.isArray(config.SPREADSHEET_IDS) || config.SPREADSHEET_IDS.length !== 7 ||
      config.SPREADSHEET_IDS.some(id => !id || typeof id !== 'string') ||
      new Set(config.SPREADSHEET_IDS).size !== 7 ||
      !Array.isArray(config.SUPPLIER_NAMES) || config.SUPPLIER_NAMES.length !== 7 ||
      !Array.isArray(config.BLACKLIST) || !Number.isFinite(config.SUPPLIER_SEVEN_MAX_FINAL_PRICE_UAH))
    throw new Error('Налаштуйте таблиці, постачальників, BLACKLIST і цінову межу');
  return config;
}
