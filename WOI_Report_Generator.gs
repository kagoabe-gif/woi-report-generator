/**
 * WOI 報表自動產生器
 * 
 * 功能：
 * 1. 從 Google Drive 讀取 CSV 來源檔案（樞紐彙總版）
 * 2. 自動產生三種 WOI 報表（各自獨立 Excel 檔案）
 * 3. 輸出到 Google Drive
 * 4. 自動 Email 發送（三封信各附對應報表）
 * 5. 支援定時自動執行 + 失敗自動重試
 * 
 * WOI 公式：WOI = 庫存數量 / (銷售數量 / 週數)
 * 週數 = 銷售天數 / 7
 */

// ==================== 預設設定常數 ====================
const DEFAULT_CONFIG = {
  FOLDER_ID: '1xzn-bd05cy98zGrUhxNxyD-9UDZJ-jWo',
  SALES_FILE_NAME: 'WOI銷售報表.csv',
  INVENTORY_FILE_NAME: '庫存報表.csv',
  SALES_DAYS: 60,
  AUTO_ENABLED: false,
  SCHEDULE_DAYS: [1, 3, 5],
  SCHEDULE_HOUR: 9,
  EMAIL_ENABLED: false,
  SENDER_NAME: 'WOI 報表系統',
  SENDER_EMAIL: '',
  EMAIL_SUBJECT: '[WOI報表] {報表名稱} {日期}',
  EMAIL_BODY: '附件為 {報表名稱}，請查收。\n\n此為系統自動發送，請勿直接回覆。',
  OEM_ACCESSORY_RECIPIENTS: '',
  THIRD_PARTY_ACCESSORY_RECIPIENTS: '',
  OEM_MAIN_RECIPIENTS: '',
  APPLE_BRANDS: ['APPLE', 'BEATS'],
  MAIN_CATEGORIES: ['Phone', 'Tablet', 'CPU', 'Watch', 'TVBOX'],
  EXCLUDED_STATUS: ['展示品', '下架'],
  MAX_RETRY: 3,
  RETRY_DELAY_MINUTES: 10
};

const REPORT_TYPES = {
  OEM_ACCESSORY: { key: 'OEM_ACCESSORY', name: '原廠配件WOI', recipientField: 'oemAccessoryRecipients' },
  THIRD_PARTY_ACCESSORY: { key: 'THIRD_PARTY_ACCESSORY', name: '副廠配件WOI', recipientField: 'thirdPartyAccessoryRecipients' },
  OEM_MAIN: { key: 'OEM_MAIN', name: '原廠主體WOI', recipientField: 'oemMainRecipients' }
};

// ==================== 主選單 ====================
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('🔧 WOI 報表工具')
    .addItem('📊 產生 WOI 報表', 'generateWOIReports')
    .addSeparator()
    .addItem('⚙️ 開啟設定', 'showSettingsDialog')
    .addItem('🔍 檢查來源檔案', 'checkSourceFiles')
    .addSeparator()
    .addItem('ℹ️ 使用說明', 'showHelp')
    .addToUi();
}

// ==================== 顯示設定 Dialog ====================
function showSettingsDialog() {
  const html = HtmlService.createHtmlOutputFromFile('Settings')
    .setWidth(520)
    .setHeight(750);
  SpreadsheetApp.getUi().showModalDialog(html, '⚙️ WOI 報表設定');
}

// ==================== 讀取設定 ====================
function getConfig() {
  const props = PropertiesService.getScriptProperties();
  const savedConfig = props.getProperty('WOI_CONFIG');
  
  if (savedConfig) {
    try {
      const p = JSON.parse(savedConfig);
      const salesDays = p.salesDays || DEFAULT_CONFIG.SALES_DAYS;
      return {
        FOLDER_ID: p.folderId || DEFAULT_CONFIG.FOLDER_ID,
        SALES_FILE_NAME: p.salesFileName || DEFAULT_CONFIG.SALES_FILE_NAME,
        INVENTORY_FILE_NAME: p.inventoryFileName || DEFAULT_CONFIG.INVENTORY_FILE_NAME,
        SALES_DAYS: salesDays,
        WEEKS_IN_PERIOD: salesDays / 7,
        AUTO_ENABLED: p.autoEnabled || false,
        SCHEDULE_DAYS: p.scheduleDays || DEFAULT_CONFIG.SCHEDULE_DAYS,
        SCHEDULE_HOUR: p.scheduleHour !== undefined ? p.scheduleHour : DEFAULT_CONFIG.SCHEDULE_HOUR,
        EMAIL_ENABLED: p.emailEnabled || false,
        SENDER_NAME: p.senderName || DEFAULT_CONFIG.SENDER_NAME,
        SENDER_EMAIL: p.senderEmail || '',
        EMAIL_SUBJECT: p.emailSubject || DEFAULT_CONFIG.EMAIL_SUBJECT,
        EMAIL_BODY: p.emailBody || DEFAULT_CONFIG.EMAIL_BODY,
        OEM_ACCESSORY_RECIPIENTS: p.oemAccessoryRecipients || '',
        THIRD_PARTY_ACCESSORY_RECIPIENTS: p.thirdPartyAccessoryRecipients || '',
        OEM_MAIN_RECIPIENTS: p.oemMainRecipients || '',
        APPLE_BRANDS: DEFAULT_CONFIG.APPLE_BRANDS,
        MAIN_CATEGORIES: DEFAULT_CONFIG.MAIN_CATEGORIES,
        EXCLUDED_STATUS: DEFAULT_CONFIG.EXCLUDED_STATUS
      };
    } catch (e) {
      Logger.log('設定解析錯誤：' + e.message);
    }
  }
  
  return {
    ...DEFAULT_CONFIG,
    WEEKS_IN_PERIOD: DEFAULT_CONFIG.SALES_DAYS / 7
  };
}

// ==================== 儲存設定（供 UI 呼叫）====================
function saveConfig(configData) {
  const props = PropertiesService.getScriptProperties();
  props.setProperty('WOI_CONFIG', JSON.stringify(configData));
  return { success: true, message: '設定已儲存' };
}

// ==================== 取得設定（供 UI 呼叫）====================
function getConfigForUI() {
  const props = PropertiesService.getScriptProperties();
  const savedConfig = props.getProperty('WOI_CONFIG');
  
  if (savedConfig) {
    try {
      return JSON.parse(savedConfig);
    } catch (e) {}
  }
  
  return {
    folderId: DEFAULT_CONFIG.FOLDER_ID,
    salesFileName: DEFAULT_CONFIG.SALES_FILE_NAME,
    inventoryFileName: DEFAULT_CONFIG.INVENTORY_FILE_NAME,
    salesDays: DEFAULT_CONFIG.SALES_DAYS,
    autoEnabled: DEFAULT_CONFIG.AUTO_ENABLED,
    scheduleDays: DEFAULT_CONFIG.SCHEDULE_DAYS,
    scheduleHour: DEFAULT_CONFIG.SCHEDULE_HOUR,
    emailEnabled: DEFAULT_CONFIG.EMAIL_ENABLED,
    senderName: DEFAULT_CONFIG.SENDER_NAME,
    senderEmail: DEFAULT_CONFIG.SENDER_EMAIL,
    emailSubject: DEFAULT_CONFIG.EMAIL_SUBJECT,
    emailBody: DEFAULT_CONFIG.EMAIL_BODY,
    oemAccessoryRecipients: DEFAULT_CONFIG.OEM_ACCESSORY_RECIPIENTS,
    thirdPartyAccessoryRecipients: DEFAULT_CONFIG.THIRD_PARTY_ACCESSORY_RECIPIENTS,
    oemMainRecipients: DEFAULT_CONFIG.OEM_MAIN_RECIPIENTS
  };
}

// ==================== 執行記錄 ====================
function getExecutionLogs() {
  const props = PropertiesService.getScriptProperties();
  const logs = props.getProperty('WOI_LOGS');
  if (logs) {
    try { return JSON.parse(logs); } catch (e) {}
  }
  return [];
}

function saveExecutionLog(status, message) {
  const props = PropertiesService.getScriptProperties();
  let logs = [];
  const existing = props.getProperty('WOI_LOGS');
  if (existing) {
    try { logs = JSON.parse(existing); } catch (e) {}
  }
  
  logs.unshift({
    timestamp: Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy/MM/dd HH:mm'),
    status: status,
    message: message
  });
  
  if (logs.length > 10) logs = logs.slice(0, 10);
  props.setProperty('WOI_LOGS', JSON.stringify(logs));
}

// ==================== 排程管理 ====================
function applySchedule(configData) {
  try {
    // 刪除現有 WOI 相關 Trigger
    ScriptApp.getProjectTriggers().forEach(trigger => {
      const fn = trigger.getHandlerFunction();
      if (fn === 'scheduledGenerateWOI' || fn === 'retryGenerateWOI') {
        ScriptApp.deleteTrigger(trigger);
      }
    });
    
    if (configData.autoEnabled && configData.scheduleDays && configData.scheduleDays.length > 0) {
      const daysOfWeek = [
        ScriptApp.WeekDay.MONDAY, ScriptApp.WeekDay.TUESDAY, ScriptApp.WeekDay.WEDNESDAY,
        ScriptApp.WeekDay.THURSDAY, ScriptApp.WeekDay.FRIDAY, ScriptApp.WeekDay.SATURDAY,
        ScriptApp.WeekDay.SUNDAY
      ];
      
      configData.scheduleDays.forEach(day => {
        if (day >= 1 && day <= 7) {
          ScriptApp.newTrigger('scheduledGenerateWOI')
            .timeBased()
            .onWeekDay(daysOfWeek[day - 1])
            .atHour(configData.scheduleHour)
            .create();
        }
      });
      
      const dayNames = ['', '週一', '週二', '週三', '週四', '週五', '週六', '週日'];
      const selectedDays = configData.scheduleDays.map(d => dayNames[d]).join('、');
      return { success: true, message: '排程已啟用\n執行時間：' + selectedDays + ' ' + configData.scheduleHour + ':00-' + (configData.scheduleHour + 1) + ':00' };
    } else {
      return { success: true, message: '排程已停用' };
    }
  } catch (e) {
    return { success: false, message: '排程設定失敗：' + e.message };
  }
}

// ==================== 排程執行入口 ====================
function scheduledGenerateWOI() {
  PropertiesService.getScriptProperties().deleteProperty('WOI_RETRY_COUNT');
  try {
    const result = generateWOIReportsCore();
    saveExecutionLog('success', '自動執行成功，已發送 ' + result.emailsSent + ' 封信');
  } catch (e) {
    Logger.log('排程執行失敗：' + e.message);
    handleExecutionFailure(e.message);
  }
}

// ==================== 重試執行入口 ====================
function retryGenerateWOI() {
  const props = PropertiesService.getScriptProperties();
  const retryCount = parseInt(props.getProperty('WOI_RETRY_COUNT') || '0');
  
  // 刪除重試 Trigger
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === 'retryGenerateWOI') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  
  try {
    const result = generateWOIReportsCore();
    props.deleteProperty('WOI_RETRY_COUNT');
    saveExecutionLog('success', '重試第 ' + retryCount + ' 次成功，已發送 ' + result.emailsSent + ' 封信');
  } catch (e) {
    handleExecutionFailure(e.message);
  }
}

// ==================== 處理執行失敗 ====================
function handleExecutionFailure(errorMessage) {
  const props = PropertiesService.getScriptProperties();
  let retryCount = parseInt(props.getProperty('WOI_RETRY_COUNT') || '0');
  retryCount++;
  
  if (retryCount < DEFAULT_CONFIG.MAX_RETRY) {
    props.setProperty('WOI_RETRY_COUNT', retryCount.toString());
    ScriptApp.newTrigger('retryGenerateWOI')
      .timeBased()
      .after(DEFAULT_CONFIG.RETRY_DELAY_MINUTES * 60 * 1000)
      .create();
    saveExecutionLog('retry', '失敗，' + DEFAULT_CONFIG.RETRY_DELAY_MINUTES + ' 分鐘後重試（第 ' + retryCount + '/' + DEFAULT_CONFIG.MAX_RETRY + ' 次）');
  } else {
    props.deleteProperty('WOI_RETRY_COUNT');
    saveExecutionLog('failed', '重試 ' + DEFAULT_CONFIG.MAX_RETRY + ' 次後仍失敗：' + errorMessage);
  }
}

// ==================== 顯示使用說明 ====================
function showHelp() {
  const ui = SpreadsheetApp.getUi();
  const helpText = 
    '【WOI 報表產生器 使用說明】\n\n' +
    '📋 功能說明：\n' +
    '自動產生三種 WOI 報表（各自獨立 Excel），並可自動 Email 發送。\n\n' +
    '📁 來源檔案（CSV 格式，建議使用樞紐彙總版）：\n' +
    '1. WOI銷售報表.csv\n' +
    '2. 庫存報表.csv\n\n' +
    '📊 產生的三種報表：\n' +
    '1. 原廠配件WOI：銷售(週報=Accy, 抽成類別=原廠週邊) / 庫存(中分類=Accy, 品牌=APPLE/BEATS)\n' +
    '2. 副廠配件WOI：銷售(週報=Accy, 抽成類別=副廠週邊) / 庫存(中分類=Accy, 品牌≠APPLE/BEATS)\n' +
    '3. 原廠主體WOI：銷售(抽成類別=主體) / 庫存(中分類=Phone/Tablet/CPU/Watch/TVBOX, 品牌=APPLE)\n\n' +
    '🔧 共同條件：\n' +
    '• 僅包含 A 開頭的門市代碼\n' +
    '• 排除庫存狀態：展示品、下架\n' +
    '• 無銷無庫存的品項也會顯示\n\n' +
    '📐 WOI = 庫存 / (銷售數量 / (銷售天數 / 7))';
  ui.alert('ℹ️ 使用說明', helpText, ui.ButtonSet.OK);
}

// ==================== 檢查來源檔案 ====================
function checkSourceFiles() {
  const ui = SpreadsheetApp.getUi();
  const config = getConfig();
  try {
    const folder = DriveApp.getFolderById(config.FOLDER_ID);
    const hasSales = folder.getFilesByName(config.SALES_FILE_NAME).hasNext();
    const hasInventory = folder.getFilesByName(config.INVENTORY_FILE_NAME).hasNext();
    
    let msg = '📁 資料夾：' + folder.getName() + '\n';
    msg += '📂 ID：' + config.FOLDER_ID + '\n\n';
    msg += '📊 ' + config.SALES_FILE_NAME + '：' + (hasSales ? '✅ 找到' : '❌ 找不到') + '\n';
    msg += '📦 ' + config.INVENTORY_FILE_NAME + '：' + (hasInventory ? '✅ 找到' : '❌ 找不到') + '\n';
    msg += hasSales && hasInventory ? '\n✅ 來源檔案都已就緒！' : '\n⚠️ 請確認檔案名稱和位置。';
    
    ui.alert('🔍 檢查結果', msg, ui.ButtonSet.OK);
  } catch (e) {
    ui.alert('❌ 錯誤', '無法存取資料夾：' + e.message, ui.ButtonSet.OK);
  }
}

// ==================== 手動執行 ====================
function generateWOIReports() {
  const ui = SpreadsheetApp.getUi();
  try {
    ui.alert('⏳ 開始處理', '正在讀取來源並計算 WOI，請稍候...', ui.ButtonSet.OK);
    const result = generateWOIReportsCore();
    
    let msg = 'WOI 報表已產生！\n\n';
    msg += '📅 銷售天數：' + result.salesDays + ' 天（' + result.weeksInPeriod + ' 週）\n\n';
    msg += '📊 原廠配件WOI：' + result.stats.oemAccessory + ' 筆\n';
    msg += '📊 副廠配件WOI：' + result.stats.thirdPartyAccessory + ' 筆\n';
    msg += '📊 原廠主體WOI：' + result.stats.oemMain + ' 筆\n\n';
    msg += '📁 檔案已存到 Drive\n';
    msg += '✉️ 已發送 ' + result.emailsSent + ' 封信\n';
    msg += '⏱️ 耗時：' + result.duration + ' 秒';
    
    ui.alert('✅ 完成', msg, ui.ButtonSet.OK);
    saveExecutionLog('success', '手動執行成功，已發送 ' + result.emailsSent + ' 封信');
  } catch (e) {
    Logger.log('錯誤：' + e.message + '\n' + e.stack);
    ui.alert('❌ 錯誤', e.message, ui.ButtonSet.OK);
    saveExecutionLog('failed', '手動執行失敗：' + e.message);
  }
}

// ==================== 核心：產生 WOI 報表 ====================
function generateWOIReportsCore() {
  const startTime = new Date();
  const config = getConfig();
  
  Logger.log('開始產生 WOI 報表... 銷售天數：' + config.SALES_DAYS);
  
  // 1. 讀取來源檔案
  const folder = DriveApp.getFolderById(config.FOLDER_ID);
  const salesData = readCSVFile(folder, config.SALES_FILE_NAME);
  const inventoryData = readCSVFile(folder, config.INVENTORY_FILE_NAME);
  
  Logger.log('銷售：' + salesData.length + ' 筆, 庫存：' + inventoryData.length + ' 筆');
  
  // 2. 預處理
  const { filteredSales, filteredInventory } = preprocessData(salesData, inventoryData, config);
  
  // 3. 計算三種 WOI
  const reports = {};
  reports.OEM_ACCESSORY = calculateWOI(filteredSales, filteredInventory, 'OEM_ACCESSORY', config);
  reports.THIRD_PARTY_ACCESSORY = calculateWOI(filteredSales, filteredInventory, 'THIRD_PARTY_ACCESSORY', config);
  reports.OEM_MAIN = calculateWOI(filteredSales, filteredInventory, 'OEM_MAIN', config);
  
  // 4. 判斷是否為自動執行（用於檔名）
  const isAutomatic = !SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  
  // 5. 產生三個獨立 Excel 並發送 Email
  let emailsSent = 0;
  
  for (const typeKey of Object.keys(REPORT_TYPES)) {
    const reportType = REPORT_TYPES[typeKey];
    const data = reports[typeKey];
    
    // 產生獨立 Excel
    const excelFile = createSingleExcelReport(folder, reportType.name, data, isAutomatic);
    
    // 發送 Email
    if (config.EMAIL_ENABLED) {
      const recipientField = reportType.recipientField;
      const recipients = config[recipientFieldToConfigKey(recipientField)];
      
      if (recipients) {
        const emailList = parseEmails(recipients);
        if (emailList.length > 0) {
          const today = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');
          const subject = config.EMAIL_SUBJECT
            .replace('{報表名稱}', reportType.name)
            .replace('{日期}', today);
          const body = config.EMAIL_BODY
            .replace('{報表名稱}', reportType.name)
            .replace('{日期}', today);
          
          const excelBlob = excelFile.getBlob();
          
          emailList.forEach(email => {
            sendEmail(email, subject, body, excelBlob, config);
          });
          
          emailsSent += emailList.length;
          Logger.log(reportType.name + ' 已寄送給 ' + emailList.length + ' 位收件人');
        }
      }
    }
  }
  
  const duration = Math.round((new Date() - startTime) / 1000);
  
  return {
    success: true,
    salesDays: config.SALES_DAYS,
    weeksInPeriod: config.WEEKS_IN_PERIOD.toFixed(2),
    stats: {
      oemAccessory: reports.OEM_ACCESSORY.length,
      thirdPartyAccessory: reports.THIRD_PARTY_ACCESSORY.length,
      oemMain: reports.OEM_MAIN.length
    },
    emailsSent: emailsSent,
    duration: duration
  };
}

// ==================== 收件人欄位對應 ====================
function recipientFieldToConfigKey(field) {
  const map = {
    'oemAccessoryRecipients': 'OEM_ACCESSORY_RECIPIENTS',
    'thirdPartyAccessoryRecipients': 'THIRD_PARTY_ACCESSORY_RECIPIENTS',
    'oemMainRecipients': 'OEM_MAIN_RECIPIENTS'
  };
  return map[field] || field;
}

// ==================== 解析 Email 列表 ====================
function parseEmails(emailStr) {
  if (!emailStr) return [];
  return emailStr.split(/[,;，；\s]+/)
    .map(e => e.trim())
    .filter(e => e && e.includes('@'));
}

// ==================== 發送 Email ====================
function sendEmail(to, subject, body, attachment, config) {
  const options = {
    name: config.SENDER_NAME || 'WOI 報表系統'
  };
  
  if (config.SENDER_EMAIL && config.SENDER_EMAIL.includes('@')) {
    options.from = config.SENDER_EMAIL;
  }
  
  if (attachment) {
    options.attachments = [attachment];
  }
  
  GmailApp.sendEmail(to, subject, body, options);
}

// ==================== 發送測試信（供 UI 呼叫）====================
function sendTestEmail(testEmail, configData) {
  try {
    if (!testEmail || !testEmail.includes('@')) {
      return { success: false, message: '請輸入有效的 Email 地址' };
    }
    
    const config = {
      SENDER_NAME: configData.senderName || 'WOI 報表系統',
      SENDER_EMAIL: configData.senderEmail || ''
    };
    
    const subject = '[WOI報表] 測試信';
    const body = '這是一封測試信，確認 WOI 報表系統的郵件發送功能正常運作。\n\n' +
                 '寄件人名稱：' + config.SENDER_NAME + '\n' +
                 '發送時間：' + Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy/MM/dd HH:mm:ss');
    
    sendEmail(testEmail, subject, body, null, config);
    
    return { success: true, message: '測試信已發送到 ' + testEmail };
  } catch (e) {
    return { success: false, message: '發送失敗：' + e.message };
  }
}

// ==================== 讀取 CSV 檔案 ====================
function readCSVFile(folder, fileName) {
  const files = folder.getFilesByName(fileName);
  if (!files.hasNext()) {
    throw new Error('找不到檔案：' + fileName);
  }
  
  const content = files.next().getBlob().getDataAsString('UTF-8');
  const rows = Utilities.parseCsv(content);
  
  if (rows.length < 2) {
    throw new Error('檔案 ' + fileName + ' 沒有資料');
  }
  
  const headers = rows[0].map(h => h.trim());
  const data = [];
  for (let i = 1; i < rows.length; i++) {
    const row = {};
    for (let j = 0; j < headers.length; j++) {
      row[headers[j]] = (rows[i][j] || '').toString().trim();
    }
    data.push(row);
  }
  return data;
}

// ==================== 預處理資料 ====================
function preprocessData(salesData, inventoryData, config) {
  const filteredSales = salesData.filter(row =>
    (row['分店代碼'] || '').toString().trim().startsWith('A')
  );
  
  const filteredInventory = inventoryData.filter(row => {
    const store = (row['銷售店'] || '').toString().trim();
    const status = (row['狀態'] || '').toString().trim();
    return store.startsWith('A') && !config.EXCLUDED_STATUS.includes(status);
  });
  
  return { filteredSales, filteredInventory };
}

// ==================== 計算 WOI ====================
function calculateWOI(salesData, inventoryData, reportType, config) {
  let salesFilter, inventoryFilter;
  
  switch (reportType) {
    case 'OEM_ACCESSORY':
      salesFilter = row => (row['週報'] || '').trim().toUpperCase() === 'ACCY' && (row['抽成類別'] || '').trim() === '原廠週邊';
      inventoryFilter = row => (row['中分類'] || '').trim().toUpperCase() === 'ACCY' && config.APPLE_BRANDS.includes((row['品牌'] || '').trim().toUpperCase());
      break;
    case 'THIRD_PARTY_ACCESSORY':
      salesFilter = row => (row['週報'] || '').trim().toUpperCase() === 'ACCY' && (row['抽成類別'] || '').trim() === '副廠週邊';
      inventoryFilter = row => (row['中分類'] || '').trim().toUpperCase() === 'ACCY' && !config.APPLE_BRANDS.includes((row['品牌'] || '').trim().toUpperCase());
      break;
    case 'OEM_MAIN':
      salesFilter = row => (row['抽成類別'] || '').trim() === '主體';
      inventoryFilter = row => {
        const mid = (row['中分類'] || '').trim().toUpperCase();
        const brand = (row['品牌'] || '').trim().toUpperCase();
        return config.MAIN_CATEGORIES.some(c => c.toUpperCase() === mid) && brand === 'APPLE';
      };
      break;
    default:
      throw new Error('未知的報表類型：' + reportType);
  }
  
  const fSales = salesData.filter(salesFilter);
  const fInventory = inventoryData.filter(inventoryFilter);
  
  // 銷售 Map
  const salesMap = {};
  fSales.forEach(row => {
    const code = (row['進銷碼'] || '').trim();
    const store = (row['分店代碼'] || '').trim();
    const key = code + '|' + store;
    if (!salesMap[key]) {
      salesMap[key] = {
        週報: (row['週報'] || '').trim(), 小分類: (row['小分類'] || '').trim(),
        系列: (row['系列'] || '').trim(), 進銷碼: code,
        品名: (row['進銷碼名稱'] || '').trim(), 品牌: (row['商品品牌'] || '').trim(),
        門市代碼: store, 銷售數量: 0
      };
    }
    salesMap[key].銷售數量 += parseFloat(row['數量']) || 0;
  });
  
  // 庫存 Map
  const inventoryMap = {};
  fInventory.forEach(row => {
    const code = (row['型號'] || '').trim();
    const store = (row['銷售店'] || '').trim();
    const key = code + '|' + store;
    if (!inventoryMap[key]) {
      inventoryMap[key] = {
        週報: (row['中分類'] || '').trim(), 小分類: (row['小分類'] || '').trim(),
        系列: (row['系列'] || '').trim(), 進銷碼: code,
        品名: (row['型號名稱'] || '').trim(), 品牌: (row['品牌'] || '').trim(),
        門市代碼: store, 庫存數量: 0
      };
    }
    inventoryMap[key].庫存數量 += parseFloat(row['數量']) || 0;
  });
  
  // 收集產品資訊
  const allProducts = new Map();
  Object.values(salesMap).forEach(s => {
    if (!allProducts.has(s.進銷碼)) allProducts.set(s.進銷碼, { 週報: s.週報, 小分類: s.小分類, 系列: s.系列, 品名: s.品名, 品牌: s.品牌 });
  });
  Object.values(inventoryMap).forEach(inv => {
    if (!allProducts.has(inv.進銷碼)) allProducts.set(inv.進銷碼, { 週報: inv.週報, 小分類: inv.小分類, 系列: inv.系列, 品名: inv.品名, 品牌: inv.品牌 });
  });
  
  // 收集門市
  const allStores = new Set();
  Object.keys(salesMap).forEach(k => allStores.add(k.split('|')[1]));
  Object.keys(inventoryMap).forEach(k => allStores.add(k.split('|')[1]));
  
  // 完整組合
  const allKeys = new Set();
  Object.keys(salesMap).forEach(k => allKeys.add(k));
  Object.keys(inventoryMap).forEach(k => allKeys.add(k));
  allProducts.forEach((_, code) => {
    allStores.forEach(store => allKeys.add(code + '|' + store));
  });
  
  // 計算 WOI
  const result = [];
  allKeys.forEach(key => {
    const [code, store] = key.split('|');
    const sale = salesMap[key];
    const inv = inventoryMap[key];
    const prod = allProducts.get(code);
    
    const stock = inv ? inv.庫存數量 : 0;
    const qty = sale ? sale.銷售數量 : 0;
    const weekly = qty / config.WEEKS_IN_PERIOD;
    
    let woi;
    if (weekly > 0) { woi = stock / weekly; }
    else if (stock > 0) { woi = 999; }
    else { woi = 0; }
    
    result.push({
      週報: sale ? sale.週報 : (inv ? inv.週報 : (prod ? prod.週報 : '')),
      小分類: sale ? sale.小分類 : (inv ? inv.小分類 : (prod ? prod.小分類 : '')),
      系列: sale ? sale.系列 : (inv ? inv.系列 : (prod ? prod.系列 : '')),
      進銷碼: code,
      品名: sale ? sale.品名 : (inv ? inv.品名 : (prod ? prod.品名 : '')),
      門市庫存: stock,
      週銷數量: Math.round(weekly * 100) / 100,
      WOI: Math.round(woi * 100) / 100,
      品牌: sale ? sale.品牌 : (inv ? inv.品牌 : (prod ? prod.品牌 : '')),
      門市代碼: store
    });
  });
  
  result.sort((a, b) => a.門市代碼 !== b.門市代碼 ? a.門市代碼.localeCompare(b.門市代碼) : a.進銷碼.localeCompare(b.進銷碼));
  return result;
}

// ==================== 建立單一 Excel 報表 ====================
function createSingleExcelReport(folder, reportName, data, isAutomatic) {
  const today = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyyMMdd');
  let fileName;
  
  if (isAutomatic) {
    fileName = reportName + '_' + today + '.xlsx';
    // 刪除同名舊檔
    const existing = folder.getFilesByName(fileName);
    while (existing.hasNext()) existing.next().setTrashed(true);
  } else {
    const timestamp = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyyMMdd_HHmm');
    fileName = reportName + '_' + timestamp + '.xlsx';
  }
  
  // 建立暫存 Google Sheets
  const tempSS = SpreadsheetApp.create('temp_' + reportName + '_' + Date.now());
  const tempFileId = tempSS.getId();
  
  try {
    const sheet = tempSS.getSheets()[0];
    sheet.setName(reportName);
    
    const headers = ['週報', '小分類', '系列', '進銷碼', '品名', '門市庫存', '週銷數量', 'WOI', '品牌', '門市代碼'];
    
    // 標題
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setFontWeight('bold')
      .setBackground('#4285F4')
      .setFontColor('white')
      .setHorizontalAlignment('center');
    
    if (data.length > 0) {
      // 純文字格式
      sheet.getRange(2, 4, data.length, 1).setNumberFormat('@');
      sheet.getRange(2, 10, data.length, 1).setNumberFormat('@');
      
      const values = data.map(row => [
        row.週報, row.小分類, row.系列, String(row.進銷碼), row.品名,
        row.門市庫存, row.週銷數量, row.WOI, row.品牌, String(row.門市代碼)
      ]);
      sheet.getRange(2, 1, values.length, headers.length).setValues(values);
      
      // 數字格式
      sheet.getRange(2, 6, data.length, 1).setNumberFormat('#,##0');
      sheet.getRange(2, 7, data.length, 1).setNumberFormat('#,##0.00');
      sheet.getRange(2, 8, data.length, 1).setNumberFormat('#,##0.00');
      
      // WOI 條件格式
      const woiRange = sheet.getRange(2, 8, data.length, 1);
      sheet.setConditionalFormatRules([
        SpreadsheetApp.newConditionalFormatRule().whenNumberEqualTo(999).setBackground('#ef9a9a').setRanges([woiRange]).build(),
        SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(8).setBackground('#ffcdd2').setRanges([woiRange]).build(),
        SpreadsheetApp.newConditionalFormatRule().whenNumberBetween(4, 8).setBackground('#fff9c4').setRanges([woiRange]).build(),
        SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(2).setBackground('#c8e6c9').setRanges([woiRange]).build()
      ]);
      
      sheet.getRange(1, 1, data.length + 1, headers.length).createFilter();
    }
    
    // 欄寬
    [80, 120, 180, 140, 350, 80, 80, 60, 100, 80].forEach((w, i) => sheet.setColumnWidth(i + 1, w));
    sheet.setFrozenRows(1);
    
    SpreadsheetApp.flush();
    
    // 匯出 Excel
    const url = 'https://docs.google.com/spreadsheets/d/' + tempFileId + '/export?format=xlsx';
    const response = UrlFetchApp.fetch(url, {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true
    });
    
    if (response.getResponseCode() !== 200) {
      throw new Error('匯出 Excel 失敗：' + response.getContentText());
    }
    
    const excelBlob = response.getBlob().setName(fileName);
    const excelFile = folder.createFile(excelBlob);
    
    Logger.log('已建立：' + excelFile.getName());
    return excelFile;
    
  } finally {
    DriveApp.getFileById(tempFileId).setTrashed(true);
  }
}












