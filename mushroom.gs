

// 定義工作表名稱
const SHEET_MEMBERS = 'Members';
const SHEET_RECORDS = 'Records';

// 網頁進入點
function doGet(e) {
  // 將 index.html 作為網頁輸出，並設定 X-Frame-Options 允許嵌入
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('打菇邀請紀錄系統')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// 初始化工作表 (如果沒有建表，可以執行此函式自動建立)
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  if (!ss.getSheetByName(SHEET_MEMBERS)) {
    const sheet = ss.insertSheet(SHEET_MEMBERS);
    sheet.appendRow(['成員名稱', '建立時間']);
    // 放入一些範例資料
    sheet.appendRow(['張三', new Date()]);
    sheet.appendRow(['李四', new Date()]);
    sheet.appendRow(['王五', new Date()]);
  }
  
  if (!ss.getSheetByName(SHEET_RECORDS)) {
    const sheet = ss.insertSheet(SHEET_RECORDS);
    sheet.appendRow(['時間戳記', '成員名稱', '出現日期']);
  }
}

// [API] 取得成員名單 (供前端 Autocomplete 使用)
function getMembers() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_MEMBERS);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  // 移除標題列，只回傳名稱陣列
  data.shift(); 
  return data.map(row => row[0]).filter(name => name !== '');
}

// [API] 儲存紀錄
function saveRecord(memberName, dateStr) {
  if (!memberName || !dateStr) {
    throw new Error('名稱與日期不能為空');
  }
  
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let recordsSheet = ss.getSheetByName(SHEET_RECORDS);
  let membersSheet = ss.getSheetByName(SHEET_MEMBERS);
  
  // 1. 寫入紀錄
  recordsSheet.appendRow([new Date(), memberName, dateStr]);
  
  // 2. 檢查成員是否在 Members 表中，若沒有則自動加入 (防呆機制)
  const existingMembers = getMembers();
  if (!existingMembers.includes(memberName)) {
    membersSheet.appendRow([memberName, new Date()]);
  }
  
  return true;
}

// [API] 取得彙整紀錄 (供前端查詢頁面使用)
function getSummary() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_RECORDS);
  if (!sheet) return [];
  
  const data = sheet.getDataRange().getDisplayValues();
  data.shift(); // 移除標題列
  
  const summaryMap = {};
  
  // 整理資料：計算次數與收集日期
  data.forEach(row => {
    const name = row[1];
    const date = row[2];
    
    if (!name) return;
    
    if (!summaryMap[name]) {
      summaryMap[name] = {
        name: name,
        count: 0,
        dates: []
      };
    }
    
    summaryMap[name].count += 1;
    summaryMap[name].dates.push(date);
  });
  
  // 將 Object 轉為 Array 並依照次數排序 (高到低)
  const summaryArray = Object.values(summaryMap);
  summaryArray.sort((a, b) => b.count - a.count);
  
  return summaryArray;
}

/**
 * [API] 處理 POST 請求
 * 接收格式："{name} 正向您求救參加蘑菇挑戰。 20260414160815"
 */
function doPost(e) {
  try {
    // 取得 POST 請求的內容
    const rawContent = e.postData.contents;
    
    if (!rawContent) {
      throw new Error('請求內容為空');
    }

    // 1. 資料清理：使用 split 或正規表達式提取名稱
    // 假設格式固定為 "{名稱} 正向您求救..."
    const memberName = rawContent.split(' 正向您求救')[0].trim();

    // 2. 抓取當下的日期
    // 格式化為 YYYY/MM/DD，與一般試算表日期格式一致
    const now = new Date();
    const dateStr = Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyy-MM-dd");

    // 3. 調用現有的 saveRecord 寫入紀錄
    saveRecord(memberName, dateStr);

    // 回傳成功訊息
    return ContentService.createTextOutput(JSON.stringify({
      status: 'success',
      message: '紀錄已儲存',
      data: { name: memberName, date: dateStr }
    })).setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    // 錯誤處理
    return ContentService.createTextOutput(JSON.stringify({
      status: 'error',
      message: error.message
    })).setMimeType(ContentService.MimeType.JSON);
  }
}