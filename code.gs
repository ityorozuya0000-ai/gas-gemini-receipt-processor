// ==========================================
// 1. エントリーポイント (Webアプリ / ID取得)
// ==========================================

/**
 * WebアプリのUI（index.html）を提供します。
 */
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('レシート読み取りアプリ')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

/**
 * 現在スクリプトがバインドされているスプレッドシートのIDを取得します。
 */
function getActiveSpreadsheetId() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) return ss.getId();
  } catch (e) {
    console.error("ID取得エラー: " + e.toString());
  }
  return null;
}

/**
 * 権限承認を強制的にトリガーするための関数。エディタから実行してください。
 */
function forceAuth() {
  DriveApp.getRootFolder();
  SpreadsheetApp.getActiveSpreadsheet();
  DocumentApp.create('AuthTrigger');
  UrlFetchApp.fetch('https://google.com');
}

// ==========================================
// 2. メイン処理 (ファイル読み取り〜記帳)
// ==========================================

/**
 * フロントエンドからファイルを受け取り、OCR処理と書き込みを統合実行します。
 */
function processReceiptFile(fileObject, spreadsheetId, ocrMethod, geminiApiKey, transactionType) {
  try {
    if (!spreadsheetId) throw new Error("スプレッドシートIDが指定されていません。");

    // ファイルのデコード
    const base64Data = fileObject.data.split(',')[1];
    const blob = Utilities.newBlob(Utilities.base64Decode(base64Data), fileObject.mimeType, fileObject.fileName);

    // OCR処理
    let text = (ocrMethod === 'gemini') 
      ? getTextFromGemini(blob, geminiApiKey, transactionType) 
      : getTextFromBlob(blob);
    
    if (!text) throw new Error("テキストを抽出できませんでした。");

    // 解析と保存
    const receiptData = parseReceiptText(text);
    receiptData.shopName = receiptData.shopName || extractShopName(text);
    writeToSpreadsheet(receiptData, spreadsheetId, transactionType);

    return { success: true, message: `[${fileObject.fileName}] の情報を書き込みました。`, data: receiptData };
  } catch (e) {
    console.error(`処理エラー: ${e.toString()}`);
    return { success: false, message: `[${fileObject.fileName}] 処理中にエラー: ${e.message}` };
  }
}

// ==========================================
// 3. OCR / AI 連携 (Google Drive / Gemini)
// ==========================================

/**
 * Google DriveのOCR機能を使ってBlobからテキストを抽出します。
 */
function getTextFromBlob(blob) {
  const resource = { title: blob.getName(), mimeType: blob.getContentType() };
  const options = { ocr: true, ocrLanguage: 'ja' };

  let docFile, retries = 3;
  while (retries > 0) {
    try {
      docFile = Drive.Files.insert(resource, blob, options);
      break;
    } catch (e) {
      if (retries-- > 0 && e.toString().match(/rate limit|403|500/)) {
        Utilities.sleep(2000);
        continue;
      }
      throw e;
    }
  }

  const doc = DocumentApp.openById(docFile.id);
  const text = doc.getBody().getText();
  Drive.Files.remove(docFile.id);
  return text;
}

/**
 * Gemini APIを使ってBlobから情報を抽出します。
 */
function getTextFromGemini(blob, geminiApiKey, transactionType) {
  if (!geminiApiKey) throw new Error("Gemini APIキーが未設定です。");

  const typeLabel = transactionType === 'income' ? "【入金/収入書類】" : "【受領書/支出レシート】";
  const PROMPT = `あなたは会計処理のプロフェッショナルです。解析対象は${typeLabel}です。画像から情報を抽出し、必ず以下のJSON形式のみを返してください。説明文や挨拶は一切不要です。\n\n{\n  "date": "YYYY/MM/DD",\n  "shopName": "相手先名/店名",\n  "totalPrice": 合計金額(数値)\n}\n\n解析不能な項目は null にしてください。`;

  const requestBody = {
    contents: [{ parts: [{ text: PROMPT }, { inline_data: { mime_type: blob.getContentType(), data: Utilities.base64Encode(blob.getBytes()) } }] }]
  };

  const options = {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(requestBody),
    muteHttpExceptions: true
  };

  const API_ENDPOINT = `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=${geminiApiKey}`;
  
  let lastError, maxRetries = 3;
  for (let attempt = 1; attempt <= maxRetries; attempt++) {
    try {
      const response = UrlFetchApp.fetch(API_ENDPOINT, options);
      const jsonResponse = JSON.parse(response.getContentText());

      if (response.getResponseCode() === 200 && !jsonResponse.error) {
        return jsonResponse.candidates[0].content.parts[0].text;
      }
      lastError = jsonResponse.error ? jsonResponse.error.message : response.getContentText();
      if (attempt < maxRetries) Utilities.sleep(2000 * attempt);
    } catch (e) {
      lastError = e.toString();
      if (attempt < maxRetries) Utilities.sleep(2000 * attempt);
    }
  }

  if (lastError && lastError.match(/Quota exceeded|exceeded your current quota/i)) {
    throw new Error("Gemini APIの制限回数に到達しました。2分ほど待機して再度お試しください。");
  }
  throw new Error("Gemini APIエラー: " + lastError);
}

// ==========================================
// 4. データ解析 (Parser)
// ==========================================

/**
 * OCRテキストから日付、金額、店名をパースします。
 */
function parseReceiptText(text) {
  let date = null, totalPrice = null, shopName = null;

  try {
    let cleanText = text;
    const jsonMatch = text.match(/\{[\s\S]*\}/);
    if (jsonMatch) cleanText = jsonMatch[0];
    
    const json = JSON.parse(cleanText);
    date = json.date;
    totalPrice = parseInt(String(json.totalPrice).replace(/[^0-9]/g, ''), 10);
    shopName = json.shopName;

    // 補完処理
    if (!date || !totalPrice || !shopName) {
      const flat = JSON.stringify(json);
      if (!date) {
        const m = flat.match(/(\d{4})[年./-](\d{1,2})[月./-](\d{1,2})/);
        if (m) date = `${m[1]}/${m[2]}/${m[3]}`;
      }
      if (!totalPrice) {
        const prices = Array.from(flat.matchAll(/(?:合計|¥)\s*([\d,]+)/g), m => parseInt(m[1].replace(/,/g, ''), 10));
        if (prices.length) totalPrice = Math.max(...prices);
      }
    }
  } catch (e) {
    // フォールバック: 正規表現解析
    const dm = text.match(/(\d{4})[年./-](\d{1,2})[月./-](\d{1,2})/);
    if (dm) date = `${dm[1]}/${dm[2]}/${dm[3]}`;

    const prices = Array.from(text.matchAll(/(?:合計|¥)\s*([\d,]+)/g), m => parseInt(m[1].replace(/,/g, ''), 10));
    if (prices.length) totalPrice = Math.max(...prices);

    const sm = text.match(/株式会社.+|.+店\b|.+ストア\b|.+マーケット\b/);
    if (sm) shopName = sm[0].trim();
  }

  return { date, totalPrice, shopName };
}

/**
 * 店名が不明な場合のフォールバック抽出。
 */
function extractShopName(text) {
  try {
    const jsonMatch = text.match(/\{[\s\S]*\}/);
    if (jsonMatch) {
      const json = JSON.parse(jsonMatch[0]);
      if (json.shopName) return json.shopName;
    }
  } catch (e) {}
  return text.split('\n')[0].trim();
}

// ==========================================
// 5. スプレッドシート操作 (Sheets)
// ==========================================

/**
 * 表示用のシートデータを取得します。
 */
function getSheetData(spreadsheetId) {
  try {
    if (!spreadsheetId) throw new Error("ID未指定");
    Utilities.sleep(1500); 
    
    const sheet = SpreadsheetApp.openById(spreadsheetId).getSheets()[0];
    const data = sheet.getDataRange().getDisplayValues();
    return { success: true, data: (data.length === 1 && data[0][0] === "") ? [] : data };
  } catch (e) {
    return { success: false, message: e.message, data: [] };
  }
}

/**
 * データを末尾に追加し、残高を更新します。
 */
function writeToSpreadsheet(data, spreadsheetId, transactionType) {
  const sheet = SpreadsheetApp.openById(spreadsheetId).getSheets()[0]; 

  if (sheet.getRange("A1").getValue() === "") {
    sheet.appendRow(['年月日', '科目', '摘要', '収入金額', '支払金額', '差引残高', '備考']);
  }
  
  const lastRow = sheet.getLastRow();
  const prevBalance = lastRow > 1 ? (Number(sheet.getRange(lastRow, 6).getValue()) || 0) : 0;
  const price = Number(data.totalPrice) || 0;
  const income = transactionType === 'income' ? price : 0;
  const expense = transactionType === 'expense' ? price : 0;

  sheet.appendRow([data.date, '', data.shopName, income || '', expense || '', prevBalance + income - expense, '']);
  SpreadsheetApp.flush();
}

/**
 * 全行の残高を再計算します。
 */
function recalculateBalances(spreadsheetId) {
  try {
    const sheet = SpreadsheetApp.openById(spreadsheetId).getSheets()[0];
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { success: true, message: "データなし" };

    const range = sheet.getRange(1, 1, lastRow, 7);
    const values = range.getValues();
    let balance = 0;
    
    for (let i = 1; i < values.length; i++) {
      balance += (Number(values[i][3]) || 0) - (Number(values[i][4]) || 0);
      values[i][5] = balance;
    }
    
    range.setValues(values);
    SpreadsheetApp.flush();
    return { success: true, message: "再計算完了" };
  } catch (e) {
    return { success: false, message: "再計算エラー: " + e.message };
  }
}
