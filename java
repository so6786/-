function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate().setTitle('まなびアプリ').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* === 1. ログイン関連 (クラス一覧取得ロジックを変更) === */

// ★変更: シート内の全てのクラスIDを、usersシートとclassesシートの両方から収集して重複なく返す関数
function getAllClasses() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const classSet = new Set(); 

  // 1. usersシートのクラスIDを収集
  const userSheet = ss.getSheetByName('users');
  if (userSheet && userSheet.getLastRow() >= 2) {
    // F列(class_id)をすべて取得
    const data = userSheet.getRange(2, 6, userSheet.getLastRow() - 1, 1).getValues();
    data.forEach(row => {
      const str = String(row[0]);
      if (str) {
        str.split(',').forEach(c => {
          const cleanName = c.trim();
          if(cleanName) classSet.add(cleanName);
        });
      }
    });
  }

  // 2. classesシートのクラスIDを収集 (★新規追加)
  const classListSheet = ss.getSheetByName('classes');
  if (classListSheet && classListSheet.getLastRow() >= 2) {
    // A列(class_id)をすべて取得
    const classData = classListSheet.getRange(2, 1, classListSheet.getLastRow() - 1, 1).getValues();
    classData.forEach(row => {
        const cleanName = String(row[0]).trim();
        if(cleanName) classSet.add(cleanName);
    });
  }

  // 配列にして並び替えて返す
  return Array.from(classSet).sort();
}


function loginUser(id, password) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('users');
    if (!sheet) return { success: false, message: 'システムエラー' };
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: false, message: 'ユーザー未登録' };

    const data = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
    let rowIndex = -1;
    const user = data.find((row, index) => {
      if(String(row[0]) === String(id) && String(row[1]) === String(password)) {
        rowIndex = index + 2; return true;
      }
      return false;
    });
    
    if (user) {
      const token = Utilities.getUuid();
      sheet.getRange(rowIndex, 5).setValue(token);

      const role = user[3];
      let classList = [];

      // ★変更: adminならgetAllClasses()を呼び出す
      if (role === 'admin') {
        classList = getAllClasses(); 
      } else {
        const classStr = String(user[5]);
        classList = classStr.split(',').map(s => s.trim()).filter(s => s !== "");
      }

      return { 
        success: true, name: user[2], role: role, classList: classList, url: ss.getUrl(), token: token
      };
    } else {
      return { success: false, message: 'IDまたはパスワードが違います' };
    }
  } catch (e) {
    return { success: false, message: 'エラー: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function resumeSession(token) {
  if (!token) return { success: false };
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('users');
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { success: false };

  const data = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  const user = data.find(row => String(row[4]) === String(token));

  if (user) {
    const role = user[3];
    let classList = [];

    // ★変更: adminならgetAllClasses()を呼び出す
    if (role === 'admin') {
      classList = getAllClasses();
    } else {
      const classStr = String(user[5]);
      classList = classStr.split(',').map(s => s.trim()).filter(s => s !== "");
    }

    return { 
      success: true, name: user[2], role: role, classList: classList, url: ss.getUrl() 
    };
  } else {
    return { success: false };
  }
}

/* === 2. ドリル関連 (変更なし) === */

function getDrillMenu() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('questions');
  if (!sheet || sheet.getLastRow() < 2) return {};

  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  const menu = {};
  
  data.forEach(row => {
    const subject = String(row[0]);
    const unit = String(row[1]);
    if (!subject || !unit) return;
    if (!menu[subject]) menu[subject] = [];
    if (!menu[subject].includes(unit)) menu[subject].push(unit);
  });
  return menu;
}

function getDrillQuestions(targetSubject, targetUnit) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('questions');
  if (!sheet || sheet.getLastRow() < 2) return [];
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues();
  const filtered = data.filter(row => String(row[0]) === targetSubject && String(row[1]) === targetUnit);

  return filtered.map(row => ({
    question: row[2], answer: row[3], explanation: row[4]
  }));
}

/* === 3. チャット関連 (変更なし) === */

// テキストメッセージ送信
function submitCard(name, content, classId) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('submissions');
  if (!sheet) return [];
  const date = new Date();
  sheet.appendRow([name, content, date, classId, ""]);
  return getSubmissions(classId);
}

// ファイルアップロードと送信処理
function uploadFileAndSubmitChat(fileBlob, fileName, name, classId) {
  try {
    const folder = DriveApp.getFolderById(UPLOAD_FOLDER_ID);
    const file = folder.createFile(fileBlob).setName(fileName);
    file.setSharing(DriveApp.Access.ANYONE, DriveApp.Permission.VIEW);
    const fileUrl = file.getUrl();
    
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('submissions');
    const date = new Date();
    const chatContent = `[ファイル送信: ${fileName}]`;
    sheet.appendRow([name, chatContent, date, classId, fileUrl]);
    
    return getSubmissions(classId);

  } catch (e) {
    Logger.log("File Upload Error: " + e.message);
    return getSubmissions(classId); 
  }
}

// 5列(A-E)取得するように修正済み
function getSubmissions(classId) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('submissions');
  if (!sheet || sheet.getLastRow() < 2) return [];
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues(); 
  const filteredData = data.filter(row => String(row[3]) === String(classId));
  
  return filteredData.map(row => {
    let dateStr = (row[2] instanceof Date) ? Utilities.formatDate(row[2], Session.getScriptTimeZone(), 'MM/dd HH:mm') : String(row[2]);
    return { 
      name: String(row[0]), 
      content: String(row[1]), 
      date: dateStr,
      fileUrl: String(row[4]) || null 
    };
  });
}
