// --- ▼【要設定】ユーザーが設定する項目 ▼ ---

const SLACK_WEBHOOK_URL = 'https://hooks.slack.com/services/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';
const SUPERVISOR_ROLE_NAME = 'UX';

const MEMBER_SHEET_INFO = {
  ID: '1uNGzW1KKoEu8WznIHTS9j3m6DQonMv_mDIz3tNT7yhY',
  NAME: '【6期】名簿'
};
const MEMBER_SHEET_COLUMNS = {
  NAME: 3,
  SLACK_ID: 2,
  ROLE: 4
};
const TASK_SHEET_LAYOUT = {
  STAFF_NAME_COLUMN: 4,
  TASK_START_COLUMN: 5,
  CHECKBOX_START_COLUMN: 5,
  TASK_NAME_ROW: 4,
  DEADLINE_ROW: 5,
  FILE_URL_ROW: 6,
  STAFF_START_ROW: 7
};

// アサインされていないエンター自動通知機能（今回は未実装）
const ENTER_SHEET = {
  ID: '',
  NAME: '',
  ENTER_NAME_COLUMN: 3,
  MENTOR_NAME_COLUMN: 5,
  REGISTERED_AT_COLUMN: 36,
  IS_MENTOR_CHECKBOX_COLUMN: 37
};
// --- ▲ 設定はここまで ▲ ---


// ========== 以下、プログラム本体 ==========

/**
 * @overview このスクリプト全体のメインとなる統括関数です。
 * 時間ベースのトリガーでは、この関数を1つだけ呼び出すように設定してください。
 */
function DailyChecks() {
  allchecks(false);
}

function allchecks(isTestMode = false) {
  try {
    // Step 1: 必要な情報をすべてのスプレッドシートから一括で取得
    const memberData = getMemberData();
    const taskSheetsData = getTaskSheetsData();

    // Step 2: 取得したデータを元に、通知内容をメモリ上で高速に処理・集計
    const taskReminders = collectTaskReminders(taskSheetsData, memberData.map);

    // Step 3: 集計した情報を元に、投稿するメインのメッセージを作成
    let finalMessage = formatFinalMessage(taskReminders, memberData);

    // Step 4: 通知すべき内容があれば、フッターを連結し、最後にSlackへ1回だけ投稿
    if (finalMessage) {
      // ★★★ フッターメッセージを連結 ★★★
      const followUpMessage = `\n-----------------------------------\nお仕事の確認・依頼は、<https://docs.google.com/spreadsheets/d/1Ra_ZqUi7ibu1BwiHjw1Z5YTEzFIFq80EYdc_fKfMlTA/edit?usp=sharing|お仕事管理シート>に記入してください。\n定例資料は、 <https://docs.google.com/document/d/1DPXQccmy1mElVFzINfiJrht4PTCOwy2TMCUCetXaEyk/edit?usp=drive_link|6期_大阪_全体定例>に格納されています。`;
      finalMessage += followUpMessage;
      
      if (isTestMode) {
        // テストモードがtrueなら、Slackに送信せずログに出力
        Logger.log('--- ▼▼▼ [テストモード] Slackに送信される最終メッセージ ▼▼▼ ---');
        Logger.log(finalMessage);
        Logger.log('--- ▲▲▲ [テストモード] 最終メッセージここまで ▲▲▲ ---');
      } else {
        // 通常時（トリガー実行時）はSlackに送信
        sendSlackMessage(finalMessage);
      }
    } else {
      Logger.log('通知対象のタスクやエンターはありませんでした。');
    }
  } catch (e) {
    console.error(`dailyChecksの実行中にエラーが発生しました: ${e.message}`);
  }
}


// --- Step 1: データ取得用の関数群 ---

function getMemberData() {
  const spreadsheet = SpreadsheetApp.openById(MEMBER_SHEET_INFO.ID);
  const sheet = spreadsheet.getSheetByName(MEMBER_SHEET_INFO.NAME);
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  
  const memberMap = {};
  const supervisors = [];
  
  for (const row of values) {
    const name = String(row[MEMBER_SHEET_COLUMNS.NAME - 1]).trim().replace(/\s+/g, '');
    const slackId = row[MEMBER_SHEET_COLUMNS.SLACK_ID - 1];
    const role = row[MEMBER_SHEET_COLUMNS.ROLE - 1];
    if (name && slackId) {
      memberMap[name] = slackId;
      if (role === SUPERVISOR_ROLE_NAME) supervisors.push(slackId);
    }
  }
  return { map: memberMap, supervisors: supervisors };
}

function getTaskSheetsData() {
  const allSheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();
  const targetSheets = allSheets.filter(sheet => /^\d{1,2}月$/.test(sheet.getName()));
  
  const sheetsData = {};
  for (const sheet of targetSheets) {
    if(sheet.getLastRow() > 1) { 
      sheetsData[sheet.getName()] = sheet.getDataRange().getValues();
    }
  }
  return sheetsData;
}

// --- Step 2: データ加工・集計用の関数群 ---

function collectTaskReminders(sheetsData, memberMap) {
  const reminders = {}; 
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const sevenDaysLater = new Date(today); sevenDaysLater.setDate(today.getDate() + 7);
  const threeDaysLater = new Date(today); threeDaysLater.setDate(today.getDate() + 3);

  for (const sheetName in sheetsData) {
    const data = sheetsData[sheetName];
    if (data.length < TASK_SHEET_LAYOUT.STAFF_START_ROW) continue;
    
    const dataRowStartIndex = TASK_SHEET_LAYOUT.STAFF_START_ROW - 1;

    for (let col = TASK_SHEET_LAYOUT.TASK_START_COLUMN - 1; col < data[0].length; col++) {
      const deadlineValue = data[TASK_SHEET_LAYOUT.DEADLINE_ROW - 1][col];
      if (!deadlineValue || !(deadlineValue instanceof Date)) continue;

      const deadline = new Date(deadlineValue);
      deadline.setHours(0, 0, 0, 0);
      
      let messageType = '';
      if (deadline.getTime() === sevenDaysLater.getTime()) messageType = '1週間前';
      else if (deadline.getTime() === threeDaysLater.getTime()) messageType = '3日前';
      else if (deadline.getTime() === today.getTime()) messageType = '本日締切';

      if (messageType) {
        const taskName = data[TASK_SHEET_LAYOUT.TASK_NAME_ROW - 1][col];
        const fileUrl = data[TASK_SHEET_LAYOUT.FILE_URL_ROW - 1][col];
        const taskKey = `${taskName} (${sheetName})`;
        reminders[taskKey] = { type: messageType, fileUrl: fileUrl, incomplete: [] };
        
        const checkboxColIndex = col;

        for (let rowIdx = dataRowStartIndex; rowIdx < data.length; rowIdx++) {
            const rowData = data[rowIdx];
            if(!rowData || rowData.length <= checkboxColIndex) continue; 
            const isChecked = rowData[checkboxColIndex];
            if (isChecked !== true) {
                const staffName = String(rowData[TASK_SHEET_LAYOUT.STAFF_NAME_COLUMN - 1]).trim().replace(/\s+/g, '');
                if (staffName && memberMap[staffName]) {
                    reminders[taskKey].incomplete.push(`<@${memberMap[staffName]}>`);
                }
            }
        }
        if(reminders[taskKey].incomplete.length === 0){
          delete reminders[taskKey];
        }
      }
    }
  }
  return reminders;
}

// --- Step 3: メッセージ整形用の関数 ---

function formatFinalMessage(reminders, memberData) {
  const reminderCount = Object.keys(reminders).length;
  
  if (reminderCount === 0) {
    return null;
  }

  let messageParts = [`🔔 ${'\u200B'}*本日のリマインダー*`];

  if (reminderCount > 0) {
    let taskText = '\n*▼ お仕事関連*';
    for(const taskKey in reminders){
      const reminder = reminders[taskKey];
      taskText += `\n📅 ${'\u200B'}*${reminder.type}*${'\u200B'}: ${taskKey}`;
      if(reminder.fileUrl){
        taskText += `\n> <${reminder.fileUrl}|関連ファイル>`;
      }
      taskText += `\n担当:\n ${reminder.incomplete.join(', ')}`;
    }
    messageParts.push(taskText);
  }
  
  return messageParts.join('\n');
}

// --- Step 4: Slack通知用の共通関数 ---
/**
 * @overview Incoming Webhook URL を使ってSlackにメッセージを送信します。
 * @param {string} unusedChannelId - Webhook URLにチャンネル情報が含まれるため、この引数は使用されません。
 * @param {string} message - 送信するメッセージ本文。
 */
function sendSlackMessage(message) {
  if (!message || !SLACK_WEBHOOK_URL) return;
  
  const payload = {
    text: message,
    mrkdwn: true
  };
  
  const options = {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload)
  };
  
  try {
    UrlFetchApp.fetch(SLACK_WEBHOOK_URL, options);
  } catch (e) {
    console.error(`Slack通知の送信に失敗しました: ${e.message}`);
  }
}

// --- ▼▼▼ テスト用の関数 ▼▼▼ ---

function test_DailyChecks() {
  Logger.log('---【テスト実行】DailyChecks をテストモードで起動します ---');
  allchecks(true); // isTestModeをtrueにして呼び出す
  Logger.log('---【テスト実行】完了 ---');
}