/**
 * @OnlyCurrentDoc
 */

// ▼▼▼【設定】▼▼▼
const SCRIPT_PROPERTIES = PropertiesService.getScriptProperties();
const ASANA_PERSONAL_ACCESS_TOKEN = SCRIPT_PROPERTIES.getProperty('ASANA_PERSONAL_ACCESS_TOKEN');
// ▲▲▲【設定】▲▲▲

/**
 * スプレッドシートを開いたときにカスタムメニューを追加します。
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Asana連携')
    .addItem('マイタスクを取得・更新', 'fetchAsanaMyTasks')
    .addToUi();
}

/**
 * 指定されたシートにタスクデータを書き込み、フィルタを適用するヘルパー関数
 */
function writeTasksToSheet(sheetName, header, rows) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }

  const existingFilter = sheet.getFilter();
  if (existingFilter) {
    existingFilter.remove();
  }

  sheet.clear();
  sheet.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  }
  
  sheet.autoResizeColumns(1, header.length);

  // 列幅の調整
  if (sheetName === 'やったこと') {
    sheet.setColumnWidth(1, 100); // A列: PJ
    sheet.setColumnWidth(2, 250); // B列: タスク
    sheet.setColumnWidth(3, 100); // C列: 対応完了日
    sheet.setColumnWidth(4, 70);  // D列: 時間
    sheet.setColumnWidth(5, 250); // E列: Asanaリンク
    sheet.setColumnWidth(6, 70);  // F列: 進捗率
  } else if (sheetName === 'やること') {
    sheet.setColumnWidth(1, 100); // A列: PJ
    sheet.setColumnWidth(2, 250); // B列: タスク
    sheet.setColumnWidth(3, 100); // C列: 期日
    sheet.setColumnWidth(4, 70);  // D列: 完了状況
    sheet.setColumnWidth(5, 250); // E列: Asanaリンク
    sheet.setColumnWidth(6, 70);  // F列: 進捗率
  }

  sheet.getDataRange().createFilter();
}


/**
 * メイン関数：Asanaからタスクを取得し、2つのシートに分けて書き出します。
 * @param {Object} e - トリガーイベントオブジェクト（自動実行時に渡される）
 */
function fetchAsanaMyTasks(e) { // --- 変更点 1 ---
  if (!ASANA_PERSONAL_ACCESS_TOKEN) {
    // 手動実行の場合のみアラートを表示
    if (!e) SpreadsheetApp.getUi().alert('エラー: APIキーが設定されていません。');
    Logger.log('エラー: APIキーが設定されていません。');
    return;
  }

  const headers = { 'Authorization': `Bearer ${ASANA_PERSONAL_ACCESS_TOKEN}` };
  const parentTaskCache = {};

  try {
    const meResponse = UrlFetchApp.fetch('https://app.asana.com/api/1.0/users/me', { headers });
    const me = JSON.parse(meResponse.getContentText()).data;
    if (!me.workspaces || me.workspaces.length === 0) { throw new Error('Asanaのワークスペースが見つかりません。'); }
    const workspaceGid = me.workspaces[0].gid;

    const userTaskListResponse = UrlFetchApp.fetch(`https://app.asana.com/api/1.0/users/me/user_task_list?workspace=${workspaceGid}`, { headers });
    const userTaskListGid = JSON.parse(userTaskListResponse.getContentText()).data.gid;

    const fields = 'name,due_on,completed,completed_at,permalink_url,memberships.project.name,parent.gid,progress';
    const tasksResponse = UrlFetchApp.fetch(`https://app.asana.com/api/1.0/user_task_lists/${userTaskListGid}/tasks?opt_fields=${fields}`, { headers });
    const tasks = JSON.parse(tasksResponse.getContentText()).data;

    const completedTasks = tasks.filter(task => task.completed || task.progress === 100);
    const incompleteTasks = tasks.filter(task => !task.completed && task.progress !== 100);

    const getProjectNames = (task) => {
      if (task.memberships && task.memberships.length > 0) {
        return task.memberships.map(m => m.project ? m.project.name : '').join(', ');
      }
      if (task.parent && task.parent.gid) {
        const parentGid = task.parent.gid;
        if (!parentTaskCache[parentGid]) {
          const parentTaskResponse = UrlFetchApp.fetch(`https://app.asana.com/api/1.0/tasks/${parentGid}?opt_fields=memberships.project.name`, { headers });
          parentTaskCache[parentGid] = JSON.parse(parentTaskResponse.getContentText()).data;
        }
        const parentTask = parentTaskCache[parentGid];
        if (parentTask && parentTask.memberships && parentTask.memberships.length > 0) {
          return parentTask.memberships.map(m => m.project ? m.project.name : '').join(', ');
        }
      }
      return '';
    };

    // --- 「やったこと」（完了タスク）の処理 ---
    completedTasks.sort((a, b) => new Date(b.completed_at) - new Date(a.completed_at));
    const doneHeader = ['PJ', 'タスク', '対応完了日', '時間', 'Asanaリンク', '進捗率'];
    const doneRows = completedTasks.map(task => {
      const projectNames = getProjectNames(task);
      let completedDate = '', completedTime = '';
      if (task.completed_at) {
        const completedDateTime = new Date(task.completed_at);
        completedDate = Utilities.formatDate(completedDateTime, Session.getScriptTimeZone(), 'yyyy-MM-dd');
        let minutes = completedDateTime.getMinutes();
        if (minutes > 30) {
          completedDateTime.setHours(completedDateTime.getHours() + 1);
          completedDateTime.setMinutes(0);
        } else if (minutes > 0) {
          completedDateTime.setMinutes(30);
        }
        completedTime = Utilities.formatDate(completedDateTime, Session.getScriptTimeZone(), 'HH:mm');
      }
      return [projectNames, task.name, completedDate, completedTime, task.permalink_url, task.progress || 100];
    });
    writeTasksToSheet('やったこと', doneHeader, doneRows);

    // --- 「やること」（未完了タスク）の処理 ---
    incompleteTasks.sort((a, b) => {
      const dateA = a.due_on ? new Date(a.due_on) : null, dateB = b.due_on ? new Date(b.due_on) : null;
      if (dateA && dateB) return dateA - dateB;
      else if (dateA) return -1;
      else if (dateB) return 1;
      else return 0;
    });
    const todoHeader = ['PJ', 'タスク', '期日', '完了状況', 'Asanaリンク', '進捗率'];
    const todoRows = incompleteTasks.map(task => {
      const projectNames = getProjectNames(task);
      return [projectNames, task.name, task.due_on || '', '□ 未完了', task.permalink_url, task.progress || 0];
    });
    writeTasksToSheet('やること', todoHeader, todoRows);
    
    // --- 変更点 2 ---
    // 手動実行の場合のみアラートを表示
    if (!e) SpreadsheetApp.getUi().alert('「やったこと」と「やること」シートの更新が完了しました。');

  } catch (e) {
    Logger.log(e.toString());
    // --- 変更点 3 ---
    // 手動実行の場合のみアラートを表示
    if (!e) SpreadsheetApp.getUi().alert(`エラーが発生しました。\n\n詳細: ${e.toString()}`);
  }
}