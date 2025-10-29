/**
 * @OnlyCurrentDoc
 */

// ▼▼▼【設定】▼▼▼
const SCRIPT_PROPERTIES = PropertiesService.getScriptProperties();
const ASANA_PERSONAL_ACCESS_TOKEN = SCRIPT_PROPERTIES.getProperty('ASANA_PERSONAL_ACCESS_TOKEN');
const PROGRESS_CUSTOM_FIELD_NAME = '進捗率';
// ▲▲▲【設定】▲▲▲

/**
 * スプレッドシートを開いたときにカスタムメニューを追加します。
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Asana連携')
    .addItem('タスク修正をAsanaに反映', 'applyTaskUpdates')
    .addSeparator()
    .addItem('マイタスクを取得・更新', 'fetchAsanaMyTasks')
    .addToUi();
}

/**
 * 指定されたシートにタスクデータを書き込み、フィルタと行グループを適用するヘルパー関数
 */
function writeTasksToSheet(sheetName, header, rows, rowGroups = []) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }

  const removeExistingRowGroups = () => {
    const maxAttempts = 10;
    let attempts = 0;
    while (attempts < maxAttempts) {
      const lastRow = sheet.getLastRow();
      if (lastRow <= 0) break;
      let hasGroup = false;
      for (let row = 1; row <= lastRow; row++) {
        if (sheet.getRowGroupDepth(row) > 0) {
          hasGroup = true;
          break;
        }
      }
      if (!hasGroup) break;
      const rowsToCover = Math.max(lastRow, 1);
      const colsToCover = Math.max(header.length, sheet.getMaxColumns(), 1);
      sheet.getRange(1, 1, rowsToCover, colsToCover).shiftRowGroupDepth(-1);
      attempts++;
    }
  };

  const existingFilter = sheet.getFilter();
  if (existingFilter) {
    existingFilter.remove();
  }

  removeExistingRowGroups();

  sheet.clear();
  sheet.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  }
  
  sheet.autoResizeColumns(1, header.length);

  const progressColIndex = header.indexOf('進捗率');
  if (progressColIndex !== -1) {
    const formatRows = Math.max(rows.length, 1);
    sheet.getRange(2, progressColIndex + 1, formatRows, 1).setNumberFormat('0%');
  }

  // 列幅の調整
  if (sheetName === 'やったこと') {
    sheet.setColumnWidth(1, 100); // A列: PJ
    sheet.setColumnWidth(2, 70);  // B列: 進捗率
    sheet.setColumnWidth(3, 250); // C列: タスク
    sheet.setColumnWidth(4, 100); // D列: 対応完了日
    sheet.setColumnWidth(5, 100); // E列: 期日
    sheet.setColumnWidth(6, 70);  // F列: 時間
    sheet.setColumnWidth(7, 90);  // G列: タスク種別
    sheet.setColumnWidth(8, 250); // H列: Asanaリンク
  } else if (sheetName === 'やること') {
    sheet.setColumnWidth(1, 100); // A列: PJ
    sheet.setColumnWidth(2, 70);  // B列: 進捗率
    sheet.setColumnWidth(3, 250); // C列: タスク
    sheet.setColumnWidth(4, 100); // D列: 期日
    sheet.setColumnWidth(5, 70);  // E列: 完了状況
    sheet.setColumnWidth(6, 90);  // F列: タスク種別
    sheet.setColumnWidth(7, 250); // G列: Asanaリンク
  }

  if (rowGroups.length > 0) {
    const sortedGroups = rowGroups.slice().sort((a, b) => (b.depth || 0) - (a.depth || 0));
    sortedGroups.forEach(group => {
      if (!group) return;
      const start = typeof group.startRow === 'number' ? group.startRow : null;
      const end = typeof group.endRow === 'number' ? group.endRow : null;
      if (start === null || end === null || end < start) return;
      const numberOfRows = end - start + 1;
      if (numberOfRows <= 0) return;
      const sheetStartRow = start + 1; // データは2行目から始まるため +1
      sheet.getRange(sheetStartRow, 1, numberOfRows, header.length).shiftRowGroupDepth(1);
    });
  }

  sheet.getDataRange().createFilter();
}

/**
 * タスク更新用のシートにデータを書き込み、チェックボックスや書式を整えます。
 */
function writeTasksToUpdateSheet(sheetName, header, rows) {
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
    sheet.getRange(2, 1, rows.length, header.length).setValues(rows);
  }

  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, header.length);

  const completedIndex = header.indexOf('完了日時');
  if (completedIndex !== -1 && rows.length > 0) {
    sheet.getRange(2, completedIndex + 1, rows.length, 1).setNumberFormat('yyyy-mm-dd HH:mm');
  }
  const dueIndex = header.indexOf('期日');
  if (dueIndex !== -1 && rows.length > 0) {
    sheet.getRange(2, dueIndex + 1, rows.length, 1).setNumberFormat('yyyy-mm-dd');
  }
  const updateDueIndex = header.indexOf('更新後期日(入力)');
  if (updateDueIndex !== -1 && rows.length > 0) {
    sheet.getRange(2, updateDueIndex + 1, rows.length, 1).setNumberFormat('yyyy-mm-dd');
  }

  const targetIndex = header.indexOf('更新対象');
  if (targetIndex !== -1) {
    const checkboxRange = sheet.getRange(2, targetIndex + 1, Math.max(rows.length, 1), 1);
    checkboxRange.insertCheckboxes();
  }
  const completedFlagIndex = header.indexOf('更新後完了フラグ(入力)');
  if (completedFlagIndex !== -1) {
    const checkboxRange = sheet.getRange(2, completedFlagIndex + 1, Math.max(rows.length, 1), 1);
    checkboxRange.insertCheckboxes();
  }

  if (sheetName === 'タスク更新') {
    sheet.setColumnWidth(1, 90);   // 更新対象
    sheet.setColumnWidth(2, 120);  // PJ
    sheet.setColumnWidth(3, 90);   // タスク種別
    sheet.setColumnWidth(4, 260);  // タスク
    sheet.setColumnWidth(5, 100);  // 完了状況
    sheet.setColumnWidth(6, 150);  // 完了日時
    sheet.setColumnWidth(7, 110);  // 期日
    sheet.setColumnWidth(8, 140);  // 更新後期日(入力)
    sheet.setColumnWidth(9, 140);  // 更新後完了フラグ(入力)
    sheet.setColumnWidth(10, 150); // 補正完了日(メモ)
    sheet.setColumnWidth(11, 200); // メモ
    sheet.setColumnWidth(12, 260); // Asanaリンク
    sheet.setColumnWidth(13, 140); // タスクGID
    sheet.getRange('A1').setNote('反映したいタスクにチェックを入れ、「更新後期日」や完了フラグのみ編集できます。完了日時はAsanaの仕様で変更できないため、「補正完了日(メモ)」に記録してください。');
  }
}


/**
 * メイン関数：Asanaからタスクを取得し、2つのシートに分けて書き出します。
 * @param {Object} e - トリガーイベントオブジェクト（自動実行時に渡される）
 */
function fetchAsanaMyTasks(e) { // --- 変更点 1 ---
  Logger.log('Script started');
  if (!ASANA_PERSONAL_ACCESS_TOKEN) {
    // 手動実行の場合のみアラートを表示
    if (!e) SpreadsheetApp.getUi().alert('エラー: APIキーが設定されていません。');
    Logger.log('エラー: APIキーが設定されていません。');
    return;
  }

  const headers = { 'Authorization': `Bearer ${ASANA_PERSONAL_ACCESS_TOKEN}` };

  try {
    const meResponse = UrlFetchApp.fetch('https://app.asana.com/api/1.0/users/me', { headers });
    const me = JSON.parse(meResponse.getContentText()).data;
    if (!me.workspaces || me.workspaces.length === 0) { throw new Error('Asanaのワークスペースが見つかりません。'); }
    const workspaceGid = me.workspaces[0].gid;

    const userTaskListResponse = UrlFetchApp.fetch(`https://app.asana.com/api/1.0/users/me/user_task_list?workspace=${workspaceGid}`, { headers });
    const userTaskListGid = JSON.parse(userTaskListResponse.getContentText()).data.gid;

    const fields = 'gid,name,due_on,completed,completed_at,permalink_url,memberships.project.name,parent.gid,assignee.gid,assignee.name,has_subtasks,num_subtasks,custom_fields,custom_fields.name,custom_fields.display_value,custom_fields.enum_value,custom_fields.enum_value.name,custom_fields.number_value,custom_fields.resource_subtype';
    const tasksResponse = UrlFetchApp.fetch(`https://app.asana.com/api/1.0/user_task_lists/${userTaskListGid}/tasks?opt_fields=${fields}`, { headers });
    const tasks = JSON.parse(tasksResponse.getContentText()).data;
    const progressCache = new Map();
    function getTaskProgress(task) {
      const cacheKey = task.gid || task.id;
      if (cacheKey && progressCache.has(cacheKey)) return progressCache.get(cacheKey);
      let result = null;
      const parseFraction = (value) => {
        if (value === null || value === undefined) return null;
        if (typeof value === 'number') {
          if (value > 1) return value / 100;
          return value;
        }
        if (typeof value === 'string') {
          const match = value.match(/-?\d+(\.\d+)?/);
          if (!match) return null;
          const numeric = parseFloat(match[0]);
          if (isNaN(numeric)) return null;
          if (value.includes('%')) return numeric / 100;
          if (numeric > 1) return numeric / 100;
          return numeric;
        }
        return null;
      };
      if (!task.custom_fields || task.custom_fields.length === 0) {
        if (cacheKey) progressCache.set(cacheKey, result);
        return result;
      }
      const progressField = task.custom_fields.find(field => field && field.name === PROGRESS_CUSTOM_FIELD_NAME);
      if (!progressField) {
        if (cacheKey) progressCache.set(cacheKey, result);
        return result;
      }
      if (progressField.display_value) {
        result = parseFraction(progressField.display_value);
      }
      if (result === null && progressField.enum_value && progressField.enum_value.name) {
        result = parseFraction(progressField.enum_value.name);
      }
      if (result === null && progressField.number_value !== null && progressField.number_value !== undefined) {
        const value = progressField.number_value;
        if (progressField.resource_subtype === 'percentage') {
          result = value;
        } else {
          result = parseFraction(value);
        }
      }
      if (result !== null) {
        result = Math.max(0, Math.min(1, result));
      }
      if (cacheKey) progressCache.set(cacheKey, result);
      return result;
    }
    tasks.forEach(task => Logger.log(`${task.name}: progress=${getTaskProgress(task) ?? ''}, completed=${task.completed}`));

    const taskCache = new Map();
    const childrenMap = new Map();
    const includedTaskIds = new Set();
    const parentLinkCache = new Set();
    const processedSubtaskParents = new Set();
    const taskDepthCache = new Map();
    const allTasks = [];

    function registerTask(task, options) {
      if (!task || !task.gid) return null;
      const { includeInAllTasks = false } = options || {};
      taskCache.set(task.gid, task);
      if (!childrenMap.has(task.gid)) {
        childrenMap.set(task.gid, []);
      }
      if (includeInAllTasks && !includedTaskIds.has(task.gid)) {
        includedTaskIds.add(task.gid);
        allTasks.push(task);
      }
      return task;
    }

    function fetchTaskByGid(taskGid) {
      if (!taskGid) return null;
      if (taskCache.has(taskGid)) {
        return taskCache.get(taskGid);
      }
      const parentTaskResponse = UrlFetchApp.fetch(`https://app.asana.com/api/1.0/tasks/${taskGid}?opt_fields=${fields}`, { headers });
      const parentTask = JSON.parse(parentTaskResponse.getContentText()).data;
      if (parentTask && parentTask.gid) {
        registerTask(parentTask, { includeInAllTasks: false });
      }
      return parentTask;
    }

    function getTaskDepthValue(task) {
      if (!task || !task.gid) return 0;
      if (taskDepthCache.has(task.gid)) return taskDepthCache.get(task.gid);
      let depth = 0;
      let current = task;
      const seen = new Set();
      while (current.parent && current.parent.gid) {
        if (seen.has(current.gid)) break;
        seen.add(current.gid);
        const parentTask = fetchTaskByGid(current.parent.gid);
        if (!parentTask || !parentTask.gid) break;
        depth += 1;
        current = parentTask;
      }
      taskDepthCache.set(task.gid, depth);
      return depth;
    }

    function ensureParentLink(task, forceIncludeSubtasks) {
      if (!task || !task.parent || !task.parent.gid) return;
      const parentTask = fetchTaskByGid(task.parent.gid);
      if (!parentTask || !parentTask.gid) return;
      if (!childrenMap.has(parentTask.gid)) {
        childrenMap.set(parentTask.gid, []);
      }
      const siblings = childrenMap.get(parentTask.gid);
      if (!siblings.some(child => child && child.gid === task.gid)) {
        siblings.push(task);
      }
      if (!parentLinkCache.has(parentTask.gid)) {
        parentLinkCache.add(parentTask.gid);
        const shouldInclude = forceIncludeSubtasks || includedTaskIds.has(parentTask.gid);
        fetchSubtasksForTask(parentTask, shouldInclude);
        if (parentTask.parent && parentTask.parent.gid) {
          ensureParentLink(parentTask, shouldInclude);
        }
      }
    }

    function fetchSubtasksForTask(task, forceInclude = false) {
      if (!task || !task.gid) return;
      if (processedSubtaskParents.has(task.gid)) return;
      const hasChildren = task.has_subtasks === true || (task.num_subtasks && task.num_subtasks > 0);
      if (!hasChildren) return;
      processedSubtaskParents.add(task.gid);
      let offset = null;
      do {
        const paginationParam = offset ? `&offset=${encodeURIComponent(offset)}` : '';
        const subtaskResponse = UrlFetchApp.fetch(`https://app.asana.com/api/1.0/tasks/${task.gid}/subtasks?opt_fields=${fields}${paginationParam}`, { headers });
        const parsed = JSON.parse(subtaskResponse.getContentText());
        const subtasks = parsed.data || [];
        subtasks.forEach(subtask => {
          const isAssignedToMe = subtask.assignee && subtask.assignee.gid === me.gid;
          const includeInAll = forceInclude || isAssignedToMe;
          const registeredSubtask = registerTask(subtask, { includeInAllTasks: includeInAll });
          if (registeredSubtask && registeredSubtask.parent && registeredSubtask.parent.gid) {
            ensureParentLink(registeredSubtask, includeInAll);
          }
          fetchSubtasksForTask(registeredSubtask, includeInAll);
        });
        offset = parsed.next_page && parsed.next_page.offset ? parsed.next_page.offset : null;
      } while (offset);
    }

    tasks.forEach(task => {
      const registeredTask = registerTask(task, { includeInAllTasks: true });
      if (registeredTask) {
        if (registeredTask.parent && registeredTask.parent.gid) {
          ensureParentLink(registeredTask, true);
        }
        fetchSubtasksForTask(registeredTask, true);
      }
    });

    const completedTasks = allTasks.filter(task => task.completed || getTaskProgress(task) !== null);
    const incompleteTasks = allTasks.filter(task => !task.completed);

    const getProjectNames = (task) => {
      if (task.memberships && task.memberships.length > 0) {
        return task.memberships.map(m => m.project ? m.project.name : '').join(', ');
      }
      if (task.parent && task.parent.gid) {
        const parentTask = fetchTaskByGid(task.parent.gid);
        if (parentTask && parentTask.memberships && parentTask.memberships.length > 0) {
          return parentTask.memberships.map(m => m.project ? m.project.name : '').join(', ');
        }
      }
      return '';
    };

    const formatTaskName = (name, depth) => {
      const taskName = name || '';
      if (!depth) return taskName;
      return `${'  '.repeat(depth)}- ${taskName}`;
    };

    function compareCompletedTasks(a, b) {
      const aActive = !a.completed && getTaskProgress(a) !== null;
      const bActive = !b.completed && getTaskProgress(b) !== null;
      if (aActive !== bActive) {
        return aActive ? -1 : 1;
      }
      if (aActive && bActive) {
        const dueA = a.due_on ? new Date(a.due_on).getTime() : Number.POSITIVE_INFINITY;
        const dueB = b.due_on ? new Date(b.due_on).getTime() : Number.POSITIVE_INFINITY;
        if (dueA !== dueB) return dueA - dueB;
        return (a.name || '').localeCompare(b.name || '');
      }
      const timeA = a.completed_at ? new Date(a.completed_at).getTime() : 0;
      const timeB = b.completed_at ? new Date(b.completed_at).getTime() : 0;
      return timeB - timeA;
    }

    function compareIncompleteTasks(a, b) {
      const dateA = a.due_on ? new Date(a.due_on).getTime() : null;
      const dateB = b.due_on ? new Date(b.due_on).getTime() : null;
      if (dateA !== null && dateB !== null) {
        const diff = dateA - dateB;
        if (diff !== 0) return diff;
      } else if (dateA !== null) {
        return -1;
      } else if (dateB !== null) {
        return 1;
      }
      return (a.name || '').localeCompare(b.name || '');
    }

    function buildHierarchicalRows(filteredTasks, sortComparator, rowFormatter) {
      if (!filteredTasks || filteredTasks.length === 0) {
        return { rows: [], rowGroups: [] };
      }

      const filteredTaskIds = new Set(filteredTasks.map(task => task.gid));
      const sortedFiltered = filteredTasks.slice().sort(sortComparator);
      const roots = [];
      const rootIds = new Set();
      const topLevelCache = new Map();

      function getTopLevelTask(task) {
        if (!task || !task.gid) return null;
        if (topLevelCache.has(task.gid)) return topLevelCache.get(task.gid);
        let current = task;
        const seen = new Set();
        while (current.parent && current.parent.gid) {
          if (seen.has(current.gid)) break;
          seen.add(current.gid);
          const parentTask = fetchTaskByGid(current.parent.gid);
          if (!parentTask || !parentTask.gid) break;
          current = parentTask;
        }
        topLevelCache.set(task.gid, current);
        return current;
      }

      sortedFiltered.forEach(task => {
        const rootTask = getTopLevelTask(task) || task;
        if (!rootTask || !rootTask.gid) return;
        if (!rootIds.has(rootTask.gid)) {
          roots.push(rootTask);
          rootIds.add(rootTask.gid);
        }
      });

      const shouldIncludeCache = new Map();
      function shouldInclude(task) {
        if (!task || !task.gid) return false;
        if (shouldIncludeCache.has(task.gid)) return shouldIncludeCache.get(task.gid);
        let include = filteredTaskIds.has(task.gid);
        const children = childrenMap.get(task.gid) || [];
        for (let i = 0; i < children.length; i++) {
          const child = children[i];
          if (child && child.gid && child.gid !== task.gid && shouldInclude(child)) {
            include = true;
            break;
          }
        }
        shouldIncludeCache.set(task.gid, include);
        return include;
      }

      const visited = new Set();
      const rows = [];
      const rowGroups = [];
      function traverse(task) {
        if (!task || !task.gid) return null;
        if (visited.has(task.gid)) return null;
        if (!shouldInclude(task)) return null;
        visited.add(task.gid);
        const depth = getTaskDepthValue(task);
        const rowIndex = rows.push(rowFormatter(task, depth, filteredTaskIds.has(task.gid)));
        const children = (childrenMap.get(task.gid) || []).slice().sort(sortComparator);
        let firstChildRow = null;
        let lastChildRow = null;
        children.forEach(child => {
          if (child && child.gid && child.gid !== task.gid && shouldInclude(child)) {
            const childRange = traverse(child);
            if (childRange) {
              if (firstChildRow === null) firstChildRow = childRange.startRow;
              lastChildRow = childRange.endRow;
            }
          }
        });
        if (firstChildRow !== null && lastChildRow !== null && lastChildRow >= firstChildRow) {
          rowGroups.push({ startRow: firstChildRow, endRow: lastChildRow, depth: depth + 1 });
        }
        const endRow = lastChildRow !== null ? lastChildRow : rowIndex;
        return { startRow: rowIndex, endRow };
      }

      roots.forEach(root => traverse(root));
      return { rows, rowGroups };
    }

    // --- 「やったこと」（完了タスク）の処理 ---
    const doneHeader = ['PJ', '進捗率', 'タスク', '対応完了日', '期日', '時間', 'タスク種別', 'Asanaリンク'];
    const doneHierarchical = buildHierarchicalRows(completedTasks, compareCompletedTasks, (task, depth) => {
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
      const progress = getTaskProgress(task);
      const finalProgress = progress !== null ? progress : (task.completed ? 1 : 0);
      const dueDate = task.due_on || '';
      const typeLabel = depth > 0 ? 'サブタスク' : 'タスク';
      return [projectNames, finalProgress, formatTaskName(task.name, depth), completedDate, dueDate, completedTime, typeLabel, task.permalink_url];
    });
    writeTasksToSheet('やったこと', doneHeader, doneHierarchical.rows, doneHierarchical.rowGroups);

    // --- 「やること」（未完了タスク）の処理 ---
    const todoHeader = ['PJ', '進捗率', 'タスク', '期日', '完了状況', 'タスク種別', 'Asanaリンク'];
    const todoHierarchical = buildHierarchicalRows(incompleteTasks, compareIncompleteTasks, (task, depth) => {
      const projectNames = getProjectNames(task);
      const progress = getTaskProgress(task);
      const finalProgress = progress !== null ? progress : 0;
      const status = task.completed ? '■ 完了済み' : '□ 未完了';
      const typeLabel = depth > 0 ? 'サブタスク' : 'タスク';
      return [projectNames, finalProgress, formatTaskName(task.name, depth), task.due_on || '', status, typeLabel, task.permalink_url];
    });
    writeTasksToSheet('やること', todoHeader, todoHierarchical.rows, todoHierarchical.rowGroups);

    // --- 「タスク更新」シート（手動編集用）の準備 ---
    const updateHeader = ['更新対象', 'PJ', 'タスク種別', 'タスク', '完了状況', '完了日時', '期日', '更新後期日(入力)', '更新後完了フラグ(入力)', '補正完了日(メモ)', 'メモ', 'Asanaリンク', 'タスクGID'];
    const parseDateOnly = (dateString) => {
      if (!dateString) return '';
      const parts = dateString.split('-').map(Number);
      if (parts.length !== 3) return '';
      const [year, month, day] = parts;
      return new Date(year, month - 1, day);
    };
    const updateItems = allTasks
      .filter(task => task && task.gid)
      .map(task => {
        const depth = getTaskDepthValue(task);
        const typeLabel = depth > 0 ? 'サブタスク' : 'タスク';
        const statusLabel = task.completed ? '■ 完了済み' : '□ 未完了';
        const completedAtValue = task.completed_at ? new Date(task.completed_at) : '';
        const dueDateValue = task.due_on ? parseDateOnly(task.due_on) : '';
        return {
          gid: task.gid,
          projectNames: getProjectNames(task),
          typeLabel,
          name: formatTaskName(task.name, depth),
          statusLabel,
          completedAtValue,
          dueDateValue,
          permalink: task.permalink_url || ''
        };
      });

    updateItems.sort((a, b) => {
      const aCompleted = a.statusLabel === '■ 完了済み';
      const bCompleted = b.statusLabel === '■ 完了済み';
      if (aCompleted !== bCompleted) {
        return aCompleted ? 1 : -1;
      }
      const aDue = a.dueDateValue instanceof Date ? a.dueDateValue.getTime() : null;
      const bDue = b.dueDateValue instanceof Date ? b.dueDateValue.getTime() : null;
      if (aDue !== null && bDue !== null && aDue !== bDue) {
        return aDue - bDue;
      }
      if (aDue !== null) return -1;
      if (bDue !== null) return 1;
      return (a.name || '').localeCompare(b.name || '');
    });

    const updateRows = updateItems.map(item => [
      '',
      item.projectNames,
      item.typeLabel,
      item.name,
      item.statusLabel,
      item.completedAtValue,
      item.dueDateValue,
      '',
      '',
      '',
      '',
      item.permalink,
      item.gid
    ]);

    writeTasksToUpdateSheet('タスク更新', updateHeader, updateRows);
    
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

/**
 * 「タスク更新」シートの内容を Asana 側へ反映します。
 * 更新対象にチェックが入っている行だけが処理されます。
 */
function applyTaskUpdates() {
  const ui = SpreadsheetApp.getUi();
  if (!ASANA_PERSONAL_ACCESS_TOKEN) {
    ui.alert('エラー: APIキーが設定されていません。');
    return;
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('タスク更新');
  if (!sheet) {
    ui.alert('「タスク更新」シートが見つかりません。先に「マイタスクを取得・更新」を実行してください。');
    return;
  }

  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  if (lastRow < 2 || lastColumn < 1) {
    ui.alert('更新対象となる行がありません。');
    return;
  }

  const header = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
  const values = sheet.getRange(2, 1, lastRow - 1, lastColumn).getValues();
  sheet.getRange(2, 1, lastRow - 1, lastColumn).clearNote();

  const headerIndex = {};
  header.forEach((name, idx) => {
    if (name) headerIndex[name] = idx;
  });

  const targetIdx = headerIndex['更新対象'];
  const gidIdx = headerIndex['タスクGID'];
  const statusIdx = headerIndex['完了状況'];
  const completedAtIdx = headerIndex['完了日時'];
  const dueIdx = headerIndex['期日'];
  const newDueIdx = headerIndex['更新後期日(入力)'];
  const newCompletedFlagIdx = headerIndex['更新後完了フラグ(入力)'];

  if (targetIdx === undefined || gidIdx === undefined) {
    ui.alert('シートのヘッダーが想定と異なります。再取得を行ってからやり直してください。');
    return;
  }

  const headers = { Authorization: `Bearer ${ASANA_PERSONAL_ACCESS_TOKEN}` };
  const requestOptions = {
    method: 'put',
    headers,
    contentType: 'application/json',
    muteHttpExceptions: true
  };

  const updates = [];
  const skipped = [];

  function parseCheckboxValue(value) {
    if (value === true || value === 'TRUE' || value === 1) return true;
    if (value === false || value === 'FALSE' || value === 0) return false;
    if (typeof value === 'string') {
      const normalized = value.trim().toLowerCase();
      if (['完了', 'complete', 'completed', 'true', 'done', '済', 'yes', 'y', '1'].includes(normalized)) return true;
      if (['未完了', '未完', 'false', '未', 'no', 'n', '0', 'reopen', 'open'].includes(normalized)) return false;
    }
    return null;
  }

  function parseSheetDate(value) {
    if (value === '' || value === null || value === undefined) return null;
    if (value instanceof Date && !isNaN(value.getTime())) return value;
    if (typeof value === 'number') {
      const numberDate = new Date(value);
      return isNaN(numberDate.getTime()) ? null : numberDate;
    }
    if (typeof value === 'string') {
      const trimmed = value.trim();
      if (!trimmed) return null;
      const parsed = new Date(trimmed.replace(/\./g, '/'));
      return isNaN(parsed.getTime()) ? null : parsed;
    }
    return null;
  }

  function toSheetDateTime(value) {
    if (!value) return '';
    const parsed = new Date(value);
    return isNaN(parsed.getTime()) ? '' : parsed;
  }

  function toSheetDateOnly(value) {
    if (!value) return '';
    const parsed = new Date(value);
    if (isNaN(parsed.getTime())) return '';
    return new Date(parsed.getFullYear(), parsed.getMonth(), parsed.getDate());
  }

  values.forEach((row, idx) => {
    const rowNumber = idx + 2;
    const isTarget = row[targetIdx] === true || row[targetIdx] === 'TRUE';
    if (!isTarget) return;

    const taskGid = row[gidIdx];
    if (!taskGid) {
      skipped.push({ rowNumber, reason: 'タスクGIDが空のためスキップしました。' });
      return;
    }

    const rawDueInput = newDueIdx !== undefined ? row[newDueIdx] : null;
    const hasDueInput = newDueIdx !== undefined && rawDueInput !== '' && rawDueInput !== null && rawDueInput !== undefined;
    const newDueDate = hasDueInput ? parseSheetDate(rawDueInput) : null;
    if (hasDueInput && !newDueDate) {
      skipped.push({ rowNumber, reason: '「更新後期日(入力)」が不正な形式でした。' });
      return;
    }
    const newCompletedFlag = newCompletedFlagIdx !== undefined ? parseCheckboxValue(row[newCompletedFlagIdx]) : null;

    const payload = {};
    let hasChanges = false;

    if (newDueDate) {
      const dueOn = Utilities.formatDate(new Date(newDueDate.getFullYear(), newDueDate.getMonth(), newDueDate.getDate()), 'UTC', 'yyyy-MM-dd');
      payload.due_on = dueOn;
      hasChanges = true;
    }

    if (newCompletedFlag !== null) {
      payload.completed = newCompletedFlag;
      hasChanges = true;
    }

    if (!hasChanges) {
      skipped.push({ rowNumber, reason: 'チェックは入っていますが更新後期日や完了フラグが入力されていません。' });
      return;
    }

    updates.push({
      rowNumber,
      taskGid,
      payload
    });
  });

  if (updates.length === 0) {
    const message = skipped.length > 0
      ? '入力内容を確認してください。更新対象の行がスキップされました。'
      : '更新対象の行がありません。';
    ui.alert(message);
    return;
  }

  const successRows = [];
  const failedRows = [];

  updates.forEach(update => {
    const rowNumber = update.rowNumber;
    const url = `https://app.asana.com/api/1.0/tasks/${update.taskGid}?opt_fields=completed,completed_at,due_on`;
    try {
      const response = UrlFetchApp.fetch(url, Object.assign({}, requestOptions, {
        payload: JSON.stringify({ data: update.payload })
      }));
      const statusCode = response.getResponseCode();
      const body = response.getContentText();
      if (statusCode >= 200 && statusCode < 300) {
        const data = JSON.parse(body).data;

        sheet.getRange(rowNumber, targetIdx + 1).setValue(false);
      if (newDueIdx !== undefined) {
        sheet.getRange(rowNumber, newDueIdx + 1).setValue('');
      }
      if (newCompletedFlagIdx !== undefined) {
        sheet.getRange(rowNumber, newCompletedFlagIdx + 1).setValue(false);
      }

        if (statusIdx !== undefined) {
          sheet.getRange(rowNumber, statusIdx + 1).setValue(data.completed ? '■ 完了済み' : '□ 未完了');
        }
        if (completedAtIdx !== undefined) {
          sheet.getRange(rowNumber, completedAtIdx + 1).setValue(data.completed_at ? toSheetDateTime(data.completed_at) : '');
          sheet.getRange(rowNumber, completedAtIdx + 1).setNumberFormat('yyyy-mm-dd HH:mm');
        }
        if (dueIdx !== undefined) {
          sheet.getRange(rowNumber, dueIdx + 1).setValue(data.due_on ? toSheetDateOnly(data.due_on) : '');
          sheet.getRange(rowNumber, dueIdx + 1).setNumberFormat('yyyy-mm-dd');
        }

        successRows.push(rowNumber);
        Utilities.sleep(150);
      } else {
        let message = `HTTP ${statusCode}`;
        try {
          const parsed = JSON.parse(body);
          if (parsed.errors && parsed.errors.length > 0) {
            message = parsed.errors.map(err => err.message || message).join('\n');
          }
        } catch (err) {
          // ignore parse errors
        }
        sheet.getRange(rowNumber, targetIdx + 1).setNote(`更新失敗: ${message}`);
        failedRows.push({ rowNumber, message });
      }
    } catch (err) {
      const message = err && err.message ? err.message : String(err);
      sheet.getRange(rowNumber, targetIdx + 1).setNote(`更新失敗: ${message}`);
      failedRows.push({ rowNumber, message });
    }
  });

  const messages = [];
  if (successRows.length > 0) {
    messages.push(`${successRows.length}件のタスクを更新しました。`);
  }
  if (failedRows.length > 0) {
    messages.push(`${failedRows.length}件でエラーが発生しました。対象行のノートを確認してください。`);
  }
  if (skipped.length > 0) {
    const skippedInfo = skipped.map(item => `行${item.rowNumber}: ${item.reason}`).join('\n');
    messages.push(`スキップ:\n${skippedInfo}`);
  }
  if (messages.length === 0) {
    messages.push('処理は完了しましたが更新されたタスクはありません。');
  }

  ui.alert(messages.join('\n\n'));

  if (successRows.length > 0) {
    Utilities.sleep(1500);
    try {
      fetchAsanaMyTasks({ triggeredByUpdate: true });
    } catch (err) {
      Logger.log(`fetchAsanaMyTasks の自動実行でエラー: ${err}`);
      ui.alert('更新は完了しましたが、最新データの再取得に失敗しました。手動で「マイタスクを取得・更新」を実行してください。');
    }
  }
}
