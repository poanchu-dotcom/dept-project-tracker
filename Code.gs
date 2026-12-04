/**
 * 部門機種與專案進度追蹤系統 - Google Apps Script 後端 API
 *
 * 使用方式：
 * 1. 建立或開啟一個 Google 試算表
 * 2. 點選上方選單「擴充功能」>「Apps Script」
 * 3. 將本檔案內容完整貼入 Code.gs 並儲存
 * 4. 點選右上角「部署」>「新增部署」> 類型選擇「網頁應用程式」
 *    - 執行身分：我 (Me)
 *    - 誰可以存取：所有人 (Anyone)
 * 5. 複製產生的「網頁應用程式網址 (.../exec)」，貼回網頁版 App 的「資料庫設定」或 index.html 的 DEFAULT_GAS_WEBAPP_URL
 */

const SHEET_CONFIG = {
  projects: {
    name: 'Projects',
    headers: ['id', 'modelName', 'projectName', 'owner']
  },
  tasks: {
    name: 'Tasks',
    headers: ['id', 'projectId', 'name', 'assignee', 'startDate', 'dueDate', 'progress', 'completed']
  },
  history: {
    name: 'History',
    headers: ['id', 'timestamp', 'operator', 'projectId', 'modelName', 'taskName', 'actionType', 'detail']
  },
  operators: {
    name: 'Operators',
    headers: ['name', 'role']
  }
};

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : 'getAll';
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureSheetsInitialized_(ss);

    if (action === 'ping') {
      return jsonResponse_({ ok: true, message: 'Google 試算表連線正常', serverTime: getNowTimestamp_() });
    }

    const state = readAllState_(ss);
    return jsonResponse_({ ok: true, ...state, serverTime: getNowTimestamp_() });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const payload = JSON.parse(raw);
    const action = payload.action || '';
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureSheetsInitialized_(ss);

    if (action === 'createProject') {
      handleCreateProject_(ss, payload);
    } else if (action === 'saveTask') {
      handleSaveTask_(ss, payload);
    } else if (action === 'addOperator') {
      handleAddOperator_(ss, payload);
    } else if (action === 'resetSeed') {
      handleResetSeed_(ss, payload);
    } else {
      return jsonResponse_({ ok: false, error: '不支援的操作類型：' + action });
    }

    const state = readAllState_(ss);
    return jsonResponse_({ ok: true, ...state, serverTime: getNowTimestamp_() });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err && err.message ? err.message : String(err) });
  } finally {
    try {
      lock.releaseLock();
    } catch (_) {}
  }
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getOrCreateSheet_(ss, config) {
  let sheet = ss.getSheetByName(config.name);
  let created = false;
  if (!sheet) {
    sheet = ss.insertSheet(config.name);
    created = true;
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, config.headers.length).setValues([config.headers]);
    sheet.getRange(1, 1, 1, config.headers.length)
      .setFontWeight('bold')
      .setBackground('#f1f5f9')
      .setFontColor('#0f172a');
    sheet.setFrozenRows(1);
    // 將整張表的文字格式預設設為純文字，避免 YYYY-MM-DD 被試算表轉為 Date 物件
    sheet.getRange(2, 1, Math.max(sheet.getMaxRows() - 1, 1), config.headers.length).setNumberFormat('@');
  }

  return { sheet: sheet, created: created };
}

function ensureSheetsInitialized_(ss) {
  const projInfo = getOrCreateSheet_(ss, SHEET_CONFIG.projects);
  const taskInfo = getOrCreateSheet_(ss, SHEET_CONFIG.tasks);
  const histInfo = getOrCreateSheet_(ss, SHEET_CONFIG.history);
  getOrCreateSheet_(ss, SHEET_CONFIG.operators);

  // 若三個主要工作表皆為空（首次初始化），寫入預設範例資料
  if (
    projInfo.sheet.getLastRow() <= 1 &&
    taskInfo.sheet.getLastRow() <= 1 &&
    histInfo.sheet.getLastRow() <= 1
  ) {
    const seed = getDefaultSeedData_();
    writeAllState_(ss, seed.projects, seed.history, []);
  }
}

function handleCreateProject_(ss, payload) {
  const proj = payload.project;
  const log = payload.log;
  if (!proj || !proj.id) {
    throw new Error('缺少專案資料');
  }

  const projSheet = ss.getSheetByName(SHEET_CONFIG.projects.name);
  insertRowAtTop_(projSheet, [
    String(proj.id),
    String(proj.modelName || ''),
    String(proj.projectName || ''),
    String(proj.owner || '')
  ]);

  if (log) {
    appendHistoryRow_(ss, log);
  }
}

function handleSaveTask_(ss, payload) {
  const projectId = String(payload.projectId || '');
  const task = payload.task;
  const log = payload.log;
  if (!projectId || !task || !task.id) {
    throw new Error('缺少工作項目資料');
  }

  const taskSheet = ss.getSheetByName(SHEET_CONFIG.tasks.name);
  const rowValues = [
    String(task.id),
    projectId,
    String(task.name || ''),
    String(task.assignee || ''),
    String(task.startDate || ''),
    String(task.dueDate || ''),
    Number(task.progress || 0),
    Boolean(task.completed) ? 'TRUE' : 'FALSE'
  ];

  const lastRow = taskSheet.getLastRow();
  let updatedRowIdx = -1;
  if (lastRow >= 2) {
    const idCol = taskSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < idCol.length; i++) {
      if (String(idCol[i][0]) === String(task.id)) {
        updatedRowIdx = i + 2;
        break;
      }
    }
  }

  if (updatedRowIdx !== -1) {
    const range = taskSheet.getRange(updatedRowIdx, 1, 1, rowValues.length);
    range.setNumberFormat('@');
    range.setValues([rowValues]);
  } else {
    const targetRow = lastRow + 1;
    const range = taskSheet.getRange(targetRow, 1, 1, rowValues.length);
    range.setNumberFormat('@');
    range.setValues([rowValues]);
  }

  if (log) {
    appendHistoryRow_(ss, log);
  }
}

function handleAddOperator_(ss, payload) {
  const name = String(payload.name || '').trim();
  const role = String(payload.role || '工程師').trim();
  if (!name) return;

  const opSheet = ss.getSheetByName(SHEET_CONFIG.operators.name);
  const lastRow = opSheet.getLastRow();
  if (lastRow >= 2) {
    const existing = opSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < existing.length; i++) {
      if (String(existing[i][0]).trim() === name) {
        return;
      }
    }
  }
  opSheet.appendRow([name, role]);
}

function handleResetSeed_(ss, payload) {
  const projects = Array.isArray(payload.projects) ? payload.projects : getDefaultSeedData_().projects;
  const history = Array.isArray(payload.history) ? payload.history : getDefaultSeedData_().history;
  const customEngineers = Array.isArray(payload.customEngineers) ? payload.customEngineers : null;
  writeAllState_(ss, projects, history, customEngineers);
}

function appendHistoryRow_(ss, log) {
  const histSheet = ss.getSheetByName(SHEET_CONFIG.history.name);
  insertRowAtTop_(histSheet, [
    String(log.id || ('LOG-' + Date.now())),
    String(log.timestamp || getNowTimestamp_()),
    String(log.operator || ''),
    String(log.projectId || ''),
    String(log.modelName || ''),
    String(log.taskName || ''),
    String(log.actionType || ''),
    String(log.detail || '')
  ]);
}

function insertRowAtTop_(sheet, rowArray) {
  sheet.insertRowAfter(1);
  const range = sheet.getRange(2, 1, 1, rowArray.length);
  range.setNumberFormat('@');
  range.setValues([rowArray]);
}

function writeAllState_(ss, projects, history, customEngineers) {
  const projSheet = ss.getSheetByName(SHEET_CONFIG.projects.name);
  const taskSheet = ss.getSheetByName(SHEET_CONFIG.tasks.name);
  const histSheet = ss.getSheetByName(SHEET_CONFIG.history.name);
  const opSheet = ss.getSheetByName(SHEET_CONFIG.operators.name);

  clearDataRows_(projSheet);
  clearDataRows_(taskSheet);
  clearDataRows_(histSheet);

  const projRows = [];
  const taskRows = [];
  (projects || []).forEach(function(p) {
    projRows.push([
      String(p.id || ''),
      String(p.modelName || ''),
      String(p.projectName || ''),
      String(p.owner || '')
    ]);
    (p.tasks || []).forEach(function(t) {
      taskRows.push([
        String(t.id || ''),
        String(p.id || ''),
        String(t.name || ''),
        String(t.assignee || ''),
        String(t.startDate || ''),
        String(t.dueDate || ''),
        Number(t.progress || 0),
        Boolean(t.completed) ? 'TRUE' : 'FALSE'
      ]);
    });
  });

  const histRows = (history || []).map(function(h) {
    return [
      String(h.id || ''),
      String(h.timestamp || ''),
      String(h.operator || ''),
      String(h.projectId || ''),
      String(h.modelName || ''),
      String(h.taskName || ''),
      String(h.actionType || ''),
      String(h.detail || '')
    ];
  });

  batchWriteRows_(projSheet, projRows);
  batchWriteRows_(taskSheet, taskRows);
  batchWriteRows_(histSheet, histRows);

  if (customEngineers !== null && opSheet) {
    clearDataRows_(opSheet);
    const opRows = customEngineers.map(function(name) {
      return [String(name), '工程師'];
    });
    batchWriteRows_(opSheet, opRows);
  }
}

function clearDataRows_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).clearContent();
  }
}

function batchWriteRows_(sheet, rows) {
  if (!rows || rows.length === 0) return;
  const cols = rows[0].length;
  const range = sheet.getRange(2, 1, rows.length, cols);
  range.setNumberFormat('@');
  range.setValues(rows);
}

function readAllState_(ss) {
  const projSheet = ss.getSheetByName(SHEET_CONFIG.projects.name);
  const taskSheet = ss.getSheetByName(SHEET_CONFIG.tasks.name);
  const histSheet = ss.getSheetByName(SHEET_CONFIG.history.name);
  const opSheet = ss.getSheetByName(SHEET_CONFIG.operators.name);

  const projData = readSheetRows_(projSheet, SHEET_CONFIG.projects.headers.length);
  const taskData = readSheetRows_(taskSheet, SHEET_CONFIG.tasks.headers.length);
  const histData = readSheetRows_(histSheet, SHEET_CONFIG.history.headers.length);
  const opData = readSheetRows_(opSheet, SHEET_CONFIG.operators.headers.length);

  const tasksByProject = {};
  taskData.forEach(function(r) {
    const id = String(r[0] || '').trim();
    const projectId = String(r[1] || '').trim();
    if (!id || !projectId) return;
    if (!tasksByProject[projectId]) tasksByProject[projectId] = [];
    const progressNum = Number(r[6] || 0);
    const completedFlag = String(r[7]).toUpperCase() === 'TRUE' || r[7] === true;
    tasksByProject[projectId].push({
      id: id,
      name: String(r[2] || ''),
      assignee: String(r[3] || ''),
      startDate: formatDateCell_(r[4], 'yyyy-MM-dd'),
      dueDate: formatDateCell_(r[5], 'yyyy-MM-dd'),
      progress: isNaN(progressNum) ? 0 : progressNum,
      completed: completedFlag
    });
  });

  const projects = [];
  projData.forEach(function(r) {
    const id = String(r[0] || '').trim();
    if (!id) return;
    projects.push({
      id: id,
      modelName: String(r[1] || ''),
      projectName: String(r[2] || ''),
      owner: String(r[3] || ''),
      tasks: tasksByProject[id] || []
    });
  });

  const history = [];
  histData.forEach(function(r) {
    const id = String(r[0] || '').trim();
    if (!id) return;
    history.push({
      id: id,
      timestamp: formatDateCell_(r[1], 'yyyy-MM-dd HH:mm'),
      operator: String(r[2] || ''),
      projectId: String(r[3] || ''),
      modelName: String(r[4] || ''),
      taskName: String(r[5] || ''),
      actionType: String(r[6] || ''),
      detail: String(r[7] || '')
    });
  });

  const customEngineers = [];
  opData.forEach(function(r) {
    const name = String(r[0] || '').trim();
    if (name && customEngineers.indexOf(name) === -1) {
      customEngineers.push(name);
    }
  });

  return {
    projects: projects,
    history: history,
    customEngineers: customEngineers
  };
}

function readSheetRows_(sheet, numCols) {
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
}

function formatDateCell_(val, pattern) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, Session.getScriptTimeZone() || 'Asia/Taipei', pattern);
  }
  return String(val).trim();
}

function getRelativeDate_(offsetDays) {
  const d = new Date();
  d.setDate(d.getDate() + offsetDays);
  return Utilities.formatDate(d, Session.getScriptTimeZone() || 'Asia/Taipei', 'yyyy-MM-dd');
}

function getNowTimestamp_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Taipei', 'yyyy-MM-dd HH:mm');
}

function getDefaultSeedData_() {
  return {
    projects: [
      {
        id: 'PRJ-2026-001',
        modelName: 'MIM-9040 旗艦摺疊機轉軸主體',
        projectName: 'T1 試模與燒結尺寸精度驗證',
        owner: '文豪',
        tasks: [
          { id: 'TSK-101', name: 'DFM 可製造性評估與模具流道審查', assignee: '文豪', startDate: getRelativeDate_(-14), dueDate: getRelativeDate_(-5), progress: 100, completed: true },
          { id: 'TSK-102', name: '高強度不鏽鋼餵料混煉與射出成型 DOE', assignee: '泰鈺', startDate: getRelativeDate_(-7), dueDate: getRelativeDate_(-2), progress: 75, completed: false },
          { id: 'TSK-103', name: '催化脫脂與真空燒結收縮率補償確認', assignee: '柏元', startDate: getRelativeDate_(-2), dueDate: getRelativeDate_(2), progress: 40, completed: false },
          { id: 'TSK-104', name: '二次元尺寸全檢與 CPK 報告提交客戶', assignee: '欣琳', startDate: getRelativeDate_(2), dueDate: getRelativeDate_(8), progress: 0, completed: false }
        ]
      },
      {
        id: 'PRJ-2026-002',
        modelName: 'SUS-316L 穿戴裝置錶殼結構件',
        projectName: 'EVT 工程驗證與表面拋光良率提升',
        owner: '泰鈺',
        tasks: [
          { id: 'TSK-201', name: '生胚毛邊抑制與保壓曲線最佳化', assignee: '泰鈺', startDate: getRelativeDate_(-10), dueDate: getRelativeDate_(-3), progress: 100, completed: true },
          { id: 'TSK-202', name: 'CNC 後加工治具驗證與孔位同心度調校', assignee: '文豪', startDate: getRelativeDate_(-4), dueDate: getRelativeDate_(1), progress: 65, completed: false },
          { id: 'TSK-203', name: '鹽霧測試與外觀刮傷極限樣板簽核', assignee: '欣琳', startDate: getRelativeDate_(1), dueDate: getRelativeDate_(10), progress: 10, completed: false }
        ]
      },
      {
        id: 'PRJ-2026-003',
        modelName: 'TI-64 航太感測器微型外殼',
        projectName: '新材料導入與氣氛燒結測試',
        owner: '柏元',
        tasks: [
          { id: 'TSK-301', name: '鈦合金粉末粒徑分佈與氧含量進料檢驗', assignee: '柏元', startDate: getRelativeDate_(-8), dueDate: getRelativeDate_(-1), progress: 100, completed: true },
          { id: 'TSK-302', name: '高真空燒結爐溫區均勻性校準與試燒', assignee: '柏元', startDate: getRelativeDate_(-1), dueDate: getRelativeDate_(5), progress: 30, completed: false }
        ]
      }
    ],
    history: [
      {
        id: 'LOG-004',
        timestamp: getRelativeDate_(0) + ' 09:40',
        operator: '文豪',
        projectId: 'PRJ-2026-002',
        modelName: 'SUS-316L 穿戴裝置錶殼結構件',
        taskName: 'CNC 後加工治具驗證與孔位同心度調校',
        actionType: '進度更新',
        detail: '進度由 40% 更新為 65%；備註：已完成第 2 組氣動治具試切，同心度誤差縮小至 0.015mm 以內'
      },
      {
        id: 'LOG-003',
        timestamp: getRelativeDate_(-1) + ' 16:20',
        operator: '柏元',
        projectId: 'PRJ-2026-003',
        modelName: 'TI-64 航太感測器微型外殼',
        taskName: '鈦合金粉末粒徑分佈與氧含量進料檢驗',
        actionType: '項目結案',
        detail: '進度由 80% 更新為 100%，狀態標記為「已完成」；備註：IQC 檢驗合格（氧含量 0.14%）'
      },
      {
        id: 'LOG-002',
        timestamp: getRelativeDate_(-2) + ' 14:15',
        operator: '泰鈺',
        projectId: 'PRJ-2026-001',
        modelName: 'MIM-9040 旗艦摺疊機轉軸主體',
        taskName: '高強度不鏽鋼餵料混煉與射出成型 DOE',
        actionType: '進度更新',
        detail: '進度由 50% 更新為 75%；備註：射出成型短射問題已改善，待確認密度分布'
      },
      {
        id: 'LOG-001',
        timestamp: getRelativeDate_(-5) + ' 11:00',
        operator: '柏安',
        projectId: 'PRJ-2026-001',
        modelName: 'MIM-9040 旗艦摺疊機轉軸主體',
        taskName: 'DFM 可製造性評估與模具流道審查',
        actionType: '項目結案',
        detail: '進度更新為 100%，狀態標記為「已完成」；備註：客戶端已正式簽回 DFM 報告'
      }
    ]
  };
}
