/**
 * AIP-4 PC lending / return web app.
 * Database: a Google spreadsheet with devices, lendings, employees, audit_logs tabs.
 * Deploy inside one Google Workspace domain. Identity is resolved from the active
 * user's email and employees.email; a missing identity always fails closed.
 */
const APP = Object.freeze({
  spreadsheetId: 'PASTE_SPREADSHEET_ID_HERE',
  timeZone: 'Asia/Tokyo',
  lockWaitMs: 10000,
  maxLoanDays: 14,
  sheetNames: Object.freeze({
    devices: 'devices',
    lendings: 'lendings',
    employees: 'employees',
    audit: 'audit_logs'
  }),
  headers: Object.freeze({
    devices: ['id', 'asset_no', 'model_name', 'device_type', 'status', 'purchased_at'],
    lendings: ['id', 'device_id', 'user_id', 'lent_at', 'due_date', 'returned_at', 'purpose'],
    employees: ['id', 'name', 'department', 'employment_status', 'email'],
    audit: ['id', 'event_at', 'actor_email', 'user_id', 'action', 'asset_no', 'lending_id', 'result', 'detail']
  })
});

const MSG = Object.freeze({
  busy: 'ただいまアクセスが集中しています。しばらく待ってから再度お試しください。',
  auth: '認証情報が確認できないか、不正なリクエストです。再ログインしてからやり直してください。',
  employeeMissing: '社員情報が見つかりません。情報システム部へお問い合わせください。',
  inactive: '休職中または退職済みのステータスとなっているため、PCの貸出はできません。',
  overdue: '返却予定日を過ぎている未返却の端末（{assetNo}）があります。先に返却を行ってください。',
  oneAtATime: 'すでに端末（{assetNo}）を借りています。1人につき同時に1台までしか借りられません。',
  deviceNotFound: '指定された端末は存在しないか、貸出対象外の機器です。',
  deviceUnavailable: '選択された端末（{assetNo}）は現在貸出できない状態です（他の方が直前に借りたか、修理・廃棄済みの可能性があります）。別の端末を選択してください。',
  system: 'システムエラーが発生したため、処理を中断しました。時間をおいて再度お試しください。',
  systemAdmin: 'データの整合性を自動で戻せませんでした。処理を停止しました。情報システム部へ至急ご連絡ください。',
  returnNone: '指定された端末（{assetNo}）は貸出中ではないか、すでに返却済みです。',
  returnOwner: '他の社員が借りている端末を返却することはできません。',
  returnDeviceMismatch: '端末の状態に不整合が発生しているため返却処理を完了できません。情報システム部へご連絡ください。'
});

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('PC貸出・返却')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Run once from the Apps Script editor after setting APP.spreadsheetId. */
function setupDatabase_() {
  const ss = getSpreadsheet_();
  Object.keys(APP.sheetNames).forEach(function (key) {
    const name = APP.sheetNames[key];
    let sheet = ss.getSheetByName(name);
    if (!sheet) sheet = ss.insertSheet(name);
    const expected = APP.headers[key];
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, expected.length).setValues([expected]);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, expected.length).setFontWeight('bold');
    } else {
      const existing = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1))
        .getDisplayValues()[0].map(function (v) { return String(v).trim(); });
      const missing = expected.filter(function (header) { return existing.indexOf(header) < 0; });
      const duplicated = expected.filter(function (header) {
        return existing.filter(function (value) { return value === header; }).length > 1;
      });
      if (missing.length || duplicated.length) {
        throw new Error('シート「' + name + '」の列見出しを確認してください。' +
          (missing.length ? '不足: ' + missing.join(', ') + '。' : '') +
          (duplicated.length ? '重複: ' + duplicated.join(', ') + '。' : '') +
          '既存データを確認し、1行目を修正してから再実行してください。');
      }
      sheet.setFrozenRows(1);
    }
  });
  SpreadsheetApp.flush();
  return '4つのシートを確認しました。既存データは変更していません。';
}

/** Initial screen data. Inactive employees can still see their own return list. */
function getBootstrapData() {
  try {
    const email = activeEmail_();
    if (!email) return fail_('E-SEC-01', MSG.auth);
    const employees = readTable_('employees').records;
    const employeeMatches = employees.filter(function (row) { return normalizeEmail_(row.email) === email; });
    if (employeeMatches.length !== 1) return fail_('E-USR-01', MSG.employeeMissing);
    const employee = employeeMatches[0];
    if (isBlank_(employee.id)) return fail_('E-USR-01', MSG.employeeMissing);
    if (employees.filter(function (row) { return idEquals_(row.id, employee.id); }).length !== 1) {
      return fail_('E-USR-01', MSG.employeeMissing);
    }

    const devices = readTable_('devices').records;
    const loans = readTable_('lendings').records;
    const myOpen = loans.filter(function (row) {
      return idEquals_(row.user_id, employee.id) && isBlank_(row.returned_at);
    });
    const openByAsset = {};
    const deviceCountByAsset = {};
    loans.filter(function (row) { return isBlank_(row.returned_at); }).forEach(function (row) {
      const assetNo = String(row.device_id || '').trim();
      openByAsset[assetNo] = (openByAsset[assetNo] || 0) + 1;
    });
    devices.forEach(function (row) {
      const assetNo = String(row.asset_no || '').trim();
      deviceCountByAsset[assetNo] = (deviceCountByAsset[assetNo] || 0) + 1;
    });
    const today = todayKey_();
    const availableDevices = devices.filter(function (row) {
      return String(row.device_type || '').trim() === 'LAPTOP' &&
        String(row.status || '').trim() === 'AVAILABLE' &&
        deviceCountByAsset[String(row.asset_no || '').trim()] === 1 &&
        (openByAsset[String(row.asset_no || '').trim()] || 0) === 0;
    }).map(function (row) {
      return { assetNo: String(row.asset_no), modelName: String(row.model_name || '') };
    });
    const returns = myOpen.map(function (row) {
      const assetNo = String(row.device_id || '').trim();
      const device = devices.find(function (d) { return String(d.asset_no || '').trim() === assetNo; });
      const dueKey = dateKey_(row.due_date);
      return {
        lendingId: String(row.id || ''),
        assetNo: assetNo,
        modelName: device ? String(device.model_name || '') : '',
        dueDate: dueKey ? dueKey.replace(/-/g, '/') : '日付未登録',
        overdue: !dueKey || dueKey < today,
        needsAdmin: (openByAsset[assetNo] || 0) !== 1 || deviceCountByAsset[assetNo] !== 1 ||
          !device || String(device.status || '').trim() !== 'LENT'
      };
    });
    return {
      ok: true,
      user: {
        id: String(employee.id),
        name: String(employee.name || ''),
        department: String(employee.department || ''),
        employmentStatus: String(employee.employment_status || ''),
        email: email
      },
      canBorrow: String(employee.employment_status || '').trim() === 'ACTIVE',
      availableDevices: availableDevices,
      returns: returns,
      today: today,
      maxDueDate: addDaysKey_(today, APP.maxLoanDays)
    };
  } catch (err) {
    console.error('getBootstrapData failed: ' + errorText_(err));
    return fail_('E-SYS-02', MSG.system);
  }
}

/** Server-side validation before showing the confirmation view. */
function validateLendRequest(assetNo, userId, dueDate, purpose) {
  try {
    const email = activeEmail_();
    const checked = validateLend_(assetNo, userId, dueDate, purpose, email);
    return checked.ok ? { ok: true, dueDate: checked.dueKey.replace(/-/g, '/') } : checked;
  } catch (err) {
    console.error('validateLendRequest failed: ' + errorText_(err));
    return fail_('E-SYS-02', MSG.system);
  }
}

/**
 * Confirm a loan. Lock is acquired before any database reads and held through
 * both writes, flushes, audit logging, and final flush.
 */
function lendDevice(assetNo, userId, dueDate, purpose) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(APP.lockWaitMs)) return fail_('E-SYS-01', MSG.busy);

  let deviceTable;
  let deviceRow;
  let lendingTable;
  let lendingRowNumber;
  let deviceWriteAttempted = false;
  let lendingWriteAttempted = false;
  let committed = false;
  let actor;
  let lendingId = '';
  const normalizedAssetNo = String(assetNo || '').trim();
  try {
    const email = activeEmail_();
    const checked = validateLend_(assetNo, userId, dueDate, purpose, email);
    if (!checked.ok) return checked;
    actor = checked.employee;
    deviceTable = checked.deviceTable;
    deviceRow = checked.deviceRow;
    lendingTable = checked.lendingTable;

    lendingId = nextLendingId_(lendingTable.records);
    const now = new Date();
    const rowValues = makeRowValues_(lendingTable, {
      id: lendingId,
      device_id: normalizedAssetNo,
      user_id: String(actor.id),
      lent_at: now,
      due_date: dateValue_(checked.dueKey),
      returned_at: '',
      purpose: safeCellText_(checked.purpose)
    });
    lendingRowNumber = lendingTable.sheet.getLastRow() + 1;

    deviceWriteAttempted = true;
    setCell_(deviceTable, deviceRow, 'status', 'LENT');
    SpreadsheetApp.flush();

    lendingWriteAttempted = true;
    lendingTable.sheet.getRange(lendingRowNumber, 1, 1, rowValues.length).setValues([rowValues]);
    SpreadsheetApp.flush();
    committed = true;

    const auditOk = writeAudit_({
      actorEmail: email,
      userId: actor.id,
      action: 'LEND',
      assetNo: normalizedAssetNo,
      lendingId: lendingId,
      detail: 'due_date=' + checked.dueKey
    });
    return {
      ok: true,
      lendingId: lendingId,
      warning: !auditOk,
      message: auditOk ? '貸出が完了しました。' : '貸出は完了しましたが、監査ログを記録できませんでした。管理者に連絡してください。'
    };
  } catch (err) {
    console.error('lendDevice failed: ' + errorText_(err));
    let rollbackOk = true;
    if (!committed && lendingWriteAttempted && lendingTable && lendingRowNumber) {
      try {
        const values = lendingTable.sheet.getRange(lendingRowNumber, 1, 1, lendingTable.sheet.getLastColumn()).getValues()[0];
        const idColumn = lendingTable.column('id');
        if (String(values[idColumn - 1] || '') === lendingId) {
          lendingTable.sheet.getRange(lendingRowNumber, 1, 1, values.length).clearContent();
          SpreadsheetApp.flush();
        }
      } catch (rollbackLedgerError) {
        rollbackOk = false;
        console.error('lend rollback ledger failed: ' + errorText_(rollbackLedgerError));
      }
    }
    if (!committed && deviceWriteAttempted && deviceTable && deviceRow) {
      try {
        setCell_(deviceTable, deviceRow, 'status', rollbackOk ? 'AVAILABLE' : 'LENT');
        SpreadsheetApp.flush();
      } catch (rollbackDeviceError) {
        rollbackOk = false;
        console.error('lend rollback device failed: ' + errorText_(rollbackDeviceError));
      }
    }
    if (!rollbackOk) {
      logCritical_('lend rollback failed', { email: activeEmailSafe_(), userId: userId, assetNo: normalizedAssetNo, lendingId: lendingId });
      return fail_('E-SYS-02', MSG.systemAdmin);
    }
    return fail_('E-SYS-02', MSG.system);
  } finally {
    flushAndRelease_(lock);
  }
}

/** Confirm a return. Returns are allowed for inactive employees who own the loan. */
function returnDevice(assetNo, userId) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(APP.lockWaitMs)) return fail_('E-SYS-01', MSG.busy);

  let lendingTable;
  let lendingRow;
  let deviceTable;
  let deviceRow;
  let returnedAtWriteAttempted = false;
  let deviceWriteAttempted = false;
  let committed = false;
  let actor;
  let targetLending;
  const normalizedAssetNo = String(assetNo || '').trim();
  try {
    const email = activeEmail_();
    if (!email) return fail_('E-SEC-01', MSG.auth);
    const employees = readTable_('employees').records;
    const actorMatches = employees.filter(function (row) { return normalizeEmail_(row.email) === email; });
    if (actorMatches.length !== 1) return fail_('E-SEC-01', MSG.auth);
    actor = actorMatches[0];
    if (isBlank_(actor.id)) return fail_('E-SEC-01', MSG.auth);
    if (employees.filter(function (row) { return idEquals_(row.id, actor.id); }).length !== 1) return fail_('E-SEC-01', MSG.auth);
    if (!idEquals_(userId, actor.id)) return fail_('E-SEC-01', MSG.auth);
    if (!normalizedAssetNo) return fail_('E-RET-01', MSG.returnNone.replace('{assetNo}', ''));

    lendingTable = readTable_('lendings');
    const openLoans = lendingTable.records.filter(function (row) {
      return String(row.device_id || '').trim() === normalizedAssetNo && isBlank_(row.returned_at);
    });
    if (openLoans.length === 0) return fail_('E-RET-01', MSG.returnNone.replace('{assetNo}', normalizedAssetNo));
    if (openLoans.length > 1) return fail_('E-RET-01', '未返却の貸出記録が複数あります。処理を停止しました。情報システム部へご連絡ください。');
    targetLending = openLoans[0];
    if (!idEquals_(targetLending.user_id, actor.id)) return fail_('E-RET-02', MSG.returnOwner);

    deviceTable = readTable_('devices');
    const deviceMatches = deviceTable.records.filter(function (row) { return String(row.asset_no || '').trim() === normalizedAssetNo; });
    deviceRow = deviceMatches.length === 1 ? deviceMatches[0] : null;
    if (!deviceRow || String(deviceRow.status || '').trim() !== 'LENT') {
      return fail_('E-RET-03', MSG.returnDeviceMismatch);
    }

    lendingRow = targetLending;
    const returnedAt = new Date();
    returnedAtWriteAttempted = true;
    setCell_(lendingTable, lendingRow, 'returned_at', returnedAt);
    SpreadsheetApp.flush();

    deviceWriteAttempted = true;
    setCell_(deviceTable, deviceRow, 'status', 'AVAILABLE');
    SpreadsheetApp.flush();
    committed = true;

    const auditOk = writeAudit_({
      actorEmail: email,
      userId: actor.id,
      action: 'RETURN',
      assetNo: normalizedAssetNo,
      lendingId: targetLending.id,
      detail: 'returned_at=' + Utilities.formatDate(returnedAt, APP.timeZone, 'yyyy/MM/dd HH:mm:ss')
    });
    return {
      ok: true,
      warning: !auditOk,
      message: auditOk ? '返却が完了しました。' : '返却は完了しましたが、監査ログを記録できませんでした。管理者に連絡してください。'
    };
  } catch (err) {
    console.error('returnDevice failed: ' + errorText_(err));
    let rollbackOk = true;
    if (!committed && deviceWriteAttempted && deviceTable && deviceRow) {
      try {
        setCell_(deviceTable, deviceRow, 'status', 'LENT');
        SpreadsheetApp.flush();
      } catch (rollbackDeviceError) {
        rollbackOk = false;
        console.error('return rollback device failed: ' + errorText_(rollbackDeviceError));
      }
    }
    if (!committed && returnedAtWriteAttempted && lendingTable && lendingRow) {
      try {
        setCell_(lendingTable, lendingRow, 'returned_at', '');
        SpreadsheetApp.flush();
      } catch (rollbackLedgerError) {
        rollbackOk = false;
        console.error('return rollback ledger failed: ' + errorText_(rollbackLedgerError));
      }
    }
    if (!rollbackOk) {
      logCritical_('return rollback failed', { email: activeEmailSafe_(), userId: userId, assetNo: normalizedAssetNo, lendingId: targetLending && targetLending.id });
      return fail_('E-SYS-02', MSG.systemAdmin);
    }
    return fail_('E-SYS-02', MSG.system);
  } finally {
    flushAndRelease_(lock);
  }
}

function validateLend_(assetNo, userId, dueDate, purpose, email) {
  if (!email) return fail_('E-SEC-01', MSG.auth);
  const employeeTable = readTable_('employees');
  const employeeMatches = employeeTable.records.filter(function (row) { return normalizeEmail_(row.email) === email; });
  if (employeeMatches.length === 1 && !idEquals_(userId, employeeMatches[0].id)) {
    return fail_('E-SEC-01', MSG.auth);
  }

  const cleanAssetNo = String(assetNo || '').trim();
  if (!cleanAssetNo) return fail_('E-VAL-01', '貸し出す端末（機種）を選択してください。');
  if (isBlank_(dueDate)) return fail_('E-VAL-02', '返却予定日を入力してください。');
  const dueKey = parseDateInput_(dueDate);
  if (!dueKey) return fail_('E-VAL-03', '返却予定日は実在する日付（YYYY/MM/DD形式）で正しく入力してください。');
  const today = todayKey_();
  if (dueKey < today) return fail_('E-VAL-04', '返却予定日に過去の日付は指定できません。本日以降の日付を指定してください。');
  if (dueKey > addDaysKey_(today, APP.maxLoanDays)) return fail_('E-VAL-05', '返却予定日は本日から14日以内の日付を指定してください。');

  const cleanPurpose = trimWide_(purpose);
  if (!cleanPurpose || /[\u0000-\u001f\u007f]/.test(cleanPurpose)) {
    return fail_('E-VAL-06', '利用目的を入力してください。');
  }
  if (cleanPurpose.length > 100) return fail_('E-VAL-07', '利用目的は100文字以内で入力してください。');

  if (employeeMatches.length !== 1) return fail_('E-USR-01', MSG.employeeMissing);
  const employee = employeeMatches[0];
  if (isBlank_(employee.id)) return fail_('E-USR-01', MSG.employeeMissing);
  if (employeeTable.records.filter(function (row) { return idEquals_(row.id, employee.id); }).length !== 1) {
    return fail_('E-USR-01', MSG.employeeMissing);
  }
  if (!idEquals_(userId, employee.id)) return fail_('E-SEC-01', MSG.auth);
  if (String(employee.employment_status || '').trim() !== 'ACTIVE') return fail_('E-USR-02', MSG.inactive);

  const lendingTable = readTable_('lendings');
  const openForUser = lendingTable.records.filter(function (row) {
    return idEquals_(row.user_id, employee.id) && isBlank_(row.returned_at);
  });
  const overdue = openForUser.find(function (row) {
    const key = dateKey_(row.due_date);
    return !key || key < today;
  });
  if (overdue) {
    return fail_('E-USR-03', MSG.overdue.replace('{assetNo}', String(overdue.device_id || '不明')));
  }
  if (openForUser.length > 0) {
    return fail_('E-USR-04', MSG.oneAtATime.replace('{assetNo}', String(openForUser[0].device_id || '不明')));
  }

  const deviceTable = readTable_('devices');
  const deviceMatches = deviceTable.records.filter(function (row) { return String(row.asset_no || '').trim() === cleanAssetNo; });
  const device = deviceMatches.length === 1 ? deviceMatches[0] : null;
  if (deviceMatches.length > 1) {
    return fail_('E-DEV-02', '端末マスタに同じ資産番号が複数登録されています。処理を停止しました。情報システム部へご連絡ください。');
  }
  if (!device || String(device.device_type || '').trim() !== 'LAPTOP') return fail_('E-DEV-01', MSG.deviceNotFound);
  const openForDevice = lendingTable.records.filter(function (row) {
    return String(row.device_id || '').trim() === cleanAssetNo && isBlank_(row.returned_at);
  });
  if (String(device.status || '').trim() !== 'AVAILABLE' || openForDevice.length > 0) {
    return fail_('E-DEV-02', MSG.deviceUnavailable.replace('{assetNo}', cleanAssetNo));
  }
  return {
    ok: true,
    employee: employee,
    purpose: cleanPurpose,
    dueKey: dueKey,
    deviceTable: deviceTable,
    deviceRow: device,
    lendingTable: lendingTable
  };
}

function getSpreadsheet_() {
  if (!APP.spreadsheetId || APP.spreadsheetId === 'PASTE_SPREADSHEET_ID_HERE') {
    throw new Error('Code.gs の APP.spreadsheetId に対象スプレッドシートのIDを設定してください。');
  }
  return SpreadsheetApp.openById(APP.spreadsheetId);
}

function readTable_(key) {
  const name = APP.sheetNames[key];
  const sheet = getSpreadsheet_().getSheetByName(name);
  if (!sheet || sheet.getLastRow() < 1) throw new Error('シートがありません。先に setupDatabase_() を実行してください: ' + name);
  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(function (v) { return String(v).trim(); });
  const missing = APP.headers[key].filter(function (header) { return headers.indexOf(header) < 0; });
  if (missing.length) throw new Error('シート「' + name + '」の列が不足しています: ' + missing.join(', '));
  const duplicated = APP.headers[key].filter(function (header) {
    return headers.filter(function (value) { return value === header; }).length > 1;
  });
  if (duplicated.length) throw new Error('シート「' + name + '」の列見出しが重複しています: ' + duplicated.join(', '));
  const columns = {};
  headers.forEach(function (header, index) { if (header) columns[header] = index + 1; });
  const records = [];
  for (let i = 1; i < values.length; i++) {
    const cells = values[i];
    if (cells.every(isBlank_)) continue;
    const record = { _row: i + 1 };
    headers.forEach(function (header, index) { if (header) record[header] = cells[index]; });
    records.push(record);
  }
  return {
    sheet: sheet,
    headers: headers,
    records: records,
    column: function (header) {
      if (!columns[header]) throw new Error('列がありません: ' + name + '.' + header);
      return columns[header];
    }
  };
}

function setCell_(table, row, field, value) {
  table.sheet.getRange(row._row, table.column(field)).setValue(value);
}

function makeRowValues_(table, fields) {
  const row = new Array(table.sheet.getLastColumn()).fill('');
  Object.keys(fields).forEach(function (field) { row[table.column(field) - 1] = fields[field]; });
  return row;
}

function writeAudit_(event) {
  try {
    const table = readTable_('audit');
    const rowNumber = table.sheet.getLastRow() + 1;
    const row = makeRowValues_(table, {
      id: Utilities.getUuid(),
      event_at: new Date(),
      actor_email: event.actorEmail,
      user_id: String(event.userId),
      action: event.action,
      asset_no: event.assetNo,
      lending_id: String(event.lendingId || ''),
      result: 'SUCCESS',
      detail: safeCellText_(event.detail || '')
    });
    table.sheet.getRange(rowNumber, 1, 1, row.length).setValues([row]);
    SpreadsheetApp.flush();
    return true;
  } catch (err) {
    console.error('audit write failed after successful business operation: ' + errorText_(err));
    return false;
  }
}

function nextLendingId_(records) {
  let max = 0;
  records.forEach(function (row) {
    const match = String(row.id || '').match(/^L-(\d+)$/i);
    if (match) max = Math.max(max, Number(match[1]));
  });
  const properties = PropertiesService.getScriptProperties();
  const stored = Number(properties.getProperty('LAST_LENDING_SEQUENCE') || 0);
  const next = Math.max(max, stored) + 1;
  properties.setProperty('LAST_LENDING_SEQUENCE', String(next));
  return 'L-' + String(next).padStart(3, '0');
}

function activeEmail_() {
  return normalizeEmail_(Session.getActiveUser().getEmail());
}

function activeEmailSafe_() {
  try { return activeEmail_(); } catch (err) { return ''; }
}

function normalizeEmail_(value) {
  return String(value || '').trim().toLowerCase();
}

function idEquals_(a, b) {
  return String(a === null || a === undefined ? '' : a).trim() ===
    String(b === null || b === undefined ? '' : b).trim();
}

function trimWide_(value) {
  return String(value === null || value === undefined ? '' : value).replace(/^[\s\u3000]+|[\s\u3000]+$/g, '');
}

function safeCellText_(value) {
  const text = String(value === null || value === undefined ? '' : value);
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

function isBlank_(value) {
  return value === null || value === undefined || value === '' || (typeof value === 'string' && value.trim() === '');
}

function parseDateInput_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) return Utilities.formatDate(value, APP.timeZone, 'yyyy-MM-dd');
  const match = String(value || '').trim().match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (!match) return '';
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const check = new Date(Date.UTC(year, month - 1, day));
  if (check.getUTCFullYear() !== year || check.getUTCMonth() !== month - 1 || check.getUTCDate() !== day) return '';
  return String(year).padStart(4, '0') + '-' + String(month).padStart(2, '0') + '-' + String(day).padStart(2, '0');
}

function dateKey_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) return Utilities.formatDate(value, APP.timeZone, 'yyyy-MM-dd');
  return parseDateInput_(value);
}

function todayKey_() {
  return Utilities.formatDate(new Date(), APP.timeZone, 'yyyy-MM-dd');
}

function addDaysKey_(key, days) {
  const parts = key.split('-').map(Number);
  const date = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2] + days));
  return date.getUTCFullYear() + '-' + String(date.getUTCMonth() + 1).padStart(2, '0') + '-' + String(date.getUTCDate()).padStart(2, '0');
}

function dateValue_(key) {
  return new Date(key + 'T12:00:00+09:00');
}

function fail_(code, message) {
  return { ok: false, code: code, message: message };
}

function flushAndRelease_(lock) {
  try {
    SpreadsheetApp.flush();
  } catch (err) {
    console.error('final flush failed: ' + errorText_(err));
  } finally {
    try { lock.releaseLock(); } catch (err) { console.error('lock release failed: ' + errorText_(err)); }
  }
}

function logCritical_(message, details) {
  console.error('CRITICAL ' + message + ': ' + JSON.stringify(details));
}

function errorText_(err) {
  return err && err.stack ? String(err.stack) : String(err);
}
