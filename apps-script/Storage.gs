function getSpreadsheet_() {
  const scriptProps = PropertiesService.getScriptProperties();
  const configuredId = scriptProps.getProperty('SPREADSHEET_ID');

  if (configuredId) {
    return SpreadsheetApp.openById(configuredId);
  }

  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) {
    return active;
  }

  throw createAppError_(
    'SETUP_REQUIRED',
    'SPREADSHEET_ID が設定されていません。Script Properties に SPREADSHEET_ID を設定するか、スプレッドシートに紐づいたスクリプトで initializeContainerBoundSpreadsheet() を実行してください。'
  );
}

function updateSpreadsheetProperties_(ss) {
  const props = PropertiesService.getScriptProperties();
  props.setProperty('SPREADSHEET_ID', ss.getId());
}

function getSessionsSheet_(ss, options) {
  const opts = options || {};
  const sheet = ss.getSheetByName(APP_CONFIG.sheetNames.sessions);
  if (!sheet) {
    throw createAppError_('SETUP_INCOMPLETE', 'Sessions シートが見つかりません。initializeSpreadsheet() を実行してください。');
  }
  if (opts.validateHeader) {
    validateSessionsHeader_(sheet);
  }
  return sheet;
}

function assertSpreadsheetStructure_(ss) {
  getSessionsSheet_(ss, { validateHeader: true });

  if (!ss.getSheetByName(APP_CONFIG.sheetNames.dashboard)) {
    throw createAppError_('SETUP_INCOMPLETE', 'Dashboard シートが見つかりません。initializeSpreadsheet() を実行してください。');
  }

  if (!ss.getSheetByName(APP_CONFIG.sheetNames.settings)) {
    throw createAppError_('SETUP_INCOMPLETE', 'Settings シートが見つかりません。initializeSpreadsheet() を実行してください。');
  }
}

function initializeSpreadsheetStructure_(ss, options) {
  const opts = options || {};
  const sessionsSheet = ensureSessionsSheet_(ss);
  normalizeSessionRowsAsText_(sessionsSheet);
  upsertSettingsSheet_(ss, opts.forceSettingsRefresh === true);
  rebuildDashboardSheet_(ss, opts.rebuildDashboard === true);

  try {
    ss.setSpreadsheetTimeZone(getTimezone_());
  } catch (error) {
    // 権限不足や互換差異があっても致命ではないため継続
  }

  return sessionsSheet;
}

function ensureSessionsSheet_(ss) {
  let sheet = ss.getSheetByName(APP_CONFIG.sheetNames.sessions);
  if (!sheet) {
    sheet = ss.insertSheet(APP_CONFIG.sheetNames.sessions);
  }

  const headerRange = sheet.getRange(1, 1, 1, APP_CONFIG.headers.length);
  const currentHeaders = headerRange.getDisplayValues()[0];
  const hasAnyHeader = currentHeaders.some(function(value) { return value !== ''; });

  if (!hasAnyHeader) {
    headerRange.setValues([APP_CONFIG.headers]);
  } else {
    validateSessionsHeader_(sheet);
  }

  applySessionsSheetFormatting_(sheet);
  return sheet;
}

function upsertSettingsSheet_(ss, forceRefresh) {
  let sheet = ss.getSheetByName(APP_CONFIG.sheetNames.settings);
  if (!sheet) {
    sheet = ss.insertSheet(APP_CONFIG.sheetNames.settings);
  }

  const data = [
    ['key', 'value', 'description'],
    ['APP_NAME', APP_CONFIG.appName, 'アプリ名'],
    ['APP_VERSION', APP_CONFIG.version, 'アプリのバージョン'],
    ['TIMEZONE', getTimezone_(), 'Apps Script と Sheets の標準タイムゾーン'],
    ['UTC_OFFSET', APP_CONFIG.utcOffset, '日時文字列の解釈に使うオフセット'],
    ['SPREADSHEET_ID', ss.getId(), '現在利用している Google Spreadsheet ID'],
    ['TRANSPORT_CAR', '車', '交通手段ラベル'],
    ['TRANSPORT_BICYCLE', '自転車', '交通手段ラベル'],
    ['TRANSPORT_WALK', '徒歩', '交通手段ラベル'],
    ['TRANSPORT_HOME', '自宅', '交通手段ラベル'],
    ['BUILD_POLICY', 'reads_are_validate_only', '参照系 API はシート構造を再作成しない'],
    ['NOTE', 'このシートは設定参照用です。必要なければ編集しないでください。', '説明']
  ];

  const initialized = sheet.getLastRow() > 0 && sheet.getRange('A1').getDisplayValue() === 'key';
  if (!initialized || forceRefresh) {
    sheet.clear();
    sheet.getRange(1, 1, data.length, data[0].length).setValues(data);
  }

  sheet.setFrozenRows(1);
  sheet.setColumnWidths(1, 3, 220);
  sheet.getRange('A1:C1')
    .setBackground('#203864')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  sheet.getRange('A:A').setFontWeight('bold');
  sheet.getRange('A1:C' + Math.max(sheet.getLastRow(), data.length)).setWrap(true);
}

function rebuildDashboardSheet_(ss, rebuild) {
  let sheet = ss.getSheetByName(APP_CONFIG.sheetNames.dashboard);
  if (!sheet) {
    sheet = ss.insertSheet(APP_CONFIG.sheetNames.dashboard);
  }

  if (!rebuild && sheet.getLastRow() > 0) {
    return;
  }

  sheet.clear();

  const currentMonth = Utilities.formatDate(new Date(), getTimezone_(), 'yyyy-MM');
  const dayRows = [];

  for (let row = APP_CONFIG.dashboard.startRow; row <= APP_CONFIG.dashboard.endRow; row += 1) {
    const day = row - (APP_CONFIG.dashboard.startRow - 1);
    const dateFormula =
      '=IF(DATE(VALUE(LEFT($B$2,4)),VALUE(RIGHT($B$2,2)),' + day +
      ')>EOMONTH(DATE(VALUE(LEFT($B$2,4)),VALUE(RIGHT($B$2,2)),1),0),"",TEXT(DATE(VALUE(LEFT($B$2,4)),VALUE(RIGHT($B$2,2)),' +
      day + '),"yyyy-mm-dd"))';
    dayRows.push([
      dateFormula,
      '=IF($A' + row + '="","",COUNTIF(Sessions!$B$2:$B,$A' + row + '))',
      '=IF($A' + row + '="","",SUMIF(Sessions!$B$2:$B,$A' + row + ',Sessions!$J$2:$J))',
      '=IF($C' + row + '="","",INT($C' + row + '/60)&"h "&MOD($C' + row + ',60)&"m")',
      ''
    ]);
  }

  sheet.getRange('A1').setValue(APP_CONFIG.appName + ' ダッシュボード');
  sheet.getRange('A1').setFontSize(16).setFontWeight('bold');

  sheet.getRange('A2:H2').setValues([[
    '対象月',
    currentMonth,
    '月合計(分)',
    '',
    '月合計',
    '',
    'セッション数',
    ''
  ]]);
  sheet.getRange('D2').setFormula('=SUM(C' + APP_CONFIG.dashboard.startRow + ':C' + APP_CONFIG.dashboard.endRow + ')');
  sheet.getRange('F2').setFormula('=IF(D2="","",INT(D2/60)&"h "&MOD(D2,60)&"m")');
  sheet.getRange('H2').setFormula('=SUM(B' + APP_CONFIG.dashboard.startRow + ':B' + APP_CONFIG.dashboard.endRow + ')');

  sheet.getRange('A4:E4').setValues([['日付', '件数', '合計(分)', '表示', 'メモ']]);
  sheet.getRange(APP_CONFIG.dashboard.startRow, 1, dayRows.length, 4).setFormulas(
    dayRows.map(function(row) { return row.slice(0, 4); })
  );
  sheet.getRange(APP_CONFIG.dashboard.startRow, 5, dayRows.length, 1).setValues(
    dayRows.map(function(row) { return [row[4]]; })
  );

  sheet.getRange('A2:H2')
    .setBackground('#203864')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  sheet.getRange('A4:E4')
    .setBackground('#203864')
    .setFontColor('#ffffff')
    .setFontWeight('bold');

  sheet.getRange('A' + APP_CONFIG.dashboard.startRow + ':A' + APP_CONFIG.dashboard.endRow).setNumberFormat('@');
  sheet.getRange('B' + APP_CONFIG.dashboard.startRow + ':C' + APP_CONFIG.dashboard.endRow).setNumberFormat('0');
  sheet.getRange('A1:H' + APP_CONFIG.dashboard.endRow).setWrap(true);
  sheet.setFrozenRows(4);
  sheet.setColumnWidths(1, 1, 120);
  sheet.setColumnWidths(2, 1, 90);
  sheet.setColumnWidths(3, 1, 100);
  sheet.setColumnWidths(4, 1, 120);
  sheet.setColumnWidths(5, 1, 180);
  sheet.setColumnWidths(6, 1, 120);
  sheet.setColumnWidths(7, 1, 100);
  sheet.setColumnWidths(8, 1, 90);
}

function validateSessionsHeader_(sheet) {
  const currentHeaders = sheet.getRange(1, 1, 1, APP_CONFIG.headers.length).getDisplayValues()[0];
  for (let index = 0; index < APP_CONFIG.headers.length; index += 1) {
    if (currentHeaders[index] !== APP_CONFIG.headers[index]) {
      throw createAppError_(
        'SHEET_STRUCTURE_INVALID',
        'Sessions シートの列構成が想定と異なります。列の並び替えやヘッダー変更を元に戻すか、新しいシートで再初期化してください。'
      );
    }
  }
}

function applySessionsSheetFormatting_(sheet) {
  sheet.setFrozenRows(1);
  sheet.setColumnWidths(1, 1, 240);
  sheet.setColumnWidths(2, 1, 110);
  sheet.setColumnWidths(3, 4, 150);
  sheet.setColumnWidths(7, 2, 100);
  sheet.setColumnWidths(9, 1, 220);
  sheet.setColumnWidths(10, 1, 110);
  sheet.setColumnWidths(11, 1, 100);
  sheet.setColumnWidths(12, 2, 150);

  const header = sheet.getRange(1, 1, 1, APP_CONFIG.headers.length);
  header
    .setBackground('#203864')
    .setFontColor('#ffffff')
    .setFontWeight('bold');

  const bodyRows = Math.max(sheet.getLastRow() - 1, 1);
  sheet.getRange('B:B').setNumberFormat('@');
  sheet.getRange('C:F').setNumberFormat('@');
  sheet.getRange('L:M').setNumberFormat('@');
  sheet.getRange(2, 1, bodyRows, APP_CONFIG.headers.length).setWrap(true);
  sheet.getRange('J:J').setNumberFormat('0');
}

function normalizeSessionRowsAsText_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return;
  }

  const range = sheet.getRange(2, 1, lastRow - 1, APP_CONFIG.headers.length);
  const values = range.getValues();
  let changed = false;

  const normalized = values.map(function(row) {
    const next = row.slice();
    const mappings = [
      [1, 'date'],
      [2, 'datetime'],
      [3, 'datetime'],
      [4, 'datetime-seconds'],
      [5, 'datetime-seconds'],
      [11, 'datetime-seconds'],
      [12, 'datetime-seconds']
    ];

    mappings.forEach(function(pair) {
      const columnIndex = pair[0];
      const kind = pair[1];
      const original = next[columnIndex];
      const converted = normalizeSheetDateValue_(original, kind);
      if (original instanceof Date) {
        changed = true;
        next[columnIndex] = converted;
      }
    });

    return next;
  });

  if (changed) {
    range.setValues(normalized);
  }
}

function getSessionsSnapshot_(ss) {
  const sheet = getSessionsSheet_(ss);
  const lastRow = sheet.getLastRow();
  const snapshot = {
    sessions: [],
    byId: {},
    byDate: {},
    openSession: null
  };

  if (lastRow < 2) {
    return snapshot;
  }

  const values = sheet.getRange(2, 1, lastRow - 1, APP_CONFIG.headers.length).getValues();
  const openSessions = [];

  values.forEach(function(row, index) {
    if (!row[0]) {
      return;
    }

    const record = buildSessionRecordFromRow_(row, index + 2);
    snapshot.sessions.push(record);
    snapshot.byId[record.id] = record;

    if (!snapshot.byDate[record.workDate]) {
      snapshot.byDate[record.workDate] = [];
    }
    snapshot.byDate[record.workDate].push(record);

    if (record.status === APP_CONFIG.openStatus || (!record.endAt && record.status !== APP_CONFIG.closedStatus)) {
      openSessions.push(record);
    }
  });

  snapshot.sessions.sort(compareSessionStart_(null, null));

  Object.keys(snapshot.byDate).forEach(function(dateKey) {
    snapshot.byDate[dateKey].sort(compareSessionStart_(null, null));
  });

  if (openSessions.length > 1) {
    throw createAppError_(
      'DATA_INTEGRITY_ERROR',
      '未退勤セッションが複数あります。Sheets 上で直接編集した可能性があります。対象行を確認してください。'
    );
  }

  snapshot.openSession = openSessions.length === 1 ? openSessions[0] : null;
  return snapshot;
}

function compareSessionStart_() {
  return function(a, b) {
    const left = a.startAt || '';
    const right = b.startAt || '';
    return left.localeCompare(right);
  };
}

function buildSessionRecordFromRow_(row, rowIndex) {
  const record = {
    rowIndex: rowIndex,
    id: String(row[0] || ''),
    workDate: normalizeSheetDateValue_(row[1], 'date'),
    startAt: normalizeSheetDateValue_(row[2], 'datetime'),
    endAt: normalizeSheetDateValue_(row[3], 'datetime'),
    startTappedAt: normalizeSheetDateValue_(row[4], 'datetime-seconds'),
    endTappedAt: normalizeSheetDateValue_(row[5], 'datetime-seconds'),
    transport: String(row[6] || ''),
    transportLabel: String(row[7] || ''),
    note: String(row[8] || ''),
    durationMinutes: row[9] === '' ? '' : Number(row[9]),
    status: String(row[10] || ''),
    createdAt: normalizeSheetDateValue_(row[11], 'datetime-seconds'),
    updatedAt: normalizeSheetDateValue_(row[12], 'datetime-seconds')
  };

  if (!record.workDate || !record.startAt || !record.status) {
    throw createAppError_('DATA_INTEGRITY_ERROR', 'Sessions シートに必須値が欠けた行があります。対象行を確認してください。');
  }

  return record;
}

function normalizeSheetDateValue_(value, kind) {
  if (value === '' || value === null || typeof value === 'undefined') {
    return '';
  }

  if (value instanceof Date) {
    if (kind === 'date') {
      return formatDate_(value);
    }
    if (kind === 'datetime') {
      return formatDateTime_(value);
    }
    return formatDateTimeSeconds_(value);
  }

  return String(value).trim();
}

function getSessionsForDateFromSnapshot_(snapshot, dateKey) {
  return (snapshot.byDate[dateKey] || []).map(function(item) {
    return copySessionRecord_(item);
  });
}

function appendSession_(ss, record) {
  const sheet = getSessionsSheet_(ss);
  const rowIndex = sheet.getLastRow() + 1;
  sheet.getRange(rowIndex, 1, 1, APP_CONFIG.headers.length).setValues([sessionToRow_(record)]);
  sheet.getRange(rowIndex, 1, 1, APP_CONFIG.headers.length).setWrap(true);
  record.rowIndex = rowIndex;
}

function updateSessionRow_(ss, record) {
  const sheet = getSessionsSheet_(ss);
  sheet.getRange(record.rowIndex, 1, 1, APP_CONFIG.headers.length).setValues([sessionToRow_(record)]);
  sheet.getRange(record.rowIndex, 1, 1, APP_CONFIG.headers.length).setWrap(true);
}

function sessionToRow_(record) {
  return [
    record.id,
    record.workDate,
    record.startAt,
    record.endAt,
    record.startTappedAt,
    record.endTappedAt,
    record.transport,
    record.transportLabel,
    record.note,
    record.durationMinutes,
    record.status,
    record.createdAt,
    record.updatedAt
  ];
}

function decorateSession_(session) {
  const durationMinutes = session.durationMinutes === '' || isNaN(Number(session.durationMinutes))
    ? ''
    : Number(session.durationMinutes);
  const transport = getTransportDisplay_(session.transport, session.transportLabel);

  return {
    id: session.id,
    workDate: session.workDate,
    startAt: session.startAt,
    endAt: session.endAt,
    startTappedAt: session.startTappedAt,
    endTappedAt: session.endTappedAt,
    transport: transport.value,
    transportLabel: transport.label,
    transportIcon: transport.icon,
    note: session.note,
    durationMinutes: durationMinutes,
    durationLabel: durationMinutes === '' ? '' : formatDurationLabel_(durationMinutes),
    status: session.status,
    createdAt: session.createdAt,
    updatedAt: session.updatedAt,
    rowIndex: session.rowIndex
  };
}

function decorateSessions_(sessions) {
  return sessions.map(function(item) {
    return decorateSession_(item);
  });
}

function buildSummary_(sessions) {
  const totalMinutes = sessions.reduce(function(sum, item) {
    return sum + (item.durationMinutes === '' ? 0 : Number(item.durationMinutes));
  }, 0);

  return {
    totalMinutes: totalMinutes,
    totalLabel: formatDurationLabel_(totalMinutes),
    sessionCount: sessions.length,
    openCount: sessions.filter(function(item) { return item.status === APP_CONFIG.openStatus; }).length
  };
}
