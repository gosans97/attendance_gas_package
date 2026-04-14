function getTimezone_() {
  const props = PropertiesService.getScriptProperties();
  return props.getProperty('TIMEZONE') || APP_CONFIG.timezone;
}

function getTodayDateKey_() {
  return Utilities.formatDate(new Date(), getTimezone_(), 'yyyy-MM-dd');
}

function formatDate_(date) {
  return Utilities.formatDate(date, getTimezone_(), 'yyyy-MM-dd');
}

function formatDateTime_(date) {
  return Utilities.formatDate(date, getTimezone_(), 'yyyy-MM-dd HH:mm');
}

function formatDateTimeSeconds_(date) {
  return Utilities.formatDate(date, getTimezone_(), 'yyyy-MM-dd HH:mm:ss');
}

function normalizeDateKey_(value) {
  const input = String(value || '').trim();
  if (!input) {
    return getTodayDateKey_();
  }

  if (!/^\d{4}-\d{2}-\d{2}$/.test(input)) {
    throw createAppError_('VALIDATION_ERROR', '日付は yyyy-MM-dd 形式で指定してください。');
  }

  return input;
}

function normalizeDateTimeLocal_(value) {
  if (value instanceof Date) {
    if (isNaN(value.getTime())) {
      throw createAppError_('DATA_INTEGRITY_ERROR', '日時の解析に失敗しました。');
    }
    return formatDateTimeSeconds_(value);
  }

  const input = String(value || '').trim();
  if (!input) {
    return '';
  }

  const normalized = input.replace('T', ' ');
  const minuteMatch = normalized.match(/^(\d{4}-\d{2}-\d{2}) (\d{2}):(\d{2})$/);
  if (minuteMatch) {
    return minuteMatch[1] + ' ' + minuteMatch[2] + ':' + minuteMatch[3];
  }

  const secondMatch = normalized.match(/^(\d{4}-\d{2}-\d{2}) (\d{2}):(\d{2}):(\d{2})$/);
  if (secondMatch) {
    return secondMatch[1] + ' ' + secondMatch[2] + ':' + secondMatch[3];
  }

  throw createAppError_(
    'VALIDATION_ERROR',
    '日時は yyyy-MM-ddTHH:mm または yyyy-MM-dd HH:mm 形式で指定してください。'
  );
}

function parseLocalDateTimeToMs_(value) {
  const normalized = normalizeDateTimeLocal_(value);
  if (!normalized) {
    throw createAppError_('VALIDATION_ERROR', '日時が空です。');
  }

  const hasSeconds = /^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$/.test(normalized);
  const iso = normalized.replace(' ', 'T') + (hasSeconds ? '' : ':00') + APP_CONFIG.utcOffset;
  const date = new Date(iso);
  const ms = date.getTime();
  if (isNaN(ms)) {
    throw createAppError_('DATA_INTEGRITY_ERROR', '日時の解析に失敗しました: ' + value);
  }
  return ms;
}

function sanitizeNote_(note) {
  const input = String(note || '').trim();
  if (input.length > APP_CONFIG.noteMaxLength) {
    throw createAppError_('VALIDATION_ERROR', 'メモは ' + APP_CONFIG.noteMaxLength + ' 文字以内にしてください。');
  }
  return input;
}

function validateTransport_(value) {
  const target = String(value || '').trim();
  const transport = getTransportByValue_(target);
  if (!transport) {
    throw createAppError_('VALIDATION_ERROR', '交通手段が不正です。');
  }
  return transport;
}

function getTransportByValue_(value) {
  for (let i = 0; i < APP_CONFIG.transportOptions.length; i += 1) {
    if (APP_CONFIG.transportOptions[i].value === value) {
      return APP_CONFIG.transportOptions[i];
    }
  }
  return null;
}

function getTransportDisplay_(value, labelFallback) {
  const transport = getTransportByValue_(value);
  if (transport) {
    return transport;
  }
  return {
    value: String(value || 'unknown'),
    label: String(labelFallback || '不明'),
    icon: '❓'
  };
}

function formatDurationLabel_(minutes) {
  const total = Number(minutes || 0);
  const hours = Math.floor(total / 60);
  const remain = total % 60;
  return hours + 'h ' + ('0' + remain).slice(-2) + 'm';
}

function parseSpreadsheetId_(spreadsheetId) {
  const raw = String(spreadsheetId || '').trim();
  if (!raw) {
    throw createAppError_('VALIDATION_ERROR', 'SPREADSHEET_ID が空です。');
  }

  if (raw.indexOf('http') === 0) {
    const match = raw.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
    if (match && match[1]) {
      return match[1];
    }
  }

  if (/^[a-zA-Z0-9-_]+$/.test(raw)) {
    return raw;
  }

  throw createAppError_('VALIDATION_ERROR', 'Spreadsheet URL または ID から SPREADSHEET_ID を抽出できませんでした。');
}

function copySessionRecord_(record) {
  return {
    rowIndex: record.rowIndex,
    id: record.id,
    workDate: record.workDate,
    startAt: record.startAt,
    endAt: record.endAt,
    startTappedAt: record.startTappedAt,
    endTappedAt: record.endTappedAt,
    transport: record.transport,
    transportLabel: record.transportLabel,
    note: record.note,
    durationMinutes: record.durationMinutes,
    status: record.status,
    createdAt: record.createdAt,
    updatedAt: record.updatedAt
  };
}

function createAppError_(code, message, extras) {
  const error = new Error(message);
  error.appCode = code || 'RUNTIME_ERROR';
  const detail = extras || {};
  Object.keys(detail).forEach(function(key) {
    error[key] = detail[key];
  });
  return error;
}

function safeRun_(handler) {
  try {
    const result = handler() || {};
    if (typeof result.ok === 'undefined') {
      result.ok = true;
    }
    return result;
  } catch (error) {
    return buildErrorResponse_(error);
  }
}

function buildErrorResponse_(error) {
  const code = error && error.appCode ? error.appCode : 'RUNTIME_ERROR';
  const response = {
    ok: false,
    code: code,
    message: error && error.message ? error.message : '予期しないエラーが発生しました。'
  };

  if (code === 'SETUP_REQUIRED' || code === 'SETUP_INCOMPLETE') {
    response.setupRequired = true;
    response.hint = getSetupHints_();
  }

  if (code === 'SHEET_STRUCTURE_INVALID') {
    response.hint = [
      'Sessions シートのヘッダー名と列順を元に戻してください。',
      '復旧できない場合は新しい Spreadsheet で再初期化してください。',
      'Dashboard だけ壊れている場合は「ダッシュボードを再構築」を実行してください。'
    ];
  }

  if (code === 'DATA_INTEGRITY_ERROR') {
    response.hint = [
      '対象行の start_at / end_at / transport / status を確認してください。',
      '手編集している場合は、UI 経由の更新に戻してください。',
      '復旧後も直らない場合は新しい Spreadsheet へ移行してください。'
    ];
  }

  return response;
}

function getSetupHints_() {
  return [
    '1. Google スプレッドシートを 1 つ作成',
    '2. Apps Script / Spreadsheet のタイムゾーンを Asia/Tokyo に合わせる',
    '3. initializeContainerBoundSpreadsheet() または initializeSpreadsheet() を 1 回実行',
    '4. Web アプリとして Deploy する'
  ];
}
