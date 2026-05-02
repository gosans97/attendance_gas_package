const APP_CONFIG = {
  version: '2.0.0',
  appName: '個人用出勤台帳',
  timezone: 'Asia/Tokyo',
  utcOffset: '+09:00',
  sheetNames: {
    sessions: 'Sessions',
    dashboard: 'Dashboard',
    settings: 'Settings'
  },
  headers: [
    'id',
    'work_date',
    'start_at',
    'end_at',
    'start_tapped_at',
    'end_tapped_at',
    'transport',
    'transport_label',
    'note',
    'duration_minutes',
    'status',
    'created_at',
    'updated_at'
  ],
  transportOptions: [
    { value: 'car', label: '車', icon: '🚗' },
    { value: 'bicycle', label: '自転車', icon: '🚲' },
    { value: 'walk', label: '徒歩', icon: '🚶' },
    { value: 'home', label: '自宅', icon: '🏠' }
  ],
  noteMaxLength: 200,
  openStatus: 'OPEN',
  closedStatus: 'CLOSED',
  dashboard: {
    startRow: 5,
    endRow: 35
  }
};

function doGet() {
  const template = HtmlService.createTemplateFromFile('Index');
  template.appName = APP_CONFIG.appName;
  template.version = APP_CONFIG.version;
  return template
    .evaluate()
    .setTitle(APP_CONFIG.appName)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('出勤台帳')
      .addItem('このシートを初期化', 'initializeContainerBoundSpreadsheet')
      .addItem('ダッシュボードを再構築', 'rebuildDashboard')
      .addSeparator()
      .addItem('設定状態を表示', 'showSetupInfo')
      .addToUi();
  } catch (error) {
    // standalone script では UI が無いため無視
  }
}

function showSetupInfo() {
  return safeRun_(function() {
    const ui = SpreadsheetApp.getUi();
    const props = PropertiesService.getScriptProperties();
    const spreadsheetId = props.getProperty('SPREADSHEET_ID') || '(未設定)';
    ui.alert(
      '出勤台帳の設定状態',
      [
        'SPREADSHEET_ID: ' + spreadsheetId,
        'TIMEZONE: ' + getTimezone_(),
        'VERSION: ' + APP_CONFIG.version,
        '',
        'このスクリプトがスプレッドシートに紐づいている場合は、',
        '「このシートを初期化」を実行すると SPREADSHEET_ID が自動登録されます。'
      ].join('\n'),
      ui.ButtonSet.OK
    );
    return {
      ok: true,
      message: '設定状態を表示しました。'
    };
  });
}

function initializeContainerBoundSpreadsheet() {
  return safeRun_(function() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      throw createAppError_('SETUP_REQUIRED', 'この関数はスプレッドシートに紐づいた Apps Script から実行してください。');
    }
    updateSpreadsheetProperties_(ss);
    return initializeSpreadsheetInternal_(ss, true);
  });
}

function setSpreadsheetId(spreadsheetId) {
  return safeRun_(function() {
    const extracted = parseSpreadsheetId_(spreadsheetId);
    const ss = SpreadsheetApp.openById(extracted);
    updateSpreadsheetProperties_(ss);
    return {
      ok: true,
      message: 'SPREADSHEET_ID を保存しました。',
      spreadsheetId: extracted,
      spreadsheetUrl: ss.getUrl()
    };
  });
}

function clearSpreadsheetId() {
  return safeRun_(function() {
    PropertiesService.getScriptProperties().deleteProperty('SPREADSHEET_ID');
    return {
      ok: true,
      message: 'SPREADSHEET_ID を削除しました。'
    };
  });
}

function createNewSpreadsheet(title) {
  return safeRun_(function() {
    const sheetTitle = String(title || '').trim() || (APP_CONFIG.appName + ' データ');
    const ss = SpreadsheetApp.create(sheetTitle);
    updateSpreadsheetProperties_(ss);
    initializeSpreadsheetStructure_(ss, {
      rebuildDashboard: true,
      forceSettingsRefresh: true
    });
    touchDataVersion_(ss);
    return {
      ok: true,
      message: '新しいスプレッドシートを作成し、初期化しました。',
      spreadsheetId: ss.getId(),
      spreadsheetUrl: ss.getUrl(),
      spreadsheetName: sheetTitle,
      version: APP_CONFIG.version
    };
  });
}

function initializeSpreadsheet() {
  return safeRun_(function() {
    return initializeSpreadsheetInternal_(getSpreadsheet_(), false);
  });
}

function initializeSpreadsheetInternal_(ss, rebuildDashboard) {
  initializeSpreadsheetStructure_(ss, {
    rebuildDashboard: rebuildDashboard === true,
    forceSettingsRefresh: true
  });
  updateSpreadsheetProperties_(ss);
  touchDataVersion_(ss);
  return {
    ok: true,
    message: 'スプレッドシートの初期化が完了しました。',
    spreadsheetId: ss.getId(),
    spreadsheetUrl: ss.getUrl(),
    version: APP_CONFIG.version
  };
}

function rebuildDashboard() {
  return safeRun_(function() {
    const ss = getSpreadsheet_();
    initializeSpreadsheetStructure_(ss, {
      rebuildDashboard: true,
      forceSettingsRefresh: true
    });
    touchDataVersion_(ss);
    return {
      ok: true,
      message: 'Dashboard シートを再構築しました。',
      spreadsheetId: ss.getId(),
      spreadsheetUrl: ss.getUrl()
    };
  });
}

function getBootstrapData(targetDate) {
  return safeRun_(function() {
    const ss = getSpreadsheet_();
    assertSpreadsheetStructure_(ss);
    const dateKey = normalizeDateKey_(targetDate || getTodayDateKey_());
    const cached = getCachedPayload_(ss, 'bootstrap', dateKey);
    if (cached) {
      return cached;
    }

    const snapshot = getSessionsSnapshot_(ss);
    const payload = buildBootstrapPayload_(ss, snapshot, dateKey);
    putCachedPayload_(ss, 'bootstrap', dateKey, payload);
    return payload;
  });
}

function getSessionsByDate(targetDate) {
  return safeRun_(function() {
    const ss = getSpreadsheet_();
    assertSpreadsheetStructure_(ss);
    const dateKey = normalizeDateKey_(targetDate || getTodayDateKey_());
    const cached = getCachedPayload_(ss, 'date', dateKey);
    if (cached) {
      return cached;
    }

    const snapshot = getSessionsSnapshot_(ss);
    const payload = buildDatePayload_(ss, snapshot, dateKey);
    putCachedPayload_(ss, 'date', dateKey, payload);
    return payload;
  });
}

function clockIn(payload) {
  return safeRun_(function() {
    const ss = getSpreadsheet_();
    assertSpreadsheetStructure_(ss);

    const transport = validateTransport_((payload && payload.transport) || '');
    const note = sanitizeNote_((payload && payload.note) || '');

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const snapshot = getSessionsSnapshot_(ss);
      if (snapshot.openSession) {
        throw createAppError_(
          'CONFLICT_ERROR',
          '未退勤のセッションが残っています。先に退勤するか、既存の記録を編集してください。'
        );
      }

      const now = new Date();
      const workDate = formatDate_(now);
      const record = {
        id: Utilities.getUuid(),
        workDate: workDate,
        startAt: formatDateTime_(now),
        endAt: '',
        startTappedAt: formatDateTimeSeconds_(now),
        endTappedAt: '',
        transport: transport.value,
        transportLabel: transport.label,
        note: note,
        durationMinutes: '',
        status: APP_CONFIG.openStatus,
        createdAt: formatDateTimeSeconds_(now),
        updatedAt: formatDateTimeSeconds_(now)
      };

      appendSession_(ss, record);
      touchDataVersion_(ss);

      const sessions = getSessionsForDateFromSnapshot_(snapshot, workDate);
      sessions.push(copySessionRecord_(record));
      sessions.sort(compareSessionStart_());
      const allSessions = snapshot.sessions.map(copySessionRecord_);
      allSessions.push(copySessionRecord_(record));

      return buildMutationPayload_(ss, workDate, sessions, record, {
        message: '出勤を記録しました。',
        todaySummary: buildSummary_(filterSessionsByDate_(allSessions, getTodayDateKey_())),
        monthSummary: buildMonthSummaryFromSessions_(allSessions, getTodayDateKey_().slice(0, 7)),
        latestUpdatedAt: findLatestUpdatedAtFromSessions_(allSessions),
        openSessionId: record.id,
        openSession: decorateSession_(record)
      });
    } finally {
      lock.releaseLock();
    }
  });
}

function clockOut() {
  return safeRun_(function() {
    const ss = getSpreadsheet_();
    assertSpreadsheetStructure_(ss);

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const snapshot = getSessionsSnapshot_(ss);
      const openSession = snapshot.openSession ? copySessionRecord_(snapshot.openSession) : null;
      if (!openSession) {
        throw createAppError_('CONFLICT_ERROR', '未退勤のセッションがありません。');
      }

      const now = new Date();
      const endAt = formatDateTime_(now);
      const endTappedAt = formatDateTimeSeconds_(now);
      const startMs = parseLocalDateTimeToMs_(openSession.startAt);
      const endMs = parseLocalDateTimeToMs_(endAt);

      if (endMs < startMs) {
        throw createAppError_('VALIDATION_ERROR', '退勤時刻が出勤時刻より前になっています。');
      }

      openSession.endAt = endAt;
      openSession.endTappedAt = endTappedAt;
      openSession.durationMinutes = Math.round((endMs - startMs) / 60000);
      openSession.status = APP_CONFIG.closedStatus;
      openSession.updatedAt = endTappedAt;

      updateSessionRow_(ss, openSession);
      touchDataVersion_(ss);

      const sessions = getSessionsForDateFromSnapshot_(snapshot, openSession.workDate).map(function(item) {
        return item.id === openSession.id ? copySessionRecord_(openSession) : item;
      });
      sessions.sort(compareSessionStart_());
      const allSessions = snapshot.sessions.map(function(item) {
        return item.id === openSession.id ? copySessionRecord_(openSession) : copySessionRecord_(item);
      });

      return buildMutationPayload_(ss, openSession.workDate, sessions, null, {
        message: '退勤を記録しました。',
        todaySummary: buildSummary_(filterSessionsByDate_(allSessions, getTodayDateKey_())),
        monthSummary: buildMonthSummaryFromSessions_(allSessions, getTodayDateKey_().slice(0, 7)),
        latestUpdatedAt: findLatestUpdatedAtFromSessions_(allSessions),
        openSessionId: null,
        openSession: null
      });
    } finally {
      lock.releaseLock();
    }
  });
}

function createSession(payload) {
  return safeRun_(function() {
    const ss = getSpreadsheet_();
    assertSpreadsheetStructure_(ss);

    const startAt = normalizeDateTimeLocal_((payload && payload.startAt) || '');
    const endAt = normalizeDateTimeLocal_((payload && payload.endAt) || '');
    const transport = validateTransport_((payload && payload.transport) || '');
    const note = sanitizeNote_((payload && payload.note) || '');

    if (!startAt) {
      throw createAppError_('VALIDATION_ERROR', '開始時刻は必須です。');
    }

    let durationMinutes = '';
    if (endAt) {
      const startMs = parseLocalDateTimeToMs_(startAt);
      const endMs = parseLocalDateTimeToMs_(endAt);
      if (endMs < startMs) {
        throw createAppError_('VALIDATION_ERROR', '終了時刻は開始時刻以降にしてください。');
      }
      durationMinutes = Math.round((endMs - startMs) / 60000);
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const snapshot = getSessionsSnapshot_(ss);
      const willBeOpen = !endAt;
      if (willBeOpen && snapshot.openSession) {
        throw createAppError_('CONFLICT_ERROR', '未退勤セッションは 1 件までです。先に既存の未退勤セッションを閉じてください。');
      }

      const now = new Date();
      const nowText = formatDateTimeSeconds_(now);
      const record = {
        id: Utilities.getUuid(),
        workDate: startAt.slice(0, 10),
        startAt: startAt,
        endAt: endAt,
        startTappedAt: nowText,
        endTappedAt: endAt ? nowText : '',
        transport: transport.value,
        transportLabel: transport.label,
        note: note,
        durationMinutes: durationMinutes,
        status: willBeOpen ? APP_CONFIG.openStatus : APP_CONFIG.closedStatus,
        createdAt: nowText,
        updatedAt: nowText
      };

      appendSession_(ss, record);
      touchDataVersion_(ss);

      const sessions = getSessionsForDateFromSnapshot_(snapshot, record.workDate);
      sessions.push(copySessionRecord_(record));
      sessions.sort(compareSessionStart_());

      const allSessions = snapshot.sessions.map(copySessionRecord_);
      allSessions.push(copySessionRecord_(record));

      return buildMutationPayload_(ss, record.workDate, sessions, willBeOpen ? record : null, {
        message: '記録を追加しました。',
        todaySummary: buildSummary_(filterSessionsByDate_(allSessions, getTodayDateKey_())),
        monthSummary: buildMonthSummaryFromSessions_(allSessions, getTodayDateKey_().slice(0, 7)),
        latestUpdatedAt: findLatestUpdatedAtFromSessions_(allSessions),
        openSessionId: willBeOpen ? record.id : (snapshot.openSession ? snapshot.openSession.id : null),
        openSession: willBeOpen
          ? decorateSession_(record)
          : (snapshot.openSession ? decorateSession_(snapshot.openSession) : null)
      });
    } finally {
      lock.releaseLock();
    }
  });
}

function updateSession(payload) {
  return safeRun_(function() {
    const ss = getSpreadsheet_();
    assertSpreadsheetStructure_(ss);

    const id = String((payload && payload.id) || '').trim();
    if (!id) {
      throw createAppError_('VALIDATION_ERROR', '更新対象の id がありません。');
    }

    const startAt = normalizeDateTimeLocal_((payload && payload.startAt) || '');
    const endAt = normalizeDateTimeLocal_((payload && payload.endAt) || '');
    const transport = validateTransport_((payload && payload.transport) || '');
    const note = sanitizeNote_((payload && payload.note) || '');

    if (!startAt) {
      throw createAppError_('VALIDATION_ERROR', '開始時刻は必須です。');
    }

    if (endAt) {
      const startMs = parseLocalDateTimeToMs_(startAt);
      const endMs = parseLocalDateTimeToMs_(endAt);
      if (endMs < startMs) {
        throw createAppError_('VALIDATION_ERROR', '終了時刻は開始時刻以降にしてください。');
      }
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const snapshot = getSessionsSnapshot_(ss);
      const existing = snapshot.byId[id] ? copySessionRecord_(snapshot.byId[id]) : null;
      if (!existing) {
        throw createAppError_('NOT_FOUND', '対象セッションが見つかりません。');
      }

      const openSession = snapshot.openSession;
      const willBeOpen = !endAt;
      if (willBeOpen && openSession && openSession.id !== id) {
        throw createAppError_('CONFLICT_ERROR', '未退勤セッションは 1 件までです。先に他のセッションを閉じてください。');
      }

      existing.workDate = startAt.slice(0, 10);
      existing.startAt = startAt;
      existing.endAt = endAt;
      existing.transport = transport.value;
      existing.transportLabel = transport.label;
      existing.note = note;
      existing.status = willBeOpen ? APP_CONFIG.openStatus : APP_CONFIG.closedStatus;
      existing.updatedAt = formatDateTimeSeconds_(new Date());

      if (endAt) {
        existing.durationMinutes = Math.round(
          (parseLocalDateTimeToMs_(endAt) - parseLocalDateTimeToMs_(startAt)) / 60000
        );
        if (!existing.endTappedAt) {
          existing.endTappedAt = existing.updatedAt;
        }
      } else {
        existing.durationMinutes = '';
        existing.endTappedAt = '';
      }

      updateSessionRow_(ss, existing);
      touchDataVersion_(ss);

      const previousDate = snapshot.byId[id].workDate;
      const targetDate = existing.workDate;
      const sessions = buildUpdatedDateSessions_(snapshot, previousDate, targetDate, existing);
      const allSessions = snapshot.sessions.map(function(item) {
        return item.id === existing.id ? copySessionRecord_(existing) : copySessionRecord_(item);
      });

      return buildMutationPayload_(ss, targetDate, sessions, willBeOpen ? existing : null, {
        message: '記録を更新しました。',
        todaySummary: buildSummary_(filterSessionsByDate_(allSessions, getTodayDateKey_())),
        monthSummary: buildMonthSummaryFromSessions_(allSessions, getTodayDateKey_().slice(0, 7)),
        latestUpdatedAt: findLatestUpdatedAtFromSessions_(allSessions),
        openSessionId: willBeOpen ? existing.id : null,
        openSession: willBeOpen ? decorateSession_(existing) : null
      });
    } finally {
      lock.releaseLock();
    }
  });
}

function deleteSession(id) {
  return safeRun_(function() {
    const ss = getSpreadsheet_();
    assertSpreadsheetStructure_(ss);

    const targetId = String(id || '').trim();
    if (!targetId) {
      throw createAppError_('VALIDATION_ERROR', '削除対象の id がありません。');
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const snapshot = getSessionsSnapshot_(ss);
      const existing = snapshot.byId[targetId] ? copySessionRecord_(snapshot.byId[targetId]) : null;
      if (!existing) {
        throw createAppError_('NOT_FOUND', '対象セッションが見つかりません。');
      }

      const sessionsSheet = getSessionsSheet_(ss);
      sessionsSheet.deleteRow(existing.rowIndex);
      touchDataVersion_(ss);

      const sessions = getSessionsForDateFromSnapshot_(snapshot, existing.workDate).filter(function(item) {
        return item.id !== existing.id;
      });
      const openSession = snapshot.openSession && snapshot.openSession.id !== existing.id
        ? decorateSession_(snapshot.openSession)
        : null;
      const allSessions = snapshot.sessions
        .filter(function(item) { return item.id !== existing.id; })
        .map(copySessionRecord_);

      return buildMutationPayload_(ss, existing.workDate, sessions, openSession, {
        message: '記録を削除しました。',
        todaySummary: buildSummary_(filterSessionsByDate_(allSessions, getTodayDateKey_())),
        monthSummary: buildMonthSummaryFromSessions_(allSessions, getTodayDateKey_().slice(0, 7)),
        latestUpdatedAt: findLatestUpdatedAtFromSessions_(allSessions),
        openSessionId: openSession ? openSession.id : null,
        openSession: openSession
      });
    } finally {
      lock.releaseLock();
    }
  });
}

function seedDemoData() {
  return safeRun_(function() {
    const ss = getSpreadsheet_();
    initializeSpreadsheetStructure_(ss, {
      rebuildDashboard: false,
      forceSettingsRefresh: true
    });

    const demo = [
      {
        id: Utilities.getUuid(),
        workDate: '2026-04-13',
        startAt: '2026-04-13 09:05',
        endAt: '2026-04-13 11:30',
        startTappedAt: '2026-04-13 09:05:10',
        endTappedAt: '2026-04-13 11:30:03',
        transport: 'car',
        transportLabel: '車',
        note: '午前の訪問',
        durationMinutes: 145,
        status: APP_CONFIG.closedStatus,
        createdAt: '2026-04-13 09:05:10',
        updatedAt: '2026-04-13 11:30:03'
      },
      {
        id: Utilities.getUuid(),
        workDate: '2026-04-13',
        startAt: '2026-04-13 13:15',
        endAt: '2026-04-13 16:40',
        startTappedAt: '2026-04-13 13:15:01',
        endTappedAt: '2026-04-13 16:40:12',
        transport: 'home',
        transportLabel: '自宅',
        note: '午後の作業',
        durationMinutes: 205,
        status: APP_CONFIG.closedStatus,
        createdAt: '2026-04-13 13:15:01',
        updatedAt: '2026-04-13 16:40:12'
      }
    ];

    demo.forEach(function(record) {
      appendSession_(ss, record);
    });

    return {
      ok: true,
      message: 'デモデータを追加しました。'
    };
  });
}

function buildBootstrapPayload_(ss, snapshot, dateKey) {
  const sessions = decorateSessions_(getSessionsForDateFromSnapshot_(snapshot, dateKey));
  const openSession = snapshot.openSession ? decorateSession_(snapshot.openSession) : null;
  const todayDate = getTodayDateKey_();
  return {
    ok: true,
    appName: APP_CONFIG.appName,
    version: APP_CONFIG.version,
    targetDate: dateKey,
    todayDate: todayDate,
    timezone: getTimezone_(),
    transportOptions: APP_CONFIG.transportOptions,
    sessions: sessions,
    summary: buildSummary_(sessions),
    todaySummary: buildTodaySummary_(snapshot, todayDate),
    monthSummary: buildMonthSummary_(snapshot, todayDate.slice(0, 7)),
    latestUpdatedAt: findLatestUpdatedAt_(snapshot),
    openSessionId: openSession ? openSession.id : null,
    openSession: openSession,
    spreadsheetUrl: ss.getUrl()
  };
}

function buildDatePayload_(ss, snapshot, dateKey) {
  const sessions = decorateSessions_(getSessionsForDateFromSnapshot_(snapshot, dateKey));
  const openSession = snapshot.openSession ? decorateSession_(snapshot.openSession) : null;
  const todayDate = getTodayDateKey_();
  return {
    ok: true,
    targetDate: dateKey,
    todayDate: todayDate,
    sessions: sessions,
    summary: buildSummary_(sessions),
    todaySummary: buildTodaySummary_(snapshot, todayDate),
    monthSummary: buildMonthSummary_(snapshot, todayDate.slice(0, 7)),
    latestUpdatedAt: findLatestUpdatedAt_(snapshot),
    openSessionId: openSession ? openSession.id : null,
    openSession: openSession,
    spreadsheetUrl: ss.getUrl()
  };
}

function buildMutationPayload_(ss, targetDate, sessions, openSessionRecord, extra) {
  const options = extra || {};
  const decoratedSessions = decorateSessions_(sessions);
  let openSession = options.openSession;

  if (openSessionRecord && !openSession) {
    openSession = decorateSession_(openSessionRecord);
  }

  return {
    ok: true,
    message: options.message || '',
    targetDate: targetDate,
    todayDate: getTodayDateKey_(),
    sessions: decoratedSessions,
    summary: buildSummary_(decoratedSessions),
    todaySummary: options.todaySummary || null,
    monthSummary: options.monthSummary || null,
    latestUpdatedAt: options.latestUpdatedAt || '',
    openSessionId: typeof options.openSessionId === 'undefined'
      ? (openSession ? openSession.id : null)
      : options.openSessionId,
    openSession: typeof options.openSession === 'undefined' ? openSession : options.openSession,
    spreadsheetUrl: ss.getUrl()
  };
}

function buildUpdatedDateSessions_(snapshot, previousDate, targetDate, updatedRecord) {
  const previousSessions = getSessionsForDateFromSnapshot_(snapshot, previousDate).filter(function(item) {
    return item.id !== updatedRecord.id;
  });

  if (previousDate === targetDate) {
    previousSessions.push(copySessionRecord_(updatedRecord));
    previousSessions.sort(compareSessionStart_());
    return previousSessions;
  }

  const nextSessions = getSessionsForDateFromSnapshot_(snapshot, targetDate);
  nextSessions.push(copySessionRecord_(updatedRecord));
  nextSessions.sort(compareSessionStart_());
  return nextSessions;
}

function buildTodaySummary_(snapshot, todayDate) {
  return buildSummary_(filterSessionsByDate_(snapshot.sessions, todayDate));
}

function buildMonthSummary_(snapshot, monthKey) {
  return buildMonthSummaryFromSessions_(snapshot.sessions, monthKey);
}

function buildMonthSummaryFromSessions_(sessions, monthKey) {
  const monthlySessions = sessions.filter(function(item) {
    return item.workDate.indexOf(monthKey) === 0;
  });
  const uniqueDates = {};
  monthlySessions.forEach(function(item) {
    uniqueDates[item.workDate] = true;
  });

  const summary = buildSummary_(monthlySessions);
  summary.monthKey = monthKey;
  summary.workedDays = Object.keys(uniqueDates).length;
  return summary;
}

function findLatestUpdatedAt_(snapshot) {
  return findLatestUpdatedAtFromSessions_(snapshot.sessions);
}

function getCachedPayload_(ss, kind, dateKey) {
  try {
    const raw = CacheService.getScriptCache().get(buildPayloadCacheKey_(ss, kind, dateKey));
    if (!raw) {
      return null;
    }
    return JSON.parse(raw);
  } catch (error) {
    return null;
  }
}

function putCachedPayload_(ss, kind, dateKey, payload) {
  try {
    CacheService.getScriptCache().put(
      buildPayloadCacheKey_(ss, kind, dateKey),
      JSON.stringify(payload),
      120
    );
  } catch (error) {
    // Cache は失敗しても本処理を止めない
  }
}

function buildPayloadCacheKey_(ss, kind, dateKey) {
  return [
    'attendance-ui',
    APP_CONFIG.version,
    ss.getId(),
    getDataVersion_(ss),
    kind,
    dateKey
  ].join(':');
}

function getDataVersion_(ss) {
  const props = PropertiesService.getScriptProperties();
  const key = 'DATA_VERSION_' + ss.getId();
  return props.getProperty(key) || '0';
}

function touchDataVersion_(ss) {
  const props = PropertiesService.getScriptProperties();
  const key = 'DATA_VERSION_' + ss.getId();
  const value = String(new Date().getTime());
  props.setProperty(key, value);
  return value;
}

function findLatestUpdatedAtFromSessions_(sessions) {
  if (!sessions.length) {
    return '';
  }

  return sessions.reduce(function(latest, item) {
    const candidate = item.updatedAt || item.createdAt || '';
    return candidate > latest ? candidate : latest;
  }, '');
}

function filterSessionsByDate_(sessions, dateKey) {
  return sessions
    .filter(function(item) { return item.workDate === dateKey; })
    .map(copySessionRecord_);
}
