/**
 * ==============================================================================
 * 【00_Config.gs】系統常數、白名單與共用基礎函式
 * ==============================================================================
 * 說明：存放全域工作表名稱、Google Drive 資料夾 ID、管理員白名單及基礎共用函式。
 * ==============================================================================
 */

/**
  * LINE 連線代購 & 群組團購整合系統 - GAS 後端 API
  * 專為 Google Sheets + LINE LIFF 架構設計
  */

  // 工作表名稱常數
  const SHEET_NAMES = {
    PRODUCTS: '商品清單',
    ORDERS: '訂單明細',
    CUSTOMERS: '顧客歸戶',
    CUSTOMER_LOGS: '會員動態Log',
    SETTINGS: '系統設定',
    VIEWS: '瀏覽統計'
  };

  // 🔐 內部資料夾 ID、管理者信箱與白名單改由 ScriptProperties 或【系統設定】讀取，不在公開原始碼中硬編碼
  function getScriptOrSheetConfig(key) {
    const k = String(key || '').trim();
    if (!k) return '';
    try {
      const propVal = PropertiesService.getScriptProperties().getProperty(k);
      if (propVal && String(propVal).trim()) return String(propVal).trim();
    } catch (e) { }
    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const settSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
      if (settSheet) {
        const data = settSheet.getDataRange().getValues();
        for (let r = 1; r < data.length; r++) {
          if (String(data[r][0] || '').trim() === k) {
            const val = String(data[r][1] || '').trim();
            if (val) return val;
          }
        }
      }
    } catch (e) { }
    return '';
  }

  const DRIVE_FOLDER_ID = '';
  const ADMIN_ALERT_EMAIL = '';
  const DEFAULT_ADMIN_LINE_UIDS = [];

  // 🛡️ 正式與測試專案 Script ID 僅供後端內部白名單判定環境用，嚴禁輸出至任何前端回應或公開日誌
  const TEST_GAS_SCRIPT_ID = '1dplRXCSHf9Mbnniy6ga7mJ2Zl0ow9-gmcds87gXsjhLERU5rdhHiqTsa';
  const PROD_GAS_SCRIPT_ID = '1fAVXoZ_b2NwKTha-vuxG1xOOdn_Nt_OwnuMnA7aibpvCScyG3VcveXBQ';

/**
  * 解析目前 GAS 執行環境狀態 (僅依據 ScriptApp.getScriptId() 明確白名單與 ScriptProperties APP_ENV，不採信任何前端參數)
  * 僅明確符合 TEST_GAS_SCRIPT_ID 或 PROD_GAS_SCRIPT_ID 者方能通過；未知 Script ID、矛盾或例外一律 mismatch: true (Fail-Closed)
  */
  function resolveGasEnvironmentState() {
    let scriptId = '';
    let readError = false;
    try {
      if (typeof ScriptApp !== 'undefined' && typeof ScriptApp.getScriptId === 'function') {
        scriptId = String(ScriptApp.getScriptId() || '').trim();
      } else {
        readError = true;
      }
      if (!scriptId) {
        readError = true;
      }
    } catch (e) {
      readError = true;
    }

    let appEnv = '';
    try {
      const props = PropertiesService.getScriptProperties();
      const rawEnv = props ? props.getProperty('APP_ENV') : null;
      if (rawEnv) appEnv = String(rawEnv).trim().toLowerCase();
    } catch (e) {
      readError = true;
    }

    const isTestScript = Boolean(scriptId && scriptId === TEST_GAS_SCRIPT_ID);
    const isProdScript = Boolean(scriptId && scriptId === PROD_GAS_SCRIPT_ID);
    const isKnownScript = isTestScript || isProdScript;
    const mismatch = Boolean(
      readError ||
      !isKnownScript ||
      (appEnv === 'prod' && !isProdScript) ||
      (appEnv === 'test' && !isTestScript) ||
      (appEnv && appEnv !== 'prod' && appEnv !== 'test')
    );

    return {
      isTest: Boolean(isTestScript || appEnv === 'test'),
      isProd: Boolean(isProdScript && !mismatch),
      mismatch: mismatch
    };
  }

  function isTestGasEnvironment() {
    const state = resolveGasEnvironmentState();
    return Boolean(state.isTest && !state.mismatch);
  }

  // 🔐 管理員安全通行碼一律只從 Google 試算表【系統設定】ADMIN_API_KEY 欄位讀取，程式碼中不再內建任何預設值。
  //    未設定、或仍為已公開之舊預設值 / 長度不足時，所有管理操作一律拒絕（Fail-Closed）。
  const WEAK_ADMIN_API_KEYS = ['admin8888'];
  const MIN_ADMIN_API_KEY_LENGTH = 8;
  const DEFAULT_LIFF_CHANNEL_ID = '2011732923';

/**
  * 驗證前端傳入之 LINE LIFF ID Token (JWT)，向 LINE 官方 API 換取不可偽造的真實 LINE User ID (sub)
  * 徹底防堵買家或外部人士僅憑網址 ?uid= 冒充他人查詢訂單或會員個資 (IDOR)
  */
  function verifyLineIdToken(idToken) {
    if (!idToken || typeof idToken !== 'string') return '';
    const trimmed = idToken.trim();
    if (!trimmed) return '';

    let channelId = DEFAULT_LIFF_CHANNEL_ID;
    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const settSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
      if (settSheet) {
        const data = settSheet.getDataRange().getValues();
        for (let r = 1; r < data.length; r++) {
          if (String(data[r][0] || '').trim() === 'LIFF_CHANNEL_ID') {
            const val = String(data[r][1] || '').trim();
            if (val) channelId = val;
            break;
          }
        }
      }
    } catch (e) { }

    try {
      const resp = UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/verify', {
        method: 'post',
        payload: {
          id_token: trimmed,
          client_id: channelId
        },
        muteHttpExceptions: true
      });
      if (resp.getResponseCode() !== 200) {
        console.warn('LINE ID Token 驗證失敗 HTTP ' + resp.getResponseCode() + ': ' + resp.getContentText());
        return '';
      }
      const json = JSON.parse(resp.getContentText() || '{}');
      return json && json.sub ? String(json.sub).trim() : '';
    } catch (err) {
      console.warn('LINE ID Token 驗證異常:', err);
      return '';
    }
  }

/**
  * 檢查傳入之 LINE User ID、安全通行碼 (adminToken) 與 LINE ID Token 是否具備管理者權限
  * 防護機制：
  * 1. 正式環境強制驗證 LINE idToken，其 sub 必須與 userId 一致且位於 ADMIN_LINE_UIDS 白名單。
  * 2. 安全通行碼 (adminToken) 必須與 ScriptProperties / 【系統設定】中的 ADMIN_API_KEY 相符。
  * 3. 連續失敗 5 次即透過 LockService + CacheService 鎖定 10 分鐘，防範暴力破解。
  */
  function checkIsAdmin(userId, adminToken, idToken, preVerifiedSub) {
    if (!userId) return false;
    const envState = resolveGasEnvironmentState();
    if (envState.mismatch) {
      console.warn('⚠️ GAS 執行環境 mismatch，已依 Fail-Closed 原則拒絕管理操作。');
      return false;
    }
    const uid = String(userId).trim();
    const token = String(adminToken || '').trim();
    const rawIdToken = String(idToken || '').trim();
    const cachedSub = String(preVerifiedSub || '').trim();
    const isProdEnv = envState.isProd;

    // 正式環境強制驗證 LINE idToken（可重用外層已驗證之 preVerifiedSub，避免重複呼叫 LINE API）
    if (isProdEnv) {
      const verifiedSub = cachedSub || (rawIdToken ? verifyLineIdToken(rawIdToken) : '');
      if (!verifiedSub || verifiedSub !== uid) return false;
    } else if (cachedSub || rawIdToken) {
      const verifiedSub = cachedSub || verifyLineIdToken(rawIdToken);
      if (!verifiedSub || verifiedSub !== uid) return false;
    }

    // 檢查是否處於 PIN 暴力破解冷卻鎖定中
    const safeUidKey = uid.replace(/[^a-zA-Z0-9_-]/g, '').slice(0, 64) || 'unknown';
    const failCacheKey = 'admin_pin_fail_' + safeUidKey;
    const lockCacheKey = 'admin_pin_lock_' + safeUidKey;
    let cache = null;
    try {
      cache = CacheService.getScriptCache();
      if (cache && cache.get(lockCacheKey)) {
        console.warn('⚠️ 管理員驗證冷卻鎖定中，已拒絕請求。');
        return false;
      }
    } catch (e) { }

    let isUidWhitelisted = DEFAULT_ADMIN_LINE_UIDS.includes(uid);
    let expectedToken = '';

    try {
      const propUids = PropertiesService.getScriptProperties().getProperty('ADMIN_LINE_UIDS');
      if (propUids) {
        const pList = String(propUids).split(/[,\n;|\s]+/).map(s => s.trim()).filter(Boolean);
        if (pList.includes(uid)) isUidWhitelisted = true;
      }
    } catch (e) { }

    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const settSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
      if (settSheet) {
        const data = settSheet.getDataRange().getValues();
        for (let r = 1; r < data.length; r++) {
          const key = String(data[r][0] || '').trim();
          const val = String(data[r][1] || '').trim();
          if (key === 'ADMIN_LINE_UIDS') {
            const list = val.split(/[,\n;|\s]+/).map(s => s.trim()).filter(Boolean);
            if (list.includes(uid)) isUidWhitelisted = true;
          } else if (key === 'ADMIN_API_KEY') {
            if (val) expectedToken = val;
          }
        }
      }
    } catch (err) {
      console.warn('檢查試算表管理者白名單或安全通行碼失敗:', err);
    }

    // ScriptProperties 優先覆蓋 ADMIN_API_KEY
    try {
      const propKey = PropertiesService.getScriptProperties().getProperty('ADMIN_API_KEY');
      if (propKey && String(propKey).trim()) {
        expectedToken = String(propKey).trim();
      }
    } catch (e) { }

    // 1. UID 必須在白名單內
    if (!isUidWhitelisted) return false;

    // 2. 通行碼未設定、過短或為已公開之弱密碼 → 一律拒絕
    if (!expectedToken || expectedToken.length < MIN_ADMIN_API_KEY_LENGTH || WEAK_ADMIN_API_KEYS.includes(expectedToken)) {
      console.warn('⚠️ ADMIN_API_KEY 未設定或強度不足，已拒絕所有管理操作。');
      return false;
    }

    // 3. 雙重驗證：安全通行碼 (Token) 必須正確
    if (token && token === expectedToken) {
      try {
        if (cache) cache.remove(failCacheKey);
      } catch (e) { }
      return true;
    }

    // 記錄失敗次數（搭配 LockService 避免併發競爭）
    try {
      if (cache) {
        const lock = LockService.getScriptLock();
        let locked = false;
        try {
          lock.waitLock(3000);
          locked = true;
          const prev = Number(cache.get(failCacheKey) || 0);
          const next = prev + 1;
          if (next >= 5) {
            cache.put(lockCacheKey, '1', 600);
            cache.remove(failCacheKey);
          } else {
            cache.put(failCacheKey, String(next), 600);
          }
        } finally {
          if (locked) lock.releaseLock();
        }
      }
    } catch (e) { }

    return false;
  }

/**
  * 防範 Google 試算表公式注入 (Formula Injection)
  * 若外部輸入字串以 =, +, -, @, \t, \r 開頭，強制加上單引號前綴
  */
  function sanitizeSheetCell(val) {
    if (val === null || val === undefined) return '';
    const s = String(val);
    if (!s) return '';
    if (/^[=+\-@\t\r]/.test(s)) {
      return "'" + s;
    }
    return s;
  }

/**
  * 工具函式：輸出 JSON
  */
  function jsonResponse(obj) {
    return ContentService.createTextOutput(JSON.stringify(obj))
      .setMimeType(ContentService.MimeType.JSON);
  }

/**
  * 格式化電話號碼為 Google 試算表純文字 (防止開頭 0 被自動轉為數字截斷)
  */
  function formatPhoneAsText(phone) {
    if (phone === null || phone === undefined || phone === '') return '';
    const clean = String(phone).trim();
    if (!clean) return '';
    if (clean.startsWith("'")) return clean;
    return "'" + clean;
  }
