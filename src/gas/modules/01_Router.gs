/**
 * ==============================================================================
 * 【01_Router.gs】Web App HTTP 請求路由器 (doGet / doPost)
 * ==============================================================================
 * 說明：負責統一接收前端 fetch 請求並轉發給相應的 Service 模組處理。
 * ==============================================================================
 */

/**
  * 解析並驗證買家或管理員預覽查詢身分 (防堵 IDOR 越權存取)
  * 1. 若提供合法 LINE ID Token，一般買家僅能查詢自己的真實 UID (sub)
  * 2. 若同時通過管理員雙重驗證 (checkIsAdmin)，允許查詢指定 targetUserId (管理員預覽模式)
  */
  function resolveAuthorizedUserId(targetUserId, idToken, adminUserId, adminToken) {
    const envState = resolveGasEnvironmentState();
    if (envState.mismatch) {
      return { ok: false, message: '🔒 系統環境識別異常，請確認 GAS 部署設定' };
    }
    const cleanTarget = String(targetUserId || '').trim();
    const verifiedSub = idToken ? verifyLineIdToken(idToken) : '';
    const effectiveAdminUid = isTestGasEnvironment()
      ? (verifiedSub || String(adminUserId || '').trim())
      : verifiedSub;

    if (adminToken && effectiveAdminUid && checkIsAdmin(effectiveAdminUid, adminToken, idToken, verifiedSub)) {
      return { ok: true, userId: cleanTarget || effectiveAdminUid, isAdmin: true };
    }
    if (adminToken || (cleanTarget && verifiedSub && cleanTarget !== verifiedSub)) {
      return {
        ok: false,
        authExpired: Boolean(idToken && !verifiedSub),
        message: '🔒 管理員預覽權限驗證失敗，無法跨帳號查詢訂單'
      };
    }
    if (verifiedSub) {
      return { ok: true, userId: verifiedSub, isAdmin: false };
    }
    return {
      ok: false,
      authExpired: Boolean(idToken),
      message: idToken
        ? '🔒 LINE 登入憑證已逾時，請重新整理頁面以同步身分'
        : '🔒 身分驗證失敗：請透過 LINE 登入或提供有效管理員憑證'
    };
  }

/**
  * 處理 GET 請求
  * 支援 actions: 
  * - getProducts (取得所有上架中商品)
  * - getProductById (取得單一商品詳情)
  * - getOrdersByUserId (取得客人的歷史訂單與待付款彙整)
  * - getSettings (取得賣家收款帳號與運費規則)
  */
  function doGet(e) {
    const action = (e && e.parameter && e.parameter.action) || 'getProducts';
    const reqUserId = (e && e.parameter && (e.parameter.userId || e.parameter.uid)) || '';

    try {
      let result = {};
      if (action === 'getProducts') {
        // 買家前台商品大廳公開 API：僅回傳上架中商品，嚴格排除採購成本、匯率與毛利等商業機密
        result = getProductsList(false, false);
      } else if (action === 'getProductById') {
        const pid = e.parameter.productId;
        // 買家單品詳情頁公開 API：嚴格排除採購成本、匯率與毛利等商業機密
        result = getProductDetail(pid);
      } else if (action === 'getOrdersByUserId') {
        const auth = resolveAuthorizedUserId(e.parameter.userId, e.parameter.idToken, reqUserId, '');
        if (!auth.ok) {
          result = { success: false, message: auth.message, authExpired: Boolean(auth.authExpired) };
        } else {
          result = getOrdersForUser(auth.userId);
        }
      } else if (action === 'checkCustomer') {
        const auth = resolveAuthorizedUserId(e.parameter.userId, e.parameter.idToken, reqUserId, '');
        if (!auth.ok) {
          result = { success: false, message: auth.message, authExpired: Boolean(auth.authExpired) };
        } else {
          result = checkCustomerExists(auth.userId);
        }
      } else if (action === 'getSettings') {
        // 公開 GET 僅回傳非敏感白名單設定（不含任何收款帳號）
        result = getPublicSystemSettings();
      } else if (action === 'recordPageView') {
        // GET 僅允許匿名頁面統計，不接收或更新任何顧客個資
        result = handleRecordPageView({
          page: e.parameter.page,
          title: e.parameter.title,
          productId: e.parameter.productId,
          visitorId: e.parameter.visitorId
        }, '');
      } else if (action === 'clearTestData' || action === 'clearTestProducts') {
        result = { success: false, message: '🚫 系統已啟用防誤觸保護：為防止訂單與顧客資料遭誤刪，此 API 已永久停用！' };
      } else {
        // 全面禁止透過 GET URL 傳遞 adminToken 或執行後台管理操作
        result = { success: false, message: '🔒 不支援的操作或此操作僅限透過安全 POST 請求執行' };
      }
      return jsonResponse(result);
    } catch (err) {
      console.error('GAS Router 執行異常:', err);
      return jsonResponse({ success: false, message: '系統處理異常，請稍候重試' });
    }
  }

/**
  * 處理 POST 請求
  * 支援 actions:
  * - createOrder (連線搶購登記下單)
  * - checkoutOrders (出貨合併結帳：6大配送方式與收件資料)
  * - reportPayment (客人回填匯款後五碼)
  * - addProduct (賣家快速上架商品 - 需管理員白名單權限與安全通行碼)
  * - updateProduct (賣家線上完整維護商品資料 - 需管理員白名單權限與安全通行碼)
  * - batchUpdateProducts (批次上架/下架/修改分類 - 需管理員白名單權限與安全通行碼)
  * - uploadImages (圖片上傳 Google Drive - 需管理員白名單權限與安全通行碼)
  * - markCustomerNotified (標記顧客名下訂單已發送1對1結帳通知 - 需管理員白名單權限與安全通行碼)
  */
  function doPost(e) {
    try {
      const postData = JSON.parse(e.postData.contents);
      const action = postData.action;
      const reqAdminId = (postData && (
        postData.adminUserId ||
        postData.userId ||
        (postData.data && (postData.data.adminUserId || postData.data.userId))
      )) || '';
      const reqAdminToken = (postData && (
        postData.adminToken ||
        postData.token ||
        postData.apiKey ||
        (postData.data && (postData.data.adminToken || postData.data.token || postData.data.apiKey))
      )) || '';

      const reqIdToken = (postData && (
        postData.idToken ||
        (postData.data && postData.data.idToken)
      )) || '';

      // 🛡️ 後台管理專屬寫入與統計操作：強制驗證管理員 LINE UID 白名單與安全通行碼
      const adminProtectedActions = [
        'getAllProducts',
        'getCustomerNotifyList',
        'testTelegram',
        'recalculateCustomerStats',
        'setupSpreadsheet',
        'repairProductCostData',
        'upgradeCostData',
        'addProduct',
        'updateProduct',
        'batchUpdateProducts',
        'uploadImages',
        'markCustomerNotified',
        'updateParcelStatus',
        'getViewStats',
        'getCheckoutParcels',
        'getProcurementOrders',
        'saveCategoryTree',
        'getCustomerLogs',               // 🔐 會員動態 Log 含 LINE UID 與顯示名稱，禁止匿名讀取
        'upgradeSheets',                 // 🔐 試算表結構升級屬管理寫入操作
        'upgradeOrderAndCustomerSheets'
      ];
      if (adminProtectedActions.includes(action)) {
        const preVerifiedSub = reqIdToken ? verifyLineIdToken(reqIdToken) : '';
        if (reqIdToken && !preVerifiedSub) {
          return jsonResponse({
            success: false,
            isAdmin: false,
            authExpired: true,
            message: 'LINE 登入憑證已逾期或無效，請重新登入驗證管理員身分'
          });
        }
        if (!checkIsAdmin(reqAdminId, reqAdminToken, reqIdToken, preVerifiedSub)) {
          return jsonResponse({
            success: false,
            isAdmin: false,
            message: '🚫 權限不足：管理員身分、LINE 憑證或安全通行碼 (PIN) 驗證失敗，系統已拒絕執行此後台操作！'
          });
        }
      }

      let result = {};
      if (action === 'verifyAdmin') {
        const verifiedSub = reqIdToken ? verifyLineIdToken(reqIdToken) : '';
        if (reqIdToken && !verifiedSub) {
          result = { success: false, isAdmin: false, authExpired: true, userId: reqAdminId, message: 'LINE 登入憑證已逾期或無效，請重新登入' };
        } else {
          const isAdmin = checkIsAdmin(reqAdminId, reqAdminToken, reqIdToken, verifiedSub);
          result = { success: isAdmin, isAdmin: isAdmin, userId: reqAdminId };
        }
      } else if (action === 'getSettings') {
        const verifiedLineUid = reqIdToken ? verifyLineIdToken(reqIdToken) : '';
        const isAuthedAdmin = !verifiedLineUid && Boolean(reqAdminToken && checkIsAdmin(reqAdminId, reqAdminToken, reqIdToken));
        if (verifiedLineUid || isAuthedAdmin) {
          result = getAuthorizedSystemSettings();
        } else {
          result = getPublicSystemSettings();
        }
      } else if (action === 'getAllProducts') {
        result = getProductsList(true, true);
        result.isAdmin = true;
      } else if (action === 'getCustomerNotifyList') {
        result = getCustomerNotifyList();
      } else if (action === 'testTelegram') {
        result = sendTelegramMessage('🔔 <b>【連線系統測試】</b>\n恭喜！您的 Telegram 機器人已成功與 Google Apps Script 建立即時連線！\n• <b>訪客稱呼</b>：系統管理員\n• <b>連線時間</b>：' + Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy/MM/dd HH:mm:ss'));
      } else if (action === 'recalculateCustomerStats') {
        result = recalculateCustomerStats();
      } else if (action === 'setupSpreadsheet') {
        result = { success: true, message: setupSpreadsheet() };
      } else if (action === 'repairProductCostData' || action === 'upgradeCostData') {
        result = { success: true, message: upgradeExistingProductsToFormula() };
      } else if (action === 'getOrdersByUserId') {
        const targetUid = (postData.data && postData.data.userId) || postData.userId || '';
        const auth = resolveAuthorizedUserId(targetUid, reqIdToken, reqAdminId, reqAdminToken);
        if (!auth.ok) {
          result = { success: false, message: auth.message, authExpired: Boolean(auth.authExpired) };
        } else {
          result = getOrdersForUser(auth.userId);
        }
      } else if (action === 'checkCustomer') {
        const targetUid = (postData.data && postData.data.userId) || postData.userId || '';
        const auth = resolveAuthorizedUserId(targetUid, reqIdToken, reqAdminId, reqAdminToken);
        if (!auth.ok) {
          result = { success: false, message: auth.message, authExpired: Boolean(auth.authExpired) };
        } else {
          result = checkCustomerExists(auth.userId);
        }
      } else if (action === 'createOrder' || action === 'registerCustomer' || action === 'checkoutOrders' || action === 'confirmReceived' || action === 'reportPayment') {
        const writeData = postData.data || {};
        const targetUid = writeData.userId || postData.userId || '';
        const auth = resolveAuthorizedUserId(targetUid, reqIdToken, reqAdminId, reqAdminToken);
        if (!auth.ok) {
          result = { success: false, message: auth.message, authExpired: Boolean(auth.authExpired) };
        } else {
          writeData.userId = auth.userId;
          if (action === 'createOrder') {
            result = handleCreateOrder(writeData);
          } else if (action === 'registerCustomer') {
            result = handleRegisterCustomer(writeData);
          } else if (action === 'checkoutOrders') {
            result = handleCheckoutOrders(writeData);
          } else if (action === 'confirmReceived') {
            result = handleConfirmReceived(writeData);
          } else if (action === 'reportPayment') {
            result = handleReportPayment(writeData);
          }
        }
      } else if (action === 'updateParcelStatus') {
        result = handleUpdateParcelStatus(postData.data || postData, {
          authorizedAdmin: true
        });
      } else if (action === 'getCheckoutParcels') {
        result = getCheckoutParcels();
      } else if (action === 'getProcurementOrders') {
        result = getProcurementOrders();
      } else if (action === 'addProduct') {
        result = handleAddProduct(postData.data);
      } else if (action === 'updateProduct') {
        result = handleUpdateProduct(postData.data);
      } else if (action === 'saveCategoryTree') {
        result = handleSaveCategoryTree(postData.data || postData);
      } else if (action === 'batchUpdateProducts') {
        result = handleBatchUpdateProducts(postData.data);
      } else if (action === 'uploadImages') {
        result = handleUploadImages(postData.data);
      } else if (action === 'markCustomerNotified') {
        result = handleMarkCustomerNotified(postData);
      } else if (action === 'recordPageView') {
        result = handleRecordPageView(postData.data, reqIdToken);
      } else if (action === 'getViewStats') {
        result = getViewStats();
      } else if (action === 'getCustomerLogs') {
        result = getCustomerLogs(postData.limit || 100);
      } else if (action === 'upgradeSheets' || action === 'upgradeOrderAndCustomerSheets') {
        result = { success: true, message: upgradeOrderAndCustomerSheets() };
      } else if (action === 'clearTestData' || action === 'clearTestProducts') {
        result = { success: false, message: '🚫 系統已啟用防誤觸保護：為防止訂單與顧客資料遭誤刪，此 API 已永久停用！' };
      } else {
        result = { success: false, message: '未知的 action' };
      }
      return jsonResponse(result);
    } catch (err) {
      console.error('GAS Router 執行異常:', err);
      return jsonResponse({ success: false, message: '系統處理異常，請稍候重試' });
    }
  }
