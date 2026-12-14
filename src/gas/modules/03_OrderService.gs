/**
 * ==============================================================================
 * 【03_OrderService.gs】訂單管理與出貨服務模組 (Order & Procurement)
 * ==============================================================================
 * 說明：專門處理買家下單保留、加單合併、結帳出貨、匯款回報、採購作業站與包裹狀態。
 * ==============================================================================
 */

/**
  * 1. 連線搶購下單處理（極速登記：不需填地址與運費，防超賣排隊鎖）
  */
  function handleCreateOrder(orderData) {
    const lock = LockService.getScriptLock();
    try {
      lock.waitLock(10000);
    } catch (e) {
      return { success: false, message: '下單人數過多，請稍候重試！' };
    }

    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const prodSheet = ss.getSheetByName(SHEET_NAMES.PRODUCTS);
      const orderSheet = ss.getSheetByName(SHEET_NAMES.ORDERS);
      const custSheet = ss.getSheetByName(SHEET_NAMES.CUSTOMERS);

      // 1. 檢查商品是否存在與取得資料
      const prodData = prodSheet.getDataRange().getValues();
      let productRowIndex = -1;
      let currentStock = 0;
      let targetProduct = null;

      for (let i = 1; i < prodData.length; i++) {
        if (prodData[i][0] === orderData.productId) {
          productRowIndex = i + 1;
          targetProduct = prodData[i];
          currentStock = Number(prodData[i][5]);
          break;
        }
      }

      if (productRowIndex === -1) {
        return { success: false, message: '找不到此商品！' };
      }

      // 2. 檢查收單截止時間防呆 (優先以各商品指定結單時間為準，未填則採用系統設定 ORDER_DEADLINE)
      const settings = getSystemSettings().data || {};
      let prodDeadlineStr = '';
      if (targetProduct && targetProduct.length > 14 && targetProduct[14]) {
        prodDeadlineStr = formatDeadlineStr(targetProduct[14]);
      }
      const effectiveDeadlineStr = prodDeadlineStr || settings.ORDER_DEADLINE;
      if (effectiveDeadlineStr) {
        const deadline = new Date(effectiveDeadlineStr.replace(/-/g, '/'));
        if (!isNaN(deadline.getTime()) && new Date() > deadline) {
          return { 
            success: false, 
            message: `⚠️ 很抱歉，此商品已於 ${effectiveDeadlineStr} 截止收單囉！` 
          };
        }
      }

      const targetSpec = String(orderData.spec || '單一規格').trim();
      let specsList = [];
      let specsContainer = null;
      try {
        const parsed = JSON.parse(targetProduct[6]);
        if (parsed && typeof parsed === 'object' && !Array.isArray(parsed) && parsed.variants) {
          specsContainer = parsed;
          specsList = parsed.variants;
        } else if (Array.isArray(parsed)) {
          specsList = parsed;
        }
      } catch(e) {
        specsList = targetProduct[6] ? [targetProduct[6]] : [];
      }

      let targetSpecObj = null;
      let targetSpecIndex = -1;
      const rawBasePrice = Number(targetProduct[4]) || 0; // 一般原售價 (Col E)
      let unitPrice = rawBasePrice;

      // ✈️ 親飛連線專案特惠價判定：若商品啟用連線且填寫特惠價，優先採用連線特惠價
      const isLiveProd = targetProduct[23] === '是' || targetProduct[23] === true || String(targetProduct[23]).toLowerCase() === 'true';
      const livePriceVal = (targetProduct[24] !== undefined && targetProduct[24] !== '') ? Number(targetProduct[24]) : 0;
      if (isLiveProd && livePriceVal > 0) {
        unitPrice = livePriceVal;
      }

      // 🔥 限時特價優惠判定：優先檢查 Col Z (限時特惠價) 與 Col AA (特價結束時間)
      // 到期後不阻擋下單，自動失效並恢復一般售價 (或有效連線價)
      const promoPriceVal = (targetProduct.length > 25 && targetProduct[25] !== undefined && targetProduct[25] !== '') ? Number(targetProduct[25]) : 0;
      const promoEndStr = (targetProduct.length > 26 && targetProduct[26]) ? formatDeadlineStr(targetProduct[26]) : '';
      let isPromoActive = false;
      if (promoPriceVal > 0) {
        if (promoEndStr) {
          const promoEndDate = new Date(promoEndStr.replace(/-/g, '/'));
          isPromoActive = !isNaN(promoEndDate.getTime()) && (new Date() <= promoEndDate);
        } else {
          isPromoActive = true;
        }
      }
      if (isPromoActive) {
        unitPrice = promoPriceVal;
      }

      const effectiveMainPrice = unitPrice;
      const discountDiff = (rawBasePrice > effectiveMainPrice) ? (rawBasePrice - effectiveMainPrice) : 0;

      if (Array.isArray(specsList)) {
        for (let s = 0; s < specsList.length; s++) {
          const item = specsList[s];
          const sName = (item && typeof item === 'object') ? String(item.name || '').trim() : String(item || '').trim();
          if (sName === targetSpec) {
            targetSpecObj = item;
            targetSpecIndex = s;
            if (item && typeof item === 'object') {
              if (item.price !== undefined && !isNaN(Number(item.price)) && Number(item.price) > 0) {
                const specRawPrice = Number(item.price);
                unitPrice = discountDiff > 0 ? Math.max(1, specRawPrice - discountDiff) : specRawPrice;
              }
            }
            break;
          }
        }
      }

      const rawQty = Number(orderData.quantity);
      if (!Number.isFinite(rawQty) || !Number.isInteger(rawQty) || rawQty < 1 || rawQty > 99) {
        return { success: false, message: '⚠️ 訂購數量必須為 1～99 之間的正整數' };
      }
      const buyQty = rawQty;

      // 檢查規格庫存與總庫存
      if (targetSpecObj && typeof targetSpecObj === 'object') {
        const sStock = Number(targetSpecObj.stock);
        const isUnlimited = Boolean(targetSpecObj.isUnlimited || sStock >= 9999);
        if (!isUnlimited && sStock < buyQty) {
          return { success: false, message: `⚠️ 款式「${targetSpec}」庫存不足！目前剩餘數量：${sStock}` };
        }
      } else {
        if (currentStock < buyQty) {
          return { success: false, message: '庫存不足！目前剩餘數量：' + currentStock };
        }
      }

      // 扣減指定規格庫存與總庫存
      if (targetSpecObj && typeof targetSpecObj === 'object' && targetSpecIndex >= 0) {
        const sStock = Number(targetSpecObj.stock);
        const isUnlimited = Boolean(targetSpecObj.isUnlimited || sStock >= 9999);
        if (!isUnlimited) {
          targetSpecObj.stock = Math.max(0, sStock - buyQty);
          specsList[targetSpecIndex] = targetSpecObj;
          if (specsContainer) {
            specsContainer.variants = specsList;
            prodSheet.getRange(productRowIndex, 7).setValue(JSON.stringify(specsContainer));
          } else {
            prodSheet.getRange(productRowIndex, 7).setValue(JSON.stringify(specsList));
          }
        }
      }

      const newStock = Math.max(0, currentStock - buyQty);
      prodSheet.getRange(productRowIndex, 6).setValue(newStock);
      if (newStock <= 0) {
        prodSheet.getRange(productRowIndex, 10).setValue('已售完');
      }

      // 3. 檢查同買家是否已登記同商品之同規格（尚未結帳），若有則自動累加數量（合單）
      let targetUserId = String(orderData.userId || '').trim();
      const cleanPhone = String(orderData.phone || '').replace(/[-\s]/g, '').trim();

      // 🛡️ 徹底消滅 GUEST：若傳入 GUEST 或空值，自動依手機號碼查詢是否已有真實 LINE ID
      if (!targetUserId || targetUserId.startsWith('GUEST_') || targetUserId === 'TEST_USER_999' || targetUserId === 'LINE_GUEST') {
        if (cleanPhone && custSheet) {
          const custRows = custSheet.getDataRange().getValues();
          for (let c = 1; c < custRows.length; c++) {
            const rowPhone = String(custRows[c][3] || '').replace(/[-\s]/g, '').trim();
            const rowUid = String(custRows[c][0] || '').trim();
            if (rowPhone === cleanPhone && rowUid && !rowUid.startsWith('GUEST_') && rowUid !== 'TEST_USER_999') {
              targetUserId = rowUid;
              orderData.userId = rowUid;
              break;
            }
          }
        }
      }

      const orderDataRange = orderSheet.getDataRange();
      const orderValues = orderDataRange.getValues();
      
      let existingOrderRow = -1;
      let existingOrderId = '';
      let existingQty = 0;
      let existingNote = '';
      let existingProcessNote = '';

      // 從最新（最後一列）往回查找，確保匹配當期最近未結帳項目
      if (targetUserId && !targetUserId.startsWith('GUEST_') && targetUserId !== 'LINE_GUEST' && targetUserId !== 'TEST_USER_999') {
        for (let r = orderValues.length - 1; r >= 1; r--) {
          const row = orderValues[r];
          const rowUserId = String(row[2] || '').trim();
          const rowPid = String(row[4] || '').trim();
          const rowSpec = String(row[6] || '').trim();
          const payStatus = String(row[16] || '').trim();
          const shipStatus = String(row[18] || '').trim();
          const checkoutId = String(row[21] || '').trim();

          // 排除已結案、已取消、已出貨或已生成結帳單的歷史單
          const isClosed = Boolean(checkoutId) ||
                          payStatus.includes('已結帳') ||
                          shipStatus.includes('完成') ||
                          shipStatus.includes('出貨') ||
                          shipStatus.includes('結案') ||
                          shipStatus.includes('取消');

          if (!isClosed && rowUserId === targetUserId && rowPid === orderData.productId && rowSpec === targetSpec) {
            existingOrderRow = r + 1; // 1-indexed row in sheet
            existingOrderId = String(row[0] || '').trim();
            existingQty = Number(row[7]) || 1;
            existingNote = String(row[15] || '').trim();
            existingProcessNote = String(row[19] || '').trim();
            break;
          }
        }
      }

      const now = new Date();
      const timeFormatted = Utilities.formatDate(now, 'Asia/Taipei', 'MM/dd HH:mm');

      let finalOrderId = '';
      let finalQty = buyQty;
      let finalSubtotal = unitPrice * buyQty;
      let isMerged = false;

      if (existingOrderRow > 0) {
        // 🌟 自動合單：累加數量與金額，不重複佔用試算表列數
        isMerged = true;
        finalOrderId = existingOrderId;
        finalQty = existingQty + buyQty;
        finalSubtotal = unitPrice * finalQty;
        const finalTotalAmount = finalSubtotal;

        // 更新第 8 欄(H:數量)、第 10 欄(J:小計)、第 12 欄(L:總金額)
        orderSheet.getRange(existingOrderRow, 8).setValue(finalQty);
        orderSheet.getRange(existingOrderRow, 10).setValue(finalSubtotal);
        orderSheet.getRange(existingOrderRow, 12).setValue(finalTotalAmount);

        // 補全可能遺漏的 W欄(23:真實姓名) 與 X欄(24:會員電話)
        try {
          const currentRealNameInOrder = String(orderSheet.getRange(existingOrderRow, 23).getValue() || '').trim();
          const currentMemberPhoneInOrder = String(orderSheet.getRange(existingOrderRow, 24).getValue() || '').trim();
          const targetRealName = (orderData.realName || '').trim();
          const targetMemberPhone = formatPhoneAsText(orderData.phone);
          if (!currentRealNameInOrder && targetRealName) {
            orderSheet.getRange(existingOrderRow, 23).setValue(targetRealName);
          }
          if (!currentMemberPhoneInOrder && targetMemberPhone) {
            orderSheet.getRange(existingOrderRow, 24).setValue(targetMemberPhone);
          }
        } catch (colSyncErr) {
          console.warn('合單補全真實姓名電話警告:', colSyncErr);
        }

        // 若有新備註則追加
        if (orderData.note && orderData.note.trim()) {
          const mergedNote = existingNote ? `${existingNote}；${orderData.note.trim()}` : orderData.note.trim();
          orderSheet.getRange(existingOrderRow, 16).setValue(mergedNote);
        }

        // 判斷商品供應模式 (現貨即時採購成功，無須等待現場連線登記)
        const prodCategory = String(targetProduct[2] || '').trim();
        const isSpotGoods = prodCategory.includes('現貨');

        // 在處理備註(T欄第20欄)自動標記加單紀錄，方便賣家清楚追蹤
        const spotTag = isSpotGoods ? '[⚡現貨]' : '';
        const mergeLog = `[加單+${buyQty}${spotTag} (${timeFormatted})]`;
        const newProcessNote = existingProcessNote ? `${existingProcessNote} ${mergeLog}` : mergeLog;
        orderSheet.getRange(existingOrderRow, 20).setValue(newProcessNote);

        // 若商品為現貨，確保訂單狀態為「採購成功」
        if (isSpotGoods) {
          const currentShipStatus = String(orderSheet.getRange(existingOrderRow, 19).getValue() || '').trim();
          if (currentShipStatus === '連線登記' || !currentShipStatus) {
            orderSheet.getRange(existingOrderRow, 19).setValue('採購成功');
          }
        }

      } else {
        // 🌟 新成立訂單
        const timeStr = Utilities.formatDate(now, 'Asia/Taipei', 'yyMMddHHmmss');
        const randomSuffix = Math.floor(100 + Math.random() * 900);
        finalOrderId = 'OD' + timeStr + randomSuffix;
        finalQty = buyQty;
        finalSubtotal = unitPrice * buyQty;
        const shippingFee = 0; // 連線期間運費先設為 0，出貨結帳時統一合併計算
        const totalAmount = finalSubtotal;

        // 判斷商品供應模式 (現貨即時採購成功，無須現場連線登記)
        const prodCategory = String(targetProduct[2] || '').trim();
        const isSpotGoods = prodCategory.includes('現貨');
        const initialShipStatus = isSpotGoods ? '採購成功' : '連線登記';
        const initialProcessNote = isSpotGoods ? '[⚡ 現貨即時鎖定]' : '';

        // 確保訂單表具備 24 欄結構 (M/N 欄保留給出貨結帳收件人，W/X 欄記錄會員真實身分)
        ensureOrderAndCustomerSchema(ss, orderSheet, custSheet);

        orderSheet.appendRow([
          finalOrderId,
          now,
          orderData.userId || 'LINE_GUEST',
          orderData.userName || '訪客',
          orderData.productId,
          targetProduct[1], // 品名
          orderData.spec || '單一規格',
          finalQty,
          unitPrice,
          finalSubtotal,
          shippingFee,
          totalAmount,
          '',                                        // 第 13 欄 (M: 收件人姓名 - 待回國結帳時填寫包裹收件人)
          '',                                        // 第 14 欄 (N: 收件人電話 - 待回國結帳時填寫包裹收件人電話)
          '[待出貨結帳填寫]',                         // 第 15 欄 (O: 取件方式與地址)
          orderData.note || '',                      // 第 16 欄 (P: 訂單備註)
          '未結帳',                                   // 第 17 欄 (Q: 付款狀態)
          '',                                        // 第 18 欄 (R: 匯款後五碼)
          initialShipStatus,                         // 第 19 欄 (S: 訂單採購/出貨處理狀態: 現貨直接採購成功)
          initialProcessNote,                        // 第 20 欄 (T: 處理備註)
          '',                                        // 第 21 欄 (U: 包裹追蹤編號)
          '',                                        // 第 22 欄 (V: 結帳編號)
          orderData.realName || '',                  // 第 23 欄 (W: 真實姓名 - LINE帳號會員本人登記真實姓名)
          formatPhoneAsText(orderData.phone)         // 第 24 欄 (X: 會員電話 - LINE帳號會員本人登記電話)
        ]);
      }

      // 4. 更新或建立顧客檔案歸戶
      try {
        if (orderData.realName || orderData.phone) {
          updateCustomerProfile(custSheet, orderData, unitPrice * buyQty, now);
        }
      } catch (custErr) {
        console.error('更新顧客歸戶失敗 (不影響訂單建立):', custErr);
      }

      // 🔔 即時發送【買家下單登記 / 加單】Telegram 通知 (稱謂統稱「訪客稱呼」)
      try {
        const rawSettings = getRawSystemSettingsInternal();
        if (rawSettings.TELEGRAM_NOTIFY_ORDERS !== 'NO') {
          let vLineName = orderData.userName || '';
          let vRealName = orderData.realName || '';
          let vPhone = orderData.phone || '';
          if (!vRealName || !vPhone) {
            const profile = getCustomerProfileById(targetUserId || orderData.userId);
            if (profile) {
              if (!vLineName) vLineName = profile.lineName;
              if (!vRealName) vRealName = profile.realName;
              if (!vPhone) vPhone = profile.phone;
            }
          }
          const visitorDisplay = formatVisitorDisplayName(vLineName, vRealName, vPhone);
          const timeFormatted = Utilities.formatDate(now, 'Asia/Taipei', 'yyyy/MM/dd HH:mm:ss');
          const orderMsg = 
            `🛍️ <b>【買家下單登記】</b>\n` +
            `• <b>訪客稱呼</b>：${escapeHtmlText(visitorDisplay)}\n` +
            `• <b>登記商品</b>：${escapeHtmlText(targetProduct[1])}\n` +
            `• <b>選購規格</b>：${escapeHtmlText(orderData.spec || '單一規格')}\n` +
            `• <b>登記數量</b>：${finalQty} 件 (${isMerged ? '加單合併累加' : '新登記保留'})\n` +
            `• <b>商品金額</b>：NT$ ${finalSubtotal.toLocaleString()}\n` +
            `• <b>訂單編號</b>：<code>${finalOrderId}</code>\n` +
            `• <b>登記時間</b>：${timeFormatted}`;
          sendTelegramMessage(orderMsg);
        }
      } catch (tgErr) {
        console.warn('發送新訂單 Telegram 通知略過:', tgErr);
      }

      return {
        success: true,
        message: isMerged 
          ? `🎉 加單成功！已自動為您合併累加數量（目前共 ${finalQty} 件）！` 
          : '🎉 登記成功！已為您保留商品名額！',
        orderId: finalOrderId,
        subtotal: finalSubtotal,
        quantity: finalQty,
        addedQuantity: buyQty,
        isMerged: isMerged,
        productName: targetProduct[1],
        remainingStock: newStock
      };

    } finally {
      lock.releaseLock();
    }
  }

  function isCheckoutFinalizedFields_(rDeliv, rPay, rShip) {
    if (!rDeliv || !rPay || rPay === '未結帳' || !rShip) return false;
    return rShip === '已完成結帳' || rShip.includes('出貨') || rShip.includes('已送達') ||
      rShip.includes('完成取貨') || rShip.includes('結案') || rShip === '缺貨斷貨' || rShip.includes('取消');
  }

  function writeChunkedProp_(props, key, jsonStr) {
    // GAS ScriptProperty 單鍵上限為 9 KB (UTF-8 bytes)；UTF-8 單字元最多 4 bytes，2000 字元 <= 8000 bytes 絕對安全
    const CHUNK_SIZE = 2000;
    const writtenKeys = [];
    if (!deleteChunkedProp_(props, key)) {
      throw new Error('Failed to clean up previous chunked property: ' + key);
    }
    try {
      if (jsonStr.length <= CHUNK_SIZE) {
        props.setProperty(key, jsonStr);
        return;
      }
      const count = Math.ceil(jsonStr.length / CHUNK_SIZE);
      for (let c = 0; c < count; c++) {
        const ck = key + '_c' + c;
        props.setProperty(ck, jsonStr.slice(c * CHUNK_SIZE, (c + 1) * CHUNK_SIZE));
        writtenKeys.push(ck);
      }
      props.setProperty(key, JSON.stringify({ __chunked: true, __del: 0, count: count }));
    } catch (e) {
      writtenKeys.forEach(ck => { try { props.deleteProperty(ck); } catch (de) { } });
      try { props.deleteProperty(key); } catch (de) { }
      throw e;
    }
  }

  function readChunkedProp_(props, key) {
    const raw = props.getProperty(key);
    if (!raw) return '';
    let parsed = null;
    try {
      parsed = JSON.parse(raw);
    } catch (e) {
      parsed = null;
    }
    if (parsed && parsed.__chunked === true) {
      if (parsed.__del === 1 || parsed.__deleting === true) {
        deleteChunkedProp_(props, key);
        return '';
      }
      if (Number(parsed.count) > 0) {
        let joined = '';
        for (let c = 0; c < Number(parsed.count); c++) {
          const part = props.getProperty(key + '_c' + c);
          if (part === null || part === undefined) {
            const missingErr = new Error('Chunked property missing part: ' + key + '_c' + c);
            missingErr.isMissingChunk = true;
            throw missingErr;
          }
          joined += part;
        }
        return joined;
      }
    }
    return raw;
  }

  function deleteChunkedProp_(props, key) {
    try {
      let chunkCount = 0;
      const raw = props.getProperty(key);
      if (raw) {
        try {
          const parsed = JSON.parse(raw);
          if (parsed && parsed.__chunked === true && Number(parsed.count) > 0) {
            chunkCount = Number(parsed.count);
          }
        } catch (e) { }
      }
      if (chunkCount > 0) {
        // 原地覆寫為 __del: 1（與 __del: 0 等長，不增加任何位元組配額），先清分片再刪主鍵
        props.setProperty(key, JSON.stringify({ __chunked: true, __del: 1, count: chunkCount }));
        let allChunksDeleted = true;
        for (let c = 0; c < chunkCount; c++) {
          try { props.deleteProperty(key + '_c' + c); } catch (de) { allChunksDeleted = false; }
        }
        if (!allChunksDeleted) return false;
        props.deleteProperty(key);
        return true;
      } else {
        props.deleteProperty(key);
        return true;
      }
    } catch (e) {
      return false;
    }
  }

  function reconcilePendingCheckoutTx_(orderSheet, userId, props, rows, excludeCoTxKey) {
    const coPendingUserKey = 'CO_PENDING_' + userId;
    let pendingRaw = '';
    try {
      pendingRaw = readChunkedProp_(props, coPendingUserKey);
    } catch (readErr) {
      if (readErr && readErr.isMissingChunk) {
        // 缺少分片屬於永久性快照損壞，不可盲目刪除或要求買家無限重試，回傳明確提示請賣家核對訂單後重置
        const corruptErr = new Error('偵測到未完整之結帳快照（' + coPendingUserKey + '），請聯繫賣家於試算表確認訂單狀態後再繼續結帳！');
        corruptErr.isSnapshotCorrupted = true;
        throw corruptErr;
      }
      throw readErr;
    }
    if (!pendingRaw) return false;
    const pendingTx = JSON.parse(pendingRaw);
    if (excludeCoTxKey && pendingTx && pendingTx.coTxKey === excludeCoTxKey) {
      return false;
    }
    const pCid = pendingTx && pendingTx.checkoutId ? String(pendingTx.checkoutId).trim() : '';
    const pSnap = pendingTx && pendingTx.snap ? pendingTx.snap : null;
    const pOrderIds = pSnap ? Object.keys(pSnap) : (Array.isArray(pendingTx && pendingTx.orderIds) ? pendingTx.orderIds : []);
    const pOutSet = new Set(Array.isArray(pendingTx && pendingTx.outOrderIds) ? pendingTx.outOrderIds : []);
    const allowedLastFives = new Set();
    if (pendingTx && pendingTx.lastFive) allowedLastFives.add(String(pendingTx.lastFive).trim());
    const coPendingLast5Key = 'CO_PENDING_L5_' + userId;
    const coPendingWritePKey = 'CO_PENDING_WFP_' + userId;
    const coPendingWriteRKey = 'CO_PENDING_WFR_' + userId;
    let wfWp = false;
    let wfWr = false;
    let wfPMap = null;
    let wfRMap = null;
    let wfpRaw = '';
    let wfrRaw = '';
    try {
      wfpRaw = readChunkedProp_(props, coPendingWritePKey);
      wfrRaw = readChunkedProp_(props, coPendingWriteRKey);
    } catch (wfReadErr) {
      if (wfReadErr && wfReadErr.isMissingChunk) {
        const corruptErr = new Error('偵測到未完整之結帳寫入旗標快照（' + coPendingUserKey + '），請聯繫賣家於試算表確認訂單狀態後再繼續結帳！');
        corruptErr.isSnapshotCorrupted = true;
        throw corruptErr;
      }
      throw wfReadErr;
    }
    if (wfpRaw) {
      const wfpObj = JSON.parse(wfpRaw);
      if (wfpObj && wfpObj.checkoutId === pCid) {
        wfWp = Boolean(wfpObj.wp);
        if (wfpObj.pMap && typeof wfpObj.pMap === 'object') wfPMap = wfpObj.pMap;
      }
    }
    if (wfrRaw) {
      const wfrObj = JSON.parse(wfrRaw);
      if (wfrObj && wfrObj.checkoutId === pCid) {
        wfWr = Boolean(wfrObj.wr);
        if (wfrObj.rMap && typeof wfrObj.rMap === 'object') wfRMap = wfrObj.rMap;
      }
    }
    const l5Raw = props.getProperty(coPendingLast5Key);
    if (l5Raw) {
      const l5Parsed = JSON.parse(l5Raw);
      if (l5Parsed && !Array.isArray(l5Parsed) && l5Parsed.checkoutId === pCid && Array.isArray(l5Parsed.list)) {
        l5Parsed.list.forEach(v => { if (v) allowedLastFives.add(String(v).trim()); });
      }
    }
    if (!pCid || pOrderIds.length === 0) return false;

    const txIndices = [];
    let hasUnboundOrIncomplete = false;
    let hasAdvanced = false;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][2] || '').trim() === userId) {
        const oid = String(rows[i][0] || '').trim();
        if (pOrderIds.includes(oid)) {
          txIndices.push(i);
          const rCid = String(rows[i][21] || '').trim();
          const rDeliv = String(rows[i][14] || '').trim();
          const rPay = String(rows[i][16] || '').trim();
          const rShip = String(rows[i][18] || '').trim();
          const rLast5 = String(rows[i][17] || '').replace(/^'/, '').trim();
          const isZeroArch = pOutSet.has(oid) && rShip === '已完成取貨(缺貨免付)';
          const isCheckoutPayReport = rPay === '已回報待對帳' && allowedLastFives.has(rLast5);
          if (rShip.includes('出貨') || rShip.includes('已送達') || (!isZeroArch && rShip.includes('完成取貨')) || rShip.includes('結案') || rPay === '已付款' || (!isCheckoutPayReport && rPay.includes('對帳'))) {
            hasAdvanced = true;
          }
          if (rCid !== pCid || !isCheckoutFinalizedFields_(rDeliv, rPay, rShip)) {
            hasUnboundOrIncomplete = true;
          }
        }
      }
    }

    if (!hasUnboundOrIncomplete || hasAdvanced) {
      if (!deleteChunkedProp_(props, coPendingUserKey)) {
        throw new Error('Failed to retire pending checkout snapshot: ' + coPendingUserKey);
      }
      try { props.deleteProperty(coPendingLast5Key); } catch (e) { }
      deleteChunkedProp_(props, coPendingWritePKey);
      deleteChunkedProp_(props, coPendingWriteRKey);
      if (pendingTx.coTxKey) { try { props.deleteProperty(pendingTx.coTxKey); } catch (e) { } }
      return false;
    }

    if (txIndices.length > 0) {
      txIndices.forEach(idx => {
        const oid = String(rows[idx][0] || '').trim();
        const s = pSnap && pSnap[oid] ? pSnap[oid] : null;
        const origFee = s ? s.k : 0;
        const origTot = s ? s.l : (Number(rows[idx][9]) || 0);
        const origName = s ? s.m : '';
        const origPhone = s ? s.n : '';
        const origDeliv = s ? s.o : '[待出貨結帳填寫]';
        const origPay = s ? s.q : '未結帳';
        const currCid = String(rows[idx][21] || '').trim();
        const currShip = String(rows[idx][18] || '').trim();
        const sellerPromotedOut = pOutSet.has(oid) && (!currCid || currCid === pCid) &&
          !currShip.includes('缺貨') && !currShip.includes('斷貨') && !currShip.includes('取消') &&
          (currShip.includes('成功') || currShip.includes('採買') || currShip.includes('通知'));
        const origShip = sellerPromotedOut ? currShip : (s ? s.s : (pOutSet.has(oid) ? '缺貨斷貨' : '採購成功'));
        rows[idx][10] = origFee;
        rows[idx][11] = origTot;
        rows[idx][12] = origName;
        rows[idx][13] = origPhone;
        rows[idx][14] = origDeliv;
        rows[idx][16] = origPay;
        rows[idx][18] = origShip;
        rows[idx][21] = '';
        orderSheet.getRange(idx + 1, 11, 1, 5).setValues([[origFee, origTot, origName, origPhone, origDeliv]]);
        const hasWfP = wfWp && wfPMap && Object.prototype.hasOwnProperty.call(wfPMap, oid);
        const hasWfR = wfWr && wfRMap && Object.prototype.hasOwnProperty.call(wfRMap, oid);
        const snapHasP = s && Object.prototype.hasOwnProperty.call(s, 'p') && (!Object.prototype.hasOwnProperty.call(s, 'wp') || s.wp === true);
        const snapHasR = s && Object.prototype.hasOwnProperty.call(s, 'r') && (!Object.prototype.hasOwnProperty.call(s, 'wr') || s.wr === true);
        const shouldRestoreP = snapHasP || hasWfP;
        const shouldRestoreR = snapHasR || hasWfR;
        if (shouldRestoreP) {
          const restorePVal = snapHasP ? s.p : wfPMap[oid];
          rows[idx][15] = restorePVal;
          orderSheet.getRange(idx + 1, 16).setValue(restorePVal);
        }
        orderSheet.getRange(idx + 1, 17).setValue(origPay);
        if (shouldRestoreR) {
          const restoreRVal = snapHasR ? s.r : wfRMap[oid];
          rows[idx][17] = restoreRVal;
          orderSheet.getRange(idx + 1, 18).setValue(restoreRVal);
        }
        orderSheet.getRange(idx + 1, 19).setValue(origShip);
        orderSheet.getRange(idx + 1, 22).setValue('');
        if (s && Object.prototype.hasOwnProperty.call(s, 'w')) {
          rows[idx][22] = s.w;
          orderSheet.getRange(idx + 1, 23).setValue(s.w);
        }
        if (s && Object.prototype.hasOwnProperty.call(s, 'x')) {
          rows[idx][23] = s.x;
          orderSheet.getRange(idx + 1, 24).setValue(s.x);
        }
      });
      SpreadsheetApp.flush();
      if (!deleteChunkedProp_(props, coPendingUserKey)) {
        throw new Error('Failed to retire rolled-back checkout snapshot: ' + coPendingUserKey);
      }
      try { props.deleteProperty(coPendingLast5Key); } catch (e) { }
      deleteChunkedProp_(props, coPendingWritePKey);
      deleteChunkedProp_(props, coPendingWriteRKey);
      if (pendingTx.coTxKey) { try { props.deleteProperty(pendingTx.coTxKey); } catch (e) { } }
      return true;
    }
    return false;
  }

/**
  * 2. 回國出貨合併結帳處理（計算 6 大配送方式運費、統一寫入收件人與地址）
  */
  function handleCheckoutOrders(checkoutData) {
    const userId = checkoutData.userId;
    if (!userId) return { success: false, message: '缺少買家 ID' };

    const lock = LockService.getScriptLock();
    try {
      lock.waitLock(10000);
    } catch (e) {
      return { success: false, message: '結帳系統忙碌中，請稍候重試！' };
    }

    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const orderSheet = ss.getSheetByName(SHEET_NAMES.ORDERS);
      const custSheet = ss.getSheetByName(SHEET_NAMES.CUSTOMERS);
      if (!orderSheet) return { success: false, message: '訂單表不存在' };

      let rows = orderSheet.getDataRange().getValues();

      // 生成本次合併結帳專屬結帳編號 (CO = Checkout Order)
      const now = new Date();
      const timeStr = Utilities.formatDate(now, 'Asia/Taipei', 'yyMMddHHmmss');
      const randomSuffix = Math.floor(100 + Math.random() * 900);
      let checkoutId = 'CO' + timeStr + randomSuffix;

      const MAX_CHECKOUT_ORDERS = 200;
      let targetIds = null;
      let coTxKey = '';
      let coPendingUserKey = 'CO_PENDING_' + userId;
      let resumingPartialTx = false;
      if (checkoutData.orderIds !== undefined) {
        if (!Array.isArray(checkoutData.orderIds) || checkoutData.orderIds.length === 0) {
          return { success: false, message: '請選擇至少一筆有效訂單進行結帳' };
        }
        const cleanedIds = Array.from(new Set(checkoutData.orderIds.map(id => String(id || '').trim()).filter(Boolean)));
        if (cleanedIds.length === 0) {
          return { success: false, message: '請選擇至少一筆有效訂單進行結帳' };
        }
        if (cleanedIds.length > MAX_CHECKOUT_ORDERS) {
          return { success: false, message: `單次結帳最多僅支援 ${MAX_CHECKOUT_ORDERS} 筆訂單` };
        }
        targetIds = cleanedIds;
        try {
          const txDigest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, userId + '|' + targetIds.slice().sort().join(','));
          coTxKey = 'co_tx_' + Utilities.base64EncodeWebSafe(txDigest).slice(0, 56);
        } catch (digestErr) { }
      }

      const props = PropertiesService.getScriptProperties();
      try {
        reconcilePendingCheckoutTx_(orderSheet, userId, props, rows, coTxKey);
      } catch (preRecErr) {
        console.warn('結帳前協調未完成交易失敗:', preRecErr);
        if (preRecErr && preRecErr.isSnapshotCorrupted) {
          return { success: false, snapshotCorrupted: true, message: preRecErr.message };
        }
        return { success: false, message: '系統正在恢復前一筆未完成結帳紀錄，請稍候再試！' };
      }

      // 🛡️ 冪等性檢查：若指定之 orderIds 全數已綁定同一張非空結帳單號 (網路重送或連點)，直接回傳既有結帳單號與完整明細不重複寫入
      if (targetIds && targetIds.length > 0) {
        const matchedCheckoutIds = new Set();
        let matchedRowCount = 0;
        let rowsWithCo = 0;
        for (let r = 1; r < rows.length; r++) {
          if (rows[r][2] !== userId) continue;
          const oid = String(rows[r][0] || '').trim();
          if (targetIds.includes(oid)) {
            matchedRowCount++;
            const existingCo = String(rows[r][21] || '').trim();
            if (existingCo) {
              rowsWithCo++;
              matchedCheckoutIds.add(existingCo);
            }
          }
        }
        if (matchedRowCount === targetIds.length && rowsWithCo === targetIds.length && matchedCheckoutIds.size === 1) {
          const existingId = Array.from(matchedCheckoutIds)[0];
          let existingFee = 0;
          let existingTotal = 0;
          let existingMemberCount = 0;
          let existingSuccessfulCount = 0;
          let hasExtraOrderInCo = false;
          let hasIncompleteFields = false;
          let existingMethodName = '';
          const existingOrderResults = {};
          for (let r = 1; r < rows.length; r++) {
            if (rows[r][2] === userId && String(rows[r][21] || '').trim() === existingId) {
              existingMemberCount++;
              const rowOid = String(rows[r][0] || '').trim();
              if (!targetIds.includes(rowOid)) {
                hasExtraOrderInCo = true;
              }
              const rowShip = String(rows[r][18] || '').trim();
              const rowPay = String(rows[r][16] || '').trim();
              const rowDeliv = String(rows[r][14] || '').trim();
              const rowFee = Number(rows[r][10]) || 0;
              const rowTot = Number(rows[r][11]) || 0;
              if (!isCheckoutFinalizedFields_(rowDeliv, rowPay, rowShip)) {
                hasIncompleteFields = true;
              }
              const isRowOut = rowShip.includes('缺貨') || rowShip.includes('斷貨') || rowShip.includes('取消') || rowPay.includes('免付款');
              if (!isRowOut) existingSuccessfulCount++;
              if (!existingMethodName) {
                const dMatch = rowDeliv.match(/^\[([^\]]+)\]/);
                if (dMatch && dMatch[1]) existingMethodName = dMatch[1].trim();
              }
              if (rowOid) {
                existingOrderResults[rowOid] = {
                  shippingStatus: rowShip,
                  paymentStatus: rowPay,
                  shippingFee: rowFee,
                  totalAmount: rowTot
                };
              }
              existingFee = Math.max(existingFee, rowFee);
              existingTotal += rowTot;
            }
          }
          if (hasExtraOrderInCo || existingMemberCount !== targetIds.length) {
            return {
              success: false,
              message: '所選訂單所屬結帳批次不完整，請重新整理頁面確認最新結帳明細！'
            };
          }
          if (hasIncompleteFields) {
            checkoutId = existingId;
            resumingPartialTx = true;
          } else {
            // 整批欄位皆已完整寫入：清除任何殘留之交易標記並直接回傳冪等成功
            if (coTxKey) {
              try { PropertiesService.getScriptProperties().deleteProperty(coTxKey); } catch (e) { }
            }
            deleteChunkedProp_(PropertiesService.getScriptProperties(), coPendingUserKey);
            try { PropertiesService.getScriptProperties().deleteProperty('CO_PENDING_L5_' + userId); } catch (e) { }
            deleteChunkedProp_(PropertiesService.getScriptProperties(), 'CO_PENDING_WFP_' + userId);
            deleteChunkedProp_(PropertiesService.getScriptProperties(), 'CO_PENDING_WFR_' + userId);
            return {
              success: true,
              idempotent: true,
              message: '此批訂單已完成結帳，為您直接導向結帳結果！',
              checkoutId: existingId,
              shippingFee: existingFee,
              totalAmount: existingTotal,
              successfulCount: existingSuccessfulCount,
              shippingMethodName: existingMethodName,
              orderResults: existingOrderResults
            };
          }
        }
        if (!resumingPartialTx && rowsWithCo > 0) {
          const singleCo = matchedCheckoutIds.size === 1 ? Array.from(matchedCheckoutIds)[0] : '';
          let canResumePartial = false;
          if (singleCo && coTxKey) {
            try {
              const txRaw = PropertiesService.getScriptProperties().getProperty(coTxKey);
              if (txRaw) {
                const txObj = JSON.parse(txRaw);
                if (txObj && txObj.checkoutId === singleCo) {
                  canResumePartial = true;
                }
              }
            } catch (txReadErr) { }
          }
          if (canResumePartial) {
            checkoutId = singleCo;
            resumingPartialTx = true;
          } else {
            return {
              success: false,
              message: '所選訂單中部分項目已完成結帳，請重新整理頁面後再試'
            };
          }
        }
        if (matchedRowCount !== targetIds.length) {
          return {
            success: false,
            message: '所選訂單中部分項目不存在或無法結帳，請重新整理頁面後再試'
          };
        }
      }

    const batchIndices = [];       // 當期結算整批商品列號 (全部綁定同一 checkoutId)
    const successfulIndices = [];  // 當中採購成功需計費之列號
    const outOfStockIndices = [];  // 缺貨斷貨免付款列號
    const pendingRegisterOrders = []; // 尚在連線登記中的商品
    let goodsTotal = 0;

    const allowedRetryLastFives = new Set();
    const incomingLastFive = String(checkoutData.lastFive || '').trim();
    if (incomingLastFive) allowedRetryLastFives.add(incomingLastFive);
    if (resumingPartialTx) {
      try {
        const pendRaw = readChunkedProp_(props, coPendingUserKey);
        let pendCid = checkoutId;
        if (pendRaw) {
          const pendObj = JSON.parse(pendRaw);
          if (pendObj && pendObj.checkoutId) pendCid = String(pendObj.checkoutId).trim();
          if (pendObj && pendObj.lastFive) allowedRetryLastFives.add(String(pendObj.lastFive).trim());
        }
        const l5Raw = props.getProperty('CO_PENDING_L5_' + userId);
        if (l5Raw) {
          const l5Parsed = JSON.parse(l5Raw);
          if (l5Parsed && !Array.isArray(l5Parsed) && l5Parsed.checkoutId === pendCid && Array.isArray(l5Parsed.list)) {
            l5Parsed.list.forEach(v => { if (v) allowedRetryLastFives.add(String(v).trim()); });
          }
        }
      } catch (e) {
        return { success: false, message: '系統暫時無法讀取結帳付款紀錄，請稍候重試！' };
      }
    }

    for (let i = 1; i < rows.length; i++) {
      const row = rows[i];
      if (row[2] !== userId) continue;

      const orderId = String(row[0] || '').trim();
      const shipStatus = String(row[18] || '').trim();
      const rowCo = String(row[21] || '').trim();
      const payStatus = String(row[16] || '').trim();
      const isResumingRow = resumingPartialTx && rowCo === checkoutId;

      const isOut = shipStatus.includes('缺貨') || shipStatus.includes('斷貨') || shipStatus.includes('取消') || payStatus.includes('免付款');
      if (isResumingRow) {
        const isZeroValueArchiveRow = isOut && shipStatus === '已完成取貨(缺貨免付)';
        const rowLastFive = String(row[17] || '').replace(/^'/, '').trim();
        const isResumableCheckoutPay = payStatus === '已回報待對帳' && allowedRetryLastFives.has(rowLastFive);
        if (isResumableCheckoutPay && !incomingLastFive) {
          return { success: false, message: '前一筆未完成結帳已包含匯款後五碼，請重新整理頁面確認後再試！' };
        }
        const hasAdvancedFulfillment = shipStatus.includes('出貨') || shipStatus.includes('已送達') ||
          (!isZeroValueArchiveRow && shipStatus.includes('完成取貨')) || shipStatus.includes('結案') ||
          payStatus === '已付款' || (!isResumableCheckoutPay && payStatus.includes('對帳'));
        if (hasAdvancedFulfillment) {
          return { success: false, message: '該結帳批次已進入出貨或對帳流程，無法續寫覆蓋，請重新整理頁面確認最新狀態！' };
        }
      }

      // 嚴格排除已經完成取貨結案的歷史訂單 (續寫同一未完成交易之純缺貨歸檔列除外)
      const isAlreadyFinished = !isResumingRow && (shipStatus.includes('完成取貨') || shipStatus.includes('結案'));
      if (isAlreadyFinished) continue;

      // 嚴格排除已經結過帳的訂單 (續寫同一未完成交易之列除外)
      const hasAlreadyCheckout = !isResumingRow && (Boolean(rowCo) || shipStatus.includes('已完成結帳') || shipStatus.includes('出貨'));
      if (hasAlreadyCheckout) continue;

      // 若前端有指定訂單清單，比對 orderId；若無指定，則納入所有尚未結案的當期商品
      if (targetIds) {
        if (!targetIds.includes(orderId)) continue;
      }

      const rowIndex = i + 1;

      // 嚴格區分：缺貨斷貨/免付款、採購成功、連線登記
      const isProcured = !isOut && (isResumingRow || shipStatus.includes('成功') || shipStatus.includes('採買') || shipStatus.includes('通知'));
      const isRegistering = !isOut && !isProcured;

      if (isRegistering) {
        pendingRegisterOrders.push(orderId);
        continue;
      }

      batchIndices.push(rowIndex);

      if (isProcured) {
        successfulIndices.push(rowIndex);
        goodsTotal += (Number(row[9]) || 0); // 累計採購成功之商品小計
      } else if (isOut) {
        outOfStockIndices.push(rowIndex);
      }
    }

    if (batchIndices.length > MAX_CHECKOUT_ORDERS) {
      return { success: false, message: `單次結帳最多僅支援 ${MAX_CHECKOUT_ORDERS} 筆訂單` };
    }

    if (targetIds && pendingRegisterOrders.length === 0 && batchIndices.length !== targetIds.length) {
      return {
        success: false,
        message: '所選訂單中部分項目已出貨、結案或狀態不符，請重新整理頁面後再試'
      };
    }

    // 核心業務規則：若訂單中有任何一件商品仍處於「連線登記」，嚴禁結帳！
    if (pendingRegisterOrders.length > 0) {
      return {
        success: false,
        message: '尚有 ' + pendingRegisterOrders.length + ' 件商品未確定採購結果，若群組發送結帳訊息已超過24小時仍無法結帳，請主動聯繫 小幫手 或 W.W. 幫您確認！'
      };
    }

    if (batchIndices.length === 0) {
      return { success: false, message: '目前沒有待出貨結帳的連線商品！' };
    }

    if (checkoutData.expectZeroValueArchival === true && successfulIndices.length > 0) {
      return {
        success: false,
        message: '部分商品採購狀態已更新為採購成功，請重新整理頁面確認金額並填寫收件資訊後再送出結帳！'
      };
    }

    // 計算運費 (6 大配送方式規則，動態連動系統設定表)
    const settings = getSystemSettings().data || {};
    const freeThreshold = Number(settings.FREE_SHIPPING_THRESHOLD) || 3000;
    const fee711 = Number(settings.SHIP_FEE_711_COD) || 38;
    const feeFami = Number(settings.SHIP_FEE_FAMI_COD) || 35;
    const feePostPrepaid = Number(settings.SHIP_FEE_POST_PREPAID) || 80;
    const feePostCod = Number(settings.SHIP_FEE_POST_COD) || 130;
    const feeBlackcat = Number(settings.SHIP_FEE_BLACKCAT) || 100;

    const METHOD_NAMES = {
      '711_PREPAID': '7-11 超商純取貨',
      'FAMI_PREPAID': '全家 超商純取貨',
      '711_COD': '7-11 超商取貨付款',
      'FAMI_COD': '全家 超商取貨付款',
      'POST_PREPAID': '郵局純寄件',
      'POST_COD': '郵局貨到付款',
      'BLACKCAT_PREPAID': '黑貓宅配到府',
      'STORE_PICKUP_FREE': '門市自取'
    };

    const method = checkoutData.shippingMethod; // 代碼
    const methodName = checkoutData.shippingMethodName || METHOD_NAMES[method] || method;
    let shippingFee = 0;
    let isPrepay = false; // 是否需先匯款

    if (method === '711_PREPAID' || method === 'FAMI_PREPAID' || method === 'STORE_PICKUP_FREE') {
      // 1 & 2. 7-11 或全家 超商純取貨 (需先匯款)：提供免運費 (NT$ 0)
      shippingFee = 0;
      isPrepay = true;
    } else if (method === '711_COD') {
      // 3. 7-11超商貨到付款 (賣貨便)：滿額免運
      shippingFee = (goodsTotal >= freeThreshold) ? 0 : fee711;
      isPrepay = false;
    } else if (method === 'FAMI_COD') {
      // 4. 全家超商貨到付款 (好賣+)：滿額免運
      shippingFee = (goodsTotal >= freeThreshold) ? 0 : feeFami;
      isPrepay = false;
    } else if (method === 'POST_PREPAID') {
      // 5. 郵局純寄件 (先匯款)
      shippingFee = feePostPrepaid;
      isPrepay = true;
    } else if (method === 'POST_COD') {
      // 6. 郵局貨到付款
      shippingFee = feePostCod;
      isPrepay = false;
    } else if (method === 'BLACKCAT_PREPAID') {
      // 7. 黑貓宅配到府 (先匯款)
      shippingFee = feeBlackcat;
      isPrepay = true;
    } else {
      return { success: false, message: '不支援的配送方式：' + String(method || '') };
    }

    if (successfulIndices.length === 0) {
      shippingFee = 0;
    }
    const finalTotalAmount = goodsTotal + shippingFee;
    const payStatus = isPrepay ? '待付款' : '貨到付款待出貨';
    const orderStatus = '已完成結帳';
    const deliveryInfo = sanitizeSheetCell(`[${methodName}] ${checkoutData.recipientAddress || ''}`);

    // 確保 24 欄與 13 欄擴充欄位存在（含動態拓寬與表頭防呆）
    ensureOrderAndCustomerSchema(ss, orderSheet, custSheet);
    if (orderSheet.getMaxColumns() < 24) {
      orderSheet.insertColumnsAfter(orderSheet.getMaxColumns(), 24 - orderSheet.getMaxColumns());
    }
    if (String(orderSheet.getRange(1, 23).getValue() || '').trim() === '') {
      orderSheet.getRange(1, 23).setValue('真實姓名');
    }
    if (String(orderSheet.getRange(1, 24).getValue() || '').trim() === '') {
      orderSheet.getRange(1, 24).setValue('會員電話');
    }

    // 反查會員本人登記之真實姓名與電話，確保寫入 W 欄與 X 欄
    let memberRealName = '';
    let memberPhone = '';
    if (custSheet) {
      const custValues = custSheet.getDataRange().getValues();
      for (let c = 1; c < custValues.length; c++) {
        if (String(custValues[c][0] || '').trim() === userId) {
          memberRealName = String(custValues[c][2] || '').trim();
          memberPhone = String(custValues[c][3] || '').trim();
          break;
        }
      }
    }

    const orderResults = {};
    const successfulSet = new Set(successfulIndices);
    const recipientPhoneFormatted = formatPhoneAsText(checkoutData.recipientPhone);
    const memberPhoneFormatted = memberPhone ? formatPhoneAsText(memberPhone) : '';
    const lastFiveFormatted = checkoutData.lastFive ? ("'" + String(checkoutData.lastFive).trim()) : '';

    const resolvedOrderIds = batchIndices.map(rIdx => String(rows[rIdx - 1][0] || '').trim()).filter(Boolean);
    if (!coTxKey && resolvedOrderIds.length > 0) {
      try {
        const txDigest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, userId + '|' + resolvedOrderIds.slice().sort().join(','));
        coTxKey = 'co_tx_' + Utilities.base64EncodeWebSafe(txDigest).slice(0, 56);
      } catch (digestErr) { }
    }
    const coPendingLast5Key = 'CO_PENDING_L5_' + userId;
    const coPendingWritePKey = 'CO_PENDING_WFP_' + userId;
    const coPendingWriteRKey = 'CO_PENDING_WFR_' + userId;
    let hasExistingPendingSnap = false;
    if (coTxKey) {
      let existingPendingRaw = '';
      try {
        existingPendingRaw = readChunkedProp_(props, coPendingUserKey);
      } catch (snapReadErr) {
        return { success: false, message: '系統暫時無法讀取結帳交易紀錄，請稍候重試！' };
      }
      if (existingPendingRaw) {
        try {
          const existingPendingObj = JSON.parse(existingPendingRaw);
          if (existingPendingObj && existingPendingObj.coTxKey === coTxKey && existingPendingObj.checkoutId) {
            const existingSnap = existingPendingObj.snap && typeof existingPendingObj.snap === 'object' ? existingPendingObj.snap : {};
            const targetCidStr = String(existingPendingObj.checkoutId).trim();
            let prevWfpObj = null;
            let prevWfrObj = null;
            try {
              const prevWfpRaw = readChunkedProp_(props, coPendingWritePKey);
              if (prevWfpRaw) prevWfpObj = JSON.parse(prevWfpRaw);
              const prevWfrRaw = readChunkedProp_(props, coPendingWriteRKey);
              if (prevWfrRaw) prevWfrObj = JSON.parse(prevWfrRaw);
            } catch (wfReadErr) {
              if (wfReadErr && wfReadErr.isMissingChunk) {
                return { success: false, snapshotCorrupted: true, message: '偵測到未完整之結帳寫入旗標快照，請聯繫賣家於試算表確認訂單狀態後再繼續結帳！' };
              }
              return { success: false, message: '系統暫時無法讀取結帳寫入旗標，請稍候重試！' };
            }
            const prevWfpMatches = Boolean(prevWfpObj && prevWfpObj.checkoutId === targetCidStr && prevWfpObj.wp === true);
            const prevWfrMatches = Boolean(prevWfrObj && prevWfrObj.checkoutId === targetCidStr && prevWfrObj.wr === true);
            const existingHadLastFive = Boolean(String(existingPendingObj.lastFive || '').trim()) ||
              prevWfrMatches ||
              Array.from(allowedRetryLastFives).some(v => v && v !== incomingLastFive) ||
              successfulIndices.some(rIdx => {
                const oid = String(rows[rIdx - 1][0] || '').trim();
                const sEntry = oid && existingSnap[oid] ? existingSnap[oid] : null;
                return Boolean(sEntry && sEntry.wr === true);
              });
            if (existingHadLastFive && !incomingLastFive) {
              return { success: false, message: '前一筆未完成結帳已包含匯款後五碼，請重新整理頁面確認後再試！' };
            }
            const prevOutIds = Array.isArray(existingPendingObj.outOrderIds) ? existingPendingObj.outOrderIds : [];
            const hasPromotedOutItem = batchIndices.some(rIdx => {
              const rArr = rows[rIdx - 1];
              const oid = String(rArr[0] || '').trim();
              if (!oid || !prevOutIds.includes(oid)) return false;
              const currShip = String(rArr[18] || '').trim();
              return !currShip.includes('缺貨') && !currShip.includes('斷貨') && !currShip.includes('取消') &&
                (currShip.includes('成功') || currShip.includes('採買') || currShip.includes('通知'));
            });
            if (hasPromotedOutItem) {
              reconcilePendingCheckoutTx_(orderSheet, userId, props, rows, '');
              return { success: false, message: '部分商品採購狀態已更新，請重新整理頁面確認最新結帳金額！' };
            }
            const hasLegacyMissingPR = successfulIndices.some(rIdx => {
              const oid = String(rows[rIdx - 1][0] || '').trim();
              if (!oid || !existingSnap[oid] || prevOutIds.includes(oid)) return false;
              const sEntry = existingSnap[oid];
              return (!Object.prototype.hasOwnProperty.call(sEntry, 'wp') && Boolean(checkoutData.note) && !Object.prototype.hasOwnProperty.call(sEntry, 'p')) ||
                (!Object.prototype.hasOwnProperty.call(sEntry, 'wr') && Boolean(lastFiveFormatted) && !Object.prototype.hasOwnProperty.call(sEntry, 'r'));
            });
            if (hasLegacyMissingPR) {
              reconcilePendingCheckoutTx_(orderSheet, userId, props, rows, '');
              return { success: false, message: '已自動還原舊版未完成結帳資料，請重新整理頁面確認後再送出結帳！' };
            }
            if (checkoutData.note && !prevWfpMatches) {
              const nextPMap = {};
              successfulIndices.forEach(rIdx => {
                const oid = String(rows[rIdx - 1][0] || '').trim();
                const sEntry = oid && existingSnap[oid] ? existingSnap[oid] : null;
                if (oid && (!sEntry || sEntry.wp !== true)) {
                  nextPMap[oid] = String(rows[rIdx - 1][15] || '');
                }
              });
              if (Object.keys(nextPMap).length > 0) {
                try {
                  writeChunkedProp_(props, coPendingWritePKey, JSON.stringify({
                    checkoutId: targetCidStr,
                    wp: true,
                    pMap: nextPMap
                  }));
                } catch (snapFlagPErr) {
                  return { success: false, message: '系統暫時無法更新結帳備註紀錄，請稍候重試！' };
                }
              }
            }
            if (lastFiveFormatted && !prevWfrMatches) {
              const nextRMap = {};
              successfulIndices.forEach(rIdx => {
                const oid = String(rows[rIdx - 1][0] || '').trim();
                const sEntry = oid && existingSnap[oid] ? existingSnap[oid] : null;
                if (oid && (!sEntry || sEntry.wr !== true)) {
                  nextRMap[oid] = String(rows[rIdx - 1][17] || '');
                }
              });
              if (Object.keys(nextRMap).length > 0) {
                try {
                  writeChunkedProp_(props, coPendingWriteRKey, JSON.stringify({
                    checkoutId: targetCidStr,
                    wr: true,
                    rMap: nextRMap
                  }));
                } catch (snapFlagRErr) {
                  return { success: false, message: '系統暫時無法更新結帳匯款紀錄，請稍候重試！' };
                }
              }
            }
            hasExistingPendingSnap = true;
            checkoutId = String(existingPendingObj.checkoutId).trim();
            const reqLastFiveStr = String(checkoutData.lastFive || '').trim();
            if (reqLastFiveStr) {
              try {
                const l5List = [];
                if (existingPendingObj.lastFive) l5List.push(String(existingPendingObj.lastFive).trim());
                const prevL5Raw = props.getProperty(coPendingLast5Key);
                let prevMatchedCid = false;
                let prevL5Count = 0;
                if (prevL5Raw) {
                  const prevParsed = JSON.parse(prevL5Raw);
                  if (prevParsed && !Array.isArray(prevParsed) && prevParsed.checkoutId === checkoutId && Array.isArray(prevParsed.list)) {
                    prevMatchedCid = true;
                    prevL5Count = prevParsed.list.length;
                    prevParsed.list.forEach(v => { if (v && !l5List.includes(String(v).trim())) l5List.push(String(v).trim()); });
                  }
                }
                const hadNewLastFive = !l5List.includes(reqLastFiveStr);
                if (hadNewLastFive) l5List.push(reqLastFiveStr);
                if (!prevMatchedCid || hadNewLastFive || l5List.length !== prevL5Count) {
                  props.setProperty(coPendingLast5Key, JSON.stringify({ checkoutId: checkoutId, list: l5List }));
                }
              } catch (syncSnapErr) {
                return { success: false, message: '系統暫時無法更新結帳交易紀錄，請稍候重試！' };
              }
            }
          }
        } catch (snapParseErr) {
          return { success: false, message: '結帳交易紀錄解析異常，請重新整理頁面後再試！' };
        }
      }
    }
    if (coTxKey && !hasExistingPendingSnap) {
      try {
        const outOrderIds = outOfStockIndices.map(rIdx => String(rows[rIdx - 1][0] || '').trim()).filter(Boolean);
        const snap = {};
        batchIndices.forEach(rIdx => {
          const rArr = rows[rIdx - 1];
          const oid = String(rArr[0] || '').trim();
          if (!oid) return;
          const isSucc = successfulSet.has(rIdx);
          const itemSnap = {
            k: Number(rArr[10]) || 0,
            l: Number(rArr[11]) || 0,
            m: String(rArr[12] || ''),
            n: String(rArr[13] || ''),
            o: String(rArr[14] || ''),
            q: String(rArr[16] || ''),
            s: String(rArr[18] || '')
          };
          if (isSucc) {
            itemSnap.wp = Boolean(checkoutData.note);
            itemSnap.wr = Boolean(lastFiveFormatted);
            if (itemSnap.wp) itemSnap.p = String(rArr[15] || '');
            if (itemSnap.wr) itemSnap.r = String(rArr[17] || '');
          }
          if (!String(rArr[22] || '').trim() && memberRealName) {
            itemSnap.w = '';
          }
          if (!String(rArr[23] || '').trim() && memberPhoneFormatted) {
            itemSnap.x = '';
          }
          snap[oid] = itemSnap;
        });
        props.setProperty(coTxKey, JSON.stringify({ checkoutId: checkoutId, ts: Date.now() }));
        writeChunkedProp_(props, coPendingUserKey, JSON.stringify({
          checkoutId: checkoutId,
          coTxKey: coTxKey,
          outOrderIds: outOrderIds,
          lastFive: String(checkoutData.lastFive || '').trim(),
          snap: snap
        }));
      } catch (txWriteErr) {
        try { props.deleteProperty(coTxKey); } catch (ce) { }
        deleteChunkedProp_(props, coPendingUserKey);
        return { success: false, message: '系統交易紀錄暫時無法寫入，請稍候重試！' };
      }
    }

    // 準備連續列區間整批寫入緩衝，大幅降低試算表 API 往返次數並避免部分寫入中斷
    const rowWriteMap = {};
    const outShipStatus = successfulIndices.length === 0 ? '已完成取貨(缺貨免付)' : '缺貨斷貨';

    for (let idx = 0; idx < successfulIndices.length; idx++) {
      const r = successfulIndices[idx];
      const rowArr = rows[r - 1];
      const oid = String(rowArr[0] || '').trim();
      const sub = Number(rowArr[9]) || 0;
      const fee = (idx === 0) ? shippingFee : 0; // 只有第一張帶運費
      const tot = sub + fee;
      const effPayStatus = checkoutData.lastFive ? '已回報待對帳' : payStatus;

      rowWriteMap[r] = {
        ko: [fee, tot, checkoutData.recipientName || '', recipientPhoneFormatted, deliveryInfo],
        pay: effPayStatus,
        ship: orderStatus,
        co: checkoutId
      };
      if (checkoutData.note) orderSheet.getRange(r, 16).setValue(checkoutData.note);
      if (lastFiveFormatted) orderSheet.getRange(r, 18).setValue(lastFiveFormatted);
      if (!String(rowArr[22] || '').trim() && memberRealName) orderSheet.getRange(r, 23).setValue(memberRealName);
      if (!String(rowArr[23] || '').trim() && memberPhoneFormatted) orderSheet.getRange(r, 24).setValue(memberPhoneFormatted);

      if (oid) {
        orderResults[oid] = { shippingStatus: orderStatus, paymentStatus: effPayStatus, shippingFee: fee, totalAmount: tot };
      }
    }

    for (let i = 0; i < batchIndices.length; i++) {
      const r = batchIndices[i];
      if (successfulSet.has(r)) continue;
      const rowArr = rows[r - 1];
      const oid = String(rowArr[0] || '').trim();

      rowWriteMap[r] = {
        ko: [0, 0, checkoutData.recipientName || '', recipientPhoneFormatted, deliveryInfo],
        pay: '免付款(缺貨取消)',
        ship: outShipStatus,
        co: checkoutId
      };
      if (!String(rowArr[22] || '').trim() && memberRealName) orderSheet.getRange(r, 23).setValue(memberRealName);
      if (!String(rowArr[23] || '').trim() && memberPhoneFormatted) orderSheet.getRange(r, 24).setValue(memberPhoneFormatted);

      if (oid) {
        orderResults[oid] = { shippingStatus: outShipStatus, paymentStatus: '免付款(缺貨取消)', shippingFee: 0, totalAmount: 0 };
      }
    }

    // 依連續列區間執行批次 setValues (K..O, Q, S, V)
    const sortedRows = Object.keys(rowWriteMap).map(Number).sort((a, b) => a - b);
    let runStart = 0;
    while (runStart < sortedRows.length) {
      let runEnd = runStart;
      while (runEnd + 1 < sortedRows.length && sortedRows[runEnd + 1] === sortedRows[runEnd] + 1) {
        runEnd++;
      }
      const startRowNum = sortedRows[runStart];
      const runLen = runEnd - runStart + 1;
      const koValues = [];
      const payValues = [];
      const shipValues = [];
      const coValues = [];
      for (let k = runStart; k <= runEnd; k++) {
        const entry = rowWriteMap[sortedRows[k]];
        koValues.push(entry.ko);
        payValues.push([entry.pay]);
        shipValues.push([entry.ship]);
        coValues.push([entry.co]);
      }
      // 先寫入 V 欄 (checkoutId) 建立持久化交易關聯，再寫入 K..O、Q、S 欄，杜絕無單號孤兒訂單
      orderSheet.getRange(startRowNum, 22, runLen, 1).setValues(coValues);
      orderSheet.getRange(startRowNum, 11, runLen, 5).setValues(koValues);
      orderSheet.getRange(startRowNum, 17, runLen, 1).setValues(payValues);
      orderSheet.getRange(startRowNum, 19, runLen, 1).setValues(shipValues);
      runStart = runEnd + 1;
    }
    SpreadsheetApp.flush();
    if (coTxKey) {
      try { PropertiesService.getScriptProperties().deleteProperty(coTxKey); } catch (txClearErr) { }
    }
    deleteChunkedProp_(props, coPendingUserKey);
    try { props.deleteProperty(coPendingLast5Key); } catch (txClearL5Err) { }
    deleteChunkedProp_(props, coPendingWritePKey);
    deleteChunkedProp_(props, coPendingWriteRKey);

    // 更新顧客歸戶 (更新最近包裹收件人姓名/電話與常用地址，嚴格不覆蓋會員真實姓名與會員電話；純缺貨 0 元歸檔不寫入佔位資訊)
    if (custSheet && successfulIndices.length > 0) {
      updateCustomerRecipientInfo(custSheet, userId, checkoutData.recipientName, checkoutData.recipientPhone, deliveryInfo);
    }

    // 🔔 即時發送【買家完成出貨結帳】Telegram 通知 (稱謂統稱「訪客稱呼」)
    try {
      const rawSettings = getRawSystemSettingsInternal();
      if (rawSettings.TELEGRAM_NOTIFY_PAYMENTS !== 'NO') {
        let vLineName = checkoutData.userName || '';
        let vRealName = checkoutData.recipientName || memberRealName || '';
        let vPhone = checkoutData.recipientPhone || memberPhone || '';
        if (!vRealName || !vPhone) {
          const profile = getCustomerProfileById(userId);
          if (profile) {
            if (!vLineName) vLineName = profile.lineName;
            if (!vRealName) vRealName = profile.realName;
            if (!vPhone) vPhone = profile.phone;
          }
        }
        const visitorDisplay = formatVisitorDisplayName(vLineName, vRealName, vPhone);
        const timeFormatted = Utilities.formatDate(now, 'Asia/Taipei', 'yyyy/MM/dd HH:mm:ss');
        const checkoutMsg = 
          `🛒 <b>【買家完成出貨結帳】</b>\n` +
          `• <b>訪客稱呼</b>：${escapeHtmlText(visitorDisplay)}\n` +
          `• <b>結帳編號</b>：<code>${checkoutId}</code>\n` +
          `• <b>配送方式</b>：${escapeHtmlText(checkoutData.shippingMethodName || method)}\n` +
          `• <b>採購商品</b>：共 ${successfulIndices.length} 件\n` +
          `• <b>結帳總額</b>：NT$ ${finalTotalAmount.toLocaleString()} (含運 NT$ ${shippingFee})\n` +
          `• <b>收件姓名</b>：${escapeHtmlText(checkoutData.recipientName || '')}\n` +
          `• <b>收件電話</b>：${escapeHtmlText(checkoutData.recipientPhone || '')}\n` +
          `• <b>收件門市/地址</b>：${escapeHtmlText(deliveryInfo)}\n` +
          `• <b>結帳時間</b>：${timeFormatted}`;
        sendTelegramMessage(checkoutMsg);
      }
    } catch (tgErr) {
      console.warn('發送出貨結帳 Telegram 通知略過:', tgErr);
    }

    return {
      success: true,
      message: '出貨結帳資料已確認送出！',
      checkoutId: checkoutId,
      batchCount: batchIndices.length,
      successfulCount: successfulIndices.length,
      goodsTotal: goodsTotal,
      shippingFee: shippingFee,
      totalAmount: finalTotalAmount,
      isPrepay: isPrepay,
      shippingMethod: method,
      shippingMethodName: checkoutData.shippingMethodName,
      orderResults: orderResults
    };
    } finally {
      lock.releaseLock();
    }
  }

/**
  * 3. 客人回報匯款資料（支援匯款方式：LinePay、街口支付、中國信託轉帳、轉帳時間與後五碼）
  * 送出後將狀態更新為「對帳中，待出貨」
  */
  function handleReportPayment(data) {
    data = data || {};
    const reqUserId = String(data.userId || '').trim();
    if (!reqUserId) return { success: false, message: '缺少買家 ID，無法回報匯款' };

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const orderSheet = ss.getSheetByName(SHEET_NAMES.ORDERS);
    if (!orderSheet) return { success: false, message: '訂單表不存在' };

    const payMethod = data.payMethod || '中國信託轉帳';
    const transferTime = data.transferTime || Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy/MM/dd HH:mm');
    const lastFive = data.lastFiveDigits ? "'" + String(data.lastFiveDigits).trim() : '';

    const hasExplicitTargets = (data.checkoutIds !== undefined || data.orderIds !== undefined || data.orderTargets !== undefined);
    const targetCheckoutIdSet = Array.isArray(data.checkoutIds)
      ? new Set(data.checkoutIds.map(id => String(id || '').trim()).filter(Boolean))
      : new Set();
    const targetOrderIdSet = Array.isArray(data.orderIds)
      ? new Set(data.orderIds.map(id => String(id || '').trim()).filter(Boolean))
      : new Set();
    const targetOrderCheckoutMap = new Map();
    if (data.orderTargets !== undefined) {
      if (!Array.isArray(data.orderTargets)) {
        return { success: false, message: '付款回報目標清單格式無效，請重新整理頁面後再試' };
      }
      data.orderTargets.forEach(t => {
        if (t && typeof t === 'object') {
          const oid = String(t.orderId || '').trim();
          const cid = String(t.checkoutId || '').trim();
          if (oid) targetOrderCheckoutMap.set(oid, cid);
        }
      });
    }
    if (hasExplicitTargets) {
      if ((data.checkoutIds !== undefined && !Array.isArray(data.checkoutIds)) ||
          (data.orderIds !== undefined && !Array.isArray(data.orderIds)) ||
          (targetCheckoutIdSet.size === 0 && targetOrderIdSet.size === 0 && targetOrderCheckoutMap.size === 0)) {
        return { success: false, message: '請指定至少一筆有效的結帳或訂單編號進行付款回報' };
      }
    }

    let updatedCount = 0;
    const lock = LockService.getScriptLock();
    let hasLock = false;
    try {
      hasLock = lock.tryLock(10000);
      if (!hasLock) {
        return { success: false, message: '系統忙碌中，請稍候再試！' };
      }

      let rows = orderSheet.getDataRange().getValues();
      const matchedRowIndices = [];
      const foundCheckoutIds = new Set();
      const foundOrderIds = new Set();
      let serverMatchedAmount = 0;

      let payTxKey = '';
      let hasResumablePayTx = false;
      if (hasExplicitTargets) {
        try {
          const sigSrc = [
            reqUserId,
            Array.from(targetCheckoutIdSet).sort().join(','),
            Array.from(targetOrderIdSet).sort().join(','),
            String(data.lastFiveDigits || '').trim(),
            String(data.transferTime || '').trim(),
            String(data.expectedAmount || '')
          ].join('|');
          const pDigest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, sigSrc);
          payTxKey = 'PAY_TX_' + Utilities.base64EncodeWebSafe(pDigest).slice(0, 56);
          hasResumablePayTx = Boolean(PropertiesService.getScriptProperties().getProperty(payTxKey));
        } catch (pTxErr) { }
      }
      const reqLastFiveRaw = String(data.lastFiveDigits || '').trim();

      for (let i = 1; i < rows.length; i++) {
        const shipStatus = String(rows[i][18] || '').trim();
        // 嚴格排除缺貨斷貨、已取消商品
        if (shipStatus.includes('缺貨') || shipStatus.includes('斷貨') || shipStatus.includes('取消')) continue;

        // 🔐 訂單歸屬驗證：僅允許更新「本人 userId」名下之訂單，杜絕僅憑 orderId 竄改他人付款狀態
        if (String(rows[i][2] || '').trim() !== reqUserId) continue;

        const rowOrderId = String(rows[i][0] || '').trim();
        const rowCheckoutId = String(rows[i][21] || '').trim();
        const paySt = String(rows[i][16] || '').trim();
        const rowLastFiveRaw = String(rows[i][17] || '').replace(/^'/, '').trim();
        const deliveryStr = String(rows[i][14] || '').trim();
        const methodMatch = deliveryStr.match(/^\[([^\]]+)\]/);
        const deliveryMethodPart = methodMatch ? methodMatch[1] : deliveryStr;
        const isResumingSamePayRow = hasResumablePayTx && paySt === '對帳中，待出貨' && (!reqLastFiveRaw || rowLastFiveRaw === reqLastFiveRaw);
        const isCodOrSettled = paySt === '已付款' || (!isResumingSamePayRow && paySt.includes('對帳')) || paySt.includes('貨到付款') || paySt.includes('免付款') || deliveryMethodPart.includes('貨到付款') || deliveryMethodPart.includes('取貨付款');
        const isPendingPayRow = isResumingSamePayRow || (!isCodOrSettled && (paySt === '待付款' || (!paySt && (shipStatus === '待付款' || shipStatus === '已完成結帳待出貨'))));

        if (hasExplicitTargets) {
          let matchesOrder = false;
          if (targetOrderCheckoutMap.size > 0) {
            if (targetOrderCheckoutMap.has(rowOrderId)) {
              const expectedCid = targetOrderCheckoutMap.get(rowOrderId);
              matchesOrder = (expectedCid === rowCheckoutId) &&
                (!expectedCid || targetCheckoutIdSet.size === 0 || targetCheckoutIdSet.has(rowCheckoutId));
            }
          } else if (targetOrderIdSet.size > 0 && targetCheckoutIdSet.size > 0) {
            matchesOrder = targetOrderIdSet.has(rowOrderId) && targetCheckoutIdSet.has(rowCheckoutId);
          } else if (targetOrderIdSet.size > 0) {
            matchesOrder = targetOrderIdSet.has(rowOrderId);
          } else {
            matchesOrder = targetCheckoutIdSet.has(rowCheckoutId);
          }
          if (isPendingPayRow && matchesOrder) {
            matchedRowIndices.push(i + 1);
            if (targetCheckoutIdSet.has(rowCheckoutId)) foundCheckoutIds.add(rowCheckoutId);
            if (targetOrderIdSet.has(rowOrderId) || targetOrderCheckoutMap.has(rowOrderId)) foundOrderIds.add(rowOrderId);
            const rowTotal = Number(rows[i][11]);
            const rowSub = Number(rows[i][9]) || 0;
            const rowFee = Number(rows[i][10]) || 0;
            serverMatchedAmount += (Number.isFinite(rowTotal) && rowTotal > 0) ? rowTotal : (rowSub + rowFee);
          }
        } else {
          const isLegacyTarget = (data.orderId && rowOrderId === String(data.orderId).trim() && isPendingPayRow) ||
            (!data.orderId && isPendingPayRow);
          if (isLegacyTarget) {
            matchedRowIndices.push(i + 1);
          }
        }
      }

      if (hasExplicitTargets) {
        const allCheckoutMatched = Array.from(targetCheckoutIdSet).every(id => foundCheckoutIds.has(id));
        const allOrderMatched = Array.from(targetOrderIdSet).every(id => foundOrderIds.has(id));
        const allTargetPairsMatched = Array.from(targetOrderCheckoutMap.keys()).every(id => foundOrderIds.has(id));
        if (!allCheckoutMatched || !allOrderMatched || !allTargetPairsMatched || matchedRowIndices.length === 0) {
          return { success: false, message: '部分結帳單或商品狀態已變更或無效，請重新整理頁面確認最新應付金額後再回報付款！' };
        }
        if (data.expectedAmount !== undefined && data.expectedAmount !== null && Number.isFinite(Number(data.expectedAmount))) {
          if (Math.abs(serverMatchedAmount - Number(data.expectedAmount)) > 0.01) {
            return { success: false, message: '應付金額已變動，請重新整理頁面確認最新應付金額後再回報付款！' };
          }
        }
      }

      if (payTxKey) {
        try {
          PropertiesService.getScriptProperties().setProperty(payTxKey, String(Date.now()));
        } catch (pTxWriteErr) {
          return { success: false, message: '系統付款交易紀錄暫時無法寫入，請稍候重試！' };
        }
      }

      const PRE_SHIP_UPDATABLE_STATUSES = ['', '採購成功', '已完成結帳待出貨', '待付款'];
      const noteText = `[付款回報: ${payMethod}] 時間: ${transferTime}` + (data.note ? ` 備註: ${data.note}` : '');
      const sortedPayRows = matchedRowIndices.slice().sort((a, b) => a - b);
      let payRunStart = 0;
      while (payRunStart < sortedPayRows.length) {
        let payRunEnd = payRunStart;
        while (payRunEnd + 1 < sortedPayRows.length && sortedPayRows[payRunEnd + 1] === sortedPayRows[payRunEnd] + 1) {
          payRunEnd++;
        }
        const startPayRow = sortedPayRows[payRunStart];
        const payRunLen = payRunEnd - payRunStart + 1;
        const qrstValues = [];
        for (let k = payRunStart; k <= payRunEnd; k++) {
          const rIdx = sortedPayRows[k];
          const curRow = rows[rIdx - 1];
          const curShipStatus = String(curRow[18] || '').trim();
          const newShip = PRE_SHIP_UPDATABLE_STATUSES.includes(curShipStatus) ? '已完成結帳' : curRow[18];
          const newLast5 = lastFive ? lastFive : curRow[17];
          qrstValues.push(['對帳中，待出貨', newLast5, newShip, noteText]);
          updatedCount++;
        }
        orderSheet.getRange(startPayRow, 17, payRunLen, 4).setValues(qrstValues);
        payRunStart = payRunEnd + 1;
      }
      if (updatedCount > 0) {
        SpreadsheetApp.flush();
      }
      if (payTxKey) {
        try { PropertiesService.getScriptProperties().deleteProperty(payTxKey); } catch (pTxClearErr) { }
      }
    } finally {
      if (hasLock) {
        try { lock.releaseLock(); } catch (lockErr) { }
      }
    }

    if (updatedCount > 0) {
      try {
        logCustomerActivity(
          data.userId || '',
          data.userName || '會員買家',
          '💰 回報匯款',
          `方式: ${payMethod}，轉帳時間: ${transferTime}${lastFive ? '，後五碼: ' + lastFive : ''}${data.note ? '，備註: ' + data.note : ''}`,
          'my-orders.html',
          data.device || ''
        );
      } catch (e) {
        console.warn('記錄回報匯款 Log 失敗:', e);
      }

      // 🔔 即時發送【買家匯款回報】Telegram 通知 (稱謂統稱「訪客稱呼」)
      try {
        const rawSettings = getRawSystemSettingsInternal();
        if (rawSettings.TELEGRAM_NOTIFY_PAYMENTS !== 'NO') {
          let vLineName = data.userName || '';
          let vRealName = data.realName || '';
          let vPhone = data.phone || '';
          if (!vRealName || !vPhone) {
            const profile = getCustomerProfileById(data.userId);
            if (profile) {
              if (!vLineName) vLineName = profile.lineName;
              if (!vRealName) vRealName = profile.realName;
              if (!vPhone) vPhone = profile.phone;
            }
          }
          const visitorDisplay = formatVisitorDisplayName(vLineName, vRealName, vPhone);
          const nowFormatted = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy/MM/dd HH:mm:ss');
          const payMsg = 
            `💳 <b>【買家匯款回報】</b>\n` +
            `• <b>訪客稱呼</b>：${escapeHtmlText(visitorDisplay)}\n` +
            `• <b>付款方式</b>：${escapeHtmlText(payMethod)}\n` +
            `• <b>匯款後五碼</b>：${lastFive ? '<code>' + escapeHtmlText(String(data.lastFiveDigits).trim()) + '</code>' : '(未填寫)'}\n` +
            `• <b>轉帳時間</b>：${escapeHtmlText(transferTime)}\n` +
            (data.note ? `• <b>買家備註</b>：${escapeHtmlText(data.note)}\n` : '') +
            `• <b>回報時間</b>：${nowFormatted}`;
          sendTelegramMessage(payMsg);
        }
      } catch (tgErr) {
        console.warn('發送匯款回報 Telegram 通知略過:', tgErr);
      }

      return { 
        success: true, 
        message: `🎉 已成功送出匯款回報！方式：${payMethod}，狀態已更新為「對帳中，待出貨」，小幫手確認入帳後將立即安排出貨！` 
      };
    }

    return { success: false, message: '查無符合條件的待付款訂單' };
  }

/**
  * 4. 買家確認完成取貨（將狀態改為「已完成取貨」，正式歸檔至歷史訂單）
  */
  function handleConfirmReceived(data) {
    const userId = data.userId;
    const orderId = data.orderId;
    const checkoutId = data.checkoutId;
    if (!userId) return { success: false, message: '缺少買家 ID' };

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const orderSheet = ss.getSheetByName(SHEET_NAMES.ORDERS);
    if (!orderSheet) return { success: false, message: '訂單表不存在' };

    const lock = LockService.getScriptLock();
    let hasLock = false;
    let updatedCount = 0;
    try {
      hasLock = lock.tryLock(10000);
      if (!hasLock) {
        return { success: false, message: '系統忙碌中，請稍候再試！' };
      }

      let rows = orderSheet.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        const rUserId = String(rows[i][2] || '').trim();
        if (rUserId !== userId) continue;

        const rOrderId = String(rows[i][0] || '').trim();
        const rCheckoutId = String(rows[i][21] || '').trim();
        const shipStatus = String(rows[i][18] || '').trim();
        const payStatus = String(rows[i][16] || '').trim();

        // 匹配條件：指定 checkoutId，或指定 orderId，或該買家所有「已完成出貨」項目
        const isTarget = (checkoutId && rCheckoutId === checkoutId) || 
                        (orderId && rOrderId === orderId) || 
                        (!checkoutId && !orderId && (shipStatus.includes('已完成出貨') || shipStatus.includes('出貨') || shipStatus.includes('配送')));
        if (isTarget) {
          const isOutRow = shipStatus.includes('缺貨') || shipStatus.includes('斷貨') || shipStatus.includes('取消') || payStatus.includes('免付款');
          orderSheet.getRange(i + 1, 19).setValue(isOutRow ? '已完成取貨(缺貨免付)' : '已完成取貨');
          updatedCount++;
        }
      }
    } finally {
      if (hasLock) {
        try { lock.releaseLock(); } catch (lockErr) { }
      }
    }

    if (updatedCount > 0) {
      try {
        logCustomerActivity(
          userId,
          data.userName || '會員買家',
          '📦 確認取貨',
          `買家確認已完成取貨 (${updatedCount} 筆商品)，訂單正式歸檔至歷史紀錄`,
          'my-orders.html',
          data.device || ''
        );
      } catch (e) {
        console.warn('記錄確認取貨 Log 失敗:', e);
      }
      return { success: true, message: '🎉 感謝您的回報！訂單已確認取件完畢並封存至歷史紀錄！' };
    }

    return { success: false, message: '查無符合條件的配送中訂單' };
  }

/**
  * 5. 查詢使用者的訂單清單（區分待出貨結帳/配送中商品與歷史訂單，附帶顧客資訊、系統設定、包裹追蹤碼與結帳單號）
  */
  function getOrdersForUser(userId) {
    if (!userId) return { success: false, message: '缺少 userId' };

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const orderSheet = ss.getSheetByName(SHEET_NAMES.ORDERS);
    const custSheet = ss.getSheetByName(SHEET_NAMES.CUSTOMERS);
    if (!orderSheet) return { success: false, message: '訂單表不存在' };

    // 確保 24 欄與 13 欄結構
    ensureOrderAndCustomerSchema(ss, orderSheet, custSheet);

    // 取得顧客檔案 (含最近收件人姓名/電話)
    let customerProfile = { 
      userId: userId, 
      realName: '', 
      phone: '', 
      defaultAddress: '',
      lastRecipientName: '',
      lastRecipientPhone: ''
    };
    let memberRealName = '';
    let memberPhone = '';

    if (custSheet) {
      const custData = custSheet.getDataRange().getValues();
      for (let c = 1; c < custData.length; c++) {
        if (String(custData[c][0] || '').trim() === userId) {
          customerProfile.userName = custData[c][1];
          customerProfile.realName = custData[c][2];
          customerProfile.phone = custData[c][3];
          customerProfile.joinedAt = custData[c][4] || '';
          customerProfile.lastVisitAt = custData[c][5] || '';
          customerProfile.memberTier = custData[c][11] || '一般會員';
          customerProfile.defaultAddress = custData[c][14] || '';
          customerProfile.lastRecipientName = custData[c][2] || '';
          customerProfile.lastRecipientPhone = custData[c][3] || '';
          memberRealName = String(custData[c][2] || '').trim();
          memberPhone = String(custData[c][3] || '').trim();
          break;
        }
      }
    }

    let rows = orderSheet.getDataRange().getValues();
    const pendingCheckoutOrders = []; // 待出貨結帳或配送中（連線中登記/採購成功/已完成出貨配送中）
    const completedOrders = [];       // 已完成取貨結案之歷史訂單

    function formatDeliveryText(raw) {
      if (!raw) return '';
      let text = String(raw).trim();
      text = text.replace(/\[711_COD\]/gi, '[7-11 超商取貨付款]');
      text = text.replace(/\[FAMI_COD\]/gi, '[全家 超商取貨付款]');
      text = text.replace(/\[POST_COD\]/gi, '[郵局貨到付款]');
      text = text.replace(/\[711_PREPAID\]/gi, '[7-11 超商純取貨]');
      text = text.replace(/\[FAMI_PREPAID\]/gi, '[全家 超商純取貨]');
      text = text.replace(/\[POST_PREPAID\]/gi, '[郵局純寄件]');
      text = text.replace(/\[BLACKCAT_PREPAID\]/gi, '[黑貓宅配到府]');
      return text;
    }

    // 若先前結帳寫入部分批次或 V 欄後中斷，買家重新載入時於鎖內重讀並自動回滾未完成的結帳，避免訂單卡死或競態覆寫
    const props = PropertiesService.getScriptProperties();
    const coPendingUserKey = 'CO_PENDING_' + userId;
    try {
      if (props.getProperty(coPendingUserKey)) {
        const rbLock = LockService.getScriptLock();
        let hasRbLock = false;
        try {
          hasRbLock = rbLock.tryLock(5000);
          if (hasRbLock) {
            rows = orderSheet.getDataRange().getValues();
            if (props.getProperty(coPendingUserKey)) {
              reconcilePendingCheckoutTx_(orderSheet, userId, props, rows, '');
            }
          }
        } finally {
          if (hasRbLock) { try { rbLock.releaseLock(); } catch (e) { } }
        }
      }
    } catch (pendingCheckErr) {
      console.warn('檢查未完成結帳交易失敗:', pendingCheckErr);
    }

    // 預先找出所有「已完成取貨」或「已結案」的結帳單號 (checkoutId)，確保該包裹之缺貨與成功品項整批同進歷史
    const closedCheckoutIds = new Set();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][2] || '').trim() === userId) {
        const sStatus = String(rows[i][18] || '').trim();
        const cid = String(rows[i][21] || '').trim();
        if (cid && (sStatus.includes('已完成取貨') || sStatus.includes('結案') || sStatus.includes('已取消'))) {
          closedCheckoutIds.add(cid);
        }
      }
    }

    // 建立商品供應模式速查字典
    const prodModeMap = {};
    const prodSheet = ss.getSheetByName(SHEET_NAMES.PRODUCTS);
    if (prodSheet) {
      const pData = prodSheet.getDataRange().getValues();
      for (let p = 1; p < pData.length; p++) {
        const pid = String(pData[p][0] || '').trim();
        const cat = String(pData[p][2] || '').trim();
        if (pid) {
          let mode = '連線';
          if (cat.includes('現貨')) mode = '現貨';
          else if (cat.includes('預購')) mode = '預購';
          else mode = '連線';
          prodModeMap[pid] = { category: cat || '✈️ 連線', supplyMode: mode };
        }
      }
    }

    let needOrderSheetSync = false;

    for (let i = 1; i < rows.length; i++) {
      const row = rows[i];
      if (String(row[2] || '').trim() === userId) {
        const pInfo = prodModeMap[row[4]] || { category: '✈️ 連線', supplyMode: '連線' };
        const orderRealName = String(row[22] || '').trim();
        const orderMemberPhone = String(row[23] || '').trim();

        // 若【訂單明細】W/X 欄空白，但【顧客歸戶】已有資料，自動同步回寫！
        if ((!orderRealName && memberRealName) || (!orderMemberPhone && memberPhone)) {
          try {
            if (!orderRealName && memberRealName) {
              orderSheet.getRange(i + 1, 23).setValue(memberRealName);
            }
            if (!orderMemberPhone && memberPhone) {
              orderSheet.getRange(i + 1, 24).setValue(formatPhoneAsText(memberPhone));
            }
            needOrderSheetSync = true;
          } catch (e) {}
        }

        const effectiveRealName = orderRealName || memberRealName || '';
        const effectiveMemberPhone = orderMemberPhone || memberPhone || '';
        const recipientName = String(row[12] || '').trim();
        const recipientPhone = String(row[13] || '').trim();

        const item = {
          orderId: row[0],
          orderDate: row[1] instanceof Date ? Utilities.formatDate(row[1], 'Asia/Taipei', 'yyyy/MM/dd HH:mm') : row[1],
          productId: row[4],
          productName: row[5],
          spec: row[6],
          quantity: row[7],
          unitPrice: row[8],
          subtotal: row[9],
          shippingFee: row[10],
          totalAmount: row[11],
          recipientName: recipientName,
          recipientPhone: recipientPhone,
          phone: recipientPhone || effectiveMemberPhone,
          realName: effectiveRealName,
          memberPhone: effectiveMemberPhone,
          deliveryAddress: formatDeliveryText(row[14]),
          note: row[15],
          paymentStatus: row[16],
          lastFive: row[17],
          shippingStatus: row[18],
          processNote: row[19] || '',
          trackingNumber: String(row[20] || '').trim(), // 第 21 欄 U 欄：包裹追蹤編號
          checkoutId: String(row[21] || '').trim(),       // 第 22 欄 V 欄：結帳編號 (Checkout_ID)
          category: pInfo.category,                      // 供應模式/分類
          supplyMode: pInfo.supplyMode                   // 標準供應模式 (現貨 / 預購 / 連線)
        };

        const shipStatus = String(row[18] || '').trim();
        // 只有「已完成取貨」、「結案」或「已取消」或同結帳單號已結案之項目，才進入歷史訂單！
        const isClosed = shipStatus.includes('已完成取貨') || 
                        shipStatus.includes('結案') || 
                        shipStatus.includes('已取消') ||
                        (Boolean(item.checkoutId) && closedCheckoutIds.has(item.checkoutId));

        if (!isClosed) {
          pendingCheckoutOrders.push(item);
        } else {
          completedOrders.push(item);
        }
      }
    }

    // 取得已驗證買家白名單系統設定（嚴格排除內部與封存欄位）
    const settings = getAuthorizedSystemSettings().data || {};

    return { 
      success: true, 
      data: {
        pendingCheckoutOrders: pendingCheckoutOrders,
        completedOrders: completedOrders.reverse(),
        customerProfile: customerProfile,
        settings: settings
      }
    };
  }

function formatDeliveryText(raw) {
      if (!raw) return '';
      let text = String(raw).trim();
      text = text.replace(/\[711_COD\]/gi, '[7-11 超商取貨付款]');
      text = text.replace(/\[FAMI_COD\]/gi, '[全家 超商取貨付款]');
      text = text.replace(/\[POST_COD\]/gi, '[郵局貨到付款]');
      text = text.replace(/\[711_PREPAID\]/gi, '[7-11 超商純取貨]');
      text = text.replace(/\[FAMI_PREPAID\]/gi, '[全家 超商純取貨]');
      text = text.replace(/\[POST_PREPAID\]/gi, '[郵局純寄件]');
      text = text.replace(/\[BLACKCAT_PREPAID\]/gi, '[黑貓宅配到府]');
      return text;
    }

/**
  * 查詢已完成結帳出貨對帳包裹清單 (管理中心第 4 站真實後端)
  * 遍歷【訂單明細】，依結帳編號 (checkoutId, 第 22 欄) 分組為已結帳待出貨包裹
  */
  function getCheckoutParcels() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const orderSheet = ss.getSheetByName(SHEET_NAMES.ORDERS);
    const custSheet = ss.getSheetByName(SHEET_NAMES.CUSTOMERS);
    const prodSheet = ss.getSheetByName(SHEET_NAMES.PRODUCTS);
    if (!orderSheet) {
      return { success: false, message: '訂單工作表不存在' };
    }

    ensureOrderAndCustomerSchema(ss, orderSheet, custSheet);

    // 預載商品清單圖片對照 Map (精確對齊第 8 欄 H 欄: 封面主圖網址)
    const prodMap = {};
    if (prodSheet) {
      const prodValues = prodSheet.getDataRange().getValues();
      for (let p = 1; p < prodValues.length; p++) {
        const pId = String(prodValues[p][0] || '').trim();
        if (pId) {
          let img = String(prodValues[p][7] || '').trim(); // H 欄 (8): 封面主圖網址
          if (!img || img.startsWith('[') || img.startsWith('{')) {
            try {
              const parsed = JSON.parse(img);
              if (Array.isArray(parsed) && parsed.length > 0) {
                img = typeof parsed[0] === 'string' ? parsed[0] : (parsed[0].url || parsed[0].imageUrl || '');
              }
            } catch (e) { img = ''; }
          }
          if (!img) {
            const allImgsRaw = String(prodValues[p][13] || '').trim(); // N 欄 (14): 所有圖片清單(JSON)
            if (allImgsRaw.startsWith('[')) {
              try {
                const parsedAll = JSON.parse(allImgsRaw);
                if (Array.isArray(parsedAll) && parsedAll.length > 0) {
                  img = typeof parsedAll[0] === 'string' ? parsedAll[0] : (parsedAll[0].url || '');
                }
              } catch (e) {}
            }
          }
          prodMap[pId] = {
            imageUrl: img
          };
        }
      }
    }

    const orderRows = orderSheet.getDataRange().getValues();
    const parcelMap = {};

    for (let r = 1; r < orderRows.length; r++) {
      const row = orderRows[r];
      const checkoutId = String(row[21] || '').trim(); // 第 22 欄 (V 欄)：結帳編號
      const shipStatus = String(row[18] || '').trim(); // 第 19 欄 (S 欄)：採購出貨狀態

      // 必須有 checkoutId
      if (!checkoutId) continue;
      const isCompleted = shipStatus.includes('完成取貨') || shipStatus.includes('結案') || shipStatus.includes('已取消');

      const rawPayStatus = String(row[16] || '').trim();
      const isCancelledRow = shipStatus.includes('取消');
      const isOutRow = !isCancelledRow && (shipStatus.includes('缺貨') || shipStatus.includes('斷貨') || rawPayStatus.includes('免付款'));
      const isNonBillable = isOutRow || isCancelledRow;
      const userId = String(row[2] || '').trim();
      const qty = Number(row[7]) || 1;
      const unitPrice = Number(row[8]) || 0;
      const subtotal = isNonBillable ? 0 : (Number(row[9]) || (unitPrice * qty));
      const shippingFee = isNonBillable ? 0 : (Number(row[10]) || 0);
      const rowLast5 = String(row[17] || '').replace(/^'/, '').trim();
      const rowTrackingCode = String(row[20] || '').trim();

      if (!parcelMap[checkoutId]) {
        const recipientName = String(row[12] || '').trim() || String(row[22] || '').trim() || String(row[3] || '').trim() || '顧客';
        const recipientPhone = String(row[13] || '').trim() || String(row[23] || '').trim();
        const deliveryInfo = String(row[14] || '').trim(); // 取件方式與地址 (O 欄第 15 欄)

        // 精確解析配送方式與門市店名 (避免取貨方式被誤當成超商門市)
        let deliveryMethod = '超商取貨';
        let storeBranch = '';
        if (deliveryInfo.includes(']')) {
          const parts = deliveryInfo.split(']');
          deliveryMethod = parts[0].replace('[', '').trim();
          storeBranch = parts.slice(1).join(']').trim();
        } else {
          storeBranch = deliveryInfo;
        }

        let fullStoreName = storeBranch || '超商門市';
        if (deliveryMethod.includes('7-11')) {
          if (!fullStoreName.includes('7-11') && !fullStoreName.includes('7-ELEVEN')) {
            fullStoreName = `7-11 ${storeBranch}${storeBranch.endsWith('門市') || storeBranch.endsWith('店') ? '' : '門市'}`;
          }
        } else if (deliveryMethod.includes('全家')) {
          if (!fullStoreName.includes('全家')) {
            fullStoreName = `全家 ${storeBranch}${storeBranch.endsWith('門市') || storeBranch.endsWith('店') ? '' : '店'}`;
          }
        } else if (deliveryMethod.includes('黑貓') || deliveryMethod.includes('宅配') || deliveryMethod.includes('郵局')) {
          fullStoreName = deliveryMethod;
        }

        let fullStoreAddr = '';
        if (deliveryMethod.includes('黑貓') || deliveryMethod.includes('宅配') || deliveryMethod.includes('郵局')) {
          fullStoreAddr = storeBranch ? `${deliveryMethod} ｜ ${storeBranch}` : deliveryMethod;
        } else {
          fullStoreAddr = storeBranch ? `${deliveryMethod} ｜ ${fullStoreName}` : deliveryMethod;
        }

        const isCOD = deliveryInfo.includes('取貨付款') || deliveryInfo.includes('貨到付款') || rawPayStatus.includes('貨到付款') || rawPayStatus.includes('取貨付款');

        parcelMap[checkoutId] = {
          coCode: checkoutId,
          userId: userId,
          name: recipientName,
          phone: recipientPhone,
          lineName: String(row[3] || '').trim(),
          realName: String(row[22] || '').trim(),
          memberPhone: String(row[23] || '').trim(),
          deliveryMethod: deliveryMethod,
          storeBranch: storeBranch,
          store: fullStoreName,
          storeAddr: fullStoreAddr,
          deliveryInfo: deliveryInfo,
          isCOD: isCOD,
          payStatus: rawPayStatus || (isCOD ? '貨到付款待出貨' : '待付款'),
          last5: rowLast5,
          shippingStatus: shipStatus || '已完成結帳',
          isCompleted: isCompleted,
          note: String(row[15] || '').trim(),
          processNote: String(row[19] || '').trim(),
          trackingCode: rowTrackingCode, // 第 21 欄 (U 欄)：包裹追蹤單號
          goodsTotal: subtotal,
          shippingFee: shippingFee,
          total: isNonBillable ? 0 : (subtotal + shippingFee),
          hasValidItem: !isNonBillable,
          hasCancelledItem: isCancelledRow,
          items: []
        };
      } else {
        const parcel = parcelMap[checkoutId];
        if (isCancelledRow) parcel.hasCancelledItem = true;
        if (!isNonBillable) {
          parcel.goodsTotal += subtotal;
          if (shippingFee > parcel.shippingFee) {
            parcel.shippingFee = shippingFee;
          }
          parcel.total = parcel.goodsTotal + parcel.shippingFee;
          if (!parcel.hasValidItem) {
            parcel.hasValidItem = true;
            parcel.payStatus = rawPayStatus || (parcel.isCOD ? '貨到付款待出貨' : '待付款');
            parcel.last5 = rowLast5;
            parcel.shippingStatus = shipStatus || '已完成結帳';
            parcel.isCompleted = isCompleted;
            parcel.note = String(row[15] || '').trim() || parcel.note;
            parcel.processNote = String(row[19] || '').trim() || parcel.processNote;
            if (rowTrackingCode) parcel.trackingCode = rowTrackingCode;
          } else {
            if (!parcel.last5 && rowLast5) parcel.last5 = rowLast5;
            if (!parcel.trackingCode && rowTrackingCode) parcel.trackingCode = rowTrackingCode;
            if (!parcel.note) {
              const rowNote = String(row[15] || '').trim();
              if (rowNote) parcel.note = rowNote;
            }
          }
        }
      }

      const prodInfo = prodMap[String(row[4] || '').trim()] || {};
      parcelMap[checkoutId].items.push({
        orderId: String(row[0] || '').trim(),
        productId: String(row[4] || '').trim(),
        productName: String(row[5] || '').trim(),
        spec: String(row[6] || '').trim(),
        quantity: qty,
        unitPrice: unitPrice,
        subtotal: subtotal,
        imageUrl: prodInfo.imageUrl || '',
        status: isOutRow ? 'out_of_stock' : (isCancelledRow ? 'cancelled' : 'success')
      });
    }

    const parcels = Object.values(parcelMap);
    parcels.forEach(p => {
      if (!p.hasValidItem) {
        p.isCompleted = true;
      }
    });
    return {
      success: true,
      count: parcels.length,
      parcels: parcels
    };
  }

  /**
  * 查詢現場採購與顧客訂單配貨清單 (管理中心第 1 站與第 2 站獨立資料來源 API)
  * 100% 依 Google Sheets【訂單明細】與【商品清單】驅動，包含所有「連線登記」、「採購中」、「待配貨」等品項
  * 徹底解決「連線登記」未出現在現場採購總表或配貨清單的問題！
  */
  function getProcurementOrders() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const orderSheet = ss.getSheetByName(SHEET_NAMES.ORDERS);
    const prodSheet = ss.getSheetByName(SHEET_NAMES.PRODUCTS);
    if (!orderSheet) {
      return { success: false, message: '訂單工作表不存在' };
    }

    // 1. 建立商品圖文對照 Map
    const prodMap = {};
    if (prodSheet) {
      const prodValues = prodSheet.getDataRange().getValues();
      for (let p = 1; p < prodValues.length; p++) {
        const pId = String(prodValues[p][0] || '').trim();
        if (pId) {
          let img = String(prodValues[p][7] || '').trim(); // H 欄: 封面主圖
          if (!img || img.startsWith('[') || img.startsWith('{')) {
            try {
              const parsed = JSON.parse(img);
              if (Array.isArray(parsed) && parsed.length > 0) {
                img = typeof parsed[0] === 'string' ? parsed[0] : (parsed[0].url || parsed[0].imageUrl || '');
              }
            } catch (e) { img = ''; }
          }
          if (!img) {
            const allImgsRaw = String(prodValues[p][13] || '').trim(); // N 欄: 所有圖片
            if (allImgsRaw.startsWith('[')) {
              try {
                const parsedAll = JSON.parse(allImgsRaw);
                if (Array.isArray(parsedAll) && parsedAll.length > 0) {
                  img = typeof parsedAll[0] === 'string' ? parsedAll[0] : (parsedAll[0].url || '');
                }
              } catch (e) {}
            }
          }
          prodMap[pId] = {
            name: String(prodValues[p][1] || '').trim(),
            category: String(prodValues[p][2] || '').trim(),
            price: Number(prodValues[p][4]) || 0,
            imageUrl: img
          };
        }
      }
    }

    // 2. 遍歷【訂單明細】所有未結案訂單
    const orderRows = orderSheet.getDataRange().getValues();
    const orders = [];
    const procureGroupMap = {};

    for (let r = 1; r < orderRows.length; r++) {
      const row = orderRows[r];
      const orderId = String(row[0] || '').trim();
      if (!orderId) continue;

      const shipStatus = String(row[18] || '').trim(); // S 欄: 採購出貨狀態
      // 嚴格排除已完成取貨或已結案的歷史訂單
      if (shipStatus.includes('完成取貨') || shipStatus.includes('結案') || shipStatus.includes('已取消')) {
        continue;
      }

      const orderDate = row[1] instanceof Date ? Utilities.formatDate(row[1], 'Asia/Taipei', 'yyyy/MM/dd HH:mm') : String(row[1] || '');
      const userId = String(row[2] || '').trim();
      const lineName = String(row[3] || '').trim();
      const productId = String(row[4] || '').trim();
      const productName = String(row[5] || '').trim();
      const spec = String(row[6] || '').trim() || '單一規格';
      const qty = Number(row[7]) || 1;
      const unitPrice = Number(row[8]) || 0;
      const subtotal = Number(row[9]) || (unitPrice * qty);
      const recipientName = String(row[12] || '').trim() || String(row[22] || '').trim() || lineName || '顧客';
      const recipientPhone = String(row[13] || '').trim() || String(row[23] || '').trim();
      const note = String(row[15] || '').trim();
      const payStatus = String(row[16] || '').trim();
      const processNote = String(row[19] || '').trim();
      const checkoutId = String(row[21] || '').trim();
      const realName = String(row[22] || '').trim();
      const memberPhone = String(row[23] || '').trim();

      const prodInfo = prodMap[productId] || {};
      const itemImg = prodInfo.imageUrl || '';

      // 判斷該品項採購狀態標記
      let itemStatus = 'pending'; // 預設連線登記 / 待採購
      if (shipStatus.includes('成功') || shipStatus.includes('採買') || shipStatus.includes('已採購') || shipStatus.includes('配貨中')) {
        itemStatus = 'procured';
      } else if (shipStatus.includes('缺貨') || shipStatus.includes('斷貨') || shipStatus.includes('買不到')) {
        itemStatus = 'out_of_stock';
      } else if (shipStatus.includes('已完成結帳') || shipStatus.includes('出貨')) {
        itemStatus = 'procured';
      }

      orders.push({
        orderId: orderId,
        orderDate: orderDate,
        userId: userId,
        lineName: lineName,
        realName: realName,
        name: recipientName,
        phone: recipientPhone || memberPhone,
        productId: productId,
        productName: productName,
        spec: spec,
        quantity: qty,
        unitPrice: unitPrice,
        subtotal: subtotal,
        shippingStatus: shipStatus || '連線登記',
        payStatus: payStatus,
        checkoutId: checkoutId,
        note: note,
        processNote: processNote,
        imageUrl: itemImg,
        status: itemStatus
      });

      // 匯總至 Station 1 現場採購總表
      const groupKey = `${productId}__${spec}`;
      if (!procureGroupMap[groupKey]) {
        procureGroupMap[groupKey] = {
          key: groupKey,
          productId: productId,
          productName: productName,
          spec: spec,
          unitPrice: unitPrice,
          imageUrl: itemImg,
          totalQty: 0,
          procuredQty: 0,
          outOfStockQty: 0,
          pendingQty: 0,
          buyerDetails: []
        };
      }

      procureGroupMap[groupKey].totalQty += qty;
      if (itemStatus === 'procured') {
        procureGroupMap[groupKey].procuredQty += qty;
      } else if (itemStatus === 'out_of_stock') {
        procureGroupMap[groupKey].outOfStockQty += qty;
      } else {
        procureGroupMap[groupKey].pendingQty += qty;
      }

      procureGroupMap[groupKey].buyerDetails.push({
        orderId: orderId,
        buyerName: recipientName,
        lineName: lineName,
        qty: qty,
        status: itemStatus,
        shipStatus: shipStatus
      });
    }

    const procureGroups = Object.values(procureGroupMap);

    return {
      success: true,
      count: orders.length,
      orders: orders,
      procureGroups: procureGroups
    };
  }

  /**
  * 賣家管理者更新包裹與出貨狀態 (包含完成取貨點掉歸檔、還原待出貨、填寫寄件單號)
  */
  function handleUpdateParcelStatus(data, authContext) {
    if (!authContext || authContext.authorizedAdmin !== true) {
      return { success: false, message: '🚫 權限不足：管理員驗證失敗' };
    }
    const checkoutId = String((data && data.checkoutId) || '').trim();
    const newStatus = String((data && data.status) || '').trim();
    const trackingCode = sanitizeSheetCell(String((data && data.trackingCode) || '').trim().slice(0, 80));

    const ALLOWED_PARCEL_STATUSES = [
      '待出貨',
      '已完成出貨',
      '已送達',
      '已完成取貨',
      '已完成結帳',
      '已取消'
    ];

    if (!checkoutId) return { success: false, message: '缺少結帳單號 checkoutId' };
    if (!newStatus) return { success: false, message: '缺少欲更新的狀態 status' };
    if (!ALLOWED_PARCEL_STATUSES.includes(newStatus)) {
      return { success: false, message: '不允許的包裹狀態：' + newStatus };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const orderSheet = ss.getSheetByName(SHEET_NAMES.ORDERS);
    if (!orderSheet) return { success: false, message: '訂單工作表不存在' };

    const lock = LockService.getScriptLock();
    let hasLock = false;
    try {
      hasLock = lock.tryLock(10000);
      if (!hasLock) {
        return { success: false, message: '系統忙碌中，請稍候再試！' };
      }

      let rows = orderSheet.getDataRange().getValues();
      const matchingRows = [];
      let hasBillableItem = false;
      let hasCancelledItem = false;

      for (let i = 1; i < rows.length; i++) {
        const rCheckoutId = String(rows[i][21] || '').trim(); // 第 22 欄 (V 欄)：結帳編號
        if (rCheckoutId === checkoutId) {
          const rShip = String(rows[i][18] || '').trim();
          const rPay = String(rows[i][16] || '').trim();
          const isOut = rShip.includes('缺貨') || rShip.includes('斷貨') || rPay.includes('免付款');
          const isCancelled = rShip.includes('取消');
          matchingRows.push({ rowNum: i + 1, isOut: isOut, isCancelled: isCancelled, shipStatus: rShip });
          if (!isOut && !isCancelled) hasBillableItem = true;
          if (isCancelled) hasCancelledItem = true;
        }
      }

      if (matchingRows.length === 0) {
        return { success: false, message: `查無結帳單號【${checkoutId}】對應之訂單紀錄` };
      }

      if (!hasBillableItem && !hasCancelledItem && ['待出貨', '已完成出貨', '已送達', '已完成結帳'].includes(newStatus)) {
        return { success: false, message: '此筆為純缺貨 0 元免付歸檔紀錄，無須出貨亦不可還原為待取貨/待出貨包裹！' };
      }

      let updatedCount = 0;
      for (let idx = 0; idx < matchingRows.length; idx++) {
        const item = matchingRows[idx];
        if (item.isOut) {
          if (newStatus === '已完成取貨') {
            orderSheet.getRange(item.rowNum, 19).setValue('已完成取貨(缺貨免付)');
            updatedCount++;
          } else if (['待出貨', '已完成出貨', '已送達', '已完成結帳'].includes(newStatus) && item.shipStatus.includes('已完成取貨')) {
            orderSheet.getRange(item.rowNum, 19).setValue('缺貨斷貨');
            updatedCount++;
          }
          continue;
        }
        if (item.isCancelled) {
          if (newStatus === '已完成結帳') {
            orderSheet.getRange(item.rowNum, 19).setValue(newStatus);
            updatedCount++;
          }
          continue;
        }
        // 第 19 欄 (S 欄)：採購出貨狀態
        orderSheet.getRange(item.rowNum, 19).setValue(newStatus);
        if (trackingCode) {
          // 第 21 欄 (U 欄)：超商寄件單號 / 宅配託運單號
          orderSheet.getRange(item.rowNum, 21).setValue(trackingCode);
        }
        updatedCount++;
      }

      if (updatedCount === 0) {
        return { success: false, message: `結帳單【${checkoutId}】無可更新之有效商品列` };
      }

      return {
        success: true,
        message: `已成功將結帳單【${checkoutId}】(${updatedCount} 筆商品) 狀態更新為【${newStatus}】！`,
        updatedCount: updatedCount,
        checkoutId: checkoutId,
        status: newStatus
      };
    } finally {
      if (hasLock) {
        try { lock.releaseLock(); } catch (lockErr) { }
      }
    }
  }
