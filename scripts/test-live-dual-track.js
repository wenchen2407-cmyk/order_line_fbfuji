/**
 * ==============================================================================
 * scripts/test-live-dual-track.js
 * ==============================================================================
 * 出貨與庫存雙軌、親飛連線專案獨立化、品類置頂與測試機 API 自動化驗測
 * ==============================================================================
 */

const fs = require('fs');
const assert = require('assert');
const https = require('https');

console.log('==================================================================');
console.log('🧪 開始執行【出貨庫存雙軌、親飛連線獨立化與測試機 API】全自動化驗測');
console.log('==================================================================\n');

let passCount = 0;
let totalCount = 0;

function test(name, fn) {
  totalCount++;
  try {
    fn();
    console.log(`✅ [PASS] 測試 ${totalCount}: ${name}`);
    passCount++;
  } catch (err) {
    console.error(`❌ [FAIL] 測試 ${totalCount}: ${name}`);
    console.error(`   原因: ${err.message}`);
  }
}

async function asyncTest(name, fn) {
  totalCount++;
  try {
    await fn();
    console.log(`✅ [PASS] 測試 ${totalCount}: ${name}`);
    passCount++;
  } catch (err) {
    console.error(`❌ [FAIL] 測試 ${totalCount}: ${name}`);
    console.error(`   原因: ${err.message}`);
  }
}

// ----------------------------------------------------------------------
// 1. 後端 GAS 核心邏輯與 25 欄資料庫結構檢驗
// ----------------------------------------------------------------------
test('後端模組支援 25 欄結構與表頭防呆 (Col 23 分類, Col 24 連線狀態, Col 25 連線特惠價)', () => {
  const code = fs.readFileSync('src/gas/Code.gs', 'utf8');
  assert(code.includes('sheet.getMaxColumns() < 25'), '缺少 25 欄自動拓寬防呆檢查');
  assert(code.includes("setValue('連線活動狀態')"), '缺少第 24 欄連線活動狀態表頭防呆');
  assert(code.includes("setValue('連線特惠價')"), '缺少第 25 欄連線特惠價表頭防呆');
});

test('後端 getProductsList 支援 isLiveEvent (布林) 與 livePrice (數字) 讀取與雙軌供應模式正規化', () => {
  const code = fs.readFileSync('src/gas/Code.gs', 'utf8');
  assert(code.includes('isLiveEvent: isLiveEvent'), 'getProductsList 未回傳 isLiveEvent');
  assert(code.includes('livePrice: livePrice'), 'getProductsList 未回傳 livePrice');
  assert(code.includes("supplyMode = '預購'") && code.includes("normCategory = '📦 預購'"), '未包含雙軌出貨模式正規化');
});

test('後端 handleBatchUpdateProducts 支援 categoryTags, supplyMode, isLiveEvent, livePrice', () => {
  const code = fs.readFileSync('src/gas/Code.gs', 'utf8');
  assert(code.includes("updateType === 'categoryTags'"), '批次更新未支援 categoryTags');
  assert(code.includes("updateType === 'supplyMode'"), '批次更新未支援 supplyMode');
  assert(code.includes("updateType === 'joinLiveEvent'"), '批次更新未支援 joinLiveEvent');
  assert(code.includes("updateType === 'leaveLiveEvent'"), '批次更新未支援 leaveLiveEvent');
  assert(code.includes("updateType === 'livePrice'"), '批次更新未支援 livePrice');
});

test('後端 03_OrderService.gs 支援親飛連線專案特惠價判定 (livePrice 優先於售價)', () => {
  const code = fs.readFileSync('src/gas/Code.gs', 'utf8');
  assert(code.includes('targetProduct[23] === \'是\''), '訂單服務未檢查 Col 24 連線狀態');
  assert(code.includes('unitPrice = livePriceVal'), '訂單服務未優先套用連線特惠價');
});

// ----------------------------------------------------------------------
// 2. 前端管理後台 (admin-card-generator.html) 介面與記憶體鏡像檢驗
// ----------------------------------------------------------------------
test('admin-card-generator.html 置頂品類標籤為第一區塊，出貨與庫存為第二區塊', () => {
  const adminHtml = fs.readFileSync('admin-card-generator.html', 'utf8');
  const catPos = adminHtml.indexOf('🏷️ 所屬商品品類 (彈窗抽屜選擇) *');
  const supplyPos = adminHtml.indexOf('📦 出貨與庫存 *');
  assert(catPos > 0 && supplyPos > 0, '未找到品類或出貨與庫存區塊');
  assert(catPos < supplyPos, '🏷️ 所屬商品品類 應置頂優先於 📦 出貨與庫存');
});

test('admin-card-generator.html 出貨與庫存僅保留雙軌 [⚡ 現貨] 與 [📦 預購]，無多餘雜訊提示', () => {
  const adminHtml = fs.readFileSync('admin-card-generator.html', 'utf8');
  assert(adminHtml.includes("selectCreateCategory(this, '⚡ 現貨')"), '缺少 ⚡ 現貨 選擇按鈕');
  assert(adminHtml.includes("selectCreateCategory(this, '📦 預購')"), '缺少 📦 預購 選擇按鈕');
  assert(!adminHtml.includes('三軌模式') && !adminHtml.includes('多模式販售中'), '仍殘留舊三軌或雜訊提示');
});

test('admin-card-generator.html 正確展示「✈️ 加入親飛連線」與「✈️ 連線價 (選填)」', () => {
  const adminHtml = fs.readFileSync('admin-card-generator.html', 'utf8');
  assert(adminHtml.includes('<span>✈️ 加入親飛連線</span>'), '缺少「✈️ 加入親飛連線」核取方塊標籤');
  assert(adminHtml.includes('✈️ 連線價 (選填)'), '缺少「✈️ 連線價 (選填)」欄位標籤');
});

test('admin-card-generator.html 批次管理工具列完整支援出貨庫存、修改分類、親飛連線三大功能', () => {
  const adminHtml = fs.readFileSync('admin-card-generator.html', 'utf8');
  assert(adminHtml.includes('openBatchSupplyModeModal()'), '缺少批次出貨庫存按鈕');
  assert(adminHtml.includes('openBatchCategoryModal()'), '缺少批次修改分類按鈕');
  assert(adminHtml.includes('openBatchLiveEventModal()'), '缺少批次親飛連線按鈕');
  assert(adminHtml.includes('batchCategorySmartHint'), '缺少批次分類共同標籤智慧偵測提示容器');
  assert(adminHtml.includes('name="batchCategoryMode"'), '缺少批次分類覆蓋與追加單選切換');
});

// ----------------------------------------------------------------------
// 3. 買家大廳與商品頁面 (index.html, catalog.html, product.html) 檢驗
// ----------------------------------------------------------------------
test('index.html 與 catalog.html 支援連線限定獨立標籤與連線價劃線呈現 (隱藏現貨/預購)', () => {
  ['index.html', 'catalog.html'].forEach(file => {
    const html = fs.readFileSync(file, 'utf8');
    assert(html.includes('isLive && livePriceNum > 0'), `${file} 缺少連線價計算判斷`);
    assert(html.includes("badgeClass = 'badge-live'"), `${file} 缺少連線限定標籤判定`);
    assert(html.includes("badgeText = '✈️ 親飛連線'"), `${file} 缺少親飛連線文字設定`);
    assert(html.includes("activeParent.includes('親飛連線')"), `${file} 缺少親飛連線分類篩選邏輯`);
  });
});

test('product.html 商品詳情頁支援親飛連線專屬標籤與出貨說明 (隱藏現貨/預購)', () => {
  const html = fs.readFileSync('product.html', 'utf8');
  assert(html.includes("catElem.classList.add('tag-live')"), '缺少親飛連線標籤樣式');
  assert(html.includes("catElem.textContent = '✈️ 親飛連線'"), '缺少親飛連線標籤文字');
  assert(html.includes("shipBanner.style.display = 'none';"), '連線商品應依指示隱藏出貨說明橫幅');
  assert(html.includes('isLive && Number(currentProduct.livePrice) > 0'), '缺少連線特惠價計算連動');
  assert(!html.includes('⚡ 本商品為現貨庫存。'), '現貨出貨說明已依指示移除');
  assert(html.includes('📦 預購登記，下單後作業處理時間約7-14 個工作天，以實際到貨時間為主。'), '預購出貨說明已更新為最新精簡文案');
  assert(html.includes("if (isLive || mode === '現貨')"), '現貨與親飛連線均隱藏出貨說明橫幅');
});

// ----------------------------------------------------------------------
// 4. 測試機 (Test GAS) 線上 API 連通檢測
// ----------------------------------------------------------------------
function httpsGet(url) {
  return new Promise((resolve, reject) => {
    https.get(url, res => {
      if (res.statusCode >= 300 && res.statusCode < 400 && res.headers.location) {
        return httpsGet(res.headers.location).then(resolve).catch(reject);
      }
      let body = '';
      res.on('data', chunk => body += chunk);
      res.on('end', () => {
        try {
          const json = JSON.parse(body);
          resolve({ status: res.statusCode, data: json });
        } catch (e) {
          resolve({ status: res.statusCode, raw: body });
        }
      });
    }).on('error', reject);
  });
}

const TEST_GAS_EXEC_URL = 'https://script.google.com/macros/s/AKfycbyCiZe_hwPCPCCNA2-I81OR7pEwezhLW_sAH6R7FNdvucduQi9sr9lq6ZmjxKNKvuYC/exec';

(async () => {
  await asyncTest('測試機 GAS getProducts API 連通性與欄位結構檢測', async () => {
    const res = await httpsGet(`${TEST_GAS_EXEC_URL}?action=getProducts`);
    assert(res.data, '測試機未回傳有效 JSON 資料');
    assert(res.data.success === true, 'getProducts 回傳 success 不為 true: ' + JSON.stringify(res.data));
    const prods = Array.isArray(res.data.data) ? res.data.data : res.data.products;
    assert(Array.isArray(prods), 'products 或 data 應為陣列');
    console.log(`      ℹ️ 測試機線上商品數量: ${prods.length} 件`);
    if (prods.length > 0) {
      const sample = prods[0];
      assert(sample.hasOwnProperty('isLiveEvent'), '商品缺少 isLiveEvent 欄位');
      assert(sample.hasOwnProperty('livePrice'), '商品缺少 livePrice 欄位');
      assert(sample.hasOwnProperty('supplyMode'), '商品缺少 supplyMode 欄位');
      assert(sample.hasOwnProperty('categoryTags'), '商品缺少 categoryTags 欄位');
      console.log(`      ℹ️ 抽樣商品 [${sample.id}] ${sample.name}:`);
      console.log(`         • 出貨庫存: ${sample.supplyMode}`);
      console.log(`         • 分類標籤: ${JSON.stringify(sample.categoryTags)}`);
      console.log(`         • 親飛連線: ${sample.isLiveEvent ? '是' : '否'}`);
      console.log(`         • 連線價: ${sample.livePrice > 0 ? 'NT$ ' + sample.livePrice : '沿用原價'}`);
    }
  });

  await asyncTest('測試機 GAS 路由防呆與安全機制檢測', async () => {
    const res = await httpsGet(`${TEST_GAS_EXEC_URL}?action=invalidActionTest`);
    assert(res.data && res.data.success === false, '非法 action 應被攔截回傳 false');
  });

  console.log('\n==================================================================');
  console.log(`🏁 驗測執行完畢：共 ${totalCount} 項驗測，通過 ${passCount} 項，失敗 ${totalCount - passCount} 項`);
  console.log(`📊 通過率：${Math.round((passCount / totalCount) * 100)}%`);
  console.log('==================================================================\n');

  if (passCount !== totalCount) {
    process.exit(1);
  } else {
    process.exit(0);
  }
})();
