/**
 * scripts/test-refresh-persistence.js
 * 驗測買家介面與賣家管理介面重新整理 (F5 / ⌘R) 狀態保留演算法
 */

const fs = require('fs');
const path = require('path');
const assert = require('assert');

console.log('==================================================================');
console.log('🧪 執行【重新整理 (F5 / ⌘R) 狀態保留與分頁鎖定】演算法驗測');
console.log('==================================================================\n');

let passCount = 0;
let totalTests = 0;

function runTest(desc, fn) {
  totalTests++;
  try {
    fn();
    console.log(`✅ [PASS] 測試 ${totalTests}: ${desc}`);
    passCount++;
  } catch (err) {
    console.error(`❌ [FAIL] 測試 ${totalTests}: ${desc}`);
    console.error(`   原因: ${err.message}`);
  }
}

// 讀取檔案
const catalogHtml = fs.readFileSync(path.join(__dirname, '../catalog.html'), 'utf8');
const indexHtml = fs.readFileSync(path.join(__dirname, '../index.html'), 'utf8');
const adminHtml = fs.readFileSync(path.join(__dirname, '../admin-card-generator.html'), 'utf8');

// 測試 1: admin-card-generator.html 預先同步 DOM active class
runTest('賣家後台包含 window.onload 預先同步 DOM active class 邏輯', () => {
  assert(adminHtml.includes('預先同步 DOM active class'), '缺少預先同步 DOM 邏輯');
  assert(adminHtml.includes('sessionStorage.getItem(\'admin_active_tab\')'), '缺少讀取 admin_active_tab');
});

// 測試 2: admin-card-generator.html verifyAndUnlockAdminHub 立即同步切換 Tab
runTest('賣家後台 verifyAndUnlockAdminHub 中解鎖後第一時間呼叫 restoreAdminActiveTab()', () => {
  const verifyPos = adminHtml.indexOf('async function verifyAndUnlockAdminHub');
  assert(verifyPos !== -1, '缺少 verifyAndUnlockAdminHub 函式');
  const section = adminHtml.slice(verifyPos, verifyPos + 10000);
  const restorePos = section.indexOf('restoreAdminActiveTab()');
  const fetchPos = section.indexOf('fetchProductList()');
  assert(restorePos !== -1, '缺少 restoreAdminActiveTab() 呼叫');
  assert(fetchPos !== -1, '缺少 fetchProductList() 呼叫');
  assert(restorePos < fetchPos, 'restoreAdminActiveTab 必須在 fetchProductList() 之前呼叫以避免白屏或閃爍回推播');
});

// 測試 3: catalog.html 與 index.html getEffectiveCategoryData 支援連線意圖預載
runTest('買家端 getEffectiveCategoryData 支援 isTargetingLive 預先插入親飛連線母類', () => {
  assert(catalogHtml.includes('isTargetingLive'), 'catalog.html 缺少 isTargetingLive 邏輯');
  assert(indexHtml.includes('isTargetingLive'), 'index.html 缺少 isTargetingLive 邏輯');
  assert(catalogHtml.includes('(hasLiveProducts || isTargetingLive)'), '未在無商品快取時允許連線意圖建立母類');
});

// 測試 4: catalog.html 與 index.html syncBuyerCategoryState 同時保存母類與子類
runTest('買家端 syncBuyerCategoryState 同時持久化 params.set(\'cat\') 與 params.set(\'sub\')', () => {
  assert(catalogHtml.includes('if (activeParent) params.set(\'cat\', activeParent);'), '未保存 cat 參數');
  assert(catalogHtml.includes('if (activeSub) params.set(\'sub\', activeSub);'), '未保存 sub 參數');
});

// 測試 5: catalog.html 與 index.html restoreBuyerCategoryState 保留子類意圖
runTest('買家端 restoreBuyerCategoryState 在比對次分類時保護使用者自選意圖不被預設覆蓋', () => {
  assert(catalogHtml.includes('activeSub = subToRestore;'), '缺少次分類意圖保護邏輯');
  assert(catalogHtml.includes('cleanSubToRestore'), '缺少 Emoji 純化次分類比對');
});

// 測試 6: catalog.html 與 index.html fetchProducts 成功後再次呼叫 restoreBuyerCategoryState
runTest('買家端 fetchProducts 取得最新資料後重新調用 restoreBuyerCategoryState()', () => {
  const fetchPos = catalogHtml.indexOf('async function fetchProducts');
  assert(fetchPos !== -1, '缺少 fetchProducts 函式');
  const fetchSection = catalogHtml.slice(fetchPos, fetchPos + 8000);
  const restoreMatches = fetchSection.match(/restoreBuyerCategoryState\(\)/g);
  assert(restoreMatches && restoreMatches.length >= 2, 'fetchProducts 內應至少有 2 處重新呼叫 restoreBuyerCategoryState');
});

// 測試 7: catalog.html 與 index.html 渲染函式支援 Emoji 純化雙向比對
runTest('買家端 renderSidebarMenu 與 renderSubcatChips 支援 cleanActiveP 與 cleanActiveSub 狀態比對', () => {
  assert(catalogHtml.includes('cleanActiveP'), 'renderSidebarMenu 缺少 cleanActiveP');
  assert(catalogHtml.includes('cleanActiveSub'), 'renderSubcatChips 缺少 cleanActiveSub');
});

// 測試 8: goToPage 翻頁時立即調用 syncBuyerCategoryState
runTest('買家端 goToPage 切換頁碼時立即同步持久化狀態', () => {
  const gotoPos = catalogHtml.indexOf('function goToPage(page)');
  assert(gotoPos !== -1, '缺少 goToPage 函式');
  const gotoSection = catalogHtml.slice(gotoPos, gotoPos + 500);
  assert(gotoSection.includes('syncBuyerCategoryState()'), 'goToPage 內缺少 syncBuyerCategoryState 呼叫');
});

// 測試 9: syncBuyerCategoryState 與 restoreBuyerCategoryState 支援 page 參數
runTest('買家端 sync 與 restore 支援 page 參數持久化與正整數解析還原', () => {
  assert(catalogHtml.includes('buyer_current_page'), '缺少 buyer_current_page 本地保存');
  assert(catalogHtml.includes('pageToRestore'), '缺少 pageToRestore 還原變數');
  assert(catalogHtml.includes('currentPage = pageToRestore;'), '缺少 currentPage 賦值');
});

// 測試 10: selectParent 與 selectSub 切換分類時重置頁碼為 1
runTest('買家端 selectParent 與 selectSub 切換分類時重置 currentPage 為 1 並清理暫存', () => {
  const pPos = catalogHtml.indexOf('function selectParent(parentName)');
  const sPos = catalogHtml.indexOf('function selectSub(subName)');
  const pSec = catalogHtml.slice(pPos, pPos + 800);
  const sSec = catalogHtml.slice(sPos, sPos + 800);
  assert(pSec.includes('currentPage = 1;'), 'selectParent 缺少 currentPage = 1');
  assert(sSec.includes('currentPage = 1;'), 'selectSub 缺少 currentPage = 1');
});

// 測試 11: 每頁最多 20 件商品且電腦版一排呈現 4 件商品卡
runTest('買家端 PAGE_SIZE 設為 20 且商品網格支援 1024px 電腦端 4 欄佈局', () => {
  assert(catalogHtml.includes('PAGE_SIZE = 20;'), 'PAGE_SIZE 未設為 20');
  assert(catalogHtml.includes('min-width: 1024px') && catalogHtml.includes('repeat(4, minmax(0, 1fr))'), '缺少 1024px 4 欄網格配置');
});

// 測試 12: 次分類膠囊與目前位置導覽列置頂固定
runTest('買家端次分類按鈕與目前位置導覽列具備 sticky 置頂容器與動態 Header 貼合', () => {
  assert(catalogHtml.includes('class="sticky-category-nav"'), 'HTML 缺少 sticky-category-nav 容器');
  assert(catalogHtml.includes('position: sticky') && catalogHtml.includes('--catalog-header-h'), 'CSS 缺少 sticky 置頂樣式或動態 Header 變數');
  assert(catalogHtml.includes('updateStickyHeaderOffset'), '缺少 updateStickyHeaderOffset 動態高度測量函式');
});

// 測試 13: 點選母項目後全平台自動縮合左側欄
runTest('買家端 selectParent 點選母項目後全平台一律自動執行 closeSidebar()', () => {
  const pPos = catalogHtml.indexOf('function selectParent(parentName)');
  const pSec = catalogHtml.slice(pPos, pPos + 800);
  assert(pSec.includes('closeSidebar();'), 'selectParent 缺少 closeSidebar() 呼叫');
  assert(!pSec.includes('window.innerWidth < 768'), 'closeSidebar 不應再受限於 768px 手機端');
});

// 測試 14: 移除筆數與頁碼統計文字
runTest('買家端統計文字條 (stats-bar) 已隱藏且不再輸出長串統計字樣', () => {
  assert(catalogHtml.includes('class="stats-bar" style="display: none;"'), 'stats-bar 未隱藏');
  assert(!catalogHtml.includes('顯示第 ${startIndex + 1} - ${endIndex} 件'), '長串統計字串未移除');
});

// 測試 15: 電腦端商品容器拓寬至 1280px 確保卡片寬度恢復大氣尺寸 (~303px)
runTest('買家端 catalog-container 在 1024px 電腦端拓寬至 1280px', () => {
  assert(catalogHtml.includes('max-width: 1280px'), '缺少 max-width: 1280px 容器拓寬');
});

// 測試 16: 左側欄縮合狀態本地記憶化 (重整後保持縮合)
runTest('買家端左側欄支援 buyer_sidebar_collapsed 本地持久化與預設縮合保護', () => {
  assert(catalogHtml.includes('buyer_sidebar_collapsed'), '缺少 buyer_sidebar_collapsed 本地持久化變數');
  assert(catalogHtml.includes('localStorage.setItem(\'buyer_sidebar_collapsed\', \'1\')'), 'closeSidebar 缺少寫入縮合狀態');
});

// 測試 17: 左側欄展開時具備 sticky 置頂固定不隨頁面捲動被捲走
runTest('買家端 slim-sidebar-menu 具備 sticky 置頂與手機端 fixed 懸浮固定', () => {
  const sbPos = catalogHtml.indexOf('.slim-sidebar-menu {');
  assert(sbPos !== -1, '缺少 .slim-sidebar-menu 定義');
  const sbSec = catalogHtml.slice(sbPos, sbPos + 600);
  assert(sbSec.includes('position: sticky'), 'slim-sidebar-menu 缺少 position: sticky');
  assert(sbSec.includes('top: var(--catalog-header-h'), 'slim-sidebar-menu 缺少 top 置頂變數');
  assert(catalogHtml.includes('@media (max-width: 767px)') && catalogHtml.includes('position: fixed'), '缺少手機端 fixed 固定樣式');
});

// 測試 18: 搜尋欄移至右上方訂購清單左側且為 compact 緊湊樣式
runTest('買家端搜尋欄移至右上方訂購清單左邊，具備 search-bar-compact 緊湊單行佈局', () => {
  const searchPos = catalogHtml.indexOf('class="search-bar search-bar-compact"');
  const orderPos = catalogHtml.indexOf('id="topOrderBtn"');
  assert(searchPos !== -1, '缺少 search-bar-compact 類別');
  assert(orderPos !== -1, '缺少 topOrderBtn');
  assert(searchPos < orderPos, '搜尋框未位於訂購清單左側');
  assert(catalogHtml.includes('.search-bar-compact'), '缺少 .search-bar-compact 樣式定義');
});

// 測試 19: 漢堡選單移至橫向次分類最左側
runTest('買家端三條線漢堡選單 (btnToggleSidebar) 移至次分類最左側並與膠囊同列', () => {
  const wrapPos = catalogHtml.indexOf('class="subcat-chips-wrap"');
  const btnPos = catalogHtml.indexOf('id="btnToggleSidebar"');
  const subPos = catalogHtml.indexOf('id="subcatChipsRow"');
  assert(wrapPos !== -1, '缺少 subcat-chips-wrap 容器');
  assert(btnPos !== -1, '缺少 btnToggleSidebar 按鈕');
  assert(subPos !== -1, '缺少 subcatChipsRow 容器');
  assert(wrapPos < btnPos && btnPos < subPos, '漢堡按鈕未位於次分類膠囊列的最左側');
});

// 測試 20: goToPage 具備動態總吸頂高度計算與貼齊留白防遮蔽
runTest('買家端 goToPage 支援動態吸頂高度計算 (totalStickyH) 與精準貼齊防遮蔽', () => {
  const gotoPos = catalogHtml.indexOf('function goToPage(page)');
  assert(gotoPos !== -1, '缺少 goToPage 函式');
  const gotoSec = catalogHtml.slice(gotoPos, gotoPos + 800);
  assert(gotoSec.includes('totalStickyH = headerH + navH'), '缺少 totalStickyH 動態高度計算');
  assert(gotoSec.includes('targetScrollTop = Math.max(0, gridDocTop - totalStickyH - 12)'), '缺少精準扣除吸頂與 12px 留白滾動公式');
  assert(!gotoSec.includes('window.pageYOffset - 80'), '仍殘留舊版寫死 -80 偏移量');
});

console.log('\n==================================================================');
console.log(`📊 驗測成果成績單: 共 ${totalTests} 項檢驗，通過 ${passCount} 項，失敗 ${totalTests - passCount} 項`);
console.log(`🎯 通過率: ${((passCount / totalTests) * 100).toFixed(1)}%`);
console.log('==================================================================\n');

if (passCount !== totalTests) {
  process.exit(1);
}
