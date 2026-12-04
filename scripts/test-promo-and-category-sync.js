/**
 * ==============================================================================
 * scripts/test-promo-and-category-sync.js
 * ==============================================================================
 * 驗測項目：
 * 1. 大廳商品卡「結單時間」移至圖片右下角 (card-deadline-bottom-right) 且零重疊佈局
 * 2. 「限時特價優惠 (Col 26/27)」與「結單搶購時間 (Col 15)」雙軌分離與到期自動恢復原價演算法
 * 3. 新增/編輯商品移除「預設供應模式標籤」污染
 * 4. 刪除分類後「🏷️ 全部商品品類」與前後端全鏈路級聯清理同步機制
 * 5. 全專案 HTML 內嵌 JS 語法零錯誤檢驗
 * ==============================================================================
 */

const fs = require('fs');
const assert = require('assert');

console.log('==================================================================');
console.log('🧪 開始執行【結單右下角防重疊、限時特價雙軌與分類級聯移除】自動化驗測');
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

const codeGs = fs.readFileSync('src/gas/Code.gs', 'utf8');
const indexHtml = fs.readFileSync('index.html', 'utf8');
const catalogHtml = fs.readFileSync('catalog.html', 'utf8');
const productHtml = fs.readFileSync('product.html', 'utf8');
const adminHtml = fs.readFileSync('admin-card-generator.html', 'utf8');

// 1. 全專案 HTML 內嵌 <script> V8 語法零報錯檢驗
test('全專案 HTML 檔案 (index, catalog, product, my-orders, admin) 內嵌 JS 語法 100% 通過 V8 檢驗', () => {
  ['index.html', 'catalog.html', 'product.html', 'my-orders.html', 'admin-card-generator.html'].forEach(file => {
    const html = fs.readFileSync(file, 'utf8');
    const regex = /<script(?![^>]*src=)[^>]*>([\s\S]*?)<\/script>/gi;
    let match;
    let blockIdx = 0;
    while ((match = regex.exec(html)) !== null) {
      blockIdx++;
      try {
        new Function(match[1]);
      } catch (syntaxErr) {
        throw new Error(`${file} 第 ${blockIdx} 個 <script> 區塊語法錯誤: ${syntaxErr.message}`);
      }
    }
  });
});

// 2. 大廳商品卡「結單時間」右下角定位與防重疊檢驗
test('index.html 與 catalog.html 商品卡「結單時間」移至圖片右下方且具備防溢出防重疊樣式', () => {
  [indexHtml, catalogHtml].forEach((html, i) => {
    const name = i === 0 ? 'index.html' : 'catalog.html';
    assert(html.includes('.card-deadline-bottom-right'), `${name} 缺少 .card-deadline-bottom-right 類別`);
    assert(html.includes('right: 8px;') && html.includes('bottom: 8px;'), `${name} 未設定右下角 right/bottom 定位`);
    assert(!html.includes('right: 8px; top: 8px; background: rgba(15,23,42,0.75)'), `${name} 仍殘留舊版右上角結單時間行內樣式`);
    assert(html.includes('max-width: calc(100% - 92px)'), `${name} 左上狀態膠囊缺少防碰撞寬度上限`);
  });
});

// 3. 後端 Col 26 (限時特惠價) 與 Col 27 (特價結束時間) 結構檢驗
test('後端 GAS 支援 27 欄自動拓寬與「限時特惠價 / 特價結束時間」表頭防呆及訂單到期回原價', () => {
  assert(codeGs.includes('sheet.getMaxColumns() < 27'), '缺少 27 欄自動拓寬檢查');
  assert(codeGs.includes("setValue('限時特惠價')"), '缺少第 26 欄限時特惠價表頭防呆');
  assert(codeGs.includes("setValue('特價結束時間')"), '缺少第 27 欄特價結束時間表頭防呆');
  assert(codeGs.includes('promoPrice: promoPrice'), 'getProductsList 未回傳 promoPrice');
  assert(codeGs.includes('promoEndTime: promoEndTime'), 'getProductsList 未回傳 promoEndTime');
  assert(codeGs.includes('if (isPromoActive)'), '03_OrderService.gs 缺少限時特價有效期間計價判斷');
});

// 4. 商品內頁買家端限時優惠倒數文案精準檢驗
test('product.html 限時優惠倒數橫幅精準符合指定文案「🔥 限時優惠至：... / 倒數 ...（到期恢復原價）」', () => {
  assert(productHtml.includes('id="promoBanner"'), '缺少 promoBanner 容器');
  assert(productHtml.includes('🔥 限時優惠至：${slashDateStr}'), '缺少「🔥 限時優惠至：」指定標題格式');
  assert(productHtml.includes('（到期恢復原價）'), '缺少「（到期恢復原價）」指定尾綴文案');
  assert(productHtml.includes('renderProductUI()'), '到期後缺少自動重繪恢復原價機制');
});

// 5. 移除次分類彈窗「預設供應模式標籤」檢驗
test('admin-card-generator.html 次分類彈窗與批次分類已徹底移除「預設供應模式標籤」污染', () => {
  assert(!adminHtml.includes('🌟 預設供應模式標籤'), '次分類彈窗仍殘留「🌟 預設供應模式標籤」');
  assert(!adminHtml.includes("const chips = ['預購', '現貨', '親飛連線', '每週採購'];"), '批次分類仍硬編碼供應模式標籤');
});

// 6. 刪除與改名分類後「🏷️ 全部商品品類」及既有商品分類 100% 同步檢驗 (且分類管理隱藏系統內建列)
test('admin-card-generator.html 分類管理隱藏系統內建列，且前後端具備刪除移除與改名同步 (renameMap) 機制', () => {
  assert(!adminHtml.includes('🔖 其他自訂標籤'), 'populateManageCategoryOptions 仍殘留孤兒標籤復活群組');
  assert(!adminHtml.includes('>系統內建</span>'), 'renderParentTreeList 仍顯示鎖死的「系統內建」🌟 全部商品列');
  assert(adminHtml.includes('function cascadeCleanLocalProductTags(renameMap = null)'), '缺少支援改名替換的前端 cascadeCleanLocalProductTags 函式');
  assert(adminHtml.includes('recordTempCategoryRename'), '缺少母類/次類改名追蹤 recordTempCategoryRename');
  assert(codeGs.includes('validCategoryTagsSet'), '後端 getProductsList 缺少讀取時即時對照分類字典過濾歷史廢棄標籤');
  assert(codeGs.includes('hasRenameMap'), '後端 handleSaveCategoryTree 缺少分類改名替換 (renameMap) 同步機制');
});

// 7. 演算法模擬驗測：特價時間到期恢復原價 vs 結單時間到期鎖單
test('演算法模擬：限時特價到期後自動恢復原價且不鎖單；結單時間到期後精準鎖單', () => {
  const calcState = (prod, nowDate) => {
    const isExpired = prod.deadline ? (nowDate > new Date(prod.deadline.replace(/-/g, '/'))) : false;
    let effPrice = prod.price;
    const isPromo = prod.promoPrice > 0 && (!prod.promoEndTime || nowDate <= new Date(prod.promoEndTime.replace(/-/g, '/')));
    if (isPromo) effPrice = prod.promoPrice;
    return { isExpired, isPromo, effPrice };
  };

  const sampleProd = {
    price: 980,
    promoPrice: 880,
    promoEndTime: '2026/12/05 23:59',
    deadline: '2026/12/10 23:59'
  };

  // 情境 A: 12/03 (特價期間內、未結單) -> NT$ 880, 可購買
  const s1 = calcState(sampleProd, new Date('2026/12/03 12:00'));
  assert.strictEqual(s1.effPrice, 880, '特價期間應為 880 元');
  assert.strictEqual(s1.isPromo, true);
  assert.strictEqual(s1.isExpired, false, '特價期間應正常開放下單');

  // 情境 B: 12/06 (特價已過期、尚未結單) -> 自動恢復原價 NT$ 980, 仍可正常購買！
  const s2 = calcState(sampleProd, new Date('2026/12/06 12:00'));
  assert.strictEqual(s2.effPrice, 980, '特價到期後應自動恢復原價 980 元');
  assert.strictEqual(s2.isPromo, false);
  assert.strictEqual(s2.isExpired, false, '特價到期後不應鎖單，仍可繼續下單');

  // 情境 C: 12/11 (超過結單時間) -> 正式截止鎖單
  const s3 = calcState(sampleProd, new Date('2026/12/11 00:01'));
  assert.strictEqual(s3.isExpired, true, '超過結單時間應停止收單');
});

console.log('\n==================================================================');
console.log(`📊 驗測成果成績單: 共 ${totalCount} 項檢驗，通過 ${passCount} 項，失敗 ${totalCount - passCount} 項`);
console.log(`🎯 通過率: ${((passCount / totalCount) * 100).toFixed(1)}%`);
console.log('==================================================================\n');

if (passCount !== totalCount) {
  process.exit(1);
}
