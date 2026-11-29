/**
 * ==============================================================================
 * scripts/test-category-parity.js
 * ==============================================================================
 * 分類儲存完整性、前端快取鏡像與雙向篩選自動化驗測腳本
 * ==============================================================================
 */

const fs = require('fs');
const assert = require('assert');

console.log('==================================================================');
console.log('🧪 開始執行【分類儲存完整性、快取鏡像與買家大廳篩選】自動化驗測');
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

// 1. 檢驗 Code.gs 語法與第 23 欄防呆
test('Code.gs 模組完整性與 V8 語法檢驗', () => {
  const code = fs.readFileSync('src/gas/Code.gs', 'utf8');
  assert(code.length > 200000, 'Code.gs 檔案大小應大於 200KB');
  new Function(code); // V8 語法檢測
});

test('後端 handleSaveProduct 與 handleUpdateProduct 具備 23~25 欄自動拓寬防呆', () => {
  const code = fs.readFileSync('src/gas/Code.gs', 'utf8');
  assert(code.includes('sheet.getMaxColumns() < 25') || code.includes('sheet.getMaxColumns() < 23'), '未包含第 23~25 欄自動拓寬檢查');
  assert(code.includes("sheet.getRange(1, 23).setValue('分類')"), '未包含第 23 欄自動填寫「分類」表頭防呆');
});

test('後端 handleSaveProduct 回傳 product 包含 categoryTags', () => {
  const code = fs.readFileSync('src/gas/Code.gs', 'utf8');
  assert(code.includes('categoryTags: Array.isArray(data.categoryTags)') || code.includes('categoryTags: tagsToStore ?'), 'handleSaveProduct 回傳物件缺少 categoryTags');
});

// 2. 檢驗 admin-card-generator.html 本地快取鏡像
test('admin-card-generator.html 在 submitEditProduct 中完整回寫 categoryTags', () => {
  const adminHtml = fs.readFileSync('admin-card-generator.html', 'utf8');
  assert(adminHtml.includes('categoryTags: Array.isArray(editSelectedTags) ? [...editSelectedTags] : []'), 'submitEditProduct 未回寫 categoryTags 至 manageAllProducts');
});

test('admin-card-generator.html 在 submitProduct 中完整回寫 categoryTags 並同步 manageAllProducts', () => {
  const adminHtml = fs.readFileSync('admin-card-generator.html', 'utf8');
  assert(adminHtml.includes('categoryTags: Array.isArray(createSelectedTags) ? [...createSelectedTags] : []'), 'submitProduct 未回寫 categoryTags 至 newProdItem');
  assert(adminHtml.includes('manageAllProducts.unshift(newProdItem)'), 'submitProduct 未將新商品推入 manageAllProducts');
});

test('admin-card-generator.html 批次修改分類視窗 100% 整合品類抽屜選擇元件與回寫', () => {
  const adminHtml = fs.readFileSync('admin-card-generator.html', 'utf8');
  assert(adminHtml.includes("openCategoryModal('batch')"), '缺少 openCategoryModal batch 調用');
  assert(adminHtml.includes('custBatchSelectedTagsList'), '缺少 custBatchSelectedTagsList 標籤容器');
  assert(adminHtml.includes('batchSelectedTags'), '缺少 batchSelectedTags 全域變數定義');
  assert(adminHtml.includes("modalTargetScope === 'batch'"), 'applyCategoryModal 缺少 batch 支援');
  assert(adminHtml.includes('renderBatchSelectedTagsDisplay'), '缺少 renderBatchSelectedTagsDisplay 函式');
});

// 3. 檢驗 index.html 與 catalog.html 篩選演算法
test('index.html 與 catalog.html 雙端分類篩選支援 Emoji 純化雙向比對', () => {
  ['index.html', 'catalog.html'].forEach(file => {
    const html = fs.readFileSync(file, 'utf8');
    assert(html.includes("activeParent.replace(/[^一-龥a-zA-Z0-9]/g, '')"), `${file} 缺少 Emoji 純化處理`);
    assert(html.includes('cleanT === cleanParent || cleanParent.includes(cleanT) || cleanT.includes(cleanParent)'), `${file} 缺少雙向包含容錯`);
  });
});

// 4. 演算法單元驗測 (模擬 Image 1, 2, 3 的實際場景)
test('演算法模擬：母分類「🏷️ 日本」可 100% 精準命中掛載標籤「日本, 韓國」之商品', () => {
  const activeParent = '🏷️ 日本';
  const activeSub = '全部';
  const categoryData = [
    { id: 'cat_all', name: '🌟 全部商品', subs: ['全部商品', '✈️ 親飛連線', '⚡ 現貨', '📦 預購'] },
    { id: 'cat_1', name: '🏷️ 日本', subs: ['全部'] },
    { id: 'cat_2', name: '🏷️ 韓國', subs: ['全部'] }
  ];

  // 模擬商品 #J2611260001 (如 Image 1 所示)
  const product = {
    id: 'J2611260001',
    name: 'AAA',
    category: '📦 預購',
    supplyMode: '📦 預購',
    categoryTags: ['日本', '韓國']
  };

  const pTags = product.categoryTags;
  const pSupply = product.supplyMode;

  const cleanParent = activeParent.replace(/[^一-龥a-zA-Z0-9]/g, ''); // "日本"
  const parentObj = categoryData.find(c => {
    const cleanCName = c.name.replace(/[^一-龥a-zA-Z0-9]/g, '');
    return cleanCName === cleanParent || c.name === activeParent;
  });

  const matchParent = (parentObj && (
    pTags.some(t => {
      const cleanT = t.replace(/[^一-龥a-zA-Z0-9]/g, '');
      const inSubs = parentObj.subs && parentObj.subs.some(s => {
        const cleanS = s.replace(/[^一-龥a-zA-Z0-9]/g, '');
        return cleanS === cleanT || cleanS.includes(cleanT) || cleanT.includes(cleanS);
      });
      return inSubs || cleanT === cleanParent || cleanParent.includes(cleanT) || cleanT.includes(cleanParent);
    }) ||
    (pSupply && (cleanParent.includes(pSupply) || pSupply.includes(cleanParent)))
  )) || pTags.some(t => {
    const cleanT = t.replace(/[^一-龥a-zA-Z0-9]/g, '');
    return cleanT === cleanParent || cleanParent.includes(cleanT) || cleanT.includes(cleanParent);
  });

  let isMatch = false;
  if (activeSub === '全部' || activeSub === '全部商品') {
    isMatch = matchParent || pSupply.includes(cleanParent);
  }

  assert.strictEqual(isMatch, true, '商品應該成功命中「🏷️ 日本」母分類！');
});

console.log('\n==================================================================');
console.log(`📊 驗測成果成績單: 共 ${totalCount} 項檢驗，通過 ${passCount} 項，失敗 ${totalCount - passCount} 項`);
console.log(`🎯 通過率: ${((passCount / totalCount) * 100).toFixed(1)}%`);
console.log('==================================================================\n');

if (passCount === totalCount) {
  process.exit(0);
} else {
  process.exit(1);
}
