/**
 * 管理員安全通行碼 (ADMIN_API_KEY) 本機讀取工具
 * 通行碼不得寫死於程式碼（倉庫為公開狀態）。讀取順序：
 *   1. 環境變數 LINE_ORDER_ADMIN_KEY_TEST / LINE_ORDER_ADMIN_KEY_PROD
 *   2. 專案根目錄 .admin-keys.local.json（已列入 .gitignore）：{ "test": "...", "prod": "..." }
 */
const fs = require('fs');
const path = require('path');

function getAdminKey(env) {
  const envName = `LINE_ORDER_ADMIN_KEY_${String(env).toUpperCase()}`;
  if (process.env[envName]) return process.env[envName];
  const file = path.resolve(__dirname, '..', '..', '.admin-keys.local.json');
  if (fs.existsSync(file)) {
    const keys = JSON.parse(fs.readFileSync(file, 'utf8'));
    if (keys[env]) return keys[env];
  }
  console.error(`❌ 找不到 ${env} 環境的管理員通行碼：請設定環境變數 ${envName}，或建立 .admin-keys.local.json`);
  process.exit(1);
}

function getAdminUid() {
  if (process.env.LINE_ORDER_ADMIN_UID) return process.env.LINE_ORDER_ADMIN_UID;
  const file = path.resolve(__dirname, '..', '..', '.admin-keys.local.json');
  if (fs.existsSync(file)) {
    const keys = JSON.parse(fs.readFileSync(file, 'utf8'));
    if (keys.adminUid) return keys.adminUid;
  }
  console.error('❌ 找不到管理員 UID：請設定環境變數 LINE_ORDER_ADMIN_UID，或在 .admin-keys.local.json 填入 "adminUid"');
  process.exit(1);
}

module.exports = { getAdminKey, getAdminUid };
