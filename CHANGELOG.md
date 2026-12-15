# 📝 Project LINE Order 版本變更日誌 (Changelog)

本檔案記錄《Project LINE Order》電商管理系統所有發布版本之重要功能更新、修復與架構變更。
本專案嚴格遵守語意化版本控制（Semantic Versioning）與【四階段人工授權閘門】發布規範。

---

## [v3.2.1] - 2026-12-15

### 📌 部署端點對照表 (Deployment Manifest)
| 部署環境 | 項目名稱 | 版本標記 / 雜湊值 | 說明 |
| :--- | :--- | :--- | :--- |
| **正式機 GAS** | Google Apps Script Web App | **Version @67** (`AKfycbzz5Upj-2ho-n6kdWqffD3a0B6xNki6FYjwrQP7RVDP9d41PALA-6JVZeeC1CnJn7ZG`) | 全站資安加固、結帳中斷復原與配額保護 |
| **正式機前端** | GitHub Pages (`origin/main`) | **Commits `ecbbccd` / `2474fa8` / `ec245ed`** (`v=20261215_v2`) | 買家靜默 OAuth 中繼、商品推播防閃爍與路由互斥修正 |
| **測試機 GAS** | Google Apps Script Web App | **Version @61** (`AKfycbyJF307P3fB6IiBEXstoIT0rB8up4XaL5QkiQJZtK85dIcWTlZjYpfvO7z-SZyD4Bo`) | 測試驗證環境 |

---

### 🔐 安全加固、交易復原與推播體驗修復 (Security, Recovery & Routing Fixed)
- **全站資安加固與敏感預設值清除（v3.2 ~ `ecbbccd`）**：
  - [06_SystemAdminService.gs](file:///Users/wen/projects/Project%20LINE%20Order/src/gas/modules/06_SystemAdminService.gs)：移除硬編碼銀行帳號、戶名與行動支付預設值，全面改由《系統設定》讀取；`getPublicSystemSettings()` 改採嚴格白名單欄位輸出，收款帳號僅於驗證管理員後回傳；`handleRecordPageView()` 強制驗證 LINE `idToken`、加入試算表公式注入防護與 `CacheLock` 忙碌保護（`lockContended` 不再假回成功）。
  - [00_Config.gs](file:///Users/wen/projects/Project%20LINE%20Order/src/gas/modules/00_Config.gs) & [01_Router.gs](file:///Users/wen/projects/Project%20LINE%20Order/src/gas/modules/01_Router.gs)：`checkIsAdmin()` 強制結合 LINE `idToken` 與 PIN 雙重驗證並加入 `CacheService` 連續失敗鎖定；移除 `doGet` URL Query 傳遞管理員 Token 路徑；正式網域全面阻擋 `?env=test`（含 `liff.state` 包裝）。
- **結帳中斷交易復原與 Script Properties 配額防護（[03_OrderService.gs](file:///Users/wen/projects/Project%20LINE%20Order/src/gas/modules/03_OrderService.gs)）**：
  - 建立 `CO_PENDING_` 分片交易快照、`CO_PENDING_WFP_` / `CO_PENDING_WFR_` 獨立不可變寫入旗標與綁定 `checkoutId` 的 `CO_PENDING_L5_` 紀錄，搭配等長 `{ __chunked: true, __del: 0/1, count }` 原地停用標記。
  - 若賣家於買家斷線重試期間將缺貨商品改為「採購成功」，`reconcilePendingCheckoutTx_` 與 `batchIndices` 檢查皆完整保留賣家最新採購狀態。
- **商品推播新客防閃爍與 LINE OAuth 買家中繼（`2474fa8` / `ec245ed`）**：
  - [index.html](file:///Users/wen/projects/Project%20LINE%20Order/index.html) & [catalog.html](file:///Users/wen/projects/Project%20LINE%20Order/catalog.html)：新增 `IS_SILENT_BUYER_RELAY`，遇到 `code` + `state`、`liffClientId` 或 `liff_buyer_return_url` 時先留在 Endpoint 完成 `liff.init()` 換證再導回目標頁；確保管理員與買家靜默中繼分支互斥，核心情境 B 排除商品推播路由，並於導回時保留 `?state=shipped` 等訂單預覽參數。
  - [product.html](file:///Users/wen/projects/Project%20LINE%20Order/product.html)：VIP 建檔必須等後端 `registerCustomer` 回傳 `success === true` 才寫入本地快取並解鎖；線上未完成 `initLiff()` 前延後顯示 `#vipGateOverlay` 消除閃爍，全頁 `liff.login()` 統一經由 `redirectToBuyerLiffLogin()` 走 Endpoint 中繼並具 15 秒 / 2 次防死循環熔斷。
  - [my-orders.html](file:///Users/wen/projects/Project%20LINE%20Order/my-orders.html)：外部重新登入同步走 Endpoint 中繼與 Loop Breaker，並保留 `state=shipped` 預覽參數。

### 🛡️ 驗測紀錄 (Safeguards)
- `node scripts/build-gas.js`：7 個模組、79 個函式、7,121 行代碼（315.8 KB），100% 通過 V8 語法檢測；5 份 HTML 內嵌腳本 `vm.Script` 語法檢測與 `src/frontend/*` 鏡像 `cmp -s` 比對全數通過。
- 測試機 `@61`：[test-customer-source.js](file:///Users/wen/projects/Project%20LINE%20Order/scripts/test-customer-source.js) **23 / 23 PASS**；`getProducts` / `getSettings` / `recordPageView` PASS。
- 正式機 `@67`：[test-prod-smoke.js](file:///Users/wen/projects/Project%20LINE%20Order/scripts/test-prod-smoke.js) **11 / 16 PASS**（公開商品/設定讀取、進站日誌與匿名 `checkCustomer` 阻擋全數通過；5 項需 LINE `idToken` 之憑證檢查於無 Token CLI 下依資安規範拒絕）；GitHub Pages 5 頁均已確認生效 `APP_VER = '20261215_v2'`。

---

## [v2.5.4] - 2026-12-13

### 📌 部署端點對照表 (Deployment Manifest)
| 部署環境 | 項目名稱 | 版本標記 / 雜湊值 | 說明 |
| :--- | :--- | :--- | :--- |
| **正式機 GAS** | Google Apps Script Web App | **Version @65** (`AKfycbzz5Upj-2ho-n6kdWqffD3a0B6xNki6FYjwrQP7RVDP9d41PALA-6JVZeeC1CnJn7ZG`) | 安全強化、Drive 環境隔離與圖片單檔 ACL 讀回驗證 |
| **測試機 GAS** | Google Apps Script Web App | **Version @58** (`AKfycbyJF307P3fB6IiBEXstoIT0rB8up4XaL5QkiQJZtK85dIcWTlZjYpfvO7z-SZyD4Bo`) | 單張 PNG 上傳、ACL 讀回與匿名 GET 驗收通過 |
| **核心修復清單** | Git Commits | **`432ced1` / `92dc868` / `a79bc57`** | 訂單/圖片安全、Drive 隔離、單檔 ACL 讀回驗證 |

---

### 🔐 安全強化與修正 (Security Fixed & Drive ACL Safeguards)
- **訂單與圖片上傳核心安全強化（`432ced1`）**：
  - 補齊訂單數量合法性驗證、`checkoutOrders` `LockService` 併發鎖與冪等保護。
  - 補齊圖片上傳 Magic Bytes 檢驗、檔案大小與張數限制，並收斂管理員設定與錯誤訊息回傳。
- **Drive 測試／正式環境嚴格隔離（`92dc868`）**：
  - 建立 Script ID 環境白名單、`APP_ENV` 一致性驗證與 `resolveUploadDriveFolder()` Fail-Closed 機制，徹底阻斷測試分支誤寫入或搜尋正式圖片資料夾。
- **單張圖片公開檢視權限與 ACL 讀回驗證（`a79bc57`）**：
  - [02_ProductService.gs](file:///Users/wen/projects/Project%20LINE%20Order/src/gas/modules/02_ProductService.gs) `handleUploadImages()` 於 `folder.createFile(blob)` 後僅對單張圖片設定 `file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW)`，並立即讀回 `getSharingAccess()` 與 `getSharingPermission()`，任一不符即 Fail-Closed 中止且不回傳部分 URL；父資料夾維持受限制。
- **正式環境既有商品圖片單檔權限修復完成**：
  - 在正式父資料夾「商品圖」（`1dqoqS4VJK7Fn56-L-mM5Afwyb6dvTQMB`）維持 `user/owner` 受限制的前提下，完成全量歷史商品圖片單檔權限修復與匿名 HTTP GET 驗收：**現存 781 / 782 張 100% 恢復匿名讀取**（僅 `J2610050011` 之 `1Gi6AKGgP3o475VFMauPS_JbnjtPAVRZ7` 為 Drive 端 `HTTP 404` 缺檔，已記錄於待辦維護）。
  - 一次性批次修復模組已依方案 A 移出正式版控，確保不將正式資料夾 ID 與 781 筆圖片 ID 寫入公開原始碼。

### 🛡️ 驗測紀錄 (Safeguards)
- `node scripts/build-gas.js`：7 個模組、68 個函式、5,908 行代碼，100% 通過 V8 語法檢測。
- 測試機 `@58` 與正式機 `@65`：單張 PNG 上傳與匿名 HTTP GET 驗收通過。
- 全量 782 筆既有正式商品圖片匿名 GET 複驗：`781 / 782 PASS`（`1` 筆 Drive `404` 缺檔）。
- `codex review --uncommitted` 最終複審通過（零 P1 / P2 / P3）。
- 資料庫實體結構無變更。

---

## [v2.5.3] - 2026-12-09

### 📌 部署端點對照表 (Deployment Manifest)
| 部署環境 | 項目名稱 | 版本標記 / 雜湊值 | 說明 |
| :--- | :--- | :--- | :--- |
| **正式機 GAS** | Google Apps Script Web App | **Version @64** (`AKfycbzz5Upj-2ho-n6kdWqffD3a0B6xNki6FYjwrQP7RVDP9d41PALA-6JVZeeC1CnJn7ZG`) | 線上生產營運環境 |
| **正式機前端** | GitHub Pages (`origin/main`) | **Commit `35bccc2`** | 寫入端點驗證、站點 0 XSS 與 CSP/SRI 強化 |
| **測試機 GAS** | Google Apps Script Web App | **Version @53** (`AKfycbyJF307P3fB6IiBEXstoIT0rB8up4XaL5QkiQJZtK85dIcWTlZjYpfvO7z-SZyD4Bo`) | 測試驗證環境 |
| **線上巡檢** | 正式機煙霧測試 + 寫入端點資安實測 | **17 / 17 PASS + 寫入端點 10 / 10 PASS** | 100% 生產就緒 |

---

### 🔐 安全強化與修正 (Security Fixed)
- **買家寫入型 API 全鏈路 `idToken` 身分驗證閉環**：
  - [01_Router.gs](file:///Users/wen/projects/Project%20LINE%20Order/src/gas/modules/01_Router.gs) 針對 `createOrder`、`registerCustomer`、`checkoutOrders`、`confirmReceived`、`reportPayment` 5 個買家寫入端點全面先執行 `resolveAuthorizedUserId()`，並以驗證後之真實 LINE `sub` 強制覆寫 `writeData.userId`，徹底阻斷冒名下單、竄改歸戶、冒名結帳、假末五碼與惡意確認收貨。
  - 逾時 `idToken` 統一回傳 `authExpired: true`；[index.html](file:///Users/wen/projects/Project%20LINE%20Order/index.html)、[product.html](file:///Users/wen/projects/Project%20LINE%20Order/product.html)、[my-orders.html](file:///Users/wen/projects/Project%20LINE%20Order/my-orders.html) 均已支援無感導向 `liff.login()` 刷新身分。
- **補齊 `my-orders.html` 匯款回報失敗防呆**：
  - 修復 `reportPayment` 與 `confirmReceived` / `checkoutOrders` 未嚴格檢查 `json.success === true` 即顯示成功的問題，失敗或斷線時改為明確提示重試並保留表單。
- **補齊管理後台第 0 站 Stored XSS**：
  - [admin-card-generator.html](file:///Users/wen/projects/Project%20LINE%20Order/admin-card-generator.html) `renderStation0Procure()` 中 `b.orderId`、`b.name`、`b.phone` 全數套用 `escapeHtml()`；並為 `syncParcelStatusToGAS` 備援 `confirmReceived` 補上管理員雙重憑證。
- **縱深防禦全面補齊 (SRI / `rel="noopener noreferrer"` / CSP)**：
  - 為 `xlsx@0.18.5` 補上 `SHA-384` SRI `integrity` 與 `crossorigin="anonymous"`。
  - 為全站 4 處 `target="_blank"` 連結補上 `rel="noopener noreferrer"`。
  - 為 [index.html](file:///Users/wen/projects/Project%20LINE%20Order/index.html)、[catalog.html](file:///Users/wen/projects/Project%20LINE%20Order/catalog.html)、[product.html](file:///Users/wen/projects/Project%20LINE%20Order/product.html)、[my-orders.html](file:///Users/wen/projects/Project%20LINE%20Order/my-orders.html)、[admin-card-generator.html](file:///Users/wen/projects/Project%20LINE%20Order/admin-card-generator.html)、[sop-workflow.html](file:///Users/wen/projects/Project%20LINE%20Order/sop-workflow.html) 加上經實機驗證通過之 `Content-Security-Policy` Meta 標頭。

### 🛡️ 驗測紀錄 (Safeguards)
- `node scripts/build-gas.js`：7 個模組、63 個函式、5,664 行代碼，100% 通過 V8 語法檢測。
- 測試機 `@53`：`test-spot-goods-checkout.js` 22/22 PASS、寫入端點資安驗證 10/10 PASS。
- 正式機 `@64`：`test-prod-smoke.js` **17/17 PASS**、寫入端點資安驗證 **10/10 PASS**。
- 資料庫實體結構無變更。

---

## [v2.5.2] - 2026-12-09

### 📌 部署端點對照表 (Deployment Manifest)
| 部署環境 | 項目名稱 | 版本標記 / 雜湊值 | 說明 |
| :--- | :--- | :--- | :--- |
| **正式機 GAS** | Google Apps Script Web App | **Version @63** (`AKfycbzz5Upj-2ho-n6kdWqffD3a0B6xNki6FYjwrQP7RVDP9d41PALA-6JVZeeC1CnJn7ZG`) | 線上生產營運環境 |
| **正式機前端** | GitHub Pages (`origin/main`) | **Commit `e85a645`**（主修復 `4f6f5c9` + 導航去敏補齊 `ffc6a5f` / `e85a645`） | 全站資安強化與導航去敏化 |
| **測試機 GAS** | Google Apps Script Web App | **Version @52** (`AKfycbyJF307P3fB6IiBEXstoIT0rB8up4XaL5QkiQJZtK85dIcWTlZjYpfvO7z-SZyD4Bo`) | 測試驗證環境 |
| **自動化驗測** | 資安專項 + 測試機端到端驗測 | **資安 7/7 + 現貨結帳 22/22 + 高頻日誌 PASS** | 測試機全數通過，正式機巡檢 16/17 |

---

### 🔐 安全強化 (Security Fixed)
- **封堵買家查單與會員查詢 IDOR 越權存取**：
  - 後端 [00_Config.gs](file:///Users/wen/projects/Project%20LINE%20Order/src/gas/modules/00_Config.gs) 新增 `verifyLineIdToken()`，透過 LINE 官方 `oauth2/v2.1/verify` 驗證 `liff.getIDToken()` 取得真實 `sub`；[01_Router.gs](file:///Users/wen/projects/Project%20LINE%20Order/src/gas/modules/01_Router.gs) 新增 `resolveAuthorizedUserId()`，將 `getOrdersByUserId` 與 `checkCustomer` 強制收口為 `idToken` 或管理員雙重憑證驗證。
  - [my-orders.html](file:///Users/wen/projects/Project%20LINE%20Order/my-orders.html) 移除「網址帶有 `?uid=` 即跳過 `liff.login()`」之漏洞，全面改以 `POST` + `idToken` 查單；僅允許具備 `sessionStorage` 管理員會話憑證者進入預覽模式。
- **全面防堵管理後台 Stored XSS 與買家端 DOM XSS**：
  - [admin-card-generator.html](file:///Users/wen/projects/Project%20LINE%20Order/admin-card-generator.html) 強化 `escapeHtml()`（含單引號跳脫）並新增 `sanitizeUrl()`，全面覆蓋顧客通知清單、第一站配貨、第二/三站包裹（含買家姓名、電話、末五碼 `last5`、下單備註 `note`）等 `innerHTML` 渲染點。
  - [index.html](file:///Users/wen/projects/Project%20LINE%20Order/index.html)、[product.html](file:///Users/wen/projects/Project%20LINE%20Order/product.html)、[my-orders.html](file:///Users/wen/projects/Project%20LINE%20Order/my-orders.html) 補齊商品名稱、規格、結帳單號、配送地址、追蹤碼與圖片 URL 之 `escapeHtml()` / `sanitizeUrl()` 防護。
- **管理員憑證傳輸與儲存安全升級**：
  - [01_Router.gs](file:///Users/wen/projects/Project%20LINE%20Order/src/gas/modules/01_Router.gs) `doPost` 補齊所有管理員端點（`verifyAdmin`、`getAllProducts`、`getCustomerNotifyList`、`testTelegram`、`recalculateCustomerStats`、`setupSpreadsheet`、`repairProductCostData`、`upgradeCostData`）。
  - [admin-card-generator.html](file:///Users/wen/projects/Project%20LINE%20Order/admin-card-generator.html) 移除 `getAdminAuthParams()` GET 參數拼接，改用 `adminFetchPost()` 透過 `POST` Body 傳送憑證；將 `line_order_admin_token` 從 `localStorage` 遷移至 `sessionStorage`。
- **移除前端硬編碼 UID 與網址列個資外洩**：
  - 移除 `index.html` 與 `admin-card-generator.html` 前端寫死的 `PRIMARY_ADMIN_UID`。
  - 全面移除 `index.html`、`catalog.html`、`product.html`、`my-orders.html` 跨頁導航連結上的 `uid`、`name`、`avatar` 查詢參數，改由 LIFF 與同源快取同步身分（買家進站 LOG 與行為通報維持 100% 正常寫入）。

### 🛡️ 驗測紀錄 (Safeguards)
- `node scripts/build-gas.js`：7 個模組、63 個函式、100% 通過 V8 語法檢測。
- 測試機 `@52` 資安專項驗證 7/7 PASS、`test-spot-goods-checkout.js` 22/22 PASS、`test-high-frequency-logs.js` PASS。
- 正式機 `@63` 線上巡檢（`test-prod-smoke.js`）：16/17 PASS（匿名 `checkCustomer` 阻擋、管理員查詢、商品讀取、圖片上傳與進站日誌均正常；僅測試帳號 `U_PROD_HEALTH_CHECK_TEST` 未預置於正式機試算表）。
- 資料庫實體結構無變更。

---

## [v2.5.1] - 2026-12-08

### 📌 部署端點對照表 (Deployment Manifest)
| 部署環境 | 項目名稱 | 版本標記 / 雜湊值 | 說明 |
| :--- | :--- | :--- | :--- |
| **正式機 GAS** | Google Apps Script Web App | **Version @62** (`AKfycbzz5Upj-2ho-n6kdWqffD3a0B6xNki6FYjwrQP7RVDP9d41PALA-6JVZeeC1CnJn7ZG`) | 線上生產營運環境 |
| **正式機前端** | GitHub Pages (`origin/main`) | **Commit `dedcaa4`** | 管理後台通行碼提示移除 |
| **測試機 GAS** | Google Apps Script Web App | **Version @50** (`AKfycbyJF307P3fB6IiBEXstoIT0rB8up4XaL5QkiQJZtK85dIcWTlZjYpfvO7z-SZyD4Bo`) | 測試驗證環境 |
| **線上巡檢** | 正式機唯讀巡檢 | **11 / 11 項 PASS** | 權限拒絕與正常讀取驗證 |

---

### 🐞 安全修復 (Security Fixed)
- 管理後台通行碼不再內建預設值；【系統設定】`ADMIN_API_KEY` 未設定、少於 8 碼或為舊預設值時，一律拒絕所有管理操作。
- 會員動態紀錄讀取與試算表結構升級指令，POST 路徑補上管理者權限驗證。
- 匯款回報必須帶買家 ID，且僅能更新本人名下訂單。
- 停用正式機舊部署 (@57、@58)。

### ⚡ 調整 (Changed)
- 測試腳本改由環境變數或本機 `.admin-keys.local.json`（不入版控）讀取通行碼，並指向現行測試部署。

### 🛡️ 驗測紀錄 (Safeguards)
- 測試機回歸驗測通過；`test-three-track-modes.js` 31/33，2 項失敗於本次修改前即存在，已列入待辦。
- 資料庫實體結構無變更。

---

## [v2.5.0] - 2026-12-04

### 📌 部署端點對照表 (Deployment Manifest)
| 部署環境 | 項目名稱 | 版本標記 / 雜湊值 | 說明 |
| :--- | :--- | :--- | :--- |
| **正式機 GAS** | Google Apps Script Web App | **Version @61** (`AKfycbzz5Upj-2ho-n6kdWqffD3a0B6xNki6FYjwrQP7RVDP9d41PALA-6JVZeeC1CnJn7ZG`) | 線上生產營運環境 |
| **正式機前端** | GitHub Pages (`origin/main`) | **Commit `5d7eea6`** | 線上買家大廳、商品詳情與管理後台 |
| **測試機 GAS** | Google Apps Script Web App | **Version @48 / @49** (`AKfycbyJF307P3fB6IiBEXstoIT0rB8up4XaL5QkiQJZtK85dIcWTlZjYpfvO7z-SZyD4Bo`) | 測試驗證環境 |
| **自動化測試** | 完整驗測套件 (Promo / Category / Live / Refresh / Logs) | **50 / 50 項 100% PASS** | 全功能回歸驗證與線上巡檢 |

---

### 🚀 新增功能 (Added)
- **「🔥 限時特價優惠」與「⏰ 特定結單搶購時間」雙軌徹底分離**：
  - 無損擴充 Google 試算表【商品清單】**第 26 欄 (`Col Z`: `限時特惠價` `promoPrice`)** 與 **第 27 欄 (`Col AA`: `特價結束時間` `promoEndTime`)**，並自動套用純文字 `@` 格式防失真。
  - **限時特價機制**：有效期間內前後端結帳與展示優先採用限時特惠價（並自動折算單層／雙層規格價差、原售價轉刪除線）；**特價時間到期後自動恢復原售價、不鎖單、不沉底，繼續正常收單**。
  - **特定結單搶購機制**：獨立控管收單截止門檻，支援親飛連線與一般預購搶購商品自由設定，到期精準鎖單截止。
- **商品詳情內頁限時優惠即時倒數橫幅**：
  - 新增買家端指定文案橫幅：`🔥 限時優惠至：YYYY/MM/DD HH:mm` 搭配 `倒數 X 天 XX 小時 XX 分（到期恢復原價）`，倒數歸零瞬間免重整自動跳回原售價。
- **分類改名全鏈路自動替換 (`renameMap`)**：
  - 於後台「⚙️ 分類管理」修改母分類或次分類名稱並儲存時，前後端自動同步將既有商品第 23 欄（`分類`）之舊名稱無縫替換為新名稱。

### ⚡ 調整與優化 (Changed)
- **買家大廳商品卡「結單時間」移至圖片右下角（四角分區零重疊）**：
  - 將大廳商品卡 `⏰ MM/DD HH:mm 結單` 膠囊移至圖片右下方（`.card-deadline-bottom-right`），與左上主狀態膠囊、右上 `🔥 限時特價` 角標及卡片價格區 `🔥 優惠至 ...` 微標籤分區排佈，電腦（1440px）與手機（375px）雙端 100% 零遮蓋重疊。
- **後台「⚙️ 分類管理」與「勾選商品次分類」純淨化**：
  - 徹底移除「勾選商品次分類」彈窗中的遺留 `🌟 預設供應模式標籤` 及批次分類中的硬編碼供應模式晶片。
  - 在「⚙️ 分類管理」視窗中隱藏鎖死的 `🌟 全部商品（親飛連線／現貨／預購）` 系統內建列，100% 僅呈現賣家自訂商品大類與次類；買家大廳首頁快捷導覽則獨立內建保護。
  - 「線上維護」商品卡新增藍底 `🏷️ 分類名稱` 即時標籤顯示。

### 🐞 問題修復 (Fixed)
- **根治刪除分類後「🏷️ 全部商品品類」與既有商品分類未同步移除問題**：
  - 移除 `populateManageCategoryOptions()` 中將舊商品孤兒標籤塞回 `🔖 其他自訂標籤` 的借屍還魂邏輯。
  - 修正 `loadManageProducts()` 與 `fetchProductList()` 載入順序，並在後端 `getProductsList()` 讀取當下即時對照現存分類樹（含 Emoji 純化雙向對齊）自動濾除歷史已刪除分類，同時於 `handleSaveCategoryTree()` 批次清理試算表第 23 欄廢棄標籤。
  - 補齊 `syncCategoryTreeToBackend()` 管理員通行碼驗證與錯誤攔截，杜絕未授權靜默失敗導致重整回滾。

### 🛡️ 架構防禦與測試規範 (Safeguards)
- 新增 [`scripts/test-promo-and-category-sync.js`](file:///Users/wen/projects/Project%20LINE%20Order/scripts/test-promo-and-category-sync.js) 專項自動化驗測（含全專案 5 大 HTML 內嵌 `<script>` V8 語法零報錯檢驗），全系統擴充至 **50 項自動化驗測 100% PASS**。

---

## [v2.4.0] - 2026-11-30

### 📌 部署端點對照表 (Deployment Manifest)
| 部署環境 | 項目名稱 | 版本標記 / 雜湊值 | 說明 |
| :--- | :--- | :--- | :--- |
| **正式機 GAS** | Google Apps Script Web App | **Version @60** (`AKfycbzz5Upj-2ho-n6kdWqffD3a0B6xNki6FYjwrQP7RVDP9d41PALA-6JVZeeC1CnJn7ZG`) | 線上生產營運環境 |
| **正式機前端** | GitHub Pages (`origin/main`) | **Commit `9c0141c`** | 線上買家大廳與商品詳情頁 |
| **測試機 GAS** | Google Apps Script Web App | **Version @42** (`AKfycbyJF307P3fB6IiBEXstoIT0rB8up4XaL5QkiQJZtK85dIcWTlZjYpfvO7z-SZyD4Bo`) | 測試驗證環境 |
| **自動化測試** | 完整驗測套件 (Live / Refresh / Parity) | **40 / 40 項 100% PASS** | 全功能回歸驗證 |

---

### 🚀 新增功能 (Added)
- **單行緊湊 Header 佈局**：
  - 頂部導覽列由原先雙行佈局重構為單行精緻現代風格，垂直高度由 94px 大幅縮減至約 50px，釋放更多商品瀏覽空間。
  - 搜尋框移至右上方「📦 訂購清單」左側，長度設定為原本約 1/4（寬度 180px，手機端自適應縮放至 120px），輸入文字即時過濾。
- **次分類列漢堡選單移位**：
  - 將三條線選單按鈕 `[ ☰ ]` 移入次分類膠囊橫列的最左側，與「全部商品、✈️ 親飛連線、⚡ 現貨、📦 預購」同軸排列並固定置左（`flex-shrink: 0`）。
- **展開側欄吸頂固定 (`position: sticky`)**：
  - 電腦端左側母分類欄位展開時吸頂固定在 Header 下方，滾動商品清單時側欄不隨頁面被捲走，內部支援獨立捲動；手機端採用 fixed 全螢幕抽屜固定。
- **側欄縮合本地記憶化 (`buyer_sidebar_collapsed`)**：
  - 支援本地存儲記錄縮合狀態，買家縮合側欄後按 F5 / ⌘R 重新整理，保持縮合不彈出。
- **分頁頁碼狀態持久化**：
  - 換頁時同步保存頁碼至 URL Hash（`#cat=...&page=2`）與 SessionStorage，重新整理時精準停留在原頁面與指定頁數。
- **電腦端 1280px 大氣商品卡排版**：
  - 外層容器由 900px 拓寬至 1280px，4 欄網格下商品卡寬度由 208px 大幅回升至大氣清晰的 ~303px（每頁最多 20 件商品）。

### ⚡ 調整與優化 (Changed)
- **預購出貨說明文案精簡**：
  - 商品詳情頁預購出貨說明橫幅更新為指定精簡版本：
    > `📦 預購登記，下單後作業處理時間約7-14 個工作天，以實際到貨時間為主。`
- **現貨出貨說明橫幅移除**：
  - 移除商品詳情頁 `⚡ 本商品為現貨庫存。` 重複提示，維持頁面清爽。
- **隱藏統計長串文字條**：
  - 隱藏大廳 `stats-bar`（「顯示第 X - Y 件...」），消除無用雜訊。

### 🐞 問題修復 (Fixed)
- **換頁動態防遮蔽貼齊**：
  - 徹底淘汰舊版寫死 `-80` 滾動偏移量，改為動態量測 `HeaderH + NavH`，換頁後第一列商品卡精準對齊在「📍全部商品 >」下方 12px 舒適間距處，卡片頂部 100% 完整露出版面。
- **母分類點選全平台自動縮合**：
  - 買家點選母分類後，全平台（電腦與手機）一律自動收合左側欄，直達商品瀏覽。

### 🛡️ 架構防禦與測試規範 (Safeguards)
- 擴充至 40 項自動化端到端驗測套件（包含 `test-refresh-persistence.js` 20 項、`test-category-parity.js` 8 項、`test-live-dual-track.js` 12 項），全面守護重整記憶、置頂幾何與資料庫連動。

---

## 歷史版本摘要 (Historical Versions)

- **[v2.3.0] - 2026-11-26**
  - **出貨與庫存雙軌架構**：商品出貨屬性簡化為純淨雙軌（`⚡ 現貨` 與 `📦 預購`）。
  - **親飛連線專案獨立化**：擴充 Google 試算表 Col 24（連線狀態）與 Col 25（連線特惠價），支援連線期間專案獨立優惠價優先結帳。
  - **批次修改分類抽屜選單**：後台整合次分類抽屜選單，全面與 Google 試算表第 23 欄實體結構對齊。
  - **部署對照**：GAS Version @57 / Test @36。

- **[v2.2.0] - 2026-11-20**
  - **雙層規格（顏色+尺寸）獨立定價與庫存**：支援服飾與鞋款矩陣規格定價與獨立庫存控管。
  - **客源管道自主必填防呆機制**：擴充顧客歸戶 Col K，首項強制預設為空值，確保獲客渠道分析 100% 真實有效。
  - **部署對照**：GAS Version @55 / Commit `10e8853`。

- **[v2.1.0] - 2026-11-19**
  - **GAS 7 大領域模組拆分**：將單一龐大 `Code.gs` 解耦為 Router, Product, Order, Customer, Telegram, SystemAdmin, Config 7 大子模組。
  - **自動化語法打包工具**：引入 `node scripts/build-gas.js`，確保 100% 通過 V8 語法檢測。
  - **雙軌環境資料庫隔離**：建立獨立測試試算表與 `.clasp.test.json` / `.clasp.prod.json` 環境防呆。
  - **部署對照**：GAS Version @50。

- **[v2.0.0] - 2026-11-01**
  - **VIP 會員全螢幕毛玻璃守門牆**：老客 0 毫秒無感秒開，新客首次進入填寫資料立即解鎖。
  - **全系統手機端防橫向溢出**：全面引入 Defensive CSS，根治 iOS Safari 橫向晃動與 Grid 破版。
  - **部署對照**：GAS Version @45。
