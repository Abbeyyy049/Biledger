# Biledger 比記本

記帳的網頁 App：記錄收入和支出、管理資產（房子、車子等，選填）和存錢罐（預先存好、專門用來付某些開銷的錢），提醒繳費，並依固定帳單算出年度預算和每期該存多少。
可以用 Google、GitHub 或 Email 登入，資料存在 Firebase，iPhone、iPad、Mac 會自動同步。

網址：https://abbeyyy049.github.io/Biledger/

## 檔案

| 檔案 | 用途 |
|---|---|
| `index.html`、`styles.css` | 頁面和樣式 |
| `js/app.js` | 所有畫面和操作 |
| `js/backend.js` | Firebase 登入和雲端資料庫 |
| `js/excel.js` | 匯出和匯入 Excel |
| `js/icons.js` | App 自己畫的圖示（117 個，類別和資產都可以換），不需要標示來源 |
| `sw.js`、`manifest.webmanifest`、`icons/` | 加到 iPhone 主畫面、離線也能打開 |
| `firestore.rules` | 資料庫安全規則（要貼到 Firebase 主控台） |
| `tests/` | 自動測試（改版前先跑） |

帳務資料**不在**這個 repository 裡，只存在 Firebase，而且只有登入的本人讀得到。

## 第一次設定（Firebase 主控台）

1. **Firestore 安全規則**：Firestore Database → 規則，把 `firestore.rules` 的內容整段貼上，按「發布」。
2. **授權網域**：Authentication → 設定 → 授權網域 → 新增 `abbeyyy049.github.io`。
3. **Google 登入**：Authentication → 登入方式 → Google → 啟用。
   **Email 登入**：Authentication → 登入方式 → 電子郵件/密碼 → 啟用（不用開「電子郵件連結」）。
4. **GitHub 登入**：
   - Authentication → 登入方式 → GitHub → 啟用，複製畫面上的回呼網址（`https://biledger.firebaseapp.com/__/auth/handler`）。
   - GitHub → Settings → Developer settings → OAuth Apps → New OAuth App：
     Homepage URL 填 `https://abbeyyy049.github.io/Biledger/`，Authorization callback URL 貼上剛剛的回呼網址。
   - 把拿到的 Client ID 和 Client Secret 貼回 Firebase 的 GitHub 設定。

## 發布到 GitHub Pages

repository 的 Settings → Pages → Source 選「Deploy from a branch」，Branch 選 `main`、資料夾選 `/ (root)`，按 Save。

## 資料結構（Firestore）

```
ledgers/{帳本 id}                      名稱、擁有者、成員 {uid: 權限}、邀請 {email: 權限}、成員名字
ledgers/{id}/meta/config               分組、資產、類別、付款方式、存錢罐、固定帳單、貨幣、財年
ledgers/{id}/expenses|moves/{id}       每一筆收支、存錢罐的存入和調整
ledgers/{id}/receipts/{開銷 id}        收據照片（壓縮後存成一份文件）
ledgers/{id}/icons|comments/{id}       自己上傳的圖示、每筆紀錄下的留言
users/{uid}/meta/prefs                 個人偏好（字體、上次開的帳本）
users/{uid}/...                        舊版資料，第一次登入新版時會自動搬進「房車帳本」
```

權限：擁有者（全部）、可以記帳、可以留言、只能看。邀請要對方用同一個 Email 登入，而且 Email 要先驗證。
`firestore.rules` 是安全規則，更新後要整段貼到 Firebase 主控台 → Firestore Database → 規則 → 發布。

## 改版前先跑測試

測試用假的帳本資料（`tests/fixtures/make-store.js`），不會碰到真的 Firebase。需要 Node.js 20 以上。

```bash
cd tests && npm install && npx playwright install chromium && npm test
```

涵蓋：金額加總和類別統計、存錢罐餘額（含報銷和不記入收支）、預算模型、銀行 CSV（含 31/02 這種假日期）、Excel 匯出再匯入一致、儲存失敗時的提示、跨午夜換日、可以縮放、載入失敗可以重試。

安全規則和真正的 `js/backend.js` 用 Firebase 模擬器測（另外需要 Java）：

```bash
cd tests/emulator && npm install && npm test
```

## 預算怎麼算（不用 AI）

每筆固定帳單的下次金額 = 最近一年的平均 × 季節係數 × 趨勢：

- **平均**：最近 12／4／2／1 次（月繳／季繳／半年繳／年繳）的金額平均
- **季節係數**：前後一個月內同月份的平均 ÷ 最近 12 個月平均（要有 11 個月以上的資料，限制在 0.6–1.6）
- **趨勢**：有季節資料時，用最近 12 個月平均 ÷ 前 12 個月平均 − 1；資料較少時用直線迴歸的斜率 ÷ 平均（限制在每年 ±15%）
- 手動填的「預估金額」一律優先；完全沒有資料時用「初始預算」

年度預算 =（本財年已付 + 到年底的預估）×（1 + 緩衝比例），可以鎖定。
存錢計畫：建議每期金額是「每一筆帳單到期時，帳單帳戶都夠付」的最小固定金額，和「平均每期」取比較大的。

## 推播通知

- App：設定 → 偏好 → 推播通知。iPhone 要 iOS 16.4 以上，而且要先「加入主畫面」，從主畫面打開才能開啟。
- 每台裝置的通知代碼存在 `users/{uid}/meta/push`，連同提醒時間、時區、要提醒的種類和帳本。
- `.github/workflows/notify.yml` 每小時執行 `scripts/notify.mjs`：到了每個人設定的時間（GitHub 排程常延遲，所以是「到時間後第一次執行」，一天一次），就檢查他所屬的帳本，
  有快到期的固定帳單、待繳紀錄或低於提醒金額的存錢罐，就透過 Firebase Cloud Messaging 送一則通知。
- 需要的設定：
  1. Firebase 主控台 → 專案設定 → Cloud Messaging → 網路設定 → Web Push 憑證 → 產生金鑰組，把「公開金鑰」填到 `js/backend.js` 的 `VAPID_KEY`。
  2. Firebase 主控台 → 專案設定 → 服務帳戶 → 產生新的私密金鑰（JSON 檔）。
  3. GitHub repository → Settings → Secrets and variables → Actions → New repository secret，名稱 `FIREBASE_SERVICE_ACCOUNT`，內容貼上整個 JSON 檔。
