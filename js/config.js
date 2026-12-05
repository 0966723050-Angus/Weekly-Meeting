// ATK部門週報 - 全域設定
window.APP_CONFIG = {
  // 與「ATK近期工作項目」共用同一個 Google Cloud 專案(worklist050)的憑證,
  // 已授權來源 https://0966723050-angus.github.io
  GOOGLE_CLIENT_ID: '873968217418-q5t3i90e4pf04kbd4l6vbpjib13etb7o.apps.googleusercontent.com',

  // 雲端硬碟權限:由程式直接找出使用者有權限的週會檔案(不需選檔視窗)。
  // 實際能開哪些檔案仍由雲端硬碟的共用設定決定;程式只讀寫 weekly_meeting_template_*.xlsx。
  DRIVE_SCOPE: 'https://www.googleapis.com/auth/drive',

  // 分頁 → 所屬檔案(檔名 weekly_meeting_template_<file>.xlsx)。
  // 誰能開哪個檔案由 Google 雲端硬碟的共用權限決定;沒有權限的檔案,其分頁會反白不可點。
  // headerRow = 標題列;maxRow = 資料區最後可用列(之後的列不動,例如總表的統計公式)
  SHEETS: [
    { name: '生管部', file: '生管部', headerRow: 5 },
    { name: '業務部', file: '業務部', headerRow: 5 },
    { name: '機構設計', file: '機構設計', headerRow: 5 },
    { name: '電氣設計', file: '電氣設計', headerRow: 5 },
    { name: '管理部', file: '管理部', headerRow: 5 },
    { name: '太陽能追蹤', label: '太陽能', file: '管理部', headerRow: 5 },
    { name: '總表', file: '生管部', headerRow: 5, maxRow: 13 },
    { name: '行動追蹤', file: '生管部', headerRow: 3 },
    { name: '專案主檔', file: '生管部', headerRow: 3 },
    { name: '週報提交', file: '生管部', headerRow: 1 },
    // 催繳/提醒/提交的負責人名單(A 部門、B 負責人E-MAIL,多人以逗號分隔);由 Apps Script 讀取,存檔後立即生效
    { name: '週報名單', file: '生管部', headerRow: 1 },
  ],
  // 管理者帳號(email 小寫的 SHA-256,不放明文):側邊選單的重新載入/匯出資料夾/雲端開啟只有管理者看得到
  ADMIN_EMAIL_SHA256: ['e825d940b8eb5d18c87d50a0b8eb361ddf858c45209a965f57854192aa8970e3'],
  FILE_PREFIX: 'weekly_meeting_template_',
  ROSTER_SHEET: '週報名單',

  // 編輯時「專案名稱」下拉選單的來源:生管部檔案「專案主檔」B4 以下
  PROJECT_SOURCE: { file: '生管部', sheet: '專案主檔', range: '專案主檔!$B$4:$B$5000' },

  // 「校正」:以生管部工作表第 6 列的週次/日期為準,改正下列工作表每一列的週次/日期
  CALIBRATE: { file: '生管部', sheet: '生管部', row: 6, sheets: ['生管部', '業務部', '機構設計', '電氣設計', '管理部', '太陽能追蹤'] },

  // 彙整輸出檔名(存在生管部檔案所在的雲端資料夾)
  SUMMARY_NAME: '各部工作彙整',

  // 「匯出」存到本機的檔名與建議資料夾(資料夾由使用者第一次匯出時選擇,之後記住)
  EXPORT_NAME: '本週會議重點',
  EXPORT_DIR_HINT: 'C:\\ATK\\週會\\彙整',
  DEFAULT_SHEET: '生管部',

  // 程式版本(部署時由 GitHub Actions 換成 commit 代碼);與網站上的 version.json 不同時強制重新載入
  APP_VERSION: '__BUILD_VERSION__',
  VERSION_CHECK_MINUTES: 5,
  // 畫面開著時,每隔幾秒檢查雲端檔案是否被他人更新(例如週報提交),有更新就自動重新顯示
  AUTO_REFRESH_SECONDS: 60,

  // 「不列入週報」:各部門工作表最後一欄之後新增此欄,核取的列寫入 V,彙整時跳過
  EXCLUDE: { title: '不列入週報', mark: 'V', sheets: ['生管部', '業務部', '機構設計', '電氣設計', '管理部', '太陽能追蹤'] },

  // 「目前狀態」依進度自動判斷的結果(用字與 Excel 狀態下拉選單一致),以及只能手動一鍵輸入的狀態
  STATUS_AUTO: { done: '已完成', late: '延遲', notStarted: '未開始', doing: '進行中' },
  STATUS_MANUAL: ['待確認', '取消'],

  // 「提交週報」:Google Apps Script 網頁應用程式網址(由它以管理者身分在生管部檔案「週報提交」註記)
  // 部署後把網址貼在這裡;留空時不顯示「提交」鍵
  SUBMIT_URL: 'https://script.google.com/macros/s/AKfycbyJv2457hM5LIgRJDSuvpmKm7Fxy2TeRwp8hzmmUxjGeOfjYShuQv3KzXULZU285I68tg/exec',
};
