/**
 * 資產統計網頁的私人資料來源
 *
 * 試算表不用「發佈到網路」。網頁送來正確的密碼，才回傳指定分頁的內容。
 * 密碼由 setupToken() 產生並存在這個專案的「指令碼屬性」，不寫在任何程式碼裡。
 *
 * 部署方式：部署 → 新增部署 → 類型「網頁應用程式」
 *   執行身分：我
 *   誰可以存取：所有人（網頁沒有 Google 登入，靠密碼擋）
 */

const TOKEN_KEY = 'ACCESS_TOKEN';

/** 第一次使用時執行一次：產生密碼，到「執行記錄」複製 */
function setupToken() {
  const token = Utilities.getUuid().replace(/-/g, '');
  PropertiesService.getScriptProperties().setProperty(TOKEN_KEY, token);
  Logger.log('你的密碼（請複製到網頁的私人連線設定）：' + token);
}

/** 密碼外洩時執行：舊密碼立即失效，網頁要重新輸入新密碼 */
function resetToken() {
  setupToken();
}

/**
 * 網頁用 POST 傳 {"key": "...", "gids": ["1909984551", ...]}
 * 回傳 {"sheets": {"<gid>": [[...], ...]}}，內容是儲存格「顯示的文字」，和發佈的 CSV 相同
 */
function doPost(e) {
  let body = {};
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return reply({ error: 'bad_request' });
  }

  const token = PropertiesService.getScriptProperties().getProperty(TOKEN_KEY);
  if (!token || body.key !== token) {
    return reply({ error: 'unauthorized' });
  }

  const wanted = (Array.isArray(body.gids) ? body.gids : []).map(String);
  const sheets = {};
  SpreadsheetApp.getActive().getSheets().forEach(function (sheet) {
    const gid = String(sheet.getSheetId());
    if (wanted.indexOf(gid) !== -1) {
      sheets[gid] = sheet.getDataRange().getDisplayValues();
    }
  });
  return reply({ sheets: sheets });
}

function doGet() {
  return reply({ error: 'use_post' });
}

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
