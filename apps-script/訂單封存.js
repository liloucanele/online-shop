// ===== 訂單滿半年移到封存分頁（保護客人個資）=====
// 規則：
// - 「已完成」或「已取消」的訂單，滿 180 天（半年）後從 Orders 搬到「Orders_封存」分頁。
// - 起算日：取「最後更新時間、取貨／到貨日、下單時間」裡最晚的一個。
// - 資料原封不動搬過去，沒有刪除或遮蔽。前台查詢只讀 Orders，封存分頁前台完全讀不到。
// - 不需要另外設定排程：後台每天第一次登入載入資料時自動執行一次。
// - 查詢訂單另外再擋一次：不論狀態，超過半年的訂單一律不回傳給前台（封存還沒執行時也不會被查到）。

const ARCHIVE_RETENTION_DAYS_ = 180;
const ARCHIVE_SHEET_NAME_ = "Orders_封存";
const ARCHIVE_STATUSES_ = ["已完成", "已取消"];
const ARCHIVE_LAST_RUN_KEY_ = "ARCHIVE_LAST_RUN_DATE";

function archiveDateTime_(text) {
  const d = normalizeDateString((text || "").toString().trim().split(/[ T(（]/)[0]);
  return d ? new Date(d + " 00:00:00").getTime() : NaN;
}

// 一筆訂單最後有動靜的日期（最後更新、取貨／到貨日、下單時間取最晚）；都讀不到回傳 NaN
function orderLatestTime_(lastUpdate, date, timestamp) {
  const times = [lastUpdate, date, timestamp].map(archiveDateTime_).filter(t => !isNaN(t));
  return times.length ? Math.max.apply(null, times) : NaN;
}

function orderRetentionCutoff_() {
  return getTaiwanTodayTime() - ARCHIVE_RETENTION_DAYS_ * 86400000;
}

// 查詢訂單用：超過半年就不給前台看（日期讀不到的不擋，避免誤藏新訂單）
function isOrderBeyondRetention_(lastUpdate, date, timestamp) {
  const t = orderLatestTime_(lastUpdate, date, timestamp);
  return !isNaN(t) && t < orderRetentionCutoff_();
}

function archiveOldOrders_(dryRun) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { status: "busy" };
  try {
    const ss = SpreadsheetApp.openById(GLOBAL_SPREADSHEET_ID);
    const sheet = ss.getSheetByName("Orders");
    if (!sheet || sheet.getLastRow() < 2) return { status: "success", moved: 0 };
    const range = sheet.getDataRange();
    const values = range.getValues();          // 原始值：搬過去格式不變
    const shown = range.getDisplayValues();    // 顯示文字：判斷日期與狀態
    const headers = shown[0].map(h => h.toString().trim());
    const col = n => headers.indexOf(n);
    const iId = col("ID"), iStatus = col("Order_Status"), iUpd = col("Last_Update"), iDate = col("Date"), iTs = col("Timestamp");
    if (iStatus === -1) return { status: "error", message: "Orders 找不到 Order_Status 欄位" };
    const cutoff = orderRetentionCutoff_();

    const moveRows = [], moveRowNums = [], ids = [];
    for (let r = 1; r < shown.length; r++) {
      const row = shown[r];
      if (ARCHIVE_STATUSES_.indexOf(row[iStatus].toString().trim()) === -1) continue;
      const t = orderLatestTime_(iUpd > -1 ? row[iUpd] : "", iDate > -1 ? row[iDate] : "", iTs > -1 ? row[iTs] : "");
      if (isNaN(t) || t >= cutoff) continue;
      moveRows.push(values[r]);
      moveRowNums.push(r + 1);
      ids.push(iId > -1 ? row[iId] : "第" + (r + 1) + "列");
    }

    if (dryRun || !moveRows.length) {
      Logger.log((dryRun ? "預覽：將封存 " : "沒有需要封存的訂單 ") + moveRows.length + " 筆 " + ids.join(", "));
      return { status: "success", moved: 0, wouldMove: moveRows.length, ids: ids };
    }

    let archive = ss.getSheetByName(ARCHIVE_SHEET_NAME_);
    if (!archive) {
      archive = ss.insertSheet(ARCHIVE_SHEET_NAME_);
      archive.getRange(1, 1, 1, headers.length + 1).setValues([headers.concat(["Archived_At"])]);
      archive.setFrozenRows(1);
    }
    // 封存分頁的欄位順序以它自己的表頭為準，Orders 之後新增欄位也會補上
    const archHeaders = archive.getRange(1, 1, 1, archive.getLastColumn()).getValues()[0].map(h => h.toString().trim());
    headers.concat(["Archived_At"]).forEach(h => { if (h && archHeaders.indexOf(h) === -1) { archHeaders.push(h); archive.getRange(1, archHeaders.length).setValue(h); } });
    const archivedAt = Utilities.formatDate(new Date(), TIMEZONE, "yyyy/MM/dd HH:mm:ss");
    const out = moveRows.map(r => archHeaders.map(h => h === "Archived_At" ? archivedAt : (col(h) > -1 ? r[col(h)] : "")));

    // 先寫進封存分頁、確認寫入後才從 Orders 刪除，中途出錯也不會遺失訂單
    archive.getRange(archive.getLastRow() + 1, 1, out.length, archHeaders.length).setValues(out);
    SpreadsheetApp.flush();
    for (let k = moveRowNums.length - 1; k >= 0;) {   // 由下往上刪，連續的列一次刪
      const end = moveRowNums[k]; let start = end;
      while (k - 1 >= 0 && moveRowNums[k - 1] === start - 1) { start--; k--; }
      sheet.deleteRows(start, end - start + 1);
      k--;
    }
    try { CacheService.getScriptCache().remove(FORM_OPTIONS_CACHE_KEY); } catch (e) {}
    Logger.log("封存完成：搬移 " + moveRows.length + " 筆 " + ids.join(", "));
    return { status: "success", moved: moveRows.length, ids: ids };
  } finally {
    lock.releaseLock();
  }
}

// 後台載入時呼叫：每天最多執行一次；出錯不影響後台載入
function archiveOldOrdersDailyOnce_() {
  try {
    const props = PropertiesService.getScriptProperties();
    const today = Utilities.formatDate(new Date(), TIMEZONE, "yyyy/MM/dd");
    if (props.getProperty(ARCHIVE_LAST_RUN_KEY_) === today) return null;
    const res = archiveOldOrders_(false);
    if (res && res.status === "success") props.setProperty(ARCHIVE_LAST_RUN_KEY_, today);
    return res;
  } catch (e) {
    console.error("訂單封存失敗：" + e);
    return null;
  }
}

// 在 Apps Script 編輯器手動用：先看會搬哪些（不真的搬）／立即執行一次
function previewArchiveOrders() { return archiveOldOrders_(true); }
function runArchiveOrdersNow() { return archiveOldOrders_(false); }
