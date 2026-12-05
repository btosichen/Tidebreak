/**
 * 《潮汐警戒線》Tidebreak 排行榜 — Google Apps Script（綁定 Google 試算表）
 *
 * 工作表 Runs 欄位順序：
 *   runId | nickname | character | score | elapsedMs | stageReached | rescued | cleared | gameVersion | createdAt
 *
 * API
 *   GET  ?action=top&gameVersion=…&limit=20     → 前 N 名（同一 gameVersion 分榜）
 *   GET  ?action=rank&gameVersion=…&runId=…     → 某局名次
 *   GET  ?action=ping                           → 健康檢查
 *   POST（Content-Type: text/plain，內容為 JSON）{ action:'submit', run:{…} } → 寫入並回傳名次
 *
 * 排名規則：分數高→低；同分比 elapsedMs 短→長；再比 createdAt 早→晚；最後比 runId 字典序。名次 = 排序位置 + 1。
 * 去重：LockService 包住「查 runId → 新增」，同一局重送只會留下一列。
 * 分數來自玩家裝置，定位為課堂休閒用途。
 */

const SHEET_NAME = 'Runs';
const HEADERS = ['runId', 'nickname', 'character', 'score', 'elapsedMs', 'stageReached', 'rescued', 'cleared', 'gameVersion', 'createdAt'];
const CHARACTERS = ['mora', 'sable', 'brine', 'volt'];

// 允許的版本與該版本的關卡數。新增版本時在這裡加一行。
const GAME_VERSIONS = {
  'tidebreak-10stage-1.0': { maxStage: 10, stageSeconds: 120 },
  'tidebreak-10stage-1.1': { maxStage: 10, stageSeconds: 120 }   // 敵人增量與新敵人版本
};
const LIMITS = {
  maxScore: 1000000,      // 合理上限，防止明顯亂填
  maxRescued: 50,
  topMax: 50
};

/* ───────────── HTTP 入口 ───────────── */

function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    const action = p.action || 'top';
    if (action === 'ping') return json_({ ok: true, now: new Date().toISOString() });
    const version = String(p.gameVersion || '');
    if (!GAME_VERSIONS[version]) return json_({ ok: false, error: 'gameVersion 不正確' });
    const rows = readRuns_().filter(function (r) { return r.gameVersion === version; });
    rows.sort(compareRuns_);
    if (action === 'top') {
      const limit = clampInt_(p.limit, 1, LIMITS.topMax, 20);
      return json_({ ok: true, gameVersion: version, total: rows.length, top: rows.slice(0, limit).map(publicRow_) });
    }
    if (action === 'rank') {
      const idx = indexOfRun_(rows, String(p.runId || ''));
      if (idx < 0) return json_({ ok: false, error: '找不到這一局' });
      return json_({ ok: true, rank: idx + 1, total: rows.length, run: publicRow_(rows[idx], idx) });
    }
    return json_({ ok: false, error: '未知的 action' });
  } catch (err) {
    return json_({ ok: false, error: '伺服器錯誤：' + err.message });
  }
}

function doPost(e) {
  let body;
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return json_({ ok: false, error: 'JSON 格式錯誤' });
  }
  if (body.action !== 'submit') return json_({ ok: false, error: '未知的 action' });

  const v = validateRun_(body.run);
  if (!v.ok) return json_({ ok: false, error: v.error });
  const run = v.run;

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
  } catch (err) {
    return json_({ ok: false, error: '伺服器忙碌，請稍後重送（沿用同一個 runId）' });
  }
  let duplicate = false;
  let createdAt;
  try {
    const sheet = getSheet_();
    const found = findRunRow_(sheet, run.runId);
    if (found) {
      duplicate = true;           // 重送同一局：不新增
      createdAt = String(sheet.getRange(found, 10).getDisplayValue());
    } else {
      createdAt = new Date().toISOString();   // 成功入庫時由伺服端產生（UTC ISO 8601）
      const row = [
        run.runId,
        asText_(run.nickname),               // 純文字，防公式注入
        run.character,
        run.score,
        run.elapsedMs,
        run.stageReached,
        run.rescued,
        run.cleared,
        run.gameVersion,
        asText_(createdAt)
      ];
      sheet.getRange(sheet.getLastRow() + 1, 1, 1, HEADERS.length).setValues([row]);
      SpreadsheetApp.flush();
    }
  } finally {
    lock.releaseLock();
  }

  const rows = readRuns_().filter(function (r) { return r.gameVersion === run.gameVersion; });
  rows.sort(compareRuns_);
  const idx = indexOfRun_(rows, run.runId);
  return json_({
    ok: true,
    duplicate: duplicate,
    runId: run.runId,
    createdAt: createdAt,
    rank: idx + 1,
    total: rows.length,
    top: rows.slice(0, 20).map(publicRow_)
  });
}

/* ───────────── 驗證 ───────────── */

function validateRun_(r) {
  if (!r || typeof r !== 'object') return fail_('缺少成績資料');
  const out = {};

  if (typeof r.runId !== 'string' || !/^[0-9a-f]{8}-[0-9a-f]{4}-[1-8][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(r.runId)) return fail_('runId 必須是 UUID');
  out.runId = r.runId.toLowerCase();

  if (typeof r.nickname !== 'string') return fail_('暱稱必須是文字');
  const nick = r.nickname.trim();
  const len = Array.from(nick).length;
  if (len < 1 || len > 16) return fail_('暱稱需為 1–16 個字');
  if (/[\u0000-\u001f\u007f\u2028\u2029]/.test(nick)) return fail_('暱稱含有控制字元');
  out.nickname = nick;

  if (CHARACTERS.indexOf(r.character) < 0) return fail_('角色不正確');
  out.character = r.character;

  const ver = GAME_VERSIONS[r.gameVersion];
  if (typeof r.gameVersion !== 'string' || !ver) return fail_('gameVersion 不正確');
  out.gameVersion = r.gameVersion;

  if (!isInt_(r.stageReached) || r.stageReached < 1 || r.stageReached > ver.maxStage) return fail_('stageReached 超出範圍');
  out.stageReached = r.stageReached;

  if (!isInt_(r.score) || r.score < 0 || r.score > LIMITS.maxScore) return fail_('score 超出範圍');
  out.score = r.score;

  const maxMs = r.stageReached * ver.stageSeconds * 1000 + 2000;
  if (!isInt_(r.elapsedMs) || r.elapsedMs < 1 || r.elapsedMs > maxMs) return fail_('elapsedMs 超出範圍');
  out.elapsedMs = r.elapsedMs;

  if (!isInt_(r.rescued) || r.rescued < 0 || r.rescued > LIMITS.maxRescued) return fail_('rescued 超出範圍');
  out.rescued = r.rescued;

  if (typeof r.cleared !== 'boolean') return fail_('cleared 必須是 true/false');
  if (r.cleared && r.stageReached !== ver.maxStage) return fail_('通關紀錄的 stageReached 必須是最後一關');
  out.cleared = r.cleared;

  return { ok: true, run: out };
}
function fail_(msg) { return { ok: false, error: msg }; }
function isInt_(n) { return typeof n === 'number' && isFinite(n) && Math.floor(n) === n; }
function clampInt_(v, lo, hi, def) { const n = parseInt(v, 10); return isNaN(n) ? def : Math.max(lo, Math.min(hi, n)); }

/* ───────────── 排序（與前端 compareRuns 相同） ───────────── */

function compareRuns_(a, b) {
  if (b.score !== a.score) return b.score - a.score;
  if (a.elapsedMs !== b.elapsedMs) return a.elapsedMs - b.elapsedMs;
  if (a.createdAt !== b.createdAt) return a.createdAt < b.createdAt ? -1 : 1;
  return a.runId < b.runId ? -1 : (a.runId > b.runId ? 1 : 0);
}
function indexOfRun_(sortedRows, runId) {
  const id = String(runId).toLowerCase();
  for (let i = 0; i < sortedRows.length; i++) if (sortedRows[i].runId === id) return i;
  return -1;
}

/* ───────────── 試算表存取 ───────────── */

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
function findRunRow_(sheet, runId) {
  const last = sheet.getLastRow();
  if (last < 2) return 0;
  const hit = sheet.getRange(2, 1, last - 1, 1).createTextFinder(runId).matchEntireCell(true).matchCase(false).findNext();
  return hit ? hit.getRow() : 0;
}
function readRuns_() {
  const sh = getSheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const values = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
  const out = [];
  for (let i = 0; i < values.length; i++) {
    const v = values[i];
    if (!v[0]) continue;
    const created = v[9] instanceof Date ? v[9].toISOString() : String(v[9]);
    out.push({
      runId: String(v[0]).toLowerCase(),
      nickname: String(v[1]),
      character: String(v[2]),
      score: Number(v[3]),
      elapsedMs: Number(v[4]),
      stageReached: Number(v[5]),
      rescued: Number(v[6]),
      cleared: v[7] === true || String(v[7]).toUpperCase() === 'TRUE',
      gameVersion: String(v[8]),
      createdAt: created
    });
  }
  return out;
}
/** 以 ' 開頭寫入，試算表會把內容當純文字，不會執行 =、+、-、@ 開頭的公式 */
function asText_(s) { return "'" + String(s); }
function publicRow_(r, i) {
  return {
    rank: typeof i === 'number' ? i + 1 : undefined,
    runId: r.runId, nickname: r.nickname, character: r.character, score: r.score,
    elapsedMs: r.elapsedMs, stageReached: r.stageReached, rescued: r.rescued,
    cleared: r.cleared, gameVersion: r.gameVersion, createdAt: r.createdAt
  };
}
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ───────────── 手動測試（在 Apps Script 編輯器選這個函式按「執行」） ───────────── */

/** 建立 Runs 工作表與標題列 */
function setup() { getSheet_(); }

/**
 * 驗收用：寫入同分不同時間、完全同分同時間的測試資料，並重送同一 runId 確認只寫一列。
 * 執行後到「執行記錄」查看結果；測試資料使用獨立的 gameVersion，不會混進正式榜。
 */
function selfTest() {
  GAME_VERSIONS['selftest'] = { maxStage: 10, stageSeconds: 120 };
  const base = { nickname: '測試', character: 'mora', stageReached: 3, rescued: 1, cleared: false, gameVersion: 'selftest' };
  const runs = [
    Object.assign({}, base, { runId: Utilities.getUuid(), score: 5000, elapsedMs: 90000, nickname: 'B-慢' }),
    Object.assign({}, base, { runId: Utilities.getUuid(), score: 5000, elapsedMs: 80000, nickname: 'A-快' }),
    Object.assign({}, base, { runId: Utilities.getUuid(), score: 7000, elapsedMs: 200000, nickname: '最高分' }),
    Object.assign({}, base, { runId: '00000000-0000-4000-8000-000000000002', score: 4000, elapsedMs: 70000, nickname: '同時間-2' }),
    Object.assign({}, base, { runId: '00000000-0000-4000-8000-000000000001', score: 4000, elapsedMs: 70000, nickname: '同時間-1' }),
    Object.assign({}, base, { runId: Utilities.getUuid(), score: 1, elapsedMs: 1000, nickname: '=HYPERLINK("x")' })
  ];
  const send = function (r) { const o = JSON.parse(doPost({ postData: { contents: JSON.stringify({ action: 'submit', run: r }) } }).getContent()); return o.ok ? ('名次 ' + o.rank + '/' + o.total + (o.duplicate ? '（重複，未寫入）' : '')) : ('錯誤 ' + o.error); };
  runs.forEach(function (r) { Logger.log('寫入 ' + r.nickname + '：' + send(r)); });
  // 重送第一筆三次（應全部標示重複）
  for (let i = 0; i < 3; i++) Logger.log('重送 ' + runs[0].nickname + '：' + send(runs[0]));
  // 排序規則純函式檢查：完全同分同時間 → 比 createdAt → 再比 runId
  const t = [
    { runId: 'b', score: 10, elapsedMs: 5, createdAt: '2026-01-01T00:00:00.000Z' },
    { runId: 'a', score: 10, elapsedMs: 5, createdAt: '2026-01-01T00:00:00.000Z' },
    { runId: 'c', score: 10, elapsedMs: 5, createdAt: '2025-12-31T00:00:00.000Z' },
    { runId: 'd', score: 10, elapsedMs: 4, createdAt: '2027-01-01T00:00:00.000Z' },
    { runId: 'e', score: 11, elapsedMs: 99, createdAt: '2027-01-01T00:00:00.000Z' }
  ].sort(compareRuns_).map(function (r) { return r.runId; }).join('');
  Logger.log('排序檢查（應為 edcab）：' + t);
  const res = JSON.parse(doGet({ parameter: { action: 'top', gameVersion: 'selftest', limit: 20 } }).getContent());
  res.top.forEach(function (r) { Logger.log(r.rank + '. ' + r.nickname + ' ' + r.score + ' ' + r.elapsedMs + 'ms ' + r.createdAt); });
  const count = readRuns_().filter(function (r) { return r.runId === runs[0].runId; }).length;
  Logger.log('第一筆在試算表中的列數（應為 1）：' + count);
  Logger.log('測試完可在 Runs 工作表刪除 gameVersion = selftest 的列。');
}
