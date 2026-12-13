/**
 * Next Stage Study Tracker - Google Sheets 自動同期API (Code.gs)
 *
 * 【初期設定（1回だけ）】
 * 1. 「Next Stage｜英語アプリDB」スプレッドシートを開く
 * 2. メニュー「拡張機能」→「Apps Script」を開く
 * 3. このファイルの中身をすべて貼り付けて保存（Ctrl+S）
 * 4. 右上「デプロイ」→「新しいデプロイ」→ 種類「ウェブアプリ」
 *    - 次のユーザーとして実行: 自分
 *    - アクセスできるユーザー: 全員
 * 5. 「デプロイ」をクリックして発行されたウェブアプリURLをコピー
 * 6. 英語アプリの「データ管理」→「Googleスプレッドシート自動同期」にURLを貼り付けて保存
 */

// 任意：合言葉を設定すると、アプリ側にも同じ合言葉を入れた場合のみ同期を許可します（空文字なら合言葉なし）
const SYNC_KEY = '';

const SHEET_NAMES = {
  DETAILS: 'Gemini解説',
  OVERRIDES: '問題上書き・追加',
  NOTES: 'メモ・お気に入り',
  HISTORY: '学習履歴',
  SETTINGS: 'セッション・設定',
};

const HEADERS = {
  DETAILS: ['問題番号', '更新日時', '日本語訳', '核心・理由', '手順JSON', '文構造JSON', '選択肢解説JSON', '比較JSON', '重要語句JSON'],
  OVERRIDES: ['問題番号', '形式', '問題文', '選択肢JSON', '正解番号', '正解テキスト', '別解JSON', '一言解説', '更新日時'],
  NOTES: ['問題番号', 'お気に入り', '自分メモ', 'あとで聞く', '更新日時'],
  HISTORY: ['回答ID', '問題番号', '正誤', '回答値', '日時', '回答秒数', 'セッションID', 'ソース'],
  SETTINGS: ['種別', 'キーID', '値ラベル', '日付', '問題数', '更新日時'],
};

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function checkAuth(key) {
  if (!SYNC_KEY) return true;
  return String(key || '') === String(SYNC_KEY);
}

function ensureSheet(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
  } else if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function parseJsonSafe(val, fallback) {
  if (val === null || val === undefined || val === '') return fallback;
  if (typeof val === 'object') return val;
  try {
    return JSON.parse(String(val));
  } catch (e) {
    return fallback;
  }
}

function readAllData(ss) {
  const shDetails = ensureSheet(ss, SHEET_NAMES.DETAILS, HEADERS.DETAILS);
  const shOverrides = ensureSheet(ss, SHEET_NAMES.OVERRIDES, HEADERS.OVERRIDES);
  const shNotes = ensureSheet(ss, SHEET_NAMES.NOTES, HEADERS.NOTES);
  const shHistory = ensureSheet(ss, SHEET_NAMES.HISTORY, HEADERS.HISTORY);
  const shSettings = ensureSheet(ss, SHEET_NAMES.SETTINGS, HEADERS.SETTINGS);

  // 1. Gemini解説 (customDetails)
  const customDetails = {};
  if (shDetails.getLastRow() > 1) {
    const rows = shDetails.getRange(2, 1, shDetails.getLastRow() - 1, HEADERS.DETAILS.length).getValues();
    for (const r of rows) {
      const n = String(r[0] || '').trim();
      if (!n) continue;
      const obj = {};
      if (r[1]) obj.updatedAt = String(r[1]);
      if (r[2]) obj.ja = String(r[2]);
      if (r[3]) obj.why = String(r[3]);
      const steps = parseJsonSafe(r[4], null);
      if (Array.isArray(steps) && steps.length) obj.steps = steps;
      const structure = parseJsonSafe(r[5], null);
      if (Array.isArray(structure) && structure.length) obj.structure = structure;
      const options = parseJsonSafe(r[6], null);
      if (Array.isArray(options) && options.length) obj.options = options;
      const compare = parseJsonSafe(r[7], null);
      if (Array.isArray(compare) && compare.length) obj.compare = compare;
      const words = parseJsonSafe(r[8], null);
      if (Array.isArray(words) && words.length) obj.words = words;
      if (Object.keys(obj).length > 0) {
        customDetails[n] = obj;
      }
    }
  }

  // 2. 問題上書き・追加 (questionOverrides)
  const questionOverrides = [];
  if (shOverrides.getLastRow() > 1) {
    const rows = shOverrides.getRange(2, 1, shOverrides.getLastRow() - 1, HEADERS.OVERRIDES.length).getValues();
    for (const r of rows) {
      const n = Number(r[0]);
      if (!n || isNaN(n)) continue;
      const type = String(r[1] || 'choice').trim();
      const q = {
        n: n,
        type: type,
        stem: String(r[2] || ''),
        why: String(r[7] || ''),
      };
      if (type === 'choice') {
        q.opts = parseJsonSafe(r[3], []);
        q.key = Number(r[4] || 0);
      } else {
        q.answer = String(r[5] || '');
        q.aliases = parseJsonSafe(r[6], []);
      }
      questionOverrides.push(q);
    }
  }

  // 3. メモ・お気に入り (notes, stars, askQueue)
  const notes = {};
  const stars = {};
  const askQueue = [];
  if (shNotes.getLastRow() > 1) {
    const rows = shNotes.getRange(2, 1, shNotes.getLastRow() - 1, HEADERS.NOTES.length).getValues();
    for (const r of rows) {
      const n = String(r[0] || '').trim();
      if (!n) continue;
      const isStar = r[1] === true || String(r[1]).toUpperCase() === 'TRUE';
      const memo = String(r[2] || '');
      const isAsk = r[3] === true || String(r[3]).toUpperCase() === 'TRUE';
      if (isStar) stars[n] = true;
      if (memo.trim()) notes[n] = memo;
      if (isAsk) askQueue.push(Number(n));
    }
  }

  // 4. 学習履歴 (history)
  const history = [];
  if (shHistory.getLastRow() > 1) {
    const rows = shHistory.getRange(2, 1, shHistory.getLastRow() - 1, HEADERS.HISTORY.length).getValues();
    for (const r of rows) {
      const id = String(r[0] || '').trim();
      if (!id) continue;
      const rawVal = r[3];
      const numVal = rawVal !== '' && !isNaN(Number(rawVal)) ? Number(rawVal) : rawVal;
      history.push({
        id: id,
        n: Number(r[1]),
        ok: r[2] === true || String(r[2]).toUpperCase() === 'TRUE',
        value: rawVal === '' ? null : numVal,
        date: r[4] instanceof Date ? r[4].toISOString() : String(r[4] || ''),
        seconds: Number(r[5] || 0),
        session: String(r[6] || ''),
        source: String(r[7] || 'tracker'),
      });
    }
  }

  // 5. セッション・設定 (sessions, dailyGoal)
  const sessions = [];
  let dailyGoal = 20;
  if (shSettings.getLastRow() > 1) {
    const rows = shSettings.getRange(2, 1, shSettings.getLastRow() - 1, HEADERS.SETTINGS.length).getValues();
    for (const r of rows) {
      const kind = String(r[0] || '').trim();
      if (kind === 'setting' && String(r[1]) === 'dailyGoal') {
        const g = Number(r[2]);
        if (g > 0) dailyGoal = g;
      } else if (kind === 'session' && String(r[1] || '').trim()) {
        sessions.push({
          id: String(r[1]),
          label: String(r[2] || ''),
          date: r[3] instanceof Date ? r[3].toISOString() : String(r[3] || ''),
          total: Number(r[4] || 0),
        });
      }
    }
  }

  return {
    schema: 1,
    customDetails: customDetails,
    questionOverrides: questionOverrides,
    notes: notes,
    stars: stars,
    askQueue: askQueue.sort((a, b) => a - b),
    history: history,
    sessions: sessions,
    dailyGoal: dailyGoal,
  };
}

function mergeAndWrite(ss, incoming) {
  const nowIso = new Date().toISOString();
  const existing = readAllData(ss);

  // 1. Merge customDetails (keep all Gemini-added rows; newer updatedAt wins on conflict)
  const mergedDetails = { ...existing.customDetails };
  if (incoming.customDetails && typeof incoming.customDetails === 'object') {
    for (const [k, v] of Object.entries(incoming.customDetails)) {
      if (!v || typeof v !== 'object') continue;
      const cur = mergedDetails[k];
      if (!cur) {
        mergedDetails[k] = v;
      } else {
        const curTime = Date.parse(cur.updatedAt || '') || 0;
        const incTime = Date.parse(v.updatedAt || '') || 0;
        if (incTime > curTime) {
          mergedDetails[k] = v;
        }
      }
    }
  }
  const detailRows = Object.keys(mergedDetails)
    .sort((a, b) => Number(a) - Number(b))
    .map(k => {
      const d = mergedDetails[k];
      return [
        Number(k),
        d.updatedAt || nowIso,
        d.ja || '',
        d.why || '',
        d.steps ? JSON.stringify(d.steps) : '',
        d.structure ? JSON.stringify(d.structure) : '',
        d.options ? JSON.stringify(d.options) : '',
        d.compare ? JSON.stringify(d.compare) : '',
        d.words ? JSON.stringify(d.words) : '',
      ];
    });
  const shDetails = ensureSheet(ss, SHEET_NAMES.DETAILS, HEADERS.DETAILS);
  if (shDetails.getLastRow() > 1) {
    shDetails.getRange(2, 1, shDetails.getLastRow() - 1, HEADERS.DETAILS.length).clearContent();
  }
  if (detailRows.length > 0) {
    shDetails.getRange(2, 1, detailRows.length, HEADERS.DETAILS.length).setValues(detailRows);
  }

  // 2. Merge notes, stars, askQueue
  const mergedNotes = { ...existing.notes, ...(incoming.notes || {}) };
  const mergedStars = { ...existing.stars };
  if (incoming.stars && typeof incoming.stars === 'object') {
    for (const [k, v] of Object.entries(incoming.stars)) {
      if (v) mergedStars[k] = true;
      else delete mergedStars[k];
    }
  }
  // Remove explicitly cleared notes
  if (incoming.notes && typeof incoming.notes === 'object') {
    for (const [k, v] of Object.entries(incoming.notes)) {
      if (!String(v || '').trim()) delete mergedNotes[k];
    }
  }
  const askSet = new Set(Array.isArray(incoming.askQueue) ? incoming.askQueue.map(Number) : existing.askQueue);
  const allNoteKeys = new Set([
    ...Object.keys(mergedNotes),
    ...Object.keys(mergedStars),
    ...[...askSet].map(String),
  ]);
  const noteRows = [...allNoteKeys]
    .filter(k => mergedNotes[k] || mergedStars[k] || askSet.has(Number(k)))
    .sort((a, b) => Number(a) - Number(b))
    .map(k => [
      Number(k),
      Boolean(mergedStars[k]),
      mergedNotes[k] || '',
      askSet.has(Number(k)),
      nowIso,
    ]);
  const shNotes = ensureSheet(ss, SHEET_NAMES.NOTES, HEADERS.NOTES);
  if (shNotes.getLastRow() > 1) {
    shNotes.getRange(2, 1, shNotes.getLastRow() - 1, HEADERS.NOTES.length).clearContent();
  }
  if (noteRows.length > 0) {
    shNotes.getRange(2, 1, noteRows.length, HEADERS.NOTES.length).setValues(noteRows);
  }

  // 3. Append new history records (deduplicated by id)
  if (Array.isArray(incoming.history) && incoming.history.length > 0) {
    const existingIds = new Set(existing.history.map(h => h.id));
    const newHistRows = [];
    for (const h of incoming.history) {
      if (!h || !h.id || existingIds.has(h.id)) continue;
      existingIds.add(h.id);
      newHistRows.push([
        String(h.id),
        Number(h.n),
        Boolean(h.ok),
        h.value === null || h.value === undefined ? '' : h.value,
        String(h.date || ''),
        Number(h.seconds || 0),
        String(h.session || ''),
        String(h.source || 'tracker'),
      ]);
    }
    if (newHistRows.length > 0) {
      const shHistory = ensureSheet(ss, SHEET_NAMES.HISTORY, HEADERS.HISTORY);
      shHistory.getRange(shHistory.getLastRow() + 1, 1, newHistRows.length, HEADERS.HISTORY.length).setValues(newHistRows);
    }
  }

  // 4. Merge sessions & dailyGoal
  const sessionMap = new Map();
  for (const s of existing.sessions) sessionMap.set(s.id, s);
  if (Array.isArray(incoming.sessions)) {
    for (const s of incoming.sessions) {
      if (s && s.id && !sessionMap.has(s.id)) sessionMap.set(s.id, s);
    }
  }
  const goal = (incoming.dailyGoal && Number(incoming.dailyGoal) > 0)
    ? Number(incoming.dailyGoal)
    : existing.dailyGoal;

  const settingRows = [
    ['setting', 'dailyGoal', goal, '', '', nowIso],
    ['setting', 'lastSyncedAt', nowIso, '', '', nowIso],
    ...[...sessionMap.values()].map(s => [
      'session',
      String(s.id),
      String(s.label || ''),
      String(s.date || ''),
      Number(s.total || 0),
      nowIso,
    ]),
  ];
  const shSettings = ensureSheet(ss, SHEET_NAMES.SETTINGS, HEADERS.SETTINGS);
  if (shSettings.getLastRow() > 1) {
    shSettings.getRange(2, 1, shSettings.getLastRow() - 1, HEADERS.SETTINGS.length).clearContent();
  }
  shSettings.getRange(2, 1, settingRows.length, HEADERS.SETTINGS.length).setValues(settingRows);

  return readAllData(ss);
}

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    if (!checkAuth(params.key)) {
      return jsonResponse({ ok: false, error: 'Invalid sync key' });
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const action = String(params.action || 'pull');
    if (action === 'ping') {
      return jsonResponse({
        ok: true,
        message: 'Connected',
        sheetName: ss.getName(),
        syncedAt: new Date().toISOString(),
      });
    }
    const data = readAllData(ss);
    return jsonResponse({
      ok: true,
      syncedAt: new Date().toISOString(),
      data: data,
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const body = e && e.postData && e.postData.contents ? JSON.parse(e.postData.contents) : {};
    if (!checkAuth(body.key)) {
      return jsonResponse({ ok: false, error: 'Invalid sync key' });
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const merged = mergeAndWrite(ss, body.data || {});
    return jsonResponse({
      ok: true,
      syncedAt: new Date().toISOString(),
      data: merged,
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}
