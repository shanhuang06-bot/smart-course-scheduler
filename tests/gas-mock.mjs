// 最小的 Apps Script 模擬環境：讓 Code.gs 能在 Node 裡執行，並記錄試算表讀取次數。
import fs from 'node:fs';
import vm from 'node:vm';
import crypto from 'node:crypto';

const source = fs.readFileSync(new URL('../smart-course-scheduler/Code.gs', import.meta.url), 'utf8');

const colToNum = (letters) => [...letters].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);

export function createEnv(sheetsData = {}, code = source) {
  const stats = { reads: 0, mails: [], fetches: [], failMail: false };
  let now = Date.now();

  class Range {
    constructor(sheet, r, c, nr = 1, nc = 1) { Object.assign(this, { sheet, r, c, nr, nc }); }
    getValues() {
      stats.reads++;
      return Array.from({ length: this.nr }, (_, i) =>
        Array.from({ length: this.nc }, (_, j) => this.sheet.rows[this.r - 1 + i]?.[this.c - 1 + j] ?? ''));
    }
    getDisplayValues() { return this.getValues().map((row) => row.map(String)); }
    getValue() { return this.getValues()[0][0]; }
    setValues(values) {
      values.forEach((row, i) => row.forEach((v, j) => {
        const target = (this.sheet.rows[this.r - 1 + i] ??= []);
        target[this.c - 1 + j] = v;
      }));
      return this;
    }
    setValue(v) { return this.setValues(Array.from({ length: this.nr }, () => Array(this.nc).fill(v))); }
    clearContent() { return this.setValue(''); }
    getRow() { return this.r; }
    getColumn() { return this.c; }
    getLastRow() { return this.r + this.nr - 1; }
    getLastColumn() { return this.c + this.nc - 1; }
    getSheet() { return this.sheet; }
    getBackground() { return this.getBackgrounds()[0][0]; }
    getFontColor() { return this.getBackgrounds()[0][0]; }
    getBackgrounds() { stats.reads++; return Array.from({ length: this.nr }, () => Array(this.nc).fill('')); }
    getFontColors() { return this.getBackgrounds(); }
  }
  // 沒模擬到的格式化方法（顏色、字型…）一律略過
  const chain = (obj) => new Proxy(obj, {
    get(t, k, self) {
      if (typeof t[k] === 'function') return (...args) => { const out = t[k](...args); return out === t ? self : out; };
      if (k in t) return t[k];
      return typeof k === 'string' && /^(set|auto|merge|insert|clear)/.test(k) ? () => self : undefined;
    },
  });

  class Sheet {
    constructor(name, rows) { this.name = name; this.rows = rows; }
    getName() { return this.name; }
    getTabColor() { return null; }
    getLastRow() { return this.rows.findLastIndex((r) => r?.some((v) => v !== '' && v != null)) + 1; }
    getLastColumn() { return Math.max(0, ...this.rows.map((r) => (r ?? []).findLastIndex((v) => v !== '' && v != null) + 1)); }
    getMaxRows() { return 1000; }
    getMaxColumns() { return 1000; }
    getRange(r, c, nr, nc) {
      if (typeof r === 'string') {
        const [, c1, r1, c2 = c1, r2 = r1] = r.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/);
        return chain(new Range(this, +r1, colToNum(c1), r2 - r1 + 1, colToNum(c2) - colToNum(c1) + 1));
      }
      return chain(new Range(this, r, c, nr, nc));
    }
    getDataRange() { return this.getRange(1, 1, Math.max(1, this.getLastRow()), Math.max(1, this.getLastColumn())); }
    appendRow(row) { this.rows[this.getLastRow()] = [...row]; return this; }
    deleteRow(r) { this.rows.splice(r - 1, 1); }
    deleteRows(r, n) { this.rows.splice(r - 1, n); }
  }

  const sheets = Object.entries(sheetsData).map(([n, rows]) => chain(new Sheet(n, rows)));
  const ss = {
    getId: () => 'main', getUrl: () => 'https://example.test/sheet',
    getSpreadsheetTimeZone: () => 'Asia/Taipei', setSpreadsheetTimeZone() {},
    getSheets: () => sheets,
    getSheetByName: (n) => sheets.find((s) => s.getName() === n) ?? null,
    insertSheet: (n) => { const s = chain(new Sheet(n, [])); sheets.push(s); return s; },
  };

  const cacheMap = new Map();
  const cache = {
    get: (k) => { const e = cacheMap.get(k); return e && e.until > now ? e.v : null; },
    put: (k, v, ttl = 600) => {
      if (k.length > 250 || Buffer.byteLength(v) > 100 * 1024) throw new Error('Argument too large');
      cacheMap.set(k, { v, until: now + ttl * 1000 });
    },
    getAll: (keys) => Object.fromEntries(keys.map((k) => [k, cache.get(k)]).filter(([, v]) => v !== null)),
    putAll: (o, ttl) => Object.entries(o).forEach(([k, v]) => cache.put(k, v, ttl)),
    remove: (k) => cacheMap.delete(k),
  };

  const propMap = new Map();
  const props = {
    getProperty: (k) => propMap.get(k) ?? null, setProperty: (k, v) => propMap.set(k, v),
    deleteProperty: (k) => propMap.delete(k), getKeys: () => [...propMap.keys()],
    getProperties: () => Object.fromEntries(propMap), setProperties: (o) => Object.entries(o).forEach(([k, v]) => propMap.set(k, v)),
  };

  let triggers = [];
  // 跟真實環境一樣不可重入：同一把鎖沒釋放就再拿會失敗
  const makeLock = () => {
    let locked = false;
    return {
      waitLock() { if (locked) throw new Error('Lock timeout'); locked = true; },
      tryLock() { if (locked) return false; return (locked = true); },
      releaseLock() { locked = false; },
    };
  };
  const scriptLock = makeLock();
  const userLock = makeLock();
  const bytes = (b) => Buffer.from(b);

  const context = vm.createContext({
    console,
    Logger: { log() {} },
    SpreadsheetApp: { getActiveSpreadsheet: () => ss, flush() {}, getUi() { throw new Error('no UI in web app'); } },
    CacheService: { getScriptCache: () => cache },
    PropertiesService: { getScriptProperties: () => props, getDocumentProperties: () => props, getUserProperties: () => props },
    LockService: { getScriptLock: () => scriptLock, getUserLock: () => userLock },
    LanguageApp: { translate: (s) => s },
    Session: { getScriptTimeZone: () => 'Asia/Taipei' },
    Utilities: {
      getUuid: () => crypto.randomUUID(), formatDate: (d) => d.toISOString(), sleep() {},
      newBlob: (text) => ({ getBytes: () => [...Buffer.from(text)] }),
      computeHmacSha256Signature: (value, key) => [...crypto.createHmac('sha256', bytes(key)).update(bytes(value)).digest()],
      base64Encode: (b) => bytes(b).toString('base64'),
    },
    UrlFetchApp: {
      fetch: (url, options) => {
        stats.fetches.push({ url, options });
        return { getResponseCode: () => 500, getContentText: () => '{}' };
      },
    },
    GmailApp: {
      getAliases: () => [],
      sendEmail(to, subject, body) { if (stats.failMail) throw new Error('mail down'); stats.mails.push({ to, subject, body }); },
    },
    ScriptApp: {
      getProjectTriggers: () => [...triggers],
      deleteTrigger: (t) => { triggers = triggers.filter((x) => x !== t); },
      newTrigger: (fn) => {
        const b = { timeBased: () => b, after: () => b, everyHours: () => b, create: () => { triggers.push({ getHandlerFunction: () => fn }); } };
        return b;
      },
    },
    HtmlService: {
      XFrameOptionsMode: {},
      createHtmlOutputFromFile: () => { const o = { setTitle: () => o, setXFrameOptionsMode: () => o }; return o; },
    },
  });
  vm.runInContext(code, context);

  return {
    gas: context, stats, props,
    sheet: (n) => ss.getSheetByName(n),
    triggerNames: () => triggers.map((t) => t.getHandlerFunction()),
    advance: (seconds) => { now += seconds * 1000; },
  };
}
