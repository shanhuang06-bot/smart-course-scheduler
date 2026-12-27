import test from 'node:test';
import assert from 'node:assert/strict';
import { createEnv } from './gas-mock.mjs';

const PASSWORD = 'a-strong-password';
const STUDENT = '王小明-0912345678';
const HEADER = ['Name-Phone', 'Gmail', 'c', 'd', 'e', 'f', 'g', 'h', '信件中英文'];

const ymd = (d) => `${d.getFullYear()}/${d.getMonth() + 1}/${d.getDate()}`;
const daysFromNow = (n) => { const d = new Date(); d.setDate(d.getDate() + n); return d; };

function setup({ password = PASSWORD, stopDate = '' } = {}) {
  const config = Array.from({ length: 32 }, () => ['', '']);
  config[0][1] = ymd(daysFromNow(3));
  config[1][1] = ymd(daysFromNow(9));
  config[16][1] = stopDate;
  config[18][1] = password;
  const env = createEnv({
    Config: config,
    'Registration Successful': [HEADER, [STUDENT, 'ming@example.com', false, false, 24, 0, true, '', '中文']],
    'Pending Review': [['時間', '姓名-電話', 'Gmail']],
    CoursePricing: [['EN', 'ZH', 'Price'], ['Math', '數學', 500], ['English (Advanced)', '英文(進階)', 600]],
  });
  const table = env.gas.getTimetableDataForJson();
  assert.equal(table.success, true, table.error);
  const slot = (r, c) => `${table.headers[c].replace('星期', '週')} ${table.timeSlots[r]}`;
  const form = (extra = {}) => ({
    name: STUDENT, email: 'ming@example.com', classType: '數學 ($500/hr)', slots: slot(0, 0), clientTime: new Date().toISOString(), ...extra,
  });
  return { ...env, form, slot };
}

test('學生查詢：只有完整的姓名-電話查得到', () => {
  const { gas } = setup();
  for (const partial of ['王小明0', '王小明-0912', '王小明-091234567']) {
    const res = gas.verifyApprovedStudent(partial);
    assert.equal(res.success, false);
    assert.doesNotMatch(JSON.stringify(res), /0912345678|example\.com/);
  }
  assert.equal(gas.verifyApprovedStudent('王小明 0912345678').email, 'ming@example.com');
});

test('公開課表不含學生姓名電話，但保留人數與課名括號', () => {
  const { gas, sheet } = setup();
  const master = sheet('MasterTimetable');
  master.getRange(2, 2).setValue('客滿 (王小明-0912345678)');
  master.getRange(3, 2).setValue('數學 (王小明-0912345678) / 英文(進階) (李小華-0922333444)');
  master.getRange(4, 2).setValue('英文(進階) (李小華-0922333444)');
  gas.syncWeeklyStatus(false);
  const res = gas.getTimetableDataForJson();
  assert.doesNotMatch(JSON.stringify(res), /王小明|李小華|0912345678|0922333444/);
  assert.equal(res.matrix[0][0], '客滿');
  assert.equal(res.matrix[2][0], '英文(進階)');
  const names = ['數學', '英文(進階)'];
  assert.equal(gas.stripNamesFromPublicCell_('英文(進階) (3人)', names), '英文(進階) (3人)');
  assert.equal(gas.stripNamesFromPublicCell_('數學 ($500/hr)', names), '數學 ($500/hr)');
});

test('公開課表：設定人數上限時只回傳人數，不回傳選課名單', () => {
  const { gas, sheet, form } = setup();
  sheet('Config').getRange(9, 2).setValue('數學');
  sheet('Config').getRange(10, 2).setValue(5);
  assert.equal(gas.submitSignupFromWeb(form()).status, 'success');
  const res = gas.getTimetableDataForJson();
  assert.equal(res.courseCapacityStatus[0].count, 1);
  assert.doesNotMatch(JSON.stringify(res), /王小明|0912345678/);
});

test('行事曆共用與讀信排程開關不開放給網頁呼叫', () => {
  const { gas } = setup();
  assert.equal(typeof gas.shareStudentCalendar, 'undefined');
  assert.equal(typeof gas.setupHourlyGmailAiTrigger, 'undefined');
});

test('教師模式：沒有登入 token 不能跳過停止選課日', () => {
  const { gas, form, sheet } = setup({ stopDate: ymd(daysFromNow(-1)) });
  assert.equal(gas.submitSignupFromWeb(form()).status, 'error');
  for (const fake of [{ email: 'teacher' }, { isTeacherOverride: true }, { email: 'teacher', adminToken: 'guess' }]) {
    assert.equal(gas.submitSignupFromWeb(form(fake)).status, 'error');
  }
  assert.ok(!sheet('Signups') || sheet('Signups').getLastRow() <= 1);

  const { token } = gas.verifyTeacherPassword(PASSWORD);
  const ok = gas.submitSignupFromWeb(form({ email: 'teacher', adminToken: token }));
  assert.equal(ok.status, 'success');
  assert.doesNotMatch(JSON.stringify(ok), new RegExp(token));
});

test('管理員密碼：admin123 停用、空白會換成隨機密碼', () => {
  assert.equal(setup({ password: 'admin123' }).gas.verifyTeacherPassword('admin123').success, false);

  const blank = setup({ password: '' });
  const generated = blank.sheet('Config').getRange('B19').getValue();
  assert.match(generated, /^[0-9a-f]{16}$/);
  assert.equal(blank.gas.verifyTeacherPassword('admin123').success, false);
  assert.equal(blank.gas.verifyTeacherPassword(generated).success, true);

  const { gas } = setup();
  assert.equal(gas.saveConfigSettingsFromAdmin(PASSWORD, { adminPassword: 'admin123' }).success, false);
});

test('管理員密碼：輸錯 10 次後鎖定，任何入口都不能繼續猜', () => {
  const { gas, advance } = setup();
  const { token } = gas.verifyTeacherPassword(PASSWORD);
  // 過期 token 不算猜密碼
  for (let i = 0; i < 20; i++) gas.validateAdminSessionToken('00000000-0000-0000-0000-000000000000');
  assert.equal(gas.verifyTeacherPassword(PASSWORD).success, true);

  for (let i = 0; i < 10; i++) gas.getTeacherHabitsFromCurrentMaster('wrong' + i);
  assert.equal(gas.verifyTeacherPassword(PASSWORD).success, false);
  assert.equal(gas.validateAdminSessionToken(token).valid, true, '已登入的老師不受影響');
  advance(601);
  assert.equal(gas.verifyTeacherPassword(PASSWORD).success, true);
});

test('快取：重複讀課表不再讀試算表，選課後立即更新', () => {
  const { gas, stats, form, advance } = setup();
  stats.reads = 0;
  for (let i = 0; i < 1000; i++) gas.getTimetableDataForJson();
  assert.equal(stats.reads, 0);

  assert.equal(gas.submitSignupFromWeb(form()).status, 'success');
  assert.equal(gas.getTimetableDataForJson().statusMatrix[0][0], '數學 (1人)');

  stats.reads = 0;
  advance(61);
  gas.getTimetableDataForJson();
  assert.ok(stats.reads > 0, '60 秒後會重新讀取');
});

test('快取：超過 100KB 的中文課表會分段存放', () => {
  const { gas } = setup();
  const big = { success: true, text: '課'.repeat(200000) };
  gas.writeTimetableCache_(big);
  assert.equal(gas.readTimetableCache_().text, big.text);
});

test('收據佇列：選課時不寄信，背景寄到註冊信箱', () => {
  const { gas, stats, form, slot, triggerNames, props } = setup();
  gas.submitSignupFromWeb(form({ email: 'attacker@example.net' }));
  gas.submitSignupFromWeb(form({ slots: slot(1, 0) }));
  assert.equal(stats.mails.length, 0);
  assert.deepEqual(triggerNames().filter((n) => n === 'processReceiptQueue').length, 1);

  gas.processReceiptQueue();
  assert.deepEqual(stats.mails.map((m) => m.to), ['ming@example.com', 'ming@example.com']);
  assert.match(stats.mails[0].body, /數學 \(\$500\/hr\)/);
  assert.ok(!triggerNames().includes('processReceiptQueue'));
  assert.equal(props.getKeys().filter((k) => k.startsWith('RECEIPT_QUEUE_')).length, 0);
});

test('收據佇列：寄送失敗最多嘗試 3 次', () => {
  const { gas, stats, form, triggerNames } = setup();
  gas.submitSignupFromWeb(form());
  stats.failMail = true;
  gas.processReceiptQueue();
  assert.ok(triggerNames().includes('processReceiptQueue'));
  gas.processReceiptQueue();
  gas.processReceiptQueue();
  assert.ok(!triggerNames().includes('processReceiptQueue'));
});

test('批次核准：不重複加入，名單讀取次數不隨人數增加', () => {
  const readsFor = (n) => {
    const { gas, sheet, stats } = setup();
    for (let i = 0; i < n; i++) sheet('Pending Review').appendRow(['t', `學生${i}-0900`, 'a@example.com']);
    sheet('Pending Review').appendRow(['t', '學生0 0900', 'a@example.com']);
    sheet('Pending Review').appendRow(['t', STUDENT, 'a@example.com']);
    stats.reads = 0;
    assert.equal(gas.approveAllPendingFromAdmin(PASSWORD).count, n);
    return stats.reads;
  };
  assert.equal(readsFor(50), readsFor(2));
});

test('學費：竄改網頁送來的單價無效，一律用課程價目表', () => {
  const { gas, sheet, form, slot } = setup();
  for (const [i, fake] of ['數學 ($1/hr)', '數學 $1', '數學 （$1/hr）'].entries()) {
    assert.equal(gas.submitSignupFromWeb(form({ classType: fake, slots: slot(i, 0) })).status, 'success');
  }
  assert.equal(sheet('StudentBilling').getRange(2, 5).getValue(), 1500);
  assert.equal(typeof gas.calculateStudentBilling, 'undefined', '計費不開放給網頁呼叫');
});

test('讀取次數：選課、課表、查詢都不能悄悄變多', () => {
  const { gas, stats, form } = setup();
  const reads = (fn) => { gas.clearSheetSnapshots_(); stats.reads = 0; fn(); return stats.reads; };
  assert.ok(reads(() => gas.submitSignupFromWeb(form())) <= 11);
  gas.clearTimetableCache_();
  assert.ok(reads(() => gas.getTimetableDataForJson()) <= 10);
  assert.ok(reads(() => gas.searchStudentData(STUDENT, false)) <= 5);
});

test('行事曆：選課只排背景同步，多次變動只排一次', () => {
  const { gas, sheet, form, slot, triggerNames } = setup();
  const pending = () => triggerNames().filter((n) => n === 'processCalendarSync').length;
  gas.submitSignupFromWeb(form());
  assert.equal(pending(), 0, '沒開啟行事曆就不排');

  sheet('Config').getRange('B12').setValue('teacher@example.com');
  sheet('Config').getRange('B13').setValue(true);
  gas.submitSignupFromWeb(form({ slots: slot(1, 0) }));
  gas.submitSignupFromWeb(form({ slots: slot(2, 0) }));
  assert.equal(pending(), 1);
  gas.processCalendarSync();
  assert.equal(pending(), 0);
});

test('密碼：第一次登入後試算表不留明文，只存雜湊', () => {
  const { gas, sheet, props } = setup();
  assert.equal(gas.verifyTeacherPassword('wrong').success, false);
  assert.equal(gas.verifyTeacherPassword(PASSWORD).success, true);
  const everything = () => JSON.stringify(sheet('Config').getDataRange().getValues()) + JSON.stringify(props.getProperties());
  assert.ok(!everything().includes(PASSWORD));
  assert.equal(gas.verifyTeacherPassword(PASSWORD).success, true);
  assert.equal(gas.verifyTeacherPassword('wrong').success, false);
  assert.equal(gas.verifyTeacherPassword(gas.SECRET_SAVED_NOTE_).success, false, '提示文字不能當密碼');

  gas.saveConfigSettingsFromAdmin(PASSWORD, { adminPassword: 'second-password' });
  assert.ok(!everything().includes('second-password'));
  assert.equal(gas.verifyTeacherPassword(PASSWORD).success, false);
  assert.equal(gas.verifyTeacherPassword('second-password').success, true);
});

test('密碼：在試算表直接輸入新密碼可重設，清空儲存格不會讓密碼失效', () => {
  const { gas, sheet } = setup();
  gas.verifyTeacherPassword(PASSWORD);
  const cell = sheet('Config').getRange('B19');
  cell.setValue('typed-in-sheet');
  gas.onEdit({ range: cell });
  assert.equal(cell.getValue(), gas.SECRET_SAVED_NOTE_);
  assert.equal(gas.verifyTeacherPassword('typed-in-sheet').success, true);
  assert.equal(gas.verifyTeacherPassword(PASSWORD).success, false);

  cell.setValue('');
  gas.onEdit({ range: cell });
  assert.equal(cell.getValue(), gas.SECRET_SAVED_NOTE_);
  assert.equal(gas.verifyTeacherPassword('typed-in-sheet').success, true);
});

test('Gemini 金鑰：移出試算表、不放在網址，清空即移除', () => {
  const { gas, sheet, stats, props } = setup();
  const cell = sheet('Config').getRange('B21');
  cell.setValue('AIza-test-key');
  gas.onEdit({ range: cell });
  assert.equal(cell.getValue(), gas.SECRET_SAVED_NOTE_);

  gas.parseSelectionWithGemini('我想上數學');
  assert.ok(stats.fetches.length > 0);
  for (const { url, options } of stats.fetches) {
    assert.ok(!url.includes('AIza-test-key'));
    assert.equal(options.headers['x-goog-api-key'], 'AIza-test-key');
  }

  gas.saveConfigSettingsFromAdmin(PASSWORD, { clearGeminiApiKey: true });
  assert.equal(gas.getGeminiApiKey_(), '');
  assert.equal(props.getProperty('GEMINI_API_KEY'), null);
});
