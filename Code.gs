/**
 * ============================================================================
 * My Expense Planner — Google Apps Script Backend + LINE OA Reminder Engine
 * Version: 2.0-LINE
 * Target Spreadsheet: My_Expense_Planner (1Aov2DOmCRpxNK1nr8J6ID0G8j6aYrZZDV1lP1Wx8u_I)
 *
 * ฟีเจอร์หลัก:
 * 1. แจ้งเตือนผ่าน LINE OA (Messaging API) อัตโนมัติรอบ 08:00 น. และเตือนซ้ำ 18:00 น. (เฉพาะรายการที่ยังค้างจ่าย)
 *    - วันที่ 1 : ค่าบ้าน, ค่าเน็ต 3BB, ค่าโทรศัพท์รายเดือน
 *    - วันที่ 19: ค่าน้ำ
 *    - วันที่ 25: หนี้, ค่าไฟฟ้า, ค่า Shopee
 * 2. ซิงก์ข้อมูล 2 ทางกับหน้าเว็บ (index.html) และอัปเดตทุกแท็บสรุปใน Google Sheets อัตโนมัติ
 * 3. บันทึกประวัติการส่ง LINE ลงแท็บ "แจ้งเตือน_LINE" และป้องกันการส่งซ้ำในรอบเดียวกัน
 * ============================================================================
 */

// ==================== ตั้งค่าหลัก (แก้ไขได้ที่นี่ หรือบันทึกผ่านหน้าเว็บ) ====================
const SPREADSHEET_ID = '1Aov2DOmCRpxNK1nr8J6ID0G8j6aYrZZDV1lP1Wx8u_I';
const LINE_CHANNEL_ACCESS_TOKEN = ''; // ใส่ Channel Access Token จาก LINE Developers
const LINE_USER_ID = '';              // ใส่ User ID / Group ID หรือปล่อยว่างเพื่อส่งแบบ Broadcast
const DEFAULT_PRIMARY_HOUR = 8;       // รอบเช้า 08:00 น.
const DEFAULT_REPEAT_HOUR = 18;       // รอบเตือนซ้ำ 18:00 น. (หากยังไม่ได้ติ๊กจ่าย)
const TIMEZONE = 'Asia/Bangkok';
const APP_VERSION = '2.0-LINE';

const SHEET_APP_DB = 'AppDatabase';
const SHEET_SUMMARY = 'สรุปรายจ่ายรวม';
const SHEET_MATRIX = 'ตารางสรุปรายเดือน';
const SHEET_LINE = 'แจ้งเตือน_LINE';
const LOG_BANNER_PREFIX = '📜 ประวัติการส่งแจ้งเตือน LINE OA';

// ==================== เมนูใน Google Sheets ====================
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('💸 แจ้งเตือนรายจ่าย LINE')
      .addItem('⏰ ตั้งเวลาแจ้งเตือนอัตโนมัติ (08:00 & 18:00)', 'setupExpenseLineTriggers')
      .addItem('🔔 ทดสอบส่งข้อความเข้า LINE', 'sendTestLineFromMenu')
      .addItem('📨 ตรวจสอบและแจ้งเตือนของวันนี้ทันที', 'runManualTodayReminderFromMenu')
      .addSeparator()
      .addItem('🧪 ทดสอบแจ้งเตือนจำลอง: วันที่ 1 (บ้าน/เน็ต/โทร)', 'testReminderDay1')
      .addItem('🧪 ทดสอบแจ้งเตือนจำลอง: วันที่ 19 (ค่าน้ำ)', 'testReminderDay19')
      .addItem('🧪 ทดสอบแจ้งเตือนจำลอง: วันที่ 25 (หนี้/ไฟ/Shopee)', 'testReminderDay25')
      .addSeparator()
      .addItem('🔄 ซิงก์ตารางทุกแท็บจาก AppDatabase', 'syncAllSheetsFromMenu')
      .addToUi();
  } catch (err) {
    Logger.log('onOpen skipped: ' + err);
  }
}

// ==================== Trigger หลักสำหรับรันอัตโนมัติ ====================
function setupExpenseLineTriggers() {
  const ss = getTargetSpreadsheet_();
  const state = loadStateFromSheet_(ss);
  const cfg = getReminderConfig_(state);
  const primaryHour = clampHour_(cfg.primaryHour, DEFAULT_PRIMARY_HOUR);
  const repeatHour = clampHour_(cfg.repeatHour, DEFAULT_REPEAT_HOUR);
  const repeatEnabled = cfg.repeatIfUnpaid !== false;

  const existing = ScriptApp.getProjectTriggers();
  existing.forEach(function (t) {
    const fn = t.getHandlerFunction();
    if (fn === 'runMorningReminderTrigger' || fn === 'runEveningRepeatReminderTrigger') {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger('runMorningReminderTrigger')
    .timeBased()
    .everyDays(1)
    .atHour(primaryHour)
    .nearMinute(0)
    .inTimezone(TIMEZONE)
    .create();

  if (repeatEnabled) {
    ScriptApp.newTrigger('runEveningRepeatReminderTrigger')
      .timeBased()
      .everyDays(1)
      .atHour(repeatHour)
      .nearMinute(0)
      .inTimezone(TIMEZONE)
      .create();
  }

  const msg = repeatEnabled
    ? 'ตั้งเวลาแจ้งเตือนอัตโนมัติสำเร็จ: รอบเช้า ' + pad2_(primaryHour) + ':00 น. และรอบเตือนซ้ำ ' + pad2_(repeatHour) + ':00 น. (Asia/Bangkok)'
    : 'ตั้งเวลาแจ้งเตือนอัตโนมัติสำเร็จ: รอบเช้า ' + pad2_(primaryHour) + ':00 น. (Asia/Bangkok)';

  try {
    SpreadsheetApp.getUi().alert('✅ ' + msg);
  } catch (e) {}

  return {
    status: 'success',
    message: msg,
    triggers: getTriggerSummary_()
  };
}

function runMorningReminderTrigger() {
  return checkAndNotifyExpenses_({ slot: 'MORNING', force: false, isSimulation: false });
}

function runEveningRepeatReminderTrigger() {
  return checkAndNotifyExpenses_({ slot: 'EVENING', force: false, isSimulation: false });
}

// ==================== ฟังก์ชันสำหรับกดทดสอบจากเมนูใน Sheets ====================
function sendTestLineFromMenu() {
  const res = sendTestLineMessage_();
  showUiAlert_(res.status === 'success' ? '✅ ' + res.message : '❌ ' + res.message);
}

function runManualTodayReminderFromMenu() {
  const res = checkAndNotifyExpenses_({ slot: 'MANUAL', force: true, isSimulation: false });
  showUiAlert_((res.status === 'success' ? '✅ ' : '⚠️ ') + res.message);
}

function testReminderDay1() {
  const res = checkAndNotifyExpenses_({ slot: 'SIMULATION', targetDay: 1, force: true, isSimulation: true });
  showUiAlert_((res.status === 'success' ? '✅ ' : '⚠️ ') + res.message);
}

function testReminderDay19() {
  const res = checkAndNotifyExpenses_({ slot: 'SIMULATION', targetDay: 19, force: true, isSimulation: true });
  showUiAlert_((res.status === 'success' ? '✅ ' : '⚠️ ') + res.message);
}

function testReminderDay25() {
  const res = checkAndNotifyExpenses_({ slot: 'SIMULATION', targetDay: 25, force: true, isSimulation: true });
  showUiAlert_((res.status === 'success' ? '✅ ' : '⚠️ ') + res.message);
}

function syncAllSheetsFromMenu() {
  const ss = getTargetSpreadsheet_();
  const state = loadStateFromSheet_(ss);
  syncAllPresentationSheets_(ss, state);
  showUiAlert_('✅ ซิงก์ข้อมูลทุกแท็บเรียบร้อยแล้ว');
}

// ==================== Web App API (doGet / doPost) ====================
function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    const action = String(params.action || 'load').trim();
    const ss = getTargetSpreadsheet_();

    if (action === 'ping') {
      return jsonOutput_({
        status: 'success',
        version: APP_VERSION,
        spreadsheetId: ss.getId(),
        spreadsheetName: ss.getName(),
        lineConfigured: isLineConfigured_(),
        lineMode: getLineMode_(),
        triggers: getTriggerSummary_(),
        serverTime: formatNowThai_()
      });
    }

    if (action === 'testLine') {
      return jsonOutput_(sendTestLineMessage_());
    }

    if (action === 'checkReminders') {
      const targetDay = params.day ? Number(params.day) : null;
      const mode = String(params.mode || (targetDay ? 'day' : 'today')).trim();
      const force = params.force === '1' || params.force === 'true';
      const isSim = params.simulation === '1' || params.simulation === 'true';
      const targetYm = params.month ? String(params.month).trim() : null;
      const res = checkAndNotifyExpenses_({
        slot: isSim ? 'SIMULATION' : 'MANUAL',
        mode: mode,
        targetDay: targetDay,
        targetYm: targetYm,
        force: force,
        isSimulation: isSim
      });
      return jsonOutput_(res);
    }

    if (action === 'setupTriggers') {
      return jsonOutput_(setupExpenseLineTriggers());
    }

    // Default action: 'load'
    const state = loadStateFromSheet_(ss);
    return jsonOutput_({
      status: 'success',
      version: APP_VERSION,
      spreadsheetId: ss.getId(),
      spreadsheetUrl: ss.getUrl(),
      state: state,
      lineConfigured: isLineConfigured_(),
      lineMode: getLineMode_(),
      triggers: getTriggerSummary_(),
      recentLogs: readRecentLineLogs_(ss, 20),
      serverTime: formatNowThai_()
    });
  } catch (err) {
    return jsonOutput_({
      status: 'error',
      message: String(err && err.message ? err.message : err)
    });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return jsonOutput_({ status: 'error', message: 'ระบบกำลังบันทึกข้อมูลอยู่ กรุณาลองใหม่อีกครั้ง' });
  }
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    const action = String(body.action || 'saveState').trim();
    const ss = getTargetSpreadsheet_();

    if (action === 'saveState') {
      const incoming = normalizeState_(body.state || body);
      saveStateToAppDatabase_(ss, incoming);
      syncAllPresentationSheets_(ss, incoming);
      return jsonOutput_({
        status: 'success',
        version: APP_VERSION,
        message: 'บันทึกข้อมูลลง Google Sheets ทุกแท็บเรียบร้อยแล้ว',
        updatedAt: formatNowThai_(),
        state: incoming,
        lineConfigured: isLineConfigured_(),
        triggers: getTriggerSummary_()
      });
    }

    if (action === 'saveLineConfig') {
      const props = PropertiesService.getScriptProperties();
      if (typeof body.lineToken === 'string' && body.lineToken.trim()) {
        props.setProperty('LINE_CHANNEL_ACCESS_TOKEN', body.lineToken.trim());
      }
      if (typeof body.lineUserId === 'string') {
        props.setProperty('LINE_USER_ID', body.lineUserId.trim());
      }
      const state = loadStateFromSheet_(ss);
      if (body.reminderConfig) {
        state.reminderConfig = Object.assign(getReminderConfig_(state), body.reminderConfig);
        saveStateToAppDatabase_(ss, state);
        syncLineScheduleSheet_(ss, state);
      }
      let triggerInfo = getTriggerSummary_();
      if (body.setupTriggers) {
        const trigRes = setupExpenseLineTriggers();
        triggerInfo = trigRes.triggers;
      }
      return jsonOutput_({
        status: 'success',
        message: 'บันทึกการตั้งค่า LINE OA เรียบร้อยแล้ว',
        lineConfigured: isLineConfigured_(),
        lineMode: getLineMode_(),
        triggers: triggerInfo
      });
    }

    if (action === 'setupTriggers') {
      return jsonOutput_(setupExpenseLineTriggers());
    }

    if (action === 'testLine') {
      return jsonOutput_(sendTestLineMessage_());
    }

    if (action === 'sendReminderNow') {
      const res = checkAndNotifyExpenses_({
        slot: body.isSimulation ? 'SIMULATION' : (body.slot || 'MANUAL'),
        mode: body.mode || (body.targetDay ? 'day' : 'today'),
        targetDay: body.targetDay ? Number(body.targetDay) : null,
        targetYm: body.targetYm ? String(body.targetYm).trim() : null,
        force: true,
        isSimulation: Boolean(body.isSimulation)
      });
      res.recentLogs = readRecentLineLogs_(ss, 20);
      return jsonOutput_(res);
    }

    return jsonOutput_({ status: 'error', message: 'ไม่รู้จักคำสั่ง action: ' + action });
  } catch (err) {
    return jsonOutput_({
      status: 'error',
      message: String(err && err.message ? err.message : err)
    });
  } finally {
    lock.releaseLock();
  }
}

// ==================== ระบบตรวจสอบและแจ้งเตือน LINE OA ====================
function checkAndNotifyExpenses_(opts) {
  opts = opts || {};
  const ss = getTargetSpreadsheet_();
  const state = loadStateFromSheet_(ss);
  syncOverridesFromLineSheet_(ss, state);
  const cfg = getReminderConfig_(state);

  if (cfg.enabled === false && !opts.force) {
    return { status: 'success', sent: false, count: 0, message: 'ระบบแจ้งเตือนถูกปิดไว้ในการตั้งค่า' };
  }

  const now = new Date();
  const todayDateStr = Utilities.formatDate(now, TIMEZONE, 'yyyy-MM-dd');
  const currentYm = opts.targetYm || Utilities.formatDate(now, TIMEZONE, 'yyyy-MM');
  const todayDay = Number(Utilities.formatDate(now, TIMEZONE, 'd'));
  const targetDay = opts.targetDay ? Number(opts.targetDay) : todayDay;
  const mode = String(opts.mode || 'today');
  const slot = String(opts.slot || 'MANUAL').toUpperCase();

  // ป้องกันการส่งซ้ำในรอบอัตโนมัติ (MORNING / EVENING)
  const props = PropertiesService.getScriptProperties();
  const dedupeKey = 'LINE_SENT_' + todayDateStr + '_' + slot;
  if (!opts.force && !opts.isSimulation && (slot === 'MORNING' || slot === 'EVENING')) {
    if (props.getProperty(dedupeKey) === '1') {
      return { status: 'success', sent: false, skippedDuplicate: true, count: 0, message: 'รอบนี้ได้ส่งแจ้งเตือนวันนี้ไปแล้ว' };
    }
  }

  // คำนวณวันสุดท้ายของเดือนอ้างอิง (รองรับเดือนที่มี 28/29/30 วัน)
  const ymParts = currentYm.split('-');
  const yearNum = Number(ymParts[0]);
  const monthNum = Number(ymParts[1]);
  const lastDayOfMonth = new Date(yearNum, monthNum, 0).getDate();

  const doneMap = (state.doneByMonth && state.doneByMonth[currentYm]) ? state.doneByMonth[currentYm] : {};
  const actualMap = (state.actualByMonth && state.actualByMonth[currentYm]) ? state.actualByMonth[currentYm] : {};

  const dueItems = [];
  (state.items || []).forEach(function (item) {
    if (item.notifyEnabled === false) return;
    const idKey = String(item.id);
    const isPaid = Boolean(doneMap[idKey]);
    if (isPaid) return; // จ่ายแล้วข้ามอัตโนมัติ!

    const notifyDay = Number(item.notifyDay || parseDayFromLabel_(item.dueLabel) || 0);
    if (mode === 'unpaid_all') {
      dueItems.push(buildDueEntry_(item, actualMap[idKey], notifyDay));
    } else {
      if (notifyDay <= 0) return;
      const effectiveDay = Math.min(notifyDay, lastDayOfMonth);
      if (effectiveDay === targetDay) {
        dueItems.push(buildDueEntry_(item, actualMap[idKey], notifyDay));
      }
    }
  });

  if (dueItems.length === 0) {
    const emptyMsg = mode === 'unpaid_all'
      ? 'ไม่มีรายการค้างจ่ายในเดือน ' + currentYm + ' 🎉'
      : 'ไม่มีรายการค้างจ่ายที่ต้องแจ้งเตือนสำหรับวันที่ ' + targetDay + ' (เดือน ' + currentYm + ')';
    return {
      status: 'success',
      sent: false,
      count: 0,
      month: currentYm,
      targetDay: targetDay,
      message: emptyMsg
    };
  }

  const totalAmount = dueItems.reduce(function (acc, it) { return acc + it.amount; }, 0);
  const text = buildLineReminderText_({
    slot: slot,
    mode: mode,
    currentYm: currentYm,
    targetDay: targetDay,
    isSimulation: Boolean(opts.isSimulation),
    items: dueItems,
    totalAmount: totalAmount,
    repeatHour: clampHour_(cfg.repeatHour, DEFAULT_REPEAT_HOUR),
    repeatIfUnpaid: cfg.repeatIfUnpaid !== false
  });

  const lineRes = pushLineMessage_(text);
  const slotLabel = getSlotLabelThai_(slot, cfg);
  const itemNames = dueItems.map(function (it) { return it.name + ' (' + formatMoney_(it.amount) + ')'; }).join(', ');

  appendLineLog_(ss, {
    timestamp: formatNowThai_(),
    month: currentYm,
    slotLabel: slotLabel + (opts.isSimulation ? ' [จำลองวันที่ ' + targetDay + ']' : ''),
    count: dueItems.length,
    itemNames: itemNames,
    totalAmount: totalAmount,
    status: lineRes.status === 'success' ? '✅ ส่งสำเร็จ' : '❌ ส่งไม่สำเร็จ',
    detail: lineRes.message + (lineRes.mode ? ' (' + lineRes.mode + ')' : '')
  });

  if (lineRes.status === 'success' && !opts.isSimulation && (slot === 'MORNING' || slot === 'EVENING')) {
    props.setProperty(dedupeKey, '1');
  }

  return {
    status: lineRes.status,
    sent: lineRes.status === 'success',
    lineConfigured: isLineConfigured_(),
    lineMode: lineRes.mode || getLineMode_(),
    httpCode: lineRes.httpCode || 0,
    month: currentYm,
    targetDay: targetDay,
    count: dueItems.length,
    totalAmount: totalAmount,
    items: dueItems,
    previewText: text,
    message: lineRes.status === 'success'
      ? ('ส่งแจ้งเตือน LINE สำเร็จ ' + dueItems.length + ' รายการ (รวม ' + formatMoney_(totalAmount) + ' บาท)')
      : lineRes.message
  };
}

function buildDueEntry_(item, actualVal, notifyDay) {
  const hasActual = actualVal !== undefined && actualVal !== null && actualVal !== '' && !isNaN(Number(actualVal));
  const amount = hasActual ? Number(actualVal) : Number(item.budget || 0);
  return {
    id: item.id,
    name: item.name,
    category: item.category || '',
    notifyDay: notifyDay,
    amount: amount
  };
}

function buildLineReminderText_(ctx) {
  const dateLabel = formatThaiDayMonthYear_(ctx.currentYm, ctx.targetDay);
  const lines = [];

  if (ctx.slot === 'EVENING') {
    lines.push('⏰ แจ้งเตือนซ้ำรอบเย็น (' + pad2_(ctx.repeatHour) + ':00 น.) — ยังค้างจ่าย!');
    lines.push('📅 กำหนดวันที่ ' + dateLabel);
  } else if (ctx.mode === 'unpaid_all') {
    lines.push('📋 สรุปรายการรายจ่ายที่ยังค้างจ่ายทั้งหมด');
    lines.push('📅 ประจำเดือน ' + formatThaiMonthYear_(ctx.currentYm));
  } else if (ctx.isSimulation) {
    lines.push('🧪 [ทดสอบจำลอง] แจ้งเตือนจ่ายรายจ่ายประจำเดือน');
    lines.push('📅 รอบวันที่ ' + dateLabel);
  } else {
    lines.push('💸 แจ้งเตือนชำระรายจ่ายประจำเดือน');
    lines.push('📅 วันที่ ' + dateLabel + ' • รอบเช้า');
  }

  lines.push('━━━━━━━━━━━━━━━━');
  ctx.items.forEach(function (it, idx) {
    const dayTag = ctx.mode === 'unpaid_all' && it.notifyDay ? ' [วันที่ ' + it.notifyDay + ']' : '';
    lines.push((idx + 1) + '. ' + it.name + dayTag + ' — ' + formatMoney_(it.amount) + ' บาท');
  });
  lines.push('━━━━━━━━━━━━━━━━');
  lines.push('💰 รวมยอดค้างจ่าย: ' + formatMoney_(ctx.totalAmount) + ' บาท (' + ctx.items.length + ' รายการ)');

  if (ctx.slot === 'MORNING' && ctx.repeatIfUnpaid) {
    lines.push('✅ เมื่อจ่ายแล้วอย่าลืมติ๊กในเว็บ เพื่อปิดการเตือนซ้ำรอบ ' + pad2_(ctx.repeatHour) + ':00 น.');
  } else if (ctx.slot === 'EVENING') {
    lines.push('⚠️ กรุณาชำระและติ๊ก "จ่ายแล้ว" ในหน้าเว็บหลังโอนเรียบร้อยครับ');
  }

  return lines.join('\n');
}

function sendTestLineMessage_() {
  const ss = getTargetSpreadsheet_();
  const nowStr = formatNowThai_();
  const state = loadStateFromSheet_(ss);
  const cfg = getReminderConfig_(state);
  const text = [
    '✅ ทดสอบระบบแจ้งเตือน My Expense Planner สำเร็จ!',
    '🕒 เวลาทดสอบ: ' + nowStr + ' น.',
    '━━━━━━━━━━━━━━━━',
    '📅 รอบแจ้งเตือนรายเดือนที่ตั้งไว้:',
    '• วันที่ 1: ค่าบ้าน, ค่าเน็ต 3BB, ค่าโทรศัพท์รายเดือน',
    '• วันที่ 19: ค่าน้ำ',
    '• วันที่ 25: หนี้, ค่าไฟฟ้า, ค่า Shopee',
    '⏰ เวลาแจ้งเตือน: ' + pad2_(clampHour_(cfg.primaryHour, DEFAULT_PRIMARY_HOUR)) + ':00 น.' +
      (cfg.repeatIfUnpaid !== false ? ' (เตือนซ้ำ ' + pad2_(clampHour_(cfg.repeatHour, DEFAULT_REPEAT_HOUR)) + ':00 น. หากยังค้างจ่าย)' : '')
  ].join('\n');

  const res = pushLineMessage_(text);
  appendLineLog_(ss, {
    timestamp: nowStr,
    month: state.currentMonth || Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM'),
    slotLabel: '🔔 ทดสอบการเชื่อมต่อ',
    count: 0,
    itemNames: 'ทดสอบส่งข้อความ LINE OA',
    totalAmount: 0,
    status: res.status === 'success' ? '✅ ส่งสำเร็จ' : '❌ ส่งไม่สำเร็จ',
    detail: res.message + (res.mode ? ' (' + res.mode + ')' : '')
  });
  return res;
}

function pushLineMessage_(text) {
  const creds = getLineCredentials_();
  if (!creds.token) {
    return {
      status: 'error',
      httpCode: 0,
      mode: creds.mode,
      message: 'ยังไม่ได้ใส่ LINE_CHANNEL_ACCESS_TOKEN ใน Google Apps Script'
    };
  }

  const useBroadcast = (!creds.userId || creds.userId.toUpperCase() === 'BROADCAST');
  const url = useBroadcast
    ? 'https://api.line.me/v2/bot/message/broadcast'
    : 'https://api.line.me/v2/bot/message/push';

  const payload = useBroadcast
    ? { messages: [{ type: 'text', text: text }] }
    : { to: creds.userId, messages: [{ type: 'text', text: text }] };

  const resp = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + creds.token },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const code = resp.getResponseCode();
  if (code >= 200 && code < 300) {
    return {
      status: 'success',
      httpCode: code,
      mode: useBroadcast ? 'broadcast' : 'push',
      message: 'ส่งข้อความเข้า LINE OA สำเร็จ'
    };
  }
  return {
    status: 'error',
    httpCode: code,
    mode: useBroadcast ? 'broadcast' : 'push',
    message: 'LINE API Error (' + code + '): ' + (resp.getContentText('UTF-8') || '')
  };
}

// ==================== จัดการข้อมูลและซิงก์แท็บทั้งหมดใน Google Sheets ====================
function getTargetSpreadsheet_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function loadStateFromSheet_(ss) {
  let dbSheet = ss.getSheetByName(SHEET_APP_DB);
  if (!dbSheet) {
    dbSheet = ss.insertSheet(SHEET_APP_DB);
    dbSheet.getRange('A1:B1').setValues([['JSON_STATE', 'LAST_UPDATED']]);
  }
  const raw = String(dbSheet.getRange('A2').getValue() || '').trim();
  if (!raw) return normalizeState_({});
  try {
    return normalizeState_(JSON.parse(raw));
  } catch (e) {
    return normalizeState_({});
  }
}

function saveStateToAppDatabase_(ss, state) {
  let dbSheet = ss.getSheetByName(SHEET_APP_DB);
  if (!dbSheet) {
    dbSheet = ss.insertSheet(SHEET_APP_DB);
    dbSheet.getRange('A1:B1').setValues([['JSON_STATE', 'LAST_UPDATED']]);
  }
  dbSheet.getRange('A2:B2').setValues([[JSON.stringify(state), formatNowThai_()]]);
}

function normalizeState_(raw) {
  const nowYm = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM');
  const items = Array.isArray(raw.items) ? raw.items.map(function (it) {
    const notifyDay = Number(it.notifyDay || parseDayFromLabel_(it.dueLabel) || 1);
    return {
      id: it.id,
      name: String(it.name || '').trim(),
      budget: Number(it.budget || 0),
      dueLabel: String(it.dueLabel || ('วันที่ ' + notifyDay)).trim(),
      notifyDay: Math.max(1, Math.min(31, notifyDay)),
      notifyEnabled: it.notifyEnabled !== false,
      category: String(it.category || 'อื่นๆ').trim()
    };
  }) : [];

  return {
    currentMonth: String(raw.currentMonth || nowYm),
    items: items,
    doneByMonth: raw.doneByMonth || {},
    actualByMonth: raw.actualByMonth || {},
    reminderConfig: Object.assign({
      enabled: true,
      primaryHour: DEFAULT_PRIMARY_HOUR,
      repeatHour: DEFAULT_REPEAT_HOUR,
      repeatIfUnpaid: true,
      timezone: TIMEZONE,
      channel: 'LINE_OA'
    }, raw.reminderConfig || {})
  };
}

function syncOverridesFromLineSheet_(ss, state) {
  const sheet = ss.getSheetByName(SHEET_LINE);
  if (!sheet) return;
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return;
  const values = sheet.getRange(3, 1, Math.min(lastRow - 2, 100), 8).getValues();
  const byId = {};
  (state.items || []).forEach(function (it) { byId[String(it.id)] = it; });

  for (let i = 0; i < values.length; i++) {
    const idVal = String(values[i][0] || '').trim();
    if (!idVal || idVal.indexOf('📌') === 0 || idVal.indexOf('📜') === 0) break;
    const item = byId[idVal];
    if (!item) continue;
    const dayNum = Number(values[i][4]);
    if (dayNum >= 1 && dayNum <= 31) {
      item.notifyDay = dayNum;
      item.dueLabel = 'วันที่ ' + dayNum;
    }
    const statusText = String(values[i][7] || '').trim();
    if (statusText === 'ปิดใช้งาน' || statusText.toLowerCase() === 'false') {
      item.notifyEnabled = false;
    } else if (statusText === 'เปิดใช้งาน' || statusText.toLowerCase() === 'true') {
      item.notifyEnabled = true;
    }
  }
}

function syncAllPresentationSheets_(ss, state) {
  const nowStr = formatNowThai_();
  const currentYm = state.currentMonth || Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM');
  const months = getAllSortedMonths_(state, currentYm);

  syncSummarySheet_(ss, state, currentYm, months, nowStr);
  syncMonthlySheet_(ss, state, currentYm, nowStr);
  syncMatrixSheet_(ss, state, months, nowStr);
  syncLineScheduleSheet_(ss, state, nowStr);
}

function syncSummarySheet_(ss, state, currentYm, months, nowStr) {
  let sheet = ss.getSheetByName(SHEET_SUMMARY);
  if (!sheet) sheet = ss.insertSheet(SHEET_SUMMARY);

  const items = state.items || [];
  const doneCur = state.doneByMonth[currentYm] || {};
  const actualCur = state.actualByMonth[currentYm] || {};

  const rows = [];
  rows.push(['💸 สรุปรายการรายจ่ายประจำเดือน: ' + currentYm, 'อัปเดตล่าสุด: ' + nowStr, '', '', '', '', '', '', '', '']);
  rows.push([
    'สถานะ (' + currentYm + ')',
    'รายการรายจ่าย',
    'กำหนดชำระ',
    'หมวดหมู่',
    'งบตั้งต้น/เดือน (บาท)',
    'ยอดต้องจ่ายเดือนนี้ (บาท)',
    'จ่ายแล้วเดือนนี้ (บาท)',
    'ค้างจ่ายเดือนนี้ (บาท)',
    'จำนวนเดือนที่จ่ายแล้ว',
    'ยอดจ่ายสะสมทุกเดือน (บาท)'
  ]);

  items.forEach(function (it) {
    const idKey = String(it.id);
    const isPaid = Boolean(doneCur[idKey]);
    const dueAmt = getItemAmountForMonth_(it, actualCur[idKey]);
    const paidAmt = isPaid ? dueAmt : 0;
    const unpaidAmt = isPaid ? 0 : dueAmt;

    let paidMonths = 0;
    let totalAccum = 0;
    months.forEach(function (ym) {
      const dm = state.doneByMonth[ym] || {};
      const am = state.actualByMonth[ym] || {};
      if (dm[idKey]) {
        paidMonths++;
        totalAccum += getItemAmountForMonth_(it, am[idKey]);
      }
    });

    rows.push([
      isPaid ? '✅ จ่ายแล้ว' : '⏳ ค้างจ่าย',
      it.name,
      it.dueLabel || ('วันที่ ' + it.notifyDay),
      it.category || '',
      Number(it.budget || 0),
      dueAmt,
      paidAmt,
      unpaidAmt,
      paidMonths,
      totalAccum
    ]);
  });

  const lastItemRow = 2 + items.length;
  if (items.length > 0) {
    rows.push([
      '📌 สรุปยอดรวมทั้งหมด', '', '', '',
      '=SUM(E3:E' + lastItemRow + ')',
      '=SUM(F3:F' + lastItemRow + ')',
      '=SUM(G3:G' + lastItemRow + ')',
      '=SUM(H3:H' + lastItemRow + ')',
      '=MAX(I3:I' + lastItemRow + ')',
      '=SUM(J3:J' + lastItemRow + ')'
    ]);
  }

  rows.push(['', '', '', '', '', '', '', '', '', '']);
  rows.push(['', '', '', '', '', '', '', '', '', '']);
  rows.push(['📅 ตารางสรุปประวัติรายจ่ายแยกตามเดือน (Monthly Expense Summary)', '', '', '', '', '', '', '', '', '']);
  rows.push([
    'เดือน (YYYY-MM)',
    'รายการที่จ่ายแล้ว',
    'จำนวนรายการทั้งหมด',
    'งบตั้งต้นรวม (บาท)',
    'ยอดต้องจ่ายทั้งเดือน (บาท)',
    'จ่ายสำเร็จแล้ว (บาท)',
    'ค้างจ่าย (บาท)',
    'ความคืบหน้า (%)',
    'สถานะประจำเดือน',
    ''
  ]);

  const histStartRow = rows.length + 1;
  months.forEach(function (ym) {
    const dm = state.doneByMonth[ym] || {};
    const am = state.actualByMonth[ym] || {};
    let paidCount = 0;
    let budgetSum = 0;
    let dueSum = 0;
    let paidSum = 0;
    items.forEach(function (it) {
      const idKey = String(it.id);
      const dueAmt = getItemAmountForMonth_(it, am[idKey]);
      budgetSum += Number(it.budget || 0);
      dueSum += dueAmt;
      if (dm[idKey]) {
        paidCount++;
        paidSum += dueAmt;
      }
    });
    const unpaidSum = dueSum - paidSum;
    const pct = dueSum > 0 ? (paidSum / dueSum) * 100 : 0;
    const statusLabel = paidCount === items.length && items.length > 0
      ? '✅ จ่ายครบทุกรายการ'
      : (paidCount === 0 ? '⏳ ยังไม่ได้จ่าย (0/' + items.length + ')' : '🔄 จ่ายแล้วบางส่วน (' + paidCount + '/' + items.length + ')');

    rows.push([ym, paidCount, items.length, budgetSum, dueSum, paidSum, unpaidSum, pct, statusLabel, '']);
  });

  const histEndRow = histStartRow + months.length - 1;
  if (months.length > 0) {
    const totRow = histEndRow + 1;
    rows.push([
      '🏆 รวมสะสมทุกเดือน (' + months.length + ' เดือน)',
      '=SUM(B' + histStartRow + ':B' + histEndRow + ')',
      '=SUM(C' + histStartRow + ':C' + histEndRow + ')',
      '=SUM(D' + histStartRow + ':D' + histEndRow + ')',
      '=SUM(E' + histStartRow + ':E' + histEndRow + ')',
      '=SUM(F' + histStartRow + ':F' + histEndRow + ')',
      '=SUM(G' + histStartRow + ':G' + histEndRow + ')',
      '=IF(E' + totRow + '>0, (F' + totRow + '/E' + totRow + ')*100, 0)',
      'รวมรายจ่ายสะสมสุทธิ',
      ''
    ]);
  }

  sheet.clearContents();
  sheet.getRange(1, 1, rows.length, 10).setValues(rows);
}

function syncMonthlySheet_(ss, state, ym, nowStr) {
  const sheetName = 'เดือน_' + ym;
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) sheet = ss.insertSheet(sheetName);

  const items = state.items || [];
  const dm = state.doneByMonth[ym] || {};
  const am = state.actualByMonth[ym] || {};
  const rows = [];

  rows.push(['📋 บันทึกรายจ่ายประจำเดือน: ' + ym, 'อัปเดตล่าสุด: ' + nowStr, '', '', '', '', '', '']);
  rows.push([
    'สถานะการจ่าย',
    'รายการรายจ่าย',
    'กำหนดชำระ',
    'หมวดหมู่',
    'งบตั้งต้น (บาท)',
    'ยอดต้องจ่ายเดือนนี้ (บาท)',
    'จ่ายแล้วจริง (บาท)',
    'ยอดค้างจ่าย (บาท)'
  ]);

  items.forEach(function (it) {
    const idKey = String(it.id);
    const isPaid = Boolean(dm[idKey]);
    const dueAmt = getItemAmountForMonth_(it, am[idKey]);
    rows.push([
      isPaid ? '✅ จ่ายแล้ว' : '⏳ ค้างจ่าย',
      it.name,
      it.dueLabel || ('วันที่ ' + it.notifyDay),
      it.category || '',
      Number(it.budget || 0),
      dueAmt,
      isPaid ? dueAmt : 0,
      isPaid ? 0 : dueAmt
    ]);
  });

  if (items.length > 0) {
    const lastRow = 2 + items.length;
    rows.push([
      '📌 สรุปยอดประจำเดือน ' + ym, '', '', '',
      '=SUM(E3:E' + lastRow + ')',
      '=SUM(F3:F' + lastRow + ')',
      '=SUM(G3:G' + lastRow + ')',
      '=SUM(H3:H' + lastRow + ')'
    ]);
  }

  sheet.clearContents();
  sheet.getRange(1, 1, rows.length, 8).setValues(rows);
}

function syncMatrixSheet_(ss, state, months, nowStr) {
  let sheet = ss.getSheetByName(SHEET_MATRIX);
  if (!sheet) sheet = ss.insertSheet(SHEET_MATRIX);

  const items = state.items || [];
  const totalCols = 6 + months.length;
  const rows = [];

  const titleRow = new Array(totalCols).fill('');
  titleRow[0] = '📊 ตารางบันทึกยอดจ่ายจริงรายเดือนแยกตามรายการ (Monthly Expense Matrix)';
  titleRow[1] = 'อัปเดตล่าสุด: ' + nowStr;
  rows.push(titleRow);

  const headerRow = ['รายการรายจ่าย', 'กำหนดชำระ', 'หมวดหมู่', 'งบตั้งต้น/เดือน (บาท)']
    .concat(months)
    .concat(['จำนวนเดือนที่จ่าย', 'รวมจ่ายสะสม (บาท)']);
  rows.push(headerRow);

  items.forEach(function (it) {
    const idKey = String(it.id);
    let paidCount = 0;
    let accum = 0;
    const monthVals = months.map(function (ym) {
      const dm = state.doneByMonth[ym] || {};
      const am = state.actualByMonth[ym] || {};
      if (dm[idKey]) {
        const amt = getItemAmountForMonth_(it, am[idKey]);
        paidCount++;
        accum += amt;
        return amt;
      }
      return 0;
    });
    rows.push([it.name, it.dueLabel || ('วันที่ ' + it.notifyDay), it.category || '', Number(it.budget || 0)]
      .concat(monthVals)
      .concat([paidCount, accum]));
  });

  if (items.length > 0) {
    const lastRow = 2 + items.length;
    const sumRow = ['📌 รวมยอดจ่ายแต่ละเดือน (บาท)', '', '', '=SUM(D3:D' + lastRow + ')'];
    for (let m = 0; m < months.length; m++) {
      const colLet = colToLetter_(5 + m);
      sumRow.push('=SUM(' + colLet + '3:' + colLet + lastRow + ')');
    }
    const countCol = colToLetter_(5 + months.length);
    const totalCol = colToLetter_(6 + months.length);
    sumRow.push('=MAX(' + countCol + '3:' + countCol + lastRow + ')');
    sumRow.push('=SUM(' + totalCol + '3:' + totalCol + lastRow + ')');
    rows.push(sumRow);
  }

  sheet.clearContents();
  sheet.getRange(1, 1, rows.length, totalCols).setValues(rows);
}

function syncLineScheduleSheet_(ss, state, nowStr) {
  nowStr = nowStr || formatNowThai_();
  let sheet = ss.getSheetByName(SHEET_LINE);
  if (!sheet) sheet = ss.insertSheet(SHEET_LINE);

  // เก็บประวัติการส่ง LINE เดิมไว้ไม่ให้หาย
  const existingLogs = readRecentLineLogs_(ss, 200);
  const cfg = getReminderConfig_(state);
  const primaryTxt = pad2_(clampHour_(cfg.primaryHour, DEFAULT_PRIMARY_HOUR)) + ':00 น.';
  const repeatTxt = cfg.repeatIfUnpaid !== false
    ? (pad2_(clampHour_(cfg.repeatHour, DEFAULT_REPEAT_HOUR)) + ':00 น.')
    : 'ปิดเตือนซ้ำ';

  const sortedItems = (state.items || []).slice().sort(function (a, b) {
    return (Number(a.notifyDay) || 99) - (Number(b.notifyDay) || 99);
  });

  const rows = [];
  rows.push([
    '🔔 ตารางตั้งค่าการแจ้งเตือนผ่าน LINE OA (รายจ่ายประจำเดือน)', '', '', '', '', '',
    'รอบเตือน: ' + primaryTxt + (cfg.repeatIfUnpaid !== false ? ' / เตือนซ้ำ ' + repeatTxt : ''), '', '',
    'อัปเดตล่าสุด: ' + nowStr
  ]);
  rows.push([
    'รหัสรายการ',
    'รายการรายจ่าย',
    'หมวดหมู่',
    'งบตั้งต้น (บาท)',
    'วันแจ้งเตือน (ทุกเดือน)',
    'รอบเช้า',
    'รอบเตือนซ้ำ (หากค้างจ่าย)',
    'สถานะแจ้งเตือน',
    'สถานะเดือนปัจจุบัน',
    'หมายเหตุ'
  ]);

  const summaryLastRow = Math.max(3, 2 + (state.items || []).length);
  const uniqueDays = [];
  sortedItems.forEach(function (it, idx) {
    const rowNum = 3 + idx;
    const day = Number(it.notifyDay || 1);
    if (uniqueDays.indexOf(day) === -1) uniqueDays.push(day);
    rows.push([
      String(it.id),
      it.name,
      it.category || '',
      Number(it.budget || 0),
      day,
      primaryTxt,
      repeatTxt,
      it.notifyEnabled !== false ? 'เปิดใช้งาน' : 'ปิดใช้งาน',
      '=IFERROR(INDEX(\'' + SHEET_SUMMARY + '\'!$A$3:$A$' + summaryLastRow + ', MATCH(B' + rowNum + ', \'' + SHEET_SUMMARY + '\'!$B$3:$B$' + summaryLastRow + ', 0)), "-")',
      'เตือนทุกวันที่ ' + day + ' ของเดือน'
    ]);
  });

  const endItemRow = 2 + sortedItems.length;
  rows.push([
    '📌 สรุป',
    '=COUNTA(B3:B' + endItemRow + ')&" รายการ"',
    '',
    '=SUM(D3:D' + endItemRow + ')',
    'วันที่ ' + uniqueDays.join(', '),
    primaryTxt,
    repeatTxt,
    '=COUNTIF(H3:H' + endItemRow + ',"เปิดใช้งาน")&" เปิดใช้งาน"',
    '=COUNTIF(I3:I' + endItemRow + ',"*ค้างจ่าย*")&" ค้างจ่าย"',
    'แจ้งเตือนเฉพาะรายการที่ยังไม่ติ๊กจ่าย'
  ]);

  rows.push(['', '', '', '', '', '', '', '', '', '']);
  rows.push([LOG_BANNER_PREFIX + ' (LINE Notification Log)', '', '', '', '', '', '', '', '', '']);
  rows.push([
    'วัน-เวลาที่ส่ง',
    'เดือนอ้างอิง',
    'รอบแจ้งเตือน',
    'จำนวนรายการ',
    'รายการที่แจ้งเตือน',
    'ยอดค้างจ่ายรวม (บาท)',
    'สถานะการส่ง',
    'รายละเอียดเพิ่มเติม',
    '',
    ''
  ]);

  existingLogs.forEach(function (lg) {
    rows.push([
      lg.timestamp, lg.month, lg.slotLabel, lg.count,
      lg.itemNames, lg.totalAmount, lg.status, lg.detail, '', ''
    ]);
  });

  sheet.clearContents();
  sheet.getRange(1, 1, rows.length, 10).setValues(rows);
}

function appendLineLog_(ss, entry) {
  let sheet = ss.getSheetByName(SHEET_LINE);
  if (!sheet) {
    syncLineScheduleSheet_(ss, loadStateFromSheet_(ss));
    sheet = ss.getSheetByName(SHEET_LINE);
  }
  const logHeaderRow = findLogHeaderRow_(sheet);
  const insertAt = logHeaderRow > 0 ? logHeaderRow + 1 : sheet.getLastRow() + 1;
  if (insertAt <= sheet.getMaxRows()) {
    sheet.insertRowBefore(insertAt);
  } else {
    sheet.insertRowAfter(sheet.getMaxRows());
  }
  sheet.getRange(insertAt, 1, 1, 8).setValues([[
    entry.timestamp,
    entry.month,
    entry.slotLabel,
    entry.count,
    entry.itemNames,
    entry.totalAmount,
    entry.status,
    entry.detail
  ]]);
}

function readRecentLineLogs_(ss, limit) {
  const sheet = ss.getSheetByName(SHEET_LINE);
  if (!sheet) return [];
  const logHeaderRow = findLogHeaderRow_(sheet);
  if (logHeaderRow <= 0) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow <= logHeaderRow) return [];
  const numRows = Math.min(limit || 20, lastRow - logHeaderRow);
  const vals = sheet.getRange(logHeaderRow + 1, 1, numRows, 8).getValues();
  return vals
    .filter(function (r) { return String(r[0] || '').trim() !== ''; })
    .map(function (r) {
      return {
        timestamp: String(r[0] || ''),
        month: String(r[1] || ''),
        slotLabel: String(r[2] || ''),
        count: Number(r[3] || 0),
        itemNames: String(r[4] || ''),
        totalAmount: Number(r[5] || 0),
        status: String(r[6] || ''),
        detail: String(r[7] || '')
      };
    });
}

function findLogHeaderRow_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 1) return -1;
  const colA = sheet.getRange(1, 1, lastRow, 1).getValues();
  for (let i = 0; i < colA.length; i++) {
    if (String(colA[i][0] || '').indexOf(LOG_BANNER_PREFIX) === 0) {
      return i + 2; // แถวถัดไปคือหัวตาราง log
    }
  }
  return -1;
}

// ==================== Helpers ====================
function getLineCredentials_() {
  const props = PropertiesService.getScriptProperties();
  const token = String(LINE_CHANNEL_ACCESS_TOKEN || props.getProperty('LINE_CHANNEL_ACCESS_TOKEN') || '').trim();
  const userId = String(LINE_USER_ID || props.getProperty('LINE_USER_ID') || '').trim();
  const mode = (!userId || userId.toUpperCase() === 'BROADCAST') ? 'broadcast' : 'push';
  return { token: token, userId: userId, mode: mode };
}

function isLineConfigured_() {
  return Boolean(getLineCredentials_().token);
}

function getLineMode_() {
  return getLineCredentials_().mode;
}

function getReminderConfig_(state) {
  return Object.assign({
    enabled: true,
    primaryHour: DEFAULT_PRIMARY_HOUR,
    repeatHour: DEFAULT_REPEAT_HOUR,
    repeatIfUnpaid: true
  }, (state && state.reminderConfig) || {});
}

function getTriggerSummary_() {
  try {
    const triggers = ScriptApp.getProjectTriggers();
    let morning = false;
    let evening = false;
    triggers.forEach(function (t) {
      const fn = t.getHandlerFunction();
      if (fn === 'runMorningReminderTrigger') morning = true;
      if (fn === 'runEveningRepeatReminderTrigger') evening = true;
    });
    return { morningActive: morning, eveningActive: evening, totalActive: (morning ? 1 : 0) + (evening ? 1 : 0) };
  } catch (e) {
    return { morningActive: false, eveningActive: false, totalActive: 0 };
  }
}

function getAllSortedMonths_(state, currentYm) {
  const set = {};
  if (currentYm) set[currentYm] = true;
  Object.keys(state.doneByMonth || {}).forEach(function (k) { set[k] = true; });
  Object.keys(state.actualByMonth || {}).forEach(function (k) { set[k] = true; });
  return Object.keys(set).sort();
}

function getItemAmountForMonth_(item, actualVal) {
  if (actualVal !== undefined && actualVal !== null && actualVal !== '' && !isNaN(Number(actualVal))) {
    return Number(actualVal);
  }
  return Number(item.budget || 0);
}

function parseDayFromLabel_(label) {
  const m = String(label || '').match(/(\d{1,2})/);
  if (!m) return 0;
  const d = Number(m[1]);
  return (d >= 1 && d <= 31) ? d : 0;
}

function clampHour_(val, fallback) {
  const n = Number(val);
  if (isNaN(n)) return fallback;
  return Math.max(0, Math.min(23, Math.floor(n)));
}

function pad2_(n) {
  return (n < 10 ? '0' : '') + n;
}

function formatMoney_(num) {
  return Number(num || 0).toLocaleString('en-US', { maximumFractionDigits: 2 });
}

function formatNowThai_() {
  return Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
}

function formatThaiMonthYear_(ym) {
  const monthsTh = ['ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'];
  const parts = String(ym).split('-');
  const y = Number(parts[0]) + 543;
  const m = Number(parts[1]) - 1;
  return (monthsTh[m] || parts[1]) + ' ' + y;
}

function formatThaiDayMonthYear_(ym, day) {
  return day + ' ' + formatThaiMonthYear_(ym);
}

function getSlotLabelThai_(slot, cfg) {
  if (slot === 'MORNING') return '🌅 รอบเช้า (' + pad2_(clampHour_(cfg.primaryHour, DEFAULT_PRIMARY_HOUR)) + ':00 น.)';
  if (slot === 'EVENING') return '⏰ เตือนซ้ำรอบเย็น (' + pad2_(clampHour_(cfg.repeatHour, DEFAULT_REPEAT_HOUR)) + ':00 น.)';
  if (slot === 'SIMULATION') return '🧪 ทดสอบจำลอง';
  return '📨 ส่งทันที (Manual)';
}

function colToLetter_(col) {
  let letter = '';
  while (col > 0) {
    const temp = (col - 1) % 26;
    letter = String.fromCharCode(temp + 65) + letter;
    col = (col - temp - 1) / 26;
  }
  return letter;
}

function showUiAlert_(msg) {
  try {
    SpreadsheetApp.getUi().alert(msg);
  } catch (e) {
    Logger.log(msg);
  }
}

function jsonOutput_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
