/**
 * CITY LINE 2.0 — Google Apps Script backend
 * Deploy as a Web App. Recommended: serve index.html through doGet()
 * and use google.script.run from the page (avoids cross-origin fetch issues).
 *
 * First setup: run setup() once from the Apps Script editor and authorize.
 * Bootstrap login: admin1234 / admin1234 (change immediately after first login).
 */

const CL = {
  TZ: 'Asia/Hong_Kong',
  SESSION_HOURS: 8,
  SHEETS: {
    Staff: ['staffId','username','displayName','passwordHash','salt','role','active','createdAt'],
    Events: ['eventId','nameZh','nameEn','description','status','createdAt','updatedAt'],
    Sessions: ['sessionId','eventId','eventDate','startTime','endTime','capacity','active','createdAt'],
    TicketTypes: ['typeId','eventId','nameZh','nameEn','priceHKD','active','createdAt'],
    Transactions: ['transactionId','idempotencyKey','posId','staffId','staffName','eventId','eventName','sessionId','eventDate','startTime','itemsJson','ticketCount','totalHKD','paidCurrency','paidAmountMinor','exchangeRate','changeHKDMinor','createdAt','status'],
    Tickets: ['ticketId','transactionId','eventId','eventName','sessionId','eventDate','startTime','typeId','typeNameZh','typeNameEn','priceHKD','status','issuedAt','usedAt','usedBy','gateId','email'],
    CheckIns: ['checkInId','ticketId','gateId','scannerId','staffId','staffName','result','checkedAt'],
    ExchangeRates: ['rateId','base','quote','rate','source','fetchedAt'],
    AuditLogs: ['logId','staffId','staffName','action','targetType','targetId','details','createdAt'],
    Settings: ['key','value','updatedAt'],
    CashSessions: ['cashSessionId','staffId','staffName','posId','openingCashHKDMinor','closingCashHKDMinor','expectedCashHKDMinor','differenceHKDMinor','openedAt','closedAt','status'],
    Refunds: ['refundId','transactionId','ticketIdsJson','amountHKD','reason','approvedBy','createdAt','status']
  }
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('City Line 2.0 — 內部票務管理系統')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('請先將此 Apps Script 綁定至 Google 試算表。');
  Object.keys(CL.SHEETS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    const headers = CL.SHEETS[name];
    if (sh.getLastRow() === 0) sh.getRange(1,1,1,headers.length).setValues([headers]);
    else {
      const existing = sh.getRange(1,1,1,Math.max(sh.getLastColumn(), headers.length)).getValues()[0];
      headers.forEach((h,i) => {
        if (existing[i] !== h) sh.getRange(1,i+1).setValue(h);
      });
    }
    sh.setFrozenRows(1);
  });

  const settings = getSheet_('Settings');
  if (!findRow_('Settings','key','defaultExchangeRate')) {
    append_('Settings', {key:'defaultExchangeRate', value:'0.92', updatedAt:now_()});
  }
  if (!findRow_('Settings','key','spreadsheetTimezone')) {
    append_('Settings', {key:'spreadsheetTimezone', value:CL.TZ, updatedAt:now_()});
  }

  if (!findRow_('Staff','username','admin1234')) {
    const salt = Utilities.getUuid();
    append_('Staff', {
      staffId: id_('STF'), username:'admin1234', displayName:'系統管理員',
      passwordHash: hashPassword_('admin1234', salt), salt:salt,
      role:'ADMIN', active:'TRUE', createdAt:now_()
    });
  }
  return {ok:true, message:'City Line 工作表初始化完成。初始帳號：admin1234；密碼：admin1234。請登入後立即更改密碼。'};
}

/** Public RPC entry point. All calls are routed and validated here. */
function api(action, payload) {
  payload = payload || {};
  try {
    switch (action) {
      case 'login': return login_(payload);
      case 'logout': return logout_(payload);
      case 'bootstrap': return withAuth_(payload, ['ADMIN','STAFF','GATE'], bootstrap_);
      case 'saveEvent': return withAuth_(payload, ['ADMIN'], () => saveEvent_(payload));
      case 'deleteEvent': return withAuth_(payload, ['ADMIN'], () => deleteEvent_(payload));
      case 'createSale': return withAuth_(payload, ['ADMIN','STAFF'], () => createSale_(payload));
      case 'validateTicket': return withAuth_(payload, ['ADMIN','STAFF','GATE'], () => validateTicket_(payload));
      case 'sendTicketEmail': return withAuth_(payload, ['ADMIN','STAFF'], () => sendTicketEmail_(payload));
      case 'updateExchangeRate': return withAuth_(payload, ['ADMIN'], () => updateExchangeRate_(payload));
      case 'changePassword': return withAuth_(payload, ['ADMIN','STAFF','GATE'], () => changePassword_(payload));
      case 'openCashSession': return withAuth_(payload, ['ADMIN','STAFF'], () => openCashSession_(payload));
      case 'closeCashSession': return withAuth_(payload, ['ADMIN','STAFF'], () => closeCashSession_(payload));
      case 'refundTransaction': return withAuth_(payload, ['ADMIN'], () => refundTransaction_(payload));
      case 'exportToday': return withAuth_(payload, ['ADMIN','STAFF'], () => exportToday_(payload));
      default: throw new Error('不支援的 API 操作。');
    }
  } catch (err) {
    return {ok:false, error:String(err && err.message ? err.message : err)};
  }
}

function login_(p) {
  const username = String(p.username || '').trim();
  const password = String(p.password || '');
  const row = findRow_('Staff','username',username);
  if (!row || String(row.obj.active).toUpperCase() !== 'TRUE') throw new Error('帳號或密碼錯誤。');
  if (hashPassword_(password, row.obj.salt) !== row.obj.passwordHash) throw new Error('帳號或密碼錯誤。');
  const token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g,'');
  const expires = Date.now() + CL.SESSION_HOURS * 3600000;
  PropertiesService.getScriptProperties().setProperty('CL_SESSION_' + token, JSON.stringify({
    staffId:row.obj.staffId, username:row.obj.username, displayName:row.obj.displayName,
    role:row.obj.role, expires:expires
  }));
  audit_(row.obj, 'LOGIN', 'SESSION', token, {});
  return {ok:true, token:token, user:{staffId:row.obj.staffId, username:row.obj.username, displayName:row.obj.displayName, role:row.obj.role}, expiresAt:expires};
}

function logout_(p) {
  const token = String(p.token || '');
  if (token) PropertiesService.getScriptProperties().deleteProperty('CL_SESSION_' + token);
  return {ok:true};
}

function withAuth_(p, roles, fn) {
  const user = getUser_(p.token);
  if (roles.indexOf(user.role) < 0) throw new Error('你沒有權限執行此操作。');
  return fn(user);
}

function getUser_(token) {
  if (!token) throw new Error('登入已失效，請重新登入。');
  const raw = PropertiesService.getScriptProperties().getProperty('CL_SESSION_' + token);
  if (!raw) throw new Error('登入已失效，請重新登入。');
  const u = JSON.parse(raw);
  if (Date.now() > u.expires) {
    PropertiesService.getScriptProperties().deleteProperty('CL_SESSION_' + token);
    throw new Error('登入已過期，請重新登入。');
  }
  return u;
}

function bootstrap_(user) {
  return {
    ok:true, user:user,
    events: objects_('Events').filter(x => x.status !== 'DELETED'),
    sessions: objects_('Sessions').filter(x => String(x.active).toUpperCase() === 'TRUE'),
    ticketTypes: objects_('TicketTypes').filter(x => String(x.active).toUpperCase() === 'TRUE'),
    today: dashboard_(),
    exchangeRate: getExchangeRate_(),
    tickets: user.role === 'ADMIN' ? objects_('Tickets').slice(-100).reverse() : [],
    transactions: user.role === 'ADMIN' ? objects_('Transactions').slice(-100).reverse() : []
  };
}

function saveEvent_(p) {
  const event = p.event || {};
  if (!event.nameZh || !event.nameEn) throw new Error('請填寫活動中英文名稱。');
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const eventId = event.eventId || id_('EVT');
    const existing = findRow_('Events','eventId',eventId);
    const obj = {
      eventId:eventId, nameZh:String(event.nameZh), nameEn:String(event.nameEn),
      description:String(event.description || ''), status:String(event.status || 'ACTIVE'),
      createdAt:existing ? existing.obj.createdAt : now_(), updatedAt:now_()
    };
    if (existing) updateRow_('Events', existing.row, obj); else append_('Events', obj);

    const sessionList = Array.isArray(event.sessions) ? event.sessions : [];
    sessionList.forEach(s => {
      if (!s.eventDate || !s.startTime || !Number(s.capacity) || Number(s.capacity) < 1) return;
      const sessionId = s.sessionId || id_('SES');
      const old = findRow_('Sessions','sessionId',sessionId);
      const so = {sessionId:sessionId,eventId:eventId,eventDate:String(s.eventDate),startTime:String(s.startTime),
        endTime:String(s.endTime || ''),capacity:Number(s.capacity),active:'TRUE',createdAt:old ? old.obj.createdAt : now_()};
      if (old) updateRow_('Sessions',old.row,so); else append_('Sessions',so);
    });

    const types = Array.isArray(event.ticketTypes) ? event.ticketTypes : [];
    types.forEach(t => {
      if (!t.nameZh || !t.nameEn || !isFinite(Number(t.priceHKD)) || Number(t.priceHKD) < 0) return;
      const typeId = t.typeId || id_('TYP');
      const old = findRow_('TicketTypes','typeId',typeId);
      const to = {typeId:typeId,eventId:eventId,nameZh:String(t.nameZh),nameEn:String(t.nameEn),
        priceHKD:Number(t.priceHKD),active:'TRUE',createdAt:old ? old.obj.createdAt : now_()};
      if (old) updateRow_('TicketTypes',old.row,to); else append_('TicketTypes',to);
    });
    audit_(p.user || {}, 'SAVE_EVENT', 'EVENT', eventId, {name:event.nameZh});
    return {ok:true,eventId:eventId};
  } finally { lock.releaseLock(); }
}

function deleteEvent_(p) {
  const r = findRow_('Events','eventId',p.eventId);
  if (!r) throw new Error('找不到活動。');
  const sold = objects_('Tickets').some(t => t.eventId === p.eventId && t.status !== 'CANCELLED');
  if (sold) throw new Error('此活動已有門票紀錄，不能刪除；請將活動停用。');
  updateRow_('Events',r.row,{...r.obj,status:'DELETED',updatedAt:now_()});
  return {ok:true};
}

function createSale_(p) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const key = String(p.idempotencyKey || '');
    if (!key) throw new Error('缺少交易識別碼，請重新操作。');
    const duplicate = findRow_('Transactions','idempotencyKey',key);
    if (duplicate) return {ok:true, duplicate:true, transactionId:duplicate.obj.transactionId};

    const session = findRow_('Sessions','sessionId',p.sessionId);
    if (!session || String(session.obj.active).toUpperCase() !== 'TRUE') throw new Error('場次不存在或已停用。');
    const eventRow = findRow_('Events','eventId',session.obj.eventId);
    if (!eventRow || eventRow.obj.status !== 'ACTIVE') throw new Error('活動未開放售票。');

    const items = Array.isArray(p.items) ? p.items : [];
    if (!items.length) throw new Error('請選擇票種。');
    let totalCents = 0, count = 0, normalized = [];
    items.forEach(it => {
      const type = findRow_('TicketTypes','typeId',it.typeId);
      const qty = Math.floor(Number(it.quantity));
      if (!type || type.obj.eventId !== session.obj.eventId || String(type.obj.active).toUpperCase() !== 'TRUE' || qty < 1 || qty > 20) throw new Error('票種或數量無效。');
      const cents = Math.round(Number(type.obj.priceHKD) * 100);
      totalCents += cents * qty; count += qty;
      normalized.push({typeId:type.obj.typeId,nameZh:type.obj.nameZh,nameEn:type.obj.nameEn,priceHKD:Number(type.obj.priceHKD),quantity:qty});
    });

    const soldCount = objects_('Tickets').filter(t => t.sessionId === p.sessionId && t.status !== 'CANCELLED').length;
    const remaining = Number(session.obj.capacity) - soldCount;
    if (count > remaining) throw new Error('場次名額不足，目前只剩 ' + Math.max(remaining,0) + ' 張。');

    const currency = p.paidCurrency === 'RMB' ? 'RMB' : 'HKD';
    const rate = Number(p.exchangeRate);
    if (!isFinite(rate) || rate <= 0) throw new Error('匯率無效。');
    const paidMinor = Math.round(Number(p.paidAmount) * 100);
    if (!isFinite(paidMinor) || paidMinor < 0) throw new Error('收款金額無效。');
    const dueHKDMinor = totalCents;
    const paidHKDMinor = currency === 'HKD' ? paidMinor : Math.round(paidMinor * rate);
    if (paidHKDMinor < dueHKDMinor) throw new Error('收款不足，不能完成交易。');
    const changeMinor = paidHKDMinor - dueHKDMinor;
    const txId = id_('TXN');
    const staff = getUser_(p.token);
    const tx = {
      transactionId:txId,idempotencyKey:key,posId:String(p.posId || 'POS-01'),staffId:staff.staffId,staffName:staff.displayName,
      eventId:eventRow.obj.eventId,eventName:eventRow.obj.nameZh,sessionId:p.sessionId,eventDate:session.obj.eventDate,
      startTime:session.obj.startTime,itemsJson:JSON.stringify(normalized),ticketCount:count,totalHKD:totalCents/100,
      paidCurrency:currency,paidAmountMinor:paidMinor,exchangeRate:rate,changeHKDMinor:changeMinor,createdAt:now_(),status:'PAID'
    };
    append_('Transactions',tx);

    const issued = [];
    normalized.forEach(it => {
      for (let i=0;i<it.quantity;i++) {
        const ticketId = 'CL-' + Utilities.formatDate(new Date(),CL.TZ,'yyyyMMdd') + '-' + Utilities.getUuid().replace(/-/g,'').substring(0,10).toUpperCase();
        const ticket = {ticketId:ticketId,transactionId:txId,eventId:eventRow.obj.eventId,eventName:eventRow.obj.nameZh,
          sessionId:p.sessionId,eventDate:session.obj.eventDate,startTime:session.obj.startTime,typeId:it.typeId,
          typeNameZh:it.nameZh,typeNameEn:it.nameEn,priceHKD:it.priceHKD,status:'VALID',issuedAt:now_(),
          usedAt:'',usedBy:'',gateId:'',email:String(p.email || '')};
        append_('Tickets',ticket); issued.push(ticket);
      }
    });
    audit_(staff,'CREATE_SALE','TRANSACTION',txId,{ticketCount:count,totalHKD:totalCents/100});
    return {ok:true,transactionId:txId,tickets:issued,totalHKD:totalCents/100,changeHKD:changeMinor/100};
  } finally { lock.releaseLock(); }
}

function validateTicket_(p) {
  const ticketId = String(p.ticketId || '').trim();
  if (!ticketId) throw new Error('請掃描或輸入門票條碼。');
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const r = findRow_('Tickets','ticketId',ticketId);
    const user = getUser_(p.token);
    if (!r) {
      append_('CheckIns',{checkInId:id_('CHK'),ticketId:ticketId,gateId:p.gateId || 'GATE-01',scannerId:p.scannerId || 'SCANNER-01',
        staffId:user.staffId,staffName:user.displayName,result:'NOT_FOUND',checkedAt:now_()});
      return {ok:true,result:'NOT_FOUND',message:'查無此票'};
    }
    if (r.obj.status === 'USED') return {ok:true,result:'USED',message:'此票已使用',ticket:r.obj,firstUsedAt:r.obj.usedAt};
    if (r.obj.status !== 'VALID') return {ok:true,result:'INVALID',message:'此票已取消或無效',ticket:r.obj};
    const usedAt = now_();
    updateRow_('Tickets',r.row,{...r.obj,status:'USED',usedAt:usedAt,usedBy:user.staffId,gateId:String(p.gateId || 'GATE-01')});
    append_('CheckIns',{checkInId:id_('CHK'),ticketId:ticketId,gateId:p.gateId || 'GATE-01',scannerId:p.scannerId || 'SCANNER-01',
      staffId:user.staffId,staffName:user.displayName,result:'ACCEPTED',checkedAt:usedAt});
    audit_(user,'CHECK_IN','TICKET',ticketId,{gateId:p.gateId || 'GATE-01'});
    return {ok:true,result:'ACCEPTED',message:'准許入場',ticket:{...r.obj,status:'USED',usedAt:usedAt}};
  } finally { lock.releaseLock(); }
}

function sendTicketEmail_(p) {
  const email = String(p.email || '').trim();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('請輸入有效 Email。');
  const ids = Array.isArray(p.ticketIds) ? p.ticketIds : [];
  if (!ids.length) throw new Error('沒有可寄送的門票。');
  const tickets = ids.map(id => {
    const r = findRow_('Tickets','ticketId',id);
    if (!r) throw new Error('找不到門票：' + id);
    return r.obj;
  });
  const html = '<div style="font-family:Arial,sans-serif"><h2>CITY LINE 城市線</h2><p>Your admission ticket(s) / 你的入場門票</p>' +
    tickets.map(t => '<hr><h3>' + escapeHtml_(t.eventName) + '</h3><p>' + escapeHtml_(t.eventDate) + ' ' + escapeHtml_(t.startTime) +
      '<br>' + escapeHtml_(t.typeNameZh) + ' / ' + escapeHtml_(t.typeNameEn) + '</p><h2>' + escapeHtml_(t.ticketId) + '</h2>').join('') +
    '<p>Please present the barcode ID at the entrance. / 入場時請出示門票條碼編號。</p></div>';
  MailApp.sendEmail({to:email,subject:'City Line 電子門票 / E-Ticket',htmlBody:html});
  tickets.forEach(t => {
    const r = findRow_('Tickets','ticketId',t.ticketId);
    updateRow_('Tickets',r.row,{...r.obj,email:email});
  });
  return {ok:true,message:'電子門票已寄出。'};
}

function updateExchangeRate_(p) {
  const rate = Number(p.rate);
  if (!isFinite(rate) || rate <= 0) throw new Error('匯率必須大於零。');
  const row = findRow_('Settings','key','defaultExchangeRate');
  const obj = {key:'defaultExchangeRate',value:String(rate),updatedAt:now_()};
  if (row) updateRow_('Settings',row.row,obj); else append_('Settings',obj);
  append_('ExchangeRates',{rateId:id_('FX'),base:'RMB',quote:'HKD',rate:rate,source:'MANUAL',fetchedAt:now_()});
  return {ok:true,rate:rate};
}

function getExchangeRate_() {
  let rate = 0.92, source = 'DEFAULT', fetchedAt = '';
  const s = findRow_('Settings','key','defaultExchangeRate');
  if (s && Number(s.obj.value) > 0) rate = Number(s.obj.value);
  try {
    const response = UrlFetchApp.fetch('https://api.frankfurter.app/latest?from=CNY&to=HKD',{muteHttpExceptions:true});
    if (response.getResponseCode() === 200) {
      const data = JSON.parse(response.getContentText());
      if (data && data.rates && Number(data.rates.HKD) > 0) {
        rate = Number(data.rates.HKD); source = 'FRANKFURTER'; fetchedAt = now_();
        append_('ExchangeRates',{rateId:id_('FX'),base:'RMB',quote:'HKD',rate:rate,source:source,fetchedAt:fetchedAt});
      }
    }
  } catch(e) {}
  return {rate:rate,source:source,fetchedAt:fetchedAt || now_()};
}

function changePassword_(p) {
  const user = getUser_(p.token);
  const old = findRow_('Staff','staffId',user.staffId);
  if (!old || hashPassword_(String(p.currentPassword || ''),old.obj.salt) !== old.obj.passwordHash) throw new Error('目前密碼不正確。');
  const next = String(p.newPassword || '');
  if (next.length < 10) throw new Error('新密碼至少需要 10 個字元。');
  const salt = Utilities.getUuid();
  updateRow_('Staff',old.row,{...old.obj,passwordHash:hashPassword_(next,salt),salt:salt});
  audit_(user,'CHANGE_PASSWORD','STAFF',user.staffId,{});
  return {ok:true};
}

function openCashSession_(p) {
  const user = getUser_(p.token);
  const active = objects_('CashSessions').find(x => x.staffId === user.staffId && x.status === 'OPEN');
  if (active) throw new Error('你已有未結束的收銀班次。');
  const opening = Math.round(Number(p.openingCashHKD || 0) * 100);
  if (opening < 0) throw new Error('開班現金不可為負數。');
  const obj = {cashSessionId:id_('CSH'),staffId:user.staffId,staffName:user.displayName,posId:p.posId || 'POS-01',
    openingCashHKDMinor:opening,closingCashHKDMinor:'',expectedCashHKDMinor:'',differenceHKDMinor:'',
    openedAt:now_(),closedAt:'',status:'OPEN'};
  append_('CashSessions',obj); return {ok:true,cashSessionId:obj.cashSessionId};
}

function closeCashSession_(p) {
  const user = getUser_(p.token);
  const r = objectsWithRows_('CashSessions').reverse().find(x => x.obj.staffId === user.staffId && x.obj.status === 'OPEN');
  if (!r) throw new Error('找不到未結束的收銀班次。');
  const closing = Math.round(Number(p.closingCashHKD || 0) * 100);
  const txs = objects_('Transactions').filter(t => t.staffId === user.staffId && t.createdAt >= r.obj.openedAt && t.status === 'PAID');
  const cashIn = txs.reduce((sum,t) => sum + (t.paidCurrency === 'HKD' ? Number(t.paidAmountMinor) : 0) - Number(t.changeHKDMinor),0);
  const expected = Number(r.obj.openingCashHKDMinor) + cashIn;
  updateRow_('CashSessions',r.row,{...r.obj,closingCashHKDMinor:closing,expectedCashHKDMinor:expected,
    differenceHKDMinor:closing-expected,closedAt:now_(),status:'CLOSED'});
  return {ok:true,expectedHKD:expected/100,differenceHKD:(closing-expected)/100};
}

function refundTransaction_(p) {
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const tx = findRow_('Transactions','transactionId',p.transactionId);
    if (!tx || tx.obj.status !== 'PAID') throw new Error('交易不存在或已處理。');
    const ids = Array.isArray(p.ticketIds) ? p.ticketIds : [];
    if (!ids.length) throw new Error('請選擇要退款的門票。');
    let amount = 0;
    ids.forEach(id => {
      const t = findRow_('Tickets','ticketId',id);
      if (!t || t.obj.transactionId !== p.transactionId || t.obj.status === 'USED' || t.obj.status === 'CANCELLED') throw new Error('門票不存在、已入場或已取消，不能退款：' + id);
      amount += Math.round(Number(t.obj.priceHKD)*100);
      updateRow_('Tickets',t.row,{...t.obj,status:'CANCELLED'});
    });
    append_('Refunds',{refundId:id_('RFD'),transactionId:p.transactionId,ticketIdsJson:JSON.stringify(ids),
      amountHKD:amount/100,reason:String(p.reason || ''),approvedBy:getUser_(p.token).staffId,createdAt:now_(),status:'APPROVED'});
    audit_(getUser_(p.token),'REFUND','TRANSACTION',p.transactionId,{ticketIds:ids,amountHKD:amount/100});
    return {ok:true,refundHKD:amount/100};
  } finally { lock.releaseLock(); }
}

function dashboard_() {
  const today = Utilities.formatDate(new Date(),CL.TZ,'yyyy-MM-dd');
  const txs = objects_('Transactions').filter(t => String(t.createdAt).substring(0,10) === today && t.status === 'PAID');
  const tickets = objects_('Tickets');
  const todayTickets = tickets.filter(t => String(t.issuedAt).substring(0,10) === today);
  const checkins = objects_('CheckIns').filter(c => String(c.checkedAt).substring(0,10) === today && c.result === 'ACCEPTED');
  const hkd = txs.filter(t => t.paidCurrency === 'HKD').reduce((s,t)=>s+Number(t.paidAmountMinor)/100,0);
  const rmb = txs.filter(t => t.paidCurrency === 'RMB').reduce((s,t)=>s+Number(t.paidAmountMinor)/100,0);
  const equivalent = txs.reduce((s,t)=>s+(Number(t.paidAmountMinor)/100)*(t.paidCurrency === 'HKD' ? 1 : Number(t.exchangeRate)),0);
  const activeTickets = todayTickets.filter(t => t.status !== 'CANCELLED');
  const usedToday = checkins.length;
  const sessions = objects_('Sessions').filter(s => String(s.active).toUpperCase() === 'TRUE').map(s => {
    const ev = findRow_('Events','eventId',s.eventId);
    const sold = tickets.filter(t=>t.sessionId===s.sessionId && t.status!=='CANCELLED').length;
    const used = tickets.filter(t=>t.sessionId===s.sessionId && t.status==='USED').length;
    return {sessionId:s.sessionId,eventName:ev ? ev.obj.nameZh : '',eventDate:s.eventDate,startTime:s.startTime,
      capacity:Number(s.capacity),sold:sold,used:used,remaining:Math.max(0,Number(s.capacity)-sold)};
  });
  return {date:today,ticketCount:activeTickets.length,transactionCount:txs.length,hkdReceived:round2_(hkd),rmbReceived:round2_(rmb),
    totalEquivalentHKD:round2_(equivalent),entered:usedToday,notEntered:Math.max(0,activeTickets.length-usedToday),
    entryRate:activeTickets.length ? round2_(usedToday/activeTickets.length*100) : 0,sessions:sessions};
}

function exportToday_(p) {
  const today = Utilities.formatDate(new Date(),CL.TZ,'yyyy-MM-dd');
  const rows = [['Date','Transaction ID','Staff','Event','Ticket Count','Currency','Paid Amount','Exchange Rate','Change HKD','Status']];
  objects_('Transactions').filter(t=>String(t.createdAt).substring(0,10)===today).forEach(t=>{
    rows.push([t.createdAt,t.transactionId,t.staffName,t.eventName,t.ticketCount,t.paidCurrency,
      Number(t.paidAmountMinor)/100,t.exchangeRate,Number(t.changeHKDMinor)/100,t.status]);
  });
  return {ok:true,filename:'CityLine-'+today+'.csv',csv:rows.map(r=>r.map(csvCell_).join(',')).join('\r\n')};
}

function audit_(user,action,type,target,details) {
  append_('AuditLogs',{logId:id_('LOG'),staffId:user.staffId||'',staffName:user.displayName||'',
    action:action,targetType:type,targetId:target,details:JSON.stringify(details||{}),createdAt:now_()});
}

function hashPassword_(password,salt) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(salt)+'|'+String(password),Utilities.Charset.UTF_8);
  return Utilities.base64Encode(bytes);
}
function getSheet_(name) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name); }
function objects_(name) {
  const sh=getSheet_(name); if(!sh || sh.getLastRow()<2) return [];
  const values=sh.getRange(1,1,sh.getLastRow(),sh.getLastColumn()).getValues();
  const headers=values.shift();
  return values.map(row=>{const o={};headers.forEach((h,i)=>o[h]=row[i] instanceof Date?Utilities.formatDate(row[i],CL.TZ,"yyyy-MM-dd'T'HH:mm:ss"):row[i]);return o;});
}
function objectsWithRows_(name) {
  const sh=getSheet_(name); if(!sh || sh.getLastRow()<2) return [];
  const values=sh.getRange(1,1,sh.getLastRow(),sh.getLastColumn()).getValues(), headers=values.shift();
  return values.map((row,i)=>{const o={};headers.forEach((h,j)=>o[h]=row[j] instanceof Date?Utilities.formatDate(row[j],CL.TZ,"yyyy-MM-dd'T'HH:mm:ss"):row[j]);return {obj:o,row:i+2};});
}
function append_(name,obj) {
  const sh=getSheet_(name), headers=CL.SHEETS[name];
  sh.appendRow(headers.map(h=>obj[h]===undefined?'':obj[h]));
}
function findRow_(name,key,value) {
  const rows=objectsWithRows_(name);
  for(let i=0;i<rows.length;i++) if(String(rows[i].obj[key])===String(value)) return rows[i];
  return null;
}
function updateRow_(name,row,obj) {
  const sh=getSheet_(name), headers=CL.SHEETS[name];
  sh.getRange(row,1,1,headers.length).setValues([headers.map(h=>obj[h]===undefined?'':obj[h])]);
}
function id_(prefix) { return prefix+'-'+Utilities.getUuid().replace(/-/g,'').substring(0,16).toUpperCase(); }
function now_() { return Utilities.formatDate(new Date(),CL.TZ,"yyyy-MM-dd'T'HH:mm:ss"); }
function round2_(n) { return Math.round(n*100)/100; }
function csvCell_(v) { const s=String(v===null?'':v); return '"'+s.replace(/"/g,'""')+'"'; }
function escapeHtml_(s) { return String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c])); }
