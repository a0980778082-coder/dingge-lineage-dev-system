const SHEETS = {
  USERS: 'Users',
  PROJECTS: 'Projects',
  TICKETS: 'Tickets',
  BATCHES: 'Batches'
};

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheet_(ss, SHEETS.USERS, ['id','username','passwordHash','name','role','skillsJson','createdAt']);
  ensureSheet_(ss, SHEETS.PROJECTS, ['id','json']);
  ensureSheet_(ss, SHEETS.TICKETS, ['id','json']);
  ensureSheet_(ss, SHEETS.BATCHES, ['id','json']);

  const us = ss.getSheetByName(SHEETS.USERS);
  if (us.getLastRow() === 1) {
    appendUser_(us, {id:'U-ADMIN', username:'admin', password:'1234', name:'管理員', role:'ADMIN', skills:[]});
    appendUser_(us, {id:'U-E1', username:'engineer1', password:'1234', name:'工程師 A', role:'ENGINEER', skills:['NPC','怪物','掉落','活動']});
    appendUser_(us, {id:'U-E2', username:'engineer2', password:'1234', name:'工程師 B', role:'ENGINEER', skills:['裝備','道具','技能','商城']});
    appendUser_(us, {id:'U-E3', username:'engineer3', password:'1234', name:'工程師 C', role:'ENGINEER', skills:['網站','登入器','資料庫','BUG']});
  }

  const ps = ss.getSheetByName(SHEETS.PROJECTS);
  if (ps.getLastRow() === 1) {
    const p = {id:'P-001', name:'戰神天堂', version:'1.0', status:'開發中', description:'主要開發專案', createdAt:new Date().toISOString()};
    ps.appendRow([p.id, JSON.stringify(p)]);
  }
  return '設定完成。請部署成網頁應用程式。';
}

function doGet() {
  return json_({ok:true, data:{name:'Lineage Ticket API', status:'running'}});
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = body.action || '';
    const payload = body.payload || {};
    const token = body.token || '';

    if (action === 'login') return json_({ok:true, data:login_(payload)});

    const actor = auth_(token);
    if (!actor) throw new Error('登入已過期，請重新登入');

    let data;
    switch (action) {
      case 'bootstrap': data = bootstrap_(); break;
      case 'saveTicket': requireRole_(actor,['ADMIN','ENGINEER']); data = saveJsonEntity_(SHEETS.TICKETS, payload.ticket); break;
      case 'deleteTicket': requireRole_(actor,['ADMIN']); data = deleteEntity_(SHEETS.TICKETS, payload.id); break;
      case 'saveProject': requireRole_(actor,['ADMIN']); data = saveJsonEntity_(SHEETS.PROJECTS, payload.project); break;
      case 'saveBatch': requireRole_(actor,['ADMIN']); data = saveJsonEntity_(SHEETS.BATCHES, payload.batch); break;
      case 'saveUser': requireRole_(actor,['ADMIN']); data = saveUser_(payload.user); break;
      default: throw new Error('未知操作：' + action);
    }
    return json_({ok:true, data:data});
  } catch (err) {
    return json_({ok:false, error:String(err && err.message ? err.message : err)});
  }
}

function login_(p) {
  const users = readUsers_();
  const user = users.find(u => u.username === String(p.username || '').trim());
  if (!user || user.passwordHash !== hash_(String(p.password || ''))) throw new Error('帳號或密碼錯誤');
  const token = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getScriptCache().put('TOKEN_' + token, user.id, 21600);
  return {id:user.id, username:user.username, name:user.name, role:user.role, skills:user.skills, token:token};
}

function auth_(token) {
  if (!token) return null;
  const id = CacheService.getScriptCache().get('TOKEN_' + token);
  if (!id) return null;
  return readUsers_().find(u => u.id === id) || null;
}

function bootstrap_() {
  return {
    users: readUsers_().map(u => ({id:u.id, username:u.username, name:u.name, role:u.role, skills:u.skills})),
    projects: readJsonEntities_(SHEETS.PROJECTS),
    tickets: readJsonEntities_(SHEETS.TICKETS),
    batches: readJsonEntities_(SHEETS.BATCHES),
    notifications: []
  };
}

function saveUser_(u) {
  if (!u || !u.id) throw new Error('工程師資料不完整');
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.USERS);
  const rows = sh.getDataRange().getValues();
  let row = -1;
  for (let i=1;i<rows.length;i++) if (rows[i][0] === u.id) { row = i+1; break; }
  const existing = row > 0 ? rows[row-1] : null;
  const passwordHash = u.password ? hash_(u.password) : (existing ? existing[2] : hash_('1234'));
  const values = [u.id, u.username, passwordHash, u.name, u.role || 'ENGINEER', JSON.stringify(u.skills || []), existing ? existing[6] : new Date().toISOString()];
  if (row > 0) sh.getRange(row,1,1,values.length).setValues([values]); else sh.appendRow(values);
  return {id:u.id, username:u.username, name:u.name, role:u.role || 'ENGINEER', skills:u.skills || []};
}

function appendUser_(sh,u) {
  sh.appendRow([u.id,u.username,hash_(u.password),u.name,u.role,JSON.stringify(u.skills||[]),new Date().toISOString()]);
}

function readUsers_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.USERS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2,1,sh.getLastRow()-1,7).getValues().map(r => ({
    id:r[0], username:r[1], passwordHash:r[2], name:r[3], role:r[4], skills:safeJson_(r[5],[]), createdAt:r[6]
  }));
}

function saveJsonEntity_(sheetName, obj) {
  if (!obj || !obj.id) throw new Error('資料缺少 id');
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(sheetName);
    const last = sh.getLastRow(); let row = -1;
    if (last >= 2) {
      const ids = sh.getRange(2,1,last-1,1).getValues().flat();
      const idx = ids.indexOf(obj.id); if (idx >= 0) row = idx + 2;
    }
    const vals = [obj.id, JSON.stringify(obj)];
    if (row > 0) sh.getRange(row,1,1,2).setValues([vals]); else sh.appendRow(vals);
    return obj;
  } finally { lock.releaseLock(); }
}

function deleteEntity_(sheetName,id) {
  const sh = SpreadsheetApp.getActive().getSheetByName(sheetName);
  if (!sh || sh.getLastRow() < 2) return true;
  const ids = sh.getRange(2,1,sh.getLastRow()-1,1).getValues().flat();
  const idx = ids.indexOf(id); if (idx >= 0) sh.deleteRow(idx+2);
  return true;
}

function readJsonEntities_(sheetName) {
  const sh = SpreadsheetApp.getActive().getSheetByName(sheetName);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2,2,sh.getLastRow()-1,1).getValues().flat().map(s => safeJson_(s,null)).filter(Boolean);
}

function requireRole_(actor,roles) { if (!roles.includes(actor.role)) throw new Error('你沒有此操作權限'); }
function hash_(s) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8).map(b => ('0'+((b+256)%256).toString(16)).slice(-2)).join(''); }
function safeJson_(s,fallback) { try { return JSON.parse(s); } catch(e) { return fallback; } }
function ensureSheet_(ss,name,headers) { let sh=ss.getSheetByName(name); if(!sh) sh=ss.insertSheet(name); if(sh.getLastRow()===0) sh.appendRow(headers); return sh; }
function json_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
