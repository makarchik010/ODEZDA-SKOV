/**
 * ODEZDA-SKOV — Google Apps Script backend
 * Configure Script Properties:
 * GEMINI_API_KEY, TELEGRAM_BOT_TOKEN, SITE_PASSWORD
 * setupProject() creates SHEET_ID and DRIVE_FOLDER_ID.
 */
const CONFIG = {
  MODEL: 'gemini-2.5-flash',
  SHEET_NAME: 'Wardrobe',
  OWNER_TELEGRAM_ID: '1681547868',
  HEADERS: ['ID','CreatedAt','Name','Brand','Category','Color','Size','ImageURL','WearCount','SinceWash','WashCount','NeedsWash']
};

function setupProject() {
  const props = PropertiesService.getScriptProperties();
  let sheetId = props.getProperty('SHEET_ID');
  let folderId = props.getProperty('DRIVE_FOLDER_ID');
  let ss;
  if (sheetId) {
    ss = SpreadsheetApp.openById(sheetId);
  } else {
    ss = SpreadsheetApp.create('ODEZDA-SKOV Database');
    sheetId = ss.getId();
    props.setProperty('SHEET_ID', sheetId);
  }
  let sh = ss.getSheetByName(CONFIG.SHEET_NAME) || ss.insertSheet(CONFIG.SHEET_NAME);
  if (sh.getLastRow() === 0) sh.appendRow(CONFIG.HEADERS);
  if (!folderId) {
    folderId = DriveApp.createFolder('ODEZDA-SKOV Photos').getId();
    props.setProperty('DRIVE_FOLDER_ID', folderId);
  }
  Logger.log('Spreadsheet: ' + ss.getUrl());
  Logger.log('Drive folder: ' + DriveApp.getFolderById(folderId).getUrl());
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'health') return output_({ok:true,service:'ODEZDA-SKOV'});
  if (p.action === 'telegramSetup') {
    const token = PropertiesService.getScriptProperties().getProperty('TELEGRAM_BOT_TOKEN');
    const url = ScriptApp.getService().getUrl();
    if (!token || !url) return output_({ok:false,error:'Missing bot token or deployment URL'});
    const r = telegram_('setWebhook',{url:url});
    return output_({ok:true,result:r});
  }
  if (p.action === 'list') {
    const auth = authorize_(p.token);
    if (!auth.ok) return output_(auth);
    return output_({ok:true,items:getItems_()});
  }
  if (p.action === 'login') {
    const expected = PropertiesService.getScriptProperties().getProperty('SITE_PASSWORD');
    if (!expected) return output_({ok:false,error:'SITE_PASSWORD is not configured'});
    if (!p.password || p.password !== expected) return output_({ok:false,error:'Неверный пароль'});
    const token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g,'');
    CacheService.getScriptCache().put('session:' + token,'owner',21600);
    return output_({ok:true,token:token});
  }
  return output_({ok:false,error:'Unknown action'});
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.update_id !== undefined) return output_(handleTelegramUpdate_(body));
    if (body.action === 'login') {
      const expected = PropertiesService.getScriptProperties().getProperty('SITE_PASSWORD');
      if (!expected) return output_({ok:false,error:'SITE_PASSWORD is not configured'});
      if (!body.password || body.password !== expected) return output_({ok:false,error:'Неверный пароль'});
      const token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g,'');
      CacheService.getScriptCache().put('session:' + token,'owner',21600);
      return output_({ok:true,token:token});
    }
    const auth = authorize_(body.token);
    if (!auth.ok) return output_(auth);
    const action = body.action;
    if (action === 'analyze') return output_({ok:true,item:analyzeImage_(body)});
    if (action === 'save') return output_({ok:true,item:saveItem_(body)});
    if (action === 'update') return output_({ok:true,item:updateItem_(body)});
    if (action === 'delete') return output_({ok:true,deleted:deleteItem_(body.id)});
    if (action === 'wear') return output_({ok:true,item:mutateItem_(body.id,'wear')});
    if (action === 'wash') return output_({ok:true,item:mutateItem_(body.id,'wash')});
    if (action === 'toggleWash') return output_({ok:true,item:mutateItem_(body.id,'toggle')});
    return output_({ok:false,error:'Unknown action'});
  } catch (err) {
    console.error(err && err.stack ? err.stack : err);
    return output_({ok:false,error:String(err.message || err)});
  }
}

function output_(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
function authorize_(token) {
  if (!token || CacheService.getScriptCache().get('session:' + token) !== 'owner') return {ok:false,error:'Требуется вход'};
  return {ok:true};
}
function sheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('Сначала запусти setupProject()');
  return SpreadsheetApp.openById(id).getSheetByName(CONFIG.SHEET_NAME);
}
function getItems_() {
  const sh = sheet_();
  if (sh.getLastRow() < 2) return [];
  const values = sh.getRange(2,1,sh.getLastRow()-1,CONFIG.HEADERS.length).getValues();
  return values.filter(r => r[0] !== '').map(r => ({
    id:String(r[0]),createdAt:r[1] instanceof Date ? r[1].toISOString() : String(r[1] || ''),
    name:String(r[2] || ''),brand:String(r[3] || ''),category:String(r[4] || 'Верх'),
    color:String(r[5] || ''),size:String(r[6] || ''),image:String(r[7] || ''),
    wear:Number(r[8] || 0),since:Number(r[9] || 0),wash:Number(r[10] || 0),
    dirty:r[11] === true || String(r[11]).toLowerCase() === 'true',fav:false
  }));
}
function saveItem_(d) {
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const id = Utilities.getUuid();
    let image = String(d.image || '');
    if (d.imageBase64) image = saveImage_(d.imageBase64,d.fileName || 'wardrobe.jpg',d.mimeType || 'image/jpeg');
    const item = [id,new Date(),clean_(d.name,120),clean_(d.brand,100),clean_(d.category,40),clean_(d.color,60),clean_(d.size,30),image,0,0,0,false];
    if (!item[2]) throw new Error('Укажи название вещи');
    sheet_().appendRow(item);
    return itemToObject_(item);
  } finally { lock.releaseLock(); }
}
function updateItem_(d) {
  const id = String(d.id || '');
  if (!id) throw new Error('Не указан ID');
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sh = sheet_(), row = findRow_(sh,id);
    if (!row) throw new Error('Вещь не найдена');
    const old = sh.getRange(row,1,1,CONFIG.HEADERS.length).getValues()[0];
    const fields = ['name','brand','category','color','size'];
    const cols = {name:3,brand:4,category:5,color:6,size:7};
    fields.forEach(k => { if (d[k] !== undefined) old[cols[k]-1] = clean_(d[k],120); });
    if (d.imageBase64) old[7] = saveImage_(d.imageBase64,d.fileName || 'wardrobe.jpg',d.mimeType || 'image/jpeg');
    else if (d.image !== undefined) old[7] = String(d.image);
    sh.getRange(row,1,1,CONFIG.HEADERS.length).setValues([old]);
    return itemToObject_(old);
  } finally { lock.releaseLock(); }
}
function deleteItem_(id) {
  const sh = sheet_(), row = findRow_(sh,String(id || ''));
  if (!row) throw new Error('Вещь не найдена');
  sh.deleteRow(row); return true;
}
function mutateItem_(id,mode) {
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sh = sheet_(), row = findRow_(sh,String(id || ''));
    if (!row) throw new Error('Вещь не найдена');
    const r = sh.getRange(row,1,1,CONFIG.HEADERS.length), a = r.getValues()[0];
    if (mode === 'wear') { a[8] = Number(a[8]||0)+1; a[9] = Number(a[9]||0)+1; }
    if (mode === 'wash') { a[10] = Number(a[10]||0)+1; a[9] = 0; a[11] = false; }
    if (mode === 'toggle') a[11] = !(a[11] === true || String(a[11]).toLowerCase()==='true');
    r.setValues([a]); return itemToObject_(a);
  } finally { lock.releaseLock(); }
}
function findRow_(sh,id) {
  if (sh.getLastRow()<2) return 0;
  const hit = sh.getRange(2,1,sh.getLastRow()-1,1).createTextFinder(id).matchEntireCell(true).findNext();
  return hit ? hit.getRow() : 0;
}
function itemToObject_(r) {
  return {id:String(r[0]),createdAt:r[1] instanceof Date?r[1].toISOString():String(r[1]||''),name:String(r[2]||''),brand:String(r[3]||''),category:String(r[4]||''),color:String(r[5]||''),size:String(r[6]||''),image:String(r[7]||''),wear:Number(r[8]||0),since:Number(r[9]||0),wash:Number(r[10]||0),dirty:r[11]===true};
}
function clean_(v,max) { return String(v == null ? '' : v).trim().slice(0,max); }
function saveImage_(b64,name,mime) {
  const folderId = PropertiesService.getScriptProperties().getProperty('DRIVE_FOLDER_ID');
  if (!folderId) throw new Error('Сначала запусти setupProject()');
  const bytes = Utilities.base64Decode(String(b64).replace(/^data:[^,]+,/,''));
  if (bytes.length > 4*1024*1024) throw new Error('Фото слишком большое: максимум 4 МБ');
  const blob = Utilities.newBlob(bytes,mime || 'image/jpeg',name || 'wardrobe.jpg');
  const file = DriveApp.getFolderById(folderId).createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
  return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1200';
}
function analyzeImage_(d) {
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) throw new Error('Не задан GEMINI_API_KEY');
  if (!d.imageBase64) throw new Error('Не передано фото');
  const raw = String(d.imageBase64), b64 = raw.replace(/^data:[^,]+,/,'');
  const mime = d.mimeType || ((raw.match(/^data:([^;]+)/)||[])[1]) || 'image/jpeg';
  const prompt = 'Определи предмет одежды на фото. Верни только JSON с полями name, brand, category, color, size. Если бренд или размер нельзя определить, верни пустую строку. category строго одно из: Верх, Низ, Обувь, Аксессуары. Не выдумывай бренд и размер.';
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + CONFIG.MODEL + ':generateContent?key=' + encodeURIComponent(key);
  const res = UrlFetchApp.fetch(url,{method:'post',contentType:'application/json',payload:JSON.stringify({contents:[{parts:[{text:prompt},{inline_data:{mime_type:mime,data:b64}}]}],generationConfig:{responseMimeType:'application/json'}}),muteHttpExceptions:true});
  const data = JSON.parse(res.getContentText());
  if (res.getResponseCode() >= 300) throw new Error('Gemini API: ' + ((data.error||{}).message || res.getResponseCode()));
  const text = (((data.candidates||[])[0]||{}).content||{}).parts?.[0]?.text || '{}';
  return JSON.parse(text);
}
function telegram_(method,payload) {
  const token = PropertiesService.getScriptProperties().getProperty('TELEGRAM_BOT_TOKEN');
  if (!token) throw new Error('Не задан TELEGRAM_BOT_TOKEN');
  const r = UrlFetchApp.fetch('https://api.telegram.org/bot'+token+'/'+method,{method:'post',payload:payload,muteHttpExceptions:true});
  const data = JSON.parse(r.getContentText());
  if (!data.ok) throw new Error(data.description || 'Telegram API error');
  return data.result;
}
function handleTelegramUpdate_(u) {
  const msg = u.message || u.edited_message;
  if (!msg || !msg.from || String(msg.from.id)!==CONFIG.OWNER_TELEGRAM_ID) return {ok:true,ignored:true};
  const chat = msg.chat.id, text = String(msg.text || '').trim();
  const props = PropertiesService.getScriptProperties();
  if (text === '/start' || text === '/help') {
    telegram_('sendMessage',{chat_id:chat,text:'ODEZDA-SKOV\\n\\nОтправь фото вещи — я распознаю её и добавлю в гардероб.\\nКоманды: /wardrobe, /stats, /help'});
  } else if (text === '/wardrobe') {
    const list = getItems_();
    telegram_('sendMessage',{chat_id:chat,text:list.length ? 'В гардеробе '+list.length+' вещей:\\n'+list.slice(0,25).map(x=>'• '+x.name+' — '+x.id).join('\\n') : 'Гардероб пока пуст.'});
  } else if (text === '/stats') {
    const list=getItems_(); telegram_('sendMessage',{chat_id:chat,text:'Вещей: '+list.length+'\\nНосок: '+list.reduce((a,x)=>a+x.wear,0)+'\\nНужна стирка: '+list.filter(x=>x.dirty).length});
  } else if (text.startsWith('/delete ')) {
    const id=text.slice(8).trim(); try { deleteItem_(id); telegram_('sendMessage',{chat_id:chat,text:'Вещь удалена.'}); } catch(err) { telegram_('sendMessage',{chat_id:chat,text:err.message}); }
  } else if (text.startsWith('/edit ')) {
    const id=text.slice(6).trim();
    if (!findRow_(sheet_(),id)) telegram_('sendMessage',{chat_id:chat,text:'Не нашёл вещь с таким ID.'});
    else { props.setProperty('TG_EDIT_'+chat,id); telegram_('sendMessage',{chat_id:chat,text:'Отправь данные одной строкой:\n/set Название | Бренд | Категория | Цвет | Размер'}); }
  } else if (text.startsWith('/set ')) {
    const id=props.getProperty('TG_EDIT_'+chat);
    if (!id) telegram_('sendMessage',{chat_id:chat,text:'Сначала выполни /edit ID.'});
    else {
      const p=text.slice(5).split('|').map(x=>x.trim());
      if (p.length!==5 || !p[0]) telegram_('sendMessage',{chat_id:chat,text:'Формат: /set Название | Бренд | Категория | Цвет | Размер'});
      else { updateItem_({id:id,name:p[0],brand:p[1],category:p[2],color:p[3],size:p[4]}); props.deleteProperty('TG_EDIT_'+chat); telegram_('sendMessage',{chat_id:chat,text:'Изменения сохранены.'}); }
    }
  } else if (msg.photo && msg.photo.length) {
    const photo=msg.photo[msg.photo.length-1];
    const f=telegram_('getFile',{file_id:photo.file_id});
    const token=props.getProperty('TELEGRAM_BOT_TOKEN');
    const blob=UrlFetchApp.fetch('https://api.telegram.org/file/bot'+token+'/'+f.file_path).getBlob();
    const b64=Utilities.base64Encode(blob.getBytes());
    const mime=blob.getContentType()||'image/jpeg';
    const imageUrl=saveImage_(b64,'telegram-'+Date.now()+'.jpg',mime);
    const guess=analyzeImage_({imageBase64:b64,mimeType:mime});
    props.setProperty('TG_PENDING_'+chat,JSON.stringify({image:imageUrl,name:guess.name||'Новая вещь',brand:guess.brand||'',category:guess.category||'Верх',color:guess.color||'',size:guess.size||''}));
    telegram_('sendMessage',{chat_id:chat,text:'Распознал вещь:\\nНазвание: '+(guess.name||'Неизвестно')+'\\nБренд: '+(guess.brand||'не определён')+'\\nКатегория: '+(guess.category||'Верх')+'\\nЦвет: '+(guess.color||'не определён')+'\\n\\nОтправь /save чтобы добавить или /cancel чтобы отменить.'});
  } else if (text === '/save') {
    const pending=props.getProperty('TG_PENDING_'+chat);
    if (!pending) telegram_('sendMessage',{chat_id:chat,text:'Сначала отправь фото вещи.'});
    else { const d=JSON.parse(pending); saveItem_(d); props.deleteProperty('TG_PENDING_'+chat); telegram_('sendMessage',{chat_id:chat,text:'Вещь добавлена в гардероб.'}); }
  } else if (text === '/cancel') {
    props.deleteProperty('TG_PENDING_'+chat); telegram_('sendMessage',{chat_id:chat,text:'Добавление отменено.'});
  } else {
    telegram_('sendMessage',{chat_id:chat,text:'Не понял команду. Отправь фото вещи или /help.'});
  }
  return {ok:true};
}

/**
 * Telegram polling fallback.
 * Apps Script ContentService responds with a 302 redirect, which Telegram
 * rejects for webhooks. Polling avoids the webhook redirect limitation.
 * Run setupTelegramPolling() once from the Apps Script editor.
 */
function setupTelegramPolling() {
  // Remove webhook and discard stale queued updates from the failed webhook.
  telegram_('deleteWebhook', {drop_pending_updates: 'true'});
  PropertiesService.getScriptProperties().deleteProperty('TG_UPDATE_OFFSET');

  // Ensure there is exactly one polling trigger.
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'pollTelegramUpdates') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('pollTelegramUpdates').timeBased().everyMinutes(1).create();

  // First check immediately; subsequent checks run once per minute.
  pollTelegramUpdates();
  Logger.log('Telegram polling enabled. Updates are checked every minute.');
}

function pollTelegramUpdates() {
  const props = PropertiesService.getScriptProperties();
  const offset = Number(props.getProperty('TG_UPDATE_OFFSET') || 0);
  const updates = telegram_('getUpdates', {
    offset: String(offset),
    timeout: '0',
    allowed_updates: JSON.stringify(['message'])
  });

  (updates || []).forEach(function(update) {
    // Advance only after successful processing so a failed update can retry.
    handleTelegramUpdate_(update);
    props.setProperty('TG_UPDATE_OFFSET', String(update.update_id + 1));
  });
}

function testGemini() {
  const key=PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) throw new Error('Нет GEMINI_API_KEY');
  const url='https://generativelanguage.googleapis.com/v1beta/models/'+CONFIG.MODEL+':generateContent?key='+encodeURIComponent(key);
  const r=UrlFetchApp.fetch(url,{method:'post',contentType:'application/json',payload:JSON.stringify({contents:[{parts:[{text:'Ответь одним словом: работает'}]}]}),muteHttpExceptions:true});
  Logger.log(r.getResponseCode()+' '+r.getContentText().slice(0,1000));
}
function testTelegramToken() {
  const r=telegram_('getMe',{}); Logger.log(JSON.stringify(r));
}
