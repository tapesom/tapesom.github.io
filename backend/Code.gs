/**
 * TAPE SOM · Servidor do Briefing + Painel administrativo
 * Google Apps Script (projeto independente) que usa a Planilha Google SPREADSHEET_ID.
 *
 * Duas implantações (Implantar > Nova implantação > App da Web):
 *  1) "Receber briefings": Executar como EU · Acesso: Qualquer pessoa  -> URL vai no app do cliente (ENDPOINT)
 *  2) "Painel admin":      Executar como USUÁRIO QUE ACESSA · Acesso: Qualquer pessoa com Conta do Google
 *     Só entra quem tiver a planilha compartilhada como Editor.
 */

// ID da planilha (está no link dela: /spreadsheets/d/ESTE_ID/edit)
const SPREADSHEET_ID = '1nV0JtYa-jYHtcmXId1owTe1ql_fRAbPSCb-PgNHjv4s';
function ss_(){ return SpreadsheetApp.openById(SPREADSHEET_ID); }

const SHEET_EVENTOS = 'Eventos';
const SHEET_DJS = 'DJs';
const SHEET_CONFIG = 'Config';

const COLS = ['id','token','criadoEm','atualizadoEm','origem','tipo','nome','data','hCer','hRec','hFim','local',
  'contato','telefone','convidados','status','djId','djNome','enviadoDjEm','obsInternas','briefing','historico'];
const DJ_COLS = ['id','nome','telefone','ativo','obs'];
const STATUS = ['aguardando_briefing','novo','encaminhado','confirmado','em_andamento','finalizado','cancelado'];
const TIPOS = {casamento:'Casamento',debutante:'15 anos / Debutante',formatura:'Formatura',corporativo:'Corporativo / Palestra',aniversario:'Aniversário / Outro'};

/* ===================== SETUP ===================== */
function setup(){
  const ss = ss_();
  ensureSheet_(ss, SHEET_EVENTOS, COLS);
  ensureSheet_(ss, SHEET_DJS, DJ_COLS);
  const cfg = ensureSheet_(ss, SHEET_CONFIG, ['chave','valor','explicação']);
  const defaults = [
    ['EMAIL_AVISO', Session.getEffectiveUser().getEmail(), 'E-mail que recebe aviso de briefing novo (vazio = não envia)'],
    ['TELEGRAM_TOKEN', '', 'Token do bot do Telegram (BotFather)'],
    ['TELEGRAM_CHAT_ID', '', 'Preenchido sozinho ao clicar em "Testar aviso" no painel'],
    ['CALLMEBOT_PHONE', '', 'Opcional: número com +55 para CallMeBot'],
    ['CALLMEBOT_KEY', '', 'Opcional: apikey do CallMeBot'],
    ['ADMIN_URL', '', 'Link do painel admin (vai no aviso)'],
    ['SITE_URL', 'https://tapesom.github.io/', 'Endereço do app do cliente'],
    ['NOMES_EQUIPE', '', 'Opcional: nome no histórico. Ex.: email@gmail.com=Willian; outro@gmail.com=Ana. Vazio = "Tape Som"']
  ];
  const have = cfg.getDataRange().getValues().map(r=>r[0]);
  defaults.forEach(d=>{ if(have.indexOf(d[0])<0) cfg.appendRow(d); });
  cfg.setColumnWidth(1,170); cfg.setColumnWidth(2,320); cfg.setColumnWidth(3,420);
  return 'ok';
}
function ensureSheet_(ss, name, header){
  let sh = ss.getSheetByName(name);
  if(!sh){ sh = ss.insertSheet(name); }
  if(sh.getLastRow()===0){ sh.appendRow(header); sh.setFrozenRows(1); sh.getRange(1,1,1,header.length).setFontWeight('bold'); }
  return sh;
}
function cfg_(){
  const sh = ss_().getSheetByName(SHEET_CONFIG); const o={};
  if(sh) sh.getDataRange().getValues().slice(1).forEach(r=>{ if(r[0]) o[String(r[0]).trim()] = String(r[1]||'').trim(); });
  return o;
}
function setCfg_(key,val){
  const sh = ss_().getSheetByName(SHEET_CONFIG);
  const vals = sh.getDataRange().getValues();
  for(let i=1;i<vals.length;i++) if(vals[i][0]===key){ sh.getRange(i+1,2).setValue(val); return; }
  sh.appendRow([key,val,'']);
}

/* ===================== HTTP ===================== */
function doGet(e){
  if(!isAdmin_()){
    return HtmlService.createHtmlOutput('<p style="font-family:sans-serif;padding:24px">Acesso restrito à Tape Som.</p>')
      .setTitle('Tape Som');
  }
  return HtmlService.createTemplateFromFile('Admin').evaluate()
    .setTitle('Painel Tape Som')
    .addMetaTag('viewport','width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Recebe o briefing do app do cliente (corpo JSON como text/plain). */
function doPost(e){
  let out;
  try{
    const raw = (e && e.postData && e.postData.contents) || '';
    if(raw.length > 29000000) throw new Error('arquivo grande demais');
    const body = JSON.parse(raw);
    if(body.action === 'upload') out = upload_(body);
    else if(body.action === 'submit'){
      if(raw.length > 60000) throw new Error('grande demais');
      out = submit_(body.briefing || {}, body.id, body.token);
    } else throw new Error('ação inválida');
  }catch(err){
    out = {ok:false, error:String(err && err.message || err)};
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ===================== MÚSICAS DO CLIENTE (Google Drive) ===================== */
const AUDIO_MAX = 20*1024*1024;          // 20 MB por arquivo
const AUDIO_EXT = /\.(mp3|m4a|aac|wav|ogg|oga|opus|flac|wma|amr|3gp|mp4|caf|aif|aiff|webm)$/i;
const UPLOADS_POR_BRIEFING = 30, UPLOADS_POR_DIA = 300;

function audioRoot_(){
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('AUDIO_FOLDER_ID');
  if(id){ try{ return DriveApp.getFolderById(id); }catch(e){} }
  const f = DriveApp.createFolder('Tape Som - Músicas dos clientes');
  props.setProperty('AUDIO_FOLDER_ID', f.getId());
  return f;
}
function upKey_(up){ const k = String(up||'').replace(/[^a-zA-Z0-9]/g,'').slice(0,24); if(k.length<12) throw new Error('chave inválida'); return k; }
function audioFolder_(up, create){
  const it = audioRoot_().searchFolders("title contains '["+up+"]'");
  if(it.hasNext()) return it.next();
  return create ? audioRoot_().createFolder('['+up+']') : null;
}
function upload_(b){
  const up = upKey_(b.up);
  const name = clean_(b.fileName,120).replace(/[\\/:*?"<>|]/g,'_') || 'audio';
  const mime = clean_(b.mime,60);
  if(!(/^audio\//i.test(mime) || AUDIO_EXT.test(name))) throw new Error('Envie só arquivos de áudio (MP3, M4A, WAV...).');
  const bytes = Utilities.base64Decode(String(b.b64||''));
  if(!bytes.length) throw new Error('arquivo vazio');
  if(bytes.length > AUDIO_MAX) throw new Error('Arquivo maior que 20 MB.');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  let folder;
  try{
    const props = PropertiesService.getScriptProperties();
    const dayKey = 'UP_'+Utilities.formatDate(new Date(),'America/Sao_Paulo','yyyyMMdd');
    const n = +(props.getProperty(dayKey)||0);
    if(n >= UPLOADS_POR_DIA) throw new Error('Limite diário de envios atingido. Tente amanhã ou mande pelo WhatsApp.');
    props.setProperty(dayKey, String(n+1));
    folder = audioFolder_(up, true);
  } finally { lock.releaseLock(); }
  let count=0; const fs=folder.getFiles(); while(fs.hasNext()){ fs.next(); count++; }
  if(count >= UPLOADS_POR_BRIEFING) throw new Error('Limite de músicas para este briefing atingido.');
  const mom = clean_(b.momento,60).replace(/[\\/:*?"<>|]/g,'_');
  const file = folder.createFile(Utilities.newBlob(bytes, /^audio\//i.test(mime)?mime:'application/octet-stream', (mom?mom+' - ':'')+name));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return {ok:true, audio:{id:file.getId(), name:name, size:bytes.length, url:'https://drive.google.com/file/d/'+file.getId()+'/view'}};
}
function nameAudioFolder_(b, id){
  try{
    if(!b.up) return;
    const up = upKey_(b.up); const f = audioFolder_(up, false); if(!f) return;
    f.setName([clean_(b.data,10), clean_(b.nome,80), id, '['+up+']'].filter(String).join(' - '));
  }catch(e){}
}

function clean_(v,max){ return String(v==null?'':v).replace(/[\u0000-\u001f]/g,' ').slice(0,max||300); }

function submit_(b, id, token){
  if(!b || typeof b!=='object') throw new Error('dados vazios');
  if(!clean_(b.nome) || !clean_(b.data)) throw new Error('faltam nome ou data');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    const sh = ss_().getSheetByName(SHEET_EVENTOS);
    const now = new Date().toISOString();
    const fields = {
      tipo:clean_(b.tipo,30), nome:clean_(b.nome,120), data:clean_(b.data,10), hCer:clean_(b.hCer,5), hRec:clean_(b.hRec,5), hFim:clean_(b.hFim,5),
      local:clean_(b.local,200), contato:clean_(b.contato,100), telefone:clean_(b.telefone,30), convidados:clean_(b.convidados,10),
      briefing: JSON.stringify(b).slice(0,49000)
    };
    // Atualização pelo próprio cliente (mesmo id + token)
    if(id && token){
      const r = findRow_(sh, id);
      if(r && sh.getRange(r, COLS.indexOf('token')+1).getValue()===token){
        const row = sh.getRange(r,1,1,COLS.length).getValues()[0];
        Object.keys(fields).forEach(k=>row[COLS.indexOf(k)] = fields[k]);
        row[COLS.indexOf('atualizadoEm')] = now;
        if(row[COLS.indexOf('status')]==='aguardando_briefing') row[COLS.indexOf('status')]='novo';
        row[COLS.indexOf('historico')] = appendHist_(row[COLS.indexOf('historico')], 'Cliente atualizou o briefing');
        sh.getRange(r,1,1,COLS.length).setValues([row]);
        nameAudioFolder_(b, id);
        notify_('✏️ Briefing ATUALIZADO pelo cliente', fields);
        return {ok:true, id:id, token:token, updated:true};
      }
    }
    const newId = 'TS' + Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyMMdd') + '-' + Math.random().toString(36).slice(2,6).toUpperCase();
    const newToken = Utilities.getUuid();
    const row = COLS.map(c=>'');
    Object.keys(fields).forEach(k=>row[COLS.indexOf(k)] = fields[k]);
    row[COLS.indexOf('id')] = newId; row[COLS.indexOf('token')] = newToken;
    row[COLS.indexOf('criadoEm')] = now; row[COLS.indexOf('atualizadoEm')] = now;
    row[COLS.indexOf('origem')] = 'cliente'; row[COLS.indexOf('status')] = 'novo';
    row[COLS.indexOf('historico')] = appendHist_('', 'Briefing recebido do cliente');
    sh.getRange(sh.getLastRow()+1, 1, 1, COLS.length).setNumberFormat('@').setValues([row]);
    nameAudioFolder_(b, newId);
    notify_('🎵 NOVO BRIEFING recebido', fields, newId);
    return {ok:true, id:newId, token:newToken};
  } finally { lock.releaseLock(); }
}

const ST_LABEL = {aguardando_briefing:'Aguardando briefing',novo:'Briefing novo',encaminhado:'Enviado ao DJ',confirmado:'Confirmado',em_andamento:'Em andamento',finalizado:'Finalizado',cancelado:'Cancelado'};
/** Nome que aparece no histórico. Config NOMES_EQUIPE: "email@x.com=Ana; outro@y.com=Bruno". Padrão: "Tape Som". */
function quem_(){
  const email = String(Session.getActiveUser().getEmail()||'').toLowerCase().trim();
  const map = String(cfg_().NOMES_EQUIPE||'');
  for(const par of map.split(/[;\n]/)){
    const i = par.indexOf('='); if(i<0) continue;
    if(par.slice(0,i).trim().toLowerCase()===email) return clean_(par.slice(i+1).trim(),40) || 'Tape Som';
  }
  return 'Tape Som';
}
/** Rode uma vez no editor: troca o nome/e-mail pessoal por "Tape Som" no histórico já gravado. */
function limparHistorico(){
  const sh = ss_().getSheetByName(SHEET_EVENTOS); const n = sh.getLastRow()-1; if(n<1) return 0;
  const col = COLS.indexOf('historico')+1; const rg = sh.getRange(2,col,n,1); const vals = rg.getValues(); let c=0;
  vals.forEach(r=>{ let arr=[]; try{ arr=JSON.parse(r[0]||'[]'); }catch(e){ return; }
    const novo = arr.map(h=>h.replace(/^(\d\d\/\d\d \d\d:\d\d · )[^:·]+@?[^:·]*: /,'$1Tape Som: ')
      .replace(/status → (\w+)$/,(m,k)=>'status → '+(ST_LABEL[k]||k)));
    const j = JSON.stringify(novo); if(j!==r[0]){ r[0]=j; c++; } });
  rg.setValues(vals); return c;
}
function appendHist_(h, msg){
  const t = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM HH:mm');
  let arr=[]; try{ arr = JSON.parse(h||'[]'); }catch(e){}
  arr.push(t+' · '+msg); return JSON.stringify(arr.slice(-50));
}
function findRow_(sh, id){
  const ids = sh.getRange(2,1,Math.max(sh.getLastRow()-1,1),1).getValues();
  for(let i=0;i<ids.length;i++) if(String(ids[i][0])===String(id)) return i+2;
  return 0;
}
function fmtData_(d){ const p=String(d||'').split('-'); return p.length===3 ? p[2]+'/'+p[1]+'/'+p[0] : d; }

/* ===================== AVISOS ===================== */
function notify_(titulo, f, id){
  const c = cfg_();
  const linhas = [titulo, '', (TIPOS[f.tipo]||f.tipo)+': '+f.nome, '📅 '+fmtData_(f.data)+'  📍 '+f.local,
    '👤 '+f.contato+' · '+f.telefone];
  if(c.ADMIN_URL) linhas.push('', 'Abrir no painel: '+c.ADMIN_URL);
  const txt = linhas.join('\n');
  const res = [];
  if(c.TELEGRAM_TOKEN && c.TELEGRAM_CHAT_ID){
    try{ UrlFetchApp.fetch('https://api.telegram.org/bot'+c.TELEGRAM_TOKEN+'/sendMessage',
      {method:'post', payload:{chat_id:c.TELEGRAM_CHAT_ID, text:txt, disable_web_page_preview:'true'}, muteHttpExceptions:true}); res.push('telegram'); }catch(e){}
  }
  if(c.CALLMEBOT_PHONE && c.CALLMEBOT_KEY){
    try{ UrlFetchApp.fetch('https://api.callmebot.com/whatsapp.php?phone='+encodeURIComponent(c.CALLMEBOT_PHONE)+
      '&text='+encodeURIComponent(txt)+'&apikey='+encodeURIComponent(c.CALLMEBOT_KEY), {muteHttpExceptions:true}); res.push('whatsapp'); }catch(e){}
  }
  if(c.EMAIL_AVISO){
    try{ MailApp.sendEmail(c.EMAIL_AVISO, titulo+': '+f.nome+' ('+fmtData_(f.data)+')', txt); res.push('email'); }catch(e){}
  }
  return res;
}

/* ===================== ADMIN (google.script.run) ===================== */
function isAdmin_(){
  const email = Session.getActiveUser().getEmail();
  if(!email) return false;
  // Só passa quem consegue ler a planilha (dono ou quem ela foi compartilhada).
  try{ ss_().getSheetByName(SHEET_CONFIG).getRange(1,1).getValue(); return true; }catch(e){ return false; }
}
function guard_(){ if(!isAdmin_()) throw new Error('Acesso negado'); }

function adminBootstrap(){
  guard_();
  const c = cfg_();
  return {user: Session.getActiveUser().getEmail(), eventos: listEventos_(), djs: listDjs_(),
    config:{telegram: !!(c.TELEGRAM_TOKEN), telegramChat: !!c.TELEGRAM_CHAT_ID, email: c.EMAIL_AVISO||'', callmebot: !!(c.CALLMEBOT_KEY), site: c.SITE_URL||''}};
}
function listEventos_(){
  const sh = ss_().getSheetByName(SHEET_EVENTOS);
  if(sh.getLastRow()<2) return [];
  return sh.getRange(2,1,sh.getLastRow()-1,COLS.length).getDisplayValues().map(r=>{
    const o={}; COLS.forEach((c,i)=>{ if(c!=='token') o[c]=r[i]; }); return o;
  }).filter(o=>o.id);
}
function listDjs_(){
  const sh = ss_().getSheetByName(SHEET_DJS);
  if(sh.getLastRow()<2) return [];
  return sh.getRange(2,1,sh.getLastRow()-1,DJ_COLS.length).getDisplayValues().map(r=>{
    const o={}; DJ_COLS.forEach((c,i)=>o[c]=r[i]); o.ativo = o.ativo!=='FALSE' && o.ativo!=='não'; return o;
  }).filter(o=>o.id);
}

/** Atualiza campos de um evento: status, djId, obsInternas, dados básicos. */
function adminUpdateEvento(id, patch){
  guard_();
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    const sh = ss_().getSheetByName(SHEET_EVENTOS);
    const r = findRow_(sh, id); if(!r) throw new Error('Evento não encontrado');
    const row = sh.getRange(r,1,1,COLS.length).getValues()[0];
    const who = quem_();
    const allowed = ['status','djId','obsInternas','nome','data','hCer','hRec','hFim','local','contato','telefone','tipo','convidados','enviadoDjEm'];
    Object.keys(patch||{}).forEach(k=>{
      if(allowed.indexOf(k)<0) return;
      let v = clean_(patch[k], k==='obsInternas'?3000:300);
      if(k==='status' && STATUS.indexOf(v)<0) return;
      const old = String(row[COLS.indexOf(k)]);
      if(old===v) return;
      row[COLS.indexOf(k)] = v;
      if(k==='status') row[COLS.indexOf('historico')] = appendHist_(row[COLS.indexOf('historico')], who+': status → '+(ST_LABEL[v]||v));
      if(k==='djId'){
        const dj = listDjs_().filter(d=>d.id===v)[0];
        row[COLS.indexOf('djNome')] = dj ? dj.nome : '';
        row[COLS.indexOf('historico')] = appendHist_(row[COLS.indexOf('historico')], who+': DJ → '+(dj?dj.nome:'nenhum'));
      }
      if(k==='enviadoDjEm') row[COLS.indexOf('historico')] = appendHist_(row[COLS.indexOf('historico')], who+': enviado ao DJ '+row[COLS.indexOf('djNome')]);
    });
    row[COLS.indexOf('atualizadoEm')] = new Date().toISOString();
    sh.getRange(r,1,1,COLS.length).setNumberFormat('@').setValues([row]);
    return listEventos_().filter(e=>e.id===id)[0];
  } finally { lock.releaseLock(); }
}

/** Cria um evento manual (sem briefing ainda), para montar a escala. */
function adminCreateEvento(f){
  guard_();
  if(!f || !clean_(f.nome) || !clean_(f.data)) throw new Error('Informe nome e data');
  const sh = ss_().getSheetByName(SHEET_EVENTOS);
  const row = COLS.map(c=>'');
  const now = new Date().toISOString();
  ['tipo','nome','data','hCer','hRec','hFim','local','contato','telefone','convidados','obsInternas'].forEach(k=>row[COLS.indexOf(k)] = clean_(f[k], k==='obsInternas'?3000:300));
  const id = 'TS' + Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyMMdd') + '-' + Math.random().toString(36).slice(2,6).toUpperCase();
  row[COLS.indexOf('id')] = id; row[COLS.indexOf('token')] = Utilities.getUuid();
  row[COLS.indexOf('criadoEm')] = now; row[COLS.indexOf('atualizadoEm')] = now;
  row[COLS.indexOf('origem')] = 'manual'; row[COLS.indexOf('status')] = 'aguardando_briefing';
  row[COLS.indexOf('historico')] = appendHist_('', quem_()+': evento criado no painel');
  sh.getRange(sh.getLastRow()+1,1,1,COLS.length).setNumberFormat('@').setValues([row]);
  if(f.djId) return adminUpdateEvento(id, {djId:f.djId});
  return listEventos_().filter(e=>e.id===id)[0];
}

/** Link para o cliente preencher/atualizar o briefing de um evento criado no painel. */
function adminClientLink(id){
  guard_();
  const sh = ss_().getSheetByName(SHEET_EVENTOS);
  const r = findRow_(sh, id); if(!r) throw new Error('Evento não encontrado');
  const token = sh.getRange(r, COLS.indexOf('token')+1).getValue();
  return (cfg_().SITE_URL || 'https://tapesom.github.io/') + '#e=' + id + '.' + token;
}

function adminSaveDj(dj){
  guard_();
  if(!dj || !clean_(dj.nome)) throw new Error('Informe o nome do DJ');
  const sh = ss_().getSheetByName(SHEET_DJS);
  const tel = clean_(dj.telefone,30).replace(/\D/g,'');
  if(dj.id){
    const r = findRow_(sh, dj.id); if(!r) throw new Error('DJ não encontrado');
    sh.getRange(r,1,1,DJ_COLS.length).setNumberFormat('@').setValues([[dj.id, clean_(dj.nome,80), tel, dj.ativo===false?'FALSE':'TRUE', clean_(dj.obs,300)]]);
  } else {
    const id = 'DJ' + Math.random().toString(36).slice(2,7).toUpperCase();
    sh.getRange(sh.getLastRow()+1,1,1,DJ_COLS.length).setNumberFormat('@').setValues([[id, clean_(dj.nome,80), tel, 'TRUE', clean_(dj.obs,300)]]);
  }
  return listDjs_();
}

/** Testa os avisos e descobre o chat do Telegram (mande /start ao bot antes). */
function adminTestNotify(){
  guard_();
  const c = cfg_(); const msgs=[];
  if(c.TELEGRAM_TOKEN && !c.TELEGRAM_CHAT_ID){
    const r = UrlFetchApp.fetch('https://api.telegram.org/bot'+c.TELEGRAM_TOKEN+'/getUpdates', {muteHttpExceptions:true});
    const j = JSON.parse(r.getContentText()||'{}');
    const upd = (j.result||[]).filter(u=>u.message && u.message.chat).pop();
    if(upd){ setCfg_('TELEGRAM_CHAT_ID', String(upd.message.chat.id)); msgs.push('Chat do Telegram encontrado.'); }
    else msgs.push('Telegram: mande /start para o seu bot e clique de novo.');
  }
  const sent = notify_('✅ Teste de aviso do painel Tape Som', {tipo:'casamento', nome:'Evento de teste', data:'2027-01-01', local:'Local teste', contato:'Tape Som', telefone:''});
  msgs.push('Enviado por: '+(sent.join(', ')||'nenhum canal configurado'));
  return msgs.join(' ');
}

function include_(f){ return HtmlService.createHtmlOutputFromFile(f).getContent(); }

/** Rode uma vez no editor para autorizar o acesso ao Google Drive e criar a pasta das músicas. */
function autorizarDrive(){ return audioRoot_().getUrl(); }
