// Netlify Function: Haushalt-Tracker Backend
// Läuft serverseitig – hält Groq-Key & Google-Zugang geheim.
// Env-Variablen (in Netlify → Site settings → Environment variables):
//   SHEET_ID                      = Tabellen-ID des Google Sheets
//   GROQ_API_KEY                  = dein Groq-Key
//   GOOGLE_SERVICE_ACCOUNT_JSON   = kompletter Inhalt der Service-Account-JSON (als String)
//   GROQ_MODEL (optional)         = Standard: qwen/qwen3.6-27b

const { google } = require('googleapis');

let   SHEET_ID     = process.env.SHEET_ID;   // Standard; pro Request ggf. durch body.sheetId überschrieben
const GROQ_API_KEY = process.env.GROQ_API_KEY;

function extractId(v){
  v = String(v || '').trim();
  var m = v.match(/\/d\/([a-zA-Z0-9-_]+)/);   // ganze URL eingefügt?
  return m ? m[1] : v;
}
const GROQ_MODEL   = process.env.GROQ_MODEL || 'qwen/qwen3.6-27b';

function sheetsClient() {
  const creds = JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON);
  const auth = new google.auth.JWT(
    creds.client_email, null,
    String(creds.private_key).replace(/\\n/g, '\n'),
    ['https://www.googleapis.com/auth/spreadsheets']
  );
  return google.sheets({ version: 'v4', auth });
}

async function read(sheets, range) {
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range });
  return r.data.values || [];
}
async function append(sheets, range, row) {
  await sheets.spreadsheets.values.append({
    spreadsheetId: SHEET_ID, range, valueInputOption: 'USER_ENTERED',
    insertDataOption: 'INSERT_ROWS', requestBody: { values: [row] }
  });
}

function num(v){ return Number(String(v==null?'':v).replace(/[^0-9,.-]/g,'').replace(',', '.')) || 0; }
function parseDate(s){
  const m = String(s||'').match(/^(\d{1,2})\.(\d{1,2})\.(\d{2,4})$/);
  if(!m) return null;
  let y=+m[3]; if(y<100) y+=2000;
  return new Date(y, +m[2]-1, +m[1]);
}
function dstr(d){ return ('0'+d.getDate()).slice(-2)+'.'+('0'+(d.getMonth()+1)).slice(-2)+'.'+d.getFullYear(); }
function heute(){ return dstr(new Date()); }

// ---------- Konfig ----------
async function getConfig(sheets){
  const rows = await read(sheets, 'Haushalt-Listen!A4:D50');
  const categories=[], persons=[];
  rows.forEach(function(r){
    if(r[0]) categories.push({ name:String(r[0]).trim(), emoji: r[1]?String(r[1]):'📦' });
    if(r[3]) persons.push(String(r[3]).trim());
  });
  return { categories, persons };
}
async function getPersonalConfig(sheets){
  const rows = await read(sheets, 'Listen!A2:C40');
  const categories=[], art=[], projekte=[];
  rows.forEach(function(r){
    if(r[0]) categories.push(String(r[0]).trim());
    if(r[1]) art.push(String(r[1]).trim());
    if(r[2]) projekte.push(String(r[2]).trim());
  });
  if(!art.length) art.push('Ausgabe','Einnahme');
  return { categories, art, projekte };
}

// ---------- Übersicht ----------
async function getSummary(sheets){
  const cfg = await getConfig(sheets);
  const now = new Date();
  const mStart = new Date(now.getFullYear(), now.getMonth(), 1);
  const mEnd   = new Date(now.getFullYear(), now.getMonth()+1, 1);
  const rows = await read(sheets, 'Haushalt!A2:F2000');

  let total=0; const perCat={}, perCatItems={}, perPerson={};
  cfg.persons.forEach(p=>perPerson[p]=0);
  rows.forEach(function(r){
    const d = parseDate(r[0]); if(!d) return;
    if(d < mStart || d >= mEnd) return;
    const cat=String(r[2]||'Sonstiges'), amt=num(r[3]), who=String(r[4]||'');
    total+=amt;
    perCat[cat]=(perCat[cat]||0)+amt;
    (perCatItems[cat]=perCatItems[cat]||[]).push({desc:String(r[1]||'—'), amount:amt});
    if(who) perPerson[who]=(perPerson[who]||0)+amt;
  });

  let settlement=''; const ps=cfg.persons;
  if(ps.length===2 && total>0){
    const a=perPerson[ps[0]]||0, b=perPerson[ps[1]]||0;
    if(Math.abs(a-b)<0.01) settlement='Ausgeglichen ✓';
    else if(b>a) settlement=ps[0]+' → '+ps[1]+': '+((b-a)/2).toFixed(2)+' €';
    else settlement=ps[1]+' → '+ps[0]+': '+((a-b)/2).toFixed(2)+' €';
  }
  const monthName = now.toLocaleDateString('de-DE',{month:'long', year:'numeric'});
  const cats = cfg.categories.map(c=>({ name:c.name, emoji:c.emoji, amount:perCat[c.name]||0, items:perCatItems[c.name]||[] }))
    .filter(c=>c.amount>0).sort((x,y)=>y.amount-x.amount);
  return { month:monthName, total, categories:cats,
    perPerson: cfg.persons.map(p=>({name:p, amount:perPerson[p]||0})),
    settlement, config:cfg };
}

// ---------- Speichern ----------
async function saveExpense(sheets, e){
  const d = parseDate(e.datum) || new Date();
  const monat = dstr(new Date(d.getFullYear(), d.getMonth(), 1));
  await append(sheets, 'Haushalt!A:H', [
    dstr(d), e.beschreibung||e.geschaeft||'', e.kategorie||'Sonstiges',
    num(e.betrag), e.bezahltVon||'', e.notiz||'', monat, ''
  ]);
  return getSummary(sheets);
}
async function savePersonal(sheets, e){
  const d = parseDate(e.datum) || new Date();
  const monat = dstr(new Date(d.getFullYear(), d.getMonth(), 1));
  await append(sheets, 'Buchungen!A:H', [
    dstr(d), e.beschreibung||'', e.kategorie||'', e.projekt||'Allgemein',
    e.art||'Ausgabe', num(e.betrag), monat, e.notiz||''
  ]);
  return { ok:true };
}

// ---------- Sheet-Info (fürs Zahnrad) ----------
async function getSheetInfo(sheets){
  const r = await sheets.spreadsheets.get({ spreadsheetId:SHEET_ID, fields:'properties.title' });
  return { title: (r.data.properties && r.data.properties.title) || '', sheetId: SHEET_ID };
}

// ---------- Löschen ----------
async function resetExpenses(sheets){
  await sheets.spreadsheets.values.clear({ spreadsheetId:SHEET_ID, range:'Haushalt!A2:I2000' });
  return getSummary(sheets);
}
async function deleteLast(sheets){
  const colA = await read(sheets, 'Haushalt!A2:A2000');
  let last = 0;
  for (let i=0;i<colA.length;i++){ if(colA[i][0]) last = i+2; }
  if(last>=2) await sheets.spreadsheets.values.clear({ spreadsheetId:SHEET_ID, range:'Haushalt!A'+last+':I'+last });
  return getSummary(sheets);
}

// ---------- Bon per Groq ----------
async function analyzeReceipt(sheets, base64, mimeType, personal){
  const cfg = personal ? await getPersonalConfig(sheets) : await getConfig(sheets);
  const catNames = (personal ? cfg.categories : cfg.categories.map(c=>c.name));
  const list = (catNames.length?catNames:['Sonstiges']).join(', ');
  const prompt =
    'Du analysierst das Foto eines Kassenbons. Gib AUSSCHLIESSLICH gültiges JSON zurück.\n'+
    'Felder: datum (TT.MM.JJJJ, sonst "'+heute()+'"), geschaeft, beschreibung, '+
    'betrag (Zahl mit Punkt), kategorie (GENAU EINE aus: ['+list+']), '+
    'confidence (0..1), warnung (Hinweis wenn schlecht lesbar, sonst "").';
  const res = await fetch('https://api.groq.com/openai/v1/chat/completions', {
    method:'POST',
    headers:{ 'Authorization':'Bearer '+GROQ_API_KEY, 'Content-Type':'application/json' },
    body: JSON.stringify({
      model:GROQ_MODEL, temperature:0, response_format:{type:'json_object'},
      messages:[{ role:'user', content:[
        { type:'text', text:prompt },
        { type:'image_url', image_url:{ url:'data:'+(mimeType||'image/jpeg')+';base64,'+base64 } }
      ]}]
    })
  });
  const body = await res.text();
  if(!res.ok) throw new Error('Groq-Fehler ('+res.status+'): '+body.slice(0,300));
  let parsed; const content = JSON.parse(body).choices[0].message.content;
  try { parsed = JSON.parse(content); }
  catch(e){ const m=content.match(/\{[\s\S]*\}/); parsed = m?JSON.parse(m[0]):{}; }
  const known = (catNames||[]).map(c=>String(c).toLowerCase());
  if(!parsed.kategorie || known.indexOf(String(parsed.kategorie).toLowerCase())<0) parsed.kategorie = personal?'':'Sonstiges';
  parsed.betrag = num(parsed.betrag);
  parsed.warnung = parsed.warnung || ((parsed.confidence||1)<0.6 ? 'Gesamtbetrag möglicherweise unsicher – bitte prüfen.' : '');
  return parsed;
}

// ---------- Router ----------
exports.handler = async function(event){
  const headers = { 'Content-Type':'application/json', 'Access-Control-Allow-Origin':'*',
    'Access-Control-Allow-Headers':'Content-Type', 'Access-Control-Allow-Methods':'POST, OPTIONS' };
  if(event.httpMethod === 'OPTIONS') return { statusCode:200, headers, body:'' };
  try{
    const { action, payload, sheetId } = JSON.parse(event.body || '{}');
    SHEET_ID = sheetId ? extractId(sheetId) : process.env.SHEET_ID;   // pro Request
    const sheets = sheetsClient();
    let out;
    switch(action){
      case 'getSummary':        out = await getSummary(sheets); break;
      case 'getConfig':         out = await getConfig(sheets); break;
      case 'getPersonalConfig': out = await getPersonalConfig(sheets); break;
      case 'getSheetInfo':      out = await getSheetInfo(sheets); break;
      case 'saveExpense':       out = await saveExpense(sheets, payload); break;
      case 'savePersonal':      out = await savePersonal(sheets, payload); break;
      case 'resetExpenses':     out = await resetExpenses(sheets); break;
      case 'deleteLast':        out = await deleteLast(sheets); break;
      case 'analyzeReceipt':    out = await analyzeReceipt(sheets, payload.base64, payload.mimeType, payload.personal); break;
      default: throw new Error('Unbekannte Aktion: '+action);
    }
    return { statusCode:200, headers, body: JSON.stringify(out) };
  }catch(err){
    return { statusCode:500, headers, body: JSON.stringify({ error: String(err && err.message || err) }) };
  }
};
