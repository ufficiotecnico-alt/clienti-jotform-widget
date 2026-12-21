// ORVED — Autenticazione e Ponte API TEST v1.10
// Prototipo isolato: NON collegare al database principale o ai widget operativi.
// Impostare ORVED_AUTH_SECRET nelle proprietà dello script (64 caratteri esadecimali).
// Endpoint di collaudo: non contiene dati aziendali.
// ORVED_TEST_FEEDBACK_V14=SI abilita il feedback solo per il collaudo; lasciare NO altrimenti.
// ATTENZIONE: il feedback positivo/negativo permette di distinguere gli account abilitati. Non usare sulla API aziendale pubblica.
const AUTH_HEADERS = ['ID_Utente','Nome_Cognome','Email','Ruolo','Attivo','Data_Scadenza','Max_Accessi','Accessi_Effettuati','Ultimo_Accesso'];
const AUTH_TZ = 'Europe/Rome';
const OTP_MS = 10 * 60 * 1000;
const SESSION_MS = 8 * 60 * 60 * 1000;
const HOUR_MS = 60 * 60 * 1000;
const DAY_MS = 24 * HOUR_MS;
const REQUEST_MSG = 'Se l’indirizzo è autorizzato, riceverai un codice per email.';
const DENIED = 'Accesso negato. Verifica che l’indirizzo sia autorizzato e il codice inserito sia corretto, non scaduto e non già utilizzato.';

function inizializzaTest_() {
  const p = PropertiesService.getScriptProperties();
  if (p.getProperty('ORVED_TEST_DB_ID')) {
    console.log('Database TEST già configurato: https://docs.google.com/spreadsheets/d/' + p.getProperty('ORVED_TEST_DB_ID') + '/edit');
    return;
  }
  const ss = SpreadsheetApp.create('ORVED - UTENTI AUTORIZZATI TEST');
  ss.setSpreadsheetTimeZone(AUTH_TZ);
  const sh = ss.getSheets()[0].setName('UTENTI_AUTORIZZATI');
  sh.getRange(1,1,1,9).setValues([AUTH_HEADERS]).setFontWeight('bold').setBackground('#1f4e78').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  [130,220,280,150,90,150,120,165,190].forEach((w,i)=>sh.setColumnWidth(i+1,w));
  sh.getRange('A2:E101').setNumberFormat('@');
  sh.getRange('F2:F101').setNumberFormat('dd/mm/yyyy');
  sh.getRange('G2:H101').setNumberFormat('0');
  sh.getRange('I2:I101').setNumberFormat('dd/mm/yyyy hh:mm');
  sh.getRange('D2:D101').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Amministratore','Tecnico'],true).setAllowInvalid(false).build());
  sh.getRange('E2:E101').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['SI','NO'],true).setAllowInvalid(false).build());
  sh.getRange('C2:C101').setDataValidation(SpreadsheetApp.newDataValidation().requireTextIsEmail().setAllowInvalid(false).build());
  SpreadsheetApp.flush();
  p.setProperty('ORVED_TEST_DB_ID',ss.getId());
  console.log('Database TEST creato: ' + ss.getUrl());
}

// Queste quattro funzioni sono esposte all'interfaccia HTML dopo la rimozione dell'entry point di setup.
function richiediCodice(email) { return locked_(() => requestOtp_(email)); }
function verificaCodice(email,code) { return locked_(() => verifyOtp_(email,code)); }
function verificaSessione(token) { return locked_(() => session_(token,false)); }
function esci(token) { return locked_(() => session_(token,true)); }
function doGet() { return HtmlService.createHtmlOutput(TEST_UI).setTitle('ORVED — Ponte API TEST v1.10').addMetaTag('viewport','width=device-width, initial-scale=1'); }


// ==========================================================
// PONTE API DI COLLAUDO — solo dati fittizi, nessun accesso a CLIENTI reali.
// Tutte le operazioni protette richiedono un token nel corpo POST.
// Il token non deve essere inserito nell'URL o nei campi/moduli Jotform.
// ==========================================================
function doPost(e) {
  let res;
  try {
    const p = parseTestBody_(e);
    res = locked_(() => routeTestApi_(p));
  } catch (_) {
    res = {ok:false,errore:'Richiesta non valida.'};
  }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}
function parseTestBody_(e) {
  if (!e || e.queryString || !e.postData) throw Error('POST senza query string obbligatorio');
  const body=e.postData.contents;
  const type=String(e.postData.type || '');
  if(typeof body!=='string' || body.length>4096 || !/^application\/x-www-form-urlencoded(?:;|$)/i.test(type)) throw Error('Formato richiesta non valido');
  const out=Object.create(null);
  const known=['action','email','code','token','q','ID_Cliente',...CLIENT_TEST_FIELDS,...MACHINE_TEST_FIELDS,'ID_Macchinario','ID_Movimento','ID_Cliente_Destinazione','Data_Trasferimento','Conferma',...MAINT_FIELDS];
  for (const pair of body.split('&')) {
    if(!pair) continue;
    const i=pair.indexOf('=');
    if(i<0) throw Error('Parametro non valido');
    const k=decodeURIComponent(pair.slice(0,i).replace(/\+/g,' '));
    const v=decodeURIComponent(pair.slice(i+1).replace(/\+/g,' '));
    if(!known.includes(k) || Object.prototype.hasOwnProperty.call(out,k)) throw Error('Parametro non ammesso o duplicato');
    out[k]=v;
  }
  if(!out.action) throw Error('Azione obbligatoria');
  return out;
}
function routeTestApi_(p) {
  const action=norm_(p.action).toLowerCase();
  // Nessun dato di anagrafica accessibile da questi due endpoint.
  if(action==='richiedicodice') return requestOtp_(p.email);
  if(action==='verificacodice') return verifyOtp_(p.email,p.code);
  // Autenticazione obbligatoria per ogni altra operazione, anche se richiesta direttamente.
  if(action==='esci') return session_(p.token,true);
  const session=session_(p.token,false,action==='trasferiscimacchinario'||MAINT_ACTIONS.includes(action));
  if(!session.ok) return {ok:false,errore:'Accesso negato. Effettua nuovamente il login.'};
  if(action==='verificasessione') return session;
  if(action==='clienti') return listTestClients_(p);
  if(action==='aggiungicliente') return addTestClient_(p);
  if(action==='macchinari') return listTestMachines_(p);
  if(action==='aggiungimacchinario') return addTestMachine_(p);
  if(action==='trasferiscimacchinario') return transferTestMachine_(p,session);
  if(action==='catalogoricambi') return listTestParts_(p);
  if(MAINT_ACTIONS.includes(action))return maintApi_(action,p,session);
  return {ok:false,errore:'Azione non disponibile nel ponte API di collaudo.'};
}


// ==========================================================
// ANAGRAFICA CLIENTI FITTIZI — nessun collegamento al database principale.
// Avviare il collaudo con il foglio CLIENTI_TEST gia predisposto nel DB TEST.
// Le funzioni private sono richiamate esclusivamente DOPO session_() e sotto locked_().
// ==========================================================
const CLIENT_TEST_HEADERS = ['ID_Cliente','Nome_Insegna','Ragione_Sociale','Indirizzo','CAP','Citta','Provincia','Note','Attivo','Email','Email_Amministrazione'];
const CLIENT_TEST_FIELDS = ['Nome_Insegna','Ragione_Sociale','Indirizzo','CAP','Citta','Comune','Provincia','Note','Email','Email_Amministrazione'];
function testClientSheet_() {
  const id=props_().getProperty('ORVED_TEST_DB_ID');
  if(!id) throw Error('DB TEST non configurato');
  const db=SpreadsheetApp.openById(id);
  if(db.getName()!=='ORVED - UTENTI AUTORIZZATI TEST') throw Error('DB non consentito');
  const sh=db.getSheetByName('CLIENTI_TEST');
  if(!sh || sh.getSheetId()!==15001501) throw Error('CLIENTI_TEST non configurato');
  return sh;
}
function testClientRows_(sh) {
  const n=sh.getLastRow();
  if(n<1||n>201) throw Error('Dimensione CLIENTI_TEST non consentita');
  const lines=sh.getRange(1,1,n,CLIENT_TEST_HEADERS.length).getDisplayValues();
  if(!CLIENT_TEST_HEADERS.every((h,i)=>h===lines[0][i])) throw Error('Intestazioni CLIENTI_TEST non valide');
  const seen=new Set(),rows=[];
  for(const line of lines.slice(1)) {
    if(!line.some(v=>norm_(v)))continue;
    const r=Object.fromEntries(CLIENT_TEST_HEADERS.map((k,i)=>[k,String(line[i]??'')]));
    if(!/^[1-9]\d{0,8}$/.test(r.ID_Cliente)||seen.has(r.ID_Cliente)) throw Error('ID CLIENTI_TEST non valido');
    seen.add(r.ID_Cliente);
    rows.push(r);
  }
  return rows;
}
function listTestClients_(p) {
  const q=norm_(p.q).slice(0,120).toLowerCase(), rows=testClientRows_(testClientSheet_());
  return {ok:true,ambiente:'TEST',capabilities:{aggiungicliente:true},results:rows.filter(r=>!q||Object.values(r).some(v=>String(v).toLowerCase().includes(q))).sort((a,b)=>a.Nome_Insegna.localeCompare(b.Nome_Insegna,'it'))};
}
function testClientError_(message){return {ok:false,errore:message};}
function addTestClient_(p) {
  const fields={Nome_Insegna:160,Ragione_Sociale:180,Indirizzo:200,CAP:12,Citta:100,Provincia:50,Note:500,Email:254,Email_Amministrazione:254};
  const r={};
  if(norm_(p.Citta)&&norm_(p.Comune)&&norm_(p.Citta)!==norm_(p.Comune)) return testClientError_('Citta e Comune non coincidono.');
  for(const [key,max] of Object.entries(fields)) {
    const v=norm_(key==='Citta'?(norm_(p.Citta)||p.Comune):p[key]);
    if(v.length>max || /^[=+\-@]/.test(v) || /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(v))return testClientError_('Valore non valido: '+key+'.');
    r[key]=v;
  }
  if(!r.Nome_Insegna||!r.Ragione_Sociale||!r.Indirizzo)return testClientError_('Nome/Insegna, Ragione Sociale e Indirizzo sono obbligatori.');
  // Solo indirizzi fittizi di esempio: nella fase TEST non accettiamo email reali.
  for(const key of ['Email','Email_Amministrazione']) {
    if(!r[key])continue;
    const mail=mail_(r[key]);
    if(!mail||!mail.endsWith('@example.invalid'))return testClientError_('Usa un indirizzo fittizio @example.invalid nel campo '+key+'.');
    r[key]=mail;
  }
  const sh=testClientSheet_(),rows=testClientRows_(sh),canon=x=>norm_(x).replace(/\s+/g,' ').toLowerCase();
  if(rows.some(x=>['Nome_Insegna','Ragione_Sociale','Indirizzo'].every(k=>canon(x[k])===canon(r[k]))))return testClientError_('Esiste già un cliente con la stessa insegna, ragione sociale e indirizzo.');
  if(sh.getLastRow()>=201)return testClientError_('Limite anagrafiche di collaudo raggiunto.');
  const id=Math.max(0,...rows.map(x=>Number(x.ID_Cliente)))+1;
  if(id>999999999)throw Error('ID non disponibile');
  r.ID_Cliente=String(id);r.Attivo='SI';
  const range=sh.getRange(sh.getLastRow()+1,1,1,CLIENT_TEST_HEADERS.length);
  range.setNumberFormat('@').setValues([CLIENT_TEST_HEADERS.map(k=>r[k]??'')]);
  SpreadsheetApp.flush();
  return {ok:true,ambiente:'TEST',ID_Cliente:r.ID_Cliente,message:'Cliente fittizio registrato correttamente.'};
}


// ==========================================================
// CONSULTAZIONE E REGISTRAZIONE MACCHINARI TEST — solo dati fittizi.
// La nuova anagrafica e il movimento iniziale sono inseriti in modo atomico.
// ==========================================================
const MACHINE_TEST_HEADERS = ['ID_Macchinario','Marca','Descrizione','Modello','Matricola','Note','Attivo','Note_Manutenzione','Periodicita_Manutenzione','Data_Pianificazione','Data_Prossima_Manutenzione','Stato_Macchinario','Data_Installazione','Durata_Garanzia_Mesi','Data_Decorrenza_Garanzia','Data_Scadenza_Garanzia'];
const MACHINE_TEST_FIELDS = ['Marca','Descrizione','Modello','Matricola']; // Note è già ammesso per i clienti.
const MOVEMENT_TEST_HEADERS = ['ID_Movimento','ID_Macchinario','ID_Cliente','Data_Inizio','Data_Fine','Note','Nome_Macchinario','Nome_Cliente'];
function testMachineSheet_(name,id) {
  const dbId=props_().getProperty('ORVED_TEST_DB_ID');
  if(!dbId)throw Error('DB TEST non configurato');
  const db=SpreadsheetApp.openById(dbId);
  if(db.getName()!=='ORVED - UTENTI AUTORIZZATI TEST')throw Error('DB non consentito');
  const sh=db.getSheetByName(name);
  if(!sh||sh.getSheetId()!==id)throw Error('Foglio TEST non configurato');
  return sh;
}
function testMachineRows_(sh,headers,idField,maxRows) {
  const n=sh.getLastRow();
  if(n<1||n>maxRows+1)throw Error('Dimensione TEST non consentita');
  const lines=sh.getRange(1,1,n,headers.length).getDisplayValues();
  if(!lines[0]||!headers.every((h,i)=>h===lines[0][i]))throw Error('Intestazioni TEST non valide');
  const seen=new Set(),rows=[];
  for(let i=1;i<lines.length;i++){
    const line=lines[i];
    if(!line.some(v=>norm_(v)))continue;
    const r=Object.fromEntries(headers.map((h,i)=>[h,norm_(line[i])]));
    if(!/^[1-9]\d{0,8}$/.test(r[idField])||seen.has(r[idField]))throw Error('ID TEST non valido');
    seen.add(r[idField]);r._row=i+1;rows.push(r);
  }
  return rows;
}
function testDateKey_(value) {
  const m=/^(\d{2})\/(\d{2})\/(\d{4})$/.exec(value);
  if(!m)throw Error('Data movimento TEST non valida');
  const d=Number(m[1]),mo=Number(m[2]),y=Number(m[3]);
  const utc=new Date(Date.UTC(y,mo-1,d));
  if(y<1900||utc.getUTCFullYear()!==y||utc.getUTCMonth()!==mo-1||utc.getUTCDate()!==d)throw Error('Data movimento TEST non valida');
  return m[3]+'-'+m[2]+'-'+m[1];
}
function loadTestMachineData_(p) {
  const cid=norm_(p.ID_Cliente);
  if(!/^[1-9]\d{0,8}$/.test(cid))return testClientError_('Seleziona un cliente di collaudo.');
  const clients=testClientRows_(testClientSheet_());
  const clientById=new Map(clients.map(r=>[r.ID_Cliente,r]));
  const client=clientById.get(cid);
  if(!client||norm_(client.Attivo)!=='SI')return testClientError_('Cliente di collaudo non disponibile.');
  const machineSheet=testMachineSheet_('MACCHINARI_TEST',15001502);
  const moveSheet=testMachineSheet_('MOVIMENTI_MACCHINARI_TEST',15001503);
  const machines=testMachineRows_(machineSheet,MACHINE_TEST_HEADERS,'ID_Macchinario',500);
  const moves=testMachineRows_(moveSheet,MOVEMENT_TEST_HEADERS,'ID_Movimento',999);
  const machineById=new Map(machines.map(r=>[r.ID_Macchinario,r]));
  const openMoves=new Map(), activeMovement=new Map();
  const now=Date.now(),today=nowDate_(now);
  for(const m of moves){
    if(!machineById.has(m.ID_Macchinario)||!clientById.has(m.ID_Cliente))throw Error('Riferimento movimento TEST non valido');
    const start=testDateKey_(m.Data_Inizio);
    if(m.Data_Fine){
      if(testDateKey_(m.Data_Fine)<start)throw Error('Intervallo movimento TEST non valido');
      continue; // Le assegnazioni chiuse restano nello storico.
    }
    if(start>today)continue;
    if(openMoves.has(m.ID_Macchinario))throw Error('Assegnazioni attive multiple nel TEST');
    openMoves.set(m.ID_Macchinario,m.ID_Cliente);
    activeMovement.set(m.ID_Macchinario,m);
  }
  return {ok:true,cid,client,clients,machineSheet,moveSheet,machines,moves,openMoves,activeMovement,today,now};
}
function machineWriteEnabled_(){return typeof Sheets!=='undefined' && !!Sheets.Spreadsheets && typeof Sheets.Spreadsheets.batchUpdate==='function';}
function listTestMachines_(p) {
  const data=loadTestMachineData_(p);
  if(!data.ok)return data;
  const {cid,client,machines,openMoves,activeMovement,clients,today}=data;
  const results=machines.filter(m=>m.Attivo==='SI'&&openMoves.get(m.ID_Macchinario)===cid)
    .map(m=>({ID_Macchinario:m.ID_Macchinario,Marca:m.Marca,Descrizione:m.Descrizione,Modello:m.Modello,Matricola:m.Matricola,ID_Movimento_Attivo:activeMovement.get(m.ID_Macchinario).ID_Movimento}))
    .sort((a,b)=>a.Marca.localeCompare(b.Marca,'it')||a.Descrizione.localeCompare(b.Descrizione,'it')||a.Modello.localeCompare(b.Modello,'it')||a.Matricola.localeCompare(b.Matricola,'it'));
  const enabled=machineWriteEnabled_();
  const clientLabel=c=>[c.Nome_Insegna,c.Indirizzo,c.CAP,c.Citta,c.Provincia].filter(Boolean).join(' — ');
  const destinazioni=enabled?clients.filter(c=>c.Attivo==='SI'&&c.ID_Cliente!==cid)
    .map(c=>({ID_Cliente:c.ID_Cliente,etichetta:clientLabel(c)}))
    .sort((a,b)=>a.etichetta.localeCompare(b.etichetta,'it')):[];
  return {ok:true,ambiente:'TEST',ID_Cliente:cid,capabilities:{aggiungimacchinario:enabled,trasferiscimacchinario:enabled,catalogoricambi:true},origine:clientLabel(client),dataTrasferimento:today.slice(8,10)+'/'+today.slice(5,7)+'/'+today.slice(0,4),destinazioni,results};
}


// La registrazione è sempre chiamata sotto locked_() e dopo session_().
// Richiede il servizio avanzato Google Sheets API v4 (simbolo Sheets).
// Nessuna modifica delle righe esistenti, nessun trasferimento automatico.
function addTestMachine_(p) {
  if(!machineWriteEnabled_())return testClientError_('Servizio Google Sheets API non configurato. Chiedi all’ufficio tecnico.');
  const r={};
  for(const [key,max] of Object.entries({Marca:80,Descrizione:160,Modello:120,Matricola:100,Note:250})) {
    const v=norm_(p[key]);
    if(v.length>max || /^[=+\-@]/.test(v) || (key==='Note'?/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f]/:/[\u0000-\u001f\u007f]/).test(v))return testClientError_('Valore non valido: '+key+'.');
    r[key]=v;
  }
  for(const key of MACHINE_TEST_FIELDS)if(!r[key])return testClientError_('Marca, descrizione, modello e matricola sono obbligatori.');
  r.Marca=r.Marca.replace(/\s+/g,' ').toUpperCase();
  r.Matricola=r.Matricola.toUpperCase();
  if(!/^TEST-[A-Z0-9][A-Z0-9._-]{0,94}$/.test(r.Matricola))return testClientError_('Usa una matricola fittizia che inizi con TEST-, senza spazi (es. TEST-ORV-004).');
  const data=loadTestMachineData_(p);
  if(!data.ok)return data;
  const {cid,client,machineSheet,moveSheet,machines,moves,today}=data;
  const canon=x=>norm_(x).replace(/\s+/g,'').toUpperCase();
  if(machines.some(m=>canon(m.Marca)===canon(r.Marca)&&canon(m.Matricola)===canon(r.Matricola)))return testClientError_('Macchinario già presente in anagrafica (marca e matricola). Nessun nuovo inserimento o trasferimento effettuato.');
  if(machineSheet.getLastRow()>=501||moveSheet.getLastRow()>=1000)return testClientError_('Limite del database di collaudo raggiunto.');
  const nextId=(rows,key)=>String(Math.max(0,...rows.map(x=>Number(x[key])))+1);
  r.ID_Macchinario=nextId(machines,'ID_Macchinario');
  const movementId=nextId(moves,'ID_Movimento');
  if(!/^[1-9]\d{0,8}$/.test(r.ID_Macchinario)||! /^[1-9]\d{0,8}$/.test(movementId))return testClientError_('ID non disponibile.');
  r.Attivo='SI';
  const move={ID_Movimento:movementId,ID_Macchinario:r.ID_Macchinario,ID_Cliente:cid,Data_Inizio:today.slice(8,10)+'/'+today.slice(5,7)+'/'+today.slice(0,4),Data_Fine:'',Note:'Registrazione iniziale dal widget TEST',Nome_Macchinario:[r.Marca,r.Descrizione,r.Modello,r.Matricola].join(' — '),Nome_Cliente:client.Nome_Insegna};
  // Google Sheets batchUpdate applica insieme entrambe le AppendCellsRequest.
  // stringValue esplicito: niente interpretazione formule o perdita di zeri.
  function appendRows_(sheetId,headers,row) {
    return {appendCells:{sheetId,rows:[{values:headers.map(h=>({userEnteredValue:{stringValue:String(row[h]??'')}}))}],fields:'userEnteredValue'}};
  }
  const requests=[appendRows_(15001502,MACHINE_TEST_HEADERS,r),appendRows_(15001503,MOVEMENT_TEST_HEADERS,move)];
  try{
    Sheets.Spreadsheets.batchUpdate({requests},props_().getProperty('ORVED_TEST_DB_ID'));
  }catch(_){
    // In caso di timeout la scrittura potrebbe essere riuscita: non riprovare
    // alla cieca. La ricerca e la chiave marca/matricola evitano duplicati.
    return testClientError_('Registrazione non confermata. Controlla l’elenco dei macchinari prima di riprovare.');
  }
  return {ok:true,ambiente:'TEST',ID_Cliente:cid,ID_Macchinario:r.ID_Macchinario,ID_Movimento:movementId,message:'Macchinario fittizio registrato e associato al cliente.'};
}


// ==========================================================
// TRASFERIMENTO MACCHINARI TEST — solo assegnazioni, anagrafica immutata.
// Data di chiusura = giorno del passaggio (confine esclusivo della precedente
// assegnazione); orario e autore registrati nella nota della nuova riga.
// La sessione viene verificata e rilette le assegnazioni sotto lo stesso lock.
// ==========================================================
function transferTestMachine_(p,session) {
  if(!machineWriteEnabled_())return testClientError_('Servizio Google Sheets API non configurato.');
  if(!session||!session.ok||!session.uid||!session.nome||!['Tecnico','Amministratore'].includes(session.ruolo))
    return testClientError_('Accesso negato. Effettua nuovamente il login.');
  const mid=norm_(p.ID_Macchinario),expected=norm_(p.ID_Movimento),destId=norm_(p.ID_Cliente_Destinazione);
  if(![mid,expected,destId].every(v=>/^[1-9]\d{0,8}$/.test(v))||p.Conferma!=='SI')
    return testClientError_('Seleziona il macchinario, il cliente di destinazione e conferma il trasferimento.');
  const note=norm_(p.Note);
  if(note.length>250||/^[=+\-@]/.test(note)||/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f]/.test(note))
    return testClientError_('Note non valide (massimo 250 caratteri).');
  const data=loadTestMachineData_(p);
  if(!data.ok)return data;
  const {cid,client,clients,moveSheet,machines,moves,activeMovement,today,now}=data;
  if(cid===destId)return testClientError_('Il cliente di origine e quello di destinazione devono essere diversi.');
  const dest=clients.find(c=>c.ID_Cliente===destId&&c.Attivo==='SI');
  if(!dest)return testClientError_('Cliente di destinazione non disponibile. Aggiorna l’elenco.');
  const machine=machines.find(m=>m.ID_Macchinario===mid&&m.Attivo==='SI');
  if(!machine||!/^TEST-[A-Z0-9][A-Z0-9._-]{0,94}$/.test(machine.Matricola.toUpperCase()))
    return testClientError_('Macchinario fittizio non disponibile.');
  const current=activeMovement.get(mid);
  if(!current||current.ID_Cliente!==cid||current.ID_Movimento!==expected)
    return testClientError_('L’assegnazione è cambiata. Aggiorna l’elenco prima di confermare nuovamente.');
  // Blocca le situazioni anomale e le eventuali assegnazioni future:
  // non riscriviamo retroattivamente né un periodo già chiuso né un piano futuro.
  if(moves.some(m=>m.ID_Macchinario===mid&&m.ID_Movimento!==expected&&
    (!m.Data_Fine||testDateKey_(m.Data_Fine)>testDateKey_(current.Data_Inizio))))
    return testClientError_('Storico o assegnazione futura da verificare. Nessun trasferimento effettuato.');
  if(moveSheet.getLastRow()>=1000)return testClientError_('Limite del database di collaudo raggiunto.');
  const next=String(Math.max(0,...moves.map(m=>Number(m.ID_Movimento)))+1);
  if(!/^[1-9]\d{0,8}$/.test(next))return testClientError_('ID non disponibile.');
  // Rilettura puntuale: non scrivere su una riga spostata/modificata nel frattempo.
  // Non sostituisce il lock in presenza di scritture manuali esterne al progetto.
  const row=moveSheet.getRange(current._row,1,1,MOVEMENT_TEST_HEADERS.length).getDisplayValues()[0];
  if(!row||!MOVEMENT_TEST_HEADERS.every((h,i)=>norm_(row[i])===current[h]))
    return testClientError_('L’assegnazione è cambiata. Aggiorna l’elenco.');
  const date=today.slice(8,10)+'/'+today.slice(5,7)+'/'+today.slice(0,4);
  if(p.Data_Trasferimento!==date)return testClientError_('La data è cambiata. Aggiorna l’elenco e conferma nuovamente.');
  const ts=Utilities.formatDate(new Date(now),AUTH_TZ,'dd/MM/yyyy HH:mm:ss');
  const clean=x=>norm_(x).replace(/[\r\n\t\u0000-\u001f\u007f]+/g,' ').slice(0,250);
  const audit='Trasferimento TEST da '+clean(client.Nome_Insegna)+' (ID '+cid+') a '+clean(dest.Nome_Insegna)+' (ID '+destId+')'
    +' | Operatore: '+clean(session.nome)+' (ID '+clean(session.uid)+') | Registrato il: '+ts
    +(note?' | Note tecnico: '+note:'');
  const move={ID_Movimento:next,ID_Macchinario:mid,ID_Cliente:destId,Data_Inizio:date,Data_Fine:'',
    Note:audit,Nome_Macchinario:[machine.Marca,machine.Descrizione,machine.Modello,machine.Matricola].join(' — '),
    Nome_Cliente:dest.Nome_Insegna};
  // UpdateCells modifica soltanto Data_Fine; la riga storica, note incluse, rimane.
  // Aggiornamento e inserimento nello stesso batch atomico.
  const requests=[
    {updateCells:{start:{sheetId:15001503,rowIndex:current._row-1,columnIndex:4},rows:[{values:[{userEnteredValue:{stringValue:date}}]}],fields:'userEnteredValue'}},
    {appendCells:{sheetId:15001503,rows:[{values:MOVEMENT_TEST_HEADERS.map(h=>({userEnteredValue:{stringValue:String(move[h]??'')}}))}],fields:'userEnteredValue'}}
  ];
  try{
    Sheets.Spreadsheets.batchUpdate({requests},props_().getProperty('ORVED_TEST_DB_ID'));
  }catch(_){
    return testClientError_('Trasferimento non confermato. Controlla gli elenchi di origine e destinazione prima di riprovare.');
  }
  return {ok:true,ambiente:'TEST',ID_Cliente:cid,ID_Cliente_Destinazione:destId,ID_Macchinario:mid,
    ID_Movimento:next,Data_Trasferimento:date,message:'Trasferimento registrato. Storico conservato.'};
}


// ==========================================================
// CATALOGO RICAMBI TEST — sola lettura protetta, filtro sul macchinario
// effettivamente assegnato al cliente, non sulla marca inviata dal browser.
// Non include ubicazione, disponibilità o movimenti di magazzino.
// ==========================================================
const PART_TEST_HEADERS=['ID_Ricambio','Codice','Marca','Descrizione','Unita','Attivo'];
const PART_TEST_SHEET_ID=15001504;
function testPartSheet_(){return testMachineSheet_('RICAMBI_TEST',PART_TEST_SHEET_ID);}
function partBrand_(v){return norm_(v).normalize('NFKC').replace(/\s+/g,' ').toUpperCase();}
function testPartRows_(sh){
  const n=sh.getLastRow();
  if(n<1||n>501)throw Error('Dimensione catalogo TEST non valida');
  const lines=sh.getRange(1,1,n,PART_TEST_HEADERS.length).getDisplayValues();
  if(!lines[0]||!PART_TEST_HEADERS.every((h,i)=>h===lines[0][i]))throw Error('Intestazioni RICAMBI_TEST non valide');
  const ids=new Set(),keys=new Set(),rows=[];
  for(const line of lines.slice(1)){
    if(!line.some(v=>norm_(v)))continue;
    const [idRicambio,codice,brand,descrizione,unita,attivo]=line.map(norm_);
    const marca=partBrand_(brand),key=marca+'|'+codice.toUpperCase();
    // Tutti i record devono avere espliciti identificatori fittizi.
    if(!/^TEST-[A-Z0-9][A-Z0-9._-]{0,80}$/.test(idRicambio)||!/^TEST-[A-Z0-9][A-Z0-9._-]{0,80}$/.test(codice)
       ||!marca||marca.length>80||!descrizione||descrizione.length>300||!unita||unita.length>30
       ||!['SI','NO'].includes(attivo)||ids.has(idRicambio)||keys.has(key))
      throw Error('Riga catalogo TEST non valida o duplicata');
    ids.add(idRicambio);keys.add(key);
    if(attivo==='SI')rows.push({idRicambio,codice,marca,descrizione,unita});
  }
  return rows;
}
function listTestParts_(p){
  const mid=norm_(p.ID_Macchinario),movement=norm_(p.ID_Movimento);
  if(![mid,movement].every(v=>/^[1-9]\d{0,8}$/.test(v)))
    return testClientError_('Seleziona un macchinario di collaudo.');
  const data=loadTestMachineData_(p);
  if(!data.ok)return data;
  const {cid,machines,activeMovement}=data;
  const m=machines.find(x=>x.ID_Macchinario===mid&&x.Attivo==='SI');
  const current=activeMovement.get(mid);
  if(!m||!/^TEST-[A-Z0-9][A-Z0-9._-]{0,94}$/.test(m.Matricola.toUpperCase())||
     !current||current.ID_Cliente!==cid||current.ID_Movimento!==movement)
    return testClientError_('L’assegnazione del macchinario è cambiata. Aggiorna l’elenco.');
  const marca=partBrand_(m.Marca);
  if(!marca)return testClientError_('Marca del macchinario non disponibile.');
  let rows;
  try{rows=testPartRows_(testPartSheet_());}
  catch(_){return testClientError_('Catalogo RICAMBI_TEST non configurato o non valido. Contatta l’ufficio tecnico.');}
  const results=rows.filter(r=>r.marca===marca).sort((a,b)=>a.descrizione.localeCompare(b.descrizione,'it')||a.codice.localeCompare(b.codice,'it'));
  return {ok:true,ambiente:'TEST',ID_Cliente:cid,ID_Macchinario:mid,ID_Movimento:movement,marca,results};
}

// Preparazione manuale del catalogo fittizio, NON chiamabile via API.
// Idempotente: se il foglio esiste, lo verifica senza sovrascriverlo.
// Nessuna scrittura su altri fogli e nessun accesso al magazzino reale.
function preparaCatalogoRicambiTest_(){
  if(!machineWriteEnabled_())throw Error('Servizio Sheets non disponibile');
  testMachineSheet_('MACCHINARI_TEST',15001502);
  testMachineSheet_('MOVIMENTI_MACCHINARI_TEST',15001503);
  const dbId=props_().getProperty('ORVED_TEST_DB_ID');
  const db=SpreadsheetApp.openById(dbId);
  if(db.getName()!=='ORVED - UTENTI AUTORIZZATI TEST')throw Error('DB non consentito');
  const existing=db.getSheetByName('RICAMBI_TEST');
  if(existing){
    const rows=testPartRows_(testPartSheet_());
    console.log('RICAMBI_TEST già presente: '+rows.length+' ricambi attivi. Nessun dato modificato.');
    return;
  }
  // Nessuna collisione di ID: se già utilizzato altrove, interrompere.
  if(db.getSheets().some(s=>s.getSheetId()===PART_TEST_SHEET_ID))throw Error('ID foglio TEST già occupato');
  const fiches=[
    ['ORVED','ORV',['Guarnizione coperchio TEST','Pompa vuoto TEST','Barra saldante TEST','Resistenza saldatura TEST','Tubo aspirazione TEST','Filtro olio TEST','Elettrovalvola TEST','Circuito controllo TEST','Coperchio TEST','Interruttore TEST','Guarnizione dismessa TEST']],
    ['RATIONAL','RAT',['Guarnizione porta TEST','Guarnizione pompa TEST','Resistenza forno TEST','Ventola TEST','Elettrovalvola acqua TEST','Pompa lavaggio TEST','Sonda temperatura TEST','Lampada TEST','Maniglia porta TEST','Filtro scarico TEST','Guarnizione dismessa TEST']]
  ];
  const rows=[PART_TEST_HEADERS].concat(fiches.flatMap(([marca,prefix,descs])=>descs.map((desc,i)=>{
    const seq=String(i+1).padStart(3,'0');
    return ['TEST-ID-'+prefix+'-'+seq,'TEST-'+prefix+'-RIC-'+seq,marca,desc,'pezzi',i===descs.length-1?'NO':'SI'];
  })));
  const cells=rows.map((row,i)=>({values:row.map(v=>({
    userEnteredValue:{stringValue:v},...(i===0?{userEnteredFormat:{backgroundColor:{red:0.12,green:0.25,blue:0.43},textFormat:{bold:true,foregroundColor:{red:1,green:1,blue:1}}}}:{})
  }))}));
  const requests=[
    {addSheet:{properties:{sheetId:PART_TEST_SHEET_ID,title:'RICAMBI_TEST',gridProperties:{rowCount:100,columnCount:PART_TEST_HEADERS.length,frozenRowCount:1}}}},
    {updateCells:{start:{sheetId:PART_TEST_SHEET_ID,rowIndex:0,columnIndex:0},rows:cells,fields:'userEnteredValue,userEnteredFormat'}},
    ...[155,185,120,280,90,90].map((pixelSize,i)=>({updateDimensionProperties:{range:{sheetId:PART_TEST_SHEET_ID,dimension:'COLUMNS',startIndex:i,endIndex:i+1},properties:{pixelSize},fields:'pixelSize'}}))
  ];
  Sheets.Spreadsheets.batchUpdate({requests},dbId);
  console.log('RICAMBI_TEST creato: 20 ricambi attivi e 2 disattivati. Nessun dato del magazzino reale modificato.');
}

// ==========================================================
// MANUTENZIONI PROGRAMMATE TEST — protezione del ciclo di vita.
// Storico associato all'ID stabile del macchinario; l'assegnazione
// corrente e la sessione sono controllate ad ogni richiesta.
// ==========================================================
const MAINT_SHEET_ID=15001505;
const MAINT_SHEET_NAME='MANUTENZIONI_PROGRAMMATE_TEST';
const MAINT_HEADERS=['ID_Manutenzione','ID_Macchinario','Data_Pianificazione','Periodicita','Data_Scadenza','Stato','Note','ID_Cliente_Pianificazione','ID_Movimento_Pianificazione','Operatore_Pianificazione','Registrato_Il','Data_Esecuzione','Data_Annullamento','ID_Cliente_Chiusura','ID_Movimento_Chiusura','Operatore_Chiusura','Chiuso_Il','ID_Manutenzione_Precedente'];
const MAINT_FIELDS=['ID_Manutenzione','Periodicita_Manutenzione','Data_Pianificazione','Data_Scadenza','Note_Manutenzione','Data_Esecuzione'];
const MAINT_ACTIONS=['verificamanutenzione','salvaconfigurazionemanutenzione','annullamanutenzione','confermaesecuzionemanutenzione'];
const MAINT_PERIODS={'3 mesi':3,'6 mesi':6,'1 anno':12};
function maintDate_(value){
  const v=norm_(value),m=/^(\d{4})-(\d{2})-(\d{2})$/.exec(v);
  if(!m)return '';
  const y=+m[1],mo=+m[2],d=+m[3],dt=new Date(Date.UTC(y,mo-1,d));
  return y>=1900&&y<9999&&dt.getUTCFullYear()===y&&dt.getUTCMonth()===mo-1&&dt.getUTCDate()===d?v:'';
}
function maintNext_(iso,period){
  const months=MAINT_PERIODS[period];
  if(!months||!maintDate_(iso))return '';
  const [y,m,d]=iso.split('-').map(Number),first=new Date(Date.UTC(y,m-1+months,1));
  const last=new Date(Date.UTC(first.getUTCFullYear(),first.getUTCMonth()+1,0)).getUTCDate();
  return maintDate_(String(first.getUTCFullYear())+'-'+String(first.getUTCMonth()+1).padStart(2,'0')+'-'+String(Math.min(d,last)).padStart(2,'0'));
}
function maintSheet_(){return testMachineSheet_(MAINT_SHEET_NAME,MAINT_SHEET_ID);}
function maintRows_(sh){
  const rows=testMachineRows_(sh,MAINT_HEADERS,'ID_Manutenzione',999);
  const active=new Set();
  for(const r of rows){
    if(!/^[1-9]\d{0,8}$/.test(r.ID_Macchinario)||!maintDate_(r.Data_Pianificazione)||!maintDate_(r.Data_Scadenza)
      ||r.Data_Scadenza<=r.Data_Pianificazione||!Object.prototype.hasOwnProperty.call(MAINT_PERIODS,r.Periodicita)
      ||!['PROGRAMMATA','ESEGUITA','ANNULLATA'].includes(r.Stato))throw Error('Storico manutenzioni TEST non valido');
    if(r.Stato==='PROGRAMMATA'){
      if(active.has(r.ID_Macchinario)||r.Data_Esecuzione||r.Data_Annullamento)throw Error('Piani attivi multipli o incoerenti');
      active.add(r.ID_Macchinario);
    }else if(r.Stato==='ESEGUITA'){
      if(!maintDate_(r.Data_Esecuzione)||r.Data_Esecuzione<r.Data_Pianificazione||r.Data_Annullamento)throw Error('Esecuzione non valida');
    }else if(!maintDate_(r.Data_Annullamento)||r.Data_Esecuzione)throw Error('Annullamento non valido');
  }
  return rows;
}
function maintApi_(action,p,session){
  const mid=norm_(p.ID_Macchinario),movement=norm_(p.ID_Movimento);
  if(![mid,movement].every(v=>/^[1-9]\d{0,8}$/.test(v)))return testClientError_('Seleziona un macchinario di collaudo.');
  const d=loadTestMachineData_(p);
  if(!d.ok)return d;
  const m=d.machines.find(x=>x.ID_Macchinario===mid&&x.Attivo==='SI'),current=d.activeMovement.get(mid);
  if(!m||!/^TEST-[A-Z0-9][A-Z0-9._-]{0,94}$/.test(m.Matricola.toUpperCase())||!current||current.ID_Cliente!==d.cid||current.ID_Movimento!==movement)
    return testClientError_('L’assegnazione del macchinario è cambiata. Aggiorna l’elenco.');
  let sh,rows;
  try{sh=maintSheet_();rows=maintRows_(sh);}catch(_){return testClientError_('Foglio manutenzioni TEST non configurato o non valido.');}
  const scoped=rows.filter(r=>r.ID_Macchinario===mid);
  const active=scoped.find(r=>r.Stato==='PROGRAMMATA');
  const base={ok:true,ambiente:'TEST',ID_Cliente:d.cid,ID_Macchinario:mid,ID_Movimento:movement};
  if(action==='verificamanutenzione'){
    const view=r=>Object.fromEntries(['ID_Manutenzione','Data_Pianificazione','Periodicita','Data_Scadenza','Stato','Note','Data_Esecuzione','Data_Annullamento'].map(k=>[k,r[k]]));
    return {...base,registrazioni:scoped.map(view),numeroRegistrazioni:scoped.length,oggi:d.today};
  }
  if(!machineWriteEnabled_()||!session.uid||!session.nome||!['Tecnico','Amministratore'].includes(session.ruolo))
    return testClientError_('Operazione non disponibile.');
  if(p.Conferma!=='SI')return testClientError_('Conferma obbligatoria.');
  const stamp=Utilities.formatDate(new Date(d.now),AUTH_TZ,'dd/MM/yyyy HH:mm:ss');
  const operator=norm_(session.nome)+' (ID '+norm_(session.uid)+')';
  const dateMin=testDateKey_(current.Data_Inizio);
  const dateValid=v=>!!maintDate_(v)&&v>=dateMin&&v<=d.today;
  const plan=(id,date,period,due,note,previous='')=>({
    ID_Manutenzione:id,ID_Macchinario:mid,Data_Pianificazione:date,Periodicita:period,Data_Scadenza:due,Stato:'PROGRAMMATA',Note:note,
    ID_Cliente_Pianificazione:d.cid,ID_Movimento_Pianificazione:movement,Operatore_Pianificazione:operator,Registrato_Il:stamp,ID_Manutenzione_Precedente:previous
  });
  const nextId=String(Math.max(0,...rows.map(r=>Number(r.ID_Manutenzione)))+1);
  const vals=r=>MAINT_HEADERS.map(h=>({userEnteredValue:{stringValue:String(r[h]??'')}}));
  const append=r=>({appendCells:{sheetId:MAINT_SHEET_ID,rows:[{values:vals(r)}],fields:'userEnteredValue'}});
  const update=r=>({updateCells:{start:{sheetId:MAINT_SHEET_ID,rowIndex:r._row-1,columnIndex:0},rows:[{values:vals(r)}],fields:'userEnteredValue'}});
  let requests=[],result={...base};
  if(action==='salvaconfigurazionemanutenzione'){
    if(active)return testClientError_('Esiste già una manutenzione programmata.');
    const date=norm_(p.Data_Pianificazione),period=norm_(p.Periodicita_Manutenzione),due=norm_(p.Data_Scadenza)||maintNext_(date,period),note=norm_(p.Note_Manutenzione);
    if(!dateValid(date)||!Object.prototype.hasOwnProperty.call(MAINT_PERIODS,period)||!maintDate_(due)||due<=date||note.length>1000||/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f]/.test(note))
      return testClientError_('Data, periodicità, scadenza o note non valide.');
    if(sh.getLastRow()>=1000||! /^[1-9]\d{0,8}$/.test(nextId))return testClientError_('Limite manutenzioni TEST raggiunto.');
    requests=[append(plan(nextId,date,period,due,note))];result.ID_Manutenzione=nextId;result.Data_Scadenza=due;
  }else{
    if(!active||active.ID_Manutenzione!==norm_(p.ID_Manutenzione))return testClientError_('Programmazione non più attiva. Aggiorna l’elenco.');
    const fresh=sh.getRange(active._row,1,1,MAINT_HEADERS.length).getDisplayValues()[0];
    if(!fresh||!MAINT_HEADERS.every((h,i)=>norm_(fresh[i])===active[h]))return testClientError_('Programmazione modificata. Aggiorna l’elenco.');
    const closed={...active,ID_Cliente_Chiusura:d.cid,ID_Movimento_Chiusura:movement,Operatore_Chiusura:operator,Chiuso_Il:stamp};
    if(action==='annullamanutenzione'){
      closed.Stato='ANNULLATA';closed.Data_Annullamento=d.today;
      requests=[update(closed)];result.ID_Manutenzione=active.ID_Manutenzione;
    }else if(action==='confermaesecuzionemanutenzione'){
      const date=norm_(p.Data_Esecuzione);
      if(!dateValid(date)||date<active.Data_Pianificazione||scoped.some(r=>r.Stato==='ESEGUITA'&&r.Data_Esecuzione===date))
        return testClientError_('Data di esecuzione non valida o manutenzione già confermata per questa data.');
      if(sh.getLastRow()>=1000||! /^[1-9]\d{0,8}$/.test(nextId))return testClientError_('Limite manutenzioni TEST raggiunto.');
      const due=maintNext_(date,active.Periodicita);
      if(!due)return testClientError_('Impossibile calcolare la prossima scadenza.');
      closed.Stato='ESEGUITA';closed.Data_Esecuzione=date;
      requests=[update(closed),append(plan(nextId,date,active.Periodicita,due,active.Note,active.ID_Manutenzione))];
      result.ID_Manutenzione=active.ID_Manutenzione;result.ID_Manutenzione_Successiva=nextId;result.Data_Scadenza_Successiva=due;
    }else return testClientError_('Azione non disponibile.');
  }
  try{Sheets.Spreadsheets.batchUpdate({requests},props_().getProperty('ORVED_TEST_DB_ID'));}
  catch(_){return testClientError_('Operazione non confermata. Rileggi lo storico prima di riprovare.');}
  return result;
}
// Setup privato, idempotente e riservato all'editor Apps Script.
function preparaManutenzioniTest_(){
  if(!machineWriteEnabled_())throw Error('Servizio Sheets non disponibile');
  testMachineSheet_('MACCHINARI_TEST',15001502);
  testMachineSheet_('MOVIMENTI_MACCHINARI_TEST',15001503);
  const id=props_().getProperty('ORVED_TEST_DB_ID'),db=SpreadsheetApp.openById(id);
  if(db.getName()!=='ORVED - UTENTI AUTORIZZATI TEST')throw Error('DB non consentito');
  if(db.getSheetByName(MAINT_SHEET_NAME)){maintRows_(maintSheet_());console.log(MAINT_SHEET_NAME+' già presente. Nessun dato modificato.');return;}
  if(db.getSheets().some(s=>s.getSheetId()===MAINT_SHEET_ID))throw Error('ID foglio già occupato');
  const cells=MAINT_HEADERS.map(v=>({userEnteredValue:{stringValue:v},userEnteredFormat:{backgroundColor:{red:.12,green:.25,blue:.43},textFormat:{bold:true,foregroundColor:{red:1,green:1,blue:1}}}}));
  const requests=[
    {addSheet:{properties:{sheetId:MAINT_SHEET_ID,title:MAINT_SHEET_NAME,gridProperties:{rowCount:1000,columnCount:MAINT_HEADERS.length,frozenRowCount:1}}}},
    {updateCells:{start:{sheetId:MAINT_SHEET_ID,rowIndex:0,columnIndex:0},rows:[{values:cells}],fields:'userEnteredValue,userEnteredFormat'}},
    ...MAINT_HEADERS.map((_,i)=>({updateDimensionProperties:{range:{sheetId:MAINT_SHEET_ID,dimension:'COLUMNS',startIndex:i,endIndex:i+1},properties:{pixelSize:[6,9,15].includes(i)?270:180},fields:'pixelSize'}}))
  ];
  Sheets.Spreadsheets.batchUpdate({requests},id);
  console.log(MAINT_SHEET_NAME+' creato. Nessun altro foglio modificato.');
}

// Eseguibile manualmente dall'editor per controllare/abilitare il servizio.
// Non crea né modifica dati e non invia email.
function verificaServizioSheets_() {
  if(!machineWriteEnabled_())throw Error('Aggiungere il servizio Google Sheets API v4 (identificatore Sheets).');
  const m=testMachineSheet_('MACCHINARI_TEST',15001502),v=testMachineSheet_('MOVIMENTI_MACCHINARI_TEST',15001503);
  const dbId=props_().getProperty('ORVED_TEST_DB_ID');
  const info=Sheets.Spreadsheets.get(dbId,{fields:'sheets(properties(sheetId,title))'});
  const visible=(info.sheets||[]).map(x=>x.properties);
  if(!visible.some(x=>x.sheetId===m.getSheetId()&&x.title==='MACCHINARI_TEST')||!visible.some(x=>x.sheetId===v.getSheetId()&&x.title==='MOVIMENTI_MACCHINARI_TEST'))throw Error('Fogli TEST non confermati.');
  console.log('Google Sheets API v4: OK. Fogli macchinari e movimenti TEST verificati. Nessun dato modificato.');
}

// Tutte le funzioni interne hanno suffisso "_" e non sono richiamabili dal client.
function locked_(fn) {
  const l = LockService.getScriptLock();
  if (!l.tryLock(10000)) return {ok:false,messaggio:'Servizio occupato. Riprova.'};
  try { return fn(); }
  catch (_) { return {ok:false,messaggio:'Servizio momentaneamente non disponibile.'}; }
  finally { l.releaseLock(); }
}
function props_() { return PropertiesService.getScriptProperties(); }
function mac_(message) {
  const secret = props_().getProperty('ORVED_AUTH_SECRET') || '';
  if (!/^[0-9a-f]{64}$/i.test(secret)) throw Error('Configurazione mancante');
  return Utilities.computeHmacSha256Signature(message,secret).map(b=>(b&255).toString(16).padStart(2,'0')).join('');
}
function norm_(x) { return String(x == null ? '' : x).trim(); }
function mail_(x) {
  const s = norm_(x).toLowerCase();
  return s.length <= 254 && /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(s) ? s : '';
}
function same_(a,b) {
  if(typeof a !== 'string' || typeof b !== 'string' || a.length !== b.length) return false;
  let d=0; for(let i=0;i<a.length;i++) d |= a.charCodeAt(i)^b.charCodeAt(i);
  return d===0;
}
function json_(k,def) { const s=props_().getProperty(k); return s ? JSON.parse(s) : def; }
function save_(k,v) { props_().setProperty(k,JSON.stringify(v)); }
function key_(email) { return mac_('account:' + email); }
function nowDate_(ms) { return Utilities.formatDate(new Date(ms),AUTH_TZ,'yyyy-MM-dd'); }
function user_(email) {
  if (!email) return null;
  const id = props_().getProperty('ORVED_TEST_DB_ID');
  if (!id) throw Error('Database TEST non configurato');
  const ss = SpreadsheetApp.openById(id);
  if (ss.getName() !== 'ORVED - UTENTI AUTORIZZATI TEST') throw Error('Database non consentito');
  const sh = ss.getSheetByName('UTENTI_AUTORIZZATI');
  if (!sh) throw Error('Foglio assente');
  const rows = sh.getRange(1,1,Math.max(1,sh.getLastRow()),9).getValues();
  if (!AUTH_HEADERS.every((h,i)=>h===rows[0][i])) throw Error('Intestazioni non valide');
  const found = [];
  for(let i=1;i<rows.length;i++) if(mail_(rows[i][2])===email) found.push(i);
  if(found.length!==1) return null;
  const index=found[0], row=rows[index];
  const uid=norm_(row[0]), nome=norm_(row[1]), ruolo=norm_(row[3]);
  if(!uid || !nome || rows.slice(1).filter(r=>norm_(r[0])===uid).length!==1) return null;
  if(!['Amministratore','Tecnico'].includes(ruolo) || norm_(row[4])!=='SI') return null;
  let date='';
  if(row[5]!=='' && row[5]!=null) {
    if(!(row[5] instanceof Date) || !Number.isFinite(row[5].getTime())) return null;
    date=nowDate_(row[5].getTime());
    if(nowDate_(Date.now())>date) return null;
  }
  const max=row[6]==='' || row[6]==null ? null : row[6];
  const count=row[7]==='' || row[7]==null ? 0 : row[7];
  if((max!==null && (!Number.isSafeInteger(max)||max<1)) || !Number.isSafeInteger(count)||count<0) return null;
  return {sh,row:index+1,uid,nome,email,ruolo,date,max,count};
}
function allowedNew_(u) { return !!u && (u.max===null || u.count<u.max); }
function denied_() { return {ok:false,messaggio:DENIED}; }
function generic_() { return {ok:true,stato:'neutral',messaggio:REQUEST_MSG}; }

// La modalita neutra resta il comportamento predefinito.
function feedbackTest_() { return props_().getProperty('ORVED_TEST_FEEDBACK_V14') === 'SI'; }
function requestFeedback_(status) {
  if (!feedbackTest_()) return generic_();
  if (status === 'sent') return {ok:true,stato:'success',messaggio:'Richiesta di invio accettata. Controlla la tua casella email, anche la posta indesiderata.'};
  // Stesso messaggio per tutti i casi: nessuna distinzione tra account sconosciuto,
  // scaduto, disattivato, limite esaurito, rate limit ed errore invio.
  return {ok:false,stato:'error',messaggio:'Codice non inviato. Verifica che l’account sia autorizzato, non scaduto e abbia accessi disponibili. Se hai appena richiesto un codice, attendi un minuto. Se il problema persiste, contatta l’ufficio tecnico.'};
}
function feedbackRateAllowed_(now) {
  // Limite aggiuntivo per TUTTE le richieste in modalita feedback, anche non autorizzate.
  // Una sola proprieta di dimensioni contenute: nessun indirizzo email salvato.
  const key='feedback:global';
  const recent=json_(key,[]).filter(t=>t>now-15*60*1000);
  if(recent.length>=30) return false;
  save_(key,recent.concat(now));
  return true;
}

function requestOtp_(input) {
  const email=mail_(input);
  if(feedbackTest_() && !feedbackRateAllowed_(Date.now())) return requestFeedback_('rate');
  const u=user_(email);
  // Non differenziare tra le cause di mancata autorizzazione.
  if(!allowedNew_(u)) return requestFeedback_('unavailable');
  const now=Date.now(), k=key_(email), pk='otp:'+k, rk='rate:'+k;
  const requests=json_(rk,[]).filter(t=>t>now-HOUR_MS);
  if(requests.length>=5 || (requests.length && now-requests[requests.length-1]<60000)) return requestFeedback_('rate');
  const global=json_('rate:global',[]).filter(t=>t>now-DAY_MS);
  if(global.length>=40 || MailApp.getRemainingDailyQuota()<1) return requestFeedback_('failed');
  const nonce=Utilities.getUuid()+':'+Utilities.getUuid()+':'+now;
  const code=String(parseInt(mac_('code:'+email+':'+nonce).slice(0,12),16)%1000000).padStart(6,'0');
  save_(rk,requests.concat(now)); save_('rate:global',global.concat(now));
  save_(pk,{uid:u.uid,hash:mac_('otp:'+email+':'+code+':'+nonce),nonce,until:now+OTP_MS,tries:0});
  try {
    MailApp.sendEmail({to:email,subject:'ORVED - Codice accesso TEST',body:'Il tuo codice di accesso TEST è '+code+'.\nValido per 10 minuti, una sola volta.\nSe non hai richiesto il codice, ignora questo messaggio.'});
  } catch (_) { props_().deleteProperty(pk); return requestFeedback_('failed'); }
  return requestFeedback_('sent');
}
function verifyOtp_(input,rawCode) {
  const email=mail_(input), code=norm_(rawCode), u=user_(email);
  if(!allowedNew_(u) || !/^\d{6}$/.test(code)) return denied_();
  const k=key_(email), pk='otp:'+k, sk='session:'+k, ch=json_(pk,null), now=Date.now();
  if(!ch || ch.uid!==u.uid || now>=ch.until || ch.tries>=5) return denied_();
  // Consuma tentativi anche se il valore è errato.
  if(!same_(ch.hash,mac_('otp:'+email+':'+code+':'+ch.nonce))) {
    ch.tries++;
    if(ch.tries>=5) props_().deleteProperty(pk); else save_(pk,ch);
    return denied_();
  }
  props_().deleteProperty(pk);
  // Ogni nuova sessione sostituisce la precedente dello stesso utente.
  const token=k+'.'+mac_('token:'+email+':'+Utilities.getUuid()+':'+Utilities.getUuid()+':'+now);
  const until=now+SESSION_MS;
  // Scrittura e flush protetti da lock: nessun accesso contato per verifiche ordinarie.
  u.sh.getRange(u.row,8,1,2).setValues([[u.count+1,new Date(now)]]);
  SpreadsheetApp.flush();
  save_(sk,{hash:mac_('session:'+token),email,uid:u.uid,until,number:u.count+1});
  return {ok:true,token,nome:u.nome,ruolo:u.ruolo,accessi:u.count+1,max:u.max,scadenzaSessione:until};
}
function session_(raw,logout,includeOperator=false) {
  const token=norm_(raw);
  if(!/^[a-f0-9]{64}\.[a-f0-9]{64}$/.test(token)) return denied_();
  const k=token.split('.')[0], sk='session:'+k, s=json_(sk,null);
  if(!s || !same_(s.hash,mac_('session:'+token))) return denied_();
  if(logout) { props_().deleteProperty(sk); return {ok:true,messaggio:'Disconnesso.'}; }
  const u=user_(s.email);
  // Rilettura del foglio a ogni richiesta: blocco revoca, scadenza, ruolo o limite ridotto.
  if(!u || u.uid!==s.uid || Date.now()>=s.until || u.count!==s.number || (u.max!==null && u.count>u.max)) {
    props_().deleteProperty(sk);
    return denied_();
  }
  return {ok:true,nome:u.nome,ruolo:u.ruolo,accessi:u.count,max:u.max,scadenzaSessione:s.until,...(includeOperator?{uid:u.uid}:{})};
}

const TEST_UI = "<!doctype html>\n<html lang=\"it\"><head><meta charset=\"utf-8\"><style>\n*{box-sizing:border-box}body{font:16px system-ui,Arial,sans-serif;background:#f4f6f8;color:#182330;margin:0;padding:16px}.card{max-width:460px;margin:12px auto;background:#fff;border:1px solid #dfe3e8;border-radius:12px;padding:24px}h1{font-size:23px;margin:0 0 6px;color:#a52329}p{line-height:1.45;margin:8px 0}.version{font-size:13px;color:#52606d;margin:0 0 18px}label{display:block;font-weight:600;margin:18px 0 6px}input,button{width:100%;font:inherit;padding:12px;border-radius:8px}input{border:1px solid #8e9ba8}button{margin-top:12px;border:0;background:#a52329;color:white;font-weight:600;cursor:pointer}button.secondary{background:#edf1f5;color:#182330}button:disabled{opacity:.55;cursor:wait}.notice{margin:10px 0 0;padding:12px;border-radius:8px;border:1px solid #c9d4df;background:#f0f4f8;color:#223344;line-height:1.4;overflow-wrap:anywhere}.notice.success{background:#edf5ee;border-color:#c5ddca;color:#245b37}.notice.error{color:#a52329;background:#fff0f0;border-color:#e4b7ba}small{display:block;color:#52606d;margin-top:8px}.hidden,[hidden]{display:none!important}\n</style></head><body><main class=\"card\">\n<h1>ORVED 2000</h1><p>Accesso di collaudo</p><p class=\"version\">Versione 1.10 · Ponte API TEST</p>\n<div id=\"login\">\n<label for=\"email\">Email autorizzata</label><input id=\"email\" type=\"email\" autocomplete=\"email\" placeholder=\"nome@dominio.it\">\n<button id=\"send\" type=\"button\">Richiedi codice</button><div id=\"requestMsg\" class=\"notice\" role=\"status\" aria-live=\"polite\" hidden></div>\n<label for=\"code\">Codice ricevuto</label><input id=\"code\" inputmode=\"numeric\" autocomplete=\"one-time-code\" maxlength=\"6\" placeholder=\"6 cifre\">\n<button id=\"verify\" type=\"button\">Accedi</button><div id=\"verifyMsg\" class=\"notice\" role=\"status\" aria-live=\"polite\" hidden></div>\n<small>Il codice è monouso e scade dopo 10 minuti.</small>\n</div>\n<div id=\"account\" class=\"hidden\"><p id=\"identity\"></p><p id=\"counts\"></p><button id=\"check\" type=\"button\" class=\"secondary\">Verifica sessione</button><button id=\"logout\" type=\"button\" class=\"secondary\">Esci</button><div id=\"sessionMsg\" class=\"notice\" role=\"status\" aria-live=\"polite\" hidden></div></div>\n</main><script>\n(function(){\n  var token='';\n  var $=function(id){return document.getElementById(id)};\n  var buttons=Array.from(document.querySelectorAll('button'));\n  function busy(b){buttons.forEach(function(el){el.disabled=b})}\n  function msg(id,str,state){var el=$(id);el.textContent=str;el.className='notice '+(state||'neutral');el.hidden=false}\n  function hide(id){$(id).hidden=true;$(id).textContent=''}\n  function failed(id){return function(){busy(false);msg(id,'Impossibile completare la richiesta. Riprova.', 'error')}}\n  function clear(){\n    token='';$('login').classList.remove('hidden');$('account').classList.add('hidden');\n    $('code').value='';$('identity').textContent='';$('counts').textContent='';\n    hide('requestMsg');hide('verifyMsg');hide('sessionMsg')\n  }\n  function show(r){\n    $('login').classList.add('hidden');$('account').classList.remove('hidden');\n    $('identity').textContent=r.nome+' — '+r.ruolo;\n    $('counts').textContent='Sessioni autorizzate: '+r.accessi+(r.max===null?' (senza limite)':' / '+r.max);\n    msg('sessionMsg','Sessione valida. Scadenza: '+new Date(r.scadenzaSessione).toLocaleString('it-IT',{timeZone:'Europe/Rome'}),'success')\n  }\n  $('send').onclick=function(){\n    hide('verifyMsg');\n    if(!$('email').checkValidity()||!$('email').value){msg('requestMsg','Inserisci un indirizzo email valido.','error');return}\n    busy(true);msg('requestMsg','Richiesta in corso…','neutral');\n    google.script.run.withFailureHandler(failed('requestMsg')).withSuccessHandler(function(r){\n      busy(false);msg('requestMsg',r.messaggio,r.stato||(!r.ok?'error':'neutral'))\n    }).richiediCodice($('email').value)\n  };\n  $('verify').onclick=function(){\n    if(!$('email').checkValidity()||!$('email').value){msg('verifyMsg','Inserisci un indirizzo email valido.','error');return}\n    if(!/^\\d{6}$/.test($('code').value)){msg('verifyMsg','Inserisci le sei cifre del codice.','error');return}\n    busy(true);msg('verifyMsg','Verifica in corso…','neutral');\n    google.script.run.withFailureHandler(failed('verifyMsg')).withSuccessHandler(function(r){\n      busy(false);if(!r.ok){msg('verifyMsg',r.messaggio,'error');return}\n      token=r.token;$('code').value='';show(r)\n    }).verificaCodice($('email').value,$('code').value)\n  };\n  $('check').onclick=function(){\n    busy(true);msg('sessionMsg','Verifica in corso…','neutral');\n    google.script.run.withFailureHandler(failed('sessionMsg')).withSuccessHandler(function(r){\n      busy(false);if(!r.ok){clear();msg('verifyMsg',r.messaggio,'error');return}show(r)\n    }).verificaSessione(token)\n  };\n  $('logout').onclick=function(){\n    busy(true);\n    google.script.run.withFailureHandler(failed('sessionMsg')).withSuccessHandler(function(r){\n      busy(false);if(!r.ok){msg('sessionMsg',r.messaggio||'Disconnessione non riuscita.','error');return}\n      clear();msg('verifyMsg','Disconnesso.','neutral')\n    }).esci(token)\n  };\n})();\n</script></body></html>";

