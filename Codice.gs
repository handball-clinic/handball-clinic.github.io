/**
 * HANDBALL CLINIC – gestione moduli del sito
 * - salva iscrizioni, contatti e newsletter nel foglio Google
 * - invia all'iscritto la mail automatica con nome, IBAN e istruzioni
 * - invia a te una notifica per ogni nuovo invio
 */

const NOTIFICA = 'info@handballclinic.it';   // dove ricevi le notifiche
const MITTENTE = 'Handball Clinic';          // nome mostrato come mittente

const FOGLI = {
  iscrizione: { nome: 'Iscrizioni', campi: ['Edizione','Nome e cognome','email','Telefono','Club','Anno di nascita','Gruppo','Taglia t-shirt','Mano di tiro','Ruolo'] },
  contatto:   { nome: 'Contatti',   campi: ['Nome','email','Messaggio'] },
  newsletter: { nome: 'Newsletter', campi: ['email'] }
};

// ===== TESTO DELLA MAIL ALL'ISCRITTO =====
// Segnaposto: {NOME} {GRUPPO} {RUOLO} {TAGLIA}
const MAIL_ISCRIZIONE = `Ciao {NOME},

è con piacere che accettiamo la tua richiesta e ti diamo il benvenuto alla nostra 3ª edizione dell'Handball Clinic, che si terrà a Modena dal 4 al 6 giugno 2027 presso il PalaMolza, in via Francesco Maria Molza 20.

RIEPILOGO ISCRIZIONE
Gruppo: {GRUPPO}
Ruolo: {RUOLO}
Taglia t-shirt: {TAGLIA}

CONFERMA DELL'ISCRIZIONE
Per confermare la richiesta non ti resta che inviare un acconto di 30,00 euro con bonifico:
IBAN: IT92M0301503200000002573858
Intestato a: Salvatore Onelli
Causale: {NOME} - iscrizione Handball Clinic Modena

Quota totale: 130,00 euro (acconto 30,00 euro + saldo 100,00 euro)

IL PRIMO GIORNO
Ti ricordiamo di arrivare al palazzetto almeno 30 minuti prima dell'inizio del Clinic per effettuare il check-in, consegnare il saldo di 100,00 euro e ricevere il kit regalo.
Porta con te un pallone della taglia adatta alla tua categoria (non serve per i portieri).

ALTRE INFORMAZIONI
Eventuali pernottamenti sono a carico dei partecipanti. Sul nostro sito trovi il programma degli allenamenti e le convenzioni per pranzi e cene: www.handballclinic.it

Restando a disposizione per qualsiasi chiarimento, ti salutiamo e ti aspettiamo a Modena!

Giorgia
Segreteria Handball Clinic`;

// ===================================================================

function doPost(e) {
  const p = (e && e.parameter) || {};
  if (p._honey) return risposta_();                       // anti-spam
  const tipo = FOGLI[p.tipo] ? p.tipo : 'contatto';
  const conf = FOGLI[tipo];

  // 1. salva nel foglio
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(conf.nome) || ss.insertSheet(conf.nome);
    if (sh.getLastRow() === 0) {
      sh.appendRow(['Data'].concat(conf.campi));
      sh.getRange(1, 1, 1, conf.campi.length + 1).setFontWeight('bold').setBackground('#001c40').setFontColor('#ffffff');
      sh.setFrozenRows(1);
    }
    sh.appendRow([new Date()].concat(conf.campi.map(c => (p[c] || '').toString().trim())));
  } finally {
    lock.releaseLock();
  }

  // 2. mail automatica all'iscritto
  if (tipo === 'iscrizione' && p.email) {
    const nome = (p['Nome e cognome'] || '').trim();
    const testo = MAIL_ISCRIZIONE
      .split('{NOME}').join(nome)
      .split('{GRUPPO}').join(p['Gruppo'] || '')
      .split('{RUOLO}').join(p['Ruolo'] || '')
      .split('{TAGLIA}').join(p['Taglia t-shirt'] || '');
    MailApp.sendEmail({
      to: p.email,
      subject: 'Iscrizione Handball Clinic Modena 2027 – ' + nome,
      body: testo,
      htmlBody: html_(testo),
      name: MITTENTE,
      replyTo: NOTIFICA
    });
  }

  // 3. notifica a te
  const titoli = { iscrizione: 'Nuova iscrizione', contatto: 'Nuovo messaggio dal sito', newsletter: 'Nuova iscrizione newsletter' };
  const righe = conf.campi.map(c => '<tr><td style="padding:6px 10px;background:#f4f6fa;font-weight:bold">' + esc_(c) + '</td><td style="padding:6px 10px">' + esc_(p[c] || '') + '</td></tr>').join('');
  MailApp.sendEmail({
    to: NOTIFICA,
    subject: titoli[tipo] + (p['Nome e cognome'] || p['Nome'] ? ' – ' + (p['Nome e cognome'] || p['Nome']) : ''),
    htmlBody: '<h2 style="color:#001c40;font-family:Arial">' + titoli[tipo] + '</h2><table style="border-collapse:collapse;font-family:Arial;font-size:14px">' + righe + '</table>',
    name: MITTENTE,
    replyTo: p.email || NOTIFICA
  });

  return risposta_();
}

function doGet() { return risposta_(); }

function risposta_() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
}

function esc_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function html_(testo) {
  const corpo = esc_(testo)
    .replace(/^([A-ZÀ-Ü' ]{6,})$/gm, '<b style="color:#cc1424;letter-spacing:1px">$1</b>')
    .replace(/\n/g, '<br>');
  return '<div style="font-family:Arial,sans-serif;font-size:15px;line-height:1.55;color:#1b2433;max-width:600px">' +
    '<div style="background:#001c40;color:#fff;padding:18px 22px;font-size:20px;font-weight:bold;border-bottom:4px solid #cc1424">HANDBALL CLINIC · Modena 2027</div>' +
    '<div style="padding:22px">' + corpo + '</div></div>';
}

// Esegui questa funzione UNA volta per dare i permessi allo script
function autorizza() {
  SpreadsheetApp.getActiveSpreadsheet();
  Logger.log('Mail disponibili oggi: ' + MailApp.getRemainingDailyQuota());
}
