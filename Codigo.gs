/**
 * FESTA DA AMIZADE · THE GOLDEN NIGHT — Backend (Google Apps Script)
 * Cole este código em Extensões > Apps Script de uma planilha do Google.
 * Depois execute a função setup() uma vez e publique como Aplicativo da Web.
 */

// Troque pela mesma chave usada em ADMIN_KEY no entrada.html
const ADMIN_KEY = 'murilomuriloso';
// Limite de inscrições (0 = sem limite)
const MAX_INSCRITOS = 0;

const ABA_INSCRITOS = 'Inscritos';
const ABA_PRENDAS = 'Prendas';
const COLS = ['Token', 'Inscrito em', 'Nome', 'Turma', 'WhatsApp', 'Personagem', 'Universo', 'Status', 'Entrada em'];

/** Execute uma vez para criar e formatar as abas. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  let a = ss.getSheetByName(ABA_INSCRITOS) || ss.insertSheet(ABA_INSCRITOS);
  if (a.getLastRow() === 0) a.appendRow(COLS);
  a.getRange('A:A').setNumberFormat('@');
  a.getRange('E:E').setNumberFormat('@');
  a.getRange(1, 1, 1, COLS.length).setFontWeight('bold').setBackground('#f4c76b').setFontColor('#2a0509');
  a.setFrozenRows(1);
  a.setColumnWidths(1, COLS.length, 140);

  let p = ss.getSheetByName(ABA_PRENDAS) || ss.insertSheet(ABA_PRENDAS);
  if (p.getLastRow() === 0) p.appendRow(['Data/hora', 'Nome', 'Personagem', 'Prenda sorteada']);
  p.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#f4c76b').setFontColor('#2a0509');
  p.setFrozenRows(1);
  p.setColumnWidths(1, 4, 220);

  const padrao = ss.getSheetByName('Planilha1') || ss.getSheetByName('Sheet1');
  if (padrao && ss.getSheets().length > 1) ss.deleteSheet(padrao);
}

function agora_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss');
}

function limpa_(v, max) {
  return String(v || '').replace(/[\r\n\t]+/g, ' ').replace(/^[=+\-@]+/, '').trim().slice(0, max || 120);
}

function resposta_(obj, cb) {
  const json = JSON.stringify(obj);
  if (cb && /^[\w.$]+$/.test(cb)) {
    return ContentService.createTextOutput(cb + '(' + json + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  let out;
  try {
    switch (p.action) {
      case 'register': out = register_(p); break;
      case 'checkin':  exigeChave_(p); out = checkin_(p); break;
      case 'walkin':   exigeChave_(p); out = walkin_(p); break;
      case 'stats':    exigeChave_(p); out = stats_(); break;
      default: out = { ok: true, message: 'API Festa da Amizade ativa.' };
    }
  } catch (err) {
    out = { ok: false, message: err.message };
  }
  return resposta_(out, p.callback);
}

function exigeChave_(p) {
  if (p.key !== ADMIN_KEY) throw new Error('Acesso não autorizado. Confira a chave ADMIN_KEY.');
}

function aba_(nome) {
  const s = SpreadsheetApp.getActive().getSheetByName(nome);
  if (!s) throw new Error('Execute a função setup() no Apps Script primeiro.');
  return s;
}

function register_(p) {
  const nome = limpa_(p.nome, 100), turma = limpa_(p.turma, 40), fone = String(p.fone || '').replace(/\D/g, '').slice(0, 11);
  const pers = limpa_(p.personagem, 80), univ = limpa_(p.universo, 80);
  if (nome.split(' ').length < 2) throw new Error('Informe nome e sobrenome.');
  if (!turma) throw new Error('Informe a turma.');
  if (fone.length < 10) throw new Error('WhatsApp inválido.');
  if (!pers || !univ) throw new Error('Informe o personagem e o universo.');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = aba_(ABA_INSCRITOS);
    const last = sh.getLastRow();
    if (MAX_INSCRITOS > 0 && last - 1 >= MAX_INSCRITOS) throw new Error('As inscrições estão encerradas. Todas as vagas foram preenchidas.');
    if (last > 1) {
      const fones = sh.getRange(2, 5, last - 1, 1).getValues();
      for (let i = 0; i < fones.length; i++) {
        if (String(fones[i][0]).replace(/\D/g, '') === fone) {
          throw new Error('Este WhatsApp já está inscrito. Procure a organização se perdeu seu passe.');
        }
      }
    }
    const token = Utilities.getUuid().replace(/-/g, '').slice(0, 12).toUpperCase();
    sh.appendRow([token, agora_(), nome, turma, fone, pers, univ, 'Aguardando', '']);
    return { ok: true, token: token, nome: nome, turma: turma, personagem: pers, universo: univ };
  } finally {
    lock.releaseLock();
  }
}

function checkin_(p) {
  const token = String(p.token || '').trim().toUpperCase();
  if (!token) throw new Error('Código vazio.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = aba_(ABA_INSCRITOS);
    const last = sh.getLastRow();
    if (last < 2) return { ok: false, message: 'Código não encontrado.' };
    const dados = sh.getRange(2, 1, last - 1, COLS.length).getValues();
    for (let i = 0; i < dados.length; i++) {
      if (String(dados[i][0]).toUpperCase() === token) {
        const r = i + 2;
        if (dados[i][7] === 'Entrou') {
          return { ok: false, message: 'Este passe já foi utilizado em ' + dados[i][8] + '.' };
        }
        sh.getRange(r, 8, 1, 2).setValues([['Entrou', agora_()]]);
        sh.getRange(r, 8).setBackground('#b7e4c7');
        return { ok: true, name: dados[i][2], turma: dados[i][3], character: dados[i][5], universe: dados[i][6] };
      }
    }
    return { ok: false, message: 'Código não encontrado. Confira o passe ou use o sorteio de prendas.' };
  } finally {
    lock.releaseLock();
  }
}

function walkin_(p) {
  const nome = limpa_(p.name, 100);
  if (!nome) throw new Error('Informe o nome do convidado.');
  aba_(ABA_PRENDAS).appendRow([agora_(), nome, limpa_(p.character, 80), limpa_(p.prenda, 200)]);
  return { ok: true };
}

function stats_() {
  const a = aba_(ABA_INSCRITOS), pr = aba_(ABA_PRENDAS);
  const n = a.getLastRow() - 1;
  let dentro = 0;
  if (n > 0) dentro = a.getRange(2, 8, n, 1).getValues().filter(function (r) { return r[0] === 'Entrou'; }).length;
  return { ok: true, total: Math.max(n, 0), inside: dentro, walkins: Math.max(pr.getLastRow() - 1, 0) };
}
