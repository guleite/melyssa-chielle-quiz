/**
 * Quiz "Diagnóstico de Projeto" · Melyssa Chielle — grava os leads no Google Sheets
 *
 * COMO CONFIGURAR (uma vez só, uns 3 minutos), com a conta Google que vai guardar os leads:
 * 1. Crie uma planilha nova no Google Sheets: "Melyssa Chielle | Leads Quiz".
 * 2. Nela, menu Extensões → Apps Script. Apague o código que aparecer, cole TODO este
 *    arquivo e clique em Salvar (ícone de disquete).
 * 3. Escolha a função "testar" no topo e clique em Executar. Autorize com a sua conta Google
 *    (se aparecer "app não verificado": Avançado → Acessar projeto).
 *    Deve surgir a aba "Quiz" com uma linha TESTE; pode apagar essa linha depois.
 * 4. Implantar → Nova implantação → ícone de engrenagem → "App da Web".
 *      - Executar como: Eu
 *      - Quem pode acessar: Qualquer pessoa
 *    Clique em Implantar e copie a "URL do app da Web" (termina em /exec).
 * 5. Cole essa URL no index.html do quiz, em  const LEADS_URL = '';
 *
 * Cada pessoa vira UMA linha, identificada pelo ID.
 * - Etapa 1: a pessoa preencheu nome, WhatsApp e cidade no fim do quiz → a linha é criada
 *   com todas as respostas, a pontuação e a prioridade (A · Quente, B · Morno, C · Frio).
 * - Etapa 2: a pessoa clicou para falar no WhatsApp → a mesma linha é marcada.
 *
 * Se editar este código depois: Implantar → Gerenciar implantações → editar (lápis)
 * → Versão: "Nova versão" → Implantar. A URL continua a mesma.
 */

// Deixe vazio: o script grava na planilha onde foi colado (Extensões → Apps Script).
// Só preencha se um dia quiser gravar numa outra planilha (trecho entre /d/ e /edit do endereço dela).
const SPREADSHEET_ID = '';
const SHEET_NAME = 'Quiz';
const HEADERS = [
  'ID', 'Data/hora', 'Prioridade', 'Pontuação', 'Nome', 'WhatsApp', 'Cidade do imóvel',
  'Chamou no WhatsApp', 'Chamou em',
  'Objetivo', 'Momento', 'Experiência anterior', 'Problemas', 'Receio', 'Como quer se sentir',
  'Perfil', 'Atmosfera', 'Ambientes prioritários', 'Serviço', 'Inaceitável',
  'Metragem', 'Início', 'Investimento',
  'Dispositivo', 'Página', 'Clique de anúncio',
  'utm_source', 'utm_medium', 'utm_campaign', 'utm_content', 'utm_term'
];
// campo enviado pelo quiz → coluna da planilha
const FIELDS = {
  prioridade: 'Prioridade', pontuacao: 'Pontuação', nome: 'Nome', whatsapp: 'WhatsApp', cidade: 'Cidade do imóvel',
  objetivo: 'Objetivo', momento: 'Momento', experiencia: 'Experiência anterior', problemas: 'Problemas',
  receio: 'Receio', sentir: 'Como quer se sentir', perfil: 'Perfil', atmosfera: 'Atmosfera',
  ambientes: 'Ambientes prioritários', servico: 'Serviço', inaceitavel: 'Inaceitável',
  metragem: 'Metragem', inicio: 'Início', investimento: 'Investimento',
  dispositivo: 'Dispositivo', pagina: 'Página', clique_anuncio: 'Clique de anúncio',
  utm_source: 'utm_source', utm_medium: 'utm_medium', utm_campaign: 'utm_campaign',
  utm_content: 'utm_content', utm_term: 'utm_term'
};
const PRIORITY_COLORS = { A: '#F4C7B8', B: '#F3E3C3', C: '#E4E4E1' };
const COL = {}; HEADERS.forEach(function (h, i) { COL[h] = i + 1; });

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const id = clean(d.id);
    if (!id || id.length > 80) return json({ ok: false, error: 'sem id' });

    const sh = getSheet();
    const now = new Date();
    let row = findRow(sh, id);
    if (!row) {
      sh.appendRow([id, now]);
      row = sh.getLastRow();
    }

    const set = function (header, value) {
      if (value === undefined || value === null || value === '') return;
      sh.getRange(row, COL[header]).setValue(value);
    };

    Object.keys(FIELDS).forEach(function (k) {
      if (k === 'pontuacao') {
        const n = Number(d.pontuacao);
        if (d.pontuacao !== undefined && d.pontuacao !== '' && isFinite(n)) set('Pontuação', n);
      } else {
        set(FIELDS[k], clean(d[k]));
      }
    });

    const faixa = clean(d.prioridade).charAt(0);
    if (PRIORITY_COLORS[faixa]) sh.getRange(row, COL['Prioridade']).setBackground(PRIORITY_COLORS[faixa]);

    if (String(d.etapa) === '2') {
      set('Chamou no WhatsApp', 'Sim');
      set('Chamou em', now);
    } else if (!sh.getRange(row, COL['Chamou no WhatsApp']).getValue()) {
      set('Chamou no WhatsApp', 'Não');
    }

    return json({ ok: true, row: row });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return json({ ok: true, msg: 'Planilha do quiz Melyssa Chielle funcionando.' });
}

// Texto curto, sem quebrar a planilha: valores que começam com = + - @ viram texto (evita fórmulas).
function clean(v) {
  if (v === undefined || v === null) return '';
  let s = String(v).replace(/\s+/g, ' ').trim().slice(0, 500);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function getSheet() {
  const ss = SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Preencha SPREADSHEET_ID com o ID da planilha.');
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length)
      .setFontWeight('bold').setBackground('#24201D').setFontColor('#FFFFFF');
    sh.getRange('B:B').setNumberFormat('dd/MM/yyyy HH:mm');
    sh.getRange('I:I').setNumberFormat('dd/MM/yyyy HH:mm');
    sh.getRange('F:F').setNumberFormat('@');
  }
  return sh;
}

function findRow(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const hit = sh.getRange(2, 1, last - 1, 1).createTextFinder(String(id)).matchEntireCell(true).findNext();
  return hit ? hit.getRow() : 0;
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/** Rode esta função uma vez no editor para testar (Executar → testar). */
function testar() {
  doPost({ postData: { contents: JSON.stringify({
    id: 'TESTE-1', etapa: 1, nome: 'Teste', whatsapp: '(51) 99999-9999', cidade: 'Porto Alegre',
    prioridade: 'A · Quente', pontuacao: 11, objetivo: 'Construir do zero', inicio: 'Agora',
    investimento: 'R$ 1 a 3 milhões', dispositivo: 'Computador', pagina: 'teste'
  }) } });
  doPost({ postData: { contents: JSON.stringify({ id: 'TESTE-1', etapa: 2 }) } });
}
