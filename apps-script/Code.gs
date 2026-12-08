/**
 * Ponte entre a página (GitHub Pages) e a planilha "Horas de Service - Tibia".
 * Cole este arquivo em Extensões > Apps Script da planilha e implante como
 * App da Web (Executar como: eu · Quem pode acessar: qualquer pessoa).
 *
 * GET  -> devolve tudo em JSON
 * POST -> corpo JSON (text/plain) com {acao, ...}
 */

const ABREV = ['Jan','Fev','Mar','Abr','Mai','Jun','Jul','Ago','Set','Out','Nov','Dez'];
const NOMES = ['Janeiro','Fevereiro','Março','Abril','Maio','Junho','Julho','Agosto','Setembro','Outubro','Novembro','Dezembro'];
const LINHA_DADOS = 5;      // primeira linha de anotações nas abas de mês
const LINHA_MES_RESUMO = 6; // primeira linha de mês no Resumo

function ss_() { return SpreadsheetApp.getActive(); }
function tz_() { return ss_().getSpreadsheetTimeZone(); }

// "2026-12" <-> "Dez 2026"
function abaDe_(chave) {
  const [a, m] = chave.split('-').map(Number);
  return ABREV[m - 1] + ' ' + a;
}
function chaveDe_(nomeAba) {
  const p = String(nomeAba).split(' ');
  const i = ABREV.indexOf(p[0]);
  if (p.length !== 2 || i < 0 || !/^\d{4}$/.test(p[1])) return null;
  return p[1] + '-' + String(i + 1).padStart(2, '0');
}
function nomeCompleto_(chave) {
  const [a, m] = chave.split('-').map(Number);
  return NOMES[m - 1] + ' ' + a;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Linha do mês no Resumo (coluna A tem "Dezembro 2026")
function linhaResumo_(chave) {
  const sh = ss_().getSheetByName('Resumo');
  const alvo = nomeCompleto_(chave);
  const col = sh.getRange(LINHA_MES_RESUMO, 1, Math.max(sh.getLastRow() - LINHA_MES_RESUMO + 1, 1), 1).getDisplayValues();
  for (let i = 0; i < col.length; i++) if (col[i][0] === alvo) return LINHA_MES_RESUMO + i;
  return null;
}

function lerTudo_() {
  const ss = ss_();
  const resumo = ss.getSheetByName('Resumo');
  const taxa = Number(resumo.getRange('B3').getValue()) || 125;
  const meses = {};
  ss.getSheets().forEach(sh => {
    const chave = chaveDe_(sh.getName());
    if (!chave) return;
    const n = Math.max(sh.getLastRow() - LINHA_DADOS + 1, 0);
    const entradas = [];
    if (n > 0) {
      const vals = sh.getRange(LINHA_DADOS, 1, n, 4).getValues();
      vals.forEach((r, i) => {
        if (r[0] === '' && r[1] === '') return;
        const data = r[0] instanceof Date ? Utilities.formatDate(r[0], tz_(), 'yyyy-MM-dd') : String(r[0]);
        entradas.push({ linha: LINHA_DADOS + i, data: data, horas: Number(r[1]) || 0, obs: String(r[2]), autor: String(r[3]) });
      });
    }
    const lr = linhaResumo_(chave);
    const pago = lr ? resumo.getRange(lr, 4).getValue() === true : false;
    meses[chave] = { pago: pago, entradas: entradas };
  });
  return { taxa: taxa, meses: meses, versao: Date.now() };
}

function doGet() {
  return json_({ ok: true, dados: lerTudo_() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const p = JSON.parse(e.postData.contents);
    const ss = ss_();
    if (p.acao === 'add') {
      const sh = ss.getSheetByName(abaDe_(p.mes));
      if (!sh) throw new Error('Mês não existe: ' + p.mes);
      const horas = Number(p.horas);
      if (!(horas > 0) || !/^\d{4}-\d{2}-\d{2}$/.test(p.data)) throw new Error('Dados inválidos');
      // primeira linha vazia (reaproveita as apagadas)
      const n = Math.max(sh.getMaxRows() - LINHA_DADOS + 1, 1);
      const colB = sh.getRange(LINHA_DADOS, 1, n, 2).getValues();
      let linha = LINHA_DADOS + colB.findIndex(r => r[0] === '' && r[1] === '');
      if (linha < LINHA_DADOS) { sh.insertRowsAfter(sh.getMaxRows(), 50); linha = LINHA_DADOS + n; }
      const [a, m, d] = p.data.split('-').map(Number);
      sh.getRange(linha, 1, 1, 4).setValues([[new Date(a, m - 1, d), horas, String(p.obs || '').slice(0, 200), String(p.autor || '').slice(0, 40)]]);
    } else if (p.acao === 'del') {
      const sh = ss.getSheetByName(abaDe_(p.mes));
      const r = sh.getRange(p.linha, 1, 1, 4);
      const v = r.getValues()[0];
      const data = v[0] instanceof Date ? Utilities.formatDate(v[0], tz_(), 'yyyy-MM-dd') : String(v[0]);
      // só apaga se a linha ainda for a mesma que a pessoa viu
      if (data !== p.data || Number(v[1]) !== Number(p.horas)) throw new Error('A linha mudou, atualize a página');
      r.clearContent();
    } else if (p.acao === 'pago') {
      const lr = linhaResumo_(p.mes);
      if (!lr) throw new Error('Mês não está no Resumo');
      ss.getSheetByName('Resumo').getRange(lr, 4).setValue(!!p.valor);
    } else if (p.acao === 'taxa') {
      const v = Number(p.valor);
      if (!(v > 0)) throw new Error('Valor inválido');
      ss.getSheetByName('Resumo').getRange('B3').setValue(v);
    } else if (p.acao === 'addMes') {
      addMes_(p.mes);
    } else {
      throw new Error('Ação desconhecida');
    }
    SpreadsheetApp.flush();
    return json_({ ok: true, dados: lerTudo_() });
  } catch (err) {
    return json_({ ok: false, erro: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

// Cria a aba do mês copiando a última e acrescenta a linha no Resumo
function addMes_(chave) {
  const ss = ss_();
  const nome = abaDe_(chave);
  if (ss.getSheetByName(nome)) return;
  const abasMes = ss.getSheets().filter(s => chaveDe_(s.getName()));
  const modelo = abasMes[abasMes.length - 1];
  const nova = modelo.copyTo(ss).setName(nome);
  ss.setActiveSheet(nova);
  ss.moveActiveSheet(modelo.getIndex() + 1);
  nova.getRange('A1').setValue("'" + nomeCompleto_(chave));
  const n = Math.max(nova.getMaxRows() - LINHA_DADOS + 1, 1);
  nova.getRange(LINHA_DADOS, 1, n, 4).clearContent();

  // Resumo: nova linha antes do Total
  const resumo = ss.getSheetByName('Resumo');
  const colA = resumo.getRange(1, 1, resumo.getLastRow(), 1).getDisplayValues().map(r => r[0]);
  const linhaTotal = colA.lastIndexOf('Total') + 1;
  resumo.insertRowBefore(linhaTotal);
  const L = linhaTotal;             // linha nova
  const T = linhaTotal + 1;         // Total desceu
  resumo.getRange(L - 1, 1, 1, 5).copyTo(resumo.getRange(L, 1, 1, 5), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  resumo.getRange(L, 1).setValue("'" + nomeCompleto_(chave));
  resumo.getRange(L, 2).setFormula("='" + nome + "'!B2");
  resumo.getRange(L, 3).setFormula('=B' + L + '*$B$3');
  resumo.getRange(L, 4).insertCheckboxes().setValue(false);
  resumo.getRange(L, 5).setFormula('=C' + L + '*NOT(D' + L + ')');
  // totais passam a incluir a linha nova
  resumo.getRange(T, 2).setFormula('=SUM(B' + LINHA_MES_RESUMO + ':B' + (T - 1) + ')');
  resumo.getRange(T, 3).setFormula('=SUM(C' + LINHA_MES_RESUMO + ':C' + (T - 1) + ')');
  resumo.getRange(T, 5).setFormula('=SUM(E' + LINHA_MES_RESUMO + ':E' + (T - 1) + ')');
  ss.setActiveSheet(resumo);
}
