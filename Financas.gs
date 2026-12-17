/**
 * Finanças Pessoais — Nubank → Meu Pluggy (Open Finance) → Google Sheets → AppSheet
 *
 * Como usar:
 *  1. Crie uma planilha nova no Google Sheets (conta Google PESSOAL).
 *  2. Extensões > Apps Script > cole este arquivo inteiro > Salvar.
 *  3. Recarregue a planilha. Vai aparecer o menu "💰 Finanças".
 *  4. Rode, nesta ordem: Criar estrutura → Configurar credenciais → Testar conexão
 *     → Sincronizar agora → Ativar sincronização automática.
 *
 * As credenciais ficam nas Propriedades do Script (nunca na planilha).
 */

const CFG = {
  API: 'https://api.pluggy.ai',
  DIAS_PRIMEIRA_CARGA: 365, // histórico puxado na 1ª sincronização
  DIAS_JANELA: 45,          // janela revisada nas sincronizações seguintes
  HORAS_GATILHO: 6,         // de quantas em quantas horas sincroniza sozinho
  TZ: 'America/Sao_Paulo',
  // Se, na 1ª sincronização, as COMPRAS do cartão aparecerem com valor POSITIVO,
  // mude para true e rode "Sincronizar agora" de novo.
  INVERTER_SINAL_CARTAO: false,
};

const ABAS = {
  TRANSACOES: 'Transacoes',
  CATEGORIAS: 'Categorias',
  REGRAS: 'Regras',
  CONTAS: 'Contas',
  LOG: 'Log',
};

const COL_T = ['ID', 'Data', 'Descricao', 'Valor', 'Categoria', 'Conta', 'Tipo',
  'Status', 'CategoriaPluggy', 'Origem', 'Observacao', 'AtualizadoEm'];
const T = {};
COL_T.forEach((c, i) => { T[c] = i; });

// [Categoria, Grupo, Orçamento mensal]
// Grupos: Renda | Necessidades | Desejos | Poupança | Transferência | A classificar
const CATEGORIAS_PADRAO = [
  ['Salário', 'Renda', 0],
  ['Outras receitas', 'Renda', 0],
  ['Moradia', 'Necessidades', 0],
  ['Contas de casa', 'Necessidades', 0],
  ['Mercado', 'Necessidades', 0],
  ['Transporte', 'Necessidades', 0],
  ['Saúde', 'Necessidades', 0],
  ['Educação', 'Necessidades', 0],
  ['Restaurantes e delivery', 'Desejos', 0],
  ['Lazer', 'Desejos', 0],
  ['Compras', 'Desejos', 0],
  ['Assinaturas', 'Desejos', 0],
  ['Viagens', 'Desejos', 0],
  ['Investimentos', 'Poupança', 0],
  ['Pagamento de fatura', 'Transferência', 0],
  ['Transferência entre contas', 'Transferência', 0],
  ['Outros', 'Desejos', 0],
  ['A classificar', 'A classificar', 0],
];

// [Termo, Categoria] — a PRIMEIRA regra que bater vence (a ordem importa).
// O termo é procurado na descrição e na categoria sugerida pela Pluggy,
// sem diferenciar maiúsculas/acentos.
const REGRAS_PADRAO = [
  ['pagamento de fatura', 'Pagamento de fatura'],
  ['pagamento recebido', 'Pagamento de fatura'],
  ['credit card payment', 'Pagamento de fatura'],
  ['aplicacao rdb', 'Investimentos'],
  ['resgate rdb', 'Investimentos'],
  ['caixinha', 'Investimentos'],
  ['salario', 'Salário'],
  ['salary', 'Salário'],
  ['ifood', 'Restaurantes e delivery'],
  ['rappi', 'Restaurantes e delivery'],
  ['food delivery', 'Restaurantes e delivery'],
  ['restaurant', 'Restaurantes e delivery'],
  ['uber', 'Transporte'],
  ['posto', 'Transporte'],
  ['combust', 'Transporte'],
  ['fuel', 'Transporte'],
  ['transport', 'Transporte'],
  ['mercado livre', 'Compras'],
  ['mercadolivre', 'Compras'],
  ['supermerc', 'Mercado'],
  ['mercado', 'Mercado'],
  ['carrefour', 'Mercado'],
  ['assai', 'Mercado'],
  ['atacad', 'Mercado'],
  ['groceries', 'Mercado'],
  ['supermarket', 'Mercado'],
  ['drogaria', 'Saúde'],
  ['farmac', 'Saúde'],
  ['drogasil', 'Saúde'],
  ['raia', 'Saúde'],
  ['pharmacy', 'Saúde'],
  ['netflix', 'Assinaturas'],
  ['spotify', 'Assinaturas'],
  ['disney', 'Assinaturas'],
  ['prime video', 'Assinaturas'],
  ['youtube', 'Assinaturas'],
  ['streaming', 'Assinaturas'],
  ['enel', 'Contas de casa'],
  ['sabesp', 'Contas de casa'],
  ['vivo', 'Contas de casa'],
  ['claro', 'Contas de casa'],
  ['electricity', 'Contas de casa'],
  ['telecom', 'Contas de casa'],
  ['aluguel', 'Moradia'],
  ['condomin', 'Moradia'],
  ['amazon', 'Compras'],
  ['shopee', 'Compras'],
  ['shopping', 'Compras'],
];

/* ============================== MENU ============================== */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('💰 Finanças')
    .addItem('1. Criar/atualizar estrutura', 'setup')
    .addItem('2. Configurar credenciais Pluggy', 'configurar')
    .addItem('3. Testar conexão', 'testarConexao')
    .addSeparator()
    .addItem('Sincronizar agora', 'sincronizar')
    .addItem('Reaplicar regras (só "A classificar")', 'reaplicarRegras')
    .addItem('Ativar sincronização automática', 'instalarGatilho')
    .addToUi();
}

/* ============================ ESTRUTURA ============================ */

function setup() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(CFG.TZ);

  const c = garantirAba_(ss, ABAS.CATEGORIAS, ['Categoria', 'Grupo', 'Orcamento', 'GastoMes', 'Restante']);
  if (c.getLastRow() < 2) {
    c.getRange(2, 1, CATEGORIAS_PADRAO.length, 3).setValues(CATEGORIAS_PADRAO);
  }
  aplicarFormulasCategorias_(c);
  c.getRange('C:E').setNumberFormat('R$ #,##0.00');

  const t = garantirAba_(ss, ABAS.TRANSACOES, COL_T);
  t.getRange('B:B').setNumberFormat('dd/mm/yyyy');
  t.getRange('D:D').setNumberFormat('R$ #,##0.00;[Red]-R$ #,##0.00');
  t.getRange('L:L').setNumberFormat('dd/mm/yyyy hh:mm');
  t.getRange('E2:E').setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInRange(c.getRange('A2:A'), true)
      .setAllowInvalid(true)
      .build());

  const r = garantirAba_(ss, ABAS.REGRAS, ['Termo', 'Categoria']);
  if (r.getLastRow() < 2) {
    r.getRange(2, 1, REGRAS_PADRAO.length, 2).setValues(REGRAS_PADRAO);
  }

  const ct = garantirAba_(ss, ABAS.CONTAS, ['ID', 'Nome', 'Tipo', 'Saldo', 'AtualizadoEm']);
  ct.getRange('D:D').setNumberFormat('R$ #,##0.00');
  ct.getRange('E:E').setNumberFormat('dd/mm/yyyy hh:mm');

  garantirAba_(ss, ABAS.LOG, ['Data', 'Mensagem']).getRange('A:A').setNumberFormat('dd/mm/yyyy hh:mm:ss');

  ['Página1', 'Planilha1', 'Sheet1'].forEach(n => {
    const s = ss.getSheetByName(n);
    if (s && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s);
  });

  SpreadsheetApp.getUi().alert('Estrutura pronta. Agora: menu Finanças > Configurar credenciais Pluggy.');
}

function aplicarFormulasCategorias_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return;
  const nomes = sh.getRange(2, 1, last - 1, 1).getValues();
  const t = ABAS.TRANSACOES;
  const formulas = nomes.map((n, i) => {
    const r = i + 2;
    if (!n[0]) return ['', ''];
    return [
      `=ABS(SUMIFS(${t}!D:D,${t}!E:E,A${r},${t}!B:B,">="&(EOMONTH(TODAY(),-1)+1),${t}!B:B,"<"&(EOMONTH(TODAY(),0)+1)))`,
      `=IF(C${r}>0,C${r}-D${r},"")`,
    ];
  });
  sh.getRange(2, 4, formulas.length, 2).setFormulas(formulas);
}

function garantirAba_(ss, nome, cabecalho) {
  let sh = ss.getSheetByName(nome);
  if (!sh) sh = ss.insertSheet(nome);
  sh.getRange(1, 1, 1, cabecalho.length).setValues([cabecalho]).setFontWeight('bold');
  sh.setFrozenRows(1);
  return sh;
}

/* =========================== CREDENCIAIS =========================== */

function configurar() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties();
  const campos = [
    ['PLUGGY_CLIENT_ID', 'Client ID da Pluggy'],
    ['PLUGGY_CLIENT_SECRET', 'Client Secret da Pluggy'],
    ['PLUGGY_ITEM_IDS', 'Item ID da conexão do Nubank (se tiver mais de um, separe por vírgula)'],
  ];
  for (const [chave, rotulo] of campos) {
    const dica = props.getProperty(chave) ? '\n(deixe em branco para manter o valor atual)' : '';
    const resp = ui.prompt('Configuração Pluggy', rotulo + dica, ui.ButtonSet.OK_CANCEL);
    if (resp.getSelectedButton() !== ui.Button.OK) return;
    const v = resp.getResponseText().trim();
    if (v) props.setProperty(chave, v);
  }
  CacheService.getScriptCache().remove('PLUGGY_API_KEY');
  ui.alert('Credenciais salvas. Agora: menu Finanças > Testar conexão.');
}

function itemIds_() {
  return (PropertiesService.getScriptProperties().getProperty('PLUGGY_ITEM_IDS') || '')
    .split(',').map(s => s.trim()).filter(Boolean);
}

/* ============================== PLUGGY ============================== */

function autenticar_() {
  const cache = CacheService.getScriptCache();
  const emCache = cache.get('PLUGGY_API_KEY');
  if (emCache) return emCache;

  const props = PropertiesService.getScriptProperties();
  const clientId = props.getProperty('PLUGGY_CLIENT_ID');
  const clientSecret = props.getProperty('PLUGGY_CLIENT_SECRET');
  if (!clientId || !clientSecret) throw new Error('Configure as credenciais (menu Finanças > Configurar credenciais).');

  const resp = UrlFetchApp.fetch(CFG.API + '/auth', {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({ clientId, clientSecret }),
    muteHttpExceptions: true,
  });
  if (resp.getResponseCode() >= 300) {
    throw new Error('Falha na autenticação Pluggy (' + resp.getResponseCode() + '): ' + resp.getContentText().slice(0, 300));
  }
  const apiKey = JSON.parse(resp.getContentText()).apiKey;
  cache.put('PLUGGY_API_KEY', apiKey, 60 * 60); // 1 hora
  return apiKey;
}

function get_(apiKey, pathOuUrl) {
  const url = /^https?:\/\//.test(pathOuUrl) ? pathOuUrl : CFG.API + pathOuUrl;
  const resp = UrlFetchApp.fetch(url, {
    method: 'get',
    headers: { 'X-API-KEY': apiKey, 'Content-Type': 'application/json' },
    muteHttpExceptions: true,
  });
  const code = resp.getResponseCode();
  if (code >= 300) {
    throw new Error('Pluggy ' + code + ' em ' + url.replace(CFG.API, '') + ': ' + resp.getContentText().slice(0, 300));
  }
  return JSON.parse(resp.getContentText());
}

function listarTransacoes_(apiKey, accountId, de, ate) {
  let path = '/v2/transactions?accountId=' + encodeURIComponent(accountId)
    + '&dateFrom=' + encodeURIComponent(de.toISOString())
    + '&dateTo=' + encodeURIComponent(ate.toISOString());
  const todas = [];
  let paginas = 0;
  while (path && paginas++ < 200) {
    const r = get_(apiKey, path);
    (r.results || []).forEach(t => todas.push(t));
    const next = r.next;
    if (!next) path = null;
    else if (/^https?:\/\//.test(next) || next.indexOf('/') === 0) path = next;
    else path = '/v2/transactions' + (next.indexOf('?') === 0 ? next : '?' + next);
  }
  return todas;
}

function testarConexao() {
  const ui = SpreadsheetApp.getUi();
  try {
    const apiKey = autenticar_();
    const linhas = ['Autenticação OK.'];
    const ids = itemIds_();
    if (!ids.length) throw new Error('Nenhum Item ID configurado.');
    for (const id of ids) {
      const item = get_(apiKey, '/items/' + encodeURIComponent(id));
      const contas = get_(apiKey, '/accounts?itemId=' + encodeURIComponent(id)).results || [];
      linhas.push('');
      linhas.push('Item ' + id.slice(0, 8) + '… — ' + ((item.connector && item.connector.name) || '?')
        + ' | status: ' + item.status
        + ' | atualizado: ' + (item.lastUpdatedAt || '?'));
      contas.forEach(a => linhas.push('  • ' + nomeConta_(a) + ' (' + (a.subtype || a.type) + '): R$ ' + a.balance));
    }
    ui.alert('Conexão Pluggy', linhas.join('\n'), ui.ButtonSet.OK);
  } catch (e) {
    ui.alert('Erro', e.message, ui.ButtonSet.OK);
  }
}

/* =========================== SINCRONIZAÇÃO =========================== */

function sincronizar() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  const ss = SpreadsheetApp.getActive();
  try {
    const props = PropertiesService.getScriptProperties();
    const ids = itemIds_();
    if (!ids.length) throw new Error('Configure o Item ID (menu Finanças > Configurar credenciais).');
    const sh = ss.getSheetByName(ABAS.TRANSACOES);
    if (!sh) throw new Error('Rode "Criar/atualizar estrutura" primeiro.');

    const apiKey = autenticar_();
    const primeira = !props.getProperty('ULTIMA_SYNC');
    const dias = primeira ? CFG.DIAS_PRIMEIRA_CARGA : CFG.DIAS_JANELA;
    const de = new Date(Date.now() - dias * 86400000);
    const ate = new Date(Date.now() + 86400000);
    const regras = lerRegras_(ss);

    // 1) Busca contas e transações
    const contasLinhas = [];
    const recebidas = [];
    for (const itemId of ids) {
      const contas = get_(apiKey, '/accounts?itemId=' + encodeURIComponent(itemId)).results || [];
      for (const a of contas) {
        const nome = nomeConta_(a);
        contasLinhas.push([a.id, nome, a.subtype || a.type, a.balance, new Date()]);
        recebidas.push({ nome, isCartao: a.type === 'CREDIT', txs: listarTransacoes_(apiKey, a.id, de, ate) });
      }
    }

    // 2) Atualiza aba Contas
    const shC = ss.getSheetByName(ABAS.CONTAS);
    if (shC) {
      if (shC.getLastRow() > 1) shC.getRange(2, 1, shC.getLastRow() - 1, 5).clearContent();
      if (contasLinhas.length) shC.getRange(2, 1, contasLinhas.length, 5).setValues(contasLinhas);
    }

    // 3) Upsert das transações (chave = ID da Pluggy)
    const lastRow = sh.getLastRow();
    const dados = lastRow > 1 ? sh.getRange(2, 1, lastRow - 1, COL_T.length).getValues() : [];
    const idx = new Map();
    dados.forEach((row, i) => { if (row[T.ID]) idx.set(String(row[T.ID]), i); });

    const agora = new Date();
    const idsRecebidos = new Set();
    const contasSincronizadas = new Set(recebidas.map(c => c.nome));
    const novas = [];
    let atualizadas = 0;

    for (const conta of recebidas) {
      for (const t of conta.txs) {
        const id = String(t.id);
        if (idsRecebidos.has(id)) continue;
        idsRecebidos.add(id);

        const valor = valorAssinado_(t, conta.isCartao);
        const data = dataLocal_(t.date);
        const catPluggy = t.category || '';
        const status = t.status || '';

        if (idx.has(id)) {
          // Atualiza só o que vem do banco; preserva Descricao, Categoria e Observacao editadas por você
          const row = dados[idx.get(id)];
          row[T.Data] = data;
          row[T.Valor] = valor;
          row[T.Tipo] = valor < 0 ? 'Saída' : 'Entrada';
          row[T.Status] = status;
          row[T.CategoriaPluggy] = catPluggy;
          row[T.AtualizadoEm] = agora;
          atualizadas++;
        } else {
          const desc = t.description || t.descriptionRaw || '';
          const row = new Array(COL_T.length).fill('');
          row[T.ID] = id;
          row[T.Data] = data;
          row[T.Descricao] = desc;
          row[T.Valor] = valor;
          row[T.Categoria] = categorizar_(desc, catPluggy, regras);
          row[T.Conta] = conta.nome;
          row[T.Tipo] = valor < 0 ? 'Saída' : 'Entrada';
          row[T.Status] = status;
          row[T.CategoriaPluggy] = catPluggy;
          row[T.Origem] = 'Pluggy';
          row[T.AtualizadoEm] = agora;
          novas.push(row);
        }
      }
    }

    // 4) Remove lançamentos PENDENTES que sumiram da Pluggy (viraram outra transação ao compensar).
    //    Transações já confirmadas (POSTED) nunca são apagadas, mesmo que a API deixe de devolvê-las.
    let removidas = 0;
    const mantidas = dados.filter(row => {
      const apagar = row[T.Origem] === 'Pluggy'
        && String(row[T.Status]).toUpperCase() === 'PENDING'
        && contasSincronizadas.has(row[T.Conta])
        && row[T.Data] instanceof Date && row[T.Data] >= de
        && !idsRecebidos.has(String(row[T.ID]));
      if (apagar) removidas++;
      return !apagar;
    });

    const finais = mantidas.concat(novas);
    finais.sort((a, b) => (toTime_(b[T.Data]) - toTime_(a[T.Data])));

    if (lastRow > 1) sh.getRange(2, 1, lastRow - 1, COL_T.length).clearContent();
    if (finais.length) sh.getRange(2, 1, finais.length, COL_T.length).setValues(finais);

    props.setProperty('ULTIMA_SYNC', agora.toISOString());
    const msg = `Sync OK (${dias} dias): ${novas.length} novas, ${atualizadas} atualizadas, ${removidas} pendentes removidas.`;
    log_(ss, msg);
    try { ss.toast(msg, '💰 Finanças', 8); } catch (e) { /* execução por gatilho */ }
  } catch (e) {
    log_(ss, 'ERRO: ' + e.message);
    throw e;
  } finally {
    lock.releaseLock();
  }
}

function reaplicarRegras() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(ABAS.TRANSACOES);
  const last = sh.getLastRow();
  if (last < 2) return;
  const regras = lerRegras_(ss);
  const dados = sh.getRange(2, 1, last - 1, COL_T.length).getValues();
  let n = 0;
  const cats = dados.map(row => {
    const atual = row[T.Categoria];
    if (!atual || atual === 'A classificar') {
      const nova = categorizar_(row[T.Descricao], row[T.CategoriaPluggy], regras);
      if (nova !== atual) n++;
      return [nova];
    }
    return [atual];
  });
  sh.getRange(2, T.Categoria + 1, cats.length, 1).setValues(cats);
  ss.toast(n + ' lançamentos reclassificados.', '💰 Finanças', 5);
}

function instalarGatilho() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'sincronizar')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sincronizar').timeBased().everyHours(CFG.HORAS_GATILHO).create();
  SpreadsheetApp.getUi().alert('Sincronização automática ativada: a cada ' + CFG.HORAS_GATILHO + ' horas.');
}

/* ============================= AUXILIARES ============================= */

function nomeConta_(a) {
  const base = a.marketingName || a.name || 'Nubank';
  return (a.type === 'CREDIT' ? 'Cartão' : 'Conta') + ' - ' + base;
}

function valorAssinado_(t, isCartao) {
  const v = Math.abs(Number(t.amount) || 0);
  let sinal = t.type === 'CREDIT' ? 1 : -1; // DEBIT = saída
  if (isCartao && CFG.INVERTER_SINAL_CARTAO) sinal = -sinal;
  return sinal * v;
}

// Pluggy manda "2026-11-20T00:00:00.000Z"; usa só a data, ao meio-dia, para não "voltar um dia" no fuso.
function dataLocal_(iso) {
  const p = String(iso || '').substring(0, 10).split('-').map(Number);
  if (p.length !== 3 || !p[0]) return '';
  return new Date(p[0], p[1] - 1, p[2], 12, 0, 0);
}

function toTime_(v) {
  if (v instanceof Date) return v.getTime();
  const d = new Date(v);
  return isNaN(d) ? 0 : d.getTime();
}

function normalizar_(s) {
  return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
}

function lerRegras_(ss) {
  const sh = ss.getSheetByName(ABAS.REGRAS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues()
    .filter(r => r[0] && r[1])
    .map(r => ({ termo: normalizar_(r[0]), cat: String(r[1]) }));
}

function categorizar_(desc, catPluggy, regras) {
  const alvo = normalizar_(desc) + ' | ' + normalizar_(catPluggy);
  for (const r of regras) {
    if (alvo.indexOf(r.termo) !== -1) return r.cat;
  }
  return 'A classificar';
}

function log_(ss, msg) {
  const sh = ss.getSheetByName(ABAS.LOG);
  if (!sh) return;
  sh.appendRow([new Date(), msg]);
  const excesso = sh.getLastRow() - 501;
  if (excesso > 0) sh.deleteRows(2, excesso);
}
