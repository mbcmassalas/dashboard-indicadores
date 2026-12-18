/**
 * Dash de Indicadores Massalas: entrega os dados só com a senha certa.
 *
 * Colar em: Planilha > Extensões > Apps Script (substituir o conteúdo de Código.gs).
 * A senha NÃO fica aqui: cadastre em Configurações do projeto (engrenagem) >
 * Propriedades do script > propriedade "SENHA".
 * Implantar como App da Web: Executar como "Eu", Quem pode acessar "Qualquer pessoa".
 */

// Abas ocultas espelho que a dash lê (não apagar na planilha).
const ABAS = {
  administrativo: 900001,
  comercial: 900002,
  operacional: 900003,
  financeiro: 900004,
  dp: 900005,
  impacto: 900006
};

const MAX_ERROS = 10;          // tentativas erradas permitidas...
const JANELA_SEG = 10 * 60;    // ...a cada 10 minutos

function doPost(e) {
  let senha = '';
  try { senha = String(JSON.parse(e.postData.contents).senha || ''); } catch (err) {}
  return responder(senha);
}

function doGet(e) {
  // Só para testar no navegador: .../exec?senha=xxx
  return responder(String((e && e.parameter && e.parameter.senha) || ''));
}

function responder(senha) {
  const cache = CacheService.getScriptCache();
  const erros = Number(cache.get('erros') || 0);
  if (erros >= MAX_ERROS) {
    return json({ ok: false, erro: 'bloqueado', mensagem: 'Muitas tentativas erradas. Tente de novo em alguns minutos.' });
  }
  const certa = PropertiesService.getScriptProperties().getProperty('SENHA');
  if (!certa) {
    return json({ ok: false, erro: 'sem_senha', mensagem: 'A senha ainda não foi cadastrada no script.' });
  }
  if (senha !== certa) {
    cache.put('erros', String(erros + 1), JANELA_SEG);
    return json({ ok: false, erro: 'senha', mensagem: 'Senha incorreta.' });
  }

  const planilha = SpreadsheetApp.getActiveSpreadsheet();
  const porId = {};
  planilha.getSheets().forEach(function (s) { porId[s.getSheetId()] = s; });

  const dados = {};
  Object.keys(ABAS).forEach(function (nome) {
    const aba = porId[ABAS[nome]];
    const faixa = aba ? aba.getDataRange() : null;
    dados[nome] = faixa ? comoGviz(faixa.getValues(), faixa.getDisplayValues()) : null;
  });
  return json({ ok: true, dados: dados, geradoEm: new Date().toISOString() });
}

// Devolve as células no mesmo formato da consulta gviz que a dash já usava
// ({table:{rows:[{c:[{v}|null]}]}}), imitando o gviz: cada coluna tem um tipo
// só (o da maioria); célula do outro tipo vem como o texto exibido na planilha
// (ex.: "R$ 107,72", "7%"); linhas totalmente vazias são puladas.
function comoGviz(valores, exibidos) {
  const nCols = valores.length ? valores[0].length : 0;
  const tipoCol = [];
  for (let j = 0; j < nCols; j++) {
    let nums = 0, txts = 0;
    for (let i = 0; i < valores.length; i++) {
      const t = tipo(valores[i][j]);
      if (t === 'n') nums++; else if (t === 's') txts++;
    }
    tipoCol.push(nums > txts ? 'n' : 's');
  }
  const rows = [];
  valores.forEach(function (linha, i) {
    const c = linha.map(function (v, j) {
      const t = tipo(v);
      if (!t) return null;
      if (t !== tipoCol[j] || v instanceof Date) return { v: exibidos[i][j] };
      return { v: v };
    });
    if (c.some(function (x) { return x !== null; })) rows.push({ c: c });
  });
  return { table: { rows: rows } };
}

function tipo(v) {
  if (v === '' || v === null || v === undefined) return null;
  if (typeof v === 'number' || typeof v === 'boolean' || v instanceof Date) return 'n';
  const s = String(v);
  if (/^#(REF|N\/A|VALUE|DIV\/0|NAME|NUM|NULL|ERROR)/.test(s)) return null; // erros de fórmula
  return 's';
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
