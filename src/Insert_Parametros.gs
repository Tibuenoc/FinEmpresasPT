const PARAMETROS_PORTUGAL = [
  ['TSU_EMP_PCT',23.75,'TSU – Contribuição Segurança Social (Empresa)','%'],
  ['TSU_FUNC_PCT',11,'TSU – Contribuição Segurança Social (Funcionário)','%'],
  ['IVA_PCT',23,'Taxa de IVA padrão','%'],
  ['DUC_PRAZO',15,'Prazo de pagamento DUC (dias após mês)','dias']
];

// Tabela I de retenção na fonte de IRS (Categoria A — trabalho dependente),
// continente, 2026 — Despacho n.º 233-A/2026, de 6 de janeiro. Esta tabela
// cobre "não casado, sem dependentes" (SOLT_0D) e "casado, dois titulares"
// (CAS_2T_*), usando a coluna "Parcela a abater - Salário 1". Para 3 ou mais
// dependentes, a taxa marginal máxima é reduzida em 1 ponto percentual,
// conforme a regra de 2026. São valores de referência: confirme sempre no
// Portal das Finanças antes de usar em folha de pagamento real. Ainda não
// cobre "casado, único titular" (Tabela III) nem "não casado com
// dependentes" (Tabela II) — sem dados verificados para essas tabelas.
const IRS_ANO_REFERENCIA = 2026;
const IRS_PARCELA_POR_DEPENDENTE = 21.43;
const IRS_TABELA_I_BASE = [
  // [Rendimento_Min, Rendimento_Max, Taxa_Marginal_Pct, Parcela_Abater (0 dependentes)]
  [0, 920, 0, 0],
  [920, 1042, 12.50, -28.00],
  [1042, 1108, 15.70, 41.29],
  [1108, 1154, 15.70, 94.71],
  [1154, 1212, 21.20, 158.18],
  [1212, 1819, 24.10, 193.33],
  [1819, 2119, 31.10, 320.66],
  [2119, 2499, 34.90, 401.19],
  [2499, 3305, 38.36, 487.66],
  [3305, 5547, 39.69, 531.62],
  [5547, 20221, 44.95, 823.40],
  [20221, '', 47.17, 1272.31]
];
const IRS_SITUACOES = [
  { codigo: 'SOLT_0D', dependentes: 0 },
  { codigo: 'CAS_2T_0D', dependentes: 0 },
  { codigo: 'CAS_2T_1D', dependentes: 1 },
  { codigo: 'CAS_2T_2D', dependentes: 2 },
  { codigo: 'CAS_2T_3D', dependentes: 3 }
];

function _irsArredondar(valor) {
  return Math.round(valor * 100) / 100;
}

function _irsGerarLinhas() {
  const linhas = [];
  IRS_SITUACOES.forEach(situacao => {
    IRS_TABELA_I_BASE.forEach(escalao => {
      const min = escalao[0], max = escalao[1], taxaBase = escalao[2], parcelaBase = escalao[3];
      const isento = taxaBase === 0;
      const taxa = (!isento && situacao.dependentes >= 3) ? _irsArredondar(taxaBase - 1) : taxaBase;
      const parcela = isento ? 0 : _irsArredondar(parcelaBase + IRS_PARCELA_POR_DEPENDENTE * situacao.dependentes);
      linhas.push([IRS_ANO_REFERENCIA, 'A', situacao.codigo, min, max, taxa, parcela]);
    });
  });
  return linhas;
}

function _parametrosNormalizarSaldo(valor) {
  if (typeof valor !== 'number' && typeof valor !== 'string') throw new Error('O saldo inicial deve ser um número válido.');
  if (typeof valor === 'string' && !valor.trim()) throw new Error('O saldo inicial é obrigatório.');
  const numero = typeof valor === 'string' ? Number(valor.trim().replace(',', '.')) : Number(valor);
  if (!Number.isFinite(numero)) throw new Error('O saldo inicial deve ser um número válido.');
  return numero;
}

function _parametrosNormalizarAno(valor) {
  if (typeof valor === 'string' && !valor.trim()) throw new Error('O ano do saldo inicial deve ser um inteiro entre 2000 e 2100.');
  const ano = Number(valor);
  if (!Number.isInteger(ano) || ano < 2000 || ano > 2100) {
    throw new Error('O ano do saldo inicial deve ser um inteiro entre 2000 e 2100.');
  }
  return ano;
}

function _parametrosSolicitar(mensagem) {
  const ui = SpreadsheetApp.getUi();
  const resposta = ui.prompt('Configurar FinEmpresasPT', mensagem, ui.ButtonSet.OK_CANCEL);
  if (resposta.getSelectedButton() !== ui.Button.OK) return { cancelado: true };
  return { cancelado: false, valor: resposta.getResponseText() };
}

function _parametrosPrepararAba() {
  const headers = ['Chave', 'Valor', 'Descricao', 'Unidade', 'Atualizado_Em'];
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Dim_Parametros');
  if (!sheet) sheet = ss.insertSheet('Dim_Parametros');
  const lastCol = sheet.getLastColumn();
  const existentes = lastCol > 0 ? sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(String) : [];
  const extras = existentes.filter((header,index) => header.trim() && headers.indexOf(header) < 0 && existentes.indexOf(header) === index);
  const normalizados = headers.concat(extras);
  if (existentes.length !== normalizados.length || normalizados.some((header,index) => existentes[index] !== header)) {
    const lastRow = sheet.getLastRow();
    const dados = lastRow >= 2 && lastCol > 0 ? sheet.getRange(2,1,lastRow-1,lastCol).getValues() : [];
    sheet.getRange(1,1,1,normalizados.length).setValues([normalizados]);
    if (dados.length) sheet.getRange(2,1,dados.length,normalizados.length).setValues(
      dados.map(row => normalizados.map(header => {
        const index = existentes.indexOf(header);
        return index >= 0 ? row[index] : '';
      }))
    );
  }
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, normalizados.length).setFontWeight('bold').setFontColor('#ffffff').setBackground('#1f2937');
  return sheet;
}

function _parametrosLinhasIguais(atual, esperada) {
  return esperada.every((valor, index) => atual[index] === valor);
}

// Ver nota equivalente em Insert_Categorias.gs: getLastRow()/appendRow() não
// são confiáveis quando formatação/validação já tocou muitas linhas vazias.
function _parametrosUltimaLinha(sheet) {
  const maxRows = sheet.getMaxRows();
  if (maxRows < 2) return 1;
  const valores = sheet.getRange(2, 1, maxRows - 1, 1).getValues();
  let ultima = 1;
  valores.forEach((row, index) => { if (String(row[0]).trim() !== '') ultima = index + 2; });
  return ultima;
}

function _irsPrepararAba() {
  const headers = ['Ano','Categoria','Situacao_Fiscal','Rendimento_Min','Rendimento_Max','Taxa_Marginal_Pct','Parcela_Abater'];
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Dim_IRS');
  if (!sheet) sheet = ss.insertSheet('Dim_IRS');
  const lastCol = sheet.getLastColumn();
  const existentes = lastCol > 0 ? sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(String) : [];
  const extras = existentes.filter((header,index) => header.trim() && headers.indexOf(header) < 0 && existentes.indexOf(header) === index);
  const normalizados = headers.concat(extras);
  if (existentes.length !== normalizados.length || normalizados.some((header,index) => existentes[index] !== header)) {
    const lastRow = sheet.getLastRow();
    const dados = lastRow >= 2 && lastCol > 0 ? sheet.getRange(2,1,lastRow-1,lastCol).getValues() : [];
    sheet.getRange(1,1,1,normalizados.length).setValues([normalizados]);
    if (dados.length) sheet.getRange(2,1,dados.length,normalizados.length).setValues(
      dados.map(row => normalizados.map(header => {
        const index = existentes.indexOf(header);
        return index >= 0 ? row[index] : '';
      }))
    );
  }
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, normalizados.length).setFontWeight('bold').setFontColor('#ffffff').setBackground('#1f2937');
  return sheet;
}

function _irsChave(linha) {
  return [linha[0], linha[1], linha[2], linha[3]].join('|');
}

function _irsLinhasIguais(atual, esperada) {
  return esperada.every((valor, index) => atual[index] === valor);
}

// Ver nota equivalente em Insert_Categorias.gs: getLastRow()/appendRow() não
// são confiáveis quando formatação/validação já tocou muitas linhas vazias.
function _irsUltimaLinha(sheet) {
  const maxRows = sheet.getMaxRows();
  if (maxRows < 2) return 1;
  const valores = sheet.getRange(2, 1, maxRows - 1, 1).getValues();
  let ultima = 1;
  valores.forEach((row, index) => { if (String(row[0]).trim() !== '') ultima = index + 2; });
  return ultima;
}

function insertIRS() {
  const headers = ['Ano','Categoria','Situacao_Fiscal','Rendimento_Min','Rendimento_Max','Taxa_Marginal_Pct','Parcela_Abater'];
  const sheet = _irsPrepararAba();
  const linhas = _irsGerarLinhas();
  const ultimaLinha = _irsUltimaLinha(sheet);
  const existentes = ultimaLinha >= 2 ? sheet.getRange(2, 1, ultimaLinha - 1, headers.length).getValues() : [];
  const porChave = {};
  existentes.forEach((row, index) => { porChave[_irsChave(row)] = { row, numero: index + 2 }; });
  let criadas = 0;
  let atualizadas = 0;
  let proximaLinha = ultimaLinha + 1;
  linhas.forEach(linha => {
    const existente = porChave[_irsChave(linha)];
    if (!existente) {
      sheet.getRange(proximaLinha, 1, 1, linha.length).setValues([linha]);
      proximaLinha += 1;
      criadas += 1;
      return;
    }
    if (_irsLinhasIguais(existente.row, linha)) return;
    sheet.getRange(existente.numero, 1, 1, linha.length).setValues([linha]);
    atualizadas += 1;
  });
  SpreadsheetApp.flush();
  return { criadas, atualizadas };
}

function insertParametros(saldoInicial, saldoInicialAno) {
  let saldoEntrada = saldoInicial;
  let anoEntrada = saldoInicialAno;
  if (arguments.length < 1 || typeof saldoEntrada === 'undefined') {
    const respostaSaldo = _parametrosSolicitar('Informe o saldo inicial da empresa:');
    if (respostaSaldo.cancelado) return { cancelado: true, criadas: 0, atualizadas: 0 };
    saldoEntrada = respostaSaldo.valor;
  }
  if (arguments.length < 2 || typeof anoEntrada === 'undefined') {
    const respostaAno = _parametrosSolicitar('Informe o ano de referência do saldo inicial (2000–2100):');
    if (respostaAno.cancelado) return { cancelado: true, criadas: 0, atualizadas: 0 };
    anoEntrada = respostaAno.valor;
  }

  const saldo = _parametrosNormalizarSaldo(saldoEntrada);
  const ano = _parametrosNormalizarAno(anoEntrada);
  const sheet = _parametrosPrepararAba();
  const dados = PARAMETROS_PORTUGAL.concat([
    ['SALDO_INICIAL', saldo, 'Saldo disponível antes do primeiro ano registado', 'EUR'],
    ['SALDO_INICIAL_ANO', ano, 'Ano de referência do saldo inicial', 'ano']
  ]);
  const ultimaLinha = _parametrosUltimaLinha(sheet);
  const existentes = ultimaLinha >= 2 ? sheet.getRange(2, 1, ultimaLinha - 1, 5).getValues() : [];
  const porChave = {};
  existentes.forEach((row, index) => { porChave[String(row[0])] = { row, numero: index + 2 }; });
  let criadas = 0;
  let atualizadas = 0;
  let proximaLinha = ultimaLinha + 1;
  dados.forEach(parametro => {
    const existente = porChave[String(parametro[0])];
    if (!existente) {
      sheet.getRange(proximaLinha, 1, 1, 5).setValues([parametro.concat([new Date()])]);
      proximaLinha += 1;
      criadas += 1;
      return;
    }
    if (_parametrosLinhasIguais(existente.row, parametro)) return;
    sheet.getRange(existente.numero, 1, 1, 5).setValues([parametro.concat([new Date()])]);
    atualizadas += 1;
  });
  SpreadsheetApp.flush();
  return { criadas, atualizadas };
}
