// ============================================================
// Setup.gs — somente estrutura das abas (sem dados de negócio)
// ============================================================

function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('ConfigurarAPP')
      .addItem('Executar Setup', 'setupPlanilha')
      .addToUi();
  } catch (e) {
    // Sem UI disponível neste contexto (ex.: execução manual de teste); sem efeito.
  }
}

function _schemaPlanilha() {
  return {
    Dim_Parametros: { headers: ['Chave','Valor','Descricao','Unidade','Atualizado_Em'] },
    Dim_IRS: { headers: ['Ano','Categoria','Situacao_Fiscal','Rendimento_Min','Rendimento_Max','Taxa_Marginal_Pct','Parcela_Abater'] },
    Dim_Funcionarios: { headers: ['ID','Nome','Tipo','Salario_Base','Dias_Base_Mes','TSU_Func_Pct','IRS_Pct','NIF','IBAN','Email','Ativo','Taxa_Diaria','Sub_Alim_Rate','Situacao_Fiscal','IRS_Taxa_Calculada'] },
    Dim_Categorias: { headers: ['ID','Nome','Tipo','Subtipo','Ativa'] },
    Dim_Pagamentos: { headers: ['ID','Fornecedor','Categoria','Dia_Vencimento','Tipo','Valor_Padrao','Ativo'] },
    Dim_IVA_Credito: { headers: ['ID','Periodo','Tipo','Valor_Credito','Data_Registo','Notas'] },
    Fact_Invoices: { headers: ['ID','ID_Periodo','Mes_Nome','ID_Funcionario','Nome','Taxa_Diaria','Dias','Subtotal_Dias','Bonus','Bonus_Anual','IVA_Pct','IVA_Valor','Total_Invoice','Data_Registo','Notas','Recebido','Data_Recebimento'] },
    Fact_Salarios: { headers: ['ID','ID_Periodo','Mes_Nome','ID_Funcionario','Nome','Salario_Base','Dias_Trabalhados','Dias_Base','SubAlim_Dias','SubAlim_Rate','SubAlim_Total','AC_Inter_Dias','AC_Inter_Rate','AC_Inter_Total','AC_Naci_Dias','AC_Naci_Rate','AC_Naci_Total','KM','KM_Rate','KM_Total','Outros_Nao_Trib','Rend_Tributavel','Salario_Bruto','TSU_Emp_Pct','TSU_Emp_Valor','TSU_Func_Pct','TSU_Func_Valor','IRS_Pct','IRS_Valor','Salario_Liquido','Custo_Total_Empresa','Data_Registo','Notas','Desconto'] },
    Fact_Despesas: { headers: ['ID','ID_Periodo','Mes_Nome','ID_Categoria','Categoria_Nome','Descricao','Valor','Data_Lancamento','Funcionario','Notas','Pago'] },
    Fact_Reembolsos: { headers: ['ID','Descricao','Valor','ID_Categoria','Categoria_Nome','Funcionario','Data_Solicitacao','Status','Data_Pagamento','Notas','Tipo','Data_Prevista'] },
    Resumo_Mensal: { headers: ['ID_Periodo','Ano','Mes','Mes_Nome','Faturacao','IVA_Faturado','Salarios','ValeRefeicao','ACInter','ACNaci','Km','DUC','TSUEmpresa','TSUFuncionario','CustoEmpresa','IRC','ImpostosBanco','Contador','SeguroSaude','Internet','Telefone','Restaurante','MaterialEscritorio','MaterialLimpeza','MaterialEletronico','Programas','Vouchers','Limpeza','Hoteis','ParticipacaoLucros','Outros','ReembolsoPago','DespesasTotal','CustoTotal','Lucro','AtualizadoEm'] }
  };
}

function _garantirEstruturaAba(nome, headers, spreadsheet) {
  const ss = spreadsheet || SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(nome);
  const criada = !sheet;
  if (!sheet) sheet = ss.insertSheet(nome);

  const lastCol = sheet.getLastColumn();
  const existentes = lastCol > 0
    ? sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(String)
    : [];
  const adicionadas = headers.filter(header => existentes.indexOf(header) < 0);
  const extras = existentes.filter((header, index) => header.trim() &&
    headers.indexOf(header) < 0 && existentes.indexOf(header) === index);
  const normalizados = headers.concat(extras);
  const ordemMudou = existentes.length !== normalizados.length ||
    normalizados.some((header, index) => existentes[index] !== header);
  if (ordemMudou) {
    const lastRow = sheet.getLastRow();
    const dados = lastRow >= 2 && lastCol > 0
      ? sheet.getRange(2, 1, lastRow - 1, lastCol).getValues()
      : [];
    const linhas = dados.map(row => normalizados.map(header => {
      const index = existentes.indexOf(header);
      return index >= 0 ? row[index] : '';
    }));
    sheet.getRange(1, 1, 1, normalizados.length).setValues([normalizados]);
    if (linhas.length) sheet.getRange(2, 1, linhas.length, normalizados.length).setValues(linhas);
    if (lastCol > normalizados.length) {
      sheet.getRange(1, normalizados.length + 1, Math.max(lastRow, 1), lastCol - normalizados.length).clearContent();
    }
  }
  if (normalizados.length) {
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, normalizados.length).setFontWeight('bold').setFontColor('#ffffff').setBackground('#1f2937');
  }
  return { sheet, criada, adicionadas, headers: normalizados };
}

// Limitado a um teto razoável em vez do tamanho padrão da aba (~1000
// linhas): formatar/validar um intervalo muito amplo de células vazias pode
// fazer o Apps Script tratá-las como "com conteúdo" para getLastRow().
var _SETUP_LINHAS_FORMATADAS = 300;

function _aplicarFormatoSetup(sheet, headers) {
  const linhas = Math.min(Math.max(sheet.getMaxRows() - 1, 1), _SETUP_LINHAS_FORMATADAS);
  const ehParametros = sheet.getName() === 'Dim_Parametros';
  const moeda = ['Valor','Valor_Padrao','Valor_Credito','Taxa_Diaria','Subtotal_Dias','Bonus','Bonus_Anual','IVA_Valor','Total_Invoice','Salario_Base','SubAlim_Rate','SubAlim_Total','AC_Inter_Rate','AC_Inter_Total','AC_Naci_Rate','AC_Naci_Total','KM_Rate','KM_Total','Outros_Nao_Trib','Rend_Tributavel','Salario_Bruto','TSU_Emp_Valor','TSU_Func_Valor','IRS_Valor','Salario_Liquido','Custo_Total_Empresa'];
  const datas = ['Data_Registo','Data_Lancamento','Data_Recebimento','Data_Solicitacao','Data_Pagamento','Data_Prevista','Atualizado_Em','AtualizadoEm'];
  headers.forEach((header, index) => {
    if (moeda.indexOf(header) >= 0 && !(ehParametros && header === 'Valor')) {
      sheet.getRange(2, index + 1, linhas, 1).setNumberFormat('€ #,##0.00');
    }
    if (datas.indexOf(header) >= 0) sheet.getRange(2, index + 1, linhas, 1).setNumberFormat('dd/mm/yyyy');
  });
}

function _aplicarValidacoesSetup(sheet, headers) {
  const linhas = Math.min(Math.max(sheet.getMaxRows() - 1, 1), _SETUP_LINHAS_FORMATADAS);
  ['Ativo','Ativa','Pago','Recebido'].forEach(header => {
    const index = headers.indexOf(header);
    if (index < 0) return;
    const regra = SpreadsheetApp.newDataValidation().requireCheckbox().setAllowInvalid(false).build();
    sheet.getRange(2, index + 1, linhas, 1).setDataValidation(regra);
  });
  if (sheet.getName() === 'Dim_Pagamentos') {
    const index = headers.indexOf('Tipo');
    if (index >= 0) {
      const regra = SpreadsheetApp.newDataValidation().requireValueInList(['fixo','budget'], true).setAllowInvalid(false).build();
      sheet.getRange(2, index + 1, linhas, 1).setDataValidation(regra);
    }
  }
}

function _normalizarNomeEmpresa(valor) {
  return String(valor == null ? '' : valor).replace(/\s+/g, ' ').trim();
}

function _solicitarNomeEmpresa() {
  const ui = SpreadsheetApp.getUi();
  const resposta = ui.prompt(
    'Configurar FinEmpresasPT',
    'Informe o nome da empresa que aparecerá no aplicativo:',
    ui.ButtonSet.OK_CANCEL
  );
  if (resposta.getSelectedButton() !== ui.Button.OK) return null;
  return _normalizarNomeEmpresa(resposta.getResponseText());
}

function _normalizarSaldoInicialSetup(valor) {
  if (typeof valor !== 'number' && typeof valor !== 'string') throw new Error('O saldo inicial deve ser um número válido.');
  if (typeof valor === 'string' && !valor.trim()) throw new Error('O saldo inicial é obrigatório.');
  const numero = typeof valor === 'string' ? Number(valor.trim().replace(',', '.')) : Number(valor);
  if (!Number.isFinite(numero)) throw new Error('O saldo inicial deve ser um número válido.');
  return numero;
}

function _normalizarSaldoInicialAnoSetup(valor) {
  if (typeof valor === 'string' && !valor.trim()) throw new Error('O ano do saldo inicial deve ser um inteiro entre 2000 e 2100.');
  const ano = Number(valor);
  if (!Number.isInteger(ano) || ano < 2000 || ano > 2100) {
    throw new Error('O ano do saldo inicial deve ser um inteiro entre 2000 e 2100.');
  }
  return ano;
}

function _solicitarValorSetup(mensagem) {
  const ui = SpreadsheetApp.getUi();
  const resposta = ui.prompt('Configurar FinEmpresasPT', mensagem, ui.ButtonSet.OK_CANCEL);
  if (resposta.getSelectedButton() !== ui.Button.OK) return { cancelado: true };
  return { cancelado: false, valor: resposta.getResponseText() };
}

function _avisarCancelado() {
  SpreadsheetApp.getUi().alert('Configuração cancelada. Nenhuma alteração foi feita.');
  return { ok: false, cancelado: true, criadas: [], colunasAdicionadas: {}, verificadas: [] };
}

function _removerAbaPadraoVazia(ss) {
  const sheet = ss.getSheetByName('Sheet1');
  if (!sheet) return false;
  if (sheet.getLastRow() > 0 || sheet.getLastColumn() > 0) return false;
  if (ss.getSheets().length <= 1) return false;
  ss.deleteSheet(sheet);
  return true;
}

function _gravarNomeEmpresa(sheet, nome) {
  const last = sheet.getLastRow();
  const chaves = last >= 2 ? sheet.getRange(2, 1, last - 1, 1).getValues() : [];
  const index = chaves.findIndex(r => String(r[0]) === 'NOME_EMPRESA');
  const row = ['NOME_EMPRESA', nome, 'Nome exibido no aplicativo', 'texto', new Date()];
  if (index >= 0) sheet.getRange(index + 2, 1, 1, row.length).setValues([row]);
  else sheet.appendRow(row);
}

function setupPlanilha(nomeEmpresa, saldoInicial, saldoInicialAno) {
  const recebeuNome = arguments.length > 0 && typeof nomeEmpresa !== 'undefined';
  const nome = recebeuNome ? _normalizarNomeEmpresa(nomeEmpresa) : _solicitarNomeEmpresa();
  if (nome === null) return _avisarCancelado();
  if (!nome) throw new Error('O nome da empresa é obrigatório.');

  let saldoEntrada = saldoInicial;
  if (arguments.length < 2 || typeof saldoEntrada === 'undefined') {
    const respostaSaldo = _solicitarValorSetup('Informe o saldo inicial da empresa:');
    if (respostaSaldo.cancelado) return _avisarCancelado();
    saldoEntrada = respostaSaldo.valor;
  }
  let anoEntrada = saldoInicialAno;
  if (arguments.length < 3 || typeof anoEntrada === 'undefined') {
    const respostaAno = _solicitarValorSetup('Informe o ano de referência do saldo inicial (2000–2100):');
    if (respostaAno.cancelado) return _avisarCancelado();
    anoEntrada = respostaAno.valor;
  }
  const saldo = _normalizarSaldoInicialSetup(saldoEntrada);
  const ano = _normalizarSaldoInicialAnoSetup(anoEntrada);

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const schema = _schemaPlanilha();
  const relatorio = { criadas: [], colunasAdicionadas: {}, verificadas: [] };
  let parametros;
  Object.keys(schema).forEach(nome => {
    const resultado = _garantirEstruturaAba(nome, schema[nome].headers, ss);
    if (nome === 'Dim_Parametros') parametros = resultado.sheet;
    if (resultado.criada) relatorio.criadas.push(nome);
    if (resultado.adicionadas.length) relatorio.colunasAdicionadas[nome] = resultado.adicionadas;
    else relatorio.verificadas.push(nome);
    _aplicarFormatoSetup(resultado.sheet, resultado.headers);
    _aplicarValidacoesSetup(resultado.sheet, resultado.headers);
  });
  _removerAbaPadraoVazia(ss);
  _gravarNomeEmpresa(parametros, nome);
  relatorio.inserts = {
    categorias: insertCategorias(),
    parametros: insertParametros(saldo, ano),
    irs: insertIRS()
  };
  SpreadsheetApp.flush();
  SpreadsheetApp.getUi().alert(
    'Setup concluído para "' + nome + '": ' +
    relatorio.criadas.length + ' aba(s) criada(s), ' +
    relatorio.verificadas.length + ' verificada(s).\n' +
    'Categorias: ' + relatorio.inserts.categorias.criadas + ' criada(s), ' +
    relatorio.inserts.categorias.atualizadas + ' atualizada(s).\n' +
    'Parâmetros: ' + relatorio.inserts.parametros.criadas + ' criado(s), ' +
    relatorio.inserts.parametros.atualizadas + ' atualizado(s).\n' +
    'IRS: ' + relatorio.inserts.irs.criadas + ' criada(s), ' +
    relatorio.inserts.irs.atualizadas + ' atualizada(s).'
  );
  return Object.assign({ ok: true, nomeEmpresa: nome }, relatorio);
}
