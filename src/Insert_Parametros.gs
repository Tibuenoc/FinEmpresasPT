const PARAMETROS_PORTUGAL = [
  ['TSU_EMP_PCT',23.75,'TSU – Contribuição Segurança Social (Empresa)','%'],
  ['TSU_FUNC_PCT',11,'TSU – Contribuição Segurança Social (Funcionário)','%'],
  ['IVA_PCT',23,'Taxa de IVA padrão','%'],
  ['DUC_PRAZO',15,'Prazo de pagamento DUC (dias após mês)','dias']
];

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
  const lastRow = sheet.getLastRow();
  const existentes = lastRow >= 2 ? sheet.getRange(2, 1, lastRow - 1, 5).getValues() : [];
  const porChave = {};
  existentes.forEach((row, index) => { porChave[String(row[0])] = { row, numero: index + 2 }; });
  let criadas = 0;
  let atualizadas = 0;
  dados.forEach(parametro => {
    const existente = porChave[String(parametro[0])];
    if (!existente) {
      sheet.appendRow(parametro.concat([new Date()]));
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
