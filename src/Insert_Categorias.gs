// Categorias de referência genéricas para uma instalação FinEmpresasPT.
const CATEGORIAS_PADRAO = [
  ['impostos_banco', 'Impostos (banco)', 'Despesa', '', true],
  ['contador', 'Contador (+IVA)', 'Despesa', '', true],
  ['material_limp', 'Material Limpeza', 'Despesa', '', true],
  ['internet', 'Internet', 'Despesa', '', true],
  ['telefone', 'Telefone', 'Despesa', '', true],
  ['limpeza', 'Limpeza', 'Despesa', '', true],
  ['programas', 'Programas / Serviços', 'Despesa', '', true],
  ['material_elet', 'Material Eletrónico', 'Despesa', '', true],
  ['outros', 'Outros', 'Despesa', '', true],
  ['impostos_estado', 'IRC', 'Despesa', '', true],
  ['restaurante', 'Restaurante', 'Despesa', '', true],
  ['reembolso', 'Reembolso', 'Despesa', '', true],
  ['material_esc', 'Material Escritório', 'Despesa', '', true],
  ['vouchers', 'Vouchers', 'Despesa', '', true],
  ['seguro_saude', 'Seguro Saúde', 'Despesa', '', true],
  ['hoteis', 'Hotéis', 'Despesa', '', true],
  ['remuneracao', 'Remuneração', 'Salario', 'Pagamento', true],
  ['salarios', 'Salários', 'Salario', 'Pagamento', true],
  ['sub_alimentacao', 'Subsídio de Alimentação', 'Salario', 'Pagamento', true],
  ['duc', 'DUC - Retenção IRS (Funcionários)', 'Salario', 'Obrigação', true],
  ['tsu_empresa', 'TSU - Cont. Seg. Social (Empresa)', 'Salario', 'Obrigação', true],
  ['tsu_funcionario', 'TSU - Cont. Seg. Social (Funcionário)', 'Salario', 'Obrigação', true]
];

function _categoriasPrepararAba() {
  const headers = ['ID', 'Nome', 'Tipo', 'Subtipo', 'Ativa'];
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Dim_Categorias');
  if (!sheet) sheet = ss.insertSheet('Dim_Categorias');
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

function _categoriasLinhasIguais(atual, esperada) {
  return esperada.every((valor, index) => atual[index] === valor);
}

// getLastRow()/appendRow() não são confiáveis aqui: aplicar formatação ou
// validação de dados a um intervalo amplo de células vazias pode fazer o
// Apps Script tratar essas linhas como "com conteúdo", empurrando appendRow
// para muito além da última linha realmente preenchida. Por isso varremos
// os valores reais da coluna ID em vez de confiar em getLastRow().
function _categoriasUltimaLinha(sheet) {
  const maxRows = sheet.getMaxRows();
  if (maxRows < 2) return 1;
  const valores = sheet.getRange(2, 1, maxRows - 1, 1).getValues();
  let ultima = 1;
  valores.forEach((row, index) => { if (String(row[0]).trim() !== '') ultima = index + 2; });
  return ultima;
}

function insertCategorias() {
  const sheet = _categoriasPrepararAba();
  const ultimaLinha = _categoriasUltimaLinha(sheet);
  const existentes = ultimaLinha >= 2 ? sheet.getRange(2, 1, ultimaLinha - 1, 5).getValues() : [];
  const porId = {};
  existentes.forEach((row, index) => { porId[String(row[0])] = { row, numero: index + 2 }; });
  let criadas = 0;
  let atualizadas = 0;
  let proximaLinha = ultimaLinha + 1;
  CATEGORIAS_PADRAO.forEach(categoria => {
    const existente = porId[String(categoria[0])];
    if (!existente) {
      sheet.getRange(proximaLinha, 1, 1, categoria.length).setValues([categoria]);
      proximaLinha += 1;
      criadas += 1;
      return;
    }
    if (_categoriasLinhasIguais(existente.row, categoria)) return;
    sheet.getRange(existente.numero, 1, 1, categoria.length).setValues([categoria]);
    atualizadas += 1;
  });
  SpreadsheetApp.flush();
  return { criadas, atualizadas };
}
