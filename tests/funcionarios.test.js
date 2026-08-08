const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

function carregarContexto(extra = {}) {
  const ctx = {
    console,
    HtmlService: {},
    SpreadsheetApp: {},
    ...extra
  };
  vm.createContext(ctx);
  vm.runInContext(fs.readFileSync('src/Code.gs', 'utf8'), ctx);
  return ctx;
}

test('normaliza nome para ID estável', () => {
  const ctx = carregarContexto();
  assert.equal(ctx._normalizarIdFuncionario('  Funcionário A  '), 'funcionario_a');
  assert.equal(ctx._normalizarIdFuncionario('Funcionário B'), 'funcionario_b');
});

test('recusa nome que não produz ID', () => {
  const ctx = carregarContexto();
  assert.equal(ctx._normalizarIdFuncionario('---'), '');
});

const HEADERS = [
  'ID', 'Nome', 'Tipo', 'Salario_Base', 'Dias_Base_Mes', 'TSU_Func_Pct',
  'IRS_Pct', 'NIF', 'IBAN', 'Email', 'Ativo', 'Taxa_Diaria',
  'Sub_Alim_Rate', 'Situacao_Fiscal', 'IRS_Taxa_Calculada'
];

function contextoComFuncionarios(linhas = []) {
  const values = [HEADERS, ...linhas];
  const appended = [];
  const sheet = {
    getLastColumn: () => HEADERS.length,
    getDataRange: () => ({ getValues: () => values }),
    getRange: () => ({ getValues: () => [HEADERS] }),
    appendRow: row => {
      const copy = Array.from(row);
      appended.push(copy);
      values.push(copy);
    }
  };
  const spreadsheet = {
    getSheetByName: nome => nome === 'Dim_Funcionarios' ? sheet : null
  };
  return {
    ctx: carregarContexto({
      SpreadsheetApp: { getActiveSpreadsheet: () => spreadsheet }
    }),
    appended
  };
}

test('adiciona funcionário respeitando a ordem real dos cabeçalhos', () => {
  const { ctx, appended } = contextoComFuncionarios();
  const result = ctx.adicionarFuncionario({
    nome: 'Funcionário A', salarioBase: 777, diasBase: 13,
    taxaDiaria: 17, subAlimRate: 3.25, situacaoFiscal: 'SOL_1T_0D'
  });
  assert.equal(result.ok, true);
  assert.deepEqual(appended.at(-1).slice(0, 5),
    ['funcionario_a', 'Funcionário A', '', 777, 13]);
});

test('não altera linha existente quando o ID já existe', () => {
  const funcionarioA = HEADERS.map(h => ({ ID: 'funcionario_a', Nome: 'Funcionário A', Ativo: true })[h] ?? '');
  const { ctx, appended } = contextoComFuncionarios([funcionarioA]);
  const result = ctx.adicionarFuncionario({ nome: 'Funcionário A' });
  assert.equal(result.ok, false);
  assert.equal(result.erro, 'Já existe um funcionário com este ID.');
  assert.equal(appended.length, 0);
});
