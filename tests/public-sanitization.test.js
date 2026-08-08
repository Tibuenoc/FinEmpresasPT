const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const { execFileSync } = require('node:child_process');
const vm = require('node:vm');

const trackedFiles = execFileSync('git', ['ls-files', '-z'], { encoding: 'utf8' })
  .split('\0')
  .filter(file => file && fs.existsSync(file));

function loadCodeWithEmptySheets() {
  const headers = {
    Dim_Parametros: ['Chave', 'Valor', 'Descricao', 'Unidade', 'Atualizado_Em'],
    Dim_Funcionarios: ['ID', 'Nome', 'Ativo'],
    Fact_Invoices: ['ID'],
    Fact_Salarios: ['ID'],
    Fact_Despesas: ['ID']
  };
  const sheets = new Map(Object.entries(headers).map(([name, row]) => [name, {
    getLastRow: () => 1,
    getDataRange: () => ({ getValues: () => [[...row]] }),
    getRange: () => ({ getValues: () => [] })
  }]));
  const context = vm.createContext({
    console,
    Date,
    Math,
    Object,
    Array,
    String,
    Number,
    parseFloat,
    parseInt,
    isNaN,
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheetByName: name => sheets.get(name) || null
      })
    }
  });
  vm.runInContext(fs.readFileSync('src/Code.gs', 'utf8'), context);
  return context;
}

test('all tracked files are free of secret-shaped values and private artifacts', () => {
  const forbiddenPaths = [
    /(^|\/)\.clasp\.json$/i,
    /(^|\/)\.clasprc\.json$/i,
    /(^|\/)(?:backups?|exports?)(\/|$)/i,
    /\.(?:csv|xlsx?)$/i
  ];
  for (const file of trackedFiles) {
    for (const pattern of forbiddenPaths) {
      assert.doesNotMatch(file, pattern, `forbidden tracked path: ${file}`);
    }
  }

  const secretShapes = [
    /\b[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}\b/i,
    /https?:\/\/(?:docs|script)\.google\.com\/(?:spreadsheets\/d|home\/projects)\//i,
    /\bAKfy[A-Z0-9_-]{8,}\b/i,
    /\b1[A-Z0-9_-]{23,}\b/i,
    /(?:[A-Z]:[\\/](?:Users|Documents)[\\/]|\/(?:Users|home)\/)/i
  ];
  for (const file of trackedFiles) {
    const content = fs.readFileSync(file, 'utf8');
    for (const pattern of secretShapes) {
      assert.doesNotMatch(content, pattern, `secret-shaped value in ${file}`);
    }
  }
});

test('Google identifier detection is case-insensitive', () => {
  const googleIdPattern = /\b1[A-Z0-9_-]{23,}\b/i;
  const fixture = '1' + 'abc_def-ghi_jkl-mno_pqr'.repeat(2);
  assert.match(fixture, googleIdPattern);
});

test('planning starts with zero company-specific recurring costs', () => {
  const html = fs.readFileSync('src/index.html', 'utf8');
  const code = fs.readFileSync('src/Code.gs', 'utf8');
  assert.match(html, /custosFixos:\s*\{\s*irc:0,\s*banco:0,\s*contador:0,\s*seguroSaude:0,\s*internet:0,\s*telefone:0\s*\}/);
  const nonZeroFallbacks = Array.from(
    html.matchAll(/\|\|\s*(-?\d+(?:\.\d+)?)/g),
    match => Number(match[1])
  ).filter(value => value !== 0);
  assert.deepEqual(nonZeroFallbacks, []);
  const employeeDaysInput = html.match(/<input[^>]+id="cfg-func-dias"[^>]*>/i);
  assert.ok(employeeDaysInput);
  assert.match(employeeDaysInput[0], /\bvalue\s*=\s*["']0(?:\.0+)?["']/i);
  assert.doesNotMatch(html, /<option value="CAS_2T_0D" selected>/);
  assert.match(code, /diasBase:\s*parseInt\([^\n]+\)\s*\|\|\s*0/);
  assert.doesNotMatch(code, /diasBase:\s*parseInt\([^\n]+\)\s*\|\|\s*[1-9]\d*/);
  assert.doesNotMatch(code, /\|\|\s*['"]CAS_2T_0D['"]/);

  const context = loadCodeWithEmptySheets();
  const planning = context.calcularPlaneamento({ funcionarios: [], custosFixos: {}, budgetVariavel: {} });
  assert.equal(planning.totais.totalCustosFixos, 0);
});

test('Apps Script business allowance fallbacks are structurally neutral', () => {
  const code = fs.readFileSync('src/Code.gs', 'utf8');
  const fallbackFor = key => {
    const pattern = new RegExp(
      `const\\s+\\w+\\s*=\\s*parseFloat\\(params\\[['"]${key}['"]\\]\\)\\s*\\|\\|\\s*(-?\\d+(?:\\.\\d+)?)`
    );
    const match = code.match(pattern);
    assert.ok(match, `missing auditable fallback for ${key}`);
    return Number(match[1]);
  };
  assert.deepEqual(
    ['AC_INTER_MEDIO', 'AC_NACI_MEDIO'].map(fallbackFor),
    [0, 0]
  );
});

test('unconfigured business allowance rates produce zero planning totals', () => {
  const context = loadCodeWithEmptySheets();
  context.getConfiguracoes = () => ({});
  context.getFuncionarios = () => [{
    id: 'funcionario_a',
    nome: 'Funcionário A',
    salarioBase: 777,
    diasBase: 13,
    taxaDiaria: 17,
    tsuFuncPct: 11,
    irsPct: 0,
    subAlimRate: 0
  }];
  const planning = context.calcularPlaneamento({
    funcionarios: [{
      id: 'funcionario_a', dias: 13, diasTrab: 13,
      acInterDias: 1, acNaciDias: 1, temIVA: false
    }],
    custosFixos: {},
    budgetVariavel: {}
  });
  const salary = planning.funcionarios[0].salario;
  assert.equal(salary.acInterRate, 0);
  assert.equal(salary.acInterTotal, 0);
  assert.equal(salary.acNaciRate, 0);
  assert.equal(salary.acNaciTotal, 0);
});

test('unconfigured employee days and fiscal status remain neutral', () => {
  const context = loadCodeWithEmptySheets();
  context._sheetData = () => [{
    ID: 'funcionario_a',
    Nome: 'Funcionário A',
    Ativo: true,
    Dias_Base_Mes: '',
    Situacao_Fiscal: ''
  }];
  const [employee] = context.getFuncionarios();
  assert.equal(employee.diasBase, 0);
  assert.equal(employee.situacaoFiscal, '');

  context._sheetData = () => [{
    Ano: 2026,
    Categoria: 'A',
    Situacao_Fiscal: 'CAS_2T_0D',
    Rendimento_Min: 0,
    Rendimento_Max: '',
    Taxa_Marginal_Pct: 20,
    Parcela_Abater: 0
  }];
  assert.equal(context.calcularIRS(777, '', 2026).taxaMarginal, 0);
});

test('salary recalculation stays safe without configured base days', () => {
  const context = loadCodeWithEmptySheets();
  const salary = context._recalcularLinhaSalario({
    Salario_Base: 777,
    Dias_Trabalhados: 5,
    Dias_Base: '',
    IRS_Pct: 0,
    Desconto: 0,
    AC_Inter_Dias: 0,
    AC_Naci_Dias: 0,
    KM: 0
  }, {});
  assert.equal(salary.Rend_Tributavel, 0);
});

test('fresh empty installation returns safe dashboard structures', () => {
  const context = loadCodeWithEmptySheets();
  const dashboard = context.getDashboard({ ano: 2026 });
  assert.equal(dashboard.anual.faturacao, 0);
  assert.equal(dashboard.anual.custoTotal, 0);
  assert.equal(dashboard.saldoInicial, 0);
  assert.equal(dashboard.saldoAtual, 0);
  assert.ok(Array.isArray(dashboard.historico));
});
