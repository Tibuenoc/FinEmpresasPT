const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

function bootstrapParametros(initial = {}) {
  const sheets = new Map();
  function createSheet(name) {
    const state = { headers: [], rows: [] };
    function valueAt(row, col) {
      const value = row === 1 ? state.headers[col - 1] : (state.rows[row - 2] || [])[col - 1];
      return value === undefined ? '' : value;
    }
    function setValue(row, col, value) {
      const target = row === 1 ? state.headers : (state.rows[row - 2] || []);
      target[col - 1] = value;
      if (row > 1) state.rows[row - 2] = target;
    }
    const sheet = {
      getLastRow: () => state.headers.length ? Math.max(1, state.rows.length + 1) : 0,
      getLastColumn: () => state.headers.length,
      getMaxRows: () => 1000,
      appendRow(row) { state.rows.push([...row]); },
      setFrozenRows() { return sheet; },
      getRange(row, col, rows = 1, cols = 1) {
        return {
          getValues: () => Array.from({ length: rows }, (_, r) =>
            Array.from({ length: cols }, (_, c) => valueAt(row + r, col + c))),
          setValues(values) {
            values.forEach((valuesRow, r) => valuesRow.forEach((value, c) => setValue(row + r, col + c, value)));
            return this;
          },
          setFontWeight() { return this; },
          setFontColor() { return this; },
          setBackground() { return this; }
        };
      },
      _state: state
    };
    sheets.set(name, sheet);
    return sheet;
  }
  const spreadsheet = {
    getSheetByName: name => sheets.get(name) || null,
    insertSheet: name => createSheet(name)
  };
  Object.entries(initial).forEach(([name, value]) => {
    const sheet = createSheet(name);
    sheet._state.headers = [...value.headers];
    sheet._state.rows = value.rows.map(row => [...row]);
  });
  const context = vm.createContext({
    Date,
    SpreadsheetApp: { getActiveSpreadsheet: () => spreadsheet, flush() {} },
    console
  });
  vm.runInContext(fs.readFileSync('src/Insert_Parametros.gs', 'utf8'), context);
  function rows(name) {
    const state = sheets.get(name)._state;
    return state.rows.map(row => Object.fromEntries(state.headers.map((header, index) => [header, row[index]])));
  }
  return { context, sheets, rows };
}

test('insertIRS creates the full Tabela I matrix exactly once', () => {
  const b = bootstrapParametros();
  const first = b.context.insertIRS();
  const second = b.context.insertIRS();
  assert.deepEqual({ ...first }, { criadas: 60, atualizadas: 0 });
  assert.deepEqual({ ...second }, { criadas: 0, atualizadas: 0 });
  const rows = b.rows('Dim_IRS');
  assert.equal(rows.length, 60);
  const situacoes = new Set(rows.map(r => r.Situacao_Fiscal));
  assert.deepEqual([...situacoes].sort(), ['CAS_2T_0D', 'CAS_2T_1D', 'CAS_2T_2D', 'CAS_2T_3D', 'SOLT_0D']);
  assert.equal(rows.filter(r => r.Ano === 2026 && r.Categoria === 'A').length, 60);
});

test('insertIRS is inserted at the true next row even with pre-existing blank-looking rows', () => {
  const blankRows = Array.from({ length: 40 }, () => ['', '', '', '', '', '', '']);
  const b = bootstrapParametros({
    Dim_IRS: {
      headers: ['Ano', 'Categoria', 'Situacao_Fiscal', 'Rendimento_Min', 'Rendimento_Max', 'Taxa_Marginal_Pct', 'Parcela_Abater'],
      rows: blankRows
    }
  });
  const result = b.context.insertIRS();
  assert.equal(result.criadas, 60);
  const state = b.sheets.get('Dim_IRS')._state;
  assert.equal(state.rows[0][0], 2026);
  assert.equal(state.rows[0][2], 'SOLT_0D');
});

test('calcularIRS matches verified real-world examples for CAS_2T_2D', () => {
  const context = vm.createContext({ console, Date, Math, Object, Array, String, Number, parseFloat, parseInt, isNaN });
  vm.runInContext(fs.readFileSync('src/Insert_Parametros.gs', 'utf8'), context);
  vm.runInContext(fs.readFileSync('src/Code.gs', 'utf8'), context);
  const linhas = context._irsGerarLinhas().map(l => ({
    Ano: l[0], Categoria: l[1], Situacao_Fiscal: l[2],
    Rendimento_Min: l[3], Rendimento_Max: l[4], Taxa_Marginal_Pct: l[5], Parcela_Abater: l[6]
  }));
  context._sheetData = () => linhas;

  const a = context.calcularIRS(1360, 'CAS_2T_2D', 2026);
  assert.equal(a.taxaMarginal, 24.1);
  assert.equal(a.parcelaAbater, 236.19);
  assert.equal(a.taxaEfetiva, 6.73);

  const bb = context.calcularIRS(1500, 'CAS_2T_2D', 2026);
  assert.equal(bb.taxaMarginal, 24.1);
  assert.equal(bb.parcelaAbater, 236.19);
  assert.equal(bb.taxaEfetiva, 8.35);
});

test('calcularIRS applies the 3+ dependent marginal-rate reduction', () => {
  const context = vm.createContext({ console, Date, Math, Object, Array, String, Number, parseFloat, parseInt, isNaN });
  vm.runInContext(fs.readFileSync('src/Insert_Parametros.gs', 'utf8'), context);
  vm.runInContext(fs.readFileSync('src/Code.gs', 'utf8'), context);
  const linhas = context._irsGerarLinhas().map(l => ({
    Ano: l[0], Categoria: l[1], Situacao_Fiscal: l[2],
    Rendimento_Min: l[3], Rendimento_Max: l[4], Taxa_Marginal_Pct: l[5], Parcela_Abater: l[6]
  }));
  context._sheetData = () => linhas;

  const semDependentes = context.calcularIRS(1360, 'CAS_2T_0D', 2026);
  const tresDependentes = context.calcularIRS(1360, 'CAS_2T_3D', 2026);
  assert.equal(semDependentes.taxaMarginal, 24.1);
  assert.equal(tresDependentes.taxaMarginal, 23.1);
  assert.ok(tresDependentes.parcelaAbater > semDependentes.parcelaAbater);
});

test('CAS_1T and SOLT with dependents remain unseeded and safely return zero', () => {
  const context = vm.createContext({ console, Date, Math, Object, Array, String, Number, parseFloat, parseInt, isNaN });
  vm.runInContext(fs.readFileSync('src/Insert_Parametros.gs', 'utf8'), context);
  vm.runInContext(fs.readFileSync('src/Code.gs', 'utf8'), context);
  const linhas = context._irsGerarLinhas().map(l => ({
    Ano: l[0], Categoria: l[1], Situacao_Fiscal: l[2],
    Rendimento_Min: l[3], Rendimento_Max: l[4], Taxa_Marginal_Pct: l[5], Parcela_Abater: l[6]
  }));
  context._sheetData = () => linhas;
  assert.equal(context.calcularIRS(1360, 'CAS_1T_0D', 2026).taxaMarginal, 0);
  assert.equal(context.calcularIRS(1360, 'SOLT_1D', 2026).taxaMarginal, 0);
});
