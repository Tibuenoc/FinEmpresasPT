const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

function workbook(initial = {}) {
  const sheets = new Map();
  function createSheet(name, headers = []) {
    const state = { name, headers: [...headers], rows: [], formats: [] };
    function cellValue(row, col) {
      if (row === 1) return state.headers[col - 1] === undefined ? '' : state.headers[col - 1];
      const values = state.rows[row - 2] || [];
      const value = values[col - 1];
      return value === undefined ? '' : value;
    }
    function setCellValue(row, col, value) {
      if (row === 1) {
        state.headers[col - 1] = value;
        return;
      }
      const values = state.rows[row - 2] || [];
      values[col - 1] = value;
      state.rows[row - 2] = values;
    }
    const sheet = {
      getName: () => name,
      getLastColumn: () => state.headers.length,
      getLastRow: () => state.headers.length ? Math.max(1, state.rows.length + 1) : 0,
      getMaxRows: () => 1000,
      setFrozenRows: () => sheet,
      appendRow(row) { state.rows.push([...row]); return sheet; },
      getRange(row, col, rows = 1, cols = 1) {
        return {
          getValues: () => Array.from({ length: rows }, (_, rowOffset) =>
            Array.from({ length: cols }, (_, colOffset) => cellValue(row + rowOffset, col + colOffset))
          ),
          setValue(value) { setCellValue(row, col, value); return this; },
          setValues(values) {
            values.forEach((valueRow, rowOffset) => valueRow.forEach((value, colOffset) => {
              setCellValue(row + rowOffset, col + colOffset, value);
            }));
            return this;
          },
          setNumberFormat(format) { state.formats.push({ col, format }); return this; },
          clearContent() {
            for (let rowOffset = 0; rowOffset < rows; rowOffset++) {
              for (let colOffset = 0; colOffset < cols; colOffset++) setCellValue(row + rowOffset, col + colOffset, '');
            }
            return this;
          },
          setDataValidation() { return this; },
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
  Object.entries(initial).forEach(([name, value]) => {
    const sheet = createSheet(name, Array.isArray(value) ? value : value.headers);
    if (!Array.isArray(value)) sheet._state.rows = value.rows.map(row => [...row]);
  });
  const ss = {
    getSheetByName: name => sheets.get(name) || null,
    insertSheet: name => createSheet(name),
    getSheets: () => [...sheets.values()],
    deleteSheet: sheet => { sheets.delete(sheet.getName()); }
  };
  return { ss, sheets };
}

function load(wb, { promptResults = ['Empresa de Teste, Lda.', '0', '2026'] } = {}) {
  const prompts = [...promptResults];
  const insertCalls = { categorias: 0, parametros: [] };
  const context = {
    insertCategorias: () => {
      insertCalls.categorias += 1;
      return { criadas: 22, atualizadas: 0 };
    },
    insertParametros: (saldo, ano) => {
      insertCalls.parametros.push([saldo, ano]);
      return { criadas: 6, atualizadas: 0 };
    },
    insertIRS: () => {
      insertCalls.irs = (insertCalls.irs || 0) + 1;
      return { criadas: 60, atualizadas: 0 };
    },
    SpreadsheetApp: {
      getActiveSpreadsheet: () => wb.ss,
      getUi: () => ({
        ButtonSet: { OK_CANCEL: 'OK_CANCEL' },
        Button: { OK: 'OK' },
        prompt: () => {
          const promptResult = prompts.shift();
          return {
            getSelectedButton: () => promptResult === null ? 'CANCEL' : 'OK',
            getResponseText: () => promptResult
          };
        },
        alert: () => {},
        createMenu: () => ({ addItem() { return this; }, addToUi() {} })
      }),
      Button: { OK: 'OK' },
      flush() {},
      newDataValidation: () => ({ requireValueInList() { return this; }, requireCheckbox() { return this; }, setAllowInvalid() { return this; }, build() { return {}; } })
    },
    console
  };
  vm.createContext(context);
  vm.runInContext(fs.readFileSync('src/Setup.gs', 'utf8'), context);
  context._insertCalls = insertCalls;
  return context;
}

test('canonical schema contains complete cash-control factual columns', () => {
  const wb = workbook();
  const c = load(wb);
  const schema = c._schemaPlanilha();
  assert.deepEqual(Array.from(schema.Fact_Invoices.headers).slice(-2), ['Recebido', 'Data_Recebimento']);
  assert.deepEqual(Array.from(schema.Fact_Despesas.headers).slice(-1), ['Pago']);
  assert.equal(schema.Fact_Salarios.headers[28], 'IRS_Valor');
  assert.equal(schema.Fact_Salarios.headers.at(-1), 'Desconto');
  assert.equal(Object.prototype.hasOwnProperty.call(schema, 'Dim_Tempo'), false);
  for (const legacy of ['Fact_Pagamentos_Status','Fact_Saldo','Resumo']) {
    assert.equal(Object.prototype.hasOwnProperty.call(schema, legacy), false);
  }
});

test('setup creates missing sheets without inserting factual rows', () => {
  const wb = workbook();
  const c = load(wb);
  const report = c.setupPlanilha('Empresa de Teste, Lda.', 0, 2026);
  assert.ok(report.criadas.includes('Fact_Invoices'));
  assert.deepEqual(wb.sheets.get('Fact_Invoices')._state.headers, Array.from(c._schemaPlanilha().Fact_Invoices.headers));
  assert.equal(wb.sheets.get('Fact_Invoices').getLastRow(), 1);
});

test('setup puts canonical headers first, preserves extra columns and their data, and is idempotent', () => {
  const wb = workbook({ Fact_Despesas: {
    headers: ['Coluna_Manual', 'Valor', 'ID'],
    rows: [['preservar', 42, 9]]
  } });
  const c = load(wb);
  c.setupPlanilha('Empresa de Teste, Lda.', 0, 2026);
  const state = wb.sheets.get('Fact_Despesas')._state;
  const afterFirst = [...state.headers];
  c.setupPlanilha('Empresa de Teste, Lda.', 0, 2026);
  const canonical = Array.from(c._schemaPlanilha().Fact_Despesas.headers);
  assert.deepEqual(afterFirst.slice(0, canonical.length), canonical);
  assert.deepEqual(afterFirst.slice(canonical.length), ['Coluna_Manual']);
  assert.deepEqual(state.headers, afterFirst);
  assert.equal(state.rows[0][afterFirst.indexOf('ID')], 9);
  assert.equal(state.rows[0][afterFirst.indexOf('Valor')], 42);
  assert.equal(state.rows[0][afterFirst.indexOf('Coluna_Manual')], 'preservar');
  assert.equal(new Set(afterFirst).size, afterFirst.length);
});

test('setup restores canonical headers in place after the whole sheet was cleared', () => {
  const wb = workbook({ Fact_Despesas: Array(11).fill('') });
  const c = load(wb);
  c.setupPlanilha('Empresa de Teste, Lda.', 0, 2026);
  assert.deepEqual(wb.sheets.get('Fact_Despesas')._state.headers,
    Array.from(c._schemaPlanilha().Fact_Despesas.headers));
});

test('setup stores the selected company name exactly once', () => {
  const wb = workbook();
  const c = load(wb);
  c.setupPlanilha('Empresa Exemplo, Lda.', 0, 2026);
  c.setupPlanilha('Empresa Exemplo, Lda.', 0, 2026);
  const rows = wb.sheets.get('Dim_Parametros')._state.rows;
  const names = rows.filter(r => r[0] === 'NOME_EMPRESA');
  assert.equal(names.length, 1);
  assert.equal(names[0][1], 'Empresa Exemplo, Lda.');
});

test('empty default Sheet1 is removed after setup creates the schema', () => {
  const wb = workbook({ Sheet1: [] });
  const c = load(wb);
  c.setupPlanilha('Empresa de Teste, Lda.', 0, 2026);
  assert.equal(wb.sheets.has('Sheet1'), false);
});

test('Sheet1 is preserved if it already has content', () => {
  const wb = workbook({ Sheet1: { headers: ['Notas'], rows: [['algo importante']] } });
  const c = load(wb);
  c.setupPlanilha('Empresa de Teste, Lda.', 0, 2026);
  assert.equal(wb.sheets.has('Sheet1'), true);
});

test('cancelled company prompt does not create partial structure', () => {
  const wb = workbook();
  const c = load(wb, { promptResults: [null] });
  const report = c.setupPlanilha();
  assert.equal(report.cancelado, true);
  assert.equal(wb.sheets.size, 0);
});

test('blank explicit company name is rejected before creating sheets', () => {
  const wb = workbook();
  const c = load(wb);
  assert.throws(() => c.setupPlanilha('   ', 0, 2026), /nome da empresa/i);
  assert.equal(wb.sheets.size, 0);
});

test('setup accepts zero opening balance and includes insert reports', () => {
  const wb = workbook();
  const c = load(wb);
  const report = c.setupPlanilha('Empresa Zero', 0, 2026);
  assert.deepEqual(c._insertCalls.parametros, [[0, 2026]]);
  assert.equal(c._insertCalls.categorias, 1);
  assert.deepEqual({ ...report.inserts.categorias }, { criadas: 22, atualizadas: 0 });
  assert.deepEqual({ ...report.inserts.parametros }, { criadas: 6, atualizadas: 0 });
});

test('setup accepts a negative opening balance', () => {
  const wb = workbook();
  const c = load(wb);
  c.setupPlanilha('Empresa Negativa', -125.50, 2026);
  assert.deepEqual(c._insertCalls.parametros, [[-125.50, 2026]]);
});

test('invalid opening balance is rejected before creating sheets', () => {
  for (const saldo of ['', 'não-numérico', Infinity, null, true]) {
    const wb = workbook();
    const c = load(wb);
    assert.throws(() => c.setupPlanilha('Empresa', saldo, 2026), /saldo inicial/i);
    assert.equal(wb.sheets.size, 0);
    assert.equal(c._insertCalls.categorias, 0);
  }
});

test('invalid opening year is rejected before creating sheets', () => {
  for (const ano of [1999, 2101, 2026.5, 'não-numérico']) {
    const wb = workbook();
    const c = load(wb);
    assert.throws(() => c.setupPlanilha('Empresa', 0, ano), /ano.*2000.*2100/i);
    assert.equal(wb.sheets.size, 0);
    assert.equal(c._insertCalls.categorias, 0);
  }
});

test('cancelling any setup prompt leaves the workbook untouched', () => {
  for (const promptResults of [
    [null],
    ['Empresa', null],
    ['Empresa', '-125.50', null]
  ]) {
    const wb = workbook();
    const c = load(wb, { promptResults });
    const report = c.setupPlanilha();
    assert.equal(report.cancelado, true);
    assert.equal(wb.sheets.size, 0);
    assert.equal(c._insertCalls.categorias, 0);
    assert.deepEqual(c._insertCalls.parametros, []);
  }
});
