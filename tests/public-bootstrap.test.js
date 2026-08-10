const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

function bootstrap(promptResults = [], initial = {}) {
  const sheets = new Map();
  const prompts = [...promptResults];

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
          setValue(value) { setValue(row, col, value); return this; },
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
  Object.entries(initial).forEach(([name,value]) => {
    const sheet=createSheet(name);
    sheet._state.headers=[...value.headers];
    sheet._state.rows=value.rows.map(row=>[...row]);
  });
  const context = {
    Date,
    SpreadsheetApp: {
      getActiveSpreadsheet: () => spreadsheet,
      getUi: () => ({
        ButtonSet: { OK_CANCEL: 'OK_CANCEL' },
        Button: { OK: 'OK' },
        prompt: () => {
          const result = prompts.shift();
          return {
            getSelectedButton: () => result === null ? 'CANCEL' : 'OK',
            getResponseText: () => result
          };
        },
        alert: () => {},
        createMenu: () => ({ addItem() { return this; }, addToUi() {} })
      }),
      Button: { OK: 'OK' },
      flush() {}
    },
    console
  };
  vm.createContext(context);
  vm.runInContext(fs.readFileSync('src/Insert_Categorias.gs', 'utf8'), context);
  vm.runInContext(fs.readFileSync('src/Insert_Parametros.gs', 'utf8'), context);

  function rows(name) {
    const state = sheets.get(name)._state;
    return state.rows.map(row => Object.fromEntries(state.headers.map((header, index) => [header, row[index]])));
  }
  return { context, sheets, rows };
}

test('Portugal defaults and opening balance are idempotent', () => {
  const b = bootstrap();
  const first = b.context.insertParametros(-125.50, 2026);
  const second = b.context.insertParametros(-125.50, 2026);
  const rows = b.rows('Dim_Parametros');
  assert.deepEqual(Object.fromEntries(rows.map(row => [row.Chave, row.Valor])), {
    TSU_EMP_PCT: 23.75,
    TSU_FUNC_PCT: 11,
    IVA_PCT: 23,
    DUC_PRAZO: 15,
    SALDO_INICIAL: -125.50,
    SALDO_INICIAL_ANO: 2026
  });
  assert.equal(rows.length, 6);
  assert.deepEqual({ ...first }, { criadas: 6, atualizadas: 0 });
  assert.deepEqual({ ...second }, { criadas: 0, atualizadas: 0 });
});

test('standard categories are inserted exactly once by id', () => {
  const b = bootstrap();
  b.context.insertCategorias();
  const second = b.context.insertCategorias();
  const rows = b.rows('Dim_Categorias');
  assert.equal(rows.length, new Set(rows.map(row => row.ID)).size);
  for (const id of ['contador', 'internet', 'telefone', 'salarios', 'duc', 'tsu_empresa', 'tsu_funcionario']) {
    assert.ok(rows.some(row => row.ID === id), `${id} em falta`);
  }
  assert.deepEqual({ ...second }, { criadas: 0, atualizadas: 0 });
});

test('category and parameter upserts update existing keys without duplicates', () => {
  const b = bootstrap();
  b.context.insertCategorias();
  b.context.insertParametros(10, 2025);
  b.sheets.get('Dim_Categorias')._state.rows.find(row => row[0] === 'internet')[1] = 'Nome antigo';
  b.sheets.get('Dim_Parametros')._state.rows.find(row => row[0] === 'IVA_PCT')[1] = 22;
  const categories = b.context.insertCategorias();
  const parameters = b.context.insertParametros(10, 2025);
  assert.equal(categories.atualizadas, 1);
  assert.equal(parameters.atualizadas, 1);
  assert.equal(b.rows('Dim_Categorias').filter(row => row.ID === 'internet').length, 1);
  assert.equal(b.rows('Dim_Parametros').filter(row => row.Chave === 'IVA_PCT').length, 1);
});

test('categorias are written at the true next row even with pre-existing blank-looking rows (formatting-pollution regression)', () => {
  const blankRows = Array.from({ length: 40 }, () => ['', '', '', '', '']);
  const b = bootstrap([], { Dim_Categorias: { headers: ['ID', 'Nome', 'Tipo', 'Subtipo', 'Ativa'], rows: blankRows } });
  const result = b.context.insertCategorias();
  assert.equal(result.criadas, 22);
  const state = b.sheets.get('Dim_Categorias')._state;
  assert.equal(state.rows[0][0], 'impostos_banco');
});

test('parametros are written at the true next row even with pre-existing blank-looking rows (formatting-pollution regression)', () => {
  const blankRows = Array.from({ length: 40 }, () => ['', '', '', '', '']);
  const b = bootstrap([], { Dim_Parametros: { headers: ['Chave', 'Valor', 'Descricao', 'Unidade', 'Atualizado_Em'], rows: blankRows } });
  const result = b.context.insertParametros(0, 2026);
  assert.equal(result.criadas, 6);
  const state = b.sheets.get('Dim_Parametros')._state;
  assert.equal(state.rows[0][0], 'TSU_EMP_PCT');
});

test('bootstrap inserts normalize canonical headers first and preserve extra data', () => {
  const p=bootstrap([], {Dim_Parametros:{headers:['Extra','Valor','Chave'],rows:[['keep',22,'IVA_PCT']]}});
  p.context.insertParametros(0,2026);
  const pState=p.sheets.get('Dim_Parametros')._state;
  assert.deepEqual(pState.headers.slice(0,5),['Chave','Valor','Descricao','Unidade','Atualizado_Em']);
  assert.equal(pState.rows.find(row=>row[0]==='IVA_PCT')[pState.headers.indexOf('Extra')],'keep');

  const c=bootstrap([], {Dim_Categorias:{headers:['Extra','Nome','ID'],rows:[['keep','Internet','internet']]}});
  c.context.insertCategorias();
  const cState=c.sheets.get('Dim_Categorias')._state;
  assert.deepEqual(cState.headers.slice(0,5),['ID','Nome','Tipo','Subtipo','Ativa']);
  assert.equal(cState.rows.find(row=>row[0]==='internet')[cState.headers.indexOf('Extra')],'keep');
});

test('parameter prompts accept zero and cancellation writes nothing', () => {
  const accepted = bootstrap(['0', '2026']);
  accepted.context.insertParametros();
  assert.equal(accepted.rows('Dim_Parametros').find(row => row.Chave === 'SALDO_INICIAL').Valor, 0);

  for (const promptResults of [[null], ['-10', null]]) {
    const cancelled = bootstrap(promptResults);
    const report = cancelled.context.insertParametros();
    assert.equal(report.cancelado, true);
    assert.equal(cancelled.sheets.size, 0);
  }
});

test('invalid parameter inputs are rejected before creating a sheet', () => {
  for (const [saldo, ano] of [['', 2026], ['x', 2026], [null, 2026], [true, 2026], [0, 1999], [0, 2101], [0, 2026.5]]) {
    const b = bootstrap();
    assert.throws(() => b.context.insertParametros(saldo, ano));
    assert.equal(b.sheets.size, 0);
  }
});
