const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

function loadCodeWithParams(params) {
  const context = vm.createContext({ console, Date, Math, Object, Array, String, Number, parseFloat, parseInt, isNaN });
  vm.runInContext(fs.readFileSync('src/Code.gs', 'utf8'), context);
  context._sheetData = () => params;
  return context;
}

test('company identity reads NOME_EMPRESA and trims whitespace', () => {
  const c = loadCodeWithParams([{ Chave: 'NOME_EMPRESA', Valor: '  Empresa Exemplo  ' }]);
  assert.deepEqual(JSON.parse(JSON.stringify(c.getIdentidadeEmpresa())), { nome: 'Empresa Exemplo' });
});

test('company identity falls back safely when configuration is absent', () => {
  const c = loadCodeWithParams([]);
  assert.deepEqual(JSON.parse(JSON.stringify(c.getIdentidadeEmpresa())), { nome: 'Minha Empresa' });
});
