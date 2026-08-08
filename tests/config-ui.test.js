const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');

const source = fs.readFileSync('src/index.html', 'utf8');

test('remove a rota e o item lateral catparams', () => {
  assert.doesNotMatch(source, /navTo\('catparams'\)/);
  assert.doesNotMatch(source, /catparams\s*:\s*renderCatParams/);
  assert.doesNotMatch(source, /function renderCatParams\s*\(/);
});

test('Configurações contém as quatro abas finais', () => {
  assert.match(source, /cfgTab\('funcionarios'/);
  assert.match(source, /cfgTab\('parametros'/);
  assert.match(source, /cfgTab\('categorias'/);
  assert.match(source, /cfgTab\('factuais'/);
  assert.match(source, />👤 Funcionários</);
  assert.match(source, />⚙️ Parâmetros Globais</);
  assert.match(source, />🏷️ Categorias</);
  assert.match(source, />🗃️ Gerenciar Factuais</);
  assert.doesNotMatch(source, />🧳 Ajudas de Custo</);
});

test('parâmetros e categorias usam os títulos aprovados', () => {
  assert.match(source, /➕ Criar \/ Atualizar Parâmetro/);
  assert.match(source, /<h2>⚙️ Parâmetros<\/h2>/);
  assert.match(source, /➕ Criar Categoria/);
  assert.match(source, /<h2>🏷️ Categorias<\/h2>/);
  assert.doesNotMatch(source, /Parâmetros \(Dim_Parametros\)/);
});

test('Funcionários possui formulário inline de criação', () => {
  assert.match(source, /<h2>➕ Adicionar Funcionário<\/h2>/);
  assert.match(source, /function _cfgAdicionarFuncionario\s*\(/);
  assert.match(source, /gs\('adicionarFuncionario'/);
});
