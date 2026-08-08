const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');

test('README documents both supported installation paths', () => {
  const readme = fs.readFileSync('README.md', 'utf8');
  for (const section of [
    '## Pré-requisitos', '## Instalação manual', '## Instalação com clasp',
    '## Executar o Setup', '## Publicar como aplicativo da Web',
    '## Atualizar a aplicação', '## Solução de problemas', '## Segurança dos dados'
  ]) assert.match(readme, new RegExp(section.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')));
  assert.match(readme, /setupPlanilha/);
  assert.match(readme, /clasp push/);
});

test('interactive HTML guide is standalone and includes installation controls', () => {
  const html = fs.readFileSync('docs/instalacao.html', 'utf8');
  assert.match(html, /<!doctype html>/i);
  assert.match(html, /localStorage/);
  assert.match(html, /navigator\.clipboard/);
  assert.match(html, /Instalação manual/i);
  assert.match(html, /Instalação com clasp/i);
  assert.doesNotMatch(html, /<script[^>]+src=|<link[^>]+href=["']https?:/i);
});
