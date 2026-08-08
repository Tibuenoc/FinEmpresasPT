const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

test('runtime público contém apenas arquivos Apps Script permitidos', () => {
  const files = fs.readdirSync('src').sort();
  assert.deepEqual(files, ['Code.gs','Insert_Categorias.gs','Insert_Parametros.gs','Setup.gs','appsscript.json','index.html']);
});

test('public tree excludes internal superpowers planning documents', () => {
  const root=path.join('docs','superpowers');
  const files=[];
  const visit=dir=>{if(!fs.existsSync(dir))return;for(const entry of fs.readdirSync(dir,{withFileTypes:true})){
    const full=path.join(dir,entry.name);if(entry.isDirectory())visit(full);else files.push(full);
  }};
  visit(root);
  assert.deepEqual(files,[]);
});

test('web output keeps the platform default frame protection', () => {
  const vm = require('node:vm');
  const calls = [];
  const output = {setTitle(){return this;},addMetaTag(){return this;},setXFrameOptionsMode(mode){calls.push(mode);return this;}};
  const context = vm.createContext({HtmlService:{createHtmlOutputFromFile:()=>output,XFrameOptionsMode:{ALLOWALL:'ALLOWALL'}}});
  vm.runInContext(fs.readFileSync(path.join('src','Code.gs'),'utf8'),context);
  context.doGet();
  assert.deepEqual(calls,[]);
});

test('configuração local do clasp nunca é versionada', () => {
  const ignore = fs.readFileSync('.gitignore','utf8');
  assert.match(ignore, /^\.clasp\.json$/m);
  assert.match(ignore, /^\.clasprc\.json$/m);
});

test('allowlist de deploy do clasp é relativa ao rootDir src', () => {
  const clasp = JSON.parse(fs.readFileSync('.clasp.json.example', 'utf8'));
  const entries = fs.readFileSync('.claspignore', 'utf8').trim().split(/\r?\n/);
  assert.equal(clasp.rootDir, 'src');
  assert.equal(clasp.scriptId, 'COLOQUE_AQUI_O_ID_DO_SEU_APPS_SCRIPT');
  assert.deepEqual(entries, [
    '**/*',
    '!Code.gs',
    '!Insert_Categorias.gs',
    '!Insert_Parametros.gs',
    '!index.html',
    '!Setup.gs',
    '!appsscript.json'
  ]);
});
