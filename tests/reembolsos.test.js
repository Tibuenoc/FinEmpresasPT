const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

class Sheet {
  constructor(rows) { this.rows = rows.map(r => r.slice()); }
  getLastRow() { return this.rows.length; }
  getLastColumn() { return this.rows[0].length; }
  getDataRange() { return { getValues: () => this.rows.map(r => r.slice()) }; }
  getRange(r, c, nr, nc) {
    return {
      getValue: () => this.rows[r - 1][c - 1],
      getValues: () => this.rows.slice(r - 1, r - 1 + nr).map(x => x.slice(c - 1, c - 1 + nc)),
      setValue: value => { this.rows[r - 1][c - 1] = value; return this; }
    };
  }
  appendRow(row) { this.rows.push(row.slice()); return this; }
  deleteRow(r) { this.rows.splice(r - 1, 1); }
}

function fixture({onLock} = {}) {
  const lockEvents = [];
  const sheets = {
    Fact_Reembolsos: new Sheet([
      ['ID','Descricao','Valor','ID_Categoria','Categoria_Nome','Funcionario','Data_Solicitacao','Status','Data_Pagamento','Notas','Tipo','Data_Prevista'],
      [7,'Hotel',70,'hotel','Hotéis','funcionario_a',new Date('2026-07-20'),'Pendente','','fixture_teste','Reembolso','']
    ]),
    Fact_Despesas: new Sheet([['ID','ID_Periodo','Mes_Nome','ID_Categoria','Categoria_Nome','Descricao','Valor','Data_Lancamento','Funcionario','Notas']]),
    Dim_Categorias: new Sheet([['ID','Nome','Tipo','Subtipo','Ativa'],['hotel','Hotéis','Despesa','',true]])
  };
  Object.values(sheets).forEach(sheet => { sheet._lockEvents = lockEvents; });
  const originalAppend = Sheet.prototype.appendRow;
  Object.values(sheets).forEach(sheet => {
    sheet.appendRow = function(row) { lockEvents.push('append:' + row[0]); return originalAppend.call(this, row); };
  });
  const context = vm.createContext({console, Date, Math, Object, Array, String, Number, parseFloat, parseInt, isNaN,
    LockService:{getDocumentLock:()=>({
      waitLock:()=>{lockEvents.push('wait');if(onLock)onLock(sheets);},
      releaseLock:()=>lockEvents.push('release')
    })},
    SpreadsheetApp:{getActiveSpreadsheet:()=>({getSheetByName:n=>sheets[n]}),flush:()=>{}}});
  vm.runInContext(fs.readFileSync('src/Code.gs','utf8'), context);
  context._recalcResumoMensal = () => ({});
  return {context, sheets, lockEvents};
}

test('edits pending reimbursement value and category', () => {
  const {context} = fixture();
  const result = context.atualizarReembolso({id:7,valor:75,categoriaId:'hotel',categoriaNome:'Hotéis'});
  assert.equal(result.ok, true);
  assert.equal(result.pendentes[0].valor, 75);
  assert.equal(result.pendentes[0].categoriaNome, 'Hotéis');
});

test('pending reimbursements return browser-safe date strings', () => {
  const {context} = fixture();
  const row = context.getReembolsos()[0];
  assert.equal(typeof row.dataSolicitacao, 'string');
  assert.match(row.dataSolicitacao, /^2026-07-20T/);
});

test('paying reimbursement twice creates one expense', () => {
  const {context,sheets} = fixture();
  assert.equal(context.marcarReembolsado({id:7,dataPagamento:'2026-07-31'}).ok, true);
  assert.equal(context.marcarReembolsado({id:7,dataPagamento:'2026-07-31'}).jaProcessado, true);
  assert.equal(sheets.Fact_Despesas.rows.filter(r => r[9] === 'reembolso:7').length, 1);
  assert.equal(sheets.Fact_Despesas.rows.find(r => r[9] === 'reembolso:7')[10], true);
});

test('retry removes reimbursement source left after definitive expense was written',()=>{
  const {context,sheets}=fixture();
  sheets.Fact_Despesas.rows.push([1,'202607','Julho','hotel','Hotéis','Reembolso: Hotel',70,new Date(),'funcionario_a','reembolso:7',true]);
  const result=context.marcarReembolsado({id:7,dataPagamento:'2026-07-31'});
  assert.equal(result.jaProcessado,true);
  assert.equal(context.getReembolsos().length,0);
});

test('reimbursement ids are allocated and appended while the document lock is held', () => {
  const {context,lockEvents}=fixture();
  const result=context.registarReembolso({descricao:'Táxi',valor:10,categoriaId:'hotel',categoriaNome:'Hotéis'});
  assert.equal(result.id,8);
  assert.ok(lockEvents.indexOf('wait') < lockEvents.indexOf('append:8'));
  assert.ok(lockEvents.indexOf('append:8') < lockEvents.indexOf('release'));
});

test('marking a reimbursement rechecks the definitive expense after acquiring the lock', () => {
  const {context,sheets,lockEvents}=fixture({onLock:current=>{
    current.Fact_Despesas.rows.push([1,'202607','Julho','hotel','Hotéis','Reembolso: Hotel',70,new Date(),'funcionario_a','reembolso:7',true]);
  }});
  const result=context.marcarReembolsado({id:7,dataPagamento:'2026-07-31'});
  assert.equal(result.jaProcessado,true);
  assert.equal(sheets.Fact_Despesas.rows.filter(r=>r[9]==='reembolso:7').length,1);
  assert.deepEqual(lockEvents.filter(event=>event==='wait'||event==='release'),['wait','release']);
});
