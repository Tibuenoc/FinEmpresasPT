const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

class Sheet {
  constructor(rows) { this.rows = rows.map(r => r.slice()); }
  getLastRow() { return this.rows.length; }
  getLastColumn() { return Math.max(...this.rows.map(r => r.length)); }
  getDataRange() { return {getValues:()=>this.rows.map(r=>r.slice())}; }
  getRange(r,c,nr=1,nc=1) {
    const self=this;
    return {
      getValue:()=>self.rows[r-1][c-1],
      getValues:()=>self.rows.slice(r-1,r-1+nr).map(x=>x.slice(c-1,c-1+nc)),
      setValue:v=>{self.rows[r-1][c-1]=v;return this;},
      setValues:vals=>{vals.forEach((row,i)=>row.forEach((v,j)=>{self.rows[r-1+i][c-1+j]=v;}));return this;}
    };
  }
  appendRow(row) { this.rows.push(row.slice()); }
  deleteRow(r) { this.rows.splice(r-1,1); }
}

function fixture() {
  const sheets={
    Fact_Reembolsos:new Sheet([
      ['ID','Descricao','Valor','ID_Categoria','Categoria_Nome','Funcionario','Data_Solicitacao','Status','Data_Pagamento','Notas','Tipo','Data_Prevista'],
      [1,'Reembolso de teste',25,'hotel','Hotéis','funcionario_a',new Date('2026-08-01'),'Pendente','','fixture_teste','Reembolso','']
    ]),
    Fact_Despesas:new Sheet([['ID','ID_Periodo','Mes_Nome','ID_Categoria','Categoria_Nome','Descricao','Valor','Data_Lancamento','Funcionario','Notas','Pago']]),
    Dim_Categorias:new Sheet([['ID','Nome','Tipo','Subtipo','Ativa'],['hotel','Hotéis','Despesa','',true],['off','Inativa','Despesa','',false]])
  };
  const context=vm.createContext({console,Date,Math,Object,Array,String,Number,Boolean,parseFloat,parseInt,isNaN,
    SpreadsheetApp:{getActiveSpreadsheet:()=>({getSheetByName:n=>sheets[n]}),flush:()=>{}}});
  vm.runInContext(fs.readFileSync('src/Code.gs','utf8'),context);
  context._recalcResumoMensal=()=>({});
  return {context,sheets};
}

test('future expenses are separated from reimbursements and expose planned date',()=>{
  const {context}=fixture();
  context.registarDespesaFutura({descricao:'Seguro anual',valor:70,categoriaId:'hotel',dataPrevista:'2026-09-15',notas:'planeada'});
  assert.equal(context.getReembolsos().length,1);
  const futuras=context.getDespesasFuturas();
  assert.equal(futuras.length,1);
  assert.equal(futuras[0].descricao,'Seguro anual');
  assert.match(futuras[0].dataPrevista,/^2026-09-15/);
});

test('future expense can be edited and deleted',()=>{
  const {context}=fixture();
  const criada=context.registarDespesaFutura({descricao:'Seguro',valor:70,categoriaId:'hotel',dataPrevista:'2026-09-15'});
  context.atualizarDespesaFutura({id:criada.id,descricao:'Seguro anual',valor:75,categoriaId:'hotel',dataPrevista:'2026-10-01',notas:'revista'});
  const atual=context.getDespesasFuturas()[0];
  assert.equal(atual.descricao,'Seguro anual');
  assert.equal(atual.valor,75);
  assert.match(atual.dataPrevista,/^2026-10-01/);
  context.removerDespesaFutura(criada.id);
  assert.equal(context.getDespesasFuturas().length,0);
});

test('paying a future expense writes one paid definitive expense and removes pending row',()=>{
  const {context,sheets}=fixture();
  const criada=context.registarDespesaFutura({descricao:'Seguro',valor:70,categoriaId:'hotel',dataPrevista:'2026-09-15'});
  const first=context.marcarDespesaFuturaPaga({id:criada.id,dataPagamento:'2026-09-20'});
  const second=context.marcarDespesaFuturaPaga({id:criada.id,dataPagamento:'2026-09-20'});
  const definitivas=sheets.Fact_Despesas.rows.filter(r=>r[9]===`despesa_futura:${criada.id}`);
  assert.equal(first.ok,true);
  assert.equal(second.jaProcessado,true);
  assert.equal(definitivas.length,1);
  assert.equal(definitivas[0][3],'hotel');
  assert.equal(definitivas[0][10],true);
  assert.equal(context.getDespesasFuturas().length,0);
});

test('future expense rejects negative values and inactive categories',()=>{
  const {context}=fixture();
  assert.throws(()=>context.registarDespesaFutura({descricao:'X',valor:-1,categoriaId:'hotel',dataPrevista:'2026-09-15'}),/não negativo/);
  assert.throws(()=>context.registarDespesaFutura({descricao:'X',valor:1,categoriaId:'off',dataPrevista:'2026-09-15'}),/Categoria inválida/);
});

test('direct paid expense validates value and active category and writes Pago true',()=>{
  const {context,sheets}=fixture();
  assert.throws(()=>context.registarDespesa({descricao:'X',valor:-1,categoriaId:'hotel'}),/não negativo/);
  assert.throws(()=>context.registarDespesa({descricao:'X',valor:1,categoriaId:'off'}),/Categoria inválida/);
  context.registarDespesa({descricao:'Hotel',valor:60,categoriaId:'hotel',data:'2026-08-06'});
  assert.equal(sheets.Fact_Despesas.rows[1][4],'Hotéis');
  assert.equal(sheets.Fact_Despesas.rows[1][10],true);
});
