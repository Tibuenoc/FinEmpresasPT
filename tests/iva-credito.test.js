const test=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');

function load(extra=''){
  class FixedDate extends Date { constructor(...args){super(...(args.length?args:['2026-08-07T12:00:00Z']));} }
  const c=vm.createContext({console,Date:FixedDate,Math,Object,Array,String,Number,Boolean,parseFloat,parseInt,isNaN,Set,Map});
  vm.runInContext(fs.readFileSync('src/Code.gs','utf8')+'\n'+extra,c);
  return c;
}

test('quarterly VAT credit recognizes AAAAT# instead of treating it as a month',()=>{
  const c=load();
  const creditos=[{Periodo:'2026T1',Tipo:'trimestral',Valor_Credito:100}];
  assert.equal(c._creditoIVATrimestre('2026T1',creditos),100);
  assert.equal(c._creditoIVATrimestre('2026T2',creditos),0);
});

test('unused VAT credit carries into the following quarter',()=>{
  const c=load(`
    _factData = nome => nome==='Fact_Invoices' ? [
      {ID_Periodo:'202605',IVA_Valor:200,Total_Invoice:1000},
      {ID_Periodo:'202606',IVA_Valor:250,Total_Invoice:1200}
    ] : [];
    _sheetData = nome => nome==='Dim_IVA_Credito' ? [
      {ID:1,Periodo:'2026T1',Tipo:'trimestral',Valor_Credito:100,Notas:''}
    ] : [];
  `);
  const iva=c.getIVAResumo();
  assert.equal(iva.anterior.id,'2026T1');
  assert.equal(iva.anterior.credito,100);
  assert.equal(iva.anterior.saldoCredito,100);
  assert.equal(iva.aDeclarar.id,'2026T2');
  assert.equal(iva.aDeclarar.creditoTransportado,100);
  assert.equal(iva.aDeclarar.credito,100);
  assert.equal(iva.aDeclarar.devido,450);
  assert.equal(iva.aDeclarar.aReportar,350);
});
