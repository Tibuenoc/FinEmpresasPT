const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

const COLS=['ID','ID_Periodo','Mes_Nome','ID_Categoria','Categoria_Nome','Descricao','Valor','Data_Lancamento','Funcionario','Notas','Pago'];
class Sheet {
  constructor(){this.rows=[COLS.slice()];}
  getLastRow(){return this.rows.length;}
  getLastColumn(){return this.rows[0].length;}
  appendRow(r){this.rows.push(r.slice());}
  deleteRow(r){this.rows.splice(r-1,1);}
  getRange(r,c,nr=1,nc=1){
    const self=this;
    return {
      getValue:()=>self.rows[r-1][c-1],
      getValues:()=>self.rows.slice(r-1,r-1+nr).map(x=>x.slice(c-1,c-1+nc)),
      setValue:v=>{self.rows[r-1][c-1]=v;},
      setValues:vals=>{vals.forEach((row,i)=>row.forEach((v,j)=>{self.rows[r-1+i][c-1+j]=v;}));}
    };
  }
}

function load(){
  const despesas=new Sheet();
  const context=vm.createContext({console,Date,Math,Object,Array,String,Number,Boolean,parseFloat,parseInt,isNaN,SpreadsheetApp:{flush:()=>{}}});
  vm.runInContext(fs.readFileSync('src/Code.gs','utf8'),context);
  context._sheet=n=>{if(n==='Fact_Despesas') return despesas; throw new Error(n);};
  context._factData=n=>n==='Fact_Despesas'?despesas.rows.slice(1).map(r=>Object.fromEntries(COLS.map((h,i)=>[h,r[i]]))):[];
  context._nextId=()=>despesas.rows.length;
  context._recalcResumoMensal=()=>({});
  return {context,despesas};
}

test('supplier payment state is stored only in Fact_Despesas.Pago',()=>{
  const {context,despesas}=load();
  context._garantirDespesaPagamento({id:4,categoria:'Internet',fornecedor:'Fornecedor A',valorPadrao:50},2026,7,31);
  let row=despesas.rows.find(r=>r[9]==='pagamento:4');
  assert.equal(row[10],false);
  context.marcarPagamentoPago({pagamentoId:4,categoria:'Internet',fornecedor:'Fornecedor A',valor:55,ano:2026,mes:7,dia:31});
  row=despesas.rows.find(r=>r[9]==='pagamento:4');
  assert.equal(row[6],55);
  assert.equal(row[10],true);
  assert.equal(despesas.rows.filter(r=>r[9]==='pagamento:4').length,1);
});

test('supplier expense uses the canonical category id in monthly comparison',()=>{
  const {context,despesas}=load();
  context._garantirDespesaPagamento({id:8,categoria:'Contador',fornecedor:'Fornecedor A',valorPadrao:120},2026,7,8);
  const row=despesas.rows.find(r=>r[9]==='pagamento:8');
  assert.equal(row[3],'contador');
  assert.equal(row[4],'Contador');
});

test('existing generic supplier expense is migrated to its canonical category',()=>{
  const {context,despesas}=load();
  despesas.appendRow([1,'202607','Julho','pagamento_fixo','Contador','Fornecedor A — Contador',120,new Date(),'','pagamento:8',true]);
  context._garantirDespesaPagamento({id:8,categoria:'Contador',fornecedor:'Fornecedor A',valorPadrao:120},2026,7,8);
  const row=despesas.rows.find(r=>r[9]==='pagamento:8');
  assert.equal(row[3],'contador');
  assert.equal(row[10],true);
});

test('monthly comparison counts a legacy generic supplier expense by its category name',()=>{
  const {context}=load();
  const resumo=context._calcularResumoMensal('202607',{invoices:[],despesas:[{
    ID_Periodo:'202607',ID_Categoria:'pagamento_fixo',Categoria_Nome:'Contador',
    Valor:120,Pago:true
  }]});
  assert.equal(resumo.Contador,120);
});

test('monthly comparison classifies every supplier payment by its visible category',()=>{
  const {context}=load();
  const resumo=context._calcularResumoMensal('202608',{invoices:[],despesas:[
    {ID:1,ID_Periodo:'202608',ID_Categoria:'Software',Categoria_Nome:'Software',Notas:'pagamento:4',Valor:30,Pago:true},
    {ID:2,ID_Periodo:'202608',ID_Categoria:'Programas / SaaS',Categoria_Nome:'Programas / SaaS',Notas:'pagamento:8',Valor:20,Pago:true},
    {ID:3,ID_Periodo:'202608',ID_Categoria:'Taxa do Banco',Categoria_Nome:'Taxa do Banco',Notas:'pagamento:1',Valor:10,Pago:true}
  ]});
  assert.equal(resumo.Programas,50);
  assert.equal(resumo.ImpostosBanco,10);
  assert.equal(resumo.CustoTotal,60);
});

test('unmarking a supplier payment keeps the row and changes Pago to false',()=>{
  const {context,despesas}=load();
  context._garantirDespesaPagamento({id:4,categoria:'Internet',fornecedor:'Fornecedor A',valorPadrao:50},2026,7,31);
  context.marcarPagamentoPago({pagamentoId:4,categoria:'Internet',fornecedor:'Fornecedor A',valor:55,ano:2026,mes:7,dia:31});
  context.desmarcarPagamentoPago({pagamentoId:4,ano:2026,mes:7});
  assert.equal(despesas.rows.find(r=>r[9]==='pagamento:4')[10],false);
});

test('explicit Pago controls the state without category inference',()=>{
  const {context}=load();
  const rows=[
    {ID_Periodo:'202606',Categoria_Nome:'Contador',Notas:'custo_fixo',Valor:120,Pago:true},
    {ID_Periodo:'202606',Notas:'pagamento:4',Valor:44.44,Pago:false}
  ];
  const estado=context._encontrarPagamentoExistente(rows,'202606',4);
  assert.equal(estado.pago,false);
  assert.equal(estado.valorPago,44.44);
});

test('pending payment rows are excluded from financial cost',()=>{
  const {context}=load();
  const facts={salarios:[],despesas:[
    {ID_Periodo:'202607',Valor:90,Pago:false,Notas:'pagamento:1'},
    {ID_Periodo:'202607',Valor:30,Pago:true,Notas:'pagamento:2'},
    {ID_Periodo:'202607',Valor:10,Pago:'',Notas:'despesa_antiga'}
  ]};
  assert.equal(context._custoTotalPeriodo(facts,'202607').despesas,30);
});

test('legacy supplier placeholder with blank Pago is excluded from cost',()=>{
  const {context}=load();
  const facts={salarios:[],despesas:[
    {ID_Periodo:'202607',Categoria_Nome:'Internet',Valor:44.44,Pago:'',Notas:'pagamento:4'},
    {ID_Periodo:'202607',Categoria_Nome:'Restaurante',Valor:20,Pago:'',Notas:'budget'}
  ]};
  assert.equal(context._custoTotalPeriodo(facts,'202607').despesas,0);
});

test('automatic DUC and TSU state rows never duplicate salary costs',()=>{
  const {context}=load();
  const facts={salarios:[{ID_Periodo:'202607',Custo_Total_Empresa:990,TSU_Func_Valor:88,IRS_Valor:44.44}],despesas:[
    {ID_Periodo:'202607',Valor:44.44,Pago:true,Notas:'obrigacao_auto:DUC'},
    {ID_Periodo:'202607',Valor:190,Pago:true,Notas:'obrigacao_auto:TSU_EMP'},
    {ID_Periodo:'202607',Valor:88,Pago:true,Notas:'obrigacao_auto:TSU_FUNC'}
  ]};
  const result=context._custoTotalPeriodo(facts,'202607');
  assert.equal(result.despesas,0);
  assert.equal(result.custoTotal,0);
});

test('supplier payment rejects negative edited value',()=>{
  const {context}=load();
  context._garantirDespesaPagamento({id:4,categoria:'Internet',fornecedor:'Fornecedor A',valorPadrao:50},2026,7,31);
  assert.throws(()=>context.marcarPagamentoPago({pagamentoId:4,categoria:'Internet',fornecedor:'Fornecedor A',valor:-1,ano:2026,mes:7,dia:31}),/não negativo/);
});
test('runtime não depende da factual legada de status',()=>{
  const source=fs.readFileSync('src/Code.gs','utf8');
  assert.doesNotMatch(source,/getSheetByName\('Fact_Pagamentos_Status'\)/);
});
