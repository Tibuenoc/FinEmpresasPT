const test=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');

function load(){
  const c=vm.createContext({console,Date,Math,Object,Array,String,Number,parseFloat,parseInt,isNaN});
  vm.runInContext(fs.readFileSync('src/Code.gs','utf8'),c);
  return c;
}

test('salary factual recalculation derives automatic fields',()=>{
  const c=load();
  const row={Salario_Base:800,Dias_Trabalhados:10,Dias_Base:10,AC_Inter_Dias:2,AC_Naci_Dias:1,KM:10,IRS_Pct:5,Desconto:40};
  const r=c._recalcularLinhaSalario(row,{TSU_EMP_PCT:23.75,TSU_FUNC_PCT:11,KM_RATE:0.5,SUB_ALIM_RATE:4,AC_INTER_RATE:30,AC_NACI_RATE:20});
  assert.equal(r.SubAlim_Dias,10);
  assert.equal(r.SubAlim_Total,40);
  assert.equal(r.IRS_Valor,40);
  assert.equal(r.AC_Inter_Total,60);
  assert.equal(r.AC_Naci_Total,20);
  assert.equal(r.KM_Total,5);
  assert.equal(r.Salario_Bruto,800);
  assert.equal(r.Salario_Liquido,632);
});

test('salary factual keeps meal and allowances outside employee net salary',()=>{
  const c=load();
  const r=c._recalcularLinhaSalario({Salario_Base:800,Dias_Trabalhados:10,Dias_Base:10,
    AC_Inter_Dias:1,AC_Naci_Dias:1,KM:10,IRS_Pct:5,Desconto:0},
    {TSU_EMP_PCT:23.75,TSU_FUNC_PCT:11,KM_RATE:0.5,SUB_ALIM_RATE:4,AC_INTER_RATE:30,AC_NACI_RATE:20});
  assert.equal(r.IRS_Valor,40);
  assert.equal(r.Salario_Liquido,672);
  assert.equal(r.SubAlim_Total,40);
  assert.equal(r.Outros_Nao_Trib,55);
});

test('factual type whitelist rejects unknown sheets',()=>{
  const c=load();
  assert.throws(()=>c.getFactuaisGerenciaveis({tipo:'Fact_Invoices',ano:2026,mes:7}),/Tipo de factual inválido/);
});

test('recent factual window includes current and previous two months',()=>{
  const c=load();
  assert.deepEqual(Array.from(c._ultimosPeriodos(2026,7,3)),['202607','202606','202605']);
  assert.deepEqual(Array.from(c._ultimosPeriodos(2026,1,3)),['202601','202512','202511']);
});

test('factual query returns only the selected month',()=>{
  const c=load();
  const rows=[
    ['ID','ID_Periodo','Mes_Nome','ID_Categoria','Categoria_Nome','Descricao','Valor','Data_Lancamento','Funcionario','Notas','Pago'],
    [1,'202605','Maio','x','X','Antiga',10,new Date(),'','',true],
    [2,'202606','Junho','x','X','Selecionada',20,new Date(),'','',true],
    [3,'202607','Julho','x','X','Futura',30,new Date(),'','',true]
  ];
  const sheet={getLastRow:()=>rows.length,getRange:(r,col,nr,nc)=>({getValues:()=>rows.slice(r-1,r-1+nr).map(x=>x.slice(col-1,col-1+nc))})};
  c._sheet=()=>sheet;
  const result=c.getFactuaisGerenciaveis({tipo:'Fact_Despesas',ano:2026,mes:6,limite:50});
  assert.deepEqual(Array.from(result.periodos),['202606']);
  assert.deepEqual(Array.from(result.linhas,r=>r.ID),[2]);
});

test('client serialization removes Date objects recursively',()=>{
  const c=load();
  const result=c._serializarParaCliente({data:new Date('2026-07-31T12:00:00Z'),nested:[{quando:new Date('2026-06-01T00:00:00Z')}]});
  assert.equal(typeof result.data,'string');
  assert.equal(typeof result.nested[0].quando,'string');
  assert.equal(result.data,'2026-07-31T12:00:00.000Z');
});

test('editing salary factual synchronizes its expense components including paid rows',()=>{
  const c=load();
  const row={ID:19,ID_Periodo:'202607',Mes_Nome:'Julho',ID_Funcionario:'funcionario_a',Nome:'Funcionário A',
    Salario_Base:800,Dias_Trabalhados:10,Dias_Base:10,AC_Inter_Dias:1,AC_Naci_Dias:0,KM:0,
    IRS_Pct:5,Desconto:0};
  let syncArgs=null;
  c._factData=tipo=>tipo==='Fact_Salarios'?[row]:[];
  const headers=Object.keys(row);
  c._sheet=()=>({getLastColumn:()=>headers.length,getRange:r=>({
    getValues:()=>r===1?[headers]:[headers.map(h=>row[h]===undefined?'':row[h])],setValues:()=>{}
  })});
  c.getConfiguracoes=()=>({TSU_EMP_PCT:23.75,TSU_FUNC_PCT:11,KM_RATE:0.5,SUB_ALIM_RATE:4,AC_INTER_RATE:30,AC_NACI_RATE:20});
  c._sincronizarDespesasSalariaisPendentes=(pid,incluirPagas)=>{syncArgs=[pid,incluirPagas];};
  c._recalcResumoMensal=()=>({});
  c.atualizarFactual({tipo:'Fact_Salarios',id:19,campos:{AC_Inter_Dias:9}});
  assert.deepEqual(Array.from(syncArgs),['202607',true]);
});
