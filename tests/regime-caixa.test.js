const test=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');

function load(extra=''){
  const c=vm.createContext({console,Date,Math,Object,Array,String,Number,Boolean,parseFloat,parseInt,isNaN,Set,Map});
  vm.runInContext(fs.readFileSync('src/Code.gs','utf8')+'\n'+extra,c);
  return c;
}

test('cash income ignores issued invoice until it is received',()=>{
  const c=load();
  const facts={invoices:[
    {ID:1,ID_Periodo:'202608',Total_Invoice:900,Recebido:false,Data_Recebimento:''},
    {ID:2,ID_Periodo:'202608',Total_Invoice:400,Recebido:true,Data_Recebimento:new Date('2026-08-20T12:00:00')}
  ],salarios:[],despesas:[]};
  assert.deepEqual(JSON.parse(JSON.stringify(c._movimentosCaixaPeriodo(facts,2026,8))),
    {recebido:400,pago:0,resultado:400});
});

test('invoice received later belongs to receipt month',()=>{
  const c=load();
  const facts={invoices:[{ID:1,ID_Periodo:'202607',Total_Invoice:700,Recebido:true,
    Data_Recebimento:new Date('2026-08-02T12:00:00')}],salarios:[],despesas:[]};
  assert.equal(c._movimentosCaixaPeriodo(facts,2026,7).recebido,0);
  assert.equal(c._movimentosCaixaPeriodo(facts,2026,8).recebido,700);
});

test('received historical invoice without receipt date falls back to invoice period',()=>{
  const c=load();
  const facts={invoices:[
    {ID:1,ID_Periodo:'202601',Total_Invoice:900,Recebido:true,Data_Recebimento:''},
    {ID:2,ID_Periodo:'202601',Total_Invoice:400,Recebido:false,Data_Recebimento:''}
  ],salarios:[],despesas:[]};
  assert.equal(c._movimentosCaixaPeriodo(facts,2026,1).recebido,900);
});

test('cash expenses include only explicitly paid rows',()=>{
  const c=load();
  const facts={invoices:[],salarios:[{ID_Periodo:'202608',Salario_Base:800}],despesas:[
    {ID_Periodo:'202608',Valor:90,Pago:false,Notas:'salario_pagamento:202608:funcionario_a:REMUNERACAO'},
    {ID_Periodo:'202608',Valor:30,Pago:true,Notas:'salario_pagamento:202608:funcionario_a:SUB_ALIMENTACAO'}
  ]};
  assert.equal(c._movimentosCaixaPeriodo(facts,2026,8).pago,30);
});

test('salary accounts payable reads component rows from expense ledger',()=>{
  const c=load(`
    _sincronizarDespesasSalariaisPendentes = () => ({});
    _factData = nome => nome==='Fact_Despesas' ? [
      {ID:1,ID_Periodo:'202607',ID_Categoria:'salarios',Categoria_Nome:'Salários',Valor:700,Funcionario:'funcionario_a',Notas:'salario_componente:202607:funcionario_a:salarios',Pago:false},
      {ID:2,ID_Periodo:'202607',ID_Categoria:'vale_refeicao',Categoria_Nome:'Vale Refeição',Valor:40,Funcionario:'funcionario_a',Notas:'salario_componente:202607:funcionario_a:vale_refeicao',Pago:true}
    ] : [];
  `);
  const rows=c.getComponentesSalariais({ano:2026,mes:7});
  assert.deepEqual(Array.from(rows,r=>[r.tipo,r.valor,r.pago]),[
    ['SALARIOS',700,false],['VALE_REFEICAO',40,true]
  ]);
});

test('salary accounts payable includes canonical salary categories',()=>{
  const c=load(`
    _factData = nome => nome==='Fact_Despesas' ? [
      {ID:10,ID_Periodo:'202606',ID_Categoria:'salarios',Categoria_Nome:'Salários',Valor:800,Funcionario:'',Notas:'fixture_teste:salarios:2',Pago:true},
      {ID:11,ID_Periodo:'202606',ID_Categoria:'duc',Categoria_Nome:'DUC - Retenção IRS (Funcionários)',Valor:40,Funcionario:'',Notas:'fixture_teste:duc:7',Pago:true},
      {ID:12,ID_Periodo:'202606',ID_Categoria:'tsu_empresa',Categoria_Nome:'TSU - Cont. Seg. Social (Empresa)',Valor:190,Funcionario:'',Notas:'fixture_teste:tsu_empresa:8',Pago:true},
      {ID:13,ID_Periodo:'202606',ID_Categoria:'tsu_funcionario',Categoria_Nome:'TSU - Cont. Seg. Social (Funcionário)',Valor:88,Funcionario:'',Notas:'fixture_teste:tsu_funcionario:9',Pago:true}
    ] : [];
  `);
  const rows=c.getComponentesSalariais({ano:2026,mes:6});
  assert.deepEqual(Array.from(rows,r=>[r.tipo,r.valor,r.pago]),[
    ['SALARIOS',800,true],['DUC',40,true],['TSU_EMPRESA',190,true],['TSU_FUNCIONARIO',88,true]
  ]);
});

test('salary accounts payable rebuilds missing pending components for the month',()=>{
  const c=load();
  let despesas=[];
  c._factData=nome=>nome==='Fact_Despesas'?despesas:[];
  c._sincronizarDespesasSalariaisPendentes=pid=>{
    despesas=[{ID:20,ID_Periodo:pid,ID_Categoria:'salarios',Categoria_Nome:'Salários',Valor:600,
      Funcionario:'funcionario_a',Notas:'salario_componente:'+pid+':funcionario_a:salarios',Pago:false}];
  };
  const rows=c.getComponentesSalariais({ano:2026,mes:7});
  assert.deepEqual(Array.from(rows,r=>[r.tipo,r.valor,r.pago]),[['SALARIOS',600,false]]);
});

test('salary accounts payable refreshes an existing unpaid salary component',()=>{
  const c=load();
  let despesas=[{ID:20,ID_Periodo:'202607',ID_Categoria:'salarios',Categoria_Nome:'Salários',Valor:999,
    Funcionario:'funcionario_a',Notas:'salario_componente:202607:funcionario_a:salarios',Pago:false}];
  c._factData=nome=>nome==='Fact_Despesas'?despesas:[];
  c._sincronizarDespesasSalariaisPendentes=pid=>{
    despesas=[{...despesas[0],Valor:672}];
  };
  const rows=c.getComponentesSalariais({ano:2026,mes:7});
  assert.equal(rows[0].valor,672);
});

test('salary accounts payable reconciles already paid generated components',()=>{
  const c=load();
  let despesas=[{ID:20,ID_Periodo:'202607',ID_Categoria:'ac_inter',Categoria_Nome:'Ajuda de Custo Inter',Valor:30,
    Funcionario:'funcionario_a',Notas:'salario_componente:202607:funcionario_a:ac_inter',Pago:true}];
  c._factData=nome=>nome==='Fact_Despesas'?despesas:[];
  let incluirPagas=false;
  c._sincronizarDespesasSalariaisPendentes=(pid,force)=>{
    incluirPagas=force;
    despesas=[{...despesas[0],Valor:60,Pago:true}];
  };
  const rows=c.getComponentesSalariais({ano:2026,mes:7});
  assert.equal(incluirPagas,true);
  assert.equal(rows[0].valor,60);
  assert.equal(rows[0].pago,true);
});

test('salary detail becomes eight separate expense components',()=>{
  const c=load();
  const components=c._componentesDespesaSalario({ID_Periodo:'202607',ID_Funcionario:'funcionario_a',
    Rend_Tributavel:800,Salario_Liquido:999,SubAlim_Total:40,AC_Inter_Total:30,AC_Naci_Total:20,KM_Total:5,
    IRS_Valor:40,TSU_Emp_Valor:190,TSU_Func_Valor:88});
  assert.deepEqual(Array.from(components,x=>[x.categoriaId,x.valor]),[
    ['salarios',672],['vale_refeicao',40],['ac_inter',30],['ac_nacional',20],
    ['km',5],['duc',40],['tsu_empresa',190],['tsu_funcionario',88]
  ]);
  assert.ok(components.every(x=>x.nota.startsWith('salario_componente:202607:funcionario_a:')));
});

test('invoice years are unique and sorted',()=>{
  const c=load(`_factData = () => [{ID_Periodo:'202608'},{ID_Periodo:202507},{ID_Periodo:'202608'}];`);
  assert.deepEqual(Array.from(c.getAnosFaturas()),[2025,2026]);
});

test('invoice period rejects invalid year and month',()=>{
  const c=load(`_garantirColunasRecebimentoInvoices=()=>({}); _factData=()=>[];`);
  assert.throws(()=>c.getFaturasAReceber({ano:'x',mes:8}),/Ano inválido/);
  assert.throws(()=>c.getFaturasAReceber({ano:2026,mes:13}),/Mês inválido/);
});

test('marking and unmarking receipt writes the named Fact_Invoices fields',()=>{
  const headers=['ID','ID_Periodo','Mes_Nome','ID_Funcionario','Nome','Taxa_Diaria','Dias','Subtotal_Dias','Bonus','Bonus_Anual','IVA_Pct','IVA_Valor','Total_Invoice','Data_Registo','Notas','Recebido','Data_Recebimento'];
  let row=[9];
  const c=load();
  c._factData=()=>[{ID:9}];
  c._garantirColunasRecebimentoInvoices=()=>({getLastColumn:()=>headers.length,getRange:r=>({
    getValues:()=>r===1?[headers]:[row],setValues:values=>{row=values[0];}
  })});
  c.marcarFaturaRecebida({id:9,dataRecebimento:'2026-08-06'});
  assert.equal(row[headers.indexOf('Recebido')],true);
  assert.ok(row[headers.indexOf('Data_Recebimento')] instanceof Date);
  c.desmarcarFaturaRecebida({id:9});
  assert.equal(row[headers.indexOf('Recebido')],false);
  assert.equal(row[headers.indexOf('Data_Recebimento')],'');
});

test('marking a pending expense updates named value date and Pago fields on the same row',()=>{
  const headers=['ID','ID_Periodo','Mes_Nome','ID_Categoria','Categoria_Nome','Descricao','Valor','Data_Lancamento','Funcionario','Notas','Pago'];
  let row=[42,'202607','','','','',70,'','','',false];
  const c=load();
  c._factData=()=>[{ID:42,ID_Periodo:'202607',Valor:70,Pago:false}];
  c._garantirColunaPagoDespesas=()=>({getLastColumn:()=>headers.length,getRange:r=>({
    getValues:()=>r===1?[headers]:[row],setValues:values=>{row=values[0];}
  })});
  c._recalcResumoMensal=()=>({});
  const result=c.marcarDespesaPaga({id:42,valor:75,dataPagamento:'2026-08-07'});
  assert.equal(result.id,42);
  assert.equal(row[headers.indexOf('Valor')],75);
  assert.ok(row[headers.indexOf('Data_Lancamento')] instanceof Date);
  assert.equal(row[headers.indexOf('Pago')],true);
});
