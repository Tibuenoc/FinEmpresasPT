const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

function loadCode(overrides = '') {
  const RealDate = Date;
  class FixedDate extends RealDate {
    constructor(...args) { super(...(args.length ? args : ['2026-07-15T12:00:00Z'])); }
    static now() { return new RealDate('2026-07-15T12:00:00Z').valueOf(); }
  }
  const context = vm.createContext({ console, Date: FixedDate, Math, Object, Array, String, Number, parseFloat, parseInt, isNaN });
  vm.runInContext(fs.readFileSync('src/Code.gs', 'utf8') + '\n' + overrides, context);
  return context;
}

test('rejects Date values in monetary fields', () => {
  const c = loadCode();
  assert.throws(() => c._numeroFinanceiro(new Date('2026-01-01'), 'IRS_Valor'), /IRS_Valor.*data/i);
});

test('planning uses employee IRS and worked days for meal allowance', () => {
  const c = loadCode(`
    getConfiguracoes = () => ({IVA_PCT:23,TSU_EMP_PCT:23.75,TSU_FUNC_PCT:11,KM_RATE:0.5,SUB_ALIM_RATE:4});
    getFuncionarios = () => [{id:'f1',nome:'F1',salarioBase:800,diasBase:10,taxaDiaria:80,tsuFuncPct:11,irsPct:5,subAlimRate:4}];
  `);
  const r = c.calcularPlaneamento({funcionarios:[{id:'f1',dias:10,diasTrab:10,diasSubAlim:1,temIVA:true}],custosFixos:{},budgetVariavel:{}});
  assert.equal(r.funcionarios[0].salario.irsPct, 5);
  assert.equal(r.funcionarios[0].salario.irsValor, 40);
  assert.equal(r.funcionarios[0].salario.diasSubAlim, 10);
  assert.equal(r.funcionarios[0].salario.subAlimTotal, 40);
  assert.equal(r.totais.totalFaturacaoSemIVA, 800);
  assert.equal(r.totais.totalIVA, 184);
  assert.equal(r.totais.totalFaturacao, 984);
});

test('planning uses configured VAT rate for invoices and fixed accountant cost', () => {
  const c = loadCode(`
    getConfiguracoes = () => ({IVA_PCT:17,TSU_EMP_PCT:23.75,TSU_FUNC_PCT:11,KM_RATE:0.5,SUB_ALIM_RATE:0});
    getFuncionarios = () => [{id:'f1',nome:'F1',salarioBase:800,diasBase:20,taxaDiaria:100,tsuFuncPct:11,irsPct:0,subAlimRate:0}];
  `);
  const r = c.calcularPlaneamento({funcionarios:[{id:'f1',dias:1,diasTrab:20,temIVA:true}],custosFixos:{contador:100},budgetVariavel:{}});
  assert.equal(r.funcionarios[0].invoice.ivaValor, 17);
  assert.equal(r.custosFixos.contadorIVA, 117);
  assert.equal(r.config.ivaPct, 17);
});

test('planning with zero base days never emits non-finite salary values', () => {
  const c = loadCode(`
    getConfiguracoes = () => ({IVA_PCT:23,TSU_EMP_PCT:23.75,TSU_FUNC_PCT:11});
    getFuncionarios = () => [{id:'f1',nome:'F1',salarioBase:800,diasBase:0,taxaDiaria:100,tsuFuncPct:11,irsPct:5,subAlimRate:0}];
  `);
  const r = c.calcularPlaneamento({funcionarios:[{id:'f1',dias:0,diasTrab:0,temIVA:false}],custosFixos:{},budgetVariavel:{}});
  const salary = r.funcionarios[0].salario;
  for (const field of ['rendTributavel','tsuFuncValor','irsValor','salarioLiquido','salarioBrutoTotal']) {
    assert.equal(Number.isFinite(salary[field]), true, `${field} deve ser finito`);
  }
  assert.equal(salary.rendTributavel, 0);
});

test('available years combine configuration, facts and current year without a hardcoded range', () => {
  const c = loadCode(`
    getConfiguracoes = () => ({SALDO_INICIAL_ANO:2021});
    _factData = nome => nome === 'Fact_Invoices' ? [{ID_Periodo:'202912'}] : nome === 'Fact_Despesas' ? [{ID_Periodo:'202303'}] : [];
    _sheetData = nome => nome === 'Dim_IRS' ? [{Ano:2020}] : [];
  `);
  assert.deepEqual(Array.from(c.getAnosDisponiveis()), [2020,2021,2023,2026,2029]);
});

test('planning keeps social security cents and rounds only IRS down to whole euros',()=>{
  const c=loadCode(`
    getConfiguracoes = () => ({TSU_EMP_PCT:23.75,TSU_FUNC_PCT:11,KM_RATE:0.5,SUB_ALIM_RATE:4});
    getFuncionarios = () => [{id:'f1',nome:'F1',salarioBase:800,diasBase:20,taxaDiaria:40,tsuFuncPct:11,irsPct:5,subAlimRate:4}];
  `);
  const r=c.calcularPlaneamento({funcionarios:[{id:'f1',dias:20,diasTrab:20,diasSubAlim:20,temIVA:false}],custosFixos:{},budgetVariavel:{}});
  const sal=r.funcionarios[0].salario;
  assert.equal(sal.tsuFuncValor,88);
  assert.equal(sal.irsValor,40);
  assert.equal(sal.salarioLiquido,672);
  assert.equal(sal.salarioBrutoTotal,800);
  assert.equal(r.totais.totalTSUFunc,88);
  assert.equal(r.totais.totalDUC,40);
});

test('dashboard selected year controls the equivalent current month', () => {
  const c = loadCode(`
    _allFacts = () => ({
      invoices:[{ID_Periodo:'202507',Total_Invoice:900,Recebido:true,Data_Recebimento:new Date('2025-07-31T12:00:00')}], salarios:[], despesas:[]
    });
    getConfiguracoes = () => ({SALDO_INICIAL:0,SALDO_INICIAL_ANO:2025});
    getFuncionarios = () => [];
  `);
  const d = c.getDashboard({ano:2025});
  assert.equal(d.anoSel, 2025);
  assert.equal(d.mesSel, 7);
  assert.equal(d.mensal.faturacao, 900);
});

test('dashboard attributes invoicing to issue month while cash uses receipt month',()=>{
  const c=loadCode(`
    _allFacts = () => ({invoices:[
      {ID_Periodo:'202607',Total_Invoice:600,Recebido:true,Data_Recebimento:new Date('2026-07-31T12:00:00')},
      {ID_Periodo:'202607',Total_Invoice:900,Recebido:true,Data_Recebimento:new Date('2026-08-07T12:00:00')}
    ],salarios:[],despesas:[{ID:1,ID_Periodo:'202607',ID_Categoria:'outros',Valor:700,Pago:true}]});
    getConfiguracoes = () => ({SALDO_INICIAL:0,SALDO_INICIAL_ANO:2026});
    getFuncionarios = () => [];
  `);
  const d=c.getDashboard({ano:2026});
  assert.equal(d.detalheMensal[6].faturacao,1500);
  assert.equal(d.detalheMensal[6].resultado,800);
  assert.equal(d.detalheMensal[7].faturacao,0);
  const facts=c._allFacts();
  assert.equal(c._movimentosCaixaPeriodo(facts,2026,7).recebido,600);
  assert.equal(c._movimentosCaixaPeriodo(facts,2026,8).recebido,900);
});

test('monthly comparison shows the complete selected year',()=>{
  const c=loadCode(`
    _allFacts = () => ({invoices:[],salarios:[],despesas:[
      {ID:1,ID_Periodo:'202604',ID_Categoria:'duc',Valor:30,Pago:true},
      {ID:2,ID_Periodo:'202605',ID_Categoria:'duc',Valor:40,Pago:true},
      {ID:3,ID_Periodo:'202606',ID_Categoria:'duc',Valor:50,Pago:true}
    ]});
  `);
  const r=c.getResumoComparativo({ano:2026,mes:6,nMeses:3});
  const duc=r.linhas.find(x=>x.label==='DUC - Retenção IRS (Funcionários)');
  assert.equal(r.periodos.length,12);
  assert.deepEqual(Array.from(r.periodos,p=>p.pid),Array.from({length:12},(_,i)=>`2026${String(i+1).padStart(2,'0')}`));
  assert.deepEqual(Array.from(duc.valores),[0,0,0,30,40,50,0,0,0,0,0,0]);
});

test('monthly comparison calculates the year from one factual read without cache writes',()=>{
  const c=loadCode(`
    _allFacts = () => ({invoices:[{ID_Periodo:'202606',Total_Invoice:900,Recebido:true,Data_Recebimento:new Date('2026-06-30T12:00:00')}],
      salarios:[],despesas:[{ID:1,ID_Periodo:'202606',ID_Categoria:'salarios',Valor:400,Pago:true}]});
    _recalcResumoMensal = () => { throw new Error('comparison must not write monthly cache'); };
  `);
  const r=c.getResumoComparativo({ano:2026,mes:6});
  assert.equal(r.totais.faturacao[5],900);
  assert.equal(r.totais.custoTotal[5],400);
  assert.equal(r.totais.lucro[5],500);
});

test('monthly comparison salary amount is the net salary',()=>{
  const c=loadCode();
  const row=Array(34).fill(0);
  row[5]=800;  // Salario_Base / bruto
  row[29]=672; // Salario_Liquido
  const resumo=c._resumoSalariosDoMes([row]);
  assert.equal(resumo.Salarios,672);
});

test('dashboard cost ignores salary factual and sums only paid expenses',()=>{
  const c=loadCode();
  const facts={salarios:[{ID:1,ID_Periodo:'202601',ID_Funcionario:'funcionario_a',Salario_Base:800,
    Salario_Liquido:999,SubAlim_Total:80,AC_Inter_Total:30,AC_Naci_Total:20,KM_Total:5,
    TSU_Emp_Valor:190,TSU_Func_Valor:88,IRS_Valor:40,Custo_Total_Empresa:990}],despesas:[
      {ID:1,ID_Periodo:'202601',ID_Categoria:'salarios',Categoria_Nome:'Salários',Valor:800,Pago:true},
      {ID:2,ID_Periodo:'202601',ID_Categoria:'internet',Categoria_Nome:'Internet',Valor:40,Pago:false}
    ]};
  assert.equal(c._custoTotalPeriodo(facts,'202601').custoTotal,800);
  facts.salarios[0].Salario_Liquido=1;
  assert.equal(c._custoTotalPeriodo(facts,'202601').custoTotal,800);
});

test('unpaid expenses never enter period cost',()=>{
  const c=loadCode();
  const facts={salarios:[],despesas:[{ID:1,ID_Periodo:'202607',ID_Categoria:'salarios',Valor:672,Pago:false}]};
  assert.equal(c._custoTotalPeriodo(facts,'202607').custoTotal,0);
});

test('paid supplier row replaces matching historical fixed expense',()=>{
  const c=loadCode();
  const facts={salarios:[],despesas:[
    {ID:1,ID_Periodo:'202606',Categoria_Nome:'Internet',Valor:40,Notas:'custo_fixo',Pago:true},
    {ID:2,ID_Periodo:'202606',Categoria_Nome:'Internet',Valor:50,Notas:'pagamento:4',Pago:true}
  ]};
  assert.equal(c._custoTotalPeriodo(facts,'202606').despesas,50);
});

test('monthly comparison does not double count historical and paid supplier rows',()=>{
  const c=loadCode();
  const resumo=c._calcularResumoMensal('202607',{invoices:[],despesas:[
    {ID:1,ID_Periodo:'202607',ID_Categoria:'impostos_banco',Categoria_Nome:'Impostos (banco)',Valor:12,Notas:'fixture_teste',Pago:true},
    {ID:2,ID_Periodo:'202607',ID_Categoria:'impostos_banco',Categoria_Nome:'Taxa do Banco',Valor:12,Notas:'pagamento:1',Pago:true},
    {ID:3,ID_Periodo:'202607',ID_Categoria:'seguro_saude',Categoria_Nome:'Seguro Saúde',Valor:80,Notas:'fixture_teste',Pago:true},
    {ID:4,ID_Periodo:'202607',ID_Categoria:'seguro_saude',Categoria_Nome:'Seguro Saúde',Valor:80,Notas:'pagamento:5',Pago:true},
    {ID:5,ID_Periodo:'202607',ID_Categoria:'telefone',Categoria_Nome:'Telefone',Valor:20,Notas:'fixture_teste',Pago:true},
    {ID:6,ID_Periodo:'202607',ID_Categoria:'telefone',Categoria_Nome:'Telefone',Valor:10,Notas:'pagamento:6',Pago:true},
    {ID:7,ID_Periodo:'202607',ID_Categoria:'telefone',Categoria_Nome:'Telefone',Valor:10,Notas:'pagamento:7',Pago:true}
  ]});
  assert.equal(resumo.ImpostosBanco,12);
  assert.equal(resumo.SeguroSaude,80);
  assert.equal(resumo.Telefone,20);
  assert.equal(resumo.CustoTotal,112);
});

test('supplier payment replaces historical expense when category labels are aliases',()=>{
  const c=loadCode();
  const facts={invoices:[],salarios:[],despesas:[
    {ID:1,ID_Periodo:'202607',ID_Categoria:'impostos_banco',Categoria_Nome:'Impostos (banco)',Valor:12,Notas:'fixture_teste',Pago:true},
    {ID:2,ID_Periodo:'202607',ID_Categoria:'Taxa do Banco',Categoria_Nome:'Taxa do Banco',Valor:12,Notas:'pagamento:1',Pago:true}
  ]};
  const resumo=c._calcularResumoMensal('202607',facts);
  assert.equal(resumo.ImpostosBanco,12);
  assert.equal(resumo.CustoTotal,12);
});
