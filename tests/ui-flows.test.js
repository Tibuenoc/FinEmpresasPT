const test=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');

function uiContext(){
  const html=fs.readFileSync('src/index.html','utf8');
  const script=html.match(/<script>([\s\S]*)<\/script>/)[1];
  const main={innerHTML:''};
  const context=vm.createContext({console,Date,Math,Object,Array,String,Number,parseFloat,parseInt,
    window:{},document:{getElementById:id=>id==='main'?main:null},confirm:()=>true});
  vm.runInContext(script,context);
  return {context,main};
}

function uiContextWithElements(ids) {
  const html = fs.readFileSync('src/index.html', 'utf8');
  const script = html.match(/<script>([\s\S]*)<\/script>/)[1];
  const elements = Object.fromEntries(ids.map(id => [id, { textContent: '', innerHTML: '' }]));
  const context = vm.createContext({console,Date,Math,Object,Array,String,Number,parseFloat,parseInt,
    window:{},document:{getElementById:id=>elements[id]||null},confirm:()=>true});
  vm.runInContext(script,context);
  return {context,elements};
}

test('company name is rendered as text and never as HTML', () => {
  const {context, elements} = uiContextWithElements(['empresa-nome']);
  context.gs = (name, args, cb) => cb({nome:'<img src=x onerror=alert(1)>'});
  context._carregarIdentidadeEmpresa();
  assert.equal(elements['empresa-nome'].textContent, '<img src=x onerror=alert(1)>');
  assert.equal(elements['empresa-nome'].innerHTML, '');
});

test('spreadsheet-controlled text and ids are escaped in dynamic reimbursement markup', () => {
  const {context} = uiContext();
  const table = {innerHTML:''};
  const count = {textContent:''};
  context.document.getElementById = id => id === 'reemb-tabela' ? table : id === 'reemb-count' ? count : null;
  vm.runInContext(`S.reembCache={cats:[{id:'cat\" onmouseover=alert(1)',nome:'<img src=x onerror=alert(1)>'}],funcs:[]}`, context);
  context._pintarReembolsos([{id:"7');alert(1)//",descricao:'<svg onload=alert(1)>',valor:10,
    categoriaId:'cat\" onmouseover=alert(1)',funcionario:'<b>Funcionário</b>',dataSolicitacao:'2026-07-20T00:00:00.000Z'}]);
  assert.doesNotMatch(table.innerHTML, /<svg|<img|<b>|value="[^"]*"\s+onmouseover=|<[^>]+\sonload=/i);
  assert.match(table.innerHTML, /&lt;svg/);
  assert.match(table.innerHTML, /&lt;img/);
  assert.match(table.innerHTML, /\\x27/);
});

test('client year options come from discovered years and include selected year', () => {
  const {context}=uiContext();
  vm.runInContext('S.anos=[2021,2029]',context);
  assert.deepEqual(Array.from(context._anosDisponiveis(2024)),[2021,2024,2026,2029]);
  const html=context._opcoesAno(2024);
  assert.match(html,/<option value="2021"/);
  assert.match(html,/<option value="2024" selected>/);
  assert.match(html,/<option value="2029"/);
});

test('client planning preview uses configured VAT percentage', () => {
  const {context,main}=uiContext();
  vm.runInContext(`S.ivaPct=17;S.funcionarios=[{id:'f1',nome:'F1',diasBase:1,taxaDiaria:100,salarioBase:0}];S.plan.funcs={f1:{dias:1,bonus:0,bonusAnual:0,temIVA:true,diasTrab:0}}`,context);
  context._drawPlaneamento();
  assert.match(main.innerHTML,/IVA \(17%\)/);
  assert.match(main.innerHTML,/117,00/);
});

test('VAT summary renders previous quarter before current quarter',()=>{
  const {context,main}=uiContext();
  const iva={historico:[],meses:[],creditos:[],trimestreAtual:'2026T3',trimestre:3,ano:2026,
    faturacao:800,devido:184,aReportar:50,
    aDeclarar:{trimestre:3,ano:2026,faturacao:800,devido:184,aReportar:50},
    anterior:{trimestre:2,ano:2026,faturacao:600,devido:138,aReportar:25},emCurso:null};
  context.gs=(name,args,cb)=>cb(iva);
  context._atualizarPeriodoCredito=()=>{};
  context.renderIVA();
  assert.ok(main.innerHTML.indexOf('Trimestre anterior') < main.innerHTML.indexOf('Trimestre atual'));
  assert.ok(main.innerHTML.indexOf('Faturação (2º Trim. 2026)') < main.innerHTML.indexOf('Faturação (3º Trim. 2026)'));
});

test('quarterly VAT credit period is formatted as a quarter',()=>{
  const {context}=uiContext();
  assert.equal(context._formatarPeriodoCredito('2026T1'),'1º Trim. 2026');
  assert.equal(context._formatarPeriodoCredito('202606'),'Junho 2026');
});

test('settings renders factual manager with approved salary inputs',()=>{
  const {context,main}=uiContext();
  context.gs=(name,args,cb)=>{
    if(name==='getConfiguracoes') return cb({});
    if(name==='getFuncionarios') return cb([]);
    if(name==='getCategoriasTodas') return cb([]);
    if(name==='getParametrosCompletos') return cb([]);
  };
  context.renderConfig();
  assert.match(main.innerHTML,/Gerenciar Factuais/);
  assert.match(main.innerHTML,/Fact_Despesas/);
  assert.match(main.innerHTML,/Fact_Salarios/);
  assert.doesNotMatch(main.innerHTML,/id="fa-subalim-/);
});

test('accounts payable exposes monthly value only for suppliers',()=>{
  const {context}=uiContext();
  const el={innerHTML:''};
  context.document.getElementById=id=>id==='rm-contas'?el:null;
  vm.runInContext("S.resumoMensal={ano:2026,mes:6}",context);
  context.gs=(name,args,cb)=>cb({mesNome:'Junho',refMesNome:'Maio',
    automaticos:[{chave:'DUC',label:'DUC - Retenção IRS (Funcionários)',valor:40,diaReal:11,pago:false,refMesNome:'Maio'}],
    lista:[{id:4,diaReal:8,fornecedor:'Fornecedor A',categoria:'Contador',valorPadrao:120,pago:false}]});
  context._carregarContasDoMesResumo();
  assert.match(el.innerHTML,/id="pgmes-val-4"[^>]*value="120"/);
  assert.doesNotMatch(el.innerHTML,/pgmes-val-DUC/);
});

test('monthly supplier payment sends selected period and edited value',()=>{
  const {context}=uiContext();
  vm.runInContext("S.resumoMensal={ano:2026,mes:6}",context);
  const toast={textContent:'',className:''};
  context.document.getElementById=id=>id==='pgmes-val-4'?{value:'125.50'}:id==='toast'?toast:null;
  let payload;
  context.gs=(name,args,cb)=>{payload=args;cb({ok:true});};
  context.toast=()=>{};
  context._carregarContasDoMesResumo=()=>{};context._carregarResumoMensal=()=>{};
  context._marcarPagamentoDoMes('4','Contador','Fornecedor A',8);
  assert.equal(payload.valor,'125.50');
  assert.equal(payload.ano,2026);
  assert.equal(payload.mes,6);
  assert.equal(payload.dia,8);
});

test('salary payment uses displayed value and click date without any prompt',()=>{
  const {context}=uiContext();
  let payload;
  context.prompt=()=>{throw new Error('payment must not open a prompt');};
  context.gs=(name,args,cb)=>{payload=args;cb({ok:true});};
  context.toast=()=>{};
  context._carregarContasDoMesResumo=()=>{};context._carregarResumoMensal=()=>{};
  context._marcarComponenteSalario('salario_componente:202607:funcionario_a:salarios','202607','Salários',672);
  const agora=new Date();
  const hoje=[agora.getFullYear(),String(agora.getMonth()+1).padStart(2,'0'),String(agora.getDate()).padStart(2,'0')].join('-');
  assert.equal(payload.dataPagamento,hoje);
  assert.equal(payload.valor,672);
});

test('accounts page places future expenses beside accounts and no longer renders invoices',()=>{
  const {context,main}=uiContext();
  context._carregarResumoMensal=()=>{};
  context.gs=()=>{};
  context.renderResumoMensal();
  assert.match(main.innerHTML,/id="da-tipo"/);
  assert.match(main.innerHTML,/Despesa paga agora/);
  assert.match(main.innerHTML,/Despesa futura/);
  assert.match(main.innerHTML,/id="da-data-prevista"/);
  assert.match(main.innerHTML,/id="rm-futuras"/);
  assert.doesNotMatch(main.innerHTML,/id="rm-faturas"/);
  assert.match(main.innerHTML,/contas-futuras-grid/);
  assert.match(main.innerHTML,/data-feature="despesas-futuras-v1"/);
});

test('VAT page renders invoices, quarter payment and credit as three equal cards',()=>{
  const {context,main}=uiContext();
  const iva={historico:[],meses:[],creditos:[],trimestreAtual:'2026T3',trimestre:3,ano:2026,
    faturacao:0,devido:0,aReportar:0,aDeclarar:{trimestre:2,ano:2026,faturacao:0,devido:0,aReportar:0},
    anterior:{trimestre:1,ano:2026,faturacao:0,devido:0,aReportar:0},emCurso:null};
  context.gs=(name,args,cb)=>{
    if(name==='getIVAResumo') return cb(iva);
    if(name==='getFaturasAReceber') return cb([]);
  };
  context._atualizarPeriodoCredito=()=>{};
  context.renderIVA();
  assert.match(main.innerHTML,/iva-acoes-grid/);
  assert.match(main.innerHTML,/id="iva-faturas"/);
  assert.ok(main.innerHTML.indexOf('id="iva-faturas"') < main.innerHTML.indexOf('Marcar Trimestre como Pago'));
  assert.ok(main.innerHTML.indexOf('Marcar Trimestre como Pago') < main.innerHTML.indexOf('Lançar Crédito de IVA'));
  assert.match(main.innerHTML,/iva-credito-linha/);
});

test('invoice widget filters by year and month and keeps selected period',()=>{
  const {context}=uiContext();
  const el={innerHTML:''};
  context.document.getElementById=id=>id==='iva-faturas'?el:null;
  vm.runInContext('S.ivaFaturasAnos=[2025,2026]',context);
  let payload;
  context.gs=(name,args,cb)=>{payload=args;cb([]);};
  context._carregarFaturasAReceber('iva-faturas',2025,7);
  assert.deepEqual(JSON.parse(JSON.stringify(payload)),{ano:2025,mes:7});
  assert.match(el.innerHTML,/id="iva-fat-ano"/);
  assert.match(el.innerHTML,/id="iva-fat-mes"/);
  assert.match(el.innerHTML,/<option value="2025" selected>/);
  assert.match(el.innerHTML,/<option value="7" selected>/);
});

test('marking an invoice received uses click date without a prompt',()=>{
  const {context}=uiContext();
  let payload;
  context.prompt=()=>{throw new Error('receipt must not open a prompt');};
  context.gs=(name,args,cb)=>{payload=args;cb({ok:true});};
  context.toast=()=>{};context._carregarFaturasAReceber=()=>{};
  context._marcarFaturaRecebida('23');
  const agora=new Date();
  const hoje=[agora.getFullYear(),String(agora.getMonth()+1).padStart(2,'0'),String(agora.getDate()).padStart(2,'0')].join('-');
  assert.equal(payload.id,'23');
  assert.equal(payload.dataRecebimento,hoje);
});

test('future expense submission calls future endpoint with planned date',()=>{
  const {context}=uiContext();
  const values={
    'da-tipo':'futura','da-cat':'hotel','da-desc':'Seguro anual','da-valor':'70',
    'da-data':'2026-08-06','da-data-prevista':'2026-09-15','da-func':'','da-notas':'planeada'
  };
  context.document.getElementById=id=>id==='toast'?{textContent:'',className:''}:{value:values[id]||'',style:{}};
  context.document.querySelector=()=>null;
  vm.runInContext("S.categorias=[{id:'hotel',nome:'Hotéis'}]",context);
  let chamada;
  context.gs=(name,args,cb)=>{chamada={name,args};cb({ok:true});};
  context.toast=()=>{};
  context._carregarResumoMensal=()=>{};
  context._carregarDespesasFuturas=()=>{};
  context.submeterDespesa();
  assert.equal(chamada.name,'registarDespesaFutura');
  assert.equal(chamada.args.dataPrevista,'2026-09-15');
  assert.equal(chamada.args.categoriaId,'hotel');
});

test('future expenses table renders editable fields and actions',()=>{
  const {context}=uiContext();
  const el={innerHTML:''};
  context.document.getElementById=id=>id==='rm-futuras'?el:null;
  vm.runInContext("S.categorias=[{id:'hotel',nome:'Hotéis',tipo:'Despesa'}]",context);
  context.gs=(name,args,cb)=>cb([{id:9,descricao:'Seguro',valor:70,categoriaId:'hotel',categoriaNome:'Hotéis',dataPrevista:'2026-09-15T12:00:00.000Z',notas:''}]);
  context._carregarDespesasFuturas();
  assert.match(el.innerHTML,/df-desc-9/);
  assert.match(el.innerHTML,/df-val-9/);
  assert.match(el.innerHTML,/df-cat-9/);
  assert.match(el.innerHTML,/df-data-9/);
  assert.match(el.innerHTML,/_salvarDespesaFutura\('9'\)/);
  assert.match(el.innerHTML,/_pagarDespesaFutura\('9'\)/);
  assert.match(el.innerHTML,/_excluirDespesaFutura\('9'\)/);
});

test('typing invoice bonus updates state without redrawing planning',()=>{
  const {context}=uiContext();
  vm.runInContext("S.plan.funcs={f1:{bonus:0}}",context);
  let redraws=0;
  context._drawPlaneamento=()=>{redraws++;};
  context.setPlanInv('f1','bonus','77.77');
  assert.equal(vm.runInContext("S.plan.funcs.f1.bonus",context),77.77);
  assert.equal(redraws,0);
});

test('planning uses worked days for meal allowance and keeps controls sticky',()=>{
  const {context,main}=uiContext();
  vm.runInContext(`
    S.funcionarios=[{id:'funcionario_a',nome:'Funcionário A',diasBase:10,taxaDiaria:80,salarioBase:800}];
    S.plan.funcs={funcionario_a:{dias:10,diasTrab:8,bonus:0,bonusAnual:0,temIVA:false,acInterDias:0,acNaciDias:0,km:0,desconto:0}};
    S.plan.ivaAReportar=0;
  `,context);
  context._drawPlaneamento();
  const payload=context._buildDados();
  assert.equal(payload.funcionarios[0].diasSubAlim,8);
  assert.doesNotMatch(main.innerHTML,/Dias Sub\. Alimentação/);
  assert.match(main.innerHTML,/class="page-header plan-sticky-controls"/);
});

test('factual manager requests and labels exactly the selected month with inline actions',()=>{
  const {context}=uiContext();
  const elements={
    'fact-tipo':{value:'Fact_Salarios'},'fact-ano':{value:'2026'},'fact-mes':{value:'6'},
    'fact-tabela':{innerHTML:''}
  };
  context.document.getElementById=id=>elements[id]||null;
  let payload;
  context.gs=(name,args,cb)=>{payload=args;cb({periodos:['202606'],linhas:[{ID:8,ID_Periodo:'202606',Nome:'Funcionário A',Salario_Base:800,Dias_Trabalhados:10,AC_Inter_Dias:0,AC_Naci_Dias:0,KM:0,Desconto:0,IRS_Pct:5}]});};
  context._carregarFactuais();
  assert.equal(payload.ano,'2026');
  assert.equal(payload.mes,'6');
  assert.equal(Object.hasOwn(payload,'ultimosMeses'),false);
  assert.match(elements['fact-tabela'].innerHTML,/Junho 2026/);
  assert.match(elements['fact-tabela'].innerHTML,/class="factual-actions"/);
  assert.doesNotMatch(elements['fact-tabela'].innerHTML,/últimos 3 meses/);
});

test('factual de despesas mantém categoria histórica em vez de selecionar a primeira',()=>{
  const {context}=uiContext();
  const elements={
    'fact-tipo':{value:'Fact_Despesas'},'fact-ano':{value:'2026'},'fact-mes':{value:'6'},
    'fact-tabela':{innerHTML:''}
  };
  context.document.getElementById=id=>elements[id]||null;
  vm.runInContext("S.cpCategorias=[{id:'salario',nome:'Salário Base',ativa:true},{id:'tsu_empresa',nome:'TSU - Cont. Seg. Social (Empresa)',ativa:true}]",context);
  context.gs=(name,args,cb)=>cb({linhas:[{ID:9,ID_Periodo:'202606',ID_Categoria:'obrigacao_auto',Categoria_Nome:'TSU - Cont. Seg. Social (Empresa)',Descricao:'TSU',Valor:190,Data_Lancamento:'2026-06-11'}]});
  context._carregarFactuais();
  assert.match(elements['fact-tabela'].innerHTML,/<option value="tsu_empresa" selected>/);
  assert.doesNotMatch(elements['fact-tabela'].innerHTML,/<option value="salario" selected>/);
});

function renderDashboardWithBalance(saldo){
  const {context,main}=uiContext();
  const data={ano:2026,anoSel:2026,mes:6,mesSel:6,saldoAtual:saldo,
    historico:[{periodo:'202606',mesNome:'Junho',faturacao:90,custoEmp:40,despTotal:15,resultado:35}],
    funcionarios:[],anual:{faturacao:90,custoTotal:55,lucro:35},mensal:{faturacao:90,custoTotal:55,resultado:35},
    custosPorCategoria:[],detalheMensal:[],comparativoAnual:null};
  context.gs=(name,args,cb)=>name==='getDashboard'?cb(data):cb({aReportar:0,devido:0,credito:0,trimestre:2,ano:2026});
  context.renderDashboard();
  return main.innerHTML;
}

test('dashboard balance color follows its sign and card groups stay on one compact row',()=>{
  const negativo=renderDashboardWithBalance(-10);
  const positivo=renderDashboardWithBalance(10);
  assert.match(negativo,/class="card danger"[^>]*><div class="card-label">Saldo Acumulado/);
  assert.match(positivo,/class="card green"[^>]*><div class="card-label">Saldo Acumulado/);
  assert.equal((negativo.match(/class="cards dashboard-cards"/g)||[]).length,2);
});
