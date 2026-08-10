// ============================================================
// Code.gs — Empresa Custos Web App
// ============================================================

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('FinEmpresasPT')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getIdentidadeEmpresa() {
  try {
    const row = _sheetData('Dim_Parametros').find(r => String(r.Chave) === 'NOME_EMPRESA');
    const nome = String(row && row.Valor || '').replace(/\s+/g, ' ').trim();
    return { nome: nome || 'Minha Empresa' };
  } catch (e) {
    return { nome: 'Minha Empresa' };
  }
}

// ── Utils ────────────────────────────────────────────────────
function _ss() { return SpreadsheetApp.getActiveSpreadsheet(); }

function _sheet(nome) {
  const s = _ss().getSheetByName(nome);
  if (!s) throw new Error('Aba não encontrada: ' + nome);
  return s;
}

function _sheetData(nome) {
  const s = _sheet(nome);
  const vals = s.getDataRange().getValues();
  if (vals.length < 2) return [];
  const headers = vals[0];
  return vals.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => { obj[h] = row[i]; });
    return obj;
  });
}

// ── Leitura POSICIONAL das abas Fact_ ─────────────────────────
// As abas Fact_ são sempre escritas por POSIÇÃO (guardarFaturacao/
// guardarSalarios/guardarCustos/registarDespesa), por
// isso também as lemos por posição, com nomes canónicos. Assim o app
// nunca depende do texto exato dos cabeçalhos da folha — um cabeçalho
// renomeado/antigo (ex: coluna do IRS) deixava campos a 0 e o Custo
// Total vinha errado (faltava o DUC/IRS retido).
const _FACT_COLS = {
  'Fact_Invoices': ['ID','ID_Periodo','Mes_Nome','ID_Funcionario','Nome',
    'Taxa_Diaria','Dias','Subtotal_Dias','Bonus','Bonus_Anual',
    'IVA_Pct','IVA_Valor','Total_Invoice','Data_Registo','Notas','Recebido','Data_Recebimento'],
  'Fact_Salarios': ['ID','ID_Periodo','Mes_Nome','ID_Funcionario','Nome',
    'Salario_Base','Dias_Trabalhados','Dias_Base',
    'SubAlim_Dias','SubAlim_Rate','SubAlim_Total',
    'AC_Inter_Dias','AC_Inter_Rate','AC_Inter_Total',
    'AC_Naci_Dias','AC_Naci_Rate','AC_Naci_Total',
    'KM','KM_Rate','KM_Total',
    'Outros_Nao_Trib','Rend_Tributavel','Salario_Bruto',
    'TSU_Emp_Pct','TSU_Emp_Valor','TSU_Func_Pct','TSU_Func_Valor',
    'IRS_Pct','IRS_Valor','Salario_Liquido','Custo_Total_Empresa',
    'Data_Registo','Notas','Desconto'],
  'Fact_Despesas': ['ID','ID_Periodo','Mes_Nome','ID_Categoria','Categoria_Nome',
    'Descricao','Valor','Data_Lancamento','Funcionario','Notas','Pago']
};

function _factData(nome) {
  const cols = _FACT_COLS[nome];
  if (!cols) return _sheetData(nome); // fallback para abas sem mapa
  const s = _sheet(nome);
  const last = s.getLastRow();
  if (last < 2) return [];
  const lastCol = s.getLastColumn();
  const headers = s.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
  const vals = s.getRange(2, 1, last - 1, lastCol).getValues();
  return vals.map(row => {
    const obj = {};
    cols.forEach((c, i) => {
      const index = headers.indexOf(c);
      obj[c] = row[index >= 0 ? index : i];
    });
    return obj;
  });
}

function _cabecalhos(sheet) {
  const lastCol = sheet.getLastColumn();
  return lastCol > 0 ? sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(String) : [];
}

function _appendPorCabecalho(sheet, dados) {
  const headers = _cabecalhos(sheet);
  sheet.appendRow(headers.map(header => dados[header] === undefined ? '' : dados[header]));
}

function _setLinhaPorCabecalho(sheet, rowNumber, dados) {
  const headers = _cabecalhos(sheet);
  const atual = sheet.getRange(rowNumber, 1, 1, headers.length).getValues()[0];
  const linha = headers.map((header, index) => dados[header] === undefined ? atual[index] : dados[header]);
  sheet.getRange(rowNumber, 1, 1, headers.length).setValues([linha]);
}

function _comDocumentLock(callback) {
  if (typeof LockService === 'undefined') return callback();
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    return callback();
  } finally {
    lock.releaseLock();
  }
}

// Lê as 3 abas Fact UMA VEZ só — usado por Dashboard/Resumo Mensal/Anual
// para evitar múltiplas leituras repetidas da mesma folha (causa de lentidão).
function _allFacts() {
  return {
    invoices: _factData('Fact_Invoices'),
    salarios: _factData('Fact_Salarios'),
    despesas: _factData('Fact_Despesas')
  };
}

function _porPeriodo(lista, pid) {
  return lista.filter(r => String(r['ID_Periodo']) === String(pid));
}

function _despesaContaComoCusto(r) {
  const pago = r && r['Pago'];
  const nota = String((r && r['Notas']) || '');
  const pagamentoFornecedor = nota.indexOf('pagamento:') === 0;
  if (pagamentoFornecedor && !_pagoBooleano(pago)) return false;
  const pendente = pago === false || String(pago).toUpperCase() === 'FALSE';
  const obrigacaoAuto = nota.indexOf('obrigacao_auto:') === 0;
  return !pendente && !obrigacaoAuto;
}

function _salariosUnicos(rows) {
  const porChave = {};
  (rows || []).forEach((r,i) => {
    const chave = String(r.ID_Periodo || '') + '|' + _norm(r.ID_Funcionario || r.Nome || i);
    const anterior = porChave[chave];
    if (!anterior || (parseInt(r.ID,10)||i) >= (parseInt(anterior.ID,10)||anterior._ordem)) {
      porChave[chave] = Object.assign({_ordem:i},r);
    }
  });
  return Object.keys(porChave).map(k => porChave[k]);
}

function _salarioLiquidoEfetivo(r) {
  const base = parseFloat(r.Salario_Base) || 0;
  const liquido = parseFloat(r.Salario_Liquido) || 0;
  if (base > 0 && liquido > 0) return Math.min(base, liquido);
  return liquido || base;
}

function _despesasEfetivas(rows) {
  const elegiveis = (rows || []).filter(_despesaContaComoCusto);
  const pagamentos = {};
  elegiveis.forEach((r,i) => {
    if (String(r.Notas || '').indexOf('pagamento:') !== 0) return;
    const chave = String(r.ID_Periodo) + '|' + r.Notas;
    const anterior = pagamentos[chave];
    if (!anterior || (parseInt(r.ID,10)||i) >= (parseInt(anterior.ID,10)||anterior._ordem))
      pagamentos[chave] = Object.assign({_ordem:i},r);
  });
  const pagamentosFinais = Object.keys(pagamentos).map(k => pagamentos[k]);
  const suprimidos = new Set();
  pagamentosFinais.forEach(p => {
    const categoriaPagamento = _idCategoriaEfetiva(p);
    if (!categoriaPagamento) return;
    const idx = elegiveis.findIndex((r,i) => !suprimidos.has(i) && String(r.Notas || '').indexOf('pagamento:') !== 0 &&
      String(r.ID_Periodo) === String(p.ID_Periodo) && _idCategoriaEfetiva(r) === categoriaPagamento);
    if (idx >= 0) suprimidos.add(idx);
  });
  return elegiveis.filter((r,i) => String(r.Notas || '').indexOf('pagamento:') !== 0 ? !suprimidos.has(i) :
    pagamentosFinais.some(p => String(p.ID) === String(r.ID) && p.Notas === r.Notas));
}

function _numeroFinanceiro(valor, campo) {
  if (valor instanceof Date || Object.prototype.toString.call(valor) === '[object Date]') {
    throw new Error((campo || 'Valor') + ' não pode estar formatado como data.');
  }
  if (valor === '' || valor === null || valor === undefined) return 0;
  const numero = typeof valor === 'number' ? valor : Number(String(valor).replace(',', '.'));
  if (!Number.isFinite(numero)) throw new Error((campo || 'Valor') + ' deve ser numérico.');
  return numero;
}

function _serializarParaCliente(valor) {
  if (valor instanceof Date || Object.prototype.toString.call(valor) === '[object Date]') {
    return valor.toISOString();
  }
  if (Array.isArray(valor)) return valor.map(_serializarParaCliente);
  if (valor && typeof valor === 'object') {
    const obj = {};
    Object.keys(valor).forEach(k => { obj[k] = _serializarParaCliente(valor[k]); });
    return obj;
  }
  return valor;
}

function _custosDespesasPeriodo(despesas, pid, options) {
  const somentePagas = !options || options.somentePagas !== false;
  const rows = _despesasEfetivas((despesas || []).filter(r => String(r.ID_Periodo) === String(pid)))
    .filter(r => !somentePagas || _pagoBooleano(r.Pago));
  const porCategoria = {};
  rows.forEach(r => {
    const chave = String(r.ID_Categoria || 'outros');
    porCategoria[chave] = _centimos((porCategoria[chave] || 0) + (parseFloat(r.Valor) || 0));
  });
  return {total:_centimos(Object.keys(porCategoria).reduce((s,k)=>s+porCategoria[k],0)),porCategoria,linhas:rows};
}

// Fact_Despesas é a única fonte de custos. Fact_Salarios é somente detalhe.
function _custoTotalPeriodo(facts, pid) {
  const custos = _custosDespesasPeriodo(facts.despesas || [],pid,{somentePagas:true});
  return {custoEmpresa:0,custoSalarial:0,despesas:custos.total,custoTotal:custos.total,porCategoria:custos.porCategoria};
}

function _nextId(sheetName) {
  const s = _sheet(sheetName);
  const last = s.getLastRow();
  if (last < 2) return 1;
  const idCol = Math.max(_cabecalhos(s).indexOf('ID'), 0) + 1;
  const vals = s.getRange(2, idCol, last - 1, 1).getValues();
  const ids = vals.map(r => parseInt(r[0]) || 0).filter(n => !isNaN(n));
  return ids.length ? Math.max(...ids) + 1 : 1;
}

function _criarLinhaComId(sheetName, dados) {
  return _comDocumentLock(() => {
    const id = _nextId(sheetName);
    _appendPorCabecalho(_sheet(sheetName), Object.assign({ID:id}, dados));
    return id;
  });
}

function _periodoId(ano, mes) { return String(ano) + String(mes).padStart(2, '0'); }

function _dataNoPeriodo(data, ano, mes) {
  if (!data) return false;
  const d = data instanceof Date ? data : new Date(data);
  return !isNaN(d.getTime()) && d.getFullYear() === parseInt(ano,10) && d.getMonth() + 1 === parseInt(mes,10);
}

function _invoiceRecebidaNoPeriodo(invoice, ano, mes) {
  if (!_pagoBooleano(invoice.Recebido)) return false;
  if (invoice.Data_Recebimento) return _dataNoPeriodo(invoice.Data_Recebimento,ano,mes);
  return String(invoice.ID_Periodo) === _periodoId(ano,mes);
}

function _movimentosCaixaPeriodo(facts, ano, mes) {
  const recebidos = (facts.invoices || []).filter(r => _invoiceRecebidaNoPeriodo(r,ano,mes));
  const recebido = recebidos.reduce((s,r) => s + (parseFloat(r.Total_Invoice) || 0), 0);
  const finais = _despesasPagasPeriodo(facts.despesas || [],ano,mes);
  const pago = finais.reduce((s,r) => s + (parseFloat(r.Valor) || 0), 0);
  return {recebido:_centimos(recebido),pago:_centimos(pago),resultado:_centimos(recebido-pago)};
}

function _faturacaoEmitidaPeriodo(facts, ano, mes) {
  const pid=_periodoId(ano,mes);
  return _centimos((facts.invoices||[]).filter(r=>String(r.ID_Periodo)===pid)
    .reduce((s,r)=>s+(parseFloat(r.Total_Invoice)||0),0));
}

function _despesasPagasPeriodo(despesas,ano,mes) {
  const candidatas = _despesasEfetivas(despesas || []).filter(r => _pagoBooleano(r.Pago) &&
    String(r.ID_Periodo) === _periodoId(ano,mes));
  const porChave = {};
  candidatas.forEach((r,i) => {
    const nota = String(r.Notas || '');
    const chave = nota && (/^(pagamento:|obrigacao_auto:|salario_pagamento:|despesa_futura:|reembolso:)/.test(nota))
      ? nota : 'ID:' + String(r.ID || i);
    const anterior = porChave[chave];
    if (!anterior || (parseInt(r.ID,10)||i) >= (parseInt(anterior.ID,10)||anterior._ordem))
      porChave[chave] = Object.assign({_ordem:i},r);
  });
  return Object.keys(porChave).map(k=>porChave[k]);
}

function getComponentesSalariais(params) {
  const pid = _periodoId(parseInt(params.ano,10),parseInt(params.mes,10));
  const categorias = ['salarios','vale_refeicao','ac_inter','ac_nacional','km','duc','tsu_empresa','tsu_funcionario'];
  const filtrar = despesas => despesas.filter(r=>String(r.ID_Periodo)===pid&&categorias.indexOf(String(r.ID_Categoria))>=0);
  let componentes = filtrar(_factData('Fact_Despesas'));
  const temGeradas = componentes.some(r=>String(r.Notas||'').indexOf('salario_componente:')===0);
  if (!componentes.length || temGeradas) {
    _sincronizarDespesasSalariaisPendentes(pid, true);
    componentes = filtrar(_factData('Fact_Despesas'));
  }
  return _serializarParaCliente(componentes
    .map(r=>({id:r.ID,chave:r.Notas,tipo:String(r.ID_Categoria).toUpperCase(),label:r.Categoria_Nome,
      funcionario:r.Funcionario||'',nome:r.Funcionario||'',periodoReferencia:pid,valor:parseFloat(r.Valor)||0,
      pago:_pagoBooleano(r.Pago),valorPago:_pagoBooleano(r.Pago)?parseFloat(r.Valor)||0:null,dataPagamento:r.Data_Lancamento||null})));
}

function _estadoComponenteSalario(pid,func,nome,tipo,label,valor,despesas) {
  const nota = tipo === 'REMUNERACAO' || tipo === 'SUB_ALIMENTACAO'
    ? 'salario_pagamento:' + pid + ':' + func + ':' + tipo
    : 'obrigacao_auto:' + pid + ':' + tipo;
  const rows = (despesas || []).filter(d => d.Notas === nota).sort((a,b)=>(parseInt(b.ID,10)||0)-(parseInt(a.ID,10)||0));
  const gravada = rows[0];
  return {chave:nota,tipo,label,funcionario:func,nome,periodoReferencia:pid,valor,
    pago:_pagoBooleano(gravada && gravada.Pago),valorPago:gravada ? parseFloat(gravada.Valor)||0 : null,
    dataPagamento:gravada ? gravada.Data_Lancamento || null : null};
}

function _mesNome(mes) {
  const m = ['Janeiro','Fevereiro','Março','Abril','Maio','Junho',
             'Julho','Agosto','Setembro','Outubro','Novembro','Dezembro'];
  return m[mes - 1] || '';
}

// ── Configurações Globais ────────────────────────────────────
function getConfiguracoes() {
  const rows = _sheetData('Dim_Parametros');
  const params = {};
  rows.forEach(r => { params[r['Chave']] = r['Valor']; });
  return params;
}

function getAnosDisponiveis() {
  const anos = {};
  const adicionar = valor => {
    const ano = parseInt(valor, 10);
    if (Number.isInteger(ano) && ano >= 1900 && ano <= 9999) anos[ano] = true;
  };
  adicionar(new Date().getFullYear());
  const params = getConfiguracoes();
  adicionar(params.SALDO_INICIAL_ANO);
  ['Fact_Invoices','Fact_Salarios','Fact_Despesas'].forEach(nome => {
    _factData(nome).forEach(row => {
      const periodo = String(row.ID_Periodo || '');
      if (/^\d{6}$/.test(periodo)) adicionar(periodo.slice(0, 4));
    });
  });
  _sheetData('Dim_IRS').forEach(row => adicionar(row.Ano));
  return Object.keys(anos).map(Number).sort((a, b) => a - b);
}

function guardarConfiguracoes(dados) {
  const s = _sheet('Dim_Parametros');
  const vals = s.getDataRange().getValues();
  const headers = vals[0];
  const idxChave = headers.indexOf('Chave');
  const idxValor = headers.indexOf('Valor');

  Object.entries(dados.parametros || {}).forEach(([chave, valor]) => {
    let found = false;
    for (let r = 1; r < vals.length; r++) {
      if (vals[r][idxChave] === chave) {
        s.getRange(r + 1, idxValor + 1).setValue(parseFloat(valor) || valor);
        found = true; break;
      }
    }
    if (!found) _appendPorCabecalho(s, {Chave:chave,Valor:valor,Atualizado_Em:new Date()});
  });

  if (dados.funcionarios) {
    const sf = _sheet('Dim_Funcionarios');
    const vf = sf.getDataRange().getValues();
    const hf = vf[0];
    const col = k => hf.indexOf(k);
    dados.funcionarios.forEach(fd => {
      for (let r = 1; r < vf.length; r++) {
        if (vf[r][col('ID')] === fd.id) {
          if (col('Nome') >= 0)           sf.getRange(r+1, col('Nome')+1).setValue(fd.nome);
          if (col('Salario_Base') >= 0)   sf.getRange(r+1, col('Salario_Base')+1).setValue(parseFloat(fd.salarioBase)||0);
          if (col('Dias_Base_Mes') >= 0)  sf.getRange(r+1, col('Dias_Base_Mes')+1).setValue(parseInt(fd.diasBase,10)||0);
          if (col('Taxa_Diaria') >= 0)    sf.getRange(r+1, col('Taxa_Diaria')+1).setValue(parseFloat(fd.taxaDiaria)||0);
          if (col('Situacao_Fiscal') >= 0) sf.getRange(r+1, col('Situacao_Fiscal')+1).setValue(fd.situacaoFiscal||'');
          if (col('Sub_Alim_Rate') >= 0)  sf.getRange(r+1, col('Sub_Alim_Rate')+1).setValue(parseFloat(fd.subAlimRate)||0);
          if (col('Ativo') >= 0)          sf.getRange(r+1, col('Ativo')+1).setValue(fd.ativo !== false);
          break;
        }
      }
    });
  }
  return { ok: true };
}

// ── Funcionários ─────────────────────────────────────────────
function _normalizarIdFuncionario(nome) {
  return String(nome || '')
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .trim().toLowerCase()
    .replace(/[^a-z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '');
}

function adicionarFuncionario(dados) {
  dados = dados || {};
  const nome = String(dados.nome || '').trim();
  if (!nome) return { ok: false, erro: 'Nome obrigatório.' };

  const id = _normalizarIdFuncionario(nome);
  if (!id) return { ok: false, erro: 'O nome não permite gerar um ID válido.' };

  return _comDocumentLock(() => {
    const s = _sheet('Dim_Funcionarios');
    const vals = s.getDataRange().getValues();
    const headers = vals[0] || [];
    const idxId = headers.indexOf('ID');
    if (idxId < 0) return { ok: false, erro: 'Cabeçalho ID não encontrado em Dim_Funcionarios.' };
    const duplicado = vals.slice(1).some(r =>
      String(r[idxId] || '').trim().toLowerCase() === id.toLowerCase());
    if (duplicado) return { ok: false, erro: 'Já existe um funcionário com este ID.' };
    _appendPorCabecalho(s, {
      ID:id,Nome:nome,Tipo:dados.tipo || '',Salario_Base:parseFloat(dados.salarioBase) || 0,
      Dias_Base_Mes:parseInt(dados.diasBase, 10) || 0,TSU_Func_Pct:parseFloat(dados.tsuFuncPct) || 11,
      IRS_Pct:parseFloat(dados.irsPct) || 0,NIF:dados.nif || '',IBAN:dados.iban || '',Email:dados.email || '',
      Ativo:true,Taxa_Diaria:parseFloat(dados.taxaDiaria) || 0,Sub_Alim_Rate:parseFloat(dados.subAlimRate) || 0,
      Situacao_Fiscal:dados.situacaoFiscal || '',IRS_Taxa_Calculada:''
    });
    return {ok:true,funcionario:{id,nome},funcionarios:getFuncionarios()};
  });
}

function getFuncionarios() {
  return _sheetData('Dim_Funcionarios')
    .filter(r => r['Ativo'] === true || r['Ativo'] === 'TRUE')
    .map(r => ({
      id:             r['ID'],
      nome:           r['Nome'],
      salarioBase:    parseFloat(r['Salario_Base']) || 0,
      diasBase:       parseInt(r['Dias_Base_Mes'], 10) || 0,
      taxaDiaria:     parseFloat(r['Taxa_Diaria']) || 0,
      tsuFuncPct:     parseFloat(r['TSU_Func_Pct']) || 11,
      irsPct:         parseFloat(r['IRS_Pct']) || 0,
      subAlimRate:    parseFloat(r['Sub_Alim_Rate']) || 0,
      situacaoFiscal: r['Situacao_Fiscal'] || '',
      ativo:          true
    }));
}

// ── IRS ──────────────────────────────────────────────────────
function calcularIRS(rendimento, situacaoFiscal, ano) {
  ano = ano || new Date().getFullYear();
  situacaoFiscal = situacaoFiscal || '';
  const rows = _sheetData('Dim_IRS');
  for (const r of rows) {
    if (parseInt(r['Ano']) !== ano) continue;
    if (r['Categoria'] !== 'A') continue;
    if (r['Situacao_Fiscal'] !== situacaoFiscal) continue;
    const min = parseFloat(r['Rendimento_Min']) || 0;
    const maxRaw = r['Rendimento_Max'];
    const max = (maxRaw === '' || maxRaw === null || maxRaw === undefined) ? Infinity : parseFloat(maxRaw);
    if (rendimento >= min && rendimento < max) {
      const taxa = parseFloat(r['Taxa_Marginal_Pct']) || 0;
      const parcela = parseFloat(r['Parcela_Abater']) || 0;
      const efetiva = rendimento > 0 ? Math.max(0, taxa - (parcela / rendimento) * 100) : 0;
      return { taxaMarginal: taxa, parcelaAbater: parcela, taxaEfetiva: Math.round(efetiva * 100) / 100 };
    }
  }
  return { taxaMarginal: 0, parcelaAbater: 0, taxaEfetiva: 0 };
}

// ── Calcular Planeamento ─────────────────────────────────────
function calcularPlaneamento(dados) {
  const params = getConfiguracoes();
  const funcionarios = getFuncionarios();

  const TSU_EMP   = parseFloat(params['TSU_EMP_PCT'])  || 23.75;
  const TSU_FUNC  = parseFloat(params['TSU_FUNC_PCT']) || 11.00;
  const KM_RATE   = parseFloat(params['KM_RATE'])      || 0.40;
  const SUB_ALIM_RATE = parseFloat(params['SUB_ALIM_RATE']) || 0;
  const IVA_PCT   = Number.isFinite(parseFloat(params['IVA_PCT'])) ? parseFloat(params['IVA_PCT']) : 0;

  const AC_LIMITE_ALTO  = parseFloat(params['AC_LIMITE_ALTO'])  || 1355;
  const AC_LIMITE_MEDIO = parseFloat(params['AC_LIMITE_MEDIO']) || 2;
  const AC_INTER_ALTO   = parseFloat(params['AC_INTER_ALTO'])   || 148.91;
  const AC_INTER_MEDIO  = parseFloat(params['AC_INTER_MEDIO'])  || 0;
  const AC_INTER_BAIXO  = parseFloat(params['AC_INTER_BAIXO'])  || 111.88;
  const AC_NACI_ALTO    = parseFloat(params['AC_NACI_ALTO'])    || 62.75;
  const AC_NACI_MEDIO   = parseFloat(params['AC_NACI_MEDIO'])   || 0;
  const AC_NACI_BAIXO   = parseFloat(params['AC_NACI_BAIXO'])   || 46.86;

  function calcAcInter(salario) {
    if (salario >= AC_LIMITE_ALTO) return AC_INTER_ALTO;
    if (salario >= AC_LIMITE_MEDIO) return AC_INTER_MEDIO;
    return AC_INTER_BAIXO;
  }
  function calcAcNaci(salario) {
    if (salario >= AC_LIMITE_ALTO) return AC_NACI_ALTO;
    if (salario >= AC_LIMITE_MEDIO) return AC_NACI_MEDIO;
    return AC_NACI_BAIXO;
  }

  const resultado = { funcionarios: [], totais: {}, custosFixos: {}, budgetVariavel: {} };
  let totalFaturacaoSemIVA = 0;
  let totalIVA = 0;

  dados.funcionarios.forEach(fd => {
    const func = funcionarios.find(f => f.id === fd.id);
    if (!func) return;

    const taxaDiaria  = func.taxaDiaria;
    const dias        = parseInt(fd.dias) || 0;
    const bonus       = parseFloat(fd.bonus) || 0;
    const bonusAnual  = parseFloat(fd.bonusAnual) || 0;
    const temIVA      = fd.temIVA === true || fd.temIVA === 'true';

    const subtotalDias   = taxaDiaria * dias;
    const subtotalSemIVA = subtotalDias + bonus + bonusAnual;
    const ivaValor       = temIVA ? subtotalSemIVA * (IVA_PCT / 100) : 0;
    const totalInvoice   = subtotalSemIVA + ivaValor;

    totalFaturacaoSemIVA += subtotalSemIVA;
    totalIVA += ivaValor;

    const salarioBase    = func.salarioBase;
    const diasTrab       = parseInt(fd.diasTrab) || func.diasBase;
    const diasSubAlim    = diasTrab;
    const acInterDias    = parseInt(fd.acInterDias) || 0;
    const acNaciDias     = parseInt(fd.acNaciDias) || 0;
    const km             = parseFloat(fd.km) || 0;
    const desconto       = parseFloat(fd.desconto) || 0;

    const subAlimRate    = SUB_ALIM_RATE;
    const subAlimTotal   = diasSubAlim * subAlimRate;

    const acInterRate    = calcAcInter(salarioBase);
    const acInterTotal   = acInterDias * acInterRate;

    const acNaciRate     = calcAcNaci(salarioBase);
    const acNaciTotal    = acNaciDias * acNaciRate;

    const kmTotal        = km * KM_RATE;
    const outrosNaoTrib  = acInterTotal + acNaciTotal + kmTotal;

    const diasBase = parseInt(func.diasBase, 10) || 0;
    const rendTributavel = diasBase > 0 ? salarioBase * (diasTrab / diasBase) : 0;
    const tsuFuncValor   = Math.round((rendTributavel * (TSU_FUNC / 100) + Number.EPSILON) * 100) / 100;
    const irsPct         = func.irsPct || 0;
    const irsValor       = Math.floor(rendTributavel * (irsPct / 100));

    // Líquido salarial não inclui subsídio, ajudas ou Km; esses valores são
    // despesas separadas no ledger.
    const salarioLiquido = _centimos(rendTributavel - tsuFuncValor - irsValor - desconto);
    const salarioBrutoTotal = _centimos(rendTributavel);

    const tsuEmpValor    = salarioBase * (TSU_EMP / 100);
    const custoTotalEmpresa = salarioBase + tsuEmpValor;

    resultado.funcionarios.push({
      id: func.id, nome: func.nome,
      invoice: { taxaDiaria, dias, subtotalDias, bonus, bonusAnual, temIVA, ivaValor, subtotalSemIVA, totalInvoice },
      salario: {
        salarioBase, diasTrab, diasBase: func.diasBase,
        diasSubAlim, subAlimRate, subAlimTotal,
        acInterDias, acInterRate, acInterTotal,
        acNaciDias, acNaciRate, acNaciTotal,
        km, kmTotal, outrosNaoTrib,
        rendTributavel, tsuFuncPct: TSU_FUNC, tsuFuncValor,
        irsPct, irsValor, desconto,
        salarioBrutoTotal, salarioLiquido,
        tsuEmpPct: TSU_EMP, tsuEmpValor, custoTotalEmpresa
      }
    });
  });

  const totalFaturacao = totalFaturacaoSemIVA + totalIVA;

  const totalSalariosBruto   = resultado.funcionarios.reduce((s,f) => s + f.salario.salarioBase, 0);
  const totalTSUEmp          = resultado.funcionarios.reduce((s,f) => s + f.salario.tsuEmpValor, 0);
  const totalTSUFunc         = resultado.funcionarios.reduce((s,f) => s + f.salario.tsuFuncValor, 0);
  const totalDUC             = resultado.funcionarios.reduce((s,f) => s + f.salario.irsValor, 0);
  const totalSubAlim         = resultado.funcionarios.reduce((s,f) => s + f.salario.subAlimTotal, 0);
  const totalACInter         = resultado.funcionarios.reduce((s,f) => s + f.salario.acInterTotal, 0);
  const totalACNaci          = resultado.funcionarios.reduce((s,f) => s + f.salario.acNaciTotal, 0);
  const totalKM              = resultado.funcionarios.reduce((s,f) => s + f.salario.kmTotal, 0);
  const totalSalariosLiq     = resultado.funcionarios.reduce((s,f) => s + f.salario.salarioLiquido, 0);
  const totalCustoEmpresa    = resultado.funcionarios.reduce((s,f) => s + f.salario.custoTotalEmpresa, 0);

  const cf = dados.custosFixos || {};
  const contadorBase = parseFloat(cf.contador) || 0;
  const custosFixosCalc = {
    irc:          parseFloat(cf.irc) || 0,
    banco:        parseFloat(cf.banco) || 0,
    contador:     contadorBase,
    contadorIVA:  contadorBase * (1 + IVA_PCT / 100),
    seguroSaude:  parseFloat(cf.seguroSaude) || 0,
    internet:     parseFloat(cf.internet) || 0,
    telefone:     parseFloat(cf.telefone) || 0,
  };
  const totalCustosFixos = custosFixosCalc.irc + custosFixosCalc.banco +
    custosFixosCalc.contadorIVA + custosFixosCalc.seguroSaude +
    custosFixosCalc.internet + custosFixosCalc.telefone;

  const bv = dados.budgetVariavel || {};
  const budgetCalc = {
    restaurante:    parseFloat(bv.restaurante) || 0,
    materialEsc:    parseFloat(bv.materialEsc) || 0,
    materialLimp:   parseFloat(bv.materialLimp) || 0,
    materialElet:   parseFloat(bv.materialElet) || 0,
    programas:      parseFloat(bv.programas) || 0,
    vouchers:       parseFloat(bv.vouchers) || 0,
    limpeza:        parseFloat(bv.limpeza) || 0,
    reembolso:      parseFloat(bv.reembolso) || 0,
    hoteis:         parseFloat(bv.hoteis) || 0,
    partLucros:     parseFloat(bv.partLucros) || 0,
    outros:         parseFloat(bv.outros) || 0,
  };
  const totalBudget = Object.values(budgetCalc).reduce((s, v) => s + v, 0);

  // Nota: totalIVA (IVA faturado) NÃO entra no Custo Total — é só informativo
  // aqui (card "IVA do Mês"). O IVA só vira despesa real quando marcado como
  // pago no menu "Faturação e IVA" (marcarIVAPago), porque o valor a pagar de
  // facto (líquido de créditos) é diferente do IVA faturado no mês.
  const totalCustoMensal = totalCustoEmpresa + totalSubAlim + totalACInter + totalACNaci +
    totalKM + totalDUC + totalTSUFunc + totalCustosFixos + totalBudget;

  resultado.totais = {
    totalFaturacaoSemIVA, totalIVA, totalFaturacao,
    totalSalariosBruto, totalTSUEmp, totalTSUFunc, totalDUC,
    totalSubAlim, totalACInter, totalACNaci, totalKM,
    totalSalariosLiq, totalCustoEmpresa,
    totalCustosFixos, totalBudget,
    totalCustoMensal,
    resultado: totalFaturacao - totalCustoMensal
  };

  resultado.custosFixos  = custosFixosCalc;
  resultado.budgetVariavel = budgetCalc;
  resultado.config = { ivaPct: IVA_PCT, kmRate: KM_RATE };

  return resultado;
}

// ── Guardar (dividido em 3 ações independentes) ───────────────
function guardarFaturacao(dados) {
  const ano = parseInt(dados.ano), mes = parseInt(dados.mes);
  const periodoId = _periodoId(ano, mes), mesNome = _mesNome(mes), agora = new Date();
  const calc = calcularPlaneamento(dados);

  _limparPeriodo('Fact_Invoices', periodoId);
  calc.funcionarios.forEach(f => {
    const inv = f.invoice;
    _criarLinhaComId('Fact_Invoices', {
      ID_Periodo:periodoId, Mes_Nome:mesNome, ID_Funcionario:f.id, Nome:f.nome,
      Taxa_Diaria:inv.taxaDiaria, Dias:inv.dias, Subtotal_Dias:inv.subtotalDias,
      Bonus:inv.bonus, Bonus_Anual:inv.bonusAnual,
      IVA_Pct:inv.temIVA ? calc.config.ivaPct : 0, IVA_Valor:inv.ivaValor, Total_Invoice:inv.totalInvoice,
      Data_Registo:agora, Notas:dados.notas || '', Recebido:false, Data_Recebimento:''
    });
  });
  _recalcResumoMensal(periodoId);
  return { ok: true, periodo: periodoId, calc };
}

function guardarSalarios(dados) {
  const ano = parseInt(dados.ano), mes = parseInt(dados.mes);
  const periodoId = _periodoId(ano, mes), mesNome = _mesNome(mes), agora = new Date();
  const calc = calcularPlaneamento(dados);

  _limparPeriodo('Fact_Salarios', periodoId);
  calc.funcionarios.forEach(f => {
    const sal = f.salario;
    _criarLinhaComId('Fact_Salarios', {
      ID_Periodo:periodoId, Mes_Nome:mesNome, ID_Funcionario:f.id, Nome:f.nome,
      Salario_Base:sal.salarioBase, Dias_Trabalhados:sal.diasTrab, Dias_Base:sal.diasBase,
      SubAlim_Dias:sal.diasSubAlim, SubAlim_Rate:sal.subAlimRate, SubAlim_Total:sal.subAlimTotal,
      AC_Inter_Dias:sal.acInterDias, AC_Inter_Rate:sal.acInterRate, AC_Inter_Total:sal.acInterTotal,
      AC_Naci_Dias:sal.acNaciDias, AC_Naci_Rate:sal.acNaciRate, AC_Naci_Total:sal.acNaciTotal,
      KM:sal.km, KM_Rate:calc.config.kmRate, KM_Total:sal.kmTotal,
      Outros_Nao_Trib:sal.outrosNaoTrib, Rend_Tributavel:sal.rendTributavel, Salario_Bruto:sal.salarioBrutoTotal,
      TSU_Emp_Pct:sal.tsuEmpPct, TSU_Emp_Valor:sal.tsuEmpValor,
      TSU_Func_Pct:sal.tsuFuncPct, TSU_Func_Valor:sal.tsuFuncValor,
      IRS_Pct:sal.irsPct, IRS_Valor:sal.irsValor, Salario_Liquido:sal.salarioLiquido,
      Custo_Total_Empresa:sal.custoTotalEmpresa, Data_Registo:agora, Notas:dados.notas || '', Desconto:sal.desconto || 0
    });
  });
  _sincronizarDespesasSalariaisPendentes(periodoId);
  _recalcResumoMensal(periodoId);
  return { ok: true, periodo: periodoId, calc };
}

function _componentesDespesaSalario(r) {
  const pid=String(r.ID_Periodo),func=String(r.ID_Funcionario||_norm(r.Nome));
  const tributavel=parseFloat(r.Rend_Tributavel)||parseFloat(r.Salario_Bruto)||0;
  const liquidoGravado=parseFloat(r.Salario_Liquido)||0;
  const liquidoCalculado=_centimos(tributavel-(parseFloat(r.TSU_Func_Valor)||0)-(parseFloat(r.IRS_Valor)||0)-(parseFloat(r.Desconto)||0));
  const salarioLiquido=tributavel>0&&liquidoGravado>tributavel ? liquidoCalculado : (liquidoGravado||liquidoCalculado);
  const defs=[
    ['salarios','Salários',salarioLiquido],['vale_refeicao','Vale Refeição',parseFloat(r.SubAlim_Total)||0],
    ['ac_inter','Ajuda de Custo Inter',parseFloat(r.AC_Inter_Total)||0],['ac_nacional','Ajuda de Custo Nacional',parseFloat(r.AC_Naci_Total)||0],
    ['km','Km',parseFloat(r.KM_Total)||0],['duc','DUC - Retenção IRS (Funcionários)',parseFloat(r.IRS_Valor)||0],
    ['tsu_empresa','TSU - Cont. Seg. Social (Empresa)',parseFloat(r.TSU_Emp_Valor)||0],
    ['tsu_funcionario','TSU - Cont. Seg. Social (Funcionário)',parseFloat(r.TSU_Func_Valor)||0]
  ];
  return defs.map(d=>({categoriaId:d[0],nome:d[1],valor:_centimos(d[2]),funcionario:func,
    nota:'salario_componente:'+pid+':'+func+':'+d[0]})).filter(x=>x.valor>0);
}

function _sincronizarDespesasSalariaisPendentes(pid, incluirPagas) {
  const salarios=_salariosUnicos(_factData('Fact_Salarios').filter(r=>String(r.ID_Periodo)===String(pid)));
  const sheet=_garantirColunaPagoDespesas(),despesas=_factData('Fact_Despesas');
  const rel={criadas:0,atualizadas:0,ignoradas:0};
  salarios.forEach(sal=>_componentesDespesaSalario(sal).forEach(c=>{
    const idx=despesas.findIndex(d=>d.Notas===c.nota);
    const jaPago=idx>=0&&_pagoBooleano(despesas[idx].Pago);
    if(jaPago&&!incluirPagas){rel.ignoradas++;return;}
    const mes=parseInt(String(pid).slice(4),10),ano=parseInt(String(pid).slice(0,4),10);
    const row={ID_Periodo:pid,Mes_Nome:_mesNome(mes),ID_Categoria:c.categoriaId,Categoria_Nome:c.nome,
      Descricao:c.nome+(c.funcionario?' — '+c.funcionario:''),Valor:c.valor,
      Data_Lancamento:new Date(ano,mes,0,12),Funcionario:c.funcionario,Notas:c.nota,Pago:jaPago};
    if(idx>=0){_setLinhaPorCabecalho(sheet,idx+2,Object.assign({ID:despesas[idx].ID},row));rel.atualizadas++;}
    else{const id=_criarLinhaComId('Fact_Despesas',row);despesas.push(Object.assign({ID:id},row));rel.criadas++;}
  }));
  return rel;
}

function guardarCustos(dados) {
  const ano = parseInt(dados.ano), mes = parseInt(dados.mes);
  const periodoId = _periodoId(ano, mes), mesNome = _mesNome(mes), agora = new Date();
  const calc = calcularPlaneamento(dados);

  _limparPeriodoTag('Fact_Despesas', periodoId, ['custo_fixo','budget']);
  const cf = calc.custosFixos;
  [
    ['impostos_estado', 'IRC', cf.irc],
    ['impostos_banco',  'Impostos (banco)', cf.banco],
    ['contador',        'Contador (+IVA)', cf.contadorIVA],
    ['seguro_saude',    'Seguro Saúde', cf.seguroSaude],
    ['internet',        'Internet', cf.internet],
    ['telefone',        'Telefone', cf.telefone],
  ].forEach(([catId, catNome, valor]) => {
    if (!valor) return;
    _criarLinhaComId('Fact_Despesas', {ID_Periodo:periodoId,Mes_Nome:mesNome,ID_Categoria:catId,
      Categoria_Nome:catNome,Descricao:catNome,Valor:valor,Data_Lancamento:agora,Funcionario:'',Notas:'custo_fixo',Pago:false});
  });

  const bv = calc.budgetVariavel;
  [
    ['restaurante',  'Restaurante',              bv.restaurante],
    ['material_esc', 'Material Escritório',      bv.materialEsc],
    ['material_limp','Material Limpeza',         bv.materialLimp],
    ['material_elet','Material Eletrónico',      bv.materialElet],
    ['programas',    'Programas / Serviços',     bv.programas],
    ['vouchers',     'Vouchers',                 bv.vouchers],
    ['limpeza',      'Limpeza',                  bv.limpeza],
    ['reembolso',    'Reembolso',                bv.reembolso],
    ['hoteis',       'Hotéis',                   bv.hoteis],
    ['part_lucros',  'Participação Lucros',      bv.partLucros],
    ['outros',       'Outros',                   bv.outros],
  ].forEach(([catId, catNome, valor]) => {
    if (!valor) return;
    _criarLinhaComId('Fact_Despesas', {ID_Periodo:periodoId,Mes_Nome:mesNome,ID_Categoria:catId,
      Categoria_Nome:catNome,Descricao:catNome,Valor:valor,Data_Lancamento:agora,Funcionario:'',Notas:'budget',Pago:false});
  });

  _recalcResumoMensal(periodoId);
  return { ok: true, periodo: periodoId, calc };
}

function _limparPeriodo(nomeAba, periodoId) {
  const s = _sheet(nomeAba);
  const last = s.getLastRow();
  if (last < 2) return;
  const vals = s.getRange(2, 2, last - 1, 1).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][0]) === String(periodoId)) s.deleteRow(i + 2);
  }
}

function _limparPeriodoTag(nomeAba, periodoId, tags) {
  const s = _sheet(nomeAba);
  const last = s.getLastRow();
  if (last < 2) return;
  const vals = s.getRange(2, 1, last - 1, 10).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    const periodo = String(vals[i][1]);
    const notas = String(vals[i][9]);
    if (periodo === String(periodoId) && tags.includes(notas)) {
      s.deleteRow(i + 2);
    }
  }
}

function getPlaneamento(params) {
  const periodoId = _periodoId(params.ano, params.mes);
  const invoices = _factData('Fact_Invoices').filter(r => String(r['ID_Periodo']) === String(periodoId));
  const salarios = _factData('Fact_Salarios').filter(r => String(r['ID_Periodo']) === String(periodoId));
  const despesas = _factData('Fact_Despesas').filter(r => String(r['ID_Periodo']) === String(periodoId));
  return { invoices, salarios, despesas, periodoId };
}

// ── Dashboard (otimizado: 1 leitura por aba) ──────────────────
// "Custo Total" em todo o dashboard = tudo que sai da conta.
// params.ano (opcional) muda o BLOCO ANUAL (cards anuais, detalhe mensal,
// custos por categoria, comparativo). O bloco mensal fica sempre no mês atual.
function getDashboard(params) {
  const hoje = new Date();
  const ano  = hoje.getFullYear();
  const mes  = hoje.getMonth() + 1;
  const anoSel = (params && parseInt(params.ano)) || ano; // ano do bloco anual
  const facts = _allFacts();

  const historico = [];
  for (let i = 11; i >= 0; i--) {
    let m = mes - i, a = ano;
    if (m <= 0) { m += 12; a -= 1; }
    const pid = _periodoId(a, m);
    const mov = _movimentosCaixaPeriodo(facts,a,m);
    const faturacao=_faturacaoEmitidaPeriodo(facts,a,m);
    historico.push({ periodo: pid, mesNome: _mesNome(m), ano: a,
      faturacao, custoEmp:0, despTotal:mov.pago, custoTotal:mov.pago,
      resultado:_centimos(faturacao-mov.pago) });
  }

  // ── Totais por ano (Faturação / Custo Total = tudo que sai da conta / Lucro) ──
  function _totaisAno(anoRef) {
    let fat = 0, custoTotal = 0;
    for (let m = 1; m <= 12; m++) {
      const pid = _periodoId(anoRef, m);
      const mov = _movimentosCaixaPeriodo(facts,anoRef,m);
      fat += _faturacaoEmitidaPeriodo(facts,anoRef,m); custoTotal += mov.pago;
    }
    return { faturacao: fat, custoTotal, lucro: fat - custoTotal };
  }
  const anoAnterior = anoSel - 1;
  const anual = _totaisAno(anoSel); // ano SELECIONADO — usado nos cards do topo
  const comparativoAnual = {
    anoAtual: anoSel, anoAnterior,
    atual: anual,
    anterior: _totaisAno(anoAnterior)
  };

  // ── Detalhe Mensal do ano selecionado (antiga página "Resumo Anual") ──
  const detalheMensal = [];
  for (let mm = 1; mm <= 12; mm++) {
    const pidM = _periodoId(anoSel, mm);
    const mov = _movimentosCaixaPeriodo(facts,anoSel,mm);
    const faturacao=_faturacaoEmitidaPeriodo(facts,anoSel,mm);
    detalheMensal.push({ mes: mm, mesNome: _mesNome(mm),
      faturacao, custoTotal: mov.pago, resultado:_centimos(faturacao-mov.pago),
      temDados: faturacao > 0 || mov.pago > 0 });
  }

  // ── Mês atual (Faturação / Custo Total / Resultado) ─────────
  const pidMensalSelecionado = _periodoId(anoSel, mes);
  const movMensal = _movimentosCaixaPeriodo(facts,anoSel,mes);
  const fatMensalSelecionada = _faturacaoEmitidaPeriodo(facts,anoSel,mes);
  const custoMensalSelecionado = movMensal.pago;
  const mensal = { faturacao: fatMensalSelecionada, custoTotal: custoMensalSelecionado,
    resultado: fatMensalSelecionada - custoMensalSelecionado };

  const params_ = getConfiguracoes();
  const saldoInicial = parseFloat(params_['SALDO_INICIAL']) || 0;
  // SALDO_INICIAL é o saldo em 1 de Janeiro de SALDO_INICIAL_ANO.
  // O saldo de hoje = SALDO_INICIAL + faturação − custos DESSE ANO EM DIANTE.
  // O histórico anterior (ex: 2025) fica de fora — já está "dentro" do
  // próprio SALDO_INICIAL. Configurável em Configurações → Parâmetros Globais.
  const saldoAnoBase = parseInt(params_['SALDO_INICIAL_ANO']) || ano;
  let totalFat=0,totalCustoAcumulado=0;
  for(let a=saldoAnoBase;a<=ano;a++)for(let mm=1;mm<=12;mm++){
    const mov=_movimentosCaixaPeriodo(facts,a,mm);totalFat+=mov.recebido;totalCustoAcumulado+=mov.pago;
  }
  const saldoAtual = saldoInicial + totalFat - totalCustoAcumulado;

  const pid = _periodoId(anoSel, mes);
  const invMes  = _porPeriodo(facts.invoices, pid);
  const salMes  = _porPeriodo(facts.salarios, pid);
  const funcAtivos = getFuncionarios().map(f => {
    const inv = invMes.find(r => r['ID_Funcionario'] === f.id);
    const sal = salMes.find(r => r['ID_Funcionario'] === f.id);
    return {
      id: f.id, nome: f.nome,
      invoice: inv ? parseFloat(inv['Total_Invoice'])||0 : null,
      salarioLiquido: sal ? parseFloat(sal['Salario_Liquido'])||0 : null,
      custoEmpresa: sal ? parseFloat(sal['Custo_Total_Empresa'])||0 : null,
      planeado: !!inv
    };
  });

  // ── Custos por Categoria — ano SELECIONADO ──────────────────
  // Soma tudo o que compõe o Custo Total: despesas por categoria + as
  // componentes salariais (a soma destas barras = card "Custo Total Anual").
  const cat = {};
  const addCat = (nome, v) => { if (v > 0.004) cat[nome] = (cat[nome] || 0) + v; };
  const anoStr = String(anoSel);
  for(let mm=1;mm<=12;mm++) _despesasPagasPeriodo(facts.despesas,anoSel,mm).forEach(r =>
    addCat(String(r['Categoria_Nome'] || 'Outros'), parseFloat(r['Valor']) || 0));
  const custosPorCategoria = Object.entries(cat)
    .map(([nome, valor]) => ({ nome, valor }))
    .sort((a, b) => b.valor - a.valor);

  return { ano, mes, mesSel: mes, mesNome: _mesNome(mes), anoSel, historico, anual, mensal, comparativoAnual,
    saldoAtual, saldoInicial, saldoAnoBase, funcionarios: funcAtivos,
    custosPorCategoria, detalheMensal };
}

// ── Resumo Mensal — detalhe de UM mês ─────────────────────────
function getResumoMensal(params) {
  const ano = parseInt(params.ano);
  const mes = parseInt(params.mes);
  const pid = _periodoId(ano, mes);
  const facts = _allFacts();

  const invs  = _porPeriodo(facts.invoices, pid);
  const sals  = _salariosUnicos(_porPeriodo(facts.salarios, pid)); // detalhe, não soma
  const custos = _custosDespesasPeriodo(facts.despesas,pid,{somentePagas:true});
  const desps = custos.linhas, cat = custos.porCategoria;
  const totalFaturacao = invs.reduce((s,r) => s + (parseFloat(r['Total_Invoice'])||0), 0);
  const totalIVA       = invs.reduce((s,r) => s + (parseFloat(r['IVA_Valor'])||0), 0);
  const totalSalLiq    = cat.salarios || 0;
  const totalTSUEmp    = cat.tsu_empresa || 0;
  const totalCustoEmp  = totalSalLiq + totalTSUEmp;
  const totalTSUFunc   = cat.tsu_funcionario || 0;
  const totalIRS       = cat.duc || 0;

  const despFixas = desps.filter(d => d['Notas'] === 'custo_fixo');
  const despBudget = desps.filter(d => d['Notas'] === 'budget');
  const despAvulsas = desps.filter(d => d['Notas'] !== 'custo_fixo' && d['Notas'] !== 'budget');

  const totalFixas   = despFixas.reduce((s,d) => s + (parseFloat(d['Valor'])||0), 0);
  const totalBudget  = despBudget.reduce((s,d) => s + (parseFloat(d['Valor'])||0), 0);
  const totalAvulsas = despAvulsas.reduce((s,d) => s + (parseFloat(d['Valor'])||0), 0);
  const totalDespesas = custos.total;
  const totalCustoMensal = custos.total;
  const resultado = totalFaturacao - totalCustoMensal;

  return {
    ano, mes, mesNome: _mesNome(mes), periodoId: pid,
    temDados: invs.length > 0 || desps.length > 0,
    invoices: invs, salarios: sals,
    despesasFixas: despFixas, despesasBudget: despBudget, despesasAvulsas: despAvulsas,
    totais: {
      totalFaturacao, totalIVA, totalCustoEmp, totalSalLiq,
      totalTSUEmp, totalTSUFunc, totalIRS,
      totalFixas, totalBudget, totalAvulsas, totalDespesas,
      totalCustoMensal, resultado
    }
  };
}

// ── Resumo — últimos 3 meses lado a lado (leve, só totais) ────
function getResumoUltimos3Meses(params) {
  const anoRef = parseInt(params.ano);
  const mesRef = parseInt(params.mes);
  const facts = _allFacts();
  const out = [];

  for (let i = 0; i < 3; i++) {
    let m = mesRef - i, a = anoRef;
    if (m <= 0) { m += 12; a -= 1; }
    const pid = _periodoId(a, m);
    const invs  = _porPeriodo(facts.invoices, pid);
    const sals  = _porPeriodo(facts.salarios, pid);
    const desps = _porPeriodo(facts.despesas, pid);

    const faturacao = invs.reduce((s,r) => s + (parseFloat(r['Total_Invoice'])||0), 0);
    const ct = _custoTotalPeriodo(facts, pid); // Custo Total = tudo que sai da conta

    out.push({
      ano: a, mes: m, mesNome: _mesNome(m), periodoId: pid,
      temDados: invs.length > 0 || sals.length > 0 || desps.length > 0,
      faturacao, custoEmp: ct.custoSalarial, despesas: ct.despesas,
      resultado: faturacao - ct.custoTotal
    });
  }
  return out; // mais recente primeiro
}

// ── Resumo Mensal — CACHE ("view") ──────────────────────────
// Em vez de recalcular tudo lendo Fact_Invoices/Fact_Salarios/Fact_Despesas
// inteiras a cada pedido, mantemos 1 linha por mês na aba Resumo_Mensal.
// Essa linha é recalculada (upsert) sempre que algo desse mês muda
// (guardarFaturacao/guardarSalarios/guardarCustos/registarDespesa/
// marcarReembolsado). A leitura fica O(nº de meses pedidos), não
// O(todas as linhas de todas as Facts).
const RESUMO_CACHE_SHEET = 'Resumo_Mensal';
const RESUMO_CACHE_COLS = [
  'ID_Periodo','Ano','Mes','Mes_Nome',
  'Faturacao','IVA_Faturado',
  'Salarios','ValeRefeicao','ACInter','ACNaci','Km','DUC','TSUEmpresa','TSUFuncionario','CustoEmpresa',
  'IRC','ImpostosBanco','Contador','SeguroSaude','Internet','Telefone',
  'Restaurante','MaterialEscritorio','MaterialLimpeza','MaterialEletronico','Programas','Vouchers','Limpeza',
  'Hoteis','ParticipacaoLucros','Outros','ReembolsoPago',
  'DespesasTotal','CustoTotal','Lucro','AtualizadoEm'
];
// Colunas de Fact_Salarios lidas por POSIÇÃO (mesma ordem em que
// guardarSalarios() as escreve) — evita depender do texto exato
// dos cabeçalhos dessa aba.
// "Custo Total" da empresa = TUDO que sai da conta: Salário+TSU Empresa
// (Custo_Total_Empresa) + Vale Refeição + Ajuda de Custo (Inter/Nacional)
// + Km + DUC (IRS retido) + TSU Funcionário + Despesas (Fact_Despesas).
const _SAL_COL = {
  ID_PERIODO: 1, SALARIO_BASE: 5, SUB_ALIM_TOTAL: 10,
  AC_INTER_TOTAL: 13, AC_NACI_TOTAL: 16, KM_TOTAL: 19,
  TSU_EMP_VALOR: 24, TSU_FUNC_VALOR: 26, IRS_VALOR: 28,
  SALARIO_LIQUIDO: 29, CUSTO_TOTAL_EMPRESA: 30
};

function _resumoSalariosDoMes(salDoMes) {
  const unicos = {};
  (salDoMes || []).forEach((row,i) => {
    const chave = String(row[_SAL_COL.ID_PERIODO]) + '|' + _norm(row[3] || row[4] || i);
    const anterior = unicos[chave];
    if (!anterior || (parseInt(row[0],10)||i) >= (parseInt(anterior[0],10)||anterior._ordem)) {
      row._ordem = i; unicos[chave] = row;
    }
  });
  const linhas = Object.keys(unicos).map(k => unicos[k]);
  const soma = idx => linhas.reduce((total,row) => total + (parseFloat(row[idx]) || 0), 0);
  const salarios = linhas.reduce((total,row) => {
    const base = parseFloat(row[_SAL_COL.SALARIO_BASE]) || 0;
    const liquido = parseFloat(row[_SAL_COL.SALARIO_LIQUIDO]) || 0;
    return total + (base > 0 && liquido > 0 ? Math.min(base,liquido) : (liquido || base));
  },0);
  return { Salarios:salarios, linhas, soma };
}

function _garantirColunasRecebimentoInvoices() {
  const s = _sheet('Fact_Invoices');
  const headers = _cabecalhos(s);
  ['Recebido','Data_Recebimento'].forEach(header => {
    if (headers.indexOf(header) >= 0) return;
    headers.push(header);
    s.getRange(1,headers.length).setValue(header);
  });
  return s;
}

function getAnosFaturas() {
  const anos = [...new Set(_factData('Fact_Invoices').map(r => {
    const periodo = String(r.ID_Periodo || '');
    return /^\d{6}$/.test(periodo) ? parseInt(periodo.slice(0,4),10) : null;
  }).filter(Boolean))].sort((a,b) => a-b);
  return anos.length ? anos : [new Date().getFullYear()];
}

function _validarPeriodoFaturas(params) {
  const ano = parseInt(params && params.ano,10), mes = parseInt(params && params.mes,10);
  if (!Number.isInteger(ano) || ano < 1900 || ano > 9999) throw new Error('Ano inválido.');
  if (!Number.isInteger(mes) || mes < 1 || mes > 12) throw new Error('Mês inválido.');
  return {ano,mes};
}

function getFaturasAReceber(params) {
  const periodo = _validarPeriodoFaturas(params);
  _garantirColunasRecebimentoInvoices();
  const pid = _periodoId(periodo.ano,periodo.mes);
  return _serializarParaCliente(_factData('Fact_Invoices').filter(r => String(r.ID_Periodo) === pid)
    .map(r => ({id:r.ID,periodo:r.ID_Periodo,nome:r.Nome || r.ID_Funcionario,descricao:r.Notas || '',
      valor:parseFloat(r.Total_Invoice)||0,recebido:_pagoBooleano(r.Recebido),dataRecebimento:r.Data_Recebimento || null})));
}

function marcarFaturaRecebida(dados) {
  if (!dados || !dados.dataRecebimento) throw new Error('Data de recebimento obrigatória.');
  const data = new Date(dados.dataRecebimento + (String(dados.dataRecebimento).length===10?'T12:00:00':''));
  if (isNaN(data.getTime())) throw new Error('Data de recebimento inválida.');
  const s = _garantirColunasRecebimentoInvoices(), rows = _factData('Fact_Invoices');
  const idx = rows.findIndex(r => String(r.ID) === String(dados.id));
  if (idx < 0) throw new Error('Fatura não encontrada.');
  _setLinhaPorCabecalho(s,idx+2,{Recebido:true,Data_Recebimento:data});
  return {ok:true,recebido:true,dataRecebimento:_serializarParaCliente(data)};
}

function desmarcarFaturaRecebida(dados) {
  const id = dados && typeof dados === 'object' ? dados.id : dados;
  const s = _garantirColunasRecebimentoInvoices(), rows = _factData('Fact_Invoices');
  const idx = rows.findIndex(r => String(r.ID) === String(id));
  if (idx < 0) throw new Error('Fatura não encontrada.');
  _setLinhaPorCabecalho(s,idx+2,{Recebido:false,Data_Recebimento:''});
  return {ok:true,recebido:false};
}

function marcarComponenteSalarialPago(dados) {
  if (!dados || !dados.dataPagamento) throw new Error('Data de pagamento obrigatória.');
  const data = new Date(dados.dataPagamento + (String(dados.dataPagamento).length===10?'T12:00:00':''));
  if (isNaN(data.getTime())) throw new Error('Data de pagamento inválida.');
  const rows=_factData('Fact_Despesas'),idx=rows.findIndex(r=>r.Notas===dados.chave);
  if(idx<0)throw new Error('Componente salarial não encontrado.');
  return marcarDespesaPaga({id:rows[idx].ID,valor:dados.valor===undefined?rows[idx].Valor:dados.valor,dataPagamento:dados.dataPagamento});
}

function desmarcarComponenteSalarialPago(dados) {
  const s=_garantirColunaPagoDespesas(),rows=_factData('Fact_Despesas');
  const idx=rows.findIndex(r=>r.Notas===dados.chave);
  if(idx>=0){_setLinhaPorCabecalho(s,idx+2,{Pago:false});_recalcResumoMensal(rows[idx].ID_Periodo);}
  return {ok:true};
}

function getDespesasPendentesDoMes(params) {
  const pid=_periodoId(parseInt(params.ano,10),parseInt(params.mes,10));
  return _serializarParaCliente(_factData('Fact_Despesas').filter(r=>String(r.ID_Periodo)===pid&&!_pagoBooleano(r.Pago)));
}

function marcarDespesaPaga(dados) {
  const valor=_numeroFinanceiro(dados.valor,'Valor');
  if(valor<=0)throw new Error('Valor deve ser maior que zero.');
  const data=new Date(String(dados.dataPagamento||'')+(String(dados.dataPagamento||'').length===10?'T12:00:00':''));
  if(isNaN(data.getTime()))throw new Error('Data de pagamento inválida.');
  const s=_garantirColunaPagoDespesas(),rows=_factData('Fact_Despesas');
  const idx=rows.findIndex(r=>String(r.ID)===String(dados.id));
  if(idx<0)throw new Error('Despesa não encontrada.');
  _setLinhaPorCabecalho(s,idx+2,{Valor:valor,Data_Lancamento:data,Pago:true});
  _recalcResumoMensal(rows[idx].ID_Periodo);
  return {ok:true,id:rows[idx].ID,periodo:rows[idx].ID_Periodo};
}

function desmarcarDespesaPaga(dados) {
  const id=dados&&typeof dados==='object'?dados.id:dados,s=_garantirColunaPagoDespesas(),rows=_factData('Fact_Despesas');
  const idx=rows.findIndex(r=>String(r.ID)===String(id));
  if(idx<0)throw new Error('Despesa não encontrada.');
  _setLinhaPorCabecalho(s,idx+2,{Pago:false});_recalcResumoMensal(rows[idx].ID_Periodo);
  return {ok:true,id:rows[idx].ID};
}
// Soma de todas as colunas de Fact_Salarios que representam saída real
// de caixa da empresa (usada para "Custo Total" em todo o app).
function _custoTotalSaidaCaixa(salDoMes) {
  const resumo = _resumoSalariosDoMes(salDoMes), linhas = resumo.linhas;
  const somaSal = idx => linhas.reduce((s,row) => s + (idx === _SAL_COL.IRS_VALOR
    ? _numeroFinanceiro(row[idx], 'IRS_Valor') : (parseFloat(row[idx])||0)), 0);
  return (resumo.Salarios > 0
       ? resumo.Salarios + somaSal(_SAL_COL.TSU_EMP_VALOR)
       : somaSal(_SAL_COL.CUSTO_TOTAL_EMPRESA))  // compatibilidade com linhas legadas
       + somaSal(_SAL_COL.SUB_ALIM_TOTAL)         // Vale Refeição
       + somaSal(_SAL_COL.AC_INTER_TOTAL)         // Ajuda de Custo Inter
       + somaSal(_SAL_COL.AC_NACI_TOTAL)          // Ajuda de Custo Nacional
       + somaSal(_SAL_COL.KM_TOTAL)               // Km
       + somaSal(_SAL_COL.TSU_FUNC_VALOR)         // TSU Funcionário
       + somaSal(_SAL_COL.IRS_VALOR);             // DUC (IRS retido)
}
// [chave na cache, ID canônico em Fact_Despesas]
const RESUMO_CACHE_CATS = [
  ['IRC','impostos_estado'],['ImpostosBanco','impostos_banco'],['Contador','contador'],
  ['SeguroSaude','seguro_saude'],['Internet','internet'],['Telefone','telefone'],
  ['Restaurante','restaurante'],['MaterialEscritorio','material_esc'],['MaterialLimpeza','material_limp'],
  ['MaterialEletronico','material_elet'],['Programas','programas'],['Vouchers','vouchers'],
  ['Limpeza','limpeza'],['Hoteis','hoteis'],['ParticipacaoLucros','part_lucros'],['Outros','outros'],
];
// [chave na cache, rótulo mostrado na UI]
const RESUMO_CACHE_LABELS = {
  IRC: 'Impostos (estado) IRC', ImpostosBanco: 'Impostos (banco)', Contador: 'Contador',
  SeguroSaude: 'Seguro Saúde', Internet: 'Internet', Telefone: 'Telefone',
  Restaurante: 'Restaurante', MaterialEscritorio: 'Material Escritório',
  MaterialLimpeza: 'Material de Limpeza', MaterialEletronico: 'Material Eletrónico',
  Programas: 'Programas | Serviços online', Vouchers: 'Vouchers', Limpeza: 'Limpeza',
  Hoteis: 'Hotéis', ParticipacaoLucros: 'Participação Lucros', Outros: 'Outros'
};

function _norm(s) {
  return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim().toLowerCase();
}

// Converte o nome usado em Dim_Pagamentos no ID canônico de Fact_Despesas.
// Mantém também aliases históricos para que linhas antigas continuem a somar
// na categoria correta antes mesmo de serem migradas ao abrir Contas a Pagar.
function _idCategoriaPagamento(nome) {
  const n = _norm(nome).replace(/\s+/g, ' ');
  const ids = {
    'contador':'contador', 'contador (+iva)':'contador',
    'seguro saude':'seguro_saude', 'internet':'internet', 'telefone':'telefone',
    'taxa do banco':'impostos_banco', 'impostos (banco)':'impostos_banco',
    'programas / saas':'programas', 'programas / servicos':'programas',
    'programas | servicos online':'programas', 'software':'programas',
    'restaurante':'restaurante', 'material escritorio':'material_esc',
    'material de limpeza':'material_limp', 'material limpeza':'material_limp',
    'material eletronico':'material_elet', 'vouchers':'vouchers',
    'limpeza':'limpeza', 'hoteis':'hoteis', 'outros':'outros',
    'irc':'impostos_estado', 'impostos (estado) irc':'impostos_estado',
    'salarios':'salarios', 'salario':'salarios', 'vale refeicao':'vale_refeicao',
    'ajuda de custo inter':'ac_inter', 'ajuda de custo nacional':'ac_nacional',
    'km':'km', 'duc - retencao irs (funcionarios)':'duc',
    'tsu - cont. seg. social (empresa)':'tsu_empresa',
    'tsu - cont. seg. social (funcionario)':'tsu_funcionario'
  };
  return ids[n] || n.replace(/[^a-z0-9]+/g, '_').replace(/^_+|_+$/g, '') || 'outros';
}

function _idCategoriaEfetiva(despesa) {
  const id = String(despesa && despesa.ID_Categoria || '');
  const nota = String(despesa && despesa.Notas || '');
  return !id || id === 'pagamento_fixo' || nota.indexOf('pagamento:') === 0
    ? _idCategoriaPagamento(despesa.Categoria_Nome) : id;
}

function _calcularResumoMensal(pid, facts) {
  const ano = parseInt(String(pid).substring(0, 4));
  const mes = parseInt(String(pid).substring(4, 6));

  const invoices = (facts.invoices || []).filter(r => String(r.ID_Periodo)===String(pid));
  const faturacao    = invoices.reduce((s,r) => s + (parseFloat(r['Total_Invoice'])||0), 0);
  const ivaFaturado   = invoices.reduce((s,r) => s + (parseFloat(r['IVA_Valor'])||0), 0);

  const despesas = _despesasPagasPeriodo(facts.despesas || [],ano,mes);
  const despesasTotal = despesas.reduce((s,r) => s + (parseFloat(r['Valor'])||0), 0);
  const reembolsoPago = despesas.reduce((s,r) => _idCategoriaEfetiva(r)==='reembolso' ? s+(parseFloat(r['Valor'])||0) : s, 0);
  const catVals = {};
  RESUMO_CACHE_CATS.forEach(([chave, categoriaId]) => {
    catVals[chave] = despesas.reduce((s,r) => _idCategoriaEfetiva(r)===categoriaId ? s+(parseFloat(r['Valor'])||0) : s, 0);
  });

  const porCat = id => despesas.reduce((s,r)=>_idCategoriaEfetiva(r)===id?s+(parseFloat(r.Valor)||0):s,0);
  const custoEmpresa = porCat('salarios') + porCat('tsu_empresa');
  const custoTotal = despesasTotal;
  const lucro = faturacao - custoTotal;

  const row = {
    ID_Periodo: pid, Ano: ano, Mes: mes, Mes_Nome: _mesNome(mes),
    Faturacao: faturacao, IVA_Faturado: ivaFaturado,
    Salarios: porCat('salarios'), ValeRefeicao: porCat('vale_refeicao'),
    ACInter:porCat('ac_inter'), ACNaci:porCat('ac_nacional'), Km:porCat('km'), DUC:porCat('duc'),
    TSUEmpresa:porCat('tsu_empresa'), TSUFuncionario:porCat('tsu_funcionario'),
    CustoEmpresa: custoEmpresa,
    ReembolsoPago: reembolsoPago,
    DespesasTotal: despesasTotal, CustoTotal: custoTotal, Lucro: lucro,
    AtualizadoEm: new Date()
  };
  RESUMO_CACHE_CATS.forEach(([chave]) => { row[chave] = catVals[chave]; });

  return row;
}

// Recalcula e grava (upsert) a linha do período `pid` na aba Resumo_Mensal.
function _recalcResumoMensal(pid) {
  const row = _calcularResumoMensal(pid, {
    invoices:_factData('Fact_Invoices'), despesas:_factData('Fact_Despesas')
  });

  const linhaArr = RESUMO_CACHE_COLS.map(c => row[c] !== undefined ? row[c] : '');
  _upsertLinha(RESUMO_CACHE_SHEET, 'ID_Periodo', pid, linhaArr);
  return row;
}

function reconstruirResumoMensal() {
  const periodos=[...new Set(_factData('Fact_Despesas').map(r=>String(r.ID_Periodo||'')).filter(p=>/^\d{6}$/.test(p)))].sort();
  const erros=[];
  periodos.forEach(pid=>{try{_recalcResumoMensal(pid);}catch(e){erros.push({periodo:pid,erro:e.message});}});
  return {periodos:periodos.length,erros};
}

// Insere ou atualiza (por valor de uma coluna-chave) uma linha numa aba.
function _upsertLinha(nomeAba, colunaChave, valorChave, linhaArr) {
  const s = _sheet(nomeAba);
  const last = s.getLastRow();
  const headers = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0];
  const idxChave = headers.indexOf(colunaChave);
  if (last >= 2) {
    const chaves = s.getRange(2, idxChave + 1, last - 1, 1).getValues();
    for (let i = 0; i < chaves.length; i++) {
      if (String(chaves[i][0]) === String(valorChave)) {
        s.getRange(i + 2, 1, 1, linhaArr.length).setValues([linhaArr]);
        return;
      }
    }
  }
  s.appendRow(linhaArr);
}

function getResumoComparativo(params) {
  const anoRef = parseInt(params.ano);

  const periodos = [];
  for (let m = 1; m <= 12; m++) {
    periodos.push({ ano: anoRef, mes: m, mesNome: _mesNome(m), pid: _periodoId(anoRef, m) });
  }

  const facts = _allFacts(), linhaPorPid = {};
  periodos.forEach(p => {
    linhaPorPid[p.pid] = _calcularResumoMensal(p.pid,facts);
  });
  const val = (pid, campo) => parseFloat(linhaPorPid[pid][campo]) || 0;

  const linhasFixas = [
    { label: 'Salários',                              valores: periodos.map(p => val(p.pid,'Salarios')) },
    { label: 'Vale Refeição',                          valores: periodos.map(p => val(p.pid,'ValeRefeicao')) },
    { label: 'Ajuda de Custo Inter',                   valores: periodos.map(p => val(p.pid,'ACInter')) },
    { label: 'Ajuda de Custo Nacional',                valores: periodos.map(p => val(p.pid,'ACNaci')) },
    { label: 'Km',                                     valores: periodos.map(p => val(p.pid,'Km')) },
    { label: 'DUC - Retenção IRS (Funcionários)',      valores: periodos.map(p => val(p.pid,'DUC')) },
    { label: 'TSU - Cont. Seg. Social (Empresa)',      valores: periodos.map(p => val(p.pid,'TSUEmpresa')) },
    { label: 'TSU - Cont. Seg. Social (Funcionário)',  valores: periodos.map(p => val(p.pid,'TSUFuncionario')) },
  ];
  RESUMO_CACHE_CATS.forEach(([chave]) => {
    linhasFixas.push({ label: RESUMO_CACHE_LABELS[chave], valores: periodos.map(p => val(p.pid, chave)) });
  });
  linhasFixas.push({ label: 'Reembolso (pago no mês)', valores: periodos.map(p => val(p.pid,'ReembolsoPago')) });

  return {
    periodos,
    totais: {
      faturacao: periodos.map(p => val(p.pid,'Faturacao')),
      custoTotal: periodos.map(p => val(p.pid,'CustoTotal')),
      lucro: periodos.map(p => val(p.pid,'Lucro')),
      ivaFaturado: periodos.map(p => val(p.pid,'IVA_Faturado')),
    },
    linhas: linhasFixas
  };
}

// ── Resumo Anual ─────────────────────────────────────────────
function getResumoAnual(ano) {
  ano = ano || new Date().getFullYear();
  const facts = _allFacts();
  const resumo = [];
  for (let mes = 1; mes <= 12; mes++) {
    const pid = _periodoId(ano, mes);
    const desps = _porPeriodo(facts.despesas, pid);
    const mov = _movimentosCaixaPeriodo(facts,ano,mes);
    const faturacao = _faturacaoEmitidaPeriodo(facts,ano,mes);
    const ct = _custoTotalPeriodo(facts, pid);
    resumo.push({ mes, mesNome: _mesNome(mes), periodoId: pid,
      faturacao, custoEmpresa: ct.custoTotal, despesas: ct.despesas,
      resultado: faturacao - ct.custoTotal,
      temDados: faturacao > 0 || desps.length > 0 });
  }
  return { ano, resumo };
}

// ── Despesas avulsas ─────────────────────────────────────────
function registarDespesa(despesa) {
  despesa = despesa || {};
  const valor = _valorNaoNegativo(despesa.valor, 'Valor');
  const categoria = _categoriaAtiva(despesa.categoriaId);
  const hoje = new Date();
  const data = despesa.data ? new Date(despesa.data) : hoje;
  const mes  = data.getMonth() + 1;
  const ano  = data.getFullYear();
  const pid  = _periodoId(ano, mes);
  _garantirColunaPagoDespesas();
  _criarLinhaComId('Fact_Despesas', {ID_Periodo:pid,Mes_Nome:_mesNome(mes),ID_Categoria:categoria.id,
    Categoria_Nome:categoria.nome,Descricao:despesa.descricao || '',Valor:valor,Data_Lancamento:data,
    Funcionario:despesa.funcionario || '',Notas:despesa.notas || '',Pago:true});
  _recalcResumoMensal(pid);
  return { ok: true, periodo: pid };
}

function getCategorias() {
  return _sheetData('Dim_Categorias')
    .filter(r => r['Ativa'] === true || r['Ativa'] === 'TRUE')
    .map(r => ({ id: r['ID'], nome: r['Nome'], tipo: r['Tipo'], subtipo: r['Subtipo'] }));
}

// Cria uma categoria nova em Dim_Categorias (usado pelo menu Fornecedores
// e por qualquer sítio que precise de "+ Nova categoria" no futuro).
// Constrói a linha por nome de cabeçalho, para não depender da ordem
// exata das colunas dessa aba.
function criarCategoria(dados) {
  const nome = (dados.nome || '').trim();
  if (!nome) return { ok: false, erro: 'Nome obrigatório' };

  // evita duplicados (comparação sem acentos/maiúsculas)
  return _comDocumentLock(() => {
    const existentes = _sheetData('Dim_Categorias');
    const jaExiste = existentes.find(r => _norm(r['Nome']) === _norm(nome));
    if (jaExiste) return { ok: true, categoriaId: jaExiste['ID'], categorias: getCategorias(), jaExistia: true };
    const s = _sheet('Dim_Categorias');
    const baseId = dados.id || ('cat_' + new Date().getTime());
    let novoId = baseId;
    let sufixo = 2;
    while (existentes.some(row => String(row.ID) === String(novoId))) novoId = baseId + '_' + sufixo++;
    _appendPorCabecalho(s, {ID:novoId,Nome:nome,Tipo:dados.tipo || 'Despesa',Subtipo:dados.subtipo || '',Ativa:true});
    return { ok: true, categoriaId: novoId, categorias: getCategorias() };
  });
}

// ── Pendências compartilhadas: reembolsos e despesas futuras ──
// Fact_Reembolsos é uma fila TEMPORÁRIA compartilhada. Tipo distingue
// reembolsos de despesas futuras; Data_Prevista só é usada pelas futuras.
function _garantirEstruturaPendencias() {
  const s = _sheet('Fact_Reembolsos');
  const headers = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0];
  ['Tipo','Data_Prevista'].forEach(nome => {
    if (headers.indexOf(nome) < 0) {
      headers.push(nome);
      s.getRange(1, headers.length).setValue(nome);
    }
  });
  const tipoCol = headers.indexOf('Tipo') + 1;
  if (s.getLastRow() > 1) {
    const tipos = s.getRange(2, tipoCol, s.getLastRow() - 1, 1).getValues();
    tipos.forEach((row, i) => {
      if (!String(row[0] || '').trim()) s.getRange(i + 2, tipoCol).setValue('Reembolso');
    });
  }
  SpreadsheetApp.flush();
  return {sheet:s, headers};
}

function _linhaPorCabecalho(headers, dados) {
  return headers.map(h => dados[h] === undefined ? '' : dados[h]);
}

function _categoriaAtiva(categoriaId) {
  const categoria = getCategoriasTodas().find(c => String(c.id) === String(categoriaId) && c.ativa);
  if (!categoria) throw new Error('Categoria inválida ou inativa.');
  return categoria;
}

function _valorNaoNegativo(valor, campo) {
  const numero = _numeroFinanceiro(valor, campo || 'Valor');
  if (numero < 0) throw new Error((campo || 'Valor') + ' deve ser não negativo.');
  return numero;
}

// Quando um reembolso é marcado como pago, a despesa é criada em
// Quando um reembolso é marcado como pago, a despesa é criada em
// Fact_Despesas (fonte definitiva) e a linha aqui é apagada — por
// isso a aba fica sempre pequena e rápida de ler.
function getReembolsos() {
  // filtra também eventuais linhas antigas que ainda tenham
  // Status = 'Reembolsado' de antes desta versão (agora essas
  // linhas são apagadas, não marcadas — isto é só rede de segurança)
  return _sheetData('Fact_Reembolsos')
    .filter(r => r['Status'] !== 'Reembolsado' && (!r['Tipo'] || r['Tipo'] === 'Reembolso'))
    .map(r => ({
      id:            r['ID'],
      descricao:     r['Descricao'],
      valor:         parseFloat(r['Valor']) || 0,
      categoriaId:   r['ID_Categoria'],
      categoriaNome: r['Categoria_Nome'],
      funcionario:   r['Funcionario'],
      dataSolicitacao: _serializarParaCliente(r['Data_Solicitacao']),
      status:        'Pendente'
    }));
}

function registarReembolso(dados) {
  return _comDocumentLock(() => {
    const estrutura = _garantirEstruturaPendencias();
    const hoje = new Date();
    const novoId = _nextId('Fact_Reembolsos');
    _appendPorCabecalho(estrutura.sheet, {
      ID:novoId, Descricao:dados.descricao || '', Valor:parseFloat(dados.valor) || 0,
      ID_Categoria:dados.categoriaId || '', Categoria_Nome:dados.categoriaNome || '',
      Funcionario:dados.funcionario || '',
      Data_Solicitacao:dados.dataSolicitacao ? new Date(dados.dataSolicitacao) : hoje,
      Status:'Pendente', Notas:dados.notas || '', Tipo:'Reembolso'
    });
    SpreadsheetApp.flush();
    return { ok: true, id: novoId, pendentes: getReembolsos() };
  });
}

function atualizarReembolso(dados) {
  dados = dados || {};
  const valor = _numeroFinanceiro(dados.valor, 'Valor do reembolso');
  if (valor <= 0) throw new Error('Valor do reembolso deve ser maior que zero.');
  const categoria = getCategoriasTodas().find(c => String(c.id) === String(dados.categoriaId) && c.ativa);
  if (!categoria) throw new Error('Categoria inválida ou inativa.');
  const s = _sheet('Fact_Reembolsos');
  const vals = s.getDataRange().getValues();
  const headers = vals[0];
  const col = k => headers.indexOf(k);
  for (let r = 1; r < vals.length; r++) {
    if (String(vals[r][col('ID')]) !== String(dados.id)) continue;
    s.getRange(r + 1, col('Valor') + 1).setValue(valor);
    s.getRange(r + 1, col('ID_Categoria') + 1).setValue(categoria.id);
    s.getRange(r + 1, col('Categoria_Nome') + 1).setValue(categoria.nome);
    SpreadsheetApp.flush();
    return { ok: true, pendentes: getReembolsos() };
  }
  throw new Error('Reembolso pendente não encontrado.');
}

function marcarReembolsado(dados) {
  const id = dados && typeof dados === 'object' ? dados.id : dados;
  const hoje = dados && typeof dados === 'object' && dados.dataPagamento
    ? new Date(dados.dataPagamento + 'T12:00:00') : new Date();
  return _comDocumentLock(() => {
    const s = _sheet('Fact_Reembolsos');
    const vals = s.getDataRange().getValues();
    const headers = vals[0];
    const col = k => headers.indexOf(k);
    const nota = 'reembolso:' + id;
    const despExistente = _factData('Fact_Despesas').find(d => d['Notas'] === nota);
    if (despExistente) {
      for (let r = vals.length - 1; r >= 1; r--) {
        if (String(vals[r][col('ID')]) === String(id)) s.deleteRow(r + 1);
      }
      SpreadsheetApp.flush();
      return { ok: true, jaProcessado: true, pendentes: getReembolsos() };
    }

    for (let r = vals.length - 1; r >= 1; r--) {
      if (String(vals[r][col('ID')]) !== String(id)) continue;
      const mes = hoje.getMonth() + 1;
      const ano = hoje.getFullYear();
      const pid = _periodoId(ano, mes);
      const novoId = _nextId('Fact_Despesas');
      _appendPorCabecalho(_garantirColunaPagoDespesas(), {
        ID:novoId, ID_Periodo:pid, Mes_Nome:_mesNome(mes),
        ID_Categoria:vals[r][col('ID_Categoria')], Categoria_Nome:vals[r][col('Categoria_Nome')],
        Descricao:'Reembolso: ' + vals[r][col('Descricao')], Valor:parseFloat(vals[r][col('Valor')]) || 0,
        Data_Lancamento:hoje, Funcionario:vals[r][col('Funcionario')], Notas:nota, Pago:true
      });
      SpreadsheetApp.flush();
      const gravada = _factData('Fact_Despesas').some(d => d['Notas'] === nota && _pagoBooleano(d['Pago']));
      if (!gravada) throw new Error('Não foi possível confirmar a gravação do reembolso pago.');
      s.deleteRow(r + 1);
      _recalcResumoMensal(pid);
      return { ok: true, pendentes: getReembolsos() };
    }
    SpreadsheetApp.flush();
    const jaProcessado = _factData('Fact_Despesas').some(d => d['Notas'] === nota);
    return { ok: true, jaProcessado, pendentes: getReembolsos() };
  });
}

function removerReembolso(id) {
  const s = _sheet('Fact_Reembolsos');
  const last = s.getLastRow();
  if (last >= 2) {
    const vals = s.getRange(2, 1, last - 1, 1).getValues();
    for (let i = vals.length - 1; i >= 0; i--) {
      if (String(vals[i][0]) === String(id)) { s.deleteRow(i + 2); break; }
    }
  }
  SpreadsheetApp.flush();
  return { ok: true, pendentes: getReembolsos() };
}

// ════════════════════════════════════════════════════════════
// ACOMPANHAMENTO DE IVA
// ════════════════════════════════════════════════════════════
// Regime TRIMESTRAL: 1T=Jan-Mar, 2T=Abr-Jun, 3T=Jul-Set, 4T=Out-Dez.
// O crédito de cada trimestre costuma só ficar disponível (lançado pela
// contabilidade) já no mês seguinte ao fecho do trimestre — por isso o
// crédito pode estar a 0 enquanto o trimestre ainda está a decorrer.
// Ajusta aqui se os teus trimestres não seguirem o calendário normal.
function _trimestreDe(ano, mes) {
  const t = Math.floor((mes - 1) / 3) + 1; // 1..4
  const mesInicio = (t - 1) * 3 + 1;
  return { ano, trimestre: t, mesInicio, mesFim: mesInicio + 2, id: ano + 'T' + t };
}

function _parseTrimestreId(tid) {
  const ano = parseInt(String(tid).substring(0, 4));
  const t = parseInt(String(tid).substring(5));
  const mesInicio = (t - 1) * 3 + 1;
  return { ano, trimestre: t, mesInicio, mesFim: mesInicio + 2 };
}

function _ivaDevidoTrimestre(tid, invoicesCache) {
  const t = _parseTrimestreId(tid);
  const invoices = invoicesCache || _factData('Fact_Invoices');
  let total = 0;
  for (let m = t.mesInicio; m <= t.mesFim; m++) {
    const pid = _periodoId(t.ano, m);
    total += invoices.filter(r => String(r['ID_Periodo']) === String(pid))
      .reduce((s,r) => s + (parseFloat(r['IVA_Valor'])||0), 0);
  }
  return total;
}

// Faturação total (com IVA) do trimestre — usado no card "Faturação" da
// página Faturação e IVA.
function _faturacaoTrimestre(tid, invoicesCache) {
  const t = _parseTrimestreId(tid);
  const invoices = invoicesCache || _factData('Fact_Invoices');
  let total = 0;
  for (let m = t.mesInicio; m <= t.mesFim; m++) {
    const pid = _periodoId(t.ano, m);
    total += invoices.filter(r => String(r['ID_Periodo']) === String(pid))
      .reduce((s,r) => s + (parseFloat(r['Total_Invoice'])||0), 0);
  }
  return total;
}

// Créditos podem ser lançados por Trimestre (Periodo="AAAAT#") ou por Mês
// (Periodo="AAAAMM") — um crédito mensal conta para o trimestre a que esse
// mês pertence.
function _creditoIVATrimestre(tid, creditosCache) {
  const creditos = creditosCache || _sheetData('Dim_IVA_Credito');
  const t = _parseTrimestreId(tid);
  return creditos.reduce((s, r) => {
    const periodo = String(r['Periodo'] || '');
    let pertence = false;
    if (/^\d{6}$/.test(periodo)) { // mensal "AAAAMM"
      const ano = parseInt(periodo.substring(0, 4));
      const mes = parseInt(periodo.substring(4, 6));
      pertence = ano === t.ano && mes >= t.mesInicio && mes <= t.mesFim;
    } else if (/^\d{4}T[1-4]$/.test(periodo)) { // trimestral "AAAAT#"
      pertence = periodo === tid;
    }
    return pertence ? s + (parseFloat(r['Valor_Credito'])||0) : s;
  }, 0);
}

// Resumo para a página de IVA + card do Dashboard/Planejamento.
// Os cards giram à volta do TRIMESTRE A DECLARAR (o último trimestre já
// FECHADO — é esse cujo IVA vais declarar/pagar agora): estando em Julho,
// o trimestre a declarar é o 2º (Abr-Jun) e o "trimestre anterior" é o 1º
// (Jan-Mar). O trimestre de calendário em curso (3º) ainda está aberto —
// aparece só como informação (emCurso) e no histórico.
function getIVAResumo() {
  const hoje = new Date();
  const tCal = _trimestreDe(hoje.getFullYear(), hoje.getMonth() + 1); // em curso (aberto)
  const invoices = _factData('Fact_Invoices');
  const creditos = _sheetData('Dim_IVA_Credito');

  function _trimAntes(tid) {
    const p = _parseTrimestreId(tid);
    let tt = p.trimestre - 1, aa = p.ano;
    if (tt <= 0) { tt = 4; aa -= 1; }
    return aa + 'T' + tt;
  }
  function _resumoTrim(tid, creditoTransportado) {
    const p = _parseTrimestreId(tid);
    const dev = _ivaDevidoTrimestre(tid, invoices);
    const credLancado = _creditoIVATrimestre(tid, creditos);
    const cred = _centimos(credLancado + creditoTransportado);
    return { id: tid, ano: p.ano, trimestre: p.trimestre,
      devido: _centimos(dev), creditoLancado:_centimos(credLancado),
      creditoTransportado:_centimos(creditoTransportado), credito:cred,
      aReportar:_centimos(Math.max(0,dev-cred)), saldoCredito:_centimos(Math.max(0,cred-dev)),
      faturacao: _faturacaoTrimestre(tid, invoices) };
  }

  const ordemFinal=tCal.ano*4+(tCal.trimestre-1), ordens=[ordemFinal-3];
  invoices.forEach(r=>{const p=String(r.ID_Periodo||'');if(/^\d{6}$/.test(p)){const a=parseInt(p.slice(0,4)),m=parseInt(p.slice(4));ordens.push(a*4+Math.floor((m-1)/3));}});
  creditos.forEach(r=>{const p=String(r.Periodo||'');if(/^\d{4}T[1-4]$/.test(p))ordens.push(parseInt(p.slice(0,4))*4+parseInt(p.slice(5))-1);else if(/^\d{6}$/.test(p))ordens.push(parseInt(p.slice(0,4))*4+Math.floor((parseInt(p.slice(4))-1)/3));});
  const inicio=Math.min.apply(null,ordens),resumosPorId={};
  let saldoCredito=0;
  for(let ordem=inicio;ordem<=ordemFinal;ordem++){
    const ano=Math.floor(ordem/4),trimestre=(ordem%4)+1,tid=ano+'T'+trimestre;
    const resumo=_resumoTrim(tid,saldoCredito);resumosPorId[tid]=resumo;saldoCredito=resumo.saldoCredito;
  }

  const tidDeclarar = _trimAntes(tCal.id);          // último trimestre FECHADO
  const aDeclarar = resumosPorId[tidDeclarar];
  const anterior  = resumosPorId[_trimAntes(tidDeclarar)];
  const emCurso   = resumosPorId[tCal.id];

  // topo do objeto = trimestre a declarar (é o valor acionável — o que
  // tens de guardar/pagar agora). Dashboard e Planejamento usam isto.
  const devido = aDeclarar.devido, credito = aDeclarar.credito,
        aReportar = aDeclarar.aReportar, faturacao = aDeclarar.faturacao;

  const historico = [];
  for (let i = 3; i >= 0; i--) {
    let ttmp = tCal.trimestre - i, atmp = tCal.ano;
    while (ttmp <= 0) { ttmp += 4; atmp -= 1; }
    historico.push(resumosPorId[atmp + 'T' + ttmp]);
  }

  // últimos 6 meses — para acompanhares a faturação/IVA emitido mês a mês
  const meses = [];
  for (let i = 5; i >= 0; i--) {
    let m = (hoje.getMonth() + 1) - i, a = hoje.getFullYear();
    if (m <= 0) { m += 12; a -= 1; }
    const pid = _periodoId(a, m);
    const invsMes = invoices.filter(r => String(r['ID_Periodo']) === String(pid));
    meses.push({
      pid, ano: a, mes: m, mesNome: _mesNome(m),
      faturacao: invsMes.reduce((s,r) => s + (parseFloat(r['Total_Invoice'])||0), 0),
      iva: invsMes.reduce((s,r) => s + (parseFloat(r['IVA_Valor'])||0), 0)
    });
  }

  return {
    // topo = trimestre a declarar (o último fechado)
    trimestreAtual: aDeclarar.id, ano: aDeclarar.ano, trimestre: aDeclarar.trimestre,
    devido, credito, aReportar, faturacao,
    aDeclarar, anterior, emCurso, historico, meses,
    anoEmCurso: tCal.ano, mesEmCurso: hoje.getMonth() + 1,
    creditos: creditos.map(r => ({ id: r['ID'], periodo: r['Periodo'], tipo: r['Tipo'],
      valor: parseFloat(r['Valor_Credito'])||0, notas: r['Notas'] }))
  };
}

function guardarCreditoIVA(dados) {
  _criarLinhaComId('Dim_IVA_Credito', {Periodo:dados.periodo,Tipo:dados.tipo || 'trimestral',
    Valor_Credito:parseFloat(dados.valor) || 0,Data_Registo:new Date(),Notas:dados.notas || ''});
  return { ok: true, resumo: getIVAResumo() };
}

function removerCreditoIVA(id) {
  const s = _sheet('Dim_IVA_Credito');
  const last = s.getLastRow();
  if (last >= 2) {
    const vals = s.getRange(2, 1, last - 1, 1).getValues();
    for (let i = vals.length - 1; i >= 0; i--) {
      if (String(vals[i][0]) === String(id)) { s.deleteRow(i + 2); break; }
    }
  }
  return { ok: true, resumo: getIVAResumo() };
}

// Regista o pagamento efetivo do IVA à Finanças como despesa (custo_fixo).
function marcarIVAPago(dados) {
  const data = dados.data ? new Date(dados.data) : new Date();
  const mes = data.getMonth() + 1, ano = data.getFullYear();
  const pid = _periodoId(ano, mes);
  _criarLinhaComId('Fact_Despesas', {ID_Periodo:pid,Mes_Nome:_mesNome(mes),ID_Categoria:'imposto_iva',
    Categoria_Nome:'Imposto IVA',Descricao:'IVA ' + (dados.trimestreId || ''),
    Valor:parseFloat(dados.valor) || 0,Data_Lancamento:data,Funcionario:'',Notas:'custo_fixo',Pago:true});
  _recalcResumoMensal(pid);
  return { ok: true, periodo: pid };
}

// ════════════════════════════════════════════════════════════
// DATA PAGAMENTOS — contas fixas/recorrentes e lembretes
// ════════════════════════════════════════════════════════════
// Dia_Vencimento: 1-31 normalmente; usa 0 para "último dia do mês".
function getPagamentos() {
  return _sheetData('Dim_Pagamentos')
    .filter(r => r['Ativo'] === true || r['Ativo'] === 'TRUE')
    .map(r => ({
      id: r['ID'], fornecedor: r['Fornecedor'] || '', categoria: r['Categoria'] || '',
      dia: parseInt(r['Dia_Vencimento']) || 0, tipo: r['Tipo'] || 'fixo',
      valorPadrao: parseFloat(r['Valor_Padrao']) || 0
    }));
}

function guardarPagamento(dados) {
  const s = _sheet('Dim_Pagamentos');
  const valorPadrao = _numeroFinanceiro(dados.valorPadrao, 'Valor padrão');
  const tipoGravado = dados.tipo === 'variavel' ? 'budget' : (dados.tipo || 'fixo');
  if (valorPadrao < 0) throw new Error('Valor padrão não pode ser negativo.');
  if (dados.id) {
    const vals = s.getDataRange().getValues();
    const headers = vals[0];
    const col = k => headers.indexOf(k);
    for (let r = 1; r < vals.length; r++) {
      if (String(vals[r][col('ID')]) === String(dados.id)) {
        s.getRange(r+1, col('Fornecedor')+1).setValue(dados.fornecedor || '');
        s.getRange(r+1, col('Categoria')+1).setValue(dados.categoria || '');
        s.getRange(r+1, col('Dia_Vencimento')+1).setValue(parseInt(dados.dia) || 0);
        s.getRange(r+1, col('Tipo')+1).setValue(tipoGravado);
        s.getRange(r+1, col('Valor_Padrao')+1).setValue(valorPadrao);
        break;
      }
    }
    return { ok: true, pagamentos: getPagamentos() };
  }
  _criarLinhaComId('Dim_Pagamentos', {Fornecedor:dados.fornecedor || '',Categoria:dados.categoria || '',
    Dia_Vencimento:parseInt(dados.dia) || 0,Tipo:tipoGravado,Valor_Padrao:valorPadrao,Ativo:true});
  return { ok: true, pagamentos: getPagamentos() };
}

function removerPagamento(id) {
  const s = _sheet('Dim_Pagamentos');
  const last = s.getLastRow();
  if (last >= 2) {
    const vals = s.getRange(2, 1, last - 1, 1).getValues();
    for (let i = vals.length - 1; i >= 0; i--) {
      if (String(vals[i][0]) === String(id)) { s.deleteRow(i + 2); break; }
    }
  }
  return { ok: true, pagamentos: getPagamentos() };
}

// Remove vários fornecedores de uma vez (ids: array).
function removerPagamentosEmMassa(ids) {
  const alvo = (ids || []).map(String);
  const s = _sheet('Dim_Pagamentos');
  const last = s.getLastRow();
  let removidos = 0;
  if (last >= 2) {
    const vals = s.getRange(2, 1, last - 1, 1).getValues();
    for (let i = vals.length - 1; i >= 0; i--) {
      if (alvo.includes(String(vals[i][0]))) { s.deleteRow(i + 2); removidos++; }
    }
  }
  return { ok: true, removidos, pagamentos: getPagamentos() };
}

// Altera vários fornecedores de uma vez — só aplica os campos preenchidos
// em `campos` (tipo, dia, valorPadrao, categoria).
function atualizarPagamentosEmMassa(dados) {
  const alvo = (dados.ids || []).map(String);
  const campos = dados.campos || {};
  const s = _sheet('Dim_Pagamentos');
  const vals = s.getDataRange().getValues();
  const headers = vals[0];
  const col = k => headers.indexOf(k);
  let alterados = 0;
  for (let r = 1; r < vals.length; r++) {
    if (!alvo.includes(String(vals[r][col('ID')]))) continue;
    if (campos.tipo !== undefined && campos.tipo !== '')
      s.getRange(r+1, col('Tipo')+1).setValue(campos.tipo === 'variavel' ? 'budget' : campos.tipo);
    if (campos.dia !== undefined && campos.dia !== '')
      s.getRange(r+1, col('Dia_Vencimento')+1).setValue(parseInt(campos.dia) || 0);
    if (campos.valorPadrao !== undefined && campos.valorPadrao !== '') {
      const valorPadrao = _numeroFinanceiro(campos.valorPadrao, 'Valor padrão');
      if (valorPadrao < 0) throw new Error('Valor padrão não pode ser negativo.');
      s.getRange(r+1, col('Valor_Padrao')+1).setValue(valorPadrao);
    }
    if (campos.categoria !== undefined && campos.categoria !== '')
      s.getRange(r+1, col('Categoria')+1).setValue(campos.categoria);
    alterados++;
  }
  return { ok: true, alterados, pagamentos: getPagamentos() };
}

// ── Categorias e parâmetros (abas dentro de Configurações) ────
// Todas as categorias, incluindo inativas (para o menu de gestão).
function getCategoriasTodas() {
  return _sheetData('Dim_Categorias').map(r => ({
    id: r['ID'], nome: r['Nome'], tipo: r['Tipo'], subtipo: r['Subtipo'],
    ativa: r['Ativa'] === true || r['Ativa'] === 'TRUE'
  }));
}

// Ativa/desativa uma categoria (não renomeamos categorias via app — o nome
// é usado como chave de agregação na cache/despesas e renomear partiria
// o histórico).
function setCategoriaAtiva(dados) {
  const s = _sheet('Dim_Categorias');
  const vals = s.getDataRange().getValues();
  const headers = vals[0];
  const idxId = headers.indexOf('ID'), idxAtiva = headers.indexOf('Ativa');
  for (let r = 1; r < vals.length; r++) {
    if (String(vals[r][idxId]) === String(dados.id)) {
      s.getRange(r + 1, idxAtiva + 1).setValue(!!dados.ativa);
      break;
    }
  }
  return { ok: true, categorias: getCategoriasTodas() };
}

// Todos os parâmetros da Dim_Parametros (chave, valor, descrição se existir).
function getParametrosCompletos() {
  const s = _sheet('Dim_Parametros');
  const vals = s.getDataRange().getValues();
  if (vals.length < 2) return [];
  const headers = vals[0];
  const iC = Math.max(headers.indexOf('Chave'), 0);
  const iV = headers.indexOf('Valor') >= 0 ? headers.indexOf('Valor') : 1;
  const iD = headers.indexOf('Descricao');
  return vals.slice(1)
    .filter(r => String(r[iC] || '').trim() !== '')
    .map(r => ({ chave: String(r[iC]), valor: r[iV],
      descricao: iD >= 0 ? String(r[iD] || '') : '' }));
}

// Cria OU atualiza um parâmetro (upsert por Chave).
function guardarParametro(dados) {
  const chave = String(dados.chave || '').trim();
  if (!chave) return { ok: false, erro: 'Chave obrigatória' };
  const s = _sheet('Dim_Parametros');
  const vals = s.getDataRange().getValues();
  const headers = vals[0];
  const iC = Math.max(headers.indexOf('Chave'), 0);
  const iV = headers.indexOf('Valor') >= 0 ? headers.indexOf('Valor') : 1;
  const iD = headers.indexOf('Descricao');
  const num = parseFloat(dados.valor);
  const valor = isNaN(num) ? dados.valor : num;
  for (let r = 1; r < vals.length; r++) {
    if (String(vals[r][iC]).trim().toUpperCase() === chave.toUpperCase()) {
      s.getRange(r + 1, iV + 1).setValue(valor);
      if (iD >= 0 && dados.descricao !== undefined && dados.descricao !== '')
        s.getRange(r + 1, iD + 1).setValue(dados.descricao);
      return { ok: true, criado: false, parametros: getParametrosCompletos() };
    }
  }
  const row = headers.map((h, i) => {
    if (i === iC) return chave;
    if (i === iV) return valor;
    if (i === iD) return dados.descricao || '';
    return '';
  });
  s.appendRow(row.length ? row : [chave, valor, dados.descricao || '']);
  return { ok: true, criado: true, parametros: getParametrosCompletos() };
}

// Lista as contas do mês pedido, já com o dia real resolvido e se já foi
// paga (procura em Fact_Despesas uma linha marcada com Notas='pagamento:<id>').
// Inclui também as OBRIGAÇÕES AUTOMÁTICAS (DUC/IRS retido, TSU Empresa e
// TSU Funcionário) calculadas dos salários do MÊS ANTERIOR — pagam-se ao
// As obrigações pertencem ao mesmo mês do salário/despesa de origem.
// Marcar como pago aqui NÃO cria
// despesa (esses valores já contam no Custo Total do mês dos salários —
// criar despesa duplicaria o custo); só regista o estado pago/pendente
// numa linha excluída dos custos em Fact_Despesas.
const OBRIGACOES_AUTO = [
  { chave: 'DUC',      label: 'DUC - Retenção IRS (Funcionários)',       campo: 'IRS_Valor' },
  { chave: 'TSU_EMP',  label: 'TSU - Cont. Seg. Social (Empresa)',       campo: 'TSU_Emp_Valor' },
  { chave: 'TSU_FUNC', label: 'TSU - Cont. Seg. Social (Funcionário)',   campo: 'TSU_Func_Valor' },
];

function getDespesasFuturas() {
  _garantirEstruturaPendencias();
  return _sheetData('Fact_Reembolsos')
    .filter(r => r['Tipo'] === 'Despesa_Futura' && r['Status'] !== 'Reembolsado')
    .map(r => ({
      id:r['ID'], descricao:r['Descricao'], valor:parseFloat(r['Valor']) || 0,
      categoriaId:r['ID_Categoria'], categoriaNome:r['Categoria_Nome'],
      dataPrevista:_serializarParaCliente(r['Data_Prevista']), notas:r['Notas'] || ''
    }));
}

function registarDespesaFutura(dados) {
  dados = dados || {};
  const valor = _valorNaoNegativo(dados.valor, 'Valor');
  const categoria = _categoriaAtiva(dados.categoriaId);
  if (!String(dados.descricao || '').trim()) throw new Error('Descrição obrigatória.');
  if (!dados.dataPrevista) throw new Error('Data prevista obrigatória.');
  _garantirEstruturaPendencias();
  const id = _criarLinhaComId('Fact_Reembolsos', {
    Descricao:String(dados.descricao).trim(), Valor:valor,
    ID_Categoria:categoria.id, Categoria_Nome:categoria.nome,
    Data_Solicitacao:new Date(), Status:'Pendente', Notas:dados.notas || '',
    Tipo:'Despesa_Futura', Data_Prevista:new Date(dados.dataPrevista + 'T12:00:00')
  });
  SpreadsheetApp.flush();
  return {ok:true, id, pendentes:getDespesasFuturas()};
}

function atualizarDespesaFutura(dados) {
  dados = dados || {};
  const valor = _valorNaoNegativo(dados.valor, 'Valor');
  const categoria = _categoriaAtiva(dados.categoriaId);
  if (!String(dados.descricao || '').trim()) throw new Error('Descrição obrigatória.');
  if (!dados.dataPrevista) throw new Error('Data prevista obrigatória.');
  const estrutura = _garantirEstruturaPendencias();
  const vals = estrutura.sheet.getDataRange().getValues();
  const col = nome => estrutura.headers.indexOf(nome);
  for (let r = 1; r < vals.length; r++) {
    if (String(vals[r][col('ID')]) !== String(dados.id) || vals[r][col('Tipo')] !== 'Despesa_Futura') continue;
    const atualizacoes = {
      Descricao:String(dados.descricao).trim(), Valor:valor, ID_Categoria:categoria.id,
      Categoria_Nome:categoria.nome, Data_Prevista:new Date(dados.dataPrevista + 'T12:00:00'),
      Notas:dados.notas || ''
    };
    Object.keys(atualizacoes).forEach(k => estrutura.sheet.getRange(r + 1, col(k) + 1).setValue(atualizacoes[k]));
    SpreadsheetApp.flush();
    return {ok:true, pendentes:getDespesasFuturas()};
  }
  throw new Error('Despesa futura não encontrada.');
}

function _removerDespesaFuturaPeloId(id) {
  const estrutura = _garantirEstruturaPendencias();
  const vals = estrutura.sheet.getDataRange().getValues();
  const idCol = estrutura.headers.indexOf('ID'), tipoCol = estrutura.headers.indexOf('Tipo');
  for (let r = vals.length - 1; r >= 1; r--) {
    if (String(vals[r][idCol]) === String(id) && vals[r][tipoCol] === 'Despesa_Futura') {
      estrutura.sheet.deleteRow(r + 1);
      return true;
    }
  }
  return false;
}

function removerDespesaFutura(id) {
  _removerDespesaFuturaPeloId(id);
  SpreadsheetApp.flush();
  return {ok:true, pendentes:getDespesasFuturas()};
}

function marcarDespesaFuturaPaga(dados) {
  const id = dados && typeof dados === 'object' ? dados.id : dados;
  const nota = 'despesa_futura:' + id;
  const existente = _factData('Fact_Despesas').find(d => d['Notas'] === nota);
  if (existente) {
    _removerDespesaFuturaPeloId(id);
    return {ok:true, jaProcessado:true, pendentes:getDespesasFuturas()};
  }
  const futura = getDespesasFuturas().find(d => String(d.id) === String(id));
  if (!futura) throw new Error('Despesa futura não encontrada.');
  const data = dados && dados.dataPagamento ? new Date(dados.dataPagamento + 'T12:00:00') : new Date();
  const mes = data.getMonth() + 1, ano = data.getFullYear(), pid = _periodoId(ano, mes);
  _garantirColunaPagoDespesas();
  _criarLinhaComId('Fact_Despesas', {ID_Periodo:pid,Mes_Nome:_mesNome(mes),ID_Categoria:futura.categoriaId,
    Categoria_Nome:futura.categoriaNome,Descricao:futura.descricao,Valor:futura.valor,
    Data_Lancamento:data,Funcionario:'',Notas:nota,Pago:true});
  SpreadsheetApp.flush();
  const gravada = _factData('Fact_Despesas').some(d => d['Notas'] === nota && _pagoBooleano(d['Pago']));
  if (!gravada) throw new Error('Não foi possível confirmar a gravação da despesa paga.');
  _removerDespesaFuturaPeloId(id);
  _recalcResumoMensal(pid);
  return {ok:true, periodo:pid, pendentes:getDespesasFuturas()};
}

function _pagoBooleano(valor) {
  return valor === true || String(valor).toUpperCase() === 'TRUE';
}

function _garantirColunaPagoDespesas() {
  const s = _sheet('Fact_Despesas');
  const headers = _cabecalhos(s);
  if (headers.indexOf('Pago') < 0) s.getRange(1, headers.length + 1).setValue('Pago');
  return s;
}

function _encontrarPagamentoExistente(despesas, pid, pagamentoId) {
  const despesa = (despesas || []).find(d => String(d['ID_Periodo']) === String(pid) &&
    d['Notas'] === 'pagamento:' + pagamentoId);
  if (!despesa) return {pago:false, valorPago:null, origem:null};
  return {pago:_pagoBooleano(despesa['Pago']), valorPago:parseFloat(despesa['Valor'])||0, origem:'despesa'};
}

function _garantirDespesaPagamento(pagamento, ano, mes, diaReal) {
  const pid = _periodoId(ano, mes), nota = 'pagamento:' + pagamento.id;
  const despesas = _factData('Fact_Despesas');
  const indiceAtual = despesas.findIndex(d => String(d.ID_Periodo) === String(pid) && d.Notas === nota);
  const atual = indiceAtual >= 0 ? despesas[indiceAtual] : null;
  const categoriaId = _idCategoriaPagamento(pagamento.categoria);
  if (atual) {
    if (String(atual.ID_Categoria) !== categoriaId || String(atual.Categoria_Nome || '') !== String(pagamento.categoria || '')) {
      _setLinhaPorCabecalho(_garantirColunaPagoDespesas(),indiceAtual+2,
        {ID_Categoria:categoriaId,Categoria_Nome:pagamento.categoria || ''});
      atual.ID_Categoria = categoriaId;
      atual.Categoria_Nome = pagamento.categoria || '';
    }
    return atual;
  }
  _garantirColunaPagoDespesas();
  _criarLinhaComId('Fact_Despesas', {ID_Periodo:pid,Mes_Nome:_mesNome(mes),ID_Categoria:categoriaId,
    Categoria_Nome:pagamento.categoria || '',
    Descricao:(pagamento.fornecedor ? pagamento.fornecedor + ' — ' : '') + (pagamento.categoria || ''),
    Valor:parseFloat(pagamento.valorPadrao) || 0,Data_Lancamento:new Date(ano, mes - 1, diaReal, 12),
    Funcionario:'',Notas:nota,Pago:false});
  return _factData('Fact_Despesas').find(d => String(d.ID_Periodo) === String(pid) && d.Notas === nota);
}

function getPagamentosDoMes(params) {
  const ano = parseInt(params.ano), mes = parseInt(params.mes);
  const pid = _periodoId(ano, mes);
  const pagamentos = getPagamentos();
  _garantirColunaPagoDespesas();
  const diasNoMes = new Date(ano, mes, 0).getDate();
  // Filtra da lista de fornecedores as entradas manuais "DUC"/"TSU"
  // (agora são automáticas — evita aparecerem em duplicado; podes apagar
  // as linhas "Governo — DUC/TSU" na página Fornecedores quando quiseres).
  const ehObrigacaoManual = p => {
    const c = _norm(p.categoria);
    return c === 'duc' || c === 'tsu' || c.indexOf('duc') === 0 || c.indexOf('tsu') === 0;
  };

  const lista = pagamentos.filter(p => !ehObrigacaoManual(p)).map(p => {
    const diaReal = p.dia === 0 ? diasNoMes : Math.min(p.dia, diasNoMes);
    _garantirDespesaPagamento(p, ano, mes, diaReal);
    const estado = _encontrarPagamentoExistente(_factData('Fact_Despesas'), pid, p.id);
    return { ...p, diaReal, pago: estado.pago, valorPago: estado.valorPago };
  }).sort((a,b) => a.diaReal - b.diaReal);

  return { ano, mes, mesNome: _mesNome(mes), lista, automaticos:[],
    refMesNome: _mesNome(mes), refAno: ano };
}

// Marca uma obrigação automática (DUC/TSU) como paga — só regista o estado,
// NÃO cria despesa (o valor já está no Custo Total do mês dos salários).
function marcarObrigacaoPaga(dados) {
  const pid = _periodoId(parseInt(dados.ano), parseInt(dados.mes));
  const s = _garantirColunaPagoDespesas(), rows = _factData('Fact_Despesas');
  const idx = rows.findIndex(r => String(r.ID_Periodo) === String(pid) && r.Notas === 'obrigacao_auto:' + dados.chave);
  if (idx < 0) throw new Error('Obrigação mensal não encontrada. Atualize a lista de Contas a Pagar.');
  if (_pagoBooleano(rows[idx].Pago)) return {ok:true, jaExistia:true};
  _setLinhaPorCabecalho(s,idx+2,{Valor:parseFloat(dados.valor) || 0,Data_Lancamento:new Date(),Pago:true});
  return { ok: true };
}

function desmarcarObrigacaoPaga(dados) {
  const pid = _periodoId(parseInt(dados.ano), parseInt(dados.mes));
  const s = _garantirColunaPagoDespesas(), rows = _factData('Fact_Despesas');
  const idx = rows.findIndex(r => String(r.ID_Periodo) === String(pid) && r.Notas === 'obrigacao_auto:' + dados.chave);
  if (idx >= 0) _setLinhaPorCabecalho(s,idx+2,{Pago:false});
  return { ok: true };
}

// Marca uma conta como paga: regista o valor real como despesa e liga-a ao
// Pagamento pelo Notas='pagamento:<id>', para não deixar marcar 2x no mesmo mês.
function marcarPagamentoPago(dados) {
  const valorPago = _valorNaoNegativo(dados.valor, 'Valor');
  const anoInformado = parseInt(dados.ano,10), mesInformado = parseInt(dados.mes,10);
  const diaInformado = parseInt(dados.dia,10) || 1;
  const data = dados.data ? new Date(dados.data + (String(dados.data).length === 10 ? 'T12:00:00' : ''))
    : (anoInformado && mesInformado ? new Date(anoInformado, mesInformado - 1,
      Math.min(diaInformado, new Date(anoInformado, mesInformado, 0).getDate()), 12) : new Date());
  const mes = data.getMonth() + 1, ano = data.getFullYear();
  const pid = _periodoId(ano, mes);
  _garantirDespesaPagamento({id:dados.pagamentoId,categoria:dados.categoria,fornecedor:dados.fornecedor,
    valorPadrao:dados.valor},ano,mes,diaInformado);
  const s = _garantirColunaPagoDespesas(), rows = _factData('Fact_Despesas');
  const idx = rows.findIndex(d => String(d.ID_Periodo) === String(pid) && d.Notas === 'pagamento:' + dados.pagamentoId);
  if (idx >= 0 && _pagoBooleano(rows[idx].Pago)) return {ok:true, jaExistia:true, periodo:pid};
  if (idx < 0) throw new Error('Não foi possível criar a despesa do fornecedor.');
  _setLinhaPorCabecalho(s,idx+2,{Valor:valorPago,Data_Lancamento:data,Pago:true});
  SpreadsheetApp.flush();
  _recalcResumoMensal(pid);
  return { ok: true, periodo: pid };
}

function desmarcarPagamentoPago(dados) {
  // dados: {pagamentoId, ano, mes} — remove a despesa ligada, caso se tenha
  // enganado a marcar como paga.
  const pid = _periodoId(parseInt(dados.ano), parseInt(dados.mes));
  const s = _sheet('Fact_Despesas');
  const rows = _factData('Fact_Despesas');
  const idx = rows.findIndex(d => String(d.ID_Periodo) === String(pid) && d.Notas === 'pagamento:' + dados.pagamentoId);
  if (idx >= 0) _setLinhaPorCabecalho(s,idx+2,{Pago:false});
  _recalcResumoMensal(pid);
  return { ok: true };
}

function _tipoFactualGerenciavel(tipo) {
  if (tipo !== 'Fact_Despesas' && tipo !== 'Fact_Salarios') throw new Error('Tipo de factual inválido.');
  return tipo;
}

function _ultimosPeriodos(ano, mes, quantidade) {
  const periodos = [];
  let a = parseInt(ano,10), m = parseInt(mes,10);
  for (let i = 0; i < quantidade; i++) {
    periodos.push(_periodoId(a,m));
    m--; if (m < 1) { m = 12; a--; }
  }
  return periodos;
}

function _centimos(valor) { return Math.round((Number(valor) + Number.EPSILON) * 100) / 100; }

function _recalcularLinhaSalario(linha, params) {
  const r = Object.assign({}, linha);
  const salario = _numeroFinanceiro(r.Salario_Base, 'Salário');
  const dias = parseInt(r.Dias_Trabalhados, 10) || 0;
  const diasBase = parseInt(r.Dias_Base, 10) || 0;
  const subRate = parseFloat(params.SUB_ALIM_RATE) || parseFloat(r.SubAlim_Rate) || 0;
  const acInterRate = parseFloat(params.AC_INTER_RATE) || parseFloat(r.AC_Inter_Rate) || 0;
  const acNaciRate = parseFloat(params.AC_NACI_RATE) || parseFloat(r.AC_Naci_Rate) || 0;
  const kmRate = parseFloat(params.KM_RATE) || parseFloat(r.KM_Rate) || 0.4;
  const tsuEmpPct = parseFloat(params.TSU_EMP_PCT) || parseFloat(r.TSU_Emp_Pct) || 23.75;
  const tsuFuncPct = parseFloat(params.TSU_FUNC_PCT) || parseFloat(r.TSU_Func_Pct) || 11;
  const irsPct = _numeroFinanceiro(r.IRS_Pct, 'IRS_Pct');
  const desconto = _numeroFinanceiro(r.Desconto, 'Desconto');
  r.SubAlim_Dias = dias; r.SubAlim_Rate = subRate; r.SubAlim_Total = _centimos(dias * subRate);
  r.AC_Inter_Total = _centimos((parseInt(r.AC_Inter_Dias,10)||0) * acInterRate); r.AC_Inter_Rate = acInterRate;
  r.AC_Naci_Total = _centimos((parseInt(r.AC_Naci_Dias,10)||0) * acNaciRate); r.AC_Naci_Rate = acNaciRate;
  r.KM_Rate = kmRate; r.KM_Total = _centimos((_numeroFinanceiro(r.KM,'KM')) * kmRate);
  r.Outros_Nao_Trib = _centimos(r.AC_Inter_Total + r.AC_Naci_Total + r.KM_Total);
  r.Rend_Tributavel = diasBase > 0 ? _centimos(salario * (dias / diasBase)) : 0;
  r.TSU_Emp_Pct = tsuEmpPct; r.TSU_Emp_Valor = _centimos(salario * tsuEmpPct / 100);
  r.TSU_Func_Pct = tsuFuncPct; r.TSU_Func_Valor = _centimos(r.Rend_Tributavel * tsuFuncPct / 100);
  r.IRS_Pct = irsPct; r.IRS_Valor = Math.floor(r.Rend_Tributavel * irsPct / 100);
  r.Salario_Bruto = r.Rend_Tributavel;
  r.Salario_Liquido = _centimos(r.Rend_Tributavel - r.TSU_Func_Valor - r.IRS_Valor - desconto);
  r.Custo_Total_Empresa = _centimos(salario + r.TSU_Emp_Valor);
  r.Desconto = desconto;
  return r;
}

function getFactuaisGerenciaveis(params) {
  const tipo = _tipoFactualGerenciavel(params.tipo);
  const periodos = [_periodoId(parseInt(params.ano,10), parseInt(params.mes,10))];
  const limite = Math.min(Math.max(parseInt(params.limite,10)||50,1),200);
  const s = _sheet(tipo), last = s.getLastRow(), cols = _FACT_COLS[tipo];
  if (last < 2) return {tipo, periodos, linhas:[]};
  const idsPeriodos = s.getRange(2,1,last-1,2).getValues();
  const linhasAlvo = [];
  idsPeriodos.forEach((r,i) => { if (periodos.indexOf(String(r[1])) >= 0) linhasAlvo.push(i+2); });
  if (!linhasAlvo.length) return {tipo, periodos, linhas:[]};
  const inicio = Math.min.apply(null, linhasAlvo), fim = Math.max.apply(null, linhasAlvo);
  const vals = s.getRange(inicio,1,fim-inicio+1,cols.length).getValues();
  const linhas = vals.map(row => {
    const obj={}; cols.forEach((c,i)=>{obj[c]=row[i];}); return obj;
  }).filter(r => periodos.indexOf(String(r.ID_Periodo)) >= 0)
    .sort((a,b) => (parseInt(b.ID,10)||0) - (parseInt(a.ID,10)||0)).slice(0,limite);
  return {tipo, periodos, linhas:_serializarParaCliente(linhas)};
}

function atualizarFactual(dados) {
  const tipo = _tipoFactualGerenciavel(dados.tipo);
  const s = _sheet(tipo), rows = _factData(tipo), atual = rows.find(r => String(r.ID) === String(dados.id));
  if (!atual) throw new Error('Linha factual não encontrada.');
  const campos = dados.campos || {};
  let nova = Object.assign({}, atual);
  if (tipo === 'Fact_Despesas') {
    ['Descricao','Valor','Data_Lancamento','Funcionario','Notas'].forEach(k => { if (campos[k] !== undefined) nova[k] = campos[k]; });
    if (campos.ID_Categoria !== undefined) {
      const cat = getCategoriasTodas().find(c => String(c.id) === String(campos.ID_Categoria) && c.ativa);
      if (!cat) throw new Error('Categoria inválida ou inativa.');
      nova.ID_Categoria = cat.id; nova.Categoria_Nome = cat.nome;
    }
    nova.Valor = _numeroFinanceiro(nova.Valor, 'Valor');
    if (nova.Valor < 0) throw new Error('Valor não pode ser negativo.');
  } else {
    ['Salario_Base','Dias_Trabalhados','AC_Inter_Dias','AC_Naci_Dias','KM','Desconto','IRS_Pct']
      .forEach(k => { if (campos[k] !== undefined) nova[k] = campos[k]; });
    ['Salario_Base','Dias_Trabalhados','AC_Inter_Dias','AC_Naci_Dias','KM','Desconto','IRS_Pct']
      .forEach(k => { if (_numeroFinanceiro(nova[k], k) < 0) throw new Error(k + ' não pode ser negativo.'); });
    nova = _recalcularLinhaSalario(nova, getConfiguracoes());
  }
  const cols = _FACT_COLS[tipo], rowIndex = rows.findIndex(r => String(r.ID) === String(dados.id)) + 2;
  _setLinhaPorCabecalho(s,rowIndex,nova);
  if (tipo === 'Fact_Salarios') _sincronizarDespesasSalariaisPendentes(nova.ID_Periodo, true);
  _recalcResumoMensal(nova.ID_Periodo);
  return {ok:true, linha:_serializarParaCliente(nova)};
}

function removerFactual(dados) {
  const tipo = _tipoFactualGerenciavel(dados.tipo), s = _sheet(tipo), rows = _factData(tipo);
  const idx = rows.findIndex(r => String(r.ID) === String(dados.id));
  if (idx < 0) throw new Error('Linha factual não encontrada.');
  const pid = rows[idx].ID_Periodo;
  s.deleteRow(idx + 2); _recalcResumoMensal(pid);
  return {ok:true, periodoId:pid};
}
