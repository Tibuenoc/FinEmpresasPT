# Estrutura de dados

O `setupPlanilha` cria ou completa as 11 abas abaixo. A primeira linha contém os cabeçalhos canónicos; a aplicação depende destes nomes. O Setup preserva colunas adicionais e dados existentes, mas não cria movimentos nem registos empresariais de exemplo. Se a planilha era nova e a aba padrão `Sheet1` do Google Sheets estava vazia, o Setup remove-a automaticamente; se já tiver conteúdo, é mantida sem alterações.

## Abas de configuração

### `Dim_Parametros`

Configuração geral da instalação, incluindo identidade, taxas e saldo inicial.

Campos: `Chave`, `Valor`, `Descricao`, `Unidade`, `Atualizado_Em`.

### `Dim_IRS`

Escalões e taxas de retenção na fonte de IRS por ano, categoria e situação fiscal.

Campos: `Ano`, `Categoria`, `Situacao_Fiscal`, `Rendimento_Min`, `Rendimento_Max`, `Taxa_Marginal_Pct`, `Parcela_Abater`.

`insertIRS()` (chamada automaticamente pelo Setup) pré-preenche a **Tabela I** oficial de 2026 para o continente (Despacho n.º 233-A/2026, Categoria A — trabalho dependente), cobrindo:

- `SOLT_0D` — não casado, sem dependentes;
- `CAS_2T_0D` a `CAS_2T_3D` — casado, dois titulares, de 0 a 3 ou mais dependentes.

Estes são valores de referência: confirme sempre a tabela vigente no Portal das Finanças antes de usar em folha de pagamento real. `CAS_1T_*` (casado, único titular — Tabela III) e `SOLT_1D` a `SOLT_3D` (não casado com dependentes — Tabela II) ainda não têm dados pré-preenchidos por falta de uma fonte verificada; se precisar deles, introduza os escalões manualmente nesta aba ou peça para serem adicionados com a tabela oficial em mãos.

### `Dim_Funcionarios`

Cadastro e parâmetros de cálculo dos funcionários. Não são criados funcionários de exemplo.

Campos: `ID`, `Nome`, `Tipo`, `Salario_Base`, `Dias_Base_Mes`, `TSU_Func_Pct`, `IRS_Pct`, `NIF`, `IBAN`, `Email`, `Ativo`, `Taxa_Diaria`, `Sub_Alim_Rate`, `Situacao_Fiscal`, `IRS_Taxa_Calculada`.

### `Dim_Categorias`

Categorias reutilizáveis para classificar custos e outros movimentos. `insertCategorias()` mantém as referências genéricas pelo campo `ID`.

Campos: `ID`, `Nome`, `Tipo`, `Subtipo`, `Ativa`.

### `Dim_Pagamentos`

Planeamento de pagamentos recorrentes ou orçamentados a fornecedores. O Setup não cria fornecedores nem compromissos.

Campos: `ID`, `Fornecedor`, `Categoria`, `Dia_Vencimento`, `Tipo`, `Valor_Padrao`, `Ativo`.

### `Dim_IVA_Credito`

Registo de crédito de IVA disponível por período.

Campos: `ID`, `Periodo`, `Tipo`, `Valor_Credito`, `Data_Registo`, `Notas`.

## Abas de movimentos

### `Fact_Invoices`

Faturas emitidas e respetivo estado de recebimento.

Campos: `ID`, `ID_Periodo`, `Mes_Nome`, `ID_Funcionario`, `Nome`, `Taxa_Diaria`, `Dias`, `Subtotal_Dias`, `Bonus`, `Bonus_Anual`, `IVA_Pct`, `IVA_Valor`, `Total_Invoice`, `Data_Registo`, `Notas`, `Recebido`, `Data_Recebimento`.

### `Fact_Salarios`

Detalhe mensal do processamento e custo salarial por funcionário.

Campos: `ID`, `ID_Periodo`, `Mes_Nome`, `ID_Funcionario`, `Nome`, `Salario_Base`, `Dias_Trabalhados`, `Dias_Base`, `SubAlim_Dias`, `SubAlim_Rate`, `SubAlim_Total`, `AC_Inter_Dias`, `AC_Inter_Rate`, `AC_Inter_Total`, `AC_Naci_Dias`, `AC_Naci_Rate`, `AC_Naci_Total`, `KM`, `KM_Rate`, `KM_Total`, `Outros_Nao_Trib`, `Rend_Tributavel`, `Salario_Bruto`, `TSU_Emp_Pct`, `TSU_Emp_Valor`, `TSU_Func_Pct`, `TSU_Func_Valor`, `IRS_Pct`, `IRS_Valor`, `Salario_Liquido`, `Custo_Total_Empresa`, `Data_Registo`, `Notas`, `Desconto`.

### `Fact_Despesas`

Despesas da empresa, associadas a um período e a uma categoria.

Campos: `ID`, `ID_Periodo`, `Mes_Nome`, `ID_Categoria`, `Categoria_Nome`, `Descricao`, `Valor`, `Data_Lancamento`, `Funcionario`, `Notas`, `Pago`.

### `Fact_Reembolsos`

Pedidos de reembolso e acompanhamento do seu estado e pagamento.

Campos: `ID`, `Descricao`, `Valor`, `ID_Categoria`, `Categoria_Nome`, `Funcionario`, `Data_Solicitacao`, `Status`, `Data_Pagamento`, `Notas`, `Tipo`, `Data_Prevista`.

## Aba de resumo

### `Resumo_Mensal`

Agregação mensal de faturação, impostos, custos, reembolsos e resultado. É atualizada pela aplicação a partir dos movimentos.

Campos: `ID_Periodo`, `Ano`, `Mes`, `Mes_Nome`, `Faturacao`, `IVA_Faturado`, `Salarios`, `ValeRefeicao`, `ACInter`, `ACNaci`, `Km`, `DUC`, `TSUEmpresa`, `TSUFuncionario`, `CustoEmpresa`, `IRC`, `ImpostosBanco`, `Contador`, `SeguroSaude`, `Internet`, `Telefone`, `Restaurante`, `MaterialEscritorio`, `MaterialLimpeza`, `MaterialEletronico`, `Programas`, `Vouchers`, `Limpeza`, `Hoteis`, `ParticipacaoLucros`, `Outros`, `ReembolsoPago`, `DespesasTotal`, `CustoTotal`, `Lucro`, `AtualizadoEm`.

## Convenções

- `ID_Periodo` usa ano e mês no formato `AAAAMM`.
- Campos monetários recebem formatação em euros; datas recebem `dd/mm/aaaa`.
- `Ativo`, `Ativa`, `Pago` e `Recebido` são caixas de seleção.
- Não renomeie nem reutilize campos canónicos. Acrescente uma coluna nova apenas se souber como será consumida.
- NIF, IBAN, email, nomes e notas podem conter dados pessoais. Limite acessos, aplique a política de retenção adequada e nunca os publique no repositório.
