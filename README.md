# FinEmpresasPT

FinEmpresasPT é uma aplicação de gestão financeira para pequenas empresas em Portugal. Ela vive dentro da sua própria conta Google: os dados ficam guardados numa planilha do Google Sheets que só você controla, e a aplicação roda como uma "página Web" privada criada pelo Google Apps Script — uma ferramenta gratuita já incluída em qualquer conta Google.

Não é preciso saber programar para instalar. O processo é, na prática, copiar alguns ficheiros de texto para dentro da sua planilha e clicar em alguns botões — sem servidores próprios, sem mensalidade e sem enviar dados para fora da sua conta Google.

O projeto cria a estrutura necessária para acompanhar faturação, salários, despesas, reembolsos, pagamentos, IVA e resumos mensais. Não vem com nenhuma empresa, funcionário ou planilha de exemplo já preenchida — você começa do zero, com os seus próprios dados.

> Este projeto é uma ferramenta de apoio. Não presta suporte oficial contabilístico, fiscal ou jurídico e não substitui a validação por um contabilista certificado. Confirme sempre as taxas, os prazos e as regras aplicáveis à sua empresa em Portugal.

## Capturas da aplicação

As capturas são opcionais e não fazem parte deste repositório. Se documentar a sua instalação, use apenas uma planilha vazia ou dados claramente fictícios, como `Empresa Exemplo` e `Funcionário A`. Nunca publique dados reais, IDs, links da sua aplicação ou ecrãs com informação pessoal.

## Pré-requisitos

Para instalar da forma recomendada (manual), só precisa de:

- Uma conta Google onde apenas pessoas de confiança tenham acesso.
- Saber criar uma planilha nova no Google Sheets (ou usar uma cópia de segurança de uma planilha já usada com este projeto).

Existe também um caminho alternativo mais rápido para quem já sabe usar terminal e Git — descrito mais abaixo em [Instalação com clasp (avançado, opcional)](#instalação-com-clasp-avançado-opcional). Esse caminho pede, adicionalmente, [Node.js](https://nodejs.org/) e Git instalados no computador.

A configuração incluída destina-se a Portugal. Os valores iniciais de IVA, TSU e prazo do DUC são referências que você pode ajustar; confirme-os antes de usar a aplicação em decisões reais.

## Instalação manual

Este é o caminho recomendado — não exige nada além de copiar e colar.

1. Se já tiver uma planilha deste projeto com dados, faça primeiro uma cópia de segurança (**Ficheiro → Fazer uma cópia**).
2. Crie uma planilha nova e vazia no Google Sheets e deixe-a aberta.
3. No menu da planilha, escolha **Extensões → Apps Script**. Vai abrir-se um editor de código numa nova aba — este editor fica automaticamente associado só a esta planilha.
4. Nesse editor, você vai criar 6 ficheiros e colar dentro de cada um o conteúdo correspondente que está na pasta [`src`](src) deste repositório:
   - 4 ficheiros de código: `Code.gs`, `Setup.gs`, `Insert_Categorias.gs` e `Insert_Parametros.gs`;
   - 1 ficheiro de interface: `index.html`;
   - 1 ficheiro de configuração: nas definições do projeto (ícone de engrenagem), ative a opção **Mostrar o ficheiro de manifesto `appsscript.json` no editor**; depois abra esse ficheiro e substitua o conteúdo pelo de `src/appsscript.json`.

   Para cada um, use o botão de adicionar ficheiro (**+**) ao lado de "Ficheiros", escolha o tipo certo (Script ou HTML), dê exatamente o mesmo nome do ficheiro original (sem a extensão `.gs`, que o próprio editor já adiciona) e cole o conteúdo todo.
5. Guarde o projeto (ícone de disquete ou Ctrl/Cmd+S).
6. Continue em [Executar o Setup](#executar-o-setup) — é lá que você dá um nome à sua empresa e a aplicação ganha vida.

Não copie o ficheiro `.clasp.json.example` para este editor — ele só é usado pelo caminho avançado com `clasp`, descrito a seguir.

## Instalação com clasp (avançado, opcional)

> ⚠️ Esta secção é só para quem já tem experiência com terminal, linha de comandos e Git. Se não tiver certeza do que isso significa, use a [Instalação manual](#instalação-manual) acima — o resultado final é exatamente o mesmo.

Este caminho troca o "copiar e colar" por uma ferramenta de linha de comandos chamada `clasp`, útil para quem for atualizar o código com frequência.

1. Instale o `clasp`:

   ```sh
   npm install -g @google/clasp
   ```

2. Inicie sessão na conta Google que será proprietária da instalação:

   ```sh
   clasp login
   ```

3. Clone o repositório e entre na pasta:

   ```sh
   git clone https://github.com/Tibuenoc/FinEmpresasPT.git FinEmpresasPT
   cd FinEmpresasPT
   ```

4. Crie uma planilha no Google Sheets. Nela, abra **Extensões → Apps Script** para criar um projeto vinculado.
5. Nas **Definições do projeto**, copie o ID do script. Na raiz do repositório, copie `.clasp.json.example` para `.clasp.json` e substitua `COLOQUE_AQUI_O_ID_DO_SEU_APPS_SCRIPT` pelo ID copiado:

   ```sh
   cp .clasp.json.example .clasp.json
   ```

   Em PowerShell, use `Copy-Item .clasp.json.example .clasp.json`.

6. Envie os seis ficheiros públicos de `src/`:

   ```sh
   clasp push
   ```

7. Abra o editor para confirmar o envio e continue com o Setup:

   ```sh
   clasp open
   ```

O `.clasp.json` contém o identificador da sua instalação e é ignorado pelo Git. Não o publique nem substitua o ficheiro de exemplo no repositório.

## Executar o Setup

Depois de instalar os ficheiros (por qualquer um dos dois caminhos acima), falta um último passo: pedir à aplicação para criar as abas e perguntar o nome da sua empresa.

1. Feche a aba da planilha e abra-a de novo (ou simplesmente atualize a página). Isto é necessário só na primeira vez, para a planilha "perceber" que o código novo foi instalado.
2. Vai aparecer um novo menu chamado **ConfigurarAPP** no topo da planilha, ao lado de Ficheiro, Editar, Ver, etc. Clique nele e escolha **Executar Setup**.
3. A aplicação vai fazer três perguntas, uma de cada vez, ali mesmo na planilha:
   - o nome que vai aparecer na aplicação, por exemplo `Empresa Exemplo`;
   - o saldo inicial da empresa — pode ser zero ou até negativo;
   - o ano a que esse saldo se refere (um número entre 2000 e 2100).
4. Responda às três e confirme cada uma com **OK**. Se cancelar qualquer uma delas, a aplicação avisa que a configuração foi cancelada e não cria nada pela metade — é só voltar ao menu **ConfigurarAPP** e tentar de novo.
5. No final, aparece um aviso a confirmar quantas abas foram criadas e quantas categorias, parâmetros e escalões de IRS de referência foram criados/atualizados — por exemplo "Categorias: 22 criada(s), 0 atualizada(s)". Se esse aviso mostrar sempre "0 criada(s), 0 atualizada(s)" mesmo numa instalação nova, é sinal de que algo não está certo; confira se os 6 ficheiros de [`src`](src) foram todos copiados. Pode conferir a lista completa de abas em [`docs/estrutura-dados.md`](docs/estrutura-dados.md).

A tabela de IRS pré-preenchida cobre hoje só "não casado, sem dependentes" e "casado, dois titulares" (0 a 3+ dependentes) — valores de referência de 2026, a confirmar sempre no Portal das Finanças. "Casado, único titular" e "não casado com dependentes" ainda não têm dados por falta de uma tabela oficial verificada; veja [`docs/estrutura-dados.md`](docs/estrutura-dados.md#dim_irs) para preencher manualmente se precisar deles.

Este Setup pode ser executado novamente sempre que quiser (por exemplo, depois de atualizar o código): ele completa o que faltar sem apagar nem duplicar nada que já exista.

Se, por algum motivo, o menu **ConfigurarAPP** não aparecer, ainda é possível rodar o Setup pelo caminho antigo: abra **Extensões → Apps Script**, selecione `setupPlanilha` na lista de funções (menu suspenso acima do editor) e escolha **Executar**. Note que, por esse caminho, as perguntas aparecem na aba da planilha, não na aba do editor de código — mantenha as duas abas abertas e volte à aba da planilha para respondê-las.

Se, ao testar diretamente no editor de código, você selecionar a função `onOpen` e clicar em **Executar**, vai ver o erro "Cannot call SpreadsheetApp.getUi() from this context". Isso é esperado e inofensivo: essa função só funciona quando é a própria planilha que a chama ao ser aberta, não quando é executada manualmente no editor. Para testar de verdade se o menu **ConfigurarAPP** foi instalado, feche a aba da planilha e abra-a de novo — não use o botão Executar do editor para isso.

Se precisar de repor só as categorias e os parâmetros padrão (sem mexer nas outras abas), existem duas funções específicas para isso, disponíveis apenas pelo editor de código: `insertCategorias()` atualiza as categorias genéricas, e `insertParametros()` pergunta apenas o saldo inicial e o ano. Nenhuma das duas cria funcionários, fornecedores, faturas, salários ou despesas de exemplo.

### Autorizar as permissões Google

Na primeira vez que executar qualquer ação (pelo menu ou pelo editor), o Google vai pedir autorização para o script ler e alterar esta planilha e mostrar a aplicação Web.

1. Escolha **Rever permissões** e selecione a conta dona da planilha.
2. Confirme que o projeto que está a abrir é o seu próprio (o que você acabou de criar).
3. Como este é um projeto pessoal ainda não validado publicamente pelo Google, vai aparecer um aviso de "app não verificada". Clique em **Avançado** e depois em **Aceder a [nome do projeto] (não seguro)** — isto é normal e esperado para projetos Apps Script criados por você mesmo.

Só avance nesta autorização se reconhecer o projeto que criou. Nunca autorize uma cópia cuja origem você não tenha verificado.

## Publicar como aplicativo da Web

Este passo é o que dá à aplicação a sua própria página, com um visual completo (em vez de só as abas da planilha).

1. No editor do Apps Script, escolha **Implementar → Nova implantação**.
2. Em **Selecionar tipo**, escolha **Aplicativo da Web**.
3. Escreva uma descrição curta para identificar esta versão.
4. Em **Executar como**, escolha a sua própria conta (o proprietário).
5. Em **Quem tem acesso**, escolha a opção mais restrita disponível — o ideal é **Só eu**.
6. Clique em **Implementar**, conclua a autorização se for pedida, e guarde a URL (o link) que aparece num local privado, como um gestor de senhas.
7. Abra esse link, entre com a conta autorizada, e confirme que o nome da sua empresa aparece na aplicação.

Dar acesso a outras contas nesse passo faz com que essas contas passem a ver os dados da planilha através da aplicação. Só faça isso depois de pensar bem se é realmente necessário.

## Atualizar a aplicação

Antes de qualquer atualização, faça uma cópia de segurança da planilha em **Ficheiro → Fazer uma cópia**.

1. Consiga a versão mais recente do código: quem instalou manualmente, baixa novamente os ficheiros de `src/` (por exemplo, através da página do repositório no GitHub) e copia o conteúdo atualizado para dentro do editor do Apps Script, substituindo o que já estava lá; quem instalou com `clasp`, roda `git pull` seguido de `clasp push`.
2. Volte ao menu **ConfigurarAPP** na planilha e escolha **Executar Setup** de novo — isto adiciona, sem apagar nem duplicar, qualquer aba ou coluna nova que a atualização tenha trazido.
3. No editor do Apps Script, abra **Implementar → Gerir implementações**, edite a implantação existente e escolha **Nova versão**.
4. Implemente e abra novamente o link da aplicação para confirmar que a atualização entrou em vigor. Uma implantação antiga continua a mostrar a versão anterior, mesmo que os ficheiros no editor já tenham sido alterados — por isso o passo 3 é sempre necessário.

Nunca apague abas ou dados para atualizar. Se alguma versão exigir um passo especial de migração, isso será indicado nas notas dessa versão.

## Solução de problemas

### O Setup termina sem criar nenhuma aba

A causa mais comum: você rodou o Setup pelo editor de código (não pelo menu **ConfigurarAPP**) e uma das três perguntas apareceu na aba da planilha, não na aba do editor — sem responder, ela expira sozinha e a aplicação entende isso como um cancelamento. Volte ao menu **ConfigurarAPP → Executar Setup**, mantenha os olhos na aba da planilha e responda às três perguntas (nome, saldo inicial, ano) assim que elas aparecerem. Um nome em branco, um saldo que não seja um número ou um ano fora de 2000–2100 também impedem a instalação — a aplicação avisa qual foi o problema.

### A autorização falha ou volta a ser pedida

Confirme que iniciou sessão na conta dona da planilha e que já executou pelo menos uma ação (pelo menu ou pelo editor) antes de tentar publicar a aplicação. Reveja as permissões do projeto nas definições da sua conta Google e tente novamente, só se reconhecer o projeto.

### A aplicação mostra uma versão antiga

Guardar o código, ou usar `clasp push`, não atualiza sozinho uma implantação já publicada. É preciso editar a implantação existente e escolher **Nova versão**, como descrito em [Atualizar a aplicação](#atualizar-a-aplicação).

### Aparece "Aba não encontrada" ou falta uma coluna

Faça primeiro uma cópia de segurança e use o menu **ConfigurarAPP → Executar Setup** de novo. Ele repõe as abas e colunas que faltarem, sem apagar dados nem colunas extra que você tenha adicionado. Não renomeie os títulos de coluna definidos em [`docs/estrutura-dados.md`](docs/estrutura-dados.md).

### As categorias, parâmetros ou escalões de IRS não aparecem preenchidos

O aviso final do Setup mostra quantas categorias, parâmetros e escalões de IRS foram criados ou atualizados (por exemplo "Categorias: 22 criada(s), 0 atualizada(s)"). Se ele mostrar sempre "0 criada(s), 0 atualizada(s)" numa instalação nova, confira primeiro se o seu projeto no editor do Apps Script tem exatamente estes 6 ficheiros: `Code.gs`, `Setup.gs`, `Insert_Categorias.gs`, `Insert_Parametros.gs`, `index.html` e `appsscript.json`. Se algum estiver faltando, crie-o e copie o conteúdo correspondente de [`src`](src). Depois, use o menu **ConfigurarAPP → Executar Setup** de novo.

Se o aviso mostrar as linhas criadas mas a aba parecer vazia ao rolar do topo, verifique se os dados foram escritos bem abaixo da área visível (linha 500+): isso indicava um problema já corrigido nesta versão, em que aplicar validação a uma aba nova empurrava novas linhas para muito além do esperado. Atualizar `Insert_Categorias.gs`, `Insert_Parametros.gs` e `Setup.gs` para a versão mais recente e rodar o Setup de novo resolve — os dados já inseridos no lugar errado não são movidos automaticamente, mas os novos passam a entrar no lugar certo.

### O nome da empresa não aparece na aplicação

Rode o Setup novamente para gravar o nome, publique uma nova versão da implantação (veja [Atualizar a aplicação](#atualizar-a-aplicação)) e abra o link de novo. Antes de configurar, ou se a leitura falhar por algum motivo, a aplicação mostra `Minha Empresa` como reserva.

### (Avançado) `clasp push` não encontra o projeto ou usa o projeto errado

Só relevante para quem instalou pelo caminho com `clasp`. Confirme que `.clasp.json` existe na raiz do repositório, contém o `scriptId` do projeto vinculado à planilha certa e mantém `"rootDir": "src"`. Execute `clasp login --status` para conferir a conta em uso. Nunca reutilize o identificador de outra instalação.

## Segurança dos dados

- Os seus dados ficam só na sua conta Google, dentro da sua planilha e do seu projeto Apps Script — nunca numa planilha ou projeto do autor deste repositório.
- O código público não envia nenhum dado para serviços externos.
- Mantenha privados: o link da sua aplicação publicada, o ficheiro `.clasp.json`, e qualquer captura de ecrã com dados reais.
- Reveja de vez em quando quem tem acesso à sua planilha e à sua aplicação publicada, e restrinja sempre que possível.
- Cada empresa deve ter a sua própria planilha, o seu próprio projeto Apps Script e a sua própria publicação — nunca partilhe uma instalação entre empresas diferentes.

## Limitações

- Não existe suporte oficial contabilístico, fiscal ou jurídico.
- Taxas e obrigações podem mudar; confirme sempre os valores aplicáveis à sua empresa em Portugal.
- O repositório não vem com dados de exemplo, funcionários, fornecedores, movimentos históricos nem qualquer serviço de alojamento — cada instalação começa vazia.
- Quem instala é responsável pelos acessos, cópias de segurança, e correção dos próprios dados.

## Licença

Distribuído sob a licença MIT. Consulte [`LICENSE`](LICENSE).
