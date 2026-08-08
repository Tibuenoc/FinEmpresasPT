# FinEmpresasPT

FinEmpresasPT é uma aplicação de gestão financeira para pequenas empresas em Portugal. É executada como um aplicativo da Web do Google Apps Script e guarda a informação numa planilha Google Sheets pertencente ao instalador.

O projeto cria a estrutura necessária para acompanhar faturação, salários, despesas, reembolsos, pagamentos, IVA e resumos mensais. Não inclui dados empresariais nem uma instalação partilhada pelo autor.

> Este projeto é uma ferramenta de apoio. Não presta suporte oficial contabilístico, fiscal ou jurídico e não substitui a validação por um contabilista certificado. Confirme sempre as taxas, os prazos e as regras aplicáveis à sua empresa em Portugal.

## Capturas da aplicação

As capturas são opcionais e não fazem parte deste repositório. Se documentar a sua instalação, use apenas uma planilha vazia ou dados claramente fictícios, como `Empresa Exemplo` e `Funcionário A`. Nunca publique dados reais, IDs, URLs de implantação ou ecrãs com informação pessoal.

## Pré-requisitos

- Uma conta Google à qual apenas pessoas autorizadas tenham acesso.
- Uma planilha nova ou uma cópia de segurança de uma planilha já utilizada pelo projeto.
- Permissão para criar e executar um projeto Google Apps Script vinculado à planilha.
- Para a instalação com `clasp`: [Node.js](https://nodejs.org/) e Git instalados localmente.
- Conhecimento básico de Google Sheets e Apps Script.

A configuração incluída destina-se a Portugal. Os valores iniciais de IVA, TSU e prazo do DUC são referências configuráveis; verifique-os antes de usar a aplicação em decisões reais.

## Instalação manual

1. Faça uma cópia de segurança da planilha, caso não esteja vazia.
2. Crie uma planilha no Google Sheets e abra-a.
3. Selecione **Extensões → Apps Script**. O projeto aberto desta forma fica vinculado à planilha.
4. No editor, crie os ficheiros com os mesmos nomes e tipos existentes em [`src`](src):
   - scripts: `Code.gs`, `Setup.gs`, `Insert_Categorias.gs` e `Insert_Parametros.gs`;
   - HTML: `index.html`;
   - manifesto: ative **Mostrar o ficheiro de manifesto `appsscript.json` no editor** nas definições do projeto e substitua o conteúdo pelo de `src/appsscript.json`.
5. Copie integralmente o conteúdo de cada ficheiro para o ficheiro correspondente no editor e guarde o projeto.
6. Continue em [Executar o Setup](#executar-o-setup).

Não copie `.clasp.json.example` para o editor do Apps Script: esse ficheiro serve apenas para a ferramenta local `clasp`.

## Instalação com clasp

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

1. No editor do Apps Script, selecione `setupPlanilha` na lista de funções e escolha **Executar**.
2. Introduza, quando solicitado:
   - o nome que será mostrado na aplicação, por exemplo `Empresa Exemplo`;
   - o saldo inicial da empresa — pode ser zero ou negativo;
   - o ano desse saldo, como um número inteiro entre 2000 e 2100.
3. Confirme os três diálogos. Cancelar qualquer um deles termina o processo sem uma instalação parcial.
4. Aguarde a conclusão e confirme que as abas descritas em [`docs/estrutura-dados.md`](docs/estrutura-dados.md) foram criadas.

`setupPlanilha` cria ou completa a estrutura sem apagar colunas adicionais e executa os dois inserts públicos. Pode ser executada novamente: abas, colunas, categorias e parâmetros não são duplicados.

Se precisar de repor apenas os dados de referência, execute as funções separadamente:

- `insertCategorias()` insere ou atualiza as categorias genéricas pelo respetivo ID;
- `insertParametros()` pergunta apenas o saldo inicial e o ano e insere ou atualiza os parâmetros pela chave.

Nenhuma destas funções cria funcionários, fornecedores, faturas, salários ou despesas de exemplo.

### Autorizar as permissões Google

Na primeira execução, o Google solicita autorização para o script ler e alterar a planilha que o contém e apresentar a aplicação Web.

1. Escolha **Rever permissões** e selecione a conta proprietária da planilha.
2. Confirme que o projeto aberto é o seu próprio projeto Apps Script.
3. Se aparecer o aviso de aplicação não validada para um projeto pessoal, abra **Avançado**, prossiga apenas se reconhecer o projeto e confirme as permissões apresentadas.

Não conceda acesso a uma cópia cuja origem, código ou proprietário não tenha verificado.

## Publicar como aplicativo da Web

1. No editor do Apps Script, selecione **Implementar → Nova implantação**.
2. Em **Selecionar tipo**, escolha **Aplicativo da Web**.
3. Adicione uma descrição da versão.
4. Em **Executar como**, escolha o proprietário da instalação.
5. Em **Quem tem acesso**, escolha a opção mais restrita disponível, recomendavelmente **somente o proprietário**.
6. Selecione **Implementar**, conclua a autorização se pedida e guarde a URL gerada num local privado.
7. Abra a URL autenticado com a conta autorizada e confirme que o nome configurado aparece na interface.

Dar acesso a outras contas expõe a essas contas os recursos permitidos pela implantação. Faça essa alteração apenas após avaliar a necessidade e as implicações de segurança.

## Atualizar a aplicação

Antes de qualquer atualização, crie uma cópia de segurança da planilha em **Ficheiro → Fazer uma cópia**.

1. Obtenha a nova versão do código (`git pull`, numa instalação clonada) e reveja as notas da versão.
2. Atualize os ficheiros manualmente ou execute `clasp push`.
3. Execute `setupPlanilha` para adicionar, sem duplicar, eventuais abas, colunas ou referências novas.
4. No Apps Script, abra **Implementar → Gerir implementações**, edite a implantação existente e selecione **Nova versão**.
5. Implemente e volte a abrir a URL. Uma implantação antiga continua a servir o código da versão antiga, mesmo que os ficheiros no editor já tenham sido alterados.

Não apague abas ou dados para atualizar. Se uma versão exigir uma migração especial, siga primeiro as notas dessa versão.

## Solução de problemas

### A autorização falha ou volta a ser pedida

Confirme que iniciou sessão na conta proprietária da planilha e que executou uma função no editor antes de publicar. Reveja as permissões do projeto na conta Google e tente novamente apenas se reconhecer o projeto.

### A aplicação mostra uma versão antiga

Guardar código ou executar `clasp push` não atualiza automaticamente uma implantação versionada. Edite a implantação e escolha **Nova versão**.

### Surge “Aba não encontrada” ou uma coluna não existe

Faça primeiro uma cópia de segurança e execute `setupPlanilha` novamente. A função repõe abas e colunas canónicas ausentes sem remover dados nem colunas adicionais. Não renomeie os cabeçalhos definidos em `docs/estrutura-dados.md`.

### `clasp push` não encontra o projeto ou usa o projeto errado

Confirme que `.clasp.json` existe na raiz, contém o `scriptId` do projeto vinculado à planilha certa e mantém `"rootDir": "src"`. Execute `clasp login --status` para verificar a conta. Nunca reutilize o ID de outra instalação.

### O Setup termina sem criar abas

Se cancelou um dos diálogos, volte a executar `setupPlanilha` e preencha nome, saldo e ano. Um nome vazio, um saldo não numérico ou um ano fora do intervalo 2000–2100 é rejeitado antes da instalação.

### O nome da empresa não aparece

Execute `setupPlanilha` novamente para gravar o nome e depois publique uma nova versão. Antes da configuração, ou se a leitura falhar, a aplicação mostra `Minha Empresa`.

## Segurança dos dados

- Os dados permanecem na conta Google do instalador, dentro da sua planilha e do seu projeto Apps Script.
- A aplicação não requer uma planilha, um projeto ou uma implantação do autor.
- O código público não envia dados para serviços externos.
- `.clasp.json`, URLs de implantação, IDs, capturas com dados e credenciais devem permanecer privados.
- Restrinja o acesso à planilha e à implantação; reveja periodicamente quem pode abrir cada uma.
- Cada empresa deve criar a sua própria planilha, projeto Apps Script e implantação.

## Limitações

- Não existe suporte oficial contabilístico, fiscal ou jurídico.
- Taxas e obrigações podem mudar; valide os parâmetros aplicáveis em Portugal.
- O repositório não fornece dados de exemplo, funcionários, fornecedores, movimentos históricos nem serviços de alojamento.
- O proprietário da instalação é responsável por acessos, cópias de segurança, retenção e correção dos dados.

## Licença

Distribuído sob a licença MIT. Consulte [`LICENSE`](LICENSE).
