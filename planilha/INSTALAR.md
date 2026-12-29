# Instalar o EduPonto na sua escola

> **Versão vigente: distribuição · passo 7 · ajuste 1.** Se você tem o
> pacote do passo 7 sem este ajuste, ele está **superado — não
> instale**; use somente os arquivos desta versão. Quem já instalou o
> passo 7 deve colar este par por cima e reimplantar em nova versão.

Você precisa de uma conta Google da escola (ou do professor/coordenador
responsável). Nada é instalado em servidor de terceiros: o EduPonto mora
numa planilha da sua conta, e os dados da escola ficam nela.

## Antes de começar: as duas planilhas e os três endereços

O EduPonto trabalha com duas planilhas, cada uma com um papel:

- **Base Comum Escolar** é o **cadastro compartilhado** da escola: nome e
  logo da escola, responsáveis, professores, disciplinas, turmas e a
  carga semanal de cada professor. Quem usa os módulos do Escola em
  Módulos cadastra isso uma vez só, na base.
- **Planilha do EduPonto** é o **caderno de trabalho do livro de ponto**:
  calendário letivo, grade de horários, registro de aulas e relatórios.

Os dados fluem da base para o EduPonto, por leitura. O EduPonto **nunca
escreve na base** e não lê estudantes nem dados de apoio/NEE.

E há três endereços que não devem ser confundidos:

1. **Endereço `/copy`** (da planilha-modelo): instala uma cópia própria na
   sua conta. É o link de instalação.
2. **Endereço `/exec`** (do aplicativo implantado): abre o EduPonto de uma
   escola já instalada. É de uso interno — o EduPonto não tem login
   próprio, então **nunca divulgue o `/exec` da sua escola**.
3. **Repositório** (onde você está lendo isto): guarda o kit — código e
   roteiro. Ver a tela do repositório está correto; a instalação acontece
   na conta da escola, seguindo os passos abaixo.

Trocar `/exec` por `/copy` (ou o contrário) não converte um endereço no
outro — só quebra o link.

## Qual caminho seguir?

| | Escola completa, pela Base Comum (recomendado) | EduPonto avulso |
|---|---|---|
| Cadastros | Cadastrados uma vez na Base Comum e lidos pelo EduPonto, com prévia antes de importar | Preenchidos dentro do próprio EduPonto |
| Configuração da escola | Nome, endereço, logo e responsáveis vêm da base | Digitados nas Configurações do EduPonto |
| Custo honesto | Exige instalar e manter a Base Comum | Redigita cadastros que outros módulos também pediriam; sem ligação entre módulos |
| Depois | Reler a base atualiza o que mudou, sem duplicar | Pode conectar à Base Comum depois, sem perder o já preenchido: a prévia mostra o que já existe e só acrescenta o que falta |

Nos **dois** caminhos, o **calendário letivo** e a **grade de horários**
são organizados dentro do EduPonto. Importar os cadastros da base não
cria calendário nem grade automaticamente — a carga semanal vinda da base
serve de conferência para montar a grade. E o **logo** só vem da base se
estiver cadastrado nela em formato aceito (endereço de imagem ou link de
arquivo do Drive compartilhado para leitura); se vier vazio ou em formato
não aceito, a prévia avisa e você pode enviar o arquivo direto nas
Configurações do EduPonto.

## ⚠ Alerta antes de autorizar o Google

Durante a instalação, o Google vai pedir autorização. Saiba antes o que
vai aparecer:

- **Escolha da conta**: use a conta dona da cópia da planilha. A cópia, o
  aplicativo e todos os dados ficam nessa conta — nada vai para o projeto
  nem para terceiros.
- **Aviso de aplicativo não verificado**: como o código é colado pela
  própria escola, o Google pode mostrar “O Google não verificou este
  app”. O caminho é **Avançado → Acessar (nome do projeto)**. Só prossiga
  se você colou o código deste kit, sem alterações de origem desconhecida.
- **Permissões pedidas**: acesso à planilha da cópia (para ler e gravar
  os dados do EduPonto) e, no caminho pela Base Comum, leitura da
  planilha da base que você indicar. É isso que faz o aplicativo
  funcionar; sem autorizar, ele não abre.
- **Conta institucional pode ser bloqueada**: contas de escola/rede
  administradas podem impedir cópia, implantação ou autorização por regra
  do administrador. Isso é regra da conta, não erro seu. As saídas são
  pedir a liberação ao administrador da rede ou instalar numa conta
  pessoal do responsável, ciente de que os dados moram nela.

## 1. Copie a planilha-modelo

Abra o link de cópia e clique em **Fazer uma cópia**:

> [Copiar a planilha-modelo do EduPonto](https://docs.google.com/spreadsheets/d/13WTsjTj1kLYjDeRc56jgsAOdaNL44VfFA6Y9mmIWaJQ/copy)

A cópia nasce com a estrutura do EduPonto e dados de amostra fictícios,
para explorar sem medo. Renomeie para algo como
**EduPonto — nome da escola** e guarde na pasta da escola no Drive.
Trabalhe sempre na **sua cópia** — nunca na planilha-modelo.

## 2. Cole o backend e o frontend no Apps Script da cópia

1. Na planilha copiada, abra **Extensões → Apps Script**.
2. No arquivo de código (`.gs`), apague todo o conteúdo e cole todo o
   conteúdo de [`backend/Code.gs`](backend/Code.gs). Salve.
3. Crie um arquivo HTML chamado exatamente **Index** (menu **+ → HTML**;
   se já existir um arquivo `Index`, use ele), apague o conteúdo de
   exemplo e cole todo o conteúdo de
   [`frontend/Index.html`](frontend/Index.html). Salve.

O nome precisa ser exatamente **Index**: é o arquivo que o backend abre.
Backend e frontend formam um par — não misture arquivos de versões
diferentes.

## 3. Implante como aplicativo da web

1. No Apps Script, clique em **Implantar → Nova implantação**.
2. Tipo: **Aplicativo da web**.
3. Executar como: **Eu** (a conta dona da planilha).
4. Quem pode acessar: o **mais restrito que a rotina da escola permitir**
   (domínio da escola, quando a conta oferece). “Qualquer pessoa com o
   link” significa que qualquer pessoa que receba o endereço abre os
   dados da escola, porque o EduPonto não tem login próprio.
5. Clique em **Implantar**, autorize quando o Google pedir (veja o alerta
   acima) e copie o endereço terminado em **`/exec`** — é o link interno
   da sua escola. Guarde-o com a coordenação; não o divulgue.

> Ao atualizar o código depois, salvar não basta: use
> **Implantar → Gerenciar implantações → editar (lápis) → Versão: Nova
> versão → Implantar**. O endereço `/exec` continua o mesmo. Cópias já
> instaladas **não se atualizam sozinhas**: cada atualização futura exige
> colar o novo par de arquivos e reimplantar em nova versão.

## 4. Conclua a instalação em tela

Abra o endereço `/exec`. Na primeira abertura aparece a instalação em
tela, em quatro etapas: aviso, ponto de partida, dados da escola e
conclusão. No ponto de partida, escolha:

- **Começar do zero** — apaga os dados de amostra e deixa a escola limpa
  para preencher (ou para importar da Base Comum); ou
- **Explorar com dados de amostra** — mantém os exemplos fictícios, com
  uma faixa avisando que são de amostra e um botão para apagá-los depois
  e começar do zero.

## 5. Traga os cadastros (ou preencha)

### Caminho A — pela Base Comum (recomendado)

Pré-requisito: a Base Comum Escolar da escola já instalada e cadastrada,
na mesma conta ou compartilhada com ela para leitura.

1. No EduPonto, abra **Configurações** e role até a seção **Base Comum
   Escolar**.
2. Cole o endereço completo da planilha da Base Comum (ou só o trecho
   entre `/d/` e `/edit`) no campo **ID da planilha da Base Comum**.
3. Clique em **Ler da Base Comum**. A prévia mostra, com caixas de
   seleção: a **Configuração da escola** (nome, subtítulo, endereço,
   município/UF, logo e responsáveis — valor da base ao lado do valor
   atual), professores, disciplinas, turmas e a conferência da carga
   semanal. Item novo vem marcado; item já existente ou já igual vem
   desmarcado; campo vazio na base nunca apaga o que está no EduPonto.
4. Confira, desmarque o que não quiser trazer e clique em **Importar
   marcados**. Espere o indicador **“Salvo ✓”** antes de continuar.
5. Relendo a base depois, o que já entrou aparece como existente —
   importar de novo não duplica.

### Caminho B — avulso, com preenchimento próprio

1. Nas **Configurações**, preencha nome, subtítulo, endereço,
   município/UF, envie o logo e cadastre os responsáveis pelas
   assinaturas. Salve.
2. Cadastre professores, disciplinas e turmas nas telas próprias.
3. Quando quiser, conecte à Base Comum pelo Caminho A: a prévia reconhece
   o que já existe e acrescenta só o que falta, sem apagar o preenchido.

## 6. Organize o ano: calendário e grade

Nos dois caminhos, esta parte é dentro do EduPonto:

1. Em **Calendário**, marque dias letivos, feriados, recessos, sábados
   letivos equivalentes e os períodos do ano.
2. Em **Matriz de Alocação**, monte a grade de horários de cada turma.
   Quem veio da Base Comum pode conferir a grade contra a carga semanal
   prevista na seção da base, em Configurações.
3. Com calendário e grade prontos, gere o livro de ponto e os relatórios
   em **Relatórios**, conferindo timbre, logo e assinaturas antes de
   imprimir.

## Teste curto de conferência

Faça nesta ordem e confira cada item:

1. No topo do menu lateral, abaixo de “EduPonto”, aparece o selo
   **“distribuição · passo 7 · ajuste 1”** — é a prova de qual cópia abriu.
2. Em **Configurações**, role até o fim: aparece o aviso discreto de
   colaboração do Escola em Módulos, com link para a página do projeto.
3. Caminho A: **Ler da Base Comum** mostra a prévia com a seção
   **Configuração da escola**; o logo pode vir vazio se ainda não estiver
   cadastrado na base — isso é dado faltando na base, não defeito da
   importação. Importe os marcados e espere o **“Salvo ✓”**.
   Caminho B: salve as Configurações preenchidas e espere o **“Salvo ✓”**.
4. Gere um relatório ou livro de ponto: timbre com nome/logo/responsáveis
   no lugar — e **sem** o aviso de colaboração, que nunca entra em
   impressos.
5. Confira o nome do calendário no Dashboard, no seletor de calendário
   ativo e na prévia do livro de ponto: deve ser um nome legível (por
   exemplo, “Calendário Letivo 2026”), nunca um texto longo de data como
   “Thu Jan 01 2026 00:00:00 GMT-0300 (...)”.
6. Recarregue a página: os dados continuam lá, sem duplicar.
