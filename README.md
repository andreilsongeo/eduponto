# EduPonto

Registro de aulas dadas e geração do livro de ponto da escola: calendário
letivo, professores, disciplinas, turmas e grade de horários organizados
numa aplicação só, com relatórios prontos para imprimir e assinar —
incluindo sábado letivo equivalente, extra regência e os tempos de
planejamento/APE/PCA.

O EduPonto faz parte do **Escola em Módulos**, um conjunto de ferramentas
de rotinas escolares que compartilham uma base comum de cadastros:
elaborado por professores, para professores e escolas públicas.

Este repositório guarda o kit do EduPonto nas suas **duas edições**.
Ver a tela do repositório está correto: ele não é o aplicativo de nenhuma
escola e não contém dado real de escola, professor ou estudante.

## Edição online — conhecer e usar no navegador

O arquivo [`index.html`](index.html) é a edição online: abre direto no
navegador, sem conta, sem banco online e **sem salvamento em servidor**.
Ela nasce com um modelo para conhecer o aplicativo: escola, professores,
turmas, disciplinas e matriz fictícios, combinados ao
[calendário oficial da SEEC RN 2027](docs/calendario-seec-rn-2027.md),
com 200 dias letivos, feriados, recesso, jornadas pedagógicas e bimestres
marcados conforme a portaria.

Ao criar um calendário novo de 2027, é possível aproveitar as marcações
oficiais da SEEC RN que já estão no sistema e ajustar o que for local,
como o feriado do padroeiro do município.

Como nada fica salvo online, a guarda do trabalho é o arquivo de backup:

1. Clique em **Baixar backup (JSON)** na faixa no topo do aplicativo.
2. Guarde o arquivo baixado na sua pasta.
3. Para retomar, clique em **Abrir backup** e escolha esse JSON.

O navegador guarda apenas um rascunho local, neste computador e neste
navegador. A edição online não sincroniza entre computadores ou pessoas e
não lê a Base Comum. Para uso compartilhado da coordenação, a edição em
planilha é o caminho.

## Edição planilha — uso compartilhado e Base Comum

A pasta [`planilha/`](planilha/) traz a edição que mora numa planilha
Google da própria escola, com Apps Script na conta de quem instala. É a
edição para a rotina compartilhada da coordenação e para quem usa a
**Base Comum Escolar**: escola, logo, responsáveis, professores,
disciplinas, turmas e carga semanal são cadastrados uma vez na base e
lidos pelo EduPonto, com prévia conferível antes de importar. Quem não
usa a base preenche tudo no próprio EduPonto e pode conectá-lo à base
depois, sem perder o que já preencheu.

A instalação acontece na conta da escola — o repositório só guarda o kit
e o roteiro. Siga o passo a passo em
[`planilha/INSTALAR.md`](planilha/INSTALAR.md): copiar a planilha-modelo,
colar backend e frontend no Apps Script da cópia, implantar como
aplicativo da web e concluir a instalação em tela.

Cada escola copia, instala e é dona dos próprios dados. Não há servidor
central, o projeto não arquiva dados de nenhuma escola e a leitura da
Base Comum é somente leitura: o EduPonto nunca escreve na base e não lê
estudantes nem dados de apoio/NEE.

> O EduPonto em planilha não tem login próprio: quem abre o endereço do
> aplicativo de uma escola enxerga os dados dela. Esse endereço é de uso
> interno e nunca deve ser divulgado publicamente.

## Apoie o projeto

O Escola em Módulos é uma iniciativa individual, sem patrocínio nem
anunciantes. Se a ferramenta ajudar a sua escola e você quiser colaborar
para ela continuar, veja como em
[escolaemmodulos.com.br/#apoie](https://escolaemmodulos.com.br/#apoie).
A colaboração é voluntária: nada fica bloqueado para quem não contribui.
