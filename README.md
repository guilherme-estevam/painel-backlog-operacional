# Backlog Operacional

Painel web para acompanhar, hora a hora, a fila de tickets de atendimento (backlog), os prazos de SLA e a produção das equipes. Construído com **Google Apps Script + Google Sheets**, alimentado por um workflow **n8n** que consulta um data warehouse (Databricks).

> **Sobre esta versão:** este repositório é uma versão de portfólio. Todos os dados são fictícios (`usuario.01`, `Pessoa B`, `Coordenação A`), nomes de pessoas, e-mails, endereços internos, IDs, nomes de tabelas e a marca da empresa foram removidos ou trocados por marcadores (`tb_historico_tickets`, `https://exemplo.invalid`, `COLE_AQUI_O_ID_DA_PLANILHA`), e nenhum dado real de operação ou de colaboradores foi incluído.

## O que o painel mostra

- **Resumo Executivo por grupo de áreas** (abas *N1·N2·N3*, *Atendimento·RA·Lote·Res.Aut.* e *Demais Áreas*): fila às 8h, fila agora, variação, D0 (tickets abertos no dia), produção do dia por tipo (backlog x D0) e por quem trabalhou (agentes x lote), e **aging médio** da fila. Cada grupo tem também um card **Geral**, que soma as áreas da aba.
- **Evolução hora a hora** de cada área e do grupo.
- **Faixas de SLA** (prazo vencido, vence hoje, no prazo…) por área e por hora, com a lista de tickets de cada célula.
- **Motivos por área** e **Motivos x SLA**: quais motivos concentram a fila e em que faixa de prazo. Na aba Motivos, os níveis 1 a 3 ficam na primeira linha e as demais áreas na segunda.
- **Produção · Capacidade x Realizado**: produção por pessoa e por área comparada à capacidade planejada, com filtros de coordenação e cargo e tabelas com cabeçalho fixo.
- **Histórico diário** e **Consolidado do mês**: backlog no início e no fim do dia, D0 e produção, com gráficos e exportação.
- Tema claro/escuro, animações de entrada e layout responsivo.

## Arquitetura

```
Data warehouse (SQL)  ──►  n8n (agendado)  ──►  Apps Script (doPost)  ──►  Google Sheets (estado + histórico)
                                                         │
                                                         └──►  painel.html (doGet)  ◄──  navegador
```

- **n8n** roda as consultas, calcula os indicadores e envia um JSON de "estado" para o Apps Script.
- **Apps Script** (`Code.gs`) grava o estado e o histórico numa planilha (em blocos grandes de JSON) e serve o painel.
- **Painel** (`painel.html`) é uma página única (HTML + CSS + JS), que lê o estado com `google.script.run` e desenha tudo no navegador.

### Rotinas do workflow (n8n)

O JSON do workflow **não** foi publicado, porque as consultas carregam o esquema e as regras internas da empresa. Em resumo, ele faz:

| Rotina | Quando | O que faz |
|---|---|---|
| Rodada do painel | De hora em hora, durante o expediente | Tira a foto da fila por área e hora, calcula faixas de SLA, aging, motivos e produção, e envia o estado. A última rodada do dia grava o histórico. |
| Recuperação de horas | Na própria rodada | Se uma hora ficou sem foto (rodada que falhou), refaz aquela hora com a versão da tabela daquele horário (*time travel*). |
| Fila noturna | À noite, um pedaço por horário | Reprocessa a produção dos últimos dias em pedaços pequenos (até 3 dias), com pelo menos 1 hora entre execuções. |
| Recuperação do dia anterior | De madrugada | Se o histórico de ontem não foi salvo, refaz início, fim e D0 do dia e coloca a produção na fila. |

### Proteções importantes

- **Trava contra gravar vazio**: se uma consulta falhar e voltar vazia, o dia não é gravado, para não apagar dados bons.
- **Abertura do dia**: a primeira rodada que funcionar abre o dia, mesmo que a rodada inicial tenha falhado; um erro de leitura nunca zera o dia.
- **Execução única por rodada**: consultas pesadas rodam uma vez só (não uma vez por linha).

## Estrutura

```
apps-script/
  Code.gs       servidor (doGet/doPost, gravação de estado e histórico, recuperações)
  painel.html   interface completa do painel
```

## Como executar

1. Crie uma planilha no Google Sheets e um projeto Apps Script ligado a ela.
2. Copie `Code.gs` e `painel.html` para o projeto.
3. Em `Code.gs`, troque `COLE_AQUI_O_ID_DA_PLANILHA` pelo ID da sua planilha e revise os endereços `https://exemplo.invalid`.
4. Implante como **App da Web** (Implantar → Nova implantação).
5. Envie um estado de teste por `POST` para a URL da implantação (no formato esperado por `doPost`) ou adapte o seu próprio fluxo de dados.

Sem um fluxo de dados configurado, o painel abre vazio: ele foi feito para receber o estado de um processo externo (em produção, o n8n).

## Tecnologias

Google Apps Script · Google Sheets · HTML/CSS/JavaScript puro · n8n · SQL (Databricks)
