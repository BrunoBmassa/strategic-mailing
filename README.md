# Mailing Estratégico

> **EN:** Python desktop app that builds the daily work base of a collection operation by crossing the daily portfolio file with nine auxiliary bases, delivering one Excel file ready for the dialer, WhatsApp/SMS campaigns and supervision.

![App processando as 10 bases de exemplo e exportando a base do dia.](docs/app.png)
<sub>App processando as 10 bases de exemplo e exportando a base do dia.</sub>

![Base de saída: uma linha por contrato, com as marcações cruzadas das bases auxiliares (recorte de colunas).](docs/planilha.png)
<sub>Base de saída: uma linha por contrato, com as marcações cruzadas das bases auxiliares (recorte de colunas).</sub>


Aplicativo desktop em Python que monta, todo dia, a base de trabalho de uma operação de cobrança. Ele parte da **remessa diária** da carteira e cruza cada contrato com **nove bases auxiliares**, entregando um único Excel pronto para discador, listas manuais, campanhas de WhatsApp/SMS e para o acompanhamento de supervisão e monitoria.

Nasceu como tradução de um conjunto de macros VBA. Um processamento que dependia de várias planilhas abertas e de passos manuais virou um executável de um clique, que leva poucos minutos.

<!-- Adicione aqui um print da tela: ![Tela](docs/tela.png) -->

## O que faz

| # | Etapa | Resultado na base |
|---|---|---|
| 1 | Importa a base de telefones | — |
| 2 | Importa a remessa do dia (base principal) | uma linha por contrato, com chave `cooperativa + conta`, faixa de atraso e flags |
| 3 | Cruza telefones e escolhe os melhores números | nome do devedor, código do cadastro, fase, melhor número, segundo melhor e melhor celular (prioridade HOT → ALTA → MÉDIA) |
| 4 | Cruza o financeiro | garantia, modalidade, total da dívida, classificação, número do caso |
| 5 | Cruza o pré-judicial | fase de cobrança e número do processo |
| 6 | Verifica promessas de pagamento | marca contratos com promessa |
| 7 | Verifica cadastros sem ação | com / sem acionamento |
| 8 | Cruza cancelados e quebrados | marca acordos cancelados ou quebrados |
| 9 | Cruza o colchão de acordos | marca acordos ativos |
| 10 | Cruza o colchão vencido | dias de atraso do acordo (fase `INA` tem prioridade) |
| 11 | Verifica agendamentos | data da pendência e operadores de origem e destino |
| 12 | Exporta o resultado | `Base_Principal_DD_MM_AAAA.xlsx` |

Detalhes que fazem diferença na rotina:

- **Busca automática dos arquivos.** Cada base fica numa pasta organizada por ano e mês. Para cada uma, o app procura o arquivo do dia pelo padrão do nome (`Financeiro_{dd}_{mm}.xlsx`, por exemplo) e, se não achar, volta um dia por vez até 10 dias, atravessando a virada do mês. Se mesmo assim não achar, registra no log e segue para a próxima etapa.
- **Tela "Verificar Arquivos"** mostra, antes de rodar, quais das 10 bases foram encontradas e de que data é cada uma.
- **Tela "Ajuda"** explica cada etapa, o padrão do nome do arquivo e onde ele é procurado. Ela é montada a partir da mesma configuração usada no processamento, então nunca fica desatualizada.
- **Nome do devedor com fallback.** Usa o nome da base de telefones; se não houver, o da própria remessa; e registra a origem de cada nome.
- **Processamento em segundo plano** com log colorido em tempo real e botão Cancelar.
- **Roda sem interface:** `python processamento.py` processa e salva; `python processamento.py --verificar` só confere as entradas. Serve para agendar no Agendador de Tarefas.

## Estrutura

```
processamento.py         regras de negócio: entradas, etapas, cruzamentos e exportação
main.py                  interface Tkinter
gerar_dados_exemplo.py   gera as 10 bases com dados fictícios
tests/                   testes automatizados (pytest)
build.bat                gera o executável no Windows
assets/                  logos opcionais do cabeçalho
```

As entradas (`ENTRADAS`) e as etapas (`ETAPAS`) são declaradas uma vez em `processamento.py`. A interface, a verificação, o diagnóstico e a ajuda usam essa mesma configuração.

## Como rodar

Requer Python 3.10 ou superior.

```bash
pip install -r requirements.txt
python gerar_dados_exemplo.py     # cria as 10 bases fictícias com a data de hoje
python main.py
```

As bases de exemplo vão para `exemplos/`, que é onde o app procura quando não há `.env`. Elas são datadas do dia em que você roda o gerador; se passarem mais de 10 dias, gere de novo.

## Configuração

Copie `.env.example` para `.env` e aponte para as pastas reais:

| Variável | Para que serve |
|---|---|
| `MAILING_PASTA_CONTROLE` | pasta com as subpastas das bases auxiliares |
| `MAILING_PASTA_REMESSA` | pasta das remessas (`ano/mês/Remessa`); o resultado vai para `ano/mês/Resultado` |
| `MAILING_PASTA_FINANCEIRO` | pasta do financeiro mensal |
| `MAILING_DIAS_BUSCA` | quantos dias voltar procurando cada arquivo (padrão: 10) |
| `MAILING_LOGO_ESQUERDA` / `MAILING_LOGO_DIREITA` | imagens do cabeçalho (padrão: `assets/logo_esquerda.png` e `assets/logo_direita.png`) |

Os códigos das cooperativas usados na chave do contrato ficam em `COOP_CODIGOS`, no topo de `processamento.py`.

## Testes

```bash
pip install pytest
pytest
```

Além das regras isoladas (chave do contrato, faixa de atraso, tipo de telefone, escolha dos melhores números, busca regressiva por data), há um teste do fluxo completo. O gerador de dados devolve um **gabarito** com os contratos que deveriam casar com cada base, e o teste confere se cada cruzamento marcou exatamente esses contratos.

## Gerar executável (Windows)

Dê duplo clique em `build.bat`. O executável sai em `dist\MailingEstrategico.exe` e não precisa de Python instalado nas outras máquinas. Coloque o `.env` ao lado dele.

## Tecnologias

Python, Tkinter, openpyxl, csv, threading, dataclasses, pytest, PyInstaller.

---

Os dados gerados por `gerar_dados_exemplo.py` são fictícios. Os nomes de cooperativas, pastas e colunas foram trocados por nomes genéricos neste repositório.
