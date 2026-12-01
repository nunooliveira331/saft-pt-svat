# saft-pt-svat

Validador do **SAF-T (PT) 1.04_01 de contabilidade**: plano de contas, taxonomias e movimentos.
Cada regra indica a fonte oficial em que se baseia.

*Open-source validator for the Portuguese accounting SAF-T (PT) 1.04_01 file: chart of accounts,
taxonomy codes and journal entries. Every rule cites the official source it comes from.
Documentation is in Portuguese.*

## O que faz

Lê um SAF-T de contabilidade (`.xml` ou `.zip`) e grava um Excel com três folhas:

- **Resumo** — empresa, período, programa de origem, número de contas, movimentos e ocorrências;
- **Regras** — as 29 regras, a gravidade, a base de cada uma e quantas vezes ocorreu;
- **Ocorrências** — uma linha por conta ou movimento em falta, com os valores.

Cada ocorrência é classificada assim:

| Gravidade | Significado |
|---|---|
| ERRO | Contraria texto expresso da fonte. |
| ALERTA | Contraria um «saldo esperado» do ficheiro SVAT, ou é uma regra derivada. As derivadas estão assinaladas como interpretação na coluna «Base». |

## Fontes

| Código | Fonte |
|---|---|
| `[P302]` | Portaria n.º 302/2016, de 2 de dezembro (estrutura de dados 1.04_01). |
| `[SVAT]` | AT, «SVAT – Saldos e Demonstrações Financeiras por Taxonomia» (Excel). |
| `[FAQ]` | AT, Questões Frequentes > Outras Obrigações > SVAT > Questões Técnicas. |

O ficheiro Excel da AT **não é distribuído** com este repositório. Ver [dados_svat/LEIAME.md](dados_svat/LEIAME.md).

## Instalar e usar

Precisa de Python 3.10 ou superior.

```
pip install -r requirements.txt
python saft_pt_svat.py <saft.xml|.zip> <saida.xlsx> [svat.xlsx]
```

O terceiro argumento é o caminho do Excel da AT; se faltar, o programa procura-o em `dados_svat/`.

Para experimentar sem dados reais, há um ficheiro inventado em [exemplos/exemplo_sintetico.xml](exemplos/exemplo_sintetico.xml).

## Regras

| Código | Gravidade | Regra |
|---|---|---|
| E01 | ERRO | `TaxonomyReference` tem de ser S, N, M ou O |
| E02 | ERRO | Não se exportam registos das classes de contas (`AccountID` de 1 dígito) |
| E03 | ERRO | `GroupingCategory` tem de ser GR, GA, GM, AR, AA ou AM |
| E04 | ERRO | Conta de movimento (GM) sem conta agregadora |
| E05 | ERRO | `GroupingCode` aponta para conta que não existe no plano |
| E06 | ERRO | `GroupingCode` aponta para conta de movimento |
| E07 | ERRO | `GroupingCode` fora da estrutura hierárquica |
| E08 | ERRO | Conta GM sem `TaxonomyCode` |
| E09 | ERRO | `TaxonomyCode` não existe na taxonomia do referencial indicado |
| E10 | ERRO | `TaxonomyReference` = O e `TaxonomyCode` diferente de 1 |
| E11 | ERRO | Combinação taxonomia × conta SNC não admitida |
| E12 | ERRO | Lançamento em conta agregadora ou inexistente no plano |
| E13 | ERRO | Movimento sem linha a débito ou sem linha a crédito |
| E14 | ERRO | Movimento não balanceado |
| E15 | ERRO | `TransactionID` ≠ «TransactionDate JournalID DocArchivalNumber» |
| E16 | ERRO | `TransactionID` repetido, ou `DocArchivalNumber` repetido no mesmo diário |
| E17 | ERRO | `TransactionType` fora de N/R/A/J ou `Period` fora de 1 a 16 |
| E18 | ERRO | `NumberOfEntries` / `TotalDebit` / `TotalCredit` não batem com os movimentos |
| E19 | ERRO | `CustomerID` / `SupplierID` do movimento não existe na tabela respetiva |
| E20 | ERRO | Cliente / fornecedor com `AccountID` que não existe no plano |
| A01 | ALERTA | Saldo da conta contrário ao saldo esperado da taxonomia |
| A02 | ALERTA | Saldo de abertura não nulo em taxonomia de compras, gastos, rendimentos ou resultado |
| A03 | ALERTA | Taxonomia de equivalência patrimonial (216/221/226) com soma credora |
| A04 | ALERTA | Movimento de apuramento com contas fora das classes 6, 7 e 8 |
| A05 | ALERTA | Encerramento ≠ abertura + movimentos do ficheiro |
| A06 | ALERTA | Saldo da agregadora ≠ soma das contas filhas |
| A07 | ALERTA | Movimento em conta 21 sem `CustomerID`, ou em conta 22 sem `SupplierID` |
| A08 | ALERTA | Conta 21 / 22 com movimento ou saldo, sem cliente / fornecedor associado |
| A09 | ALERTA | Ficheiro sem movimentos de apuramento e com contas das classes 6/7 com saldo |

A base exata de cada regra (ponto da Portaria, nota do ficheiro SVAT ou número da questão frequente)
está no dicionário `REGRAS` de [saft_pt_svat.py](saft_pt_svat.py) e sai na folha «Regras» do Excel.

## Limites

- Só os referenciais **SNC base** e **microentidades** têm taxonomia codificada.
- As regras «após apuramento» só se aplicam se o ficheiro tiver movimentos de apuramento.
- A regra A05 só vale para um ficheiro do período inteiro.
- O resultado é controlo de qualidade. Não substitui a validação da AT nem o juízo do contabilista certificado.

## Testes

```
pip install pytest
pytest
```

Os testes usam o ficheiro inventado e uma taxonomia mínima criada na hora; não precisam do Excel da AT.

## Privacidade

Um SAF-T de contabilidade tem dados de clientes, fornecedores e movimentos. Nunca anexe ficheiros reais
a issues ou pull requests. Reproduza o problema no ficheiro de exemplo.

## Contribuir

Uma regra nova só é aceite com a fonte oficial indicada (diploma e artigo, nota do ficheiro SVAT ou
número da questão frequente da AT). Sem fonte expressa, entra como ALERTA e fica marcada como interpretação.

## Licença

[MIT](LICENSE).
