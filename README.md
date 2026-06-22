# Power Automate + Excel Flow — Intake de Despesas

[![Power Automate](https://img.shields.io/badge/Power%20Automate-Cloud%20Flow-0066FF?logo=powerautomate&logoColor=white)](flow/FLOW.md)
[![Office Scripts](https://img.shields.io/badge/Office%20Scripts-TypeScript-217346?logo=microsoftexcel&logoColor=white)](office-script/consolidate.ts)
[![Python](https://img.shields.io/badge/Python-3.13-3776AB?logo=python&logoColor=white)](src/expense_flow)
[![Tests](https://img.shields.io/badge/tests-19%20passing-success?logo=pytest&logoColor=white)](tests)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

Automação de **intake mensal de despesas/reembolsos** que demonstra o requisito
explícito de **"UiPath OU Power Automate"** somado a **automação avançada de
Excel**. Como o Power Automate na nuvem não executa fora do tenant Microsoft,
este repositório entrega **três peças que implementam exatamente a mesma regra
de negócio**:

1. Um **fluxo Power Automate** documentado e com definição exportada.
2. Um **Office Script** (TypeScript) que faz o trabalho do lado do Excel.
3. Um **simulador Python** executável e testado — para que a lógica seja real,
   rodável e auditável aqui mesmo.

---

## O que o fluxo faz

A cada novo lançamento de despesa (linha na tabela do Excel/SharePoint), o fluxo:

1. **Valida** campos obrigatórios (`employee`, `date`, `vendor`, `amount`) e que
   o **valor seja numérico e positivo**.
2. **Normaliza o fornecedor** e **infere a categoria** (ex.: "Uber Trip" →
   `Uber` / `Transporte`).
3. **Compara o valor com o limite da categoria** (limite **inclusivo**).
4. **Consolida** a linha no relatório mensal e **destaca violações**.
5. **Sinaliza violações** e (conceitualmente) **posta um resumo no Teams/e-mail**
   do que foi processado.

---

## Diagrama do fluxo

```mermaid
flowchart TD
    A([Trigger: nova linha em Despesas.xlsx]) --> B[Compose: normalizar fornecedor]
    B --> C[Compose: inferir categoria]
    C --> D[Compose: limite da categoria]
    D --> E{Campos obrigatorios<br/>e valor &gt; 0?}
    E -- Nao --> F[Status = Invalido<br/>Violacao = Sim]
    E -- Sim --> G{Valor &lt;= limite<br/>da categoria?}
    G -- Sim --> H[Status = Aprovado]
    G -- Nao --> I[Status = Violacao<br/>+ motivo]
    F --> J[Add a row: relatorio consolidado]
    H --> J
    I --> J
    J --> K[Run script: consolidate.ts<br/>destaca violacoes + resumo]
    K --> L{Houve violacao?}
    L -- Sim --> M[Teams + e-mail ao gestor]
    L -- Nao --> N[Post message: resumo no Teams]
    M --> N
```

---

## Como as três peças se correspondem

| Conceito | Power Automate | Office Script (`consolidate.ts`) | Python (`src/expense_flow`) |
| --- | --- | --- | --- |
| Limites por categoria | variável `LimitesPorCategoria` | `CATEGORY_LIMITS` | `policy.CATEGORY_LIMITS` |
| Normalização de fornecedor | `Compose` (`if`/`contains`) | `VENDOR_RULES` / `normalizeVendor` | `policy.normalize_vendor` |
| Validação de linha | `Condition` (campos + valor) | bloco `if` em `main()` | `validation.process_entry` |
| Limite inclusivo | `add(limite, 0.0001)` | `amount > limit` | `amount > limit` |
| Consolidação | `Add a row into a table` | aba `Consolidado` | `consolidate.write_report` |
| Destaque de violação | `Run script` | `getFill().setColor('#F8CBAD')` | `PatternFill` (openpyxl) |
| Resumo / notificação | `Post message` (Teams) | `return ExpenseSummary` | `consolidate.build_summary` |

> O `policy.py` é a **fonte única da verdade** das regras; o fluxo e o Office
> Script replicam os mesmos limites e mapeamentos.

---

## Estrutura

```
power-automate-excel-flow/
├── flow/
│   ├── FLOW.md              # Especificação passo a passo (trigger, ações, expressões)
│   └── definition.json      # Definição exportada (estilo Logic Apps/Power Automate)
├── office-script/
│   └── consolidate.ts       # Office Script (ExcelScript.Workbook main())
├── src/
│   └── expense_flow/
│       ├── __init__.py
│       ├── policy.py         # Limites + normalização (fonte da verdade)
│       ├── validation.py     # Validação/classificação por linha
│       ├── generator.py      # Gerador de dados sintéticos (~15 linhas)
│       ├── consolidate.py    # Leitura + escrita do relatório (3 abas)
│       └── main.py           # CLI: python -m expense_flow.main
├── tests/                    # pytest (validação, categorização, consolidação)
├── output/                   # relatórios gerados (consolidated_<timestamp>.xlsx)
├── pyproject.toml            # ruff + pytest
├── requirements.txt
├── .gitignore
├── LICENSE                   # MIT — Matheus Raul, 2026
└── README.md
```

---

## Como rodar o simulador Python

```bash
# 1. Criar o ambiente e instalar
python -m venv .venv
./.venv/Scripts/python.exe -m pip install -r requirements.txt
./.venv/Scripts/python.exe -m pip install -e .   # torna o pacote importável

# 2. Rodar a CLI (gera dados sintéticos e produz o relatório)
./.venv/Scripts/python.exe -m expense_flow.main

# 3. Conferir a saída
#    output/consolidated_<timestamp>.xlsx  (abas: Consolidado, Violacoes, Resumo)
```

Opções:

```bash
# Usar um workbook de entrada próprio
./.venv/Scripts/python.exe -m expense_flow.main --input meus_dados.xlsx --output-dir saida
```

Qualidade:

```bash
./.venv/Scripts/python.exe -m ruff check .
./.venv/Scripts/python.exe -m pytest
```

O relatório gerado contém:

- **Consolidado** — todas as linhas processadas, com categoria, limite, status e
  violações destacadas (preenchimento laranja).
- **Violacoes** — apenas os lançamentos reprovados/ inválidos.
- **Resumo** — totais, aprovados, violações, inválidos e total aprovado por
  categoria.

---

## Como o fluxo seria implantado no Power Automate

1. **make.powerautomate.com** → *Create* → *Automated cloud flow*.
2. Gatilho *When a row is added (V2)* apontando para a tabela `TabelaDespesas`.
3. Recrie as ações conforme [`flow/FLOW.md`](flow/FLOW.md) — ou use
   [`flow/definition.json`](flow/definition.json) como referência das expressões
   e da estrutura (triggers/actions).
4. Cole [`office-script/consolidate.ts`](office-script/consolidate.ts) no workbook
   consolidado e referencie-o na ação *Run script*.
5. Configure as conexões (Excel Online, Teams, Outlook) e ajuste os limites na
   variável `LimitesPorCategoria`.
6. *Test* → *Manually* → adicione uma linha e acompanhe a execução.

---

## Roadmap

- [ ] Importar limites de política de uma lista SharePoint (em vez de variável).
- [ ] Aprovação multinível via *Start and wait for an approval* quando houver
      violação acima de um teto.
- [ ] Anexar comprovante (recibo) ao lançamento e rodar OCR (AI Builder).
- [ ] Dashboard Power BI sobre o relatório consolidado mensal.
- [ ] Empacotar o simulador Python como pacote instalável + GitHub Actions
      (ruff + pytest) no CI.

---

## Licença

[MIT](LICENSE) © 2026 Matheus Raul
