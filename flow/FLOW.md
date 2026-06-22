# Fluxo Power Automate — Intake de Despesas/Reembolsos

Especificação passo a passo do fluxo de nuvem (cloud flow) que processa novos
lançamentos de despesa. Cada ação abaixo corresponde a uma ação real do
Power Automate, com as expressões exatas (`@{...}`) e condições usadas.

> Este documento é a fonte legível do fluxo. O arquivo `definition.json` é a
> definição exportada (estilo Logic Apps/Power Automate) equivalente.

---

## Visão geral

- **Conectores:** Excel Online (Business), Office Scripts, Microsoft Teams,
  Office 365 Outlook.
- **Gatilho:** `When a row is added` (tabela `TabelaDespesas` em `Despesas.xlsx`
  no SharePoint/OneDrive). Alternativa equivalente: trigger de Lista do
  SharePoint `When an item is created`.
- **Padrão:** o fluxo valida e normaliza por linha; a consolidação pesada
  (gravar na aba, destacar violações) é delegada ao **Office Script**
  `consolidate.ts` via ação `Run script`, que devolve um resumo agregado.

---

## Variáveis e parâmetros

| Nome | Tipo | Conteúdo |
| --- | --- | --- |
| `LimitesPorCategoria` | Object | Limites por categoria (mesmos do `policy.py`) |
| `Resumo` | Object | Recebe a saída do Office Script |

Inicialização (`Initialize variable` → `LimitesPorCategoria`):

```json
{
  "Alimentação": 150,
  "Transporte": 200,
  "Hospedagem": 600,
  "Material de Escritório": 300,
  "Software": 1000,
  "Outros": 100
}
```

---

## Passo a passo

### 1. Trigger — `When a row is added (V2)` (Excel Online Business)

- **Location:** OneDrive for Business
- **Document Library:** OneDrive
- **File:** `/Despesas/Despesas.xlsx`
- **Table:** `TabelaDespesas`

Saídas relevantes do trigger: `employee`, `date`, `vendor`, `amount`.

### 2. `Compose` — Normalizar fornecedor (NomeFornecedor)

Categoriza pelo conteúdo do nome do fornecedor (espelha `normalize_vendor`).
Expressão (encadeamento de `if`/`contains`, em minúsculas):

```text
@{
  if(contains(toLower(triggerOutputs()?['body/vendor']), 'uber'), 'Uber',
  if(contains(toLower(triggerOutputs()?['body/vendor']), 'ifood'), 'iFood',
  if(contains(toLower(triggerOutputs()?['body/vendor']), 'hotel'), 'Hotel',
  if(contains(toLower(triggerOutputs()?['body/vendor']), 'airbnb'), 'Airbnb',
  if(contains(toLower(triggerOutputs()?['body/vendor']), 'kabum'), 'KaBuM',
  if(contains(toLower(triggerOutputs()?['body/vendor']), 'microsoft'), 'Microsoft',
  if(contains(toLower(triggerOutputs()?['body/vendor']), 'github'), 'GitHub',
  triggerOutputs()?['body/vendor'])))))))
}
```

### 3. `Compose` — Inferir categoria (Categoria)

```text
@{
  if(contains(toLower(triggerOutputs()?['body/vendor']), 'uber'), 'Transporte',
  if(contains(toLower(triggerOutputs()?['body/vendor']), 'ifood'), 'Alimentação',
  if(contains(toLower(triggerOutputs()?['body/vendor']), 'hotel'), 'Hospedagem',
  if(contains(toLower(triggerOutputs()?['body/vendor']), 'microsoft'), 'Software',
  if(contains(toLower(triggerOutputs()?['body/vendor']), 'kabum'), 'Material de Escritório',
  'Outros')))))
}
```

### 4. `Compose` — Limite da categoria (LimiteCategoria)

Busca o limite no objeto `LimitesPorCategoria` usando a categoria inferida:

```text
@{
  coalesce(
    variables('LimitesPorCategoria')?[outputs('Inferir_categoria')],
    variables('LimitesPorCategoria')?['Outros']
  )
}
```

### 5. `Condition` — Linha válida?

Testa campos obrigatórios e valor numérico positivo (operador **And**):

| Esquerda | Operador | Direita |
| --- | --- | --- |
| `@empty(triggerOutputs()?['body/employee'])` | is equal to | `false` |
| `@empty(triggerOutputs()?['body/date'])` | is equal to | `false` |
| `@greater(float(coalesce(triggerOutputs()?['body/amount'],0)), 0)` | is equal to | `true` |

#### 5a. Ramo **If no** (inválido)

- `Compose` `Status` = `Inválido`
- segue para a etapa 7 com `Violação = Sim`.

#### 5b. Ramo **If yes** → `Condition` aninhada — Dentro do limite?

```text
@less(
  float(triggerOutputs()?['body/amount']),
  add(float(outputs('Limite_da_categoria')), 0.0001)
)
```

> O `+0.0001` torna o limite **inclusivo** (valor igual ao limite é aprovado),
> exatamente como `amount <= limit` no Python.

- **If yes:** `Compose` `Status` = `Aprovado`, `Violação = Não`.
- **If no:** `Compose` `Status` = `Violação`, `Violação = Sim`, com motivo:

```text
@{concat('Valor R$ ', formatNumber(float(triggerOutputs()?['body/amount']), 'F2'),
  ' excede o limite de R$ ', formatNumber(float(outputs('Limite_da_categoria')), 'F2'),
  ' para ', outputs('Inferir_categoria'))}
```

### 6. `Add a row into a table` — Relatório consolidado mensal

Conector Excel Online (Business), tabela `TabelaConsolidado` em
`Consolidado_@{formatDateTime(utcNow(),'yyyy_MM')}.xlsx`.

Mapeamento de colunas:

| Coluna | Valor |
| --- | --- |
| Colaborador | `@{triggerOutputs()?['body/employee']}` |
| Data | `@{triggerOutputs()?['body/date']}` |
| Fornecedor | `@{outputs('Normalizar_fornecedor')}` |
| Categoria | `@{outputs('Inferir_categoria')}` |
| Valor (R$) | `@{float(triggerOutputs()?['body/amount'])}` |
| Limite (R$) | `@{outputs('Limite_da_categoria')}` |
| Status | `@{outputs('Status')}` |
| Violação | `@{outputs('Violacao')}` |

### 7. `Run script` (Office Scripts) — `consolidate.ts`

Executa o script no workbook consolidado para reaplicar formatação,
destacar as linhas em violação e devolver o **resumo agregado**. A saída
(`ExpenseSummary`) é capturada em `Resumo` via `Set variable`.

### 8. `Condition` — Houve violação nesta linha?

```text
@equals(outputs('Violacao'), 'Sim')
```

- **If yes:** `Post message in a chat or channel` (Teams) no canal
  *Financeiro — Aprovações*, e e-mail ao gestor via `Send an email (V2)`.

### 9. `Post message in a chat or channel` (Teams) — Resumo do processamento

Mensagem (adaptive/HTML), montada com a saída do script:

```text
@{concat(
  'Despesa processada — ', triggerOutputs()?['body/employee'],
  ' | ', outputs('Inferir_categoria'),
  ' | R$ ', formatNumber(float(triggerOutputs()?['body/amount']), 'F2'),
  ' | Status: ', outputs('Status'),
  ' | Acumulado aprovado no mês: R$ ',
  formatNumber(float(variables('Resumo')?['totalApprovedAmount']), 'F2')
)}
```

---

## Mapeamento com as outras peças

| Conceito | Power Automate (`FLOW.md` / `definition.json`) | Office Script (`consolidate.ts`) | Python (`src/expense_flow`) |
| --- | --- | --- | --- |
| Limites por categoria | `LimitesPorCategoria` (variável) | `CATEGORY_LIMITS` | `policy.CATEGORY_LIMITS` |
| Normalização fornecedor | `Compose` com `if/contains` | `VENDOR_RULES` / `normalizeVendor` | `policy.normalize_vendor` |
| Validação de linha | `Condition` (campos + valor) | bloco `if` em `main()` | `validation.process_entry` |
| Limite inclusivo | `add(limite, 0.0001)` | `amount > limit` | `amount > limit` |
| Consolidação | `Add a row into a table` | escrita na aba `Consolidado` | `consolidate.write_report` |
| Destaque de violação | `Run script` (Office Script) | `setColor('#F8CBAD')` | `PatternFill` openpyxl |
| Resumo/notificação | `Post message` (Teams) + e-mail | `return ExpenseSummary` | `consolidate.build_summary` |

---

## Como implantar no Power Automate

1. **make.powerautomate.com** → *Create* → *Automated cloud flow*.
2. Escolha o gatilho *When a row is added (V2)* e aponte para a tabela
   `TabelaDespesas`.
3. Recrie as ações conforme este documento (ou importe `definition.json` como
   referência das expressões/estrutura).
4. Em *Office Scripts*, cole `office-script/consolidate.ts` no workbook
   consolidado e referencie-o na ação *Run script*.
5. Configure as conexões (Excel, Teams, Outlook) e ajuste limites em
   `LimitesPorCategoria` conforme a política da empresa.
6. *Test* → *Manually* → adicione uma linha na tabela e acompanhe a execução.
