/**
 * Office Script — Consolidação de despesas (lado Excel).
 *
 * Chamado pela ação "Run script" do conector Excel Online (Business) dentro do
 * fluxo Power Automate. Lê a tabela de entrada "Despesas", valida cada linha
 * contra a política de limites por categoria, normaliza o fornecedor, escreve
 * o resultado na aba "Consolidado", destaca violações e devolve um resumo
 * estruturado que o fluxo usa para postar no Teams / e-mail.
 *
 * Esta lógica é idêntica (regras, limites, mapeamentos) à implementação Python
 * em src/expense_flow/ — a versão Python serve como simulador testável.
 */

// ----- Política (espelha src/expense_flow/policy.py) -----

const CATEGORY_LIMITS: { [category: string]: number } = {
  "Alimentação": 150,
  "Transporte": 200,
  "Hospedagem": 600,
  "Material de Escritório": 300,
  "Software": 1000,
  "Outros": 100,
};

const DEFAULT_CATEGORY = "Outros";

interface VendorRule {
  keyword: string;
  name: string;
  category: string;
}

const VENDOR_RULES: VendorRule[] = [
  { keyword: "uber", name: "Uber", category: "Transporte" },
  { keyword: "99", name: "99 Táxi", category: "Transporte" },
  { keyword: "taxi", name: "Táxi", category: "Transporte" },
  { keyword: "ifood", name: "iFood", category: "Alimentação" },
  { keyword: "restaurante", name: "Restaurante", category: "Alimentação" },
  { keyword: "padaria", name: "Padaria", category: "Alimentação" },
  { keyword: "hotel", name: "Hotel", category: "Hospedagem" },
  { keyword: "airbnb", name: "Airbnb", category: "Hospedagem" },
  { keyword: "kabum", name: "KaBuM", category: "Material de Escritório" },
  { keyword: "papelaria", name: "Papelaria", category: "Material de Escritório" },
  { keyword: "microsoft", name: "Microsoft", category: "Software" },
  { keyword: "github", name: "GitHub", category: "Software" },
  { keyword: "openai", name: "OpenAI", category: "Software" },
  { keyword: "google", name: "Google", category: "Software" },
];

// ----- Tipos de retorno (consumidos pelo fluxo Power Automate) -----

interface ExpenseSummary {
  total: number;
  approved: number;
  violations: number;
  invalid: number;
  totalApprovedAmount: number;
}

function normalizeVendor(rawVendor: string): { vendor: string; category: string } {
  const haystack = (rawVendor || "").trim().toLowerCase();
  for (const rule of VENDOR_RULES) {
    if (haystack.indexOf(rule.keyword) !== -1) {
      return { vendor: rule.name, category: rule.category };
    }
  }
  const fallback = rawVendor && rawVendor.trim().length > 0
    ? rawVendor.trim()
    : "Desconhecido";
  return { vendor: fallback, category: DEFAULT_CATEGORY };
}

function limitForCategory(category: string): number {
  const limit = CATEGORY_LIMITS[category];
  return limit === undefined ? CATEGORY_LIMITS[DEFAULT_CATEGORY] : limit;
}

function main(workbook: ExcelScript.Workbook): ExpenseSummary {
  const inputSheet = workbook.getWorksheet("Despesas");
  if (!inputSheet) {
    throw new Error("Planilha 'Despesas' não encontrada.");
  }

  // Lê a região usada da tabela de entrada: employee | date | vendor | amount.
  const usedRange = inputSheet.getUsedRange();
  const values = usedRange.getValues();
  const header = values[0];

  // Mapeia índices de coluna pelo cabeçalho (robusto a reordenação).
  const colEmployee = header.indexOf("employee");
  const colDate = header.indexOf("date");
  const colVendor = header.indexOf("vendor");
  const colAmount = header.indexOf("amount");

  // (Re)cria a aba consolidada.
  let consolidated = workbook.getWorksheet("Consolidado");
  if (consolidated) {
    consolidated.delete();
  }
  consolidated = workbook.addWorksheet("Consolidado");

  const outHeaders = [
    "Colaborador", "Data", "Fornecedor", "Fornecedor (original)",
    "Categoria", "Valor (R$)", "Limite (R$)", "Status", "Violação", "Motivos",
  ];
  consolidated.getRangeByIndexes(0, 0, 1, outHeaders.length).setValues([outHeaders]);

  const outputRows: (string | number)[][] = [];
  const summary: ExpenseSummary = {
    total: 0,
    approved: 0,
    violations: 0,
    invalid: 0,
    totalApprovedAmount: 0,
  };

  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const rawEmployee = String(row[colEmployee] === null ? "" : row[colEmployee]).trim();
    const rawDate = String(row[colDate] === null ? "" : row[colDate]).trim();
    const rawVendor = String(row[colVendor] === null ? "" : row[colVendor]).trim();
    const rawAmount = row[colAmount];

    const norm = normalizeVendor(rawVendor);
    const limit = limitForCategory(norm.category);

    const reasons: string[] = [];
    const amount = typeof rawAmount === "number" ? rawAmount : Number(rawAmount);
    const amountValid = !isNaN(amount) && amount > 0;

    const missingFields = rawEmployee === "" || rawDate === "" || rawVendor === "";

    let status: string;
    let violation: boolean;

    if (missingFields || !amountValid) {
      status = "Inválido";
      violation = true;
      if (missingFields) {
        reasons.push("Campos obrigatórios ausentes");
      }
      if (!amountValid) {
        reasons.push("Valor inválido ou não positivo");
      }
      summary.invalid++;
    } else if (amount > limit) {
      status = "Violação";
      violation = true;
      reasons.push(
        "Valor R$ " + amount.toFixed(2) + " excede o limite de R$ " +
        limit.toFixed(2) + " para " + norm.category
      );
      summary.violations++;
    } else {
      status = "Aprovado";
      violation = false;
      summary.approved++;
      summary.totalApprovedAmount += amount;
    }
    summary.total++;

    outputRows.push([
      rawEmployee,
      rawDate,
      norm.vendor,
      rawVendor,
      norm.category,
      amountValid ? Number(amount.toFixed(2)) : 0,
      limit,
      status,
      violation ? "Sim" : "Não",
      reasons.join("; "),
    ]);
  }

  if (outputRows.length > 0) {
    const target = consolidated.getRangeByIndexes(1, 0, outputRows.length, outHeaders.length);
    target.setValues(outputRows);

    // Destaca linhas em violação (coluna "Violação" == índice 8).
    for (let i = 0; i < outputRows.length; i++) {
      if (outputRows[i][8] === "Sim") {
        const rowRange = consolidated.getRangeByIndexes(i + 1, 0, 1, outHeaders.length);
        rowRange.getFormat().getFill().setColor("#F8CBAD");
      }
    }
  }

  // Formata o cabeçalho.
  const headerRange = consolidated.getRangeByIndexes(0, 0, 1, outHeaders.length);
  headerRange.getFormat().getFill().setColor("#1F4E78");
  headerRange.getFormat().getFont().setColor("#FFFFFF");
  headerRange.getFormat().getFont().setBold(true);
  consolidated.getUsedRange().getFormat().autofitColumns();

  // O resumo retornado vira a saída da ação "Run script" e alimenta a
  // mensagem do Teams / e-mail no restante do fluxo.
  summary.totalApprovedAmount = Number(summary.totalApprovedAmount.toFixed(2));
  return summary;
}
