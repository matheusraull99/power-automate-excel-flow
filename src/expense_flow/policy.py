"""Regras de política de despesas — fonte única da verdade.

Estes mesmos limites e mapeamentos são replicados (manualmente) no fluxo
Power Automate (flow/FLOW.md) e no Office Script (office-script/consolidate.ts).
Mantê-los aqui, tipados e testados, garante que a lógica seja real e auditável.
"""

from __future__ import annotations

# Limite máximo aprovável por categoria (em BRL).
CATEGORY_LIMITS: dict[str, float] = {
    "Alimentação": 150.0,
    "Transporte": 200.0,
    "Hospedagem": 600.0,
    "Material de Escritório": 300.0,
    "Software": 1000.0,
    "Outros": 100.0,
}

# Categoria usada quando o fornecedor não casa com nenhuma regra conhecida.
DEFAULT_CATEGORY = "Outros"

# Campos obrigatórios em cada entrada de despesa.
REQUIRED_FIELDS: tuple[str, ...] = (
    "employee",
    "date",
    "vendor",
    "amount",
)

# Mapeamento de palavra-chave do fornecedor -> (nome normalizado, categoria).
# A chave é comparada em minúsculas contra o nome bruto do fornecedor.
VENDOR_RULES: dict[str, tuple[str, str]] = {
    "uber": ("Uber", "Transporte"),
    "99": ("99 Táxi", "Transporte"),
    "taxi": ("Táxi", "Transporte"),
    "ifood": ("iFood", "Alimentação"),
    "restaurante": ("Restaurante", "Alimentação"),
    "padaria": ("Padaria", "Alimentação"),
    "hotel": ("Hotel", "Hospedagem"),
    "airbnb": ("Airbnb", "Hospedagem"),
    "kabum": ("KaBuM", "Material de Escritório"),
    "papelaria": ("Papelaria", "Material de Escritório"),
    "microsoft": ("Microsoft", "Software"),
    "github": ("GitHub", "Software"),
    "openai": ("OpenAI", "Software"),
    "google": ("Google", "Software"),
}


def normalize_vendor(raw_vendor: str) -> tuple[str, str]:
    """Normaliza o fornecedor e infere a categoria.

    Retorna ``(fornecedor_normalizado, categoria)``. Se nenhuma regra casar,
    devolve o fornecedor com a primeira letra maiúscula e a categoria padrão.
    """
    text = (raw_vendor or "").strip()
    haystack = text.lower()
    for keyword, (clean_name, category) in VENDOR_RULES.items():
        if keyword in haystack:
            return clean_name, category
    fallback = text.title() if text else "Desconhecido"
    return fallback, DEFAULT_CATEGORY


def limit_for_category(category: str) -> float:
    """Retorna o limite da categoria (ou o limite de 'Outros' se desconhecida)."""
    return CATEGORY_LIMITS.get(category, CATEGORY_LIMITS[DEFAULT_CATEGORY])
