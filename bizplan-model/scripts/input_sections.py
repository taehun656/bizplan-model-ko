"""Public English section codes mapped to the model's existing ledger keys."""

SECTION_CODES = {
    "revenue": "매출", "cogs": "매출원가", "sga": "판관비",
    "non_operating_income": "영업외수익", "non_operating_expense": "영업외비용",
    "income_tax": "법인세", "current_assets": "유동자산", "noncurrent_assets": "비유동자산",
    "current_liabilities": "유동부채", "noncurrent_liabilities": "비유동부채", "equity": "자본",
}
SECTION_LABELS = {
    "매출": "Revenue", "매출원가": "Cost of goods sold", "판관비": "SG&A",
    "영업외수익": "Non-operating income", "영업외비용": "Non-operating expense",
    "법인세": "Income tax", "유동자산": "Current assets", "비유동자산": "Noncurrent assets",
    "유동부채": "Current liabilities", "비유동부채": "Noncurrent liabilities", "자본": "Equity",
}


def canonical_section(value):
    code = value.strip().replace("non_current_", "noncurrent_")
    return SECTION_CODES.get(code, code)


def canonical_spec_sections(spec):
    """Normalize machine classifications only. User-supplied names remain intact."""
    for line in spec.get("cost_lines", []):
        if "section" in line:
            line["section"] = canonical_section(line["section"])
    for item in spec.get("other_items", []):
        if "bs_section" in item:
            item["bs_section"] = canonical_section(item["bs_section"])
