"""Stable language-independent account IDs shared by combined source readers and verifiers."""
from collections import Counter

SHEET_IDS = {"IS": "is", "BS": "bs", "CF": "cf", "재원조달": "funding", "투자비": "capex",
             "운영수입": "revenue_detail", "운영비용": "cost_detail"}
CANONICAL_SHEETS = {value: key for key, value in SHEET_IDS.items()}
DETAIL_SHEETS = {"운영수입", "운영비용"}
LINE_IDS = {
    "매출": "revenue", "매출원가": "cogs", "매출총이익": "gross_profit", "판매관리비": "sga",
    "영업이익": "operating_income", "영업외수익": "non_operating_income",
    "영업외비용": "non_operating_expense", "이자비용": "interest_expense", "세전이익": "pretax_income",
    "법인세": "income_tax", "당기순이익": "net_income", "감가상각비": "depreciation", "EBITDA": "ebitda",
    "유동자산": "current_assets", "비유동자산": "non_current_assets", "자산총계": "total_assets",
    "유동부채": "current_liabilities", "비유동부채": "non_current_liabilities", "부채총계": "total_liabilities",
    "자본": "equity", "자본총계": "total_equity", "부채와 자본총계": "total_liabilities_and_equity",
    "기초 현금": "opening_cash", "영업현금흐름": "operating_cash_flow",
    "투자현금흐름": "investing_cash_flow", "재무현금흐름": "financing_cash_flow",
    "현금 증감 (실적은 BS 잔액 차이)": "net_cash_change", "기말 현금": "ending_cash",
    "매출채권": "receivables", "재고자산": "inventory", "매입채무": "payables",
    "운전자본 증감의 현금 효과": "working_capital_cash_effect", "비현금 비용 가산 (상각 제외)": "other_noncash_addbacks",
    "기말 미지급법인세": "tax_payable", "기말 선납·환급세액": "tax_receivable",
    "법인세 현금 납부 합계": "cash_taxes_paid", "당월 인식 법인세비용": "monthly_tax_expense",
    "기말 차입금": "ending_debt", "약정 상환 및 만기 상환": "scheduled_debt_service",
    "총 이자비용 (기초 잔액 기준)": "opening_balance_interest", "추가 인출분 잉여현금 상환": "surplus_cash_repayment",
    "추가 한도 사용 기말 잔액": "incremental_line_balance", "기존 한도 약정 사용 잔액": "existing_line_balance",
    "신규 조달 필요액 (당월 인출 가정)": "new_funding_required",
    "신규 조달 필요액 누적 잔액": "new_funding_balance",
    "DSCR (세후 영업현금 + 이자) / 원리금": "source_dscr", "DSCR": "dscr",
    "투자 지출": "capital_expenditure", "기존 자산 기말 순액": "existing_assets_net",
    "기존 자산 상각": "existing_assets_depreciation", "신규 자산 기말 순액": "new_assets_net",
    "신규 자산 상각": "new_assets_depreciation", "유형자산 기말 순액": "net_ppe",
    "② 누적 과세표준": "ytd_taxable_income", "당월 과세표준 증감": "taxable_income_change",
    "③ 법인세 산출세액": "gross_income_tax", "⑤ 법인지방소득세": "local_income_tax",
    "기말 이월결손금": "ending_tax_loss", "한도 사용액": "line_drawn", "원리금": "debt_service",
    "유동차입금": "current_debt", "비유동차입금": "non_current_debt",
}
CANONICAL_LINES = {value: key for key, value in LINE_IDS.items()}


def unique_details(items):
    """Return the displayed source names, distinguishing repeated labels in order."""
    items = list(items)
    counts = Counter(label for label, _ in items)
    taken = set(counts)
    occurrences = Counter()
    for label, row in items:
        key = label
        if counts[label] > 1:
            while key in taken:
                occurrences[label] += 1
                key = f"{label} ({occurrences[label]})"
            taken.add(key)
        yield key, row
