"""A jurisdiction-neutral current tax schedule in the workbook's display currency."""
import math
import warnings

from tax_policy import fiscal_period, shift_month


# Existing assembly replaces the temporary KR_Tax_ tokens with direct cell references.
# Stable FlatTax_* names are also published for verification across workbook languages.
INPUTS = {
    "fy_start_month": ("FiscalStartMonth", "Fiscal year start month", "사업연도 개시 월"),
    "rate": ("Rate", "Flat income tax rate", "단일 법인세율"),
    "loss_carryforward": ("OpeningNOL", "Opening tax loss carryforward", "기초 이월결손금"),
    "loss_limit_override": ("LossLimit", "Annual loss deduction limit", "연간 결손금 공제 한도율"),
    "payment_lag_months": ("PaymentLag", "Months from year-end to settlement", "사업연도 말부터 확정 납부까지 개월 수"),
    "quarterly_prepayment_rate": ("AdvanceRate", "Quarterly prepayment rate", "분기 예납 비율"),
    "opening_payable": ("OpeningPayable", "Opening income tax payable", "마감 미지급법인세"),
    "opening_prepaid": ("OpeningPrepaid", "Opening prepaid income tax", "마감 선납법인세"),
    "paid_to_date": ("PaidToDate", "Current fiscal year tax paid through cutoff", "마감일까지 당해 사업연도 기납부세액"),
}
FLAT_FIELDS = {"regime", "rate", "fy_start_month", "loss_carryforward", "loss_limit_override",
               "payment_lag_months", "quarterly_prepayment_rate", "opening", "paid_to_date", "basis"}


def normalize_flat_tax(spec, raw_tax):
    tax = spec["tax"]
    if raw_tax is not None:
        unsupported = sorted(set(raw_tax).difference(FLAT_FIELDS))
        if unsupported:
            raise ValueError(f"tax.regime flat: unsupported fields: {', '.join(unsupported)}.")
    ratio = tax.get("rate")
    if (not isinstance(ratio, (int, float)) or isinstance(ratio, bool)
            or not math.isfinite(ratio) or not 0 <= ratio <= 1):
        raise ValueError("tax.rate: enter a flat income tax rate between 0 and 1.")
    for group, allowed in (("opening", {"national_payable", "national_prepaid"}), ("paid_to_date", {"national"})):
        if set(tax.get(group, {})).difference(allowed):
            raise ValueError(f"tax.{group}: the flat regime uses one tax authority; use {', '.join(sorted(allowed))}.")
    for key in list(tax):
        if key not in FLAT_FIELDS:
            del tax[key]
    tax["regime"] = "flat"
    for key, default in (("loss_carryforward", 0), ("loss_limit_override", 1), ("payment_lag_months", 3),
                         ("quarterly_prepayment_rate", 0), ("fy_start_month", 1), ("opening", {}),
                         ("paid_to_date", {})):
        tax.setdefault(key, default)
    start, _ = fiscal_period(tax, shift_month(spec["last_actual"], 1))
    if spec["first_month"] > start:
        warnings.warn(f"tax: actual income from {start} to the first supplied month is missing. "
                      "Provide the full first projected fiscal year for accurate cumulative tax.", stacklevel=2)
    return tax


def initialize_flat_refs(m):
    m.tax_refs = {key: "KR_Tax_Flat_" + suffix for key, (suffix, _, _) in INPUTS.items()}


def flat_inputs(m, row):
    from assumption_layout import ASSUMPTIONS, DISPLAY_UNIT, MONEY, RATE, _tax_item
    tax = m.spec["tax"]
    values = {**tax, "opening_payable": tax["opening"].get("national_payable"),
              "opening_prepaid": tax["opening"].get("national_prepaid"),
              "paid_to_date": tax["paid_to_date"].get("national")}
    money_fields = {"loss_carryforward", "opening_payable", "opening_prepaid", "paid_to_date"}
    int_fields = ("fy_start_month", "payment_lag_months")
    en = m.spec.get("language") == "en"
    for key, (suffix, eng, kor) in INPUTS.items():
        value = values[key]
        if key in money_fields:
            value = None if value is None else value / m.spec["unit"]
            unit, fmt = DISPLAY_UNIT, MONEY
        elif key in int_fields:
            unit, fmt = ("months" if en else "개월"), "0"
        else:
            unit, fmt = "%", RATE
        m.named("FlatTax_" + suffix, ASSUMPTIONS, f"$G${row}")
        if key == "rate":
            m.named("Tax_Regime_Flat", ASSUMPTIONS, f"$G${row}")
        row = _tax_item(m, row, key, eng if en else kor, value, unit, tax.get("basis", ""), fmt)
    r = m.tax_refs
    tests = [f"AND(ISNUMBER({r[k]}),{r[k]}>=0,{r[k]}<=1)" for k in
             ("rate", "loss_limit_override", "quarterly_prepayment_rate")]
    tests += [f"AND(ISNUMBER({r[k]}),{r[k]}=INT({r[k]}),{r[k]}>=1,{r[k]}<=12)"
              for k in int_fields]
    tests.append(f"AND(ISNUMBER({r['loss_carryforward']}),{r['loss_carryforward']}>=0)")
    tests += [f"OR(ISBLANK({r[k]}),AND(ISNUMBER({r[k]}),{r[k]}>=0))"
              for k in ("opening_payable", "opening_prepaid", "paid_to_date")]
    m.add_check("Flat tax assumptions" if en else "단일세율 세금 입력 확인",
                '=IFERROR(IF(AND(' + ','.join(tests) + '),"OK","NO"),"NO")')
    return row


def build_flat_tax(m, row, forecast, check, isr, base):
    ref = m.tax_refs
    sh = "IS"
    en = m.spec.get("language") == "en"
    def title(english, korean):
        return english if en else korean

    # Use stable rows for the standard IS, CF, balance sheet and dashboard entry points.
    labels = [
        ("fy_start", "Fiscal year start", "사업연도 개시월"),
        ("fy_month", "Fiscal month", "사업연도 경과 월수"),
        ("pretax_ytd", "Year-to-date pretax income", "사업연도 누적 세전이익"),
        ("recognized_ytd", "Year-to-date booked income tax", "사업연도 누적 인식 법인세"),
        ("nol_fy_open", "Loss carryforward at fiscal year start", "사업연도 기초 이월결손금"),
        ("nol_deduct_ytd", "Year-to-date tax loss deduction", "누적 이월결손금 공제"),
        ("nol_generated", "Tax loss generated at year-end", "사업연도 말 발생 결손금"),
        ("nol_close", "Closing tax loss carryforward", "기말 이월결손금"),
        ("tax_base", "Year-to-date taxable income", "누적 과세표준"),
        ("tax_base_change", "Monthly change in taxable income", "당월 과세표준 증감"),
        ("tax_ytd", "Year-to-date income tax", "누적 당기법인세 부담액"),
    ]
    r = m.tax_rows = {key:base+i for i,(key,_,_) in enumerate(labels)}
    name = {k:title(e,ko) for k,e,ko in labels}
    def put(key, fn, annual="last"):
        row(sh, r[key], name[key], fn, annual)

    def same(c,p):
        return f"{c}{r['fy_start']}={p}{r['fy_start']}"
    def carry(i,c,p,key):
        return f"IF({same(c,p)},{p}{r[key]},0)" if i else "0"

    cutoff, first, last = m.col(m.last), m.col(m.last+1), m.last
    put("fy_start", lambda i,t,c,p:
        f"DATE(YEAR({c}$5)-(MONTH({c}$5)<{ref['fy_start_month']}),{ref['fy_start_month']},1)")
    m.format_row(sh,r["fy_start"],"yyyy-mm")
    put("fy_month", lambda i,t,c,p:f"MOD(MONTH({c}$5)-{ref['fy_start_month']},12)+1")
    put("pretax_ytd", lambda i,t,c,p:f"{carry(i,c,p,'pretax_ytd')}+{c}{isr['pretax']}")
    # The opening loss belongs to the first forecast FY, including its historical months in a mixed FY.
    def opening_loss(i,t,c,p):
        fy, first_fy = f"{c}{r['fy_start']}", f"${first}${r['fy_start']}"
        prior = f"IF({same(c,p)},{p}{r['nol_fy_open']},{p}{r['nol_close']})" if i else "0"
        return f"IF({fy}<{first_fy},0,IF({fy}={first_fy},{ref['loss_carryforward']},{prior}))"
    put("nol_fy_open", opening_loss)
    put("nol_deduct_ytd", lambda i,t,c,p:
        f"MIN({c}{r['nol_fy_open']},MAX(0,{c}{r['pretax_ytd']})*{ref['loss_limit_override']})")
    put("nol_generated", lambda i,t,c,p: f"IF({c}{r['fy_month']}=12,MAX(0,-{c}{r['pretax_ytd']}),0)"
        if i > last else "0", "sum")
    # The opening loss is dated at the first forecast fiscal year. Older return balances
    # cannot be reconstructed from it; the dashboard reports those historical years as unavailable.
    def from_first_fy(column, expression):
        return f'IF({column}{r["fy_start"]}>=${first}${r["fy_start"]},{expression},"")'
    put("nol_close", lambda i,t,c,p: from_first_fy(c,
        f"{c}{r['nol_fy_open']}-{c}{r['nol_deduct_ytd']}+{c}{r['nol_generated']}"))
    put("tax_base", lambda i,t,c,p: from_first_fy(c,
        f"MAX(0,{c}{r['pretax_ytd']}-{c}{r['nol_deduct_ytd']})"))
    put("tax_base_change", lambda i,t,c,p: from_first_fy(c,
        f"{c}{r['tax_base']}-{carry(i,c,p,'tax_base')}"), "sum")
    put("tax_ytd", lambda i,t,c,p: from_first_fy(c, f"{c}{r['tax_base']}*{ref['rate']}"))
    row(sh,isr["tax"],"법인세",lambda i,t,c,p: f"'실적_IS'!{c}13" if i<=last else
        f"{c}{r['tax_ytd']}-{carry(i,c,p,'recognized_ytd')}")
    put("recognized_ytd", lambda i,t,c,p:f"{carry(i,c,p,'recognized_ytd')}+{c}{isr['tax']}")
    m.total(sh,r["tax_base"])
    m.total(sh,r["tax_ytd"])

    # Identify historical remittances and the remaining opening return independently.
    cash = "CF"
    m.section(cash,30,title("Income tax payments and balances","법인세 납부와 미지급·선납 잔액"))
    def at_cut(rr,en_label,ko_label,formula):
        row(cash,rr,title(en_label,ko_label),lambda i,t,c,p:formula if i==last else None,"last")
    cut_booked = f"'IS'!${cutoff}${r['recognized_ytd']}"
    cut_month = f"'IS'!${cutoff}${r['fy_month']}"
    cut_start = f"'IS'!${cutoff}${r['fy_start']}"
    paid = ref["paid_to_date"]
    estimated_net = f"({cut_booked}-N({paid}))"
    def opening(key, actual_row, sign):
        fallback = (f"('실적_BS'!{cutoff}{actual_row}+'실적_BS'!{cutoff}{22 if actual_row==20 else 24})"
                    if m.bs else f"MAX(0,{sign}{estimated_net})")
        return f"IF(ISNUMBER({ref[key]}),{ref[key]},{fallback})"
    at_cut(40,"Opening income tax payable","마감 미지급법인세",opening("opening_payable",20,""))
    at_cut(42,"Opening prepaid income tax","마감 선납법인세",opening("opening_prepaid",23,"-"))
    opening_net = f"(${cutoff}$40-${cutoff}$42)"
    at_cut(41,"Fiscal year tax paid through cutoff","마감 사업연도 기납부세액",
           f"IF({cut_month}=12,0,IF(ISNUMBER({paid}),{paid},MAX(0,{cut_booked}-{opening_net})))")
    at_cut(43,"Net balance from a completed fiscal year","종료 사업연도 순미지급액",
           f"IF({cut_month}=12,{opening_net},{opening_net}-({cut_booked}-${cutoff}$41))")
    previous_close = f"IF({cut_month}=12,${cutoff}$5,EDATE({cut_start},-1))"
    at_cut(44,"Settlement month for opening return","마감 확정 잔액 정산 월",
           f"MAX(EDATE(${cutoff}$5,1),EDATE({previous_close},{ref['payment_lag_months']}))")
    m.format_row(cash,44,"yyyy-mm")
    forecast(cash,45,title("Prepayments brought forward this fiscal year","당해 사업연도 전월까지 예납"),
             lambda i,t,c,p:f"IF('IS'!{c}{r['fy_start']}='IS'!{p}{r['fy_start']},{p}47,0)")
    forecast(cash,46,title("Quarterly tax prepayment","분기 법인세 예납"),
             lambda i,t,c,p:f"IF(MOD('IS'!{c}{r['fy_month']},3)=0,MAX(0,'IS'!{c}{r['tax_ytd']}*{ref['quarterly_prepayment_rate']}-{c}45),0)")
    row(cash,47,title("Tax prepayments this fiscal year","당해 사업연도 누적 예납"),
        lambda i,t,c,p:f"{c}41" if i==last else (f"{c}45+{c}46" if i>last else None),"last")
    forecast(cash,48,title("Net tax due at fiscal year-end","사업연도 말 확정 순납부세액"),
             lambda i,t,c,p:f"IF('IS'!{c}{r['fy_month']}=12,'IS'!{c}{r['tax_ytd']}-{c}47,0)")
    forecast(cash,49,title("Final tax payment / (refund)","확정 법인세 납부·환급"),
             lambda i,t,c,p:f"SUMIF($J$5:{p}$5,EDATE({c}$5,-{ref['payment_lag_months']}),$J48:{p}48)+IF({c}$5=${cutoff}$44,${cutoff}$43,0)")
    forecast(cash,33,"법인세 현금 납부 합계",lambda i,t,c,p:f"{c}46+{c}49")
    forecast(cash,34,"당월 인식 법인세비용",lambda i,t,c,p:f"'IS'!{c}{isr['tax']}")
    def net(c,p):
        return f"({p}31-{p}32+{c}34-{c}33)"
    row(cash,31,"기말 미지급법인세",lambda i,t,c,p:f"{c}40" if i==last else
        (f"MAX(0,{net(c,p)})" if i>last else None),"last")
    row(cash,32,"기말 선납·환급세액",lambda i,t,c,p:f"{c}42" if i==last else
        (f"MAX(0,-{net(c,p)})" if i>last else None),"last")
    for rr in (31,32,33,34):
        m.total(cash,rr)

    def income(c,k):
        return f"'IS'!{c}{r[k]}"
    check(136,title("Flat tax recalculation","단일세율 법인세 재계산"),lambda i,t,c,p:
          f"ABS({income(c,'tax_ytd')}-MAX(0,{income(c,'pretax_ytd')}-MIN({income(c,'nol_fy_open')},MAX(0,{income(c,'pretax_ytd')})*{ref['loss_limit_override']}))*{ref['rate']})" if i>last else None)
    check(137,title("Fiscal year income tax accrual","사업연도 법인세 누적인식 대사"),lambda i,t,c,p:
          f'ABS(SUMIF(\'IS\'!$J$5:{c}$5,">="&{income(c,"fy_start")},\'IS\'!$J{isr["tax"]}:{c}{isr["tax"]})-{income(c,"tax_ytd")})' if i>last else None)
    check(138,title("Tax loss roll-forward","이월결손금 증감 대사"),lambda i,t,c,p:
          f"ABS({income(c,'nol_close')}+{income(c,'nol_deduct_ytd')}-{income(c,'nol_generated')}-{income(c,'nol_fy_open')})" if i>last else None)
    check(140,title("Income tax cash and balances","법인세 납부와 잔액 대사"),lambda i,t,c,p:
          f"ABS('CF'!{p}31-'CF'!{p}32+'IS'!{c}{isr['tax']}-'CF'!{c}33-'CF'!{c}31+'CF'!{c}32)" if i>last else None)
    end = m.col(len(m.months)-1)
    for key, sheet, rr in (
        ("Dates",sh,5),("Pretax",sh,isr["pretax"]),("Expense",sh,isr["tax"]),
        ("Base",sh,r["tax_base"]),("YTD",sh,r["tax_ytd"]),("NOLUsed",sh,r["nol_deduct_ytd"]),
        ("NOLClose",sh,r["nol_close"]),("Advance",cash,46),("Settlement",cash,49),
        ("Cash",cash,33),("Payable",cash,31),("Prepaid",cash,32)):
        m.named("FlatTax_" + key,sheet,f"$J${rr}:${end}${rr}")
