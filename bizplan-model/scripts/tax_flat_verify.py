"""Independent flat-tax roll-forward using the model's booked pretax income and assumptions."""
from datetime import date, datetime, timedelta
from math import isfinite


def month_number(value):
    if isinstance(value, (float, int)):  # Excel month-start serial date
        value = datetime(1899, 12, 30) + timedelta(days=value)
    if isinstance(value, date):
        return value.year * 12 + value.month - 1
    y, m = map(int, str(value)[:7].split("-"))
    return y * 12 + m - 1


def named_vector(book, name):
    if hasattr(book, "defined_names"):  # saved workbook, data_only=True
        sheet, ref = next(book.defined_names[name].destinations)
        value = book[sheet][ref]
        if hasattr(value, "value"):
            return [value.value]
        return [x.value for row in value for x in row]
    result = book.Names(name).RefersToRange.Value2  # live Excel
    if isinstance(result, tuple):
        return list(result[0])
    return [result]


def expected_tax(months, cutoff, pretax, historical_tax, fy_start_month, rate, opening_loss,
                 loss_limit, advance_rate, payment_lag, payable, prepaid, paid_to_date):
    """Accumulate tax separately by fiscal year. Schedule cash events by their absolute due month."""
    def fiscal_start(m):
        return m - ((m % 12 + 1 - fy_start_month) % 12)
    cutoff_idx = months.index(cutoff)
    first = cutoff + 1
    first_fy = fiscal_start(first)
    cut_fy = fiscal_start(cutoff)
    cut_booked = sum(historical_tax[i] for i, m in enumerate(months[:cutoff_idx+1]) if m >= cut_fy)
    opening_net = payable - prepaid
    is_close = first_fy != cut_fy
    first_advances = (0 if is_close else paid_to_date if paid_to_date is not None
                      else max(0, cut_booked - opening_net))
    prior_due = opening_net if is_close else opening_net - (cut_booked - first_advances)
    last_close = cutoff if is_close else cut_fy - 1
    due = {max(first, last_close + payment_lag): prior_due}
    net = opening_net
    carry = opening_loss
    results = {}
    for year_open in sorted({fiscal_start(m) for m in months[cutoff_idx+1:]}):
        period = [(i,m) for i,m in enumerate(months) if fiscal_start(m)==year_open]
        year_income = 0
        recognized = 0
        advances = first_advances if year_open == first_fy else 0
        for i, m in period:
            year_income += pretax[i]
            if m<=cutoff:
                recognized += historical_tax[i]
                continue
            # Offset only annual income permitted by the elected limit; unused losses carry.
            deduction = min(carry, max(0, year_income) * loss_limit)
            base = max(0, year_income - deduction)
            burden = base * rate
            monthly_tax = burden - recognized
            recognized = burden
            elapsed = m - year_open + 1
            adv = max(0, burden * advance_rate - advances) if elapsed % 3 == 0 else 0
            advances += adv
            if elapsed == 12:
                due[m + payment_lag] = due.get(m + payment_lag, 0) + burden - advances
            settlement = due.pop(m, 0)
            cash = adv + settlement
            net += monthly_tax - cash
            closing_loss = carry - deduction + (max(0, -year_income) if elapsed==12 else 0)
            results[m] = {"Base":base, "YTD":burden, "Expense":monthly_tax, "NOLUsed":deduction,
                          "NOLClose":closing_loss, "Advance":adv, "Settlement":settlement,
                          "Cash":cash, "Payable":max(0,net), "Prepaid":max(0,-net)}
            if elapsed == 12:
                carry = closing_loss
    return results


def verify_flat_workbook(book, meta):
    """Return failures and displayable notes for the reporting language."""
    info = meta.get("info", {})
    english = info.get("language", "ko") == "en"
    def vec(k):
        return named_vector(book, "FlatTax_" + k)
    def scalar(k):
        return vec(k)[0]
    try:
        periods = list(map(month_number,vec("Dates")))
        cutoff = month_number(info.get("last_actual") or named_vector(book,"LastActual")[0])
        idx = periods.index(cutoff)
        actual = vec("Expense")
        for k in ("Payable", "Prepaid"):
            explicit = scalar("Opening"+k)
            if explicit is not None and abs(vec(k)[idx]-explicit)>1e-8:
                return [f"FlatTax_{k}: cutoff balance differs from the input."], []
        expected = expected_tax(periods,cutoff,vec("Pretax"),actual,int(scalar("FiscalStartMonth")),
                                scalar("Rate"),scalar("OpeningNOL"),scalar("LossLimit"),
                                scalar("AdvanceRate"),int(scalar("PaymentLag")),vec("Payable")[idx],
                                vec("Prepaid")[idx],scalar("PaidToDate"))
        failures = []
        count = 0
        differences = 0
        limit = max(1e-8, 0.005 / named_vector(book, "Unit")[0])
        for k in next(iter(expected.values())):
            values = vec(k)
            for i,m in enumerate(periods):
                if m not in expected:
                    continue
                count += 1
                want,got = expected[m][k],values[i]
                if not isinstance(got,(float,int)) or not isfinite(got) or abs(want-got)>limit:
                    differences += 1
                    if len(failures) < 12:
                        year, index = divmod(m, 12)
                        failures.append(f"FlatTax_{k} {year:04d}-{index+1:02d}: {got} (expected {want:,.8f}).")
        if english:
            note = f"- Flat tax rate {scalar('Rate'):.2%}. Recalculated {count} monthly tax and cash balances with {differences} differences."
        else:
            note = f"- 단일 법인세율 {scalar('Rate'):.2%}. 월별 세액·결손금·납부 및 잔액 {count}건 독립 대사, 차이 {differences}건."
        return failures, [note]
    except (KeyError, IndexError, TypeError, ValueError, AttributeError) as error:
        return [f"Flat tax verification could not read the required monthly rows or numeric assumptions: {error}"], []
