"""Built-in captions for the interactive English model map and its controls."""

ENGLISH = {
    "입력": "Inputs", "가정과 실적 원천": "Assumptions and historical data",
    "계산 ① 가정·기준": "1. Assumptions", "스위치와 월축": "Controls and timeline",
    "계산 ② 동인별 상세": "2. Drivers", "라인별 계산": "Line-level calculations",
    "계산 ③ 본표 집계": "3. Schedules", "수입, 비용, 투자, 조달": "Revenue, costs, capex and funding",
    "산출": "Outputs", "재무제표, 결과, 검증": "Statements, results and checks",
    "입력 시트": "Input sheet", "가정": "Assumptions", "동인별 상세": "Drivers",
    "본표 집계": "Schedules", "재무제표": "Financial statements", "결과": "Results",
    "실적·원천": "Historical data and sources", "검증": "Checks", "관리": "Administration", "시트": "Worksheet",
    "기준": "General", "자금": "Funding", "운전자본": "Working capital", "법인세": "Income tax",
    "투자·상각": "Capital expenditure and depreciation", "인건비": "Payroll",
    "매출 가정": "Revenue assumptions", "비용 가정": "Cost assumptions", "시나리오": "Scenarios",
    "사업부 계획": "Initiatives", "활동 지표": "Activity metrics", "기타 입력": "Other inputs",
    "회사별 저장값": "Source snapshots", "제거조정": "Eliminations",
    "입력 묶음": "Input group",
    "이 구역의 칸을 수식에서 직접 참조하는 시트로 이어진다.": "Arrows identify worksheets whose formulas use these inputs.",
    "단위는 전 시트 공통이다. 단위 칸은 한 칸 참조라 연결에서 빠지고, 이 묶음에 남은 연결은 검증이다.":
        "The reporting unit applies to every worksheet. Single-cell unit references are omitted. The remaining links lead to Checks.",
    "이름과 수식 방향으로 추정": "Inferred from the sheet name and formula dependencies",
}

TEMPLATE_TEXT = {
    '<html lang="ko">': '<html lang="en">',
    '"Malgun Gothic","맑은 고딕","Apple SD Gothic Neo",Dotum,sans-serif': 'Arial,Helvetica,sans-serif',
    'Consolas,"D2Coding",monospace': 'Arial,Helvetica,sans-serif',
    "표시 범위": "Trace depth", "최종 산출까지": "Through to outputs", "직접 연결만": "Direct links only",
    "선택 해제": "Clear selection", "선택한 항목": "Selected item", "값이 흘러가는 곳": "Downstream",
    "값을 받아 오는 곳": "Upstream", "점선 = 뒤 단계에서 앞 단계로 되돌아가는 참조":
        "Dashed lines show references from a later stage to an earlier one.",
    "읽을 때 알아둘 점": "How to read the map",
    "왼쪽 입력은 사용자가 바꾸는 칸이다. 누르면 그 칸을 실제로 참조하는 시트가 표시된다.":
        "Select an input on the left to see which worksheets reference its cells.",
    "최종 산출까지는 그 시트 너머의 계산까지 따라간다. 직접 연결만은 바로 다음 시트만 표시한다.":
        "Use Through to outputs to trace later calculations, or Direct links only to see the first step.",
    "월축 시트와 단위 칸만 가리키는 참조, 그리고 칸이 하나뿐인 참조는 선에서 빼 두었다.":
        "The diagram omits references to the calendar, the reporting unit and single cells.",
    "비교표에 저장된 값은 단추로 다시 계산하기 전의 숫자일 수 있다. 화면의 현재 값은 파일을 저장할 때 남아 있던 캐시다.":
        "Values reflect the last workbook save. Refresh scenarios in Excel to update the comparison table.",
    "없음": "None", "항목을 누르면 값이 흘러가는 길이 표시됩니다": "Select an input or worksheet to trace its dependencies",
    "입력을 누르면 어느 시트를 거쳐 산출에 닿는지, 계산 시트를 누르면 무엇을 받아 어디로 넘기는지 보여 줍니다.":
        "Select an input to follow its path to the outputs. Select a worksheet to see its sources and dependents.",
    "바로 넘기는 곳": "Direct dependents", "닿는 산출": "Outputs reached", "받아 오는 곳": "Sources",
}

def caption(text, language):
    return ENGLISH.get(text, text) if language == "en" else text


def translate_template(text):
    # Apply complete sentences before shorter control captions within them.
    for original in sorted(TEMPLATE_TEXT, key=len, reverse=True):
        text = text.replace(original, TEMPLATE_TEXT[original])
    return text


def english_unit(unit, currency):
    try:
        value = int(float(unit))
    except (TypeError, ValueError):
        return "Reporting unit unavailable"
    from english_locale import EnglishLocale
    return EnglishLocale({"language":"en","currency":currency,"unit":value}).unit_label
