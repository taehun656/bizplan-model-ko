"""Read the individual workbook contract and capture labelled rows in every case."""
from contextlib import contextmanager
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import datetime
from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel

from build_model import com_call, method, private_excel, ref, timeline
from workbook_scan import load_meta, records, table
from combine_contract import CANONICAL_LINES, CANONICAL_SHEETS, DETAIL_SHEETS, LINE_IDS, SHEET_IDS, unique_details
from excel_retry import cleanup_excel

IS = ("매출", "매출원가", "매출총이익", "판매관리비", "영업이익", "영업외수익", "영업외비용",
      "이자비용", "세전이익", "법인세", "당기순이익", "감가상각비", "EBITDA")
BS = ("유동자산", "비유동자산", "자산총계", "유동부채", "비유동부채", "부채총계", "자본", "자본총계", "부채와 자본총계")
CF = ("기초 현금", "영업현금흐름", "투자현금흐름", "재무현금흐름", "현금 증감 (실적은 BS 잔액 차이)",
      "기말 현금", "매출채권", "재고자산", "매입채무", "운전자본 증감의 현금 효과", "비현금 비용 가산 (상각 제외)",
      "기말 미지급법인세", "기말 선납·환급세액", "법인세 현금 납부 합계", "당월 인식 법인세비용")
DEBT = "기말 차입금"
OCF = "영업현금흐름"
SERVICE = ("약정 상환 및 만기 상환", "총 이자비용 (기초 잔액 기준)", "추가 인출분 잉여현금 상환")
DRAWN = ("추가 한도 사용 기말 잔액", "기존 한도 약정 사용 잔액")
NEW = "신규 조달 필요액 (당월 인출 가정)"
NEW_BAL = "신규 조달 필요액 누적 잔액"
SOURCE_DSCR = "DSCR (세후 영업현금 + 이자) / 원리금"
FUND = (DEBT, *DRAWN, NEW, NEW_BAL, *SERVICE)
INV = ("투자 지출", "감가상각비", "기존 자산 기말 순액", "기존 자산 상각", "신규 자산 기말 순액",
       "신규 자산 상각", "유형자산 기말 순액")
TAX = ("② 누적 과세표준", "당월 과세표준 증감", "③ 법인세 산출세액", "⑤ 법인지방소득세", "기말 이월결손금")
CHECK_KEYS = (("IS", "매출"), ("IS", "영업이익"), ("IS", "당기순이익"), ("CF", "기말 현금"), ("재원조달", DEBT))


def digest(path):
    with Path(path).open("rb") as f:
        h = sha256()
        for block in iter(lambda: f.read(1024 * 1024), b""):
            h.update(block)
    return h.hexdigest()


@contextmanager
def readonly_excel():
    with TemporaryDirectory(prefix="bizplan-read-", ignore_cleanup_errors=True) as temp:
        with private_excel(temp) as app:
            for name,value in (("Visible",False),("DisplayAlerts",False),("EnableEvents",False),
                               ("ScreenUpdating",False),("AutomationSecurity",3)):
                com_call(lambda: setattr(app,name,value))
            yield app


@contextmanager
def opened(app, path):
    book = com_call(lambda: app.Workbooks.Open(str(Path(path).resolve()), UpdateLinks=0, ReadOnly=True,
                        IgnoreReadOnlyRecommended=True, AddToMru=False))
    with cleanup_excel(lambda: com_call(lambda: book.Close(SaveChanges=False))):
        # Workbooks.Open can return before Excel accepts the first range read.
        com_call(lambda: book.Worksheets.Count)
        yield book


@contextmanager
def preserved_case(app, book):
    """Restore the original selector and its calculations before closing a read-only model."""
    switch = com_call(lambda: book.Names("SN_Case").RefersToRange)
    original = com_call(lambda: switch.Value2)
    def restore():
        com_call(lambda: setattr(switch, "Value2", original))
        method(app, "Calculate")
    with cleanup_excel(restore):
        yield switch


def excel_errors(wb):
    """Ask Excel for typed error cells; ordinary amounts can equal an error code."""
    import pywintypes
    hits=[]
    for ws in wb.Worksheets:
        for kind in (-4123,2):  # formulas, constants
            try:
                cells=ws.UsedRange.SpecialCells(kind,16)
            except pywintypes.com_error as exc:
                if exc.excepinfo and exc.excepinfo[5]==-2146827284:
                    continue  # xlErrNoCellsFound
                raise
            if cells is not None: hits.append(f"{ws.Name}!{cells.Address}")
    return hits


@dataclass
class Source:
    path: Path
    meta: dict
    cases: tuple
    rows: dict
    hash: str
    values: dict = field(default_factory=dict)
    checks: dict = field(default_factory=dict)
    read_at: str = ""

    @property
    def info(self):
        return self.meta["info"]

    @property
    def language(self):
        return self.info.get("language", "ko")

    @property
    def currency(self):
        return self.info.get("currency", "KRW")

    def sheet(self, name):
        return self.meta.get("source_sheet_names", {}).get(name, name)

    @property
    def company(self):
        return self.info["company"]


def labelled(ws, title):
    # Summary labels use the indentation columns B:F. Prefer the shallowest
    # level when a revenue line has the same caption as a statement total.
    matches = [(c.column, c.row) for row in ws.iter_rows(min_col=2, max_col=6)
               for c in row if c.value == title]
    if matches:
        level = min(c for c, r in matches)
        rows = [r for c, r in matches if c == level]
        if len(rows) == 1:
            return rows[0]
    raise ValueError(f"{ws.title}에서 '{title}' 행을 하나로 식별할 수 없습니다.")


def operating_lines(ws, title):
    """Keep distinct source lines even when the spec uses the same display caption twice."""
    items=[]
    for line in ws.iter_rows(min_row=labelled(ws,title)+1,min_col=2,max_col=6):
        caption=next((cell.value for cell in line if cell.value is not None),None)
        if caption is None: break
        items.append((str(caption),line[0].row))
    yield from unique_details(items)


def source_groups(has_bs):
    groups = {"IS": IS + TAX, "CF": CF, "재원조달": FUND + (SOURCE_DSCR,), "투자비": INV}
    if has_bs:
        groups["BS"] = BS
    return groups


def add_english_statement_rows(m):
    """Write the row contract while the engine still holds canonical statement names."""
    from openpyxl.utils import get_column_letter
    from openpyxl.utils.cell import range_boundaries
    case_sheet, case_addr = m.names["SN_CaseNos"]
    first, case_row, last, _ = range_boundaries(case_addr)
    m.named("SN_CaseNames",case_sheet,f"${get_column_letter(first)}${case_row+1}:${get_column_letter(last)}${case_row+1}")
    display_tax = m.spec["tax"].get("regime", "flat")
    rows = []
    for sheet, captions in source_groups(m.bs).items():
        labels = defaultdict(list)
        for (row, col), value in m.grid[sheet].items():
            if 2 <= col <= 6 and isinstance(value, str) and value.startswith("'"):
                labels[value[1:]].append((col, row))
        for label in captions:
            matches = sorted(labels.get(label, ()))
            if sheet == "IS" and label in TAX and display_tax == "flat":
                tax_key = dict(zip(TAX, ("tax_base", "tax_base_change", "national_gross", "local_tax", "nol_close")))[label]
                row = m.tax_rows.get(tax_key)
                if row is None:
                    continue
            elif not matches or (len(matches) > 1 and matches[0][0] == matches[1][0]):
                raise ValueError(f"Source row cannot be identified: {sheet} / {LINE_IDS[label]}")
            else:
                row = matches[0][1]
            rows.append([SHEET_IDS[sheet], LINE_IDS[label], sheet, row, ""])
    for sheet, section, first in (("운영수입", "revenue_lines", 12), ("운영비용", "cost_lines", 14)):
        for i, line in enumerate(m.spec[section]):
            rows.append([SHEET_IDS[sheet], line["id"], sheet, first+i, line["label"]])
    header = ["group_id", "line_id", "sheet", "row", "user_label"]
    start = max(r for r, _ in m.grid["모델정보"]) + 3
    m.table("모델정보", start, 1, [header, *rows])
    for meta_row, (_,_,sheet,source_row,user_label) in enumerate(rows,start+1):
        # Excel updates a direct reference when a user inserts statement rows.
        m.cell("모델정보",meta_row,4,f"=ROW({ref(sheet)}!B{source_row})")
        if user_label:
            m.source_cells.add(("모델정보",meta_row,5))
    m.named("META_StatementRows", "모델정보", f"$A${start}:${get_column_letter(len(header))}${start+len(rows)}")


def read_statement_rows(wb):
    named = wb.defined_names["META_StatementRows"]
    manifest = records(table(wb, named.attr_text))
    rows, sheets, details = {}, {}, defaultdict(list)
    for item in manifest:
        group = CANONICAL_SHEETS[item["group_id"]]
        sheet = str(item["sheet"])
        if not isinstance(item["row"], (float,int)) or item["row"] != int(item["row"]):
            raise ValueError(f"Invalid or uncalculated statement row: {sheet}/{item['line_id']}")
        row = int(item["row"])
        if sheet not in wb.sheetnames or row < 1 or row > wb[sheet].max_row:
            raise ValueError(f"Invalid statement row reference: {sheet}!{row}")
        if sheets.setdefault(group, sheet) != sheet:
            raise ValueError(f"Inconsistent source sheet for {item['group_id']}")
        if group in DETAIL_SHEETS:
            details[group].append((str(item["user_label"]),row))
        else:
            key = (group,CANONICAL_LINES[item["line_id"]])
            if key in rows:
                raise ValueError(f"Duplicate statement row ID: {item['group_id']}/{item['line_id']}")
            rows[key] = row
    for group, items in details.items():
        rows.update({(group,label):row for label,row in unique_details(items)})
    return rows, sheets


def inspect_source(path):
    path = Path(path).resolve()
    fingerprint = digest(path)
    meta = load_meta(path)
    info = meta["info"]
    required = ("company", "unit", "first_month", "last_actual", "plan_end", "built_at", "version",
                "first_month_col", "last_month_col")
    if not meta["present"] or any(k not in info for k in required) or info.get("kind") == "combined":
        raise ValueError(f"{path.name}: META_Info가 있는 법인별 사업계획 모델이 필요합니다.")
    if info.get("language") == "en" and not info.get("currency"):
        raise ValueError(f"{path.name}: English source metadata must include its reporting currency.")
    wb = load_workbook(path, data_only=True)
    try:
        sens, addr = next(wb.defined_names["SN_CaseNos"].destinations)
        identifiers = wb[sens][addr]
        if "SN_CaseNames" in wb.defined_names:
            names = table(wb, wb.defined_names["SN_CaseNames"].attr_text)[0]
        elif info.get("language") == "en":
            # The case-name row follows the named case-number range in earlier
            # English workbooks built without a separate SN_CaseNames range.
            names = [wb[sens].cell(c.row+1,c.column).value for c in identifiers[0]]
        else:
            label_row = labelled(wb[sens], "케이스명")
            names = [wb[sens].cell(label_row, c.column).value for c in identifiers[0]]
        if len(names) != len(identifiers[0]):
            raise ValueError("The scenario number and name ranges must have the same width.")
        cases = tuple(zip((c.value for c in identifiers[0]), names))
        if (cases[:3] != ((1,"Base"),(2,"Up"),(3,"Down")) or
                any(n != i or not isinstance(label,str) or not label for i,(n,label) in enumerate(cases,1))):
            raise ValueError(f"{path.name}: Base, Up, Down부터 시작하는 케이스 번호·이름을 확인하세요.")
        # Resolve month positions from the actual worksheet axis; an inserted
        # worksheet row must not shift the values assigned to a financial line.
        start, end = int(info["first_month_col"]), int(info["last_month_col"])
        months = timeline(info["first_month"], info["plan_end"])
        if len(months) != end-start+1:
            raise ValueError("META_Info 월 열 수와 월 범위가 다릅니다.")
        if "META_StatementRows" in wb.defined_names:
            rows, sheet_names = read_statement_rows(wb)
            meta["source_sheet_names"] = sheet_names
            for sheet, captions in source_groups("BS" in wb.sheetnames).items():
                required = (label for label in captions if label not in TAX or info.get("tax_regime","kr") == "kr")
                absent = [LINE_IDS[k] for k in required if (sheet,k) not in rows]
                if absent:
                    raise ValueError(f"Incomplete {SHEET_IDS[sheet]} statement manifest: {', '.join(absent)}")
        else:
            if info.get("language") == "en":
                raise ValueError("English source lacks META_StatementRows. Rebuild the source workbook.")
            rows, sheet_names = {}, {}
            for sheet, captions in source_groups("BS" in wb.sheetnames).items():
                for caption in captions:
                    if sheet == "IS" and caption in TAX and info.get("tax_regime") == "flat":
                        continue
                    rows[sheet,caption] = labelled(wb[sheet], caption)
            for sheet, title in (("운영수입","매출 라인별 금액"),("운영비용","비용 라인별 금액")):
                for label,row in operating_lines(wb[sheet],title):
                    rows[sheet,label] = row
        for sheet in {sheet_names.get(s,s) for s, _ in rows}:
            axis = next((row for row in wb[sheet].iter_rows(min_col=start,max_col=end)
                         if isinstance(row[0].value,datetime)), ())
            if [c.value.strftime("%Y-%m") if isinstance(c.value,datetime) else None for c in axis] != months:
                raise ValueError(f"{sheet}: 월 축이 META_Info와 다릅니다.")
    except (KeyError, ValueError) as exc:
        raise ValueError(f"{path.name}: {exc}") from exc
    finally:
        wb.close()
    return Source(path,meta,cases,rows,fingerprint)


def align_sources(sources, mode, language=None):
    en = (language or (sources[0].language if sources else "ko")) == "en"
    if len(sources)<2 or len({s.company.casefold() for s in sources}) != len(sources):
        raise ValueError("Provide at least two distinct source companies." if en else "서로 다른 회사의 원본 모델을 2개 이상 지정하세요.")
    fields = [("표시 단위", lambda s:s.info["unit"]), ("실적 마감 월",lambda s:s.info["last_actual"]),
              ("케이스 번호·이름",lambda s:s.cases)]
    if len({src.currency for src in sources}) != 1:
        desc = ", ".join(f"{src.company} ({src.currency})" for src in sources)
        raise ValueError(("Different source currencies. Rebuild the inputs in a common reporting currency: " if en
                          else "원본 통화가 다릅니다. 같은 통화로 환산한 후 다시 빌드하세요: ") + desc)
    if en:
        fields = [("reporting unit", fields[0][1]), ("last actual month", fields[1][1]), ("scenario IDs and names", fields[2][1])]
    if mode != "intersect":
        fields.append(("month range (use --align intersect for overlap)" if en else "월 범위 (--align intersect로 교집합 선택)",lambda s:(s.info["first_month"],s.info["plan_end"])))
    errors = [label+(" mismatch | " if en else " 불일치 | ")+" / ".join(f"{s.company} {get(s)}" for s in sources)
              for label,get in fields if any(get(s)!=get(sources[0]) for s in sources[1:])]
    if errors:
        raise ValueError("\n".join(errors))
    months = timeline(max(s.info["first_month"] for s in sources), min(s.info["plan_end"] for s in sources))
    if not months or sources[0].info["last_actual"] not in months:
        raise ValueError("The common period must include the last actual month." if en else "실적 마감 월을 포함하는 공통 월 범위가 없습니다.")
    return months


def capture(app, src, months):
    start = int(src.info["first_month_col"]) + timeline(src.info["first_month"],months[0]).index(months[0])
    with opened(app,src.path) as wb:
        unit = com_call(lambda: wb.Names("Unit").RefersToRange.Value2)
        cutoff = from_excel(com_call(lambda: wb.Names("LastActual").RefersToRange.Value2)).strftime("%Y-%m")
        if unit != src.info["unit"] or cutoff != src.info["last_actual"]:
            raise ValueError(f"{src.company}: Unit/LastActual 현재값과 META_Info가 다릅니다. 원본을 재빌드하세요.")
        with preserved_case(app, wb) as switch:
            for n,_ in src.cases:
                com_call(lambda: setattr(switch,"Value2",n))
                method(app,"CalculateFull")
                values = {}
                for sheet in dict.fromkeys(sh for sh,label in src.rows):
                    by_row = [(key,r) for key,r in src.rows.items() if key[0]==sheet]
                    ws = com_call(lambda: wb.Worksheets(src.sheet(sheet)))
                    block = com_call(lambda: ws.Range(ws.Cells(1,start), ws.Cells(max(r for _,r in by_row),start+len(months)-1)).Value2)
                    for key,r in by_row:
                        series = tuple(None if v=="" else v for v in block[r-1])
                        if any(v is not None and (not isinstance(v,(int,float)) or
                               (isinstance(v,int) and (v & 0xffff0000)==0x800a0000)) for v in series):
                            raise ValueError(f"{src.company} 케이스 {n} {sheet} {key[1]}: 월별 금액 오류")
                        values[key]=series
                src.values[n]=values
                src.checks[n]={c["name"]:com_call(lambda: wb.Worksheets(c["sheet"]).Range(c["cell"]).Value2)
                               for c in src.meta["checks"]}
    src.read_at=datetime.now().isoformat(timespec="seconds")
    if digest(src.path)!=src.hash:
        raise ValueError(f"{src.path.name}: 읽는 동안 원본 파일이 변경되었습니다.")
