"""셀러라이프 키워드 엑셀을 조건.xlsx 기준으로 걸러 소싱후보 엑셀을 만든다.

사용법
  python sourcing.py run 파일.xlsx [파일2.xlsx ...] [--config 조건.xlsx] [--start 시작키워드] [--out 폴더]
  python sourcing.py alias 지표 플랫폼 "원본 열 이름" --config 조건.xlsx

결과는 JSON으로 출력한다. 종료 코드: 0 완료 / 2 사용자 확인 필요 / 1 오류
"""
import argparse
import datetime
import json
import math
import re
import sys
from pathlib import Path
from urllib.parse import quote

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

PLATFORMS = ("쿠팡", "네이버")
NUMERIC = ("검색량", "상품수", "평균가")
METRICS = ("키워드", *NUMERIC, "카테고리")
LABEL = {"상품수": "상품 수"}

# 이름이 정확히 같으면 확실한 열, WEAK 단어만 들어 있으면 사용자에게 물어볼 후보
STRONG = {
    "키워드": {"키워드", "키워드명", "연관키워드", "검색어", "keyword"},
    "검색량": {"검색량", "월검색량", "월간검색량", "총검색량", "월총검색량", "월간총검색량", "검색수", "월간검색수"},
    "상품수": {"상품수", "총상품수", "등록상품수", "전체상품수", "상품개수"},
    "평균가": {"평균가", "평균가격", "평균판매가", "평균상품가", "평균상품가격", "상품평균가"},
    "카테고리": {"카테고리", "대표카테고리", "카테고리명", "전체카테고리", "카테고리경로"},
}
WEAK = {
    "키워드": ("키워드", "검색어"),
    "검색량": ("검색량", "검색수", "조회수"),
    "상품수": ("상품수", "상품개수"),
    "평균가": ("평균가", "가격", "판매가"),
    "카테고리": ("카테고리",),
}
CONDITIONS = ("최소 검색량", "최대 상품 수", "최소 평균가", "최대 평균가", "상품수0 대체값")
# 통과 시트의 링크 열. 주소 뒤에 키워드를 붙인다.
LINKS = {
    "쿠팡 검색": "https://www.coupang.com/np/search?q=",
    "네이버 검색": "https://search.shopping.naver.com/search/all?query=",
    "유튜브 검색": "https://www.youtube.com/results?search_query=",
    # 구글 트렌드: 한국, 최근 12개월, 유튜브 검색. 검색 횟수가 아닌 0~100 상대값
    # 구글이 이 주소의 종료를 예고함(2026-12). 막히면 /trends/explore를 /explore로 바꾼다(로그인 필요, 검색 조건 유지 여부 미확인)
    "유튜브 관심도": "https://trends.google.com/trends/explore?date=today%2012-m&geo=KR&gprop=youtube&q=",
}
FILENAME_NOISE = re.compile(
    r"셀러라이프|sellerlife|네이버쇼핑|네이버|쿠팡|연관|키워드|분석|소싱|엑셀|다운로드|결과|export|download|keywords?|\(\d+\)|\d+",
    re.I)


class UserError(Exception):
    """사용자에게 그대로 보여 줄 오류."""


# ---------- 공통 ----------

def text(value):
    return "" if value is None else str(value).strip()


def squash(value):
    return re.sub(r"\s+", "", text(value)).casefold()


def number(value):
    """'3,200', '12,000원', '1.2만'을 숫자로. 확실히 읽을 수 없으면 None."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        n = value
    else:
        m = re.fullmatch(r"₩?(\d+(?:\.\d+)?)(만)?(?:원|개|건|회)?", squash(value).replace(",", ""))
        if not m:
            return None
        n = float(m[1]) * (10000 if m[2] else 1)
    if not math.isfinite(n) or n < 0:
        return None
    return int(n) if n == int(n) else n


def show(n):
    return f"{n:,}"


def open_book(path, **kw):
    path = Path(path)
    if not path.is_file():
        raise UserError(f"파일을 찾을 수 없습니다: {path}")
    if path.suffix.lower() not in (".xlsx", ".xlsm"):
        raise UserError(f"{path.name}: .xlsx 파일만 읽을 수 있습니다. 엑셀에서 .xlsx로 다시 저장해 주세요.")
    try:
        return load_workbook(path, **kw)
    except PermissionError:
        raise UserError(f"{path.name}: 파일을 열 수 없습니다. 엑셀에서 열려 있으면 닫아 주세요.") from None
    except Exception as e:
        raise UserError(f"{path.name}: 엑셀로 읽을 수 없습니다 ({e})") from None


# ---------- 조건.xlsx ----------

def load_config(path):
    wb = open_book(path, data_only=True)
    missing = [t for t in ("조건", "제외카테고리", "규제키워드", "열별칭") if t not in wb.sheetnames]
    if missing:
        raise UserError(f"조건 파일에 시트가 없습니다: {', '.join(missing)}")

    def rows(title, width):
        for row in wb[title].iter_rows(min_row=2, values_only=True):
            row = (tuple(row) + (None,) * width)[:width]
            if text(row[0]):
                yield row

    raw = {squash(name): value for name, value in rows("조건", 2)}
    cond = {}
    for name in CONDITIONS:
        cond[name] = number(raw.get(squash(name)))
        if cond[name] is None:
            raise UserError(f"조건 시트의 '{name}' 값이 없거나 숫자가 아닙니다.")
    if cond["최소 평균가"] > cond["최대 평균가"]:
        raise UserError("조건 시트의 '최소 평균가'가 '최대 평균가'보다 큽니다.")
    if cond["상품수0 대체값"] <= 0:
        raise UserError("조건 시트의 '상품수0 대체값'은 0보다 커야 합니다.")
    return {
        "조건": cond,
        "제외": [text(r[0]) for r in rows("제외카테고리", 1)],
        "규제": [(text(r[0]), text(r[1])) for r in rows("규제키워드", 2)],
        "별칭": [(text(m), text(p), text(c)) for m, p, c in rows("열별칭", 3)],
    }


def add_alias(config_path, metric, platform, column):
    if metric not in METRICS:
        raise UserError(f"지표는 {'/'.join(METRICS)} 중 하나여야 합니다: {metric}")
    if platform not in (*PLATFORMS, "공통"):
        raise UserError(f"플랫폼은 쿠팡/네이버/공통 중 하나여야 합니다: {platform}")
    if not text(column):
        raise UserError("원본 열 이름이 비어 있습니다.")
    named = platform_in(column)
    if named and platform != "공통" and named != platform:
        raise UserError(f"'{column}' 열은 이름에 {named}이(가) 있어 {platform}으로 지정할 수 없습니다.")
    for m, p, c in load_config(config_path)["별칭"]:
        if squash(c) == squash(column):
            if (m, p) == (metric, platform):
                return
            raise UserError(f"'{column}' 열은 이미 {p} {m}(으)로 저장돼 있습니다. 조건.xlsx의 열별칭 시트를 확인해 주세요.")
    wb = open_book(config_path)
    wb["열별칭"].append([metric, platform, column])
    save(wb, config_path)


# ---------- 열 인식 ----------

def platform_in(value):
    found = [p for p in PLATFORMS if p in text(value)]
    return found[0] if len(found) == 1 else None


def classify(name):
    """열 이름 → (지표, 확실한지). 관계없는 열이면 (None, False)."""
    core = squash(name)
    for p in PLATFORMS:
        core = core.replace(p, "")
    core = re.sub(r"\((?:원|개|건|회|월|월간)\)", "", core).strip("_-·:")
    for metric, names in STRONG.items():
        if core in names:
            return metric, True
    for metric in (*NUMERIC, "카테고리", "키워드"):
        if any(w in core for w in WEAK[metric]):
            return metric, False
    return None, False


def header_grid(ws, limit=16):
    """제목 줄을 찾기 위한 앞부분. 병합된 칸은 같은 값으로 채운다."""
    grid = [list(r) for r in ws.iter_rows(max_row=min(limit, ws.max_row), values_only=True)]
    for rng in ws.merged_cells.ranges:
        for r in range(rng.min_row, min(rng.max_row, len(grid)) + 1):
            for c in range(rng.min_col, min(rng.max_col, len(grid[r - 1])) + 1):
                grid[r - 1][c - 1] = ws.cell(rng.min_row, rng.min_col).value
    return grid


def read_table(ws, file_name, aliases):
    """시트에서 제목 줄과 열 정보를 읽는다. 키워드 표가 아니면 None."""
    grid = header_grid(ws)
    alias_names = {squash(c) for _, _, c in aliases}

    def score(row):
        names = [v for v in row if text(v)]
        kinds = {classify(v)[0] for v in names} - {None}
        return len(kinds) + sum(squash(v) in alias_names for v in names)

    if not grid:
        return None
    head = max(range(len(grid)), key=lambda i: score(grid[i]))
    if score(grid[head]) < 2:
        return None

    default = platform_in(ws.title) or platform_in(file_name)
    columns, group = [], None
    for i, value in enumerate(grid[head]):
        above = grid[head - 1][i] if head else None
        if text(above):
            group = None if text(above) == text(value) else platform_in(above)
        if not text(value):
            continue
        name = text(value)
        own = platform_in(name)
        label = name if own or not group else f"{group} {name}"
        metric, sure = classify(name)
        platform = own or group or default
        alias = next((a for a in aliases if squash(a[2]) == squash(label)), None)
        if alias and (alias[1] == "공통" or platform in (None, alias[1])):
            metric, sure = alias[0], True
            platform = "쿠팡" if alias[1] == "공통" and metric in NUMERIC else alias[1]
        columns.append({"i": i, "이름": label, "지표": metric, "확실": sure, "플랫폼": platform})
    return {"파일": file_name, "시트": ws.title, "열": columns,
            "행": [r for r in ws.iter_rows(min_row=head + 2, values_only=True) if any(text(v) for v in r)]}


def map_table(table):
    """열을 지표에 배정한다. → (배정 {(플랫폼, 지표): 열}, 질문 목록, 참고 메모)"""
    chosen, questions, notes = {}, [], []

    def ask(metric, cols, reason):
        questions.append({
            "지표": metric, "파일": table["파일"], "시트": table["시트"], "이유": reason,
            "후보": [{"열": c["이름"], "예시": [text(r[c["i"]]) for r in table["행"][:3] if c["i"] < len(r)]}
                    for c in cols]})

    def pick(metric, platforms):
        cols = [c for c in table["열"] if c["지표"] == metric and c["플랫폼"] in platforms]
        sure = [c for c in cols if c["확실"]]
        return (sure[0] if len(sure) == 1 else None), (sure or cols)

    any_platform = (*PLATFORMS, "공통", None)
    col, cands = pick("키워드", any_platform)
    if col:
        chosen["공통", "키워드"] = col
    else:
        ask("키워드", cands or table["열"], "키워드 열을 하나로 정할 수 없습니다.")

    for metric in NUMERIC:
        col, cands = pick(metric, ("쿠팡",))
        if col:
            chosen["쿠팡", metric] = col
        elif cands:
            ask(metric, cands, "쿠팡 지표로 쓸 열이 확실하지 않습니다.")
        else:
            _, unknown = pick(metric, (None,))
            if unknown:
                ask(metric, unknown, "쿠팡 값인지 네이버 값인지 표시가 없습니다.")
        col, cands = pick(metric, ("네이버",))
        if col:
            chosen["네이버", metric] = col
        elif cands:
            notes.append(f"네이버 {metric}: 열이 애매해 비워 둠 ({', '.join(c['이름'] for c in cands)})")

    for platforms in (("쿠팡",), ("공통", None), ("네이버",)):
        col, cands = pick("카테고리", platforms)
        if col:
            chosen["공통", "카테고리"] = col
            break
        if cands:
            ask("카테고리", cands, "카테고리로 쓸 열이 확실하지 않습니다.")
            break
    return chosen, questions, notes


# ---------- 묶기와 판정 ----------

def collect(tables):
    """표에서 행을 읽어 띄어쓰기만 다른 키워드끼리 묶는다."""
    groups = {}
    for table, chosen in tables:
        for row in table["행"]:
            def cell(key):
                col = chosen.get(key)
                return row[col["i"]] if col and col["i"] < len(row) else None
            keyword = text(cell(("공통", "키워드")))
            if keyword:
                item = {"키워드": keyword, "카테고리": text(cell(("공통", "카테고리"))).strip("-")}
                item |= {(p, m): cell((p, m)) for p in PLATFORMS for m in NUMERIC}
                groups.setdefault(squash(keyword), []).append(item)
    return [merge(g) for g in groups.values()]


def merge(items):
    """쿠팡 검색량이 가장 큰 행이 대표. 쿠팡 값은 표기가 똑같은 행에서만 보충한다."""
    def volume(it):
        n = number(it["쿠팡", "검색량"])
        return -1 if n is None else n
    items = sorted(items, key=volume, reverse=True)
    rep = dict(items[0])
    for it in items[1:]:
        for m in NUMERIC:
            if it["키워드"] == rep["키워드"] and number(rep["쿠팡", m]) is None and text(it["쿠팡", m]):
                rep["쿠팡", m] = it["쿠팡", m]
            if number(rep["네이버", m]) is None:
                rep["네이버", m] = it["네이버", m]
        rep["카테고리"] = rep["카테고리"] or it["카테고리"]
    names = dict.fromkeys(it["키워드"] for it in items)
    rep["묶음"] = [n for n in names if n != rep["키워드"]]
    return rep


def judge(item, config):
    cond = config["조건"]
    vol, cnt, price = (number(item["쿠팡", m]) for m in NUMERIC)
    reasons = []

    missing = []
    for m, n in zip(NUMERIC, (vol, cnt, price)):
        if n is None:
            raw = text(item["쿠팡", m])
            missing.append(LABEL.get(m, m) + (f": {raw}" if raw not in ("", "-") else ""))
    if missing:
        reasons.append(f"데이터 없음({', '.join(missing)})")
    if vol is not None and vol < cond["최소 검색량"]:
        reasons.append(f"검색량 미달({show(vol)})")
    if cnt is not None and cnt > cond["최대 상품 수"]:
        reasons.append(f"상품 수 초과({show(cnt)})")
    if price is not None and price < cond["최소 평균가"]:
        reasons.append(f"가격 미달({show(price)}원)")
    if price is not None and price > cond["최대 평균가"]:
        reasons.append(f"가격 초과({show(price)}원)")
    segments = {squash(x) for x in item["카테고리"].split(">")}
    hit = [x for x in config["제외"] if squash(x) in segments]
    if hit:
        reasons.append(f"제외 카테고리({', '.join(hit)})")

    haystack = "\n".join([item["키워드"], *item["묶음"], item["카테고리"]]).casefold()
    item["규제"] = [f"{warn}({word})" for word, warn in config["규제"] if word.casefold() in haystack]
    item["확인"] = (["상품 수 0"] if cnt == 0 else []) + ([] if item["카테고리"] else ["카테고리 확인 필요"])
    item["사유"] = reasons
    item["점수"] = None if reasons else round(vol / (cnt or cond["상품수0 대체값"]), 2)
    return item


# ---------- 저장 ----------

def save(wb, path):
    try:
        wb.save(path)
    except PermissionError:
        raise UserError(f"{Path(path).name}: 저장할 수 없습니다. 엑셀에서 열려 있으면 닫아 주세요.") from None


def put(ws, r, c, value):
    if isinstance(value, str):
        value = ILLEGAL_CHARACTERS_RE.sub("", value)
    cell = ws.cell(r, c, value)
    if isinstance(value, str):
        cell.data_type = "s"  # '='로 시작하는 키워드가 수식이 되지 않게
    return cell


def style(ws, widths):
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"


def write_rows(ws, spec, items):
    """spec: (제목, 너비, 값 함수). 제목이 LINKS에 있으면 링크로 넣는다."""
    for c, (title, _, _) in enumerate(spec, 1):
        put(ws, 1, c, title)
    for r, item in enumerate(items, 2):
        for c, (title, _, get) in enumerate(spec, 1):
            value = get(item)
            if title in LINKS:
                cell = put(ws, r, c, "열기")
                cell.hyperlink = value
                cell.font = Font(color="0563C1", underline="single")
            else:
                cell = put(ws, r, c, value)
                if isinstance(value, (int, float)):
                    cell.number_format = "#,##0.00" if isinstance(value, float) else "#,##0"
    style(ws, [w for _, w, _ in spec])
    ws.auto_filter.ref = ws.dimensions


def metric_column(platform, metric):
    def get(item):
        raw = item[platform, metric]
        n = number(raw)
        return n if n is not None else (text(raw) or None)
    return (f"{platform} {LABEL.get(metric, metric)}", 14, get)


def write_result(path, passed, dropped, mapping, config):
    wb = Workbook()
    coupang = [metric_column("쿠팡", m) for m in NUMERIC]
    naver = [metric_column("네이버", m) for m in NUMERIC]
    keyword = ("키워드", 24, lambda i: i["키워드"])
    category = ("카테고리", 30, lambda i: i["카테고리"] or None)
    variants = ("묶인 유사 키워드", 26, lambda i: ", ".join(i["묶음"]) or None)
    rank = {id(x): n for n, x in enumerate(passed, 1)}

    ws = wb.active
    ws.title = "통과"
    write_rows(ws, [
        ("순위", 7, lambda i: rank[id(i)]), keyword, ("우선순위 점수", 14, lambda i: i["점수"]), *coupang,
        *[(title, 14, lambda i, url=url: url + quote(i["키워드"], safe="")) for title, url in LINKS.items()],
        ("규제 경고", 34, lambda i: " / ".join(i["규제"]) or None),
        ("확인 사항", 26, lambda i: " / ".join(i["확인"]) or None),
        category, variants, *naver], passed)
    write_rows(wb.create_sheet("제외"),
               [keyword, ("탈락 사유", 60, lambda i: " / ".join(i["사유"])), *coupang, category, variants], dropped)

    ws = wb.create_sheet("매핑 기록")
    lines = [["구분", "파일", "시트", "지표", "사용한 원본 열 / 값"], *mapping]
    lines += [["적용 조건", "", "", k, v] for k, v in config["조건"].items()]
    lines.append(["적용 조건", "", "", "제외 카테고리", ", ".join(config["제외"])])
    lines.append(["적용 조건", "", "", "규제 단어", ", ".join(w for w, _ in config["규제"])])
    for r, line in enumerate(lines, 1):
        for c, value in enumerate(line, 1):
            put(ws, r, c, value)
    style(ws, [12, 34, 18, 16, 60])
    save(wb, path)


# ---------- 실행 ----------

def guess_start(paths, keywords):
    """파일명에서 시작 키워드를 찾는다. 실제 키워드 목록에 있을 때만 인정한다."""
    found = set()
    for p in paths:
        name = re.sub(r"[\s_\-.,\[\]()~+]+", " ", FILENAME_NOISE.sub(" ", Path(p).stem)).strip()
        if name and any(squash(name) in k for k in keywords):
            found.add(name)
    return found.pop() if len(found) == 1 else None


def output_path(folder, start):
    safe = re.sub(r'[\\/:*?"<>|\x00-\x1f]+', "_", start).strip(" ._")[:50] or "키워드"
    base = f"소싱후보_{datetime.date.today():%Y%m%d}_{safe}"
    path, n = folder / f"{base}.xlsx", 2
    while path.exists():
        path, n = folder / f"{base}_{n}.xlsx", n + 1
    return path


def run(files, config_path, start=None, out=None):
    files = [Path(f) for f in files]
    config = load_config(config_path)
    tables, questions, mapping, skipped = [], [], [], []
    for f in files:
        for ws in open_book(f, data_only=True).worksheets:
            table = read_table(ws, f.name, config["별칭"])
            if not table:
                skipped.append(f"{f.name} / {ws.title}")
                mapping.append(["건너뜀", f.name, ws.title, "", "키워드 표를 찾지 못함"])
                continue
            chosen, asks, notes = map_table(table)
            tables.append((table, chosen))
            questions += asks
            mapping += [["열 매핑", f.name, ws.title, m if p == "공통" else f"{p} {LABEL.get(m, m)}", c["이름"]]
                        for (p, m), c in chosen.items()]
            mapping += [["참고", f.name, ws.title, "", n] for n in notes]
    if not tables:
        raise UserError(f"키워드 표를 찾지 못했습니다: {', '.join(skipped)}")
    if questions:
        return {"상태": "확인필요", "질문": questions}
    missing = [m for m in NUMERIC if not any(("쿠팡", m) in chosen for _, chosen in tables)]
    if missing:
        return {"상태": "쿠팡지표없음", "없는 지표": missing,
                "열 목록": {f"{t['파일']} / {t['시트']}": [c["이름"] for c in t["열"]] for t, _ in tables}}

    items = [judge(i, config) for i in collect(tables)]
    if not items:
        raise UserError("키워드가 한 줄도 없습니다.")
    start = text(start) or guess_start(files, [squash(i["키워드"]) for i in items])
    if not start:
        return {"상태": "확인필요", "질문": [
            {"지표": "시작키워드", "이유": "파일명에서 시작 키워드를 찾지 못했습니다.", "후보": []}]}

    passed = sorted((i for i in items if not i["사유"]), key=lambda i: (-i["점수"], -number(i["쿠팡", "검색량"])))
    dropped = [i for i in items if i["사유"]]
    folder = Path(out) if out else files[0].resolve().parent
    folder.mkdir(parents=True, exist_ok=True)
    path = output_path(folder, start)
    write_result(path, passed, dropped, mapping, config)

    reasons = {}
    for i in dropped:
        for r in i["사유"]:
            kind = r.split("(")[0]
            reasons[kind] = reasons.get(kind, 0) + 1
    return {"상태": "완료", "결과파일": str(path), "원본 행": sum(len(t["행"]) for t, _ in tables),
            "묶은 뒤 키워드": len(items), "통과": len(passed), "제외": len(dropped),
            "사유별(중복 포함)": reasons, "규제 경고": sum(bool(i["규제"]) for i in passed),
            "건너뛴 시트": skipped,
            "상위": [{"키워드": i["키워드"], "점수": i["점수"], "규제 경고": i["규제"], "확인 사항": i["확인"]}
                    for i in passed[:5]]}


def find_config(files):
    for folder in (Path(files[0]).resolve().parent, Path.cwd()):
        if (folder / "조건.xlsx").is_file():
            return folder / "조건.xlsx"
    raise UserError("조건.xlsx를 찾을 수 없습니다. 키워드 엑셀과 같은 폴더에 두거나 --config로 지정해 주세요.")


def main(argv=None):
    sys.stdout.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(description="소싱 키워드 필터")
    sub = parser.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("run")
    p.add_argument("files", nargs="+")
    p.add_argument("--config")
    p.add_argument("--start")
    p.add_argument("--out")
    p = sub.add_parser("alias")
    p.add_argument("metric")
    p.add_argument("platform")
    p.add_argument("column")
    p.add_argument("--config", required=True)
    a = parser.parse_args(argv)
    try:
        if a.cmd == "alias":
            add_alias(a.config, a.metric, a.platform, a.column)
            result = {"상태": "완료", "저장": [a.metric, a.platform, a.column]}
        else:
            result = run(a.files, a.config or find_config(a.files), a.start, a.out)
    except UserError as e:
        result = {"상태": "오류", "메시지": str(e)}
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return {"완료": 0, "오류": 1}.get(result["상태"], 2)


if __name__ == "__main__":
    sys.exit(main())
