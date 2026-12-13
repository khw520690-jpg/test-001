import datetime
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

import sourcing as s

HEAD = ["키워드", "쿠팡 검색량", "쿠팡 상품수", "쿠팡 평균가", "카테고리"]


class Base(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = Path(tmp.name)
        self.config = self.make_config()

    def book(self, name, sheets, merges=()):
        wb = Workbook()
        wb.remove(wb.active)
        for title, rows in sheets.items():
            ws = wb.create_sheet(title)
            for row in rows:
                ws.append(row)
            for cell in (c for r in ws.iter_rows() for c in r):
                if isinstance(cell.value, str):
                    cell.data_type = "s"  # '='로 시작해도 글자로 저장
            for m in merges:
                ws.merge_cells(m)
        path = self.dir / name
        wb.save(path)
        return path

    def make_config(self, **over):
        v = {"최소 검색량": 3000, "최대 상품 수": 1000, "최소 평균가": 10000,
             "최대 평균가": 50000, "상품수0 대체값": 1, **over}
        return self.book("조건.xlsx", {
            "조건": [["항목", "값", "설명"], *[[k, x, ""] for k, x in v.items()]],
            "제외카테고리": [["카테고리"], ["도서"]],
            "규제키워드": [["패턴", "경고"], ["파스", "의료기기 여부 확인"], ["유아", "KC 확인"]],
            "열별칭": [["지표", "플랫폼", "원본 열 이름"]]})

    def run_rows(self, rows, name="셀러라이프_캠핑_20261213.xlsx", head=HEAD, **kw):
        return s.run([self.book(name, {"Sheet1": [head, *rows]})], self.config, **kw)

    def sheet(self, result, title):
        ws = load_workbook(result["결과파일"])[title]
        rows = list(ws.iter_rows(values_only=True))
        return [dict(zip(rows[0], r)) for r in rows[1:]]


class Numbers(unittest.TestCase):
    def test_formats(self):
        for raw, want in [("3,200", 3200), ("12,000원", 12000), (" 1.2만 ", 12000), (0, 0),
                          ("-", None), ("", None), (None, None), ("1,000+", None), ("#N/A", None),
                          (-5, None), (float("nan"), None)]:
            self.assertEqual(s.number(raw), want, raw)


class Filtering(Base):
    def test_boundaries_pass_and_sorted_by_priority(self):
        r = self.run_rows([["캠핑컵", 3000, 1000, 10000, "생활"], ["캠핑등", 9000, 100, 50000, "생활"]])
        rows = self.sheet(r, "통과")
        self.assertEqual([x["키워드"] for x in rows], ["캠핑등", "캠핑컵"])
        self.assertEqual([x["우선순위 점수"] for x in rows], [90, 3])

    def test_all_reasons_listed_with_values(self):
        r = self.run_rows([["캠핑북", 1200, 1500, 72000, "취미 > 도서"]])
        self.assertEqual(self.sheet(r, "제외")[0]["탈락 사유"],
                         "검색량 미달(1,200) / 상품 수 초과(1,500) / 가격 초과(72,000원) / 제외 카테고리(도서)")

    def test_category_segment_must_match_exactly(self):
        r = self.run_rows([["캠핑대", 5000, 10, 20000, "가구>도서대"]])
        self.assertEqual(r["통과"], 1)

    def test_missing_data_shows_unreadable_value(self):
        r = self.run_rows([["캠핑a", "-", 10, 20000, ""], ["캠핑b", 5000, "1,000+", 20000, ""]])
        self.assertEqual({x["키워드"]: x["탈락 사유"] for x in self.sheet(r, "제외")},
                         {"캠핑a": "데이터 없음(검색량)", "캠핑b": "데이터 없음(상품 수: 1,000+)"})

    def test_zero_products_and_blank_category_flagged(self):
        row = self.sheet(self.run_rows([["캠핑컵", 5000, 0, 20000, None]]), "통과")[0]
        self.assertEqual(row["우선순위 점수"], 5000)
        self.assertEqual(row["확인 사항"], "상품 수 0 / 카테고리 확인 필요")

    def test_spacing_variants_grouped_before_filter(self):
        r = self.run_rows([["캠핑 의자", 4000, 10, 20000, ""], ["캠핑의자", 9000, 5000, 20000, ""]])
        self.assertEqual((r["통과"], r["제외"]), (0, 1))
        row = self.sheet(r, "제외")[0]
        self.assertEqual((row["키워드"], row["묶인 유사 키워드"]), ("캠핑의자", "캠핑 의자"))

    def test_regulation_warns_but_passes(self):
        row = self.sheet(self.run_rows([["캠핑 파스타", 5000, 10, 20000, "유아식기"]]), "통과")[0]
        self.assertEqual(row["규제 경고"], "의료기기 여부 확인(파스) / KC 확인(유아)")

    def test_links_and_formula_like_keyword(self):
        r = self.run_rows([["=캠핑 컵", 5000, 10, 20000, "생활"]])
        ws = load_workbook(r["결과파일"])["통과"]
        cols = {c.value: c.column for c in ws[1]}
        self.assertEqual(ws.cell(2, cols["키워드"]).data_type, "s")
        self.assertEqual(ws.cell(2, cols["쿠팡 검색"]).hyperlink.target,
                         "https://www.coupang.com/np/search?q=%3D%EC%BA%A0%ED%95%91%20%EC%BB%B5")
        self.assertIn("search.shopping.naver.com", ws.cell(2, cols["네이버 검색"]).hyperlink.target)
        self.assertEqual(ws.cell(2, cols["유튜브 검색"]).hyperlink.target,
                         "https://www.youtube.com/results?search_query=%3D%EC%BA%A0%ED%95%91%20%EC%BB%B5")
        self.assertEqual(ws.cell(2, cols["유튜브 관심도"]).hyperlink.target,
                         "https://trends.google.com/trends/explore?date=today%2012-m&geo=KR&gprop=youtube"
                         "&q=%3D%EC%BA%A0%ED%95%91%20%EC%BB%B5")


class Mapping(Base):
    def test_two_row_merged_header(self):
        p = self.book("캠핑.xlsx", {"S": [
            ["키워드", "쿠팡", None, None, "네이버", None, None],
            [None, "검색량", "상품수", "평균가", "검색량", "상품수", "평균가"],
            ["캠핑컵", 5000, 10, 20000, 7, 8, 9]]}, ["A1:A2", "B1:D1", "E1:G1"])
        row = self.sheet(s.run([p], self.config), "통과")[0]
        self.assertEqual((row["쿠팡 검색량"], row["네이버 검색량"], row["네이버 평균가"]), (5000, 7, 9))

    def test_naver_sheet_joined_as_reference(self):
        p = self.book("캠핑.xlsx", {
            "쿠팡": [["키워드", "검색량", "상품수", "평균가"], ["캠핑 컵", 5000, 10, 20000]],
            "네이버": [["키워드", "검색량"], ["캠핑컵", 777]]})
        r = s.run([p], self.config)
        self.assertEqual((r["통과"], r["제외"]), (1, 0))
        self.assertEqual(self.sheet(r, "통과")[0]["네이버 검색량"], 777)

    def test_unknown_platform_asks_then_alias_resolves(self):
        head = ["키워드", "검색량", "상품수", "평균가"]
        rows = [["캠핑컵", 5000, 10, 20000]]
        r = self.run_rows(rows, head=head)
        self.assertEqual(r["상태"], "확인필요")
        self.assertEqual({q["지표"] for q in r["질문"]}, {"검색량", "상품수", "평균가"})
        self.assertFalse(list(self.dir.glob("소싱후보*")))
        for m in head[1:]:
            s.add_alias(self.config, m, "쿠팡", m)
        self.assertEqual(self.run_rows(rows, head=head)["상태"], "완료")
        # 저장한 별칭이 네이버 시트의 같은 열 이름에 적용되면 안 된다
        p = self.book("캠핑2.xlsx", {"네이버": [head, *rows]})
        self.assertEqual(s.run([p], self.config)["상태"], "쿠팡지표없음")

    def test_weak_column_asks_and_detail_columns_ignored(self):
        r = self.run_rows([["캠핑컵", 1, 2, 20000]], head=["키워드", "쿠팡 PC 검색량", "쿠팡 상품수", "쿠팡 평균가"])
        self.assertEqual([q["지표"] for q in r["질문"]], ["검색량"])
        r = self.run_rows([["캠핑컵", 1, 5000, 10, 20000]],
                          head=["키워드", "쿠팡 PC 검색량", "쿠팡 총 검색량", "쿠팡 상품수", "쿠팡 평균가"])
        self.assertEqual(r["통과"], 1)

    def test_start_keyword(self):
        rows = [["캠핑컵", 5000, 10, 20000, "생활"]]
        self.assertIn("_캠핑.xlsx", self.run_rows(rows)["결과파일"])
        r = self.run_rows(rows, name="셀러라이프_목록.xlsx")
        self.assertEqual([q["지표"] for q in r["질문"]], ["시작키워드"])
        r = self.run_rows(rows, name="셀러라이프_목록.xlsx", start="컵/잔")
        self.assertIn("_컵_잔.xlsx", r["결과파일"])

    def test_existing_output_not_overwritten_and_input_untouched(self):
        rows = [["캠핑컵", 5000, 10, 20000, "생활"]]
        p = self.book("캠핑.xlsx", {"S": [HEAD, *rows]})
        before = p.read_bytes()
        a, b = s.run([p], self.config), s.run([p], self.config)
        day = datetime.date.today().strftime("%Y%m%d")
        self.assertEqual([Path(x["결과파일"]).name for x in (a, b)],
                         [f"소싱후보_{day}_캠핑.xlsx", f"소싱후보_{day}_캠핑_2.xlsx"])
        self.assertEqual(p.read_bytes(), before)

    def test_mapping_sheet_records_columns_and_conditions(self):
        r = self.run_rows([["캠핑컵", 5000, 10, 20000, "생활"]])
        text = str(list(load_workbook(r["결과파일"])["매핑 기록"].iter_rows(values_only=True)))
        for word in ("쿠팡 평균가", "최대 상품 수", "1000", "도서"):
            self.assertIn(word, text)


class Config(Base):
    def test_bad_values_explained(self):
        for over, word in [({"최소 검색량": None}, "최소 검색량"), ({"최소 평균가": 90000}, "최대 평균가"),
                           ({"상품수0 대체값": 0}, "상품수0 대체값")]:
            with self.assertRaisesRegex(s.UserError, word):
                s.load_config(self.make_config(**over))

    def test_alias_rejects_bad_input_and_skips_duplicate(self):
        with self.assertRaises(s.UserError):
            s.add_alias(self.config, "매출", "쿠팡", "x")
        with self.assertRaises(s.UserError):
            s.add_alias(self.config, "검색량", "쿠팡", "네이버 검색량")
        s.add_alias(self.config, "검색량", "쿠팡", "조회")
        s.add_alias(self.config, "검색량", "쿠팡", "조회")
        self.assertEqual(len(s.load_config(self.config)["별칭"]), 1)

    def test_old_xls_explained(self):
        p = self.dir / "a.xls"
        p.write_bytes(b"x")
        with self.assertRaisesRegex(s.UserError, "xlsx"):
            s.run([p], self.config)


if __name__ == "__main__":
    unittest.main()
