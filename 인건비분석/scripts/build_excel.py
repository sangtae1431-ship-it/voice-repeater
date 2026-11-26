#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SSLM 인건비 계획 대비 실적 관리 엑셀(2022~2026) 생성 스크립트

  작성자 · 사용자 · 수정자 : 김도권 (SSLM 경영지원 · 인사)
  Copyright (c) 2026 김도권. All rights reserved.

사용법
  python3 build_excel.py sample  <출력.xlsx>   # 예시 데이터가 들어간 버전
  python3 build_excel.py blank   <출력.xlsx>   # 실제 입력용 빈 양식

구성 시트
  HOME | 대시보드 | 연도별취합 | 인건비계획 | 2022~2026년 지급명단 | 설정
모든 집계는 엑셀 수식으로 연결되어 있어 지급명단·계획만 입력하면 자동 반영된다.
"""
import sys
import random
import datetime as dt

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.text import (Paragraph, ParagraphProperties,
                                   CharacterProperties, Font as DFont, RegularTextRun)
from openpyxl.chart.title import Title
from openpyxl.chart.text import Text
from openpyxl.comments import Comment

AUTHOR = "김도권"
COPYRIGHT = "Copyright © 2026 김도권. All rights reserved."
TODAY = dt.date(2026, 11, 26)
YEARS = [2022, 2023, 2024, 2025, 2026]
ROW0, ROWN = 10, 509          # 지급명단 데이터 행 범위 (500명/연)

# ---------------------------------------------------------------- 스타일
FONT = "맑은 고딕"
NAVY, NAVY2, TEAL, LIME = "0F2440", "16314F", "0E7C86", "8BC53F"
INK, MUTED, LIGHT, LINE = "1A2733", "5B6B79", "F4F7F8", "C9D1D8"
INPUT_FILL, AUTO_FILL = "FFF7D6", "E9EDF0"
BLUE = "0000FF"
# 차트 팔레트 (dataviz validator 통과: 라이트 배경, CVD 인접쌍 ΔE ≥ 14.7)
S_NAVY, S_TEAL, S_AMBER, S_VIOLET, S_LIME = "2D5F9A", "12A0AA", "E39B2D", "8A6BC9", "7DB83A"

thin = Side(style="thin", color=LINE)
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
NOB = Border()


def F(sz=9, b=False, color=INK, i=False):
    return Font(name=FONT, size=sz, bold=b, color=color, italic=i)


def fill(c):
    return PatternFill("solid", fgColor=c)


AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)
AL_L = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_R = Alignment(horizontal="right", vertical="center")

FMT_WON = '#,##0;[Red]-#,##0;"-"'
FMT_INT = '#,##0;[Red]-#,##0;"-"'
FMT_PCT = '0.0%;[Red]-0.0%;"-"'
FMT_DATE = "yyyy-mm-dd"
FMT_M = '0.0;-0.0;"-"'
FMT_PPL = '#,##0.0;[Red]-#,##0.0;"-"'
FMT_DIFF_INT = '+#,##0;[Red]-#,##0;"-"'
FMT_DIFF_WON = '+#,##0;[Red]-#,##0;"-"'
FMT_YEAR = '0"년"'


def put(ws, ref, value=None, font=None, fill_=None, align=None, border=True, fmt=None):
    c = ws[ref]
    if value is not None:
        c.value = value
    c.font = font or F()
    if fill_:
        c.fill = fill(fill_)
    c.alignment = align or AL_C
    c.border = BORDER if border else NOB
    if fmt:
        c.number_format = fmt
    return c


def merge_put(ws, rng, value, **kw):
    first = rng.split(":")[0]
    put(ws, first, value, **kw)
    ws.merge_cells(rng)
    if kw.get("border", True):
        for row in ws[rng]:
            for c in row:
                c.border = BORDER
                if kw.get("fill_"):
                    c.fill = fill(kw["fill_"])


def sheet_base(ws, title, subtitle=None, widths=None, info_col=None):
    ws.sheet_view.showGridLines = False
    ws.row_dimensions[1].height = 6
    ws.column_dimensions["A"].width = 2.6
    if widths:
        for col, w in widths.items():
            ws.column_dimensions[col].width = w
    ws["B2"].value = title
    ws["B2"].font = F(18, True, NAVY)
    ws["B2"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[2].height = 36
    if subtitle:
        ws["B3"].value = subtitle
        ws["B3"].font = F(9, False, MUTED)
        ws["B3"].alignment = Alignment(horizontal="left", vertical="center")
    if info_col:
        c = ws[f"{info_col}2"]
        c.value = f"작성·관리: {AUTHOR}  |  SSLM 경영지원"
        c.font = F(8, False, MUTED)
        c.alignment = Alignment(horizontal="right", vertical="center")
    # 인쇄 설정
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    ws.oddFooter.left.text = f"작성·수정: {AUTHOR}  |  {COPYRIGHT}"
    ws.oddFooter.left.font = FONT
    ws.oddFooter.left.size = 8
    ws.oddFooter.right.text = "&P / &N"
    ws.oddFooter.right.font = FONT
    ws.oddFooter.right.size = 8


def SN(y):
    return f"{y}년 지급명단"


def SR(y):
    return f"'{SN(y)}'!"


# ======================================================================
# 예시 데이터 생성 (가상의 인원·금액 — 실제 데이터 아님)
# ======================================================================
DEPTS = ["경영지원팀", "인사총무팀", "생산1팀", "생산2팀", "품질관리팀",
         "연구개발팀", "설비기술팀", "영업팀", "구매물류팀", "환경안전팀"]
DEPT_W = [5, 4, 22, 20, 12, 12, 10, 6, 5, 4]
GRADES = ["사원", "주임", "대리", "과장", "차장", "부장"]
BASE22 = {"사원": 36.0e6, "주임": 41.0e6, "대리": 47.0e6,
          "과장": 56.0e6, "차장": 65.0e6, "부장": 76.0e6}
PAY_IDX = {2022: 1.0, 2023: 1.05, 2024: 1.092, 2025: 1.13022, 2026: 1.18108}
BONUS = {2022: 0.24, 2023: 0.22, 2024: 0.15, 2025: 0.21, 2026: 0.20}
INS = {2022: 0.1010, 2023: 0.1025, 2024: 0.1025, 2025: 0.1025, 2026: 0.1055}
WEL = {2022: 2.40e6, 2023: 2.47e6, 2024: 2.55e6, 2025: 2.62e6, 2026: 2.70e6}
HIRES = {2022: 12, 2023: 14, 2024: 9, 2025: 13, 2026: 10}
EXITS = {2022: 8, 2023: 9, 2024: 11, 2025: 7, 2026: 6}
LEAVES = {2022: 3, 2023: 3, 2024: 2, 2025: 3, 2026: 2}
SAME_YEAR_EXIT = {2022: 0, 2023: 1, 2024: 1, 2025: 0, 2026: 1}
SAMPLE_END = {2022: dt.date(2022, 12, 31), 2023: dt.date(2023, 12, 31),
              2024: dt.date(2024, 12, 31), 2025: dt.date(2025, 12, 31),
              2026: dt.date(2026, 11, 30)}
# 계획(예시) — 경영계획 수립 시 가정치
PLAN_HIRE = {2022: 10, 2023: 12, 2024: 12, 2025: 10, 2026: 12}
PLAN_EXIT = {2022: 6, 2023: 7, 2024: 7, 2025: 8, 2026: 8}
PLAN_LEAVE = {2022: (2, 9), 2023: (3, 8), 2024: (3, 9), 2025: (3, 9), 2026: (3, 10)}
PLAN_BONUS = {2022: 0.22, 2023: 0.20, 2024: 0.20, 2025: 0.20, 2026: 0.20}
PLAN_INS = {2022: 0.101, 2023: 0.102, 2024: 0.103, 2025: 0.103, 2026: 0.105}
PLAN_WEL = {2022: 2.4e6, 2023: 2.5e6, 2024: 2.5e6, 2025: 2.6e6, 2026: 2.7e6}
PLAN_RAISE = {2023: 0.040, 2024: 0.045, 2025: 0.035, 2026: 0.040}   # 계획 인상률(예시)
PLAN_ADJ = {2022: 0, 2023: 0, 2024: -50_000_000, 2025: 30_000_000, 2026: 0}
PLAN_ADJ_NOTE = {2022: "", 2023: "", 2024: "경영계획 확정 시 감액 조정",
                 2025: "임금협약 추가 인상분 반영", 2026: ""}


def overlap(a0, a1, b0, b1):
    s, e = max(a0, b0), min(a1, b1)
    return max(0, (e - s).days + 1)


def gen_sample():
    rnd = random.Random(20261126)
    surn = list("김이박최정강조윤장임한오서신황안송홍전고문양손배백허유남심노하곽성차주우구민진나")
    given = ["민준", "서연", "도윤", "하은", "시우", "지우", "예준", "수아", "주원", "지민",
             "하준", "서윤", "지호", "채원", "건우", "다은", "우진", "예린", "현우", "유나",
             "선우", "소율", "연우", "지아", "정우", "윤서", "승현", "민서", "지훈", "수빈",
             "태윤", "가은", "동현", "나연", "재원", "하린", "성민", "은채", "준혁", "예지",
             "상훈", "미진", "영호", "혜진", "경민", "보람", "진우", "세영", "태희", "종현"]
    used = set()

    def new_name():
        while True:
            n = rnd.choice(surn) + rnd.choice(given)
            if n not in used:
                used.add(n)
                return n

    seq = {}

    def new_id(h):
        k = h.year % 100
        seq[k] = seq.get(k, 0) + 1
        return f"S{k:02d}{seq[k]:03d}"

    def rand_date(a, b):
        return a + dt.timedelta(days=rnd.randint(0, (b - a).days))

    def mk(hire, grade=None):
        dept = rnd.choices(DEPTS, weights=DEPT_W)[0]
        if grade is None:
            t = (dt.date(2022, 1, 1) - hire).days / 365
            idx = 0 if t < 2 else 1 if t < 4 else 2 if t < 8 else 3 if t < 12 else 4 if t < 16 else 5
            idx = max(0, min(5, idx + rnd.choice([-1, 0, 0, 0, 1])))
            grade = GRADES[idx]
        prod = dept in ("생산1팀", "생산2팀", "설비기술팀", "품질관리팀")
        return {"id": new_id(hire), "name": new_name(), "dept": dept, "grade": grade,
                "hire": hire, "exit": None, "leave": None,
                "sf": rnd.uniform(0.95, 1.06),
                "ar": rnd.uniform(0.17, 0.24) if prod else rnd.uniform(0.08, 0.13),
                "bf": rnd.uniform(0.85, 1.15), "note_exit": "", "note_leave": ""}

    emps = []
    hires0 = sorted(rand_date(dt.date(2006, 3, 1), dt.date(2021, 11, 30)) for _ in range(78))
    for h in hires0:
        emps.append(mk(h))

    settle = {y: [] for y in YEARS}
    for y in YEARS:
        ys, ed = dt.date(y, 1, 1), SAMPLE_END[y]
        active = [e for e in emps if e["hire"] < ys and (e["exit"] is None or e["exit"] >= ys)]
        # 퇴사(기존 인원)
        cands = [e for e in active if e["leave"] is None or e["leave"][1] < ys]
        n_old = EXITS[y] - SAME_YEAR_EXIT[y]
        leavers = rnd.sample(cands, n_old)
        for k, e in enumerate(leavers):
            if k == 0 and y < 2026:
                e["exit"] = dt.date(y, 12, 31)            # 12월말 퇴사 → 다음해 정산 지급
                settle[y + 1].append(e)
            else:
                e["exit"] = rand_date(ys + dt.timedelta(days=20), ed - dt.timedelta(days=5))
            e["note_exit"] = rnd.choice(["자발적 퇴사", "자발적 퇴사", "이직", "계약기간 만료", "정년퇴직"]
                                        if e["grade"] in ("차장", "부장") else
                                        ["자발적 퇴사", "자발적 퇴사", "이직", "학업·개인사유"])
        # 입사
        new = []
        for _ in range(HIRES[y]):
            h = rand_date(ys + dt.timedelta(days=10), ed - dt.timedelta(days=25))
            g = rnd.choices(GRADES[:4], weights=[60, 18, 14, 8])[0]
            e = mk(h, g)
            e["note_hire"] = "경력 입사" if g in ("대리", "과장") else "신규 입사"
            new.append(e)
        new.sort(key=lambda e: e["hire"])
        for e in new[:SAME_YEAR_EXIT[y]]:
            e["exit"] = rand_date(e["hire"] + dt.timedelta(days=40),
                                  min(ed, e["hire"] + dt.timedelta(days=200)))
            e["note_exit"] = "수습기간 중 퇴사"
        emps.extend(new)
        # 휴직
        pool = [e for e in active if e["exit"] is None and e["leave"] is None
                and e["grade"] in ("사원", "주임", "대리", "과장")]
        for e in rnd.sample(pool, LEAVES[y]):
            ls = rand_date(ys + dt.timedelta(days=15), ed - dt.timedelta(days=90))
            months = rnd.choice([3, 6, 6, 9, 12])
            le = ls + dt.timedelta(days=int(months * 30.4) - 1)
            e["leave"] = (ls, le)
            e["note_leave"] = rnd.choice(["육아휴직", "육아휴직", "육아휴직", "질병휴직"])

    rosters = {}
    dorder = {d: i for i, d in enumerate(DEPTS)}
    for y in YEARS:
        ys, ye, ed = dt.date(y, 1, 1), dt.date(y, 12, 31), SAMPLE_END[y]
        dy = (ye - ys).days + 1
        rows = []
        members = [e for e in emps if e["hire"] <= ed and (e["exit"] is None or e["exit"] >= ys)]
        for e in members:
            s = max(e["hire"], ys)
            en = min(e["exit"] or ed, ed)
            emp_days = max(0, (en - s).days + 1)
            lv_days = overlap(e["leave"][0], e["leave"][1], s, en) if e["leave"] else 0
            paid = (emp_days - lv_days) / dy
            annual = BASE22[e["grade"]] * PAY_IDX[y] * e["sf"]
            base = round(annual * (1 - e["ar"]) * paid, -1)
            allow = round(annual * e["ar"] * paid, -1)
            bmul = 0.62 if y == 2026 else 1.0        # 2026년: 연말 성과급 미지급 상태
            bonus = round((base + allow) * BONUS[y] * e["bf"] * bmul, -3)
            short = e["exit"] is not None and (e["exit"] - e["hire"]).days < 365
            ret = 0 if short else round((base + allow + bonus) / 12, -1)
            ins = round((base + allow + bonus) * INS[y], -1)
            wel = round(WEL[y] * emp_days / dy * rnd.uniform(0.85, 1.15), -3)
            notes = []
            if ys <= e["hire"] <= ed:
                notes.append(e.get("note_hire", "신규 입사"))
            if e["exit"] and ys <= e["exit"] <= ed:
                notes.append(e["note_exit"])
                if short:
                    notes.append("계속근로 1년 미만(퇴직급여 미적용)")
            show_leave = e["leave"] and overlap(e["leave"][0], e["leave"][1], ys, ed) > 0
            if show_leave:
                notes.append(e["note_leave"])
            rows.append({"id": e["id"], "name": e["name"], "dept": e["dept"], "grade": e["grade"],
                         "hire": e["hire"], "exit": e["exit"],
                         "ls": e["leave"][0] if show_leave else None,
                         "le": e["leave"][1] if show_leave else None,
                         "base": base, "allow": allow, "bonus": bonus, "ret": ret,
                         "ins": ins, "wel": wel, "note": " / ".join(notes),
                         "_paid": paid, "_emp": emp_days})
        for e in settle[y]:
            annual = BASE22[e["grade"]] * PAY_IDX[y - 1] * e["sf"]
            bonus = round(annual / 12 * 0.6, -3)
            rows.append({"id": e["id"], "name": e["name"], "dept": e["dept"], "grade": e["grade"],
                         "hire": e["hire"], "exit": e["exit"], "ls": None, "le": None,
                         "base": 0, "allow": 0, "bonus": bonus, "ret": round(bonus / 12, -1),
                         "ins": round(bonus * INS[y], -1), "wel": 0,
                         "note": "전년 12월 퇴사자 성과급 정산", "_paid": 0, "_emp": 0})
        rows.sort(key=lambda r: (dorder[r["dept"]], r["id"]))
        rosters[y] = rows

    # 계획(예시)
    plan = {}
    for y in YEARS:
        ys, ed = dt.date(y, 1, 1), SAMPLE_END[y]
        base_n = sum(1 for e in emps if e["hire"] < ys and (e["exit"] is None or e["exit"] >= ys))
        rws = rosters[y]
        paid_fte = sum(r["_paid"] for r in rws)
        avg_pay = sum(r["base"] + r["allow"] for r in rws) / paid_fte
        plan[y] = {"base": base_n, "hire": PLAN_HIRE[y], "exit": PLAN_EXIT[y],
                   "leave_n": PLAN_LEAVE[y][0], "leave_m": PLAN_LEAVE[y][1],
                   "unit": (round(avg_pay * 0.99, -5) if y == YEARS[0]
                            else round(plan[y - 1]["unit"] * (1 + PLAN_RAISE[y]), -5)),
                   "bonus_r": PLAN_BONUS[y], "ret_r": 1 / 12, "ins_r": PLAN_INS[y],
                   "wel": PLAN_WEL[y], "adj": PLAN_ADJ[y], "adj_note": PLAN_ADJ_NOTE[y]}
    return rosters, plan


# ======================================================================
# 시트 빌더
# ======================================================================
def build_settings(ws):
    sheet_base(ws, "설정 (코드 · 목록)", "드롭다운 목록 원본입니다. 부서·직급은 회사 실정에 맞게 수정·추가하세요.",
               {"B": 10, "C": 3, "D": 16, "E": 3, "F": 10, "G": 3, "H": 12, "I": 62}, info_col="I")
    put(ws, "B4", "연도", F(9, True, "FFFFFF"), NAVY)
    for i, y in enumerate(YEARS):
        put(ws, f"B{5+i}", y, F(9), fmt="0")
    put(ws, "D4", "부서", F(9, True, "FFFFFF"), NAVY)
    for i in range(20):
        put(ws, f"D{5+i}", DEPTS[i] if i < len(DEPTS) else None,
            F(9, False, BLUE), INPUT_FILL, AL_L)
    put(ws, "F4", "직급", F(9, True, "FFFFFF"), NAVY)
    for i in range(12):
        put(ws, f"F{5+i}", (GRADES + ["임원", "계약직", "촉탁"])[i] if i < 9 else None,
            F(9, False, BLUE), INPUT_FILL, AL_C)
    put(ws, "H4", "구분(자동)", F(9, True, "FFFFFF"), NAVY)
    put(ws, "I4", "정의 — 지급명단 K열에서 자동 판정", F(9, True, "FFFFFF"), NAVY)
    defs = [("재직", "전년도 이전 입사 · 당해 연도 기준일까지 계속 재직"),
            ("입사", "당해 연도 입사 — 입사일부터 지급액 반영"),
            ("퇴사", "당해 연도 퇴사 — 퇴사일(최종 근무일)까지 지급 + 퇴직급여 반영"),
            ("입사·퇴사", "당해 연도에 입사 후 같은 해 퇴사"),
            ("휴직", "당해 연도 중 휴직기간 존재 — 무급기간은 지급액에서 제외 (입사·퇴사 해당 시 그 구분 우선)"),
            ("정산", "당해 연도 재직일 없음 — 전년도 퇴사자 성과급·퇴직급여 등 사후 정산 지급")]
    for i, (k, v) in enumerate(defs):
        put(ws, f"H{5+i}", k, F(9, True))
        put(ws, f"I{5+i}", v, F(9), align=AL_L)
    ws.freeze_panes = "A5"


PLAN_SPEC = [
    ("sec", None, "① 인원 계획", None, None, None),
    ("in", "base", "기초 인원 (1월 1일)", "명", FMT_INT, "전년도 말 재직 인원 (경영계획 수립 시점 예상치)"),
    ("in", "hire", "입사 계획", "명", FMT_INT, "충원·증원 계획 인원"),
    ("in", "exit", "퇴사 계획", "명", FMT_INT, "예상 퇴사(정년·계약만료·자연감소) 인원"),
    ("calc", "end", "기말 인원", "명", FMT_INT, "기초 + 입사 − 퇴사"),
    ("calc", "avg", "평균 인원", "명", FMT_PPL, "(기초 + 기말) ÷ 2 — 입·퇴사가 연중 고르게 발생한다고 가정"),
    ("in", "leave_n", "휴직 예정 인원", "명", FMT_INT, "육아·질병 휴직 등 무급휴직 예상 인원"),
    ("in", "leave_m", "휴직 평균 기간", "개월", FMT_M, "휴직 예정자의 평균 휴직 개월 수"),
    ("calc", "pay_n", "급여 산정 인원 (휴직 차감)", "명", FMT_PPL, "평균 인원 − 휴직 인원 × 휴직기간 ÷ 12"),
    ("sec", None, "② 단가 · 요율 가정", None, None, None),
    ("in", "unit", "1인당 기본급+제수당 (연)", "원", FMT_WON, "연봉 테이블 기준 1인당 평균 (기본급 + 고정·변동 수당)"),
    ("calc", "raise", "전년 대비 인상률", "%", FMT_PCT, "자동: 당해 1인당 ÷ 전년 1인당 − 1"),
    ("in", "bonus_r", "상여율 (기본급+제수당 대비)", "%", FMT_PCT, "정기상여 · 성과급 재원 비율"),
    ("in", "ret_r", "퇴직급여 적립률", "%", '0.00%',
     "DC형: 연간 임금총액의 1/12 이상 (근로자퇴직급여 보장법 제20조①) · 기본값 8.33%"),
    ("in", "ins_r", "4대보험 사업주 부담률", "%", '0.00%',
     "국민연금·건강·장기요양·고용·산재 사업주 부담 합계 — 회사 실제 요율 입력"),
    ("in", "wel", "1인당 복리후생비 (연)", "원", FMT_WON, "경조사·건강검진·교육·행사 등 1인당 연간 금액"),
    ("sec", None, "③ 인건비 예산 산출", None, None, None),
    ("calc", "b_pay", "기본급+제수당", "원", FMT_WON, "급여 산정 인원 × 1인당 기본급+제수당"),
    ("calc", "b_bonus", "상여금", "원", FMT_WON, "기본급+제수당 × 상여율"),
    ("calc", "b_ret", "퇴직급여", "원", FMT_WON, "(기본급+제수당+상여) × 퇴직급여 적립률"),
    ("calc", "b_ins", "4대보험 사업주부담", "원", FMT_WON, "(기본급+제수당+상여) × 4대보험 사업주 부담률"),
    ("calc", "b_wel", "복리후생비", "원", FMT_WON, "평균 인원 × 1인당 복리후생비"),
    ("calc", "b_sub", "산출 합계", "원", FMT_WON, "위 5개 항목 합계"),
    ("in", "adj", "예산 조정액 (수기)", "원", FMT_DIFF_WON, "경영계획 확정 시 조정분(+/−) — 사유를 아래 행에 기록"),
    ("text", "adj_note", "조정 사유", "-", "@", "조정액 발생 사유 (증빙 문서번호 등)"),
    ("calc", "b_total", "확정 예산 합계 (연간 계획)", "원", FMT_WON, "산출 합계 + 조정액 → 연도별취합 '연간 계획'으로 연결"),
    ("calc", "b_per", "1인당 인건비 (연)", "원", FMT_WON, "확정 예산 ÷ 평균 인원"),
]
CALC = {
    "end": "={c}{base}+{c}{hire}-{c}{exit}",
    "avg": "=({c}{base}+{c}{end})/2",
    "pay_n": "=MAX(0,{c}{avg}-{c}{leave_n}*{c}{leave_m}/12)",
    "raise": "=IFERROR({c}{unit}/{p}{unit}-1,0)",
    "b_pay": "={c}{pay_n}*{c}{unit}",
    "b_bonus": "={c}{b_pay}*{c}{bonus_r}",
    "b_ret": "=({c}{b_pay}+{c}{b_bonus})*{c}{ret_r}",
    "b_ins": "=({c}{b_pay}+{c}{b_bonus})*{c}{ins_r}",
    "b_wel": "={c}{avg}*{c}{wel}",
    "b_sub": "=SUM({c}{b_pay}:{c}{b_wel})",
    "b_total": "={c}{b_sub}+{c}{adj}",
    "b_per": "=IFERROR({c}{b_total}/{c}{avg},0)",
}
PLAN_COL = {y: CL(4 + i) for i, y in enumerate(YEARS)}   # D..H


def build_plan(ws, plan):
    sheet_base(ws, "인건비 계획 (연도별 예상 금액 산정)",
               "파란 글씨·노란 칸만 입력합니다. 검정 글씨는 자동 계산 — 계획 인원·단가·요율이 예산에 어떻게 반영됐는지 산식 열에서 확인할 수 있습니다.",
               {"B": 30, "C": 6, "D": 16, "E": 16, "F": 16, "G": 16, "H": 16, "I": 60}, info_col="I")
    hr = 5
    put(ws, f"B{hr}", "항목", F(9, True, "FFFFFF"), NAVY)
    put(ws, f"C{hr}", "단위", F(9, True, "FFFFFF"), NAVY)
    for y in YEARS:
        put(ws, f"{PLAN_COL[y]}{hr}", f"{y}년", F(9, True, "FFFFFF"), NAVY)
    put(ws, f"I{hr}", "산식 · 근거", F(9, True, "FFFFFF"), NAVY)
    ws.row_dimensions[hr].height = 22
    rowmap = {}
    r = hr + 1
    for kind, key, label, unit, fmt, note in PLAN_SPEC:
        if key:
            rowmap[key] = r
        r += 1
    r = hr + 1
    for kind, key, label, unit, fmt, note in PLAN_SPEC:
        ws.row_dimensions[r].height = 20
        if kind == "sec":
            merge_put(ws, f"B{r}:I{r}", label, font=F(9.5, True, NAVY), fill_=LIGHT, align=AL_L)
            r += 1
            continue
        bold = key in ("b_total", "b_per")
        put(ws, f"B{r}", label, F(9, bold), "EEF3F7" if bold else None, AL_L)
        put(ws, f"C{r}", unit, F(9, False, MUTED))
        for i, y in enumerate(YEARS):
            c = PLAN_COL[y]
            ref = f"{c}{r}"
            if kind in ("in", "text"):
                v = None
                if plan is not None:
                    v = plan[y].get(key)
                    if key == "adj_note" and not v:
                        v = None
                elif key == "ret_r":
                    v = 1 / 12
                elif key == "adj":
                    v = 0
                put(ws, ref, v, F(9, False, BLUE), INPUT_FILL, AL_L if kind == "text" else AL_R, fmt=fmt)
            else:
                if key == "raise" and i == 0:
                    put(ws, ref, "-", F(9, False, MUTED), None, AL_R)
                    continue
                p = PLAN_COL[YEARS[i - 1]] if i else c
                fml = CALC[key].format(c=c, p=p, **rowmap)
                put(ws, ref, fml, F(9, bold), "EEF3F7" if bold else None, AL_R, fmt=fmt)
        put(ws, f"I{r}", note, F(8.5, False, MUTED), "EEF3F7" if bold else None, AL_L)
        r += 1
    last = r
    ws[f"B{last+1}"].value = ("※ 4대보험 요율·퇴직급여 기준 등 법령 사항은 국가법령정보센터(law.go.kr) 및 각 공단 고시로 연도별 확인 후 입력합니다. "
                              "퇴직급여 적립률 1/12: 근로자퇴직급여 보장법 제20조①(DC형 부담금), 제4조①(계속근로 1년 미만 적용 제외) — 2026.11. 국가법령정보센터 확인.")
    ws[f"B{last+1}"].font = F(8.5, False, MUTED)
    ws[f"B{last+1}"].alignment = AL_L
    ws.merge_cells(f"B{last+1}:I{last+2}")
    ws.row_dimensions[last + 1].height = 20
    ws.freeze_panes = f"D{hr+1}"
    # 입력 검증: 숫자 ≥ 0 (조정액 제외)
    dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0",
                        showErrorMessage=True, errorStyle="warning",
                        errorTitle="입력 확인", error="0 이상의 숫자를 입력하세요.")
    ws.add_data_validation(dv)
    for key in ("base", "hire", "exit", "leave_n", "leave_m", "unit", "bonus_r", "ret_r", "ins_r", "wel"):
        dv.add(f"D{rowmap[key]}:H{rowmap[key]}")
    ws[f"D{rowmap['ret_r']}"].comment = Comment(
        "근로자퇴직급여 보장법 제20조①: 확정기여형 사용자는 가입자의 연간 임금총액의 12분의 1 이상 부담금 납입. "
        "(국가법령정보센터 2026.11. 확인) — 작성: 김도권", AUTHOR)
    return rowmap


def build_year_sheet(ws, y, rows, end_date):
    widths = {"B": 7.5, "C": 9, "D": 9, "E": 11, "F": 7, "G": 11, "H": 11, "I": 11, "J": 11,
              "K": 9, "L": 8, "M": 8, "N": 14.5, "O": 13, "P": 12, "Q": 12, "R": 12, "S": 11,
              "T": 15.5, "U": 30, "V": 2, "W": 9, "X": 11, "Y": 7, "Z": 7, "AA": 7, "AB": 9}
    sheet_base(ws, f"{y}년 인건비 지급명단",
               f"{y}년에 급여·상여·퇴직급여 등이 1원이라도 지급된 인원 전원을 입력합니다 (재직·입사·퇴사·휴직·전년 퇴사자 정산 포함).",
               widths, info_col="U")
    # 기준 정보 (4행)
    put(ws, "B4", "귀속연도", F(9, True), LIGHT)
    put(ws, "C4", y, F(10, True, NAVY), None, AL_C, fmt="0")
    put(ws, "E4", "집계 기준일", F(9, True), LIGHT)
    put(ws, "F4", None, F(9), LIGHT)
    ws.merge_cells("E4:F4")
    put(ws, "G4", end_date, F(9, False, BLUE), INPUT_FILL, AL_C, fmt=FMT_DATE)
    ws["G4"].comment = Comment("마감된 연도는 12-31, 진행 중인 연도는 마지막 급여 반영일(예: 2026-11-30)을 입력합니다.", AUTHOR)
    put(ws, "I4", "경과율", F(9, True), LIGHT)
    put(ws, "J4", "=IFERROR($X$7/$X$6,0)", F(9, True, NAVY), None, AL_C, fmt="0.0%")
    ws["L4"].value = "노란 칸 = 입력  /  회색 칸 = 자동 계산(수정 금지)"
    ws["L4"].font = F(8.5, False, MUTED)
    # 인원 집계 (5~6행)
    labels = [("C", "지급인원"), ("D", "기초"), ("E", "입사"), ("F", "퇴사"), ("G", "휴직"),
              ("H", "기말"), ("I", "평균인원"), ("J", "인원검증")]
    put(ws, "B5", "인원", F(9, True, "FFFFFF"), NAVY)
    put(ws, "B6", "집계", F(9, True, "FFFFFF"), NAVY)
    fm = {"C": f"=COUNTA($D${ROW0}:$D${ROWN})", "D": f"=SUM($W${ROW0}:$W${ROWN})",
          "E": f"=SUM($X${ROW0}:$X${ROWN})", "F": f"=SUM($Y${ROW0}:$Y${ROWN})",
          "G": f"=SUM($Z${ROW0}:$Z${ROWN})", "H": f"=SUM($AA${ROW0}:$AA${ROWN})",
          "I": f"=SUM($AB${ROW0}:$AB${ROWN})",
          "J": '=IF($D$6+$E$6-$F$6=$H$6,"정상","확인필요")'}
    for col, lab in labels:
        put(ws, f"{col}5", lab, F(9, True), AUTO_FILL)
        put(ws, f"{col}6", fm[col], F(10, True, NAVY), None, AL_C,
            fmt=FMT_PPL if col == "I" else ("@" if col == "J" else FMT_INT))
    # 합계 (7행, 금액열 위)
    put(ws, "M7", "합계", F(9, True, "FFFFFF"), NAVY)
    for col in "NOPQRST":
        put(ws, f"{col}7", f"=SUM({col}{ROW0}:{col}{ROWN})", F(9, True, NAVY), "EEF3F7", AL_R, fmt=FMT_WON)
    # 그룹 헤더 (8행)
    groups = [("B8:F8", "인적사항 (입력)", NAVY), ("G8:J8", "인사 이동일자 (입력)", NAVY),
              ("K8:M8", "자동 구분", MUTED), ("N8:S8", "연간 지급액 (원, 입력)", NAVY),
              ("T8:T8", "자동", MUTED), ("U8:U8", "입력", NAVY),
              ("W8:AB8", "집계용 자동 계산 (수정 금지)", MUTED)]
    for rng, lab, col in groups:
        if rng.split(":")[0] == rng.split(":")[1]:
            put(ws, rng.split(":")[0], lab, F(9, True, "FFFFFF"), col)
        else:
            merge_put(ws, rng, lab, font=F(9, True, "FFFFFF"), fill_=col)
    heads = [("B", "No", 0), ("C", "사번", 1), ("D", "성명", 1), ("E", "부서", 1), ("F", "직급", 1),
             ("G", "입사일", 1), ("H", "퇴사일\n(최종근무일)", 1), ("I", "휴직\n시작일", 1), ("J", "휴직\n종료일", 1),
             ("K", "구분", 0), ("L", "재직\n개월", 0), ("M", "휴직\n개월", 0),
             ("N", "기본급", 1), ("O", "제수당\n(연장·직책 등)", 1), ("P", "상여금\n(정기·성과)", 1),
             ("Q", "퇴직급여\n(DC부담금·퇴직금)", 1), ("R", "4대보험\n사업주부담", 1), ("S", "복리후생비", 1),
             ("T", "인건비 합계", 0), ("U", "비고 (입사·퇴사·휴직 사유)", 1),
             ("W", "기초재직", 0), ("X", "입사", 0), ("Y", "퇴사", 0), ("Z", "휴직", 0),
             ("AA", "기말재직", 0), ("AB", "평균인원\n(FTE)", 0)]
    for col, lab, inp in heads:
        put(ws, f"{col}9", lab, F(9, True), INPUT_FILL if inp else AUTO_FILL)
    ws.row_dimensions[9].height = 34
    # 헬퍼 (W4:X7)
    helpers = [("적용기준일", f"=IF($G$4=\"\",DATE($C$4,12,31),MIN($G$4,DATE($C$4,12,31)))", FMT_DATE),
               ("연 시작일", "=DATE($C$4,1,1)", FMT_DATE),
               ("연간 일수", "=DATE($C$4,12,31)-DATE($C$4,1,1)+1", "0"),
               ("경과 일수", "=$X$4-$X$5+1", "0")]
    for i, (lab, fml, fmt) in enumerate(helpers):
        put(ws, f"W{4+i}", lab, F(8, False, MUTED), AUTO_FILL)
        put(ws, f"X{4+i}", fml, F(8, False, MUTED), None, AL_C, fmt=fmt)
    # 데이터 행
    for r in range(ROW0, ROWN + 1):
        d = f"$D{r}"
        st = f"MAX(IF($G{r}=\"\",$X$5,$G{r}),$X$5)"
        en = f"MIN(IF($H{r}=\"\",$X$4,$H{r}),$X$4)"
        f = {
            "B": f'=IF({d}="","",ROW()-{ROW0-1})',
            "K": (f'=IF({d}="","",IF(AND($X{r}=1,$Y{r}=1),"입사·퇴사",IF($X{r}=1,"입사",'
                  f'IF($Y{r}=1,"퇴사",IF($Z{r}=1,"휴직",IF($AB{r}=0,"정산","재직"))))))'),
            "L": f'=IF({d}="","",ROUND(MAX(0,{en}-{st}+1)/$X$6*12,1))',
            "M": (f'=IF({d}="","",IF($I{r}="",0,ROUND(MAX(0,MIN(IF($J{r}="",$X$4,$J{r}),{en})'
                  f'-MAX($I{r},{st})+1)/$X$6*12,1)))'),
            "T": f'=IF({d}="","",SUM($N{r}:$S{r}))',
            "W": f'=IF({d}="","",IF(AND(OR($G{r}="",$G{r}<$X$5),OR($H{r}="",$H{r}>=$X$5)),1,0))',
            "X": f'=IF({d}="","",IF($G{r}="",0,IF(AND($G{r}>=$X$5,$G{r}<=$X$4),1,0)))',
            "Y": f'=IF({d}="","",IF($H{r}="",0,IF(AND($H{r}>=$X$5,$H{r}<=$X$4),1,0)))',
            "Z": f'=IF({d}="","",IF($M{r}>0,1,0))',
            "AA": f'=IF({d}="","",IF(AND(OR($G{r}="",$G{r}<=$X$4),OR($H{r}="",$H{r}>$X$4)),1,0))',
            "AB": f'=IF({d}="","",ROUND(MAX(0,{en}-{st}+1)/$X$7,4))',
        }
        fmts = {"B": "0", "K": "@", "L": FMT_M, "M": FMT_M, "T": FMT_WON,
                "W": "0", "X": "0", "Y": "0", "Z": "0", "AA": "0", "AB": "0.000"}
        for col, fml in f.items():
            c = ws[f"{col}{r}"]
            c.value = fml
            c.font = F(9, col == "T", INK if col in "BKLMT" else MUTED)
            c.alignment = AL_R if col == "T" else AL_C
            c.border = BORDER
            c.number_format = fmts[col]
        for col in ["C", "D", "E", "F", "G", "H", "I", "J", "N", "O", "P", "Q", "R", "S", "U"]:
            c = ws[f"{col}{r}"]
            c.font = F(9)
            c.border = BORDER
            c.alignment = AL_L if col == "U" else (AL_R if col in "NOPQRS" else AL_C)
            if col in "GHIJ":
                c.number_format = FMT_DATE
            elif col in "NOPQRS":
                c.number_format = FMT_WON
        ws.row_dimensions[r].height = 18
    # 데이터 기입
    for i, row in enumerate(rows or []):
        r = ROW0 + i
        vals = {"C": row["id"], "D": row["name"], "E": row["dept"], "F": row["grade"],
                "G": row["hire"], "H": row["exit"], "I": row["ls"], "J": row["le"],
                "N": row["base"], "O": row["allow"], "P": row["bonus"], "Q": row["ret"],
                "R": row["ins"], "S": row["wel"], "U": row["note"] or None}
        for col, v in vals.items():
            if v is not None:
                ws[f"{col}{r}"].value = v
    # 입력 검증
    dv_d = DataValidation(type="list", formula1="=설정!$D$5:$D$24", allow_blank=True,
                          showErrorMessage=True, errorStyle="warning", errorTitle="부서 확인",
                          error="설정 시트의 부서 목록에서 선택하세요.")
    dv_g = DataValidation(type="list", formula1="=설정!$F$5:$F$16", allow_blank=True,
                          showErrorMessage=True, errorStyle="warning", errorTitle="직급 확인",
                          error="설정 시트의 직급 목록에서 선택하세요.")
    dv_dt = DataValidation(type="date", operator="between", formula1="DATE(1980,1,1)",
                           formula2="DATE(2099,12,31)", allow_blank=True, showErrorMessage=True,
                           errorTitle="날짜 확인", error="날짜(예: 2024-03-02) 형식으로 입력하세요.")
    dv_ed = DataValidation(type="date", operator="between", formula1=f"DATE({y},1,1)",
                           formula2=f"DATE({y},12,31)", allow_blank=True, showErrorMessage=True,
                           errorTitle="기준일 확인", error=f"{y}년 안의 날짜를 입력하세요.")
    for dv in (dv_d, dv_g, dv_dt, dv_ed):
        ws.add_data_validation(dv)
    dv_d.add(f"E{ROW0}:E{ROWN}")
    dv_g.add(f"F{ROW0}:F{ROWN}")
    dv_dt.add(f"G{ROW0}:J{ROWN}")
    dv_ed.add("G4")
    # 구분 색상 (차트 팔레트의 연한 톤)
    tints = {"입사": "E3F4F5", "퇴사": "FCEFDD", "입사·퇴사": "FCEFDD", "휴직": "EEE9F8", "정산": "EDF6E5"}
    for k, col in tints.items():
        ws.conditional_formatting.add(
            f"K{ROW0}:K{ROWN}", FormulaRule(formula=[f'$K{ROW0}="{k}"'], fill=fill(col)))
    ws.conditional_formatting.add(
        "J6", FormulaRule(formula=['$J$6="확인필요"'], font=Font(name=FONT, bold=True, color="C00000")))
    ws.freeze_panes = f"E{ROW0}"
    ws.auto_filter.ref = f"B9:AB{ROWN}"
    ws.print_title_rows = "8:9"
    ws.print_area = f"A1:U{ROWN}"


# ---------------------------------------------------------------- 연도별취합
SUM_ROWS = {}   # 표별 연도 행 위치


def build_summary(ws, pm):
    widths = {"B": 10}
    for i in range(3, 23):
        widths[CL(i)] = 15.5
    sheet_base(ws, "연도별 인건비 계획 대비 실적 취합 (2022~2026)",
               "모든 칸은 자동 계산입니다. 진행 중인 연도는 '비교 계획 = 연간 계획 × 경과율'로 기준일까지 안분해 비교합니다.",
               widths, info_col="T")
    P = lambda y, key: f"인건비계획!${PLAN_COL[y]}${pm[key]}"

    def table(top, title, groups, total_kind, note=None):
        """groups: [(group_label or None, [(sub_label, fn(y,r,prev_r)->formula, fmt, total)])]"""
        ws[f"B{top}"].value = title
        ws[f"B{top}"].font = F(11, True, NAVY)
        ws[f"B{top}"].alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[top].height = 22
        if note:
            ws[f"F{top}"].value = note
            ws[f"F{top}"].font = F(8.5, False, MUTED)
        h1, h2 = top + 1, top + 2
        merge_put(ws, f"B{h1}:B{h2}", "연도", font=F(9, True, "FFFFFF"), fill_=NAVY)
        col = 3
        cols = []
        for glabel, subs in groups:
            c0 = col
            for sub in subs:
                cols.append((col, sub))
                col += 1
            if glabel is None:
                for k in range(c0, col):
                    merge_put(ws, f"{CL(k)}{h1}:{CL(k)}{h2}", cols[k - 3][1][0],
                              font=F(9, True, "FFFFFF"), fill_=NAVY)
            else:
                if col - c0 > 1:
                    merge_put(ws, f"{CL(c0)}{h1}:{CL(col-1)}{h1}", glabel,
                              font=F(9, True, "FFFFFF"), fill_=NAVY)
                else:
                    put(ws, f"{CL(c0)}{h1}", glabel, F(9, True, "FFFFFF"), NAVY)
                for k in range(c0, col):
                    put(ws, f"{CL(k)}{h2}", cols[k - 3][1][0], F(9, True), AUTO_FILL)
        ws.row_dimensions[h1].height = 20
        ws.row_dimensions[h2].height = 30
        r0 = h2 + 1
        for i, y in enumerate(YEARS):
            r = r0 + i
            put(ws, f"B{r}", y, F(9, True), LIGHT, fmt=FMT_YEAR)
            for k, (lab, fn, fmt, tot) in cols:
                put(ws, f"{CL(k)}{r}", fn(y, r, r - 1 if i else None), F(9), None, AL_R, fmt=fmt)
            ws.row_dimensions[r].height = 19
        rt = r0 + len(YEARS)
        put(ws, f"B{rt}", total_kind, F(9, True, "FFFFFF"), NAVY2)
        for k, (lab, fn, fmt, tot) in cols:
            L = CL(k)
            if tot == "sum":
                v = f"=SUM({L}{r0}:{L}{rt-1})"
            elif callable(tot):
                v = tot(rt, r0)
            else:
                v = tot
            put(ws, f"{L}{rt}", v, F(9, True, NAVY), "EEF3F7", AL_R, fmt=fmt)
        ws.row_dimensions[rt].height = 20
        return r0

    # ① 인건비 총괄
    t1 = table(5, "① 인건비 총괄 — 계획 대비 실적", [(None, [
        ("집계 기준일", lambda y, r, p: f"={SR(y)}$X$4", FMT_DATE, ""),
        ("경과율", lambda y, r, p: f"={SR(y)}$J$4", "0.0%", ""),
        ("연간 계획\n(A)", lambda y, r, p: f"={P(y, 'b_total')}", FMT_WON, "sum"),
        ("비교 계획\n(B = A × 경과율)", lambda y, r, p: f"=E{r}*D{r}", FMT_WON, "sum"),
        ("실제 지급액\n(C)", lambda y, r, p: f"={SR(y)}$T$7", FMT_WON, "sum"),
        ("차이\n(C − B)", lambda y, r, p: f"=G{r}-F{r}", FMT_DIFF_WON, "sum"),
        ("집행률\n(C ÷ B)", lambda y, r, p: f"=IFERROR(G{r}/F{r},0)", FMT_PCT,
         lambda rt, r0: f"=IFERROR(G{rt}/F{rt},0)"),
        ("연간 계획 대비\n진척률 (C ÷ A)", lambda y, r, p: f"=IFERROR(G{r}/E{r},0)", FMT_PCT,
         lambda rt, r0: f"=IFERROR(G{rt}/E{rt},0)"),
        ("실적 전년비\n(연환산)", lambda y, r, p: (f"=IFERROR((G{r}/D{r})/(G{p}/D{p})-1,0)" if p else "-"),
         FMT_PCT, ""),
    ])], "5개년 합계")
    SUM_ROWS["t1"] = t1

    # ② 인원
    t2 = table(15, "② 인원 — 계획 대비 실적 (입사 · 퇴사 · 휴직)", [
        ("기초 인원", [("계획", lambda y, r, p: f"={P(y, 'base')}", FMT_INT, ""),
                    ("실적", lambda y, r, p: f"={SR(y)}$D$6", FMT_INT, "")]),
        ("입사", [("계획", lambda y, r, p: f"={P(y, 'hire')}", FMT_INT, "sum"),
                ("실적", lambda y, r, p: f"={SR(y)}$E$6", FMT_INT, "sum"),
                ("차이", lambda y, r, p: f"=F{r}-E{r}", FMT_DIFF_INT, "sum")]),
        ("퇴사", [("계획", lambda y, r, p: f"={P(y, 'exit')}", FMT_INT, "sum"),
                ("실적", lambda y, r, p: f"={SR(y)}$F$6", FMT_INT, "sum"),
                ("차이", lambda y, r, p: f"=I{r}-H{r}", FMT_DIFF_INT, "sum")]),
        ("휴직", [("계획", lambda y, r, p: f"={P(y, 'leave_n')}", FMT_INT, "sum"),
                ("실적", lambda y, r, p: f"={SR(y)}$G$6", FMT_INT, "sum")]),
        ("기말 인원", [("계획", lambda y, r, p: f"={P(y, 'end')}", FMT_INT, ""),
                    ("실적", lambda y, r, p: f"={SR(y)}$H$6", FMT_INT, ""),
                    ("차이", lambda y, r, p: f"=N{r}-M{r}", FMT_DIFF_INT, "")]),
        ("평균 인원", [("계획", lambda y, r, p: f"={P(y, 'avg')}", FMT_PPL, ""),
                    ("실적(FTE)", lambda y, r, p: f"={SR(y)}$I$6", FMT_PPL, "")]),
        ("지표", [("지급 대상자\n(명단 인원)", lambda y, r, p: f"={SR(y)}$C$6", FMT_INT, ""),
                ("입사 달성률", lambda y, r, p: f"=IFERROR(F{r}/E{r},0)", FMT_PCT,
                 lambda rt, r0: f"=IFERROR(F{rt}/E{rt},0)"),
                ("퇴사율\n(퇴사÷평균인원)", lambda y, r, p: f"=IFERROR(I{r}/Q{r},0)", FMT_PCT, "")]),
    ], "5개년 합계", note="※ 2026년 계획은 연간 기준, 실적은 집계 기준일까지")
    SUM_ROWS["t2"] = t2

    # ③ 항목별
    items = [("기본급+제수당", "b_pay", "N7+{s}O7"), ("상여금", "b_bonus", "P7"),
             ("퇴직급여", "b_ret", "Q7"), ("4대보험 사업주부담", "b_ins", "R7"),
             ("복리후생비", "b_wel", "S7")]
    grp = []
    for idx, (lab, key, act) in enumerate(items):
        cp = CL(3 + idx * 3)
        ca = CL(4 + idx * 3)
        grp.append((lab, [
            ("비교 계획", (lambda key: lambda y, r, p: f"={P(y, key)}*{SR(y)}$J$4")(key), FMT_WON, "sum"),
            ("실적", (lambda act: lambda y, r, p: "=" + SR(y) + act.format(s=SR(y)))(act), FMT_WON, "sum"),
            ("집행률", (lambda cp, ca: lambda y, r, p: f"=IFERROR({ca}{r}/{cp}{r},0)")(cp, ca), FMT_PCT,
             (lambda cp, ca: lambda rt, r0: f"=IFERROR({ca}{rt}/{cp}{rt},0)")(cp, ca)),
        ]))
    t3 = table(26, "③ 항목별 — 계획 대비 실적", grp, "5개년 합계",
               note="※ 비교 계획 = 인건비계획 항목별 금액 × 경과율 (단, 조정액은 총괄표에만 반영)")
    SUM_ROWS["t3"] = t3

    # ④ 차이 원인
    T1 = lambda col, r: f"{col}{t1 + (r - t4_r0[0])}"
    t4_r0 = [37 + 3]
    t4 = table(37, "④ 차이 원인 분석 — 인원 효과 vs 1인당 단가 효과", [(None, [
        ("비교 계획", lambda y, r, p: f"={T1('F', r)}", FMT_WON, "sum"),
        ("실제 지급액", lambda y, r, p: f"={T1('G', r)}", FMT_WON, "sum"),
        ("총 차이", lambda y, r, p: f"=D{r}-C{r}", FMT_DIFF_WON, "sum"),
        ("계획\n평균 인원", lambda y, r, p: f"={P(y, 'avg')}", FMT_PPL, ""),
        ("실적\n평균 인원(FTE)", lambda y, r, p: f"={SR(y)}$I$6", FMT_PPL, ""),
        ("계획 1인당\n(기간)", lambda y, r, p: f"=IFERROR(C{r}/F{r},0)", FMT_WON, ""),
        ("실적 1인당\n(기간)", lambda y, r, p: f"=IFERROR(D{r}/G{r},0)", FMT_WON, ""),
        ("인원 효과\n(인원차 × 계획단가)", lambda y, r, p: f"=(G{r}-F{r})*H{r}", FMT_DIFF_WON, "sum"),
        ("단가 효과\n(단가차 × 실적인원)", lambda y, r, p: f"=(I{r}-H{r})*G{r}", FMT_DIFF_WON, "sum"),
        ("검증", lambda y, r, p: f'=IF(ABS(J{r}+K{r}-E{r})<1,"일치","확인")', "@", ""),
        ("계획 1인당\n(연간)", lambda y, r, p: f"=IFERROR(H{r}/{T1('D', r)},0)", FMT_WON, ""),
        ("실적 1인당\n(연환산)", lambda y, r, p: f"=IFERROR(I{r}/{T1('D', r)},0)", FMT_WON, ""),
    ])], "5개년 합계")
    SUM_ROWS["t4"] = t4

    # ⑤ 구분별
    rng = lambda y: (f"{SR(y)}$K${ROW0}:$K${ROWN}", f"{SR(y)}$T${ROW0}:$T${ROWN}")

    def cnt(k):
        def fn(y, r, p):
            kr, _ = rng(y)
            if k == "퇴사":
                return f'=COUNTIF({kr},"퇴사")+COUNTIF({kr},"입사·퇴사")'
            return f'=COUNTIF({kr},"{k}")'
        return fn

    def amt(k):
        def fn(y, r, p):
            kr, tr = rng(y)
            if k == "퇴사":
                return f'=SUMIF({kr},"퇴사",{tr})+SUMIF({kr},"입사·퇴사",{tr})'
            return f'=SUMIF({kr},"{k}",{tr})'
        return fn
    cats = [("재직", "재직"), ("입사", "입사"), ("퇴사 (입사·퇴사 포함)", "퇴사"), ("휴직", "휴직"),
            ("정산 (전년 퇴사자)", "정산")]
    grp = [(lab, [("인원", cnt(k), FMT_INT, "sum"), ("지급액", amt(k), FMT_WON, "sum")]) for lab, k in cats]
    grp.append(("합계", [("인원", lambda y, r, p: f"=C{r}+E{r}+G{r}+I{r}+K{r}", FMT_INT, "sum"),
                         ("지급액", lambda y, r, p: f"=D{r}+F{r}+H{r}+J{r}+L{r}", FMT_WON, "sum"),
                         ("검증\n(=실제 지급액)", lambda y, r, p: f'=IF(ABS(N{r}-{SR(y)}$T$7)<1,"일치","확인")', "@", "")]))
    t5 = table(48, "⑤ 인원 구분별 실제 지급액 — 입사·퇴사·휴직이 인건비에 반영된 내역", grp, "5개년 합계")
    SUM_ROWS["t5"] = t5

    notes = ["[산정 기준]",
             "· 기초 인원: 1월 1일 현재 재직 (입사일 < 1/1, 퇴사일 ≥ 1/1)   · 기말 인원: 집계 기준일 현재 재직 (퇴사일 > 기준일)   · 퇴사일은 최종 근무일 기준",
             "· 평균 인원(FTE): 개인별 재직일수 ÷ 경과일수의 합계 — 연중 입사·퇴사자는 재직 기간만큼만 인원으로 반영",
             "· 인원 효과 = (실적 평균인원 − 계획 평균인원) × 계획 1인당,   단가 효과 = (실적 1인당 − 계획 1인당) × 실적 평균인원  →  두 효과의 합 = 총 차이",
             f"· 작성·관리: {AUTHOR}  |  {COPYRIGHT}"]
    for i, t in enumerate(notes):
        c = ws[f"B{58+i}"]
        c.value = t
        c.font = F(8.5, i == 0, MUTED)
    ws.freeze_panes = "C5"
    ws.print_area = "A1:U62"


# ---------------------------------------------------------------- 대시보드
def build_dashboard(ws):
    widths = {CL(i): 9.6 for i in range(2, 18)}
    widths.update({"R": 3, "S": 3, "T": 9})
    for i in range(21, 39):
        widths[CL(i)] = 10.5
    sheet_base(ws, "인건비 계획 대비 실적 대시보드",
               "조회 연도를 선택하면 상단 지표가 바뀝니다. 차트는 5개년 전체 추이입니다 (금액 단위: 백만원).",
               widths, info_col="Q")
    s1, s2, s4, s5 = SUM_ROWS["t1"], SUM_ROWS["t2"], SUM_ROWS["t4"], SUM_ROWS["t5"]
    rng = lambda col, r0: f"연도별취합!${col}${r0}:${col}${r0+4}"
    put(ws, "B4", "조회 연도", F(9, True, "FFFFFF"), NAVY)
    put(ws, "C4", 2026, F(11, True, BLUE), INPUT_FILL, fmt=FMT_YEAR)
    dv = DataValidation(type="list", formula1="=설정!$B$5:$B$9", allow_blank=False)
    ws.add_data_validation(dv)
    dv.add("C4")
    ws["E4"].value = "◀ 2022~2026년 중 선택"
    ws["E4"].font = F(8.5, False, MUTED)
    put(ws, "G4", "집계 기준일", F(9, True), LIGHT)
    put(ws, "H4", None, F(9), LIGHT)
    ws.merge_cells("G4:H4")
    M = lambda col, r0: f"INDEX({rng(col, r0)},MATCH($C$4,{rng('B', r0)},0))"
    put(ws, "I4", f"={M('C', s1)}", F(9, True, NAVY), fmt=FMT_DATE)
    put(ws, "J4", None, F(9))
    ws.merge_cells("I4:J4")
    cards = [
        ("계획 (기간 안분)", f"={M('F', s1)}/1000000", '#,##0',
         f'="연간 계획 "&TEXT({M("E", s1)}/1000000,"#,##0")&"백만원"'),
        ("실제 지급액", f"={M('G', s1)}/1000000", '#,##0',
         f'="연간 계획 대비 "&TEXT({M("J", s1)},"0.0%")'),
        ("차이 (실적−계획)", f"={M('H', s1)}/1000000", '+#,##0;[Red]-#,##0;0',
         f'=IF({M("H", s1)}>=0,"계획 초과","계획 미달")'),
        ("집행률", f"={M('I', s1)}", '0.0%', '="실제 지급액 ÷ 비교 계획"'),
        ("입사 (실적)", f"={M('F', s2)}", '0"명"',
         f'="계획 "&TEXT({M("E", s2)},"0")&"명 · 차이 "&TEXT({M("G", s2)},"+0;-0;0")'),
        ("퇴사 (실적)", f"={M('I', s2)}", '0"명"',
         f'="계획 "&TEXT({M("H", s2)},"0")&"명 · 차이 "&TEXT({M("J", s2)},"+0;-0;0")'),
        ("기말 인원 (실적)", f"={M('N', s2)}", '0"명"',
         f'="계획 "&TEXT({M("M", s2)},"0")&"명 · 차이 "&TEXT({M("O", s2)},"+0;-0;0")'),
        ("1인당 인건비 (연환산)", f"={M('N', s4)}/1000000", '#,##0.0',
         f'="계획 "&TEXT({M("M", s4)}/1000000,"#,##0.0")&"백만원"'),
    ]
    for i, (lab, v, fmt, sub) in enumerate(cards):
        c0, c1 = CL(2 + i * 2), CL(3 + i * 2)
        merge_put(ws, f"{c0}6:{c1}6", lab, font=F(9, True, MUTED), fill_=LIGHT, align=AL_L)
        merge_put(ws, f"{c0}7:{c1}7", v, font=F(18, True, NAVY), align=AL_L)
        ws[f"{c0}7"].number_format = fmt
        merge_put(ws, f"{c0}8:{c1}8", sub, font=F(8.5, False, MUTED), align=AL_L)
    ws.row_dimensions[6].height = 20
    ws.row_dimensions[7].height = 34
    ws.row_dimensions[8].height = 18
    tot = s1 + 5
    tot2 = s2 + 5
    put(ws, "B10", "5개년 누계", F(9, True, "FFFFFF"), NAVY2)
    put(ws, "C10", None, F(9), NAVY2)
    ws.merge_cells("B10:C10")
    strip = [("D10", "계획(안분) 합계", f"=연도별취합!$F${tot}/1000000", '#,##0"백만원"'),
             ("G10", "실적 합계", f"=연도별취합!$G${tot}/1000000", '#,##0"백만원"'),
             ("J10", "누적 집행률", f"=연도별취합!$I${tot}", '0.0%'),
             ("M10", "입사·퇴사 누계 (실적)", f'=TEXT(연도별취합!$F${tot2},"0")&"명 / "&TEXT(연도별취합!$I${tot2},"0")&"명"', '@')]
    for ref, lab, v, fmt in strip:
        col = ws[ref].column
        put(ws, ref, lab, F(9, True, MUTED), LIGHT, AL_L)
        merge_put(ws, f"{CL(col+1)}10:{CL(col+2)}10", v, font=F(11, True, NAVY), align=AL_L)
        ws[f"{CL(col+1)}10"].number_format = fmt
    ws.row_dimensions[10].height = 24
    # 차트 데이터 (T~AL)
    put(ws, "T4", "차트 데이터 (자동 · 금액 백만원)", F(9, True, NAVY), None, AL_L, border=False)
    hdr = ["연도", "계획(안분)", "실적", "집행률", "입사 계획", "입사 실적", "퇴사 계획", "퇴사 실적",
           "기말 계획", "기말 실적", "재직", "입사", "퇴사", "휴직", "정산", "인원 효과", "단가 효과",
           "1인당 계획(연)", "1인당 실적(연환산)"]
    for j, h in enumerate(hdr):
        put(ws, f"{CL(20+j)}5", h, F(8.5, True), AUTO_FILL)
    for i, y in enumerate(YEARS):
        r = 6 + i
        a, b, d, e = s1 + i, s2 + i, s4 + i, s5 + i
        vals = [f"{y}년",
                f"=연도별취합!F{a}/1000000", f"=연도별취합!G{a}/1000000", f"=연도별취합!I{a}",
                f"=연도별취합!E{b}", f"=연도별취합!F{b}", f"=연도별취합!H{b}", f"=연도별취합!I{b}",
                f"=연도별취합!M{b}", f"=연도별취합!N{b}",
                f"=연도별취합!D{e}/1000000", f"=연도별취합!F{e}/1000000", f"=연도별취합!H{e}/1000000",
                f"=연도별취합!J{e}/1000000", f"=연도별취합!L{e}/1000000",
                f"=연도별취합!J{d}/1000000", f"=연도별취합!K{d}/1000000",
                f"=연도별취합!M{d}/1000000", f"=연도별취합!N{d}/1000000"]
        fm = ["@", "#,##0", "#,##0", "0.0%", "0", "0", "0", "0", "0", "0",
              "#,##0", "#,##0", "#,##0", "#,##0", "#,##0", "+#,##0;-#,##0;0", "+#,##0;-#,##0;0",
              "#,##0.0", "#,##0.0"]
        for j, v in enumerate(vals):
            put(ws, f"{CL(20+j)}{r}", v, F(8.5), None, AL_R if j else AL_C, fmt=fm[j])

    def cref(j):
        return Reference(ws, min_col=20 + j, min_row=5, max_row=10)
    cats = Reference(ws, min_col=20, min_row=6, max_row=10)

    def txt(sz=900, color=MUTED, b=False):
        cp = CharacterProperties(latin=DFont(typeface=FONT), ea=DFont(typeface=FONT),
                                 sz=sz, b=b, solidFill=color)
        return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])

    def finish(ch, yfmt="#,##0", legend=True):
        ch.roundedCorners = False
        ch.style = 2
        ch.width, ch.height = 15.2, 7.4
        ch.x_axis.delete = False
        ch.y_axis.delete = False
        ch.y_axis.number_format = yfmt
        from openpyxl.chart.axis import ChartLines
        ch.y_axis.majorGridlines = ChartLines()
        ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="E1E6E9"))
        ch.y_axis.spPr = GraphicalProperties(ln=LineProperties(noFill=True))
        ch.x_axis.spPr = GraphicalProperties(ln=LineProperties(solidFill="C3CBD1"))
        ch.x_axis.txPr = txt()
        ch.y_axis.txPr = txt()
        ch.x_axis.majorTickMark = "none"
        ch.y_axis.majorTickMark = "none"
        ch.x_axis.tickLblPos = "low"
        if legend:
            ch.legend.position = "t"
            ch.legend.overlay = False
            ch.legend.txPr = txt()
        else:
            ch.legend = None

    def labels(ch, fmt="#,##0", pos="outEnd"):
        ch.dataLabels = DataLabelList()
        for k in ("showLegendKey", "showCatName", "showSerName", "showPercent", "showBubbleSize"):
            setattr(ch.dataLabels, k, False)
        ch.dataLabels.showVal = True
        ch.dataLabels.numFmt = fmt
        ch.dataLabels.position = pos
        ch.dataLabels.txPr = txt(800, INK)

    def bars(cols, colors, stacked=False, yfmt="#,##0", lab=True, labfmt="#,##0"):
        ch = BarChart()
        ch.type = "col"
        ch.grouping = "stacked" if stacked else "clustered"
        ch.overlap = 100 if stacked else -8
        ch.gapWidth = 70 if stacked else 90
        for j in cols:
            ch.add_data(cref(j), titles_from_data=True)
        ch.set_categories(cats)
        for s, colr in zip(ch.series, colors):
            s.graphicalProperties.solidFill = colr
            s.graphicalProperties.line.solidFill = "FFFFFF"
            s.graphicalProperties.line.width = 12700 if stacked else 0
            if not stacked:
                s.graphicalProperties.line.noFill = True
        finish(ch, yfmt)
        if lab:
            labels(ch, labfmt, "ctr" if stacked else "outEnd")
        return ch

    def lines(cols, colors, yfmt="#,##0", legend=True, labfmt="#,##0"):
        ch = LineChart()
        for j in cols:
            ch.add_data(cref(j), titles_from_data=True)
        ch.set_categories(cats)
        for s, colr in zip(ch.series, colors):
            s.smooth = False
            s.graphicalProperties.line.solidFill = colr
            s.graphicalProperties.line.width = 28575
            s.marker.symbol = "circle"
            s.marker.size = 7
            s.marker.graphicalProperties = GraphicalProperties(solidFill=colr)
            s.marker.graphicalProperties.line.solidFill = "FFFFFF"
        finish(ch, yfmt, legend)
        labels(ch, labfmt, "t")
        return ch

    charts = [
        ("① 연도별 인건비 — 계획 vs 실적 (백만원)", bars([1, 2], [S_TEAL, S_NAVY])),
        ("② 연도별 집행률 (실적 ÷ 비교 계획)", lines([3], [S_NAVY], "0%", False, "0.0%")),
        ("③ 입사 — 계획 vs 실적 (명)", bars([4, 5], [S_TEAL, S_NAVY], yfmt="0", labfmt="0")),
        ("④ 퇴사 — 계획 vs 실적 (명)", bars([6, 7], [S_TEAL, S_NAVY], yfmt="0", labfmt="0")),
        ("⑤ 기말 인원 — 계획 vs 실적 (명)", lines([8, 9], [S_TEAL, S_NAVY], "0", True, "0")),
        ("⑥ 인원 구분별 실제 지급액 (백만원)", bars([10, 11, 12, 13, 14], [S_NAVY, S_TEAL, S_AMBER, S_VIOLET, S_LIME],
                                           stacked=True, lab=False)),
        ("⑦ 차이 원인 — 인원 효과 vs 단가 효과 (백만원)", bars([15, 16], [S_NAVY, S_AMBER], yfmt="#,##0",
                                                  labfmt="+#,##0;-#,##0;0")),
        ("⑧ 1인당 인건비 — 계획 vs 실적 (연환산, 백만원)", lines([17, 18], [S_TEAL, S_NAVY], "#,##0", True, "#,##0.0")),
    ]
    for k, (title, ch) in enumerate(charts):
        row = 13 + (k // 2) * 17
        col = "B" if k % 2 == 0 else "J"
        cp = CharacterProperties(latin=DFont(typeface=FONT), ea=DFont(typeface=FONT),
                                 sz=1050, b=True, solidFill=NAVY)
        para = Paragraph(pPr=ParagraphProperties(defRPr=cp), r=[RegularTextRun(rPr=cp, t=title)])
        ch.title = Title(tx=Text(rich=RichText(p=[para])), overlay=False)
        ch.height = 8.0
        ws.add_chart(ch, f"{col}{row}")
    ws["B81"].value = f"작성·관리: {AUTHOR}  |  {COPYRIGHT}  |  원천: 연도별취합 → 인건비계획 · 연도별 지급명단"
    ws["B81"].font = F(8, False, MUTED)
    ws.print_area = "A1:Q81"


# ---------------------------------------------------------------- HOME
def build_home(ws, sample):
    sheet_base(ws, "인건비 계획 대비 실적 관리 (2022~2026)",
               "SSLM · 에스에스엘엠(주) 경영지원 — 연도별 예상(계획) 금액과 실제 지급액 비교, 입사·퇴사·휴직 반영 현황 관리",
               {"B": 16, "C": 26, "D": 18, "E": 16, "F": 16, "G": 16, "H": 30}, info_col="H")
    r = 5
    ws[f"B{r}"].value = "문서 정보"
    ws[f"B{r}"].font = F(11, True, NAVY)
    info = [("문서명", "인건비 계획 대비 실적 관리 (2022~2026)"),
            ("작성자", AUTHOR), ("사용자", AUTHOR), ("최종 수정자", AUTHOR),
            ("작성일", TODAY), ("버전", "v1.0" + (" (예시 데이터 포함)" if sample else " (입력 양식)")),
            ("저작권", COPYRIGHT)]
    for i, (k, v) in enumerate(info):
        put(ws, f"B{r+1+i}", k, F(9, True), LIGHT, AL_C)
        merge_put(ws, f"C{r+1+i}:E{r+1+i}", v, font=F(9), align=AL_L)
        if isinstance(v, dt.date):
            ws[f"C{r+1+i}"].number_format = FMT_DATE
    if sample:
        c = ws["F6"]
        c.value = "※ 이 파일의 인원·금액은 화면 구성 확인용 예시(가상) 데이터입니다.\n실제 사용은 '입력양식' 파일을 사용하거나 각 지급명단·계획 입력값을 지우고 입력하세요."
        c.font = F(9, True, "C00000")
        c.alignment = AL_L
        ws.merge_cells("F6:H8")
    r = 14
    ws[f"B{r}"].value = "시트 구성 (클릭하면 이동)"
    ws[f"B{r}"].font = F(11, True, NAVY)
    put(ws, f"B{r+1}", "시트", F(9, True, "FFFFFF"), NAVY)
    merge_put(ws, f"C{r+1}:F{r+1}", "용도", font=F(9, True, "FFFFFF"), fill_=NAVY)
    put(ws, f"G{r+1}", "입력", F(9, True, "FFFFFF"), NAVY)
    sheets = [("대시보드", "연도 선택형 핵심 지표 + 8종 차트 (사장님 보고용 요약)", "연도 선택"),
              ("연도별취합", "5개년 계획 대비 실적 · 인원 · 항목별 · 차이 원인 · 구분별 지급액 취합", "자동"),
              ("인건비계획", "연도별 계획 인원·단가·요율 → 예상(계획) 금액 자동 산출", "입력"),
              *[(SN(y), f"{y}년 지급 대상 인원 전원 명단 및 연간 지급액", "입력") for y in YEARS],
              ("설정", "부서·직급 목록, 구분 정의", "필요 시")]
    for i, (s, u, k) in enumerate(sheets):
        rr = r + 2 + i
        c = put(ws, f"B{rr}", s, F(9, True, "1F5FA8"), None, AL_L)
        c.hyperlink = Hyperlink(ref=f"B{rr}", location=f"'{s}'!A1", display=s)
        merge_put(ws, f"C{rr}:F{rr}", u, font=F(9), align=AL_L)
        put(ws, f"G{rr}", k, F(9, k == "입력", BLUE if k == "입력" else MUTED))
    r = r + 2 + len(sheets) + 1
    ws[f"B{r}"].value = "작성 순서"
    ws[f"B{r}"].font = F(11, True, NAVY)
    steps = ["① 인건비계획: 연도별 기초·입사·퇴사·휴직 계획 인원과 1인당 단가·상여율·요율을 입력 → 연간 계획(예상 금액) 자동 산출",
             "② 연도별 지급명단: 해당 연도에 지급된 인원 전원(재직·입사·퇴사·휴직·전년 퇴사자 정산)을 급여대장 기준으로 입력",
             "   - 진행 중인 연도는 상단 '집계 기준일'에 마지막 급여 반영일 입력 (예: 2026-11-30) → 계획을 기간 안분해 비교",
             "③ 각 지급명단 상단 '인원검증'이 '정상'(기초+입사−퇴사=기말)인지, 연도별취합의 '검증' 열이 '일치'인지 확인",
             "④ 대시보드에서 연도 선택 후 확인 → PPT 보고서 반영 (차트는 엑셀 대시보드에서 복사하거나 PPT 차트 '데이터 편집' 사용)"]
    for i, s in enumerate(steps):
        c = ws[f"B{r+1+i}"]
        c.value = s
        c.font = F(9)
    r = r + 2 + len(steps)
    ws[f"B{r}"].value = "입력 규칙 (범례)"
    ws[f"B{r}"].font = F(11, True, NAVY)
    put(ws, f"B{r+1}", "123", F(9, False, BLUE), INPUT_FILL)
    merge_put(ws, f"C{r+1}:F{r+1}", "파란 글씨 · 노란 칸 = 직접 입력하는 칸 (지급명단은 노란 헤더 열이 입력 열)", font=F(9), align=AL_L)
    put(ws, f"B{r+2}", "수식", F(9), AUTO_FILL)
    merge_put(ws, f"C{r+2}:F{r+2}", "검정 글씨 · 회색 헤더 = 자동 계산 (수식 — 덮어쓰지 마세요)", font=F(9), align=AL_L)
    put(ws, f"B{r+3}", "행 추가", F(9, True), LIGHT)
    merge_put(ws, f"C{r+3}:F{r+3}", f"지급명단은 연도별 {ROWN-ROW0+1}명까지 수식이 준비되어 있습니다. 초과 시 마지막 데이터 행 위에서 '행 삽입' 후 수식 행을 복사하세요.",
              font=F(9), align=AL_L)
    r = r + 5
    ws[f"B{r}"].value = "지급명단 입력 예시 (1행)"
    ws[f"B{r}"].font = F(11, True, NAVY)
    ex_h = ["사번", "성명", "부서", "직급", "입사일", "퇴사일", "기본급(연)"]
    ex_v = ["S24007", "홍길동", "생산1팀", "사원", dt.date(2024, 3, 4), "(재직 중 공란)", 29_450_000]
    for j, (h, v) in enumerate(zip(ex_h, ex_v)):
        col = CL(2 + j)
        put(ws, f"{col}{r+1}", h, F(9, True), INPUT_FILL)
        put(ws, f"{col}{r+2}", v, F(9, False, MUTED if j == 5 else INK), None, AL_C,
            fmt=FMT_DATE if isinstance(v, dt.date) else (FMT_WON if isinstance(v, int) else None))
    ws[f"B{r+3}"].value = "※ 금액은 해당 연도 귀속 지급 총액(원), 날짜는 yyyy-mm-dd. 퇴사일·휴직일이 없으면 비워 둡니다. 예시는 실존 인물이 아닙니다."
    ws[f"B{r+3}"].font = F(8.5, False, MUTED)
    r = r + 5
    ws[f"B{r}"].value = "수정 이력 (원본 보존 · 증빙)"
    ws[f"B{r}"].font = F(11, True, NAVY)
    for j, h in enumerate(["일자", "버전", "변경 내용", "", "", "", "수정자"]):
        if h:
            put(ws, f"{CL(2+j)}{r+1}", h, F(9, True, "FFFFFF"), NAVY)
    ws.merge_cells(f"D{r+1}:G{r+1}")
    put(ws, f"B{r+2}", TODAY, F(9), fmt=FMT_DATE)
    put(ws, f"C{r+2}", "v1.0", F(9))
    merge_put(ws, f"D{r+2}:G{r+2}", "최초 작성 — 5개년 계획 대비 실적 취합·대시보드·지급명단 양식", font=F(9), align=AL_L)
    put(ws, f"H{r+2}", AUTHOR, F(9))
    for k in range(3, 7):
        put(ws, f"B{r+k}", None, F(9, False, BLUE), INPUT_FILL, fmt=FMT_DATE)
        put(ws, f"C{r+k}", None, F(9, False, BLUE), INPUT_FILL)
        merge_put(ws, f"D{r+k}:G{r+k}", None, font=F(9, False, BLUE), fill_=INPUT_FILL, align=AL_L)
        put(ws, f"H{r+k}", None, F(9, False, BLUE), INPUT_FILL)
    r = r + 8
    ws[f"B{r}"].value = ("법령 근거: 근로자퇴직급여 보장법 제20조①(DC형 부담금: 연간 임금총액의 1/12 이상), 제4조①(계속근로 1년 미만 적용 제외), "
                         "제8조①(퇴직금: 계속근로 1년당 30일분 평균임금) — 국가법령정보센터 2026.11. 확인. 4대보험 요율은 연도별 고시 확인 후 회사 실제 요율을 입력합니다.")
    ws[f"B{r}"].font = F(8.5, False, MUTED)
    ws[f"B{r}"].alignment = AL_L
    ws.merge_cells(f"B{r}:H{r+1}")
    ws.row_dimensions[r].height = 22


# ======================================================================
def main():
    mode, out = sys.argv[1], sys.argv[2]
    sample = mode == "sample"
    rosters, plan = gen_sample() if sample else ({y: [] for y in YEARS}, None)
    wb = Workbook()
    names = ["HOME", "대시보드", "연도별취합", "인건비계획"] + [SN(y) for y in YEARS] + ["설정"]
    wb.active.title = names[0]
    for n in names[1:]:
        wb.create_sheet(n)
    build_settings(wb["설정"])
    pm = build_plan(wb["인건비계획"], plan)
    for y in YEARS:
        ed = SAMPLE_END[y] if sample else dt.date(y, 12, 31)
        build_year_sheet(wb[SN(y)], y, rosters[y], ed)
    build_summary(wb["연도별취합"], pm)
    build_dashboard(wb["대시보드"])
    build_home(wb["HOME"], sample)
    # 탭 색상
    for n, c in [("HOME", NAVY), ("대시보드", TEAL), ("연도별취합", TEAL), ("인건비계획", LIME)] + \
            [(SN(y), "5B6B79") for y in YEARS] + [("설정", "C3CBD1")]:
        wb[n].sheet_properties.tabColor = c
    wb.active = 0
    p = wb.properties
    p.creator = AUTHOR
    p.lastModifiedBy = AUTHOR
    p.title = "SSLM 인건비 계획 대비 실적 관리 (2022~2026)"
    p.subject = "연도별 인건비 예상(계획) 금액 vs 실제 지급액 비교"
    p.description = f"작성자·사용자·수정자: {AUTHOR} / {COPYRIGHT}"
    p.keywords = "인건비, 계획대비실적, 입사, 퇴사, 휴직, SSLM"
    p.category = "인사 · 급여"
    p.created = dt.datetime(2026, 11, 26, 9, 0, 0)
    p.modified = dt.datetime(2026, 11, 26, 9, 0, 0)
    wb.save(out)
    print("saved", out, {y: len(rosters[y]) for y in YEARS})


if __name__ == "__main__":
    main()
