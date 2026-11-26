#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
재계산된 인건비 엑셀(연도별취합·인건비계획)에서 PPT용 데이터를 JSON으로 추출한다.
  작성·수정: 김도권 (SSLM 경영지원)  |  Copyright (c) 2026 김도권. All rights reserved.

사용법: python3 extract_data.py <재계산된.xlsx> <출력.json>
※ 엑셀은 반드시 재계산(LibreOffice recalc 또는 Excel에서 저장)된 상태여야 값이 읽힌다.
"""
import sys
import json
import datetime as dt
import openpyxl

YEARS = [2022, 2023, 2024, 2025, 2026]
T1, T2, T3, T4, T5 = 8, 18, 29, 40, 51        # 연도별취합 표별 첫 연도 행


def main(src, out):
    wb = openpyxl.load_workbook(src, data_only=True)
    s = wb["연도별취합"]
    p = wb["인건비계획"]
    v = lambda r, c: s.cell(r, c).value

    def num(x):
        return 0 if x in (None, "", "-") else x

    years = []
    for i, y in enumerate(YEARS):
        r1, r2, r3, r4, r5 = T1 + i, T2 + i, T3 + i, T4 + i, T5 + i
        d = v(r1, 3)
        years.append({
            "year": y,
            "asof": d.strftime("%Y-%m-%d") if isinstance(d, (dt.date, dt.datetime)) else str(d),
            "elapsed": num(v(r1, 4)), "plan_annual": num(v(r1, 5)), "plan": num(v(r1, 6)),
            "actual": num(v(r1, 7)), "diff": num(v(r1, 8)), "rate": num(v(r1, 9)),
            "progress": num(v(r1, 10)), "yoy": num(v(r1, 11)) if i else None,
            "base_p": num(v(r2, 3)), "base_a": num(v(r2, 4)),
            "hire_p": num(v(r2, 5)), "hire_a": num(v(r2, 6)), "hire_d": num(v(r2, 7)),
            "exit_p": num(v(r2, 8)), "exit_a": num(v(r2, 9)), "exit_d": num(v(r2, 10)),
            "leave_p": num(v(r2, 11)), "leave_a": num(v(r2, 12)),
            "end_p": num(v(r2, 13)), "end_a": num(v(r2, 14)), "end_d": num(v(r2, 15)),
            "avg_p": num(v(r2, 16)), "avg_a": num(v(r2, 17)), "roster": num(v(r2, 18)),
            "hire_rate": num(v(r2, 19)), "exit_rate": num(v(r2, 20)),
            "items": [{"name": n, "plan": num(v(r3, 3 + k * 3)), "actual": num(v(r3, 4 + k * 3)),
                       "rate": num(v(r3, 5 + k * 3))}
                      for k, n in enumerate(["기본급+제수당", "상여금", "퇴직급여", "4대보험", "복리후생비"])],
            "eff_head": num(v(r4, 10)), "eff_unit": num(v(r4, 11)), "check": v(r4, 12),
            "per_p": num(v(r4, 13)), "per_a": num(v(r4, 14)),
            "cats": [{"name": n, "n": num(v(r5, 3 + k * 2)), "amt": num(v(r5, 4 + k * 2))}
                     for k, n in enumerate(["재직", "입사", "퇴사", "휴직", "정산"])],
            "raise_p": num(p.cell(17, 4 + i).value) if i else None,
            "bonus_rate_p": num(p.cell(18, 4 + i).value),
            "adj": num(p.cell(29, 4 + i).value), "adj_note": p.cell(30, 4 + i).value or "",
        })
    tr1, tr2, tr3, tr4, tr5 = T1 + 5, T2 + 5, T3 + 5, T4 + 5, T5 + 5
    total = {
        "plan_annual": num(v(tr1, 5)), "plan": num(v(tr1, 6)), "actual": num(v(tr1, 7)),
        "diff": num(v(tr1, 8)), "rate": num(v(tr1, 9)), "progress": num(v(tr1, 10)),
        "hire_p": num(v(tr2, 5)), "hire_a": num(v(tr2, 6)), "exit_p": num(v(tr2, 8)),
        "exit_a": num(v(tr2, 9)), "leave_p": num(v(tr2, 11)), "leave_a": num(v(tr2, 12)),
        "eff_head": num(v(tr4, 10)), "eff_unit": num(v(tr4, 11)),
        "items": [{"plan": num(v(tr3, 3 + k * 3)), "actual": num(v(tr3, 4 + k * 3)),
                   "rate": num(v(tr3, 5 + k * 3))} for k in range(5)],
        "cats": [{"n": num(v(tr5, 3 + k * 2)), "amt": num(v(tr5, 4 + k * 2))} for k in range(5)],
    }
    checks = {
        "roster_identity": [wb[f"{y}년 지급명단"]["J6"].value for y in YEARS],
        "effect_check": [v(T4 + i, 12) for i in range(5)],
        "cat_check": [v(T5 + i, 15) for i in range(5)],
    }
    sample = "예시" in str(wb["HOME"]["C11"].value or "") or "예시" in str(wb["HOME"]["F6"].value or "")
    data = {"years": years, "total": total, "checks": checks, "sample": sample,
            "source": src.split("/")[-1]}
    with open(out, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1, default=str)
    print("ok", out, checks)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
