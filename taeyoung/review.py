"""태영 월 청구서 검토 자동화 — 기준: reference/billing_review_criteria.md

사용:
    python -m taeyoung.review "C:/.../다원물류비/26년 11월" [--extra-deduction-vat 42185] [--no-excel]

입력(월 폴더):
    기초자료/  청구서 원본(캐처스·네이처), 확장주문검색*.xls, 쿠팡 재고이동건*.xlsx
    검토/      전월 "검토 결과 공유"(네이처) 또는 전월 "검토"(캐처스)
출력(검토 폴더):
    {당월} 물류대행비용청구 - {회사} - 검토 (Claude 작성).xlsx   (Excel COM으로 작성)
    Claude_검토결과_{YYYY-MM}.md                                (확인 필요 목록 포함)
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import math
import os
import re
import shutil
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl
import pandas as pd

HERE = Path(__file__).resolve().parent
RATE_PLT = 18000

# 요약 R열 판단 기준 (2026-11 검토본 R열 + 사용자 확정 보완)
CRITERIA = {
    "보관료_캐처스": "세부 내역 미제공 → 청구서대로. 전월 PLT 비교 + 당월 대량 입출고가 있으면 그만큼 증감했는지만 판단",
    "보관료_네이처": "보관내역 시트 기준 적정 PLT(현재고·입고 적재 기준표·전월 합의 반영 여부·합적). 부자재는 월초 부자재현황 없으면 청구값 인정",
    "WMS": "수량, 단가는 월별로 변동 없어야 함",
    "BTOC택배비_캐처스": "출고택배 시트와 이지어드민 데이터 비교(판단1/판단2)해서 이상 없으면 정상. 판단1이 KSE인 개수와 해외포장비 개수가 일치해야 함",
    "BTOC택배비_네이처": "출고택배 시트와 이지어드민 데이터 비교(판단1/판단2)해서 이상 없으면 정상",
    "추가운임": "제주·도서 외곽운임(건당 3,000원)이면 정상",
    "포장비": "BTOC택배비 건수와 동일하면 정상(추가송장 박스 포함)",
    "번들작업": "재고이동건 파일과 비교해서 일치하면 정상. 로켓그로스 택배 납품 건은 btoc번들작업에 기록하는 경우가 있음. 단품 납품은 재고이동 파일 대상 아님",
    "BTOB_네이처": "BTOB출고 시트 출고일·수량이 이지어드민 로켓그로스 출고와 일치하면 정상. btoc 선물세트(스키니퓨리티 선물세트 제외)는 이지어드민 출고와 일치",
    "반품택배": "반품택배 시트 내역과 일치하면 정상",
    "반품작업비": "반품 택배 수량과 일치하면 정상",
    "입고": "입고 시트와 일치하면 정상 + 입고 적재 기준표와 대조. 해당 월 생산/입고 내역 일치는 운영자 확인",
    "PLT보관": "KPP,아주 시트의 값과 일치(보관비 PLT수량과도 일치)하면 정상",
    "이동_네이처": "BTOB출고 시트의 팔레트 수량과도 일치해야 함",
    "부자재": "전월 대비 BTOC출고량 트렌드와 유사하면 정상. 출고량이 크게 늘지 않았는데 부자재 사용량이 비정상적으로 늘었다면 클레임/문의 대상. 출고가 크게 늘었는데 그대로인 것도 체크",
    "전월차감": "사람(운영자) 확인 필요. 전월 클레임한 비용만큼 산정 되었는지 확인",
    "zero": "발생 안하면 정상",
}

JEJU_WORDS = ("제주", "울릉", "도서")


# ───────────────────────── 공통 유틸 ─────────────────────────
def num(v):
    if v is None or v == "" or v == "#":
        return 0
    if isinstance(v, (int, float)):
        return v
    try:
        return float(str(v).replace(",", ""))
    except ValueError:
        return 0


def inv_key(v) -> str:
    s = str(v).strip().replace("-", "")
    return s[:-2] if s.endswith(".0") else s


def short_name(name: str) -> str:
    """'스키니퓨리티 데일리민트티(30T)' → '데일리민트티'"""
    n = re.sub(r"\(.*?\)", "", str(name)).strip()
    return n.split()[-1] if n else n


@dataclass
class Item:
    key: str
    row: int
    label: str
    E: float
    F: float
    G: float
    prevE: float | None = None
    prevF: float | None = None
    prevG: float | None = None
    q: str = ""           # Q열 결과
    r: str = ""           # R열 기준
    notes: list = field(default_factory=list)   # 보고서용 근거
    todo: list = field(default_factory=list)    # 확인 필요


@dataclass
class Company:
    name: str            # 캐처스 / 네이처뉴트리션
    bill: Path
    prev: Path | None
    prev_orig: Path | None
    wb_v: openpyxl.Workbook = None
    wb_f: openpyxl.Workbook = None
    items: dict = field(default_factory=dict)
    sheet_edits: dict = field(default_factory=lambda: defaultdict(list))  # sheet -> [(row,col,value,fill,bold)]
    widths: dict = field(default_factory=lambda: defaultdict(dict))
    findings: list = field(default_factory=list)  # 세부 시트 오류 등


# ───────────────────────── 파일 탐색 ─────────────────────────
def find_files(month_dir: Path):
    base, rev = month_dir / "기초자료", month_dir / "검토"
    m = re.search(r"(\d+)년\s*(\d+)월", month_dir.name)
    yy, mm = int(m.group(1)), int(m.group(2))
    year = 2000 + yy
    prev_mm = 12 if mm == 1 else mm - 1
    prev_dir = month_dir.parent / (f"{yy if mm > 1 else yy - 1}년 {prev_mm}월")

    def one(pattern, folder):
        c = [p for p in folder.glob(pattern) if not p.name.startswith("~$")]
        return c[0] if c else None

    out = {"year": year, "month": mm, "ez": one("확장주문검색*.xls*", base), "coupang": one("쿠팡 재고이동건*.xlsx", base)}
    for comp in ("캐처스", "네이처뉴트리션"):
        bill = one(f"*{mm:02d}월 물류대행비용청구 - {comp}.xlsx", base)
        prev = one(f"*{prev_mm:02d}월 물류대행비용청구 - {comp} - 검토 결과 공유.xlsx", rev) or \
            one(f"*{prev_mm:02d}월 물류대행비용청구 - {comp} - 검토.xlsx", rev)
        prev_orig = one(f"*{prev_mm:02d}월 물류대행비용청구 - {comp}.xlsx", prev_dir / "기초자료") if prev_dir.exists() else None
        out[comp] = (bill, prev, prev_orig)
    return out


# ───────────────────────── 요약 시트 파싱 ─────────────────────────
KEYMAP = [  # (C 포함, D 포함) → key
    (("보관료",), None, "보관료"), (("system",), None, "WMS"),
    (None, ("BTOC택배비",), "BTOC택배비"), (None, ("추가운임",), "추가운임"), (None, ("포장비",), "포장비"),
    (None, ("번들작업",), "번들작업"), (None, ("BTOB",), "BTOB"),
    (None, ("반품 택배", "반품택배"), "반품택배"), (None, ("반품 작업비", "반품작업비"), "반품작업비"),
    (None, ("택배입고",), "택배입고"), (None, ("20PT",), "20PT"), (None, ("40PT",), "40PT"),
    (None, ("보관",), "PLT보관"), (None, ("이동",), "이동"), (None, ("임가공",), "임가공"),
    (("용차",), None, "용차"), (("택배착불",), None, "택배착불"), (("택배반품",), None, "택배반품"),
    (("다원박스",), None, "다원박스"), (("재고실사",), None, "재고실사"), (("클레임",), None, "클레임"),
    (None, ("전월 보관료 차감",), "전월차감"),
]


def parse_summary(ws_v, ws_f=None):
    items, cat = {}, None
    for r in range(25, 60):
        b, c, d = (ws_v.cell(r, k).value for k in (2, 3, 4))
        if isinstance(b, str) and "합계" in b:
            break
        if c:
            cat = str(c).strip()
        c_s, d_s = str(c or "").strip(), str(d or "").strip()
        key = None
        if d_s == "전월 보관료 차감":
            key = "전월차감"
        elif cat == "부자재" and d_s:
            key = f"부자재:{d_s}"
        elif d_s == "PLT" and cat == "BTOB출고":
            key = "BTOB_PLT"
        elif d_s == "PLT" and cat == "입고":
            key = "입고"
        else:
            for cs, ds, k in KEYMAP:
                if cs and any(x in c_s for x in cs):
                    key = k
                    break
                if ds and any(x == d_s for x in ds):
                    key = k
                    break
        if not key or key in items:
            continue
        E, F, G = (num(ws_v.cell(r, k).value) for k in (5, 6, 7))
        items[key] = Item(key, r, d_s or c_s, E, F, G)
    return items


# ───────────────────────── 이지어드민 ─────────────────────────
def load_ez(path: Path):
    raw = pd.read_excel(path, header=None, dtype=str)
    hdr = list(raw.iloc[0])
    df = raw.iloc[1:].copy()
    df.columns = [h if isinstance(h, str) else f"col{i}" for i, h in enumerate(hdr)]
    df["inv"] = df["송장번호"].fillna("").map(inv_key)
    af = raw.iloc[1:, 31] if raw.shape[1] > 31 else df["송장번호"]
    df["af"] = af.fillna("").map(inv_key).values
    df.loc[df["af"] == "", "af"] = df["inv"]
    df["qty"] = pd.to_numeric(df["주문수량"], errors="coerce").fillna(0)
    return df


# ───────────────────────── 출고택배 판단1/판단2 ─────────────────────────
def cj_rows(ws):
    rows = []
    for r in range(2, ws.max_row + 1):
        v = [ws.cell(r, c).value for c in range(1, 42)]
        if v[0] is None and v[7] is None:
            continue
        rows.append((r, v))
    return rows


def judge1(recv, inv, ez_lookup):
    w = str(recv or "")
    if "KSE" in w.upper():
        return "KSE"
    if "쿠팡" in w or "로켓그로스" in w:
        return "쿠팡"
    if "위킵" in w:
        return "위킵"
    return ez_lookup.get(inv_key(inv), "운영자 판단 필요")


def check_btoc(co: Company, ez, it: Item, comp_short: str, ym):
    ws = next(s for s in co.wb_v.worksheets if "cj" in s.title.lower())
    lookup = {}
    for af, c in zip(ez["af"], ez["출하의뢰번호"]):
        if af and af not in lookup:
            lookup[af] = c
    rows = cj_rows(ws)
    j1c = Counter()
    op = []
    edits = co.sheet_edits[ws.title]
    edits += [(1, 42, "판단1", None, True), (1, 43, "판단2", None, True)]
    for r, v in rows:
        j1 = judge1(v[22], v[7], lookup)
        j1c[j1] += 1
        if j1 == "운영자 판단 필요":
            if "추가송장" in str(v[27]):
                j2 = "정상 - 추가송장발행 (운영자 확인)"
            else:
                j2 = "운영자 판단 필요"
            op.append((r, v[7], v[22], v[27], j2))
        else:
            j2 = "정상"
        edits += [(r, 42, j1, None, False), (r, 43, j2, None, False)]
    it.notes.append(f"출고택배 {len(rows)}건 판단1 분포: " + ", ".join(f"{k} {n}" for k, n in j1c.most_common()))
    if len(rows) != it.E:
        it.todo.append(f"요약 수량 {it.E} ≠ 출고택배 행 수 {len(rows)}")
    unresolved = [o for o in op if o[4] == "운영자 판단 필요"]
    for o in op:
        it.todo.append(f"운영자 판단: {o[0]}행 송장 {o[1]} / {o[2]} / {o[3]} → {o[4]}")
    q = []
    if comp_short == "캐처스":
        hw = next((s for s in co.wb_v.worksheets if "해외포장비" in s.title), None)
        hinv = set()
        if hw:
            for rr in range(2, hw.max_row + 1):
                x = hw.cell(rr, 9).value
                if x:
                    hinv.add(inv_key(x))
        kinv = {inv_key(v[7]) for r, v in rows if judge1(v[22], v[7], lookup) == "KSE"}
        if kinv == hinv:
            it.notes.append(f"판단1 KSE {len(kinv)}건 = 해외포장비 {len(hinv)}건 (송장 일치)")
        else:
            q.append(f"KSE {len(kinv)}건 vs 해외포장비 {len(hinv)}건 불일치")
            it.todo.append(f"KSE만: {sorted(kinv - hinv)} / 해외포장비만: {sorted(hinv - kinv)}")
    # R23: 상세출고내역 기간
    sd = next((s for s in co.wb_v.worksheets if "상세출고내역" in s.title), None)
    if sd:
        dates = [str(sd.cell(r, 33).value)[:7] for r in range(2, sd.max_row + 1) if sd.cell(r, 33).value]
        other = [d for d in dates if d != ym]
        if dates and len(other) > len(dates) / 2:
            q.append(f"상세출고내역 시트가 {Counter(other).most_common(1)[0][0]} 자료임 → 당월 자료 재제공 요청")
    it.q = "; ".join(q) if q else "-"
    if unresolved:
        it.q = (it.q if it.q != "-" else "") + ("; " if it.q not in ("-", "") else "") + f"운영자 판단 필요 {len(unresolved)}건"
    return rows, lookup


def check_extra_fare(co, it: Item, rows):
    ex = [(r, v) for r, v in rows if num(v[29]) + num(v[30]) + num(v[31]) > 0]
    bad = []
    for r, v in ex:
        amt = num(v[29]) + num(v[30]) + num(v[31])
        ok = any(w in str(v[23]) for w in JEJU_WORDS) and amt == 3000
        it.notes.append(f"{r}행 송장 {v[7]} {str(v[23])[:12]} 외곽운임 {amt:,.0f}{'' if ok else ' ← 확인'}")
        if not ok:
            bad.append(r)
    if not ex:
        it.q = "-"
    else:
        it.q = "-" if not bad else f"제주·도서 3,000원 외 추가운임 {len(bad)}건 확인 필요"
        it.notes.insert(0, f"추가운임 {len(ex)}건 (제주·도서 기준)")


# ───────────────────────── 네이처: 번들 / BTOB / 이동 / 입고 ─────────────────────────
def sheet_groups(ws):
    """btob/btoc 번들작업 → {date: [(barcode,name,out,in)]}"""
    out, d = defaultdict(list), None
    for r in range(2, ws.max_row + 1):
        a, b, c, e, f = (ws.cell(r, k).value for k in (1, 2, 3, 4, 5))
        if a:
            d = a.date() if isinstance(a, dt.datetime) else a
        if b is None:
            continue
        out[d].append((str(b), c, e, f))
    return out


def coupang_month(path, year, month):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    res = {}
    for ws in wb.worksheets:
        m = re.match(r"(\d{2})(\d{2})\((.*?)\)", ws.title)
        if not m or int(m.group(1)) != month:
            continue
        d = dt.date(year, month, int(m.group(2)))
        bundles = {}
        for r in ws.iter_rows(min_row=2, values_only=True):
            if r[0] is None:
                continue
            if isinstance(r[3], (int, float)) and r[3]:
                bundles[str(r[0])] = (r[1], r[3])
        parts = [p.strip() for p in m.group(3).split(",")]
        res[d] = {"title": ws.title, "bundles": bundles, "mode": parts[1] if len(parts) > 1 else "", "center": parts[-1]}
    return res


def check_bundle(co, it: Item, cp, ez, cj):
    btob = sheet_groups(co.wb_v["btob번들작업"])
    btoc = sheet_groups(co.wb_v["btoc번들작업"])
    bsum = lambda items: sum(num(x[3]) for x in items)
    total_btob = sum(bsum(v) for v in btob.values())
    total_btoc = sum(bsum(v) for v in btoc.values())
    q, used_btoc = [], set()
    for d, s in sorted(cp.items()):
        n = sum(v[1] for v in s["bundles"].values())
        if not s["bundles"]:
            continue
        tgt, where = None, None
        for dd in (d, d - dt.timedelta(days=1), d + dt.timedelta(days=1)):
            if dd in btob and {(b, num(x)) for b, _, _, x in btob[dd] if num(x)} == {(b, v[1]) for b, v in s["bundles"].items()}:
                tgt, where = dd, "btob"
                break
        if not tgt:
            for dd in (d, d - dt.timedelta(days=1), d + dt.timedelta(days=1)):
                if dd in btoc:
                    got = {(b, num(x)) for b, _, _, x in btoc[dd] if num(x)}
                    want = {(b, v[1]) for b, v in s["bundles"].items()}
                    if want <= got:
                        tgt, where = dd, "btoc"
                        used_btoc |= {(dd, b) for b, _ in want}
                        break
        if not tgt:
            q.append(f"재고이동 {s['title']} 번들 {n}개가 번들작업 시트에 없음")
            it.todo.append(f"{s['title']}: 번들작업 시트와 대조 실패")
            continue
        it.notes.append(f"{s['title']} 번들 {n} → {where} {tgt:%m/%d} 일치")
        if where == "btoc":
            parcel = [v for r, v in cj if "[택배]로켓그로스" in str(v[22]) and s["center"] in str(v[22])]
            msg = f"{s['title'][:4]}({s['center']})은 btoc번들작업 시트에 있음"
            if parcel and "밀크런" in s["mode"]:
                msg += f" — 택배출고에 [택배]로켓그로스_{s['center']} {len(parcel)}박스 → 택배 납품(시트명 '밀크런' 오기)"
            q.append(msg)
    # btoc 나머지 = 일반판매 선물세트 → 이지어드민
    gifts = ez[(ez["판매처그룹"] != "캐처스") & ez["상품명"].str.contains("선물세트", na=False)
               & ~ez["상품명"].str.contains("스키니퓨리티 선물세트|지함|쇼핑백", na=False)
               & ~ez["출하의뢰번호"].str.contains("로켓그로스", na=False)]
    gift_n = Counter()
    for nm, q_ in zip(gifts["상품명"], gifts["qty"]):
        gift_n[nm] += q_
    rest = Counter()
    for d, items in btoc.items():
        for b, nm, _, x in items:
            if num(x) and (d, b) not in used_btoc:
                rest[nm] += num(x)
    miss = {k: v for k, v in rest.items() if gift_n.get(k, 0) < v}
    it.notes.append(f"btoc 일반판매 번들 {sum(rest.values()):.0f}개 vs 이지어드민 선물세트 출고 {sum(gift_n.values()):.0f}개")
    if miss:
        q.append(f"btoc 번들 중 이지어드민 출고 근거 없음: {miss}")
    if abs(it.E - (total_btob + total_btoc)) > 0.5:
        q.append(f"요약 수량 {it.E} ≠ btob {total_btob}+btoc {total_btoc}")
    it.q = "; ".join(q) if q else "-"


def ez_rocket(ez):
    r = ez[ez["출하의뢰번호"].str.contains("로켓그로스", na=False)]
    return r.groupby("발주일")["qty"].sum().to_dict(), r


def btob_rows(co):
    ws = co.wb_v["BTOB출고"]
    out = []
    for r in range(2, ws.max_row + 1):
        a = ws.cell(r, 1).value
        if isinstance(a, dt.datetime):
            out.append((a.date(), ws.cell(r, 2).value, num(ws.cell(r, 4).value), num(ws.cell(r, 5).value), num(ws.cell(r, 6).value)))
    return out


def check_btob(co, it: Item, ez, cp):
    sums, rk = ez_rocket(ez)
    rows = btob_rows(co)
    bad = []
    for d, dest, box, plt, qty in rows:
        e = sums.get(d.isoformat(), 0)
        ok = abs(e - qty) < 0.5
        it.notes.append(f"{d:%m/%d} {dest} 박스 {box:.0f} PLT {plt:.0f} 수량 {qty:.0f} / 이지어드민 {e:.0f}{'' if ok else ' ← 불일치'}")
        if not ok:
            bad.append(d)
    if abs(sum(x[2] for x in rows) - it.E) > 0.5:
        bad.append("박스 합계")
    it.q = "-" if not bad else f"이지어드민 로켓그로스 출고와 불일치: {bad}"
    # 선물세트 바코드 불일치(내부 확인용)
    for d, s in cp.items():
        day = rk[rk["발주일"] == d.isoformat()]
        ez_bc = set(day["바코드"].dropna())
        for b, (nm, n) in s["bundles"].items():
            if "선물세트" in str(nm) and b not in ez_bc:
                alt = day[day["상품명"].str.contains("선물세트", na=False)]
                if len(alt):
                    co.findings.append(f"[내부 확인] {d:%m/%d} 밀크런: 재고이동 {nm}({b}) {n}개 ↔ 이지어드민 "
                                       + ", ".join(f"{a}({c}) {q:.0f}개" for a, c, q in zip(alt['상품명'], alt['바코드'], alt['qty'])))
    return rows


def check_move(co, it: Item, ym, brows):
    ws = co.wb_v["파렛트 이동 밀크런"]
    dates, total = [], 0
    for r in range(2, ws.max_row + 1):
        a, b = ws.cell(r, 1).value, ws.cell(r, 2).value
        if isinstance(a, dt.datetime):
            dates.append(a.strftime("%Y-%m"))
            total += num(b)
    real = sum(x[3] for x in brows)
    msg = []
    if dates and all(d != ym for d in dates):
        msg.append(f"파렛트 이동 밀크런 시트가 {dates[0]} 내역임")
    if abs(it.E - real) > 0.5:
        msg.append(f"BTOB출고 기준 {real:.0f}장 ({it.E:.0f}=>{real:.0f})")
        it.notes.append(f"정정 {it.E:.0f}→{real:.0f}, {(it.E - real) * it.F:,.0f}원 차감")
    it.q = "- " + ". ".join(msg) if msg else "-"
    it.correct = real


def load_baseline():
    with open(HERE / "inbound_baseline.csv", encoding="utf-8") as f:
        return {r["sku"]: {k: (int(v) if k != "sku" else v) for k, v in r.items()} for r in csv.DictReader(f)}


def inbound_rows(co):
    ws = co.wb_v["입고"]
    hdr = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    ci = {h: i + 1 for i, h in enumerate(hdr) if h}
    out = []
    for r in range(2, ws.max_row + 1):
        q = ws.cell(r, ci.get("입고수량", 15)).value
        if not isinstance(q, (int, float)) or not ws.cell(r, ci.get("입고일자", 6)).value:
            continue
        rem = str(ws.cell(r, ci.get("비고", 20)).value or "")
        m = re.search(r"(\d+)\s*파렛트", rem)
        out.append({"row": r, "date": ws.cell(r, ci.get("입고일자", 6)).value, "qty": q, "remark": rem,
                    "plt": int(m.group(1)) if m else 0, "is_return": "반품" in rem})
    return out


def check_inbound_nature(co, it: Item, base, stock_rows, prev_lots):
    rows = inbound_rows(co)
    total = sum(x["plt"] for x in rows)
    q = []
    if abs(total - it.E) > 0.5:
        q.append(f"입고 시트 파렛트 합 {total} ≠ 요약 {it.E:.0f}")
    corr = total
    new_lots = [s for s in stock_rows if (s["name"], s["lot"]) not in prev_lots and s["G"] > 0]
    used_lots = set()
    for x in rows:
        if x["is_return"]:
            it.notes.append(f"{x['date']} {x['qty']:.0f}개 반품 재입고")
            continue
        cand = [k for k, b in base.items() if abs(b["actual_qty"] - x["qty"]) <= max(30, b["actual_qty"] * 0.01)]
        lot_rows = [s for s in new_lots if abs(s["G"] - x["qty"]) < 1 and s["r"] not in used_lots]
        if lot_rows:
            used_lots.add(lot_rows[0]["r"])
        lot = [s["name"] for s in lot_rows[:1]]
        named = [s for s in {short_name(s["name"]) for s in stock_rows} if s and s in x["remark"]]
        guess = lot[0] if lot else (cand[0] if len(cand) == 1 else (", ".join(named) if named else "품목 불명"))
        exp = None
        if guess in base:
            exp = base[guess]["inbound_plt"]
        elif cand and len({base[c]["inbound_plt"] for c in cand}) == 1:
            exp = base[cand[0]]["inbound_plt"]
            if guess == "품목 불명":
                guess = "/".join(cand)
        flag = ""
        if exp is not None and x["plt"] and exp != x["plt"]:
            flag = f" ← 기준표 {exp}장"
            corr -= x["plt"] - exp
            q.append(f"{guess} {x['qty']:.0f}개 {x['plt']}장 → 기준표 {exp}장")
        it.notes.append(f"{x['date']} {x['qty']:.0f}개 비고 {x['plt']}장 / 추정 {guess}{flag}")
        if guess == "품목 불명" or (not x["plt"] and x["qty"] >= 1000):
            it.todo.append(f"입고 {x['date']} {x['qty']:.0f}개 품목·파렛트 확인 (운영자)")
    it.correct = corr
    if corr != it.E:
        q.insert(0, f"입고 PLT {it.E:.0f}=>{corr:.0f} ({(it.E - corr) * it.F:,.0f}원)")
    it.q = "; ".join(q) if q else "-"
    it.todo.append("운영자: 당월 생산·입고 내역과 입고 시트 대조")


# ───────────────────────── 보관내역 (네이처) ─────────────────────────
SAME = (6, 0.3999755851924192)     # 강조2 40%
SLOW = (8, 0.5999938962981048)     # 강조4 60%
MID = (6, 0.7999816888943144)      # 강조2 80%
ORG, HDR = "FFFCE4D6", "FFDDEBF7"
CLS_FILL = {"①": "FFE2EFDA", "②": "FFFFF2CC", "③": "FFEDEDED"}


def stock_sheet(wb):
    ws = wb["보관내역"]
    rows = []
    for r in range(2, ws.max_row + 1):
        name = ws.cell(r, 6).value
        if not name:
            continue
        rows.append({"r": r, "zone": ws.cell(r, 3).value, "name": str(name).strip(), "lot": str(ws.cell(r, 8).value or "").strip(),
                     "G": num(ws.cell(r, 7).value), "I": num(ws.cell(r, 9).value), "J": num(ws.cell(r, 10).value),
                     "K": num(ws.cell(r, 11).value) or num(ws.cell(r, 9).value) * num(ws.cell(r, 10).value),
                     "L": num(ws.cell(r, 12).value)})
    tot = {}
    for r in range(2, ws.max_row + 3):
        k, l = ws.cell(r, 11).value, ws.cell(r, 12).value
        if ws.cell(r, 6).value is None and isinstance(l, (int, float)):
            tot["부자재" if k == "부자재" else ("상품" if "상품" not in tot else "합계")] = (r, l)
    return rows, tot


def prev_shared_stock(path):
    """전월 공유본: 행별 L·AT(팔렛트 수량)·AS(비고)·AS 색"""
    wb = openpyxl.load_workbook(path)
    wv = openpyxl.load_workbook(path, data_only=True)
    ws, wsv = wb["보관내역"], wv["보관내역"]
    hdr = {str(ws.cell(1, c).value).strip(): c for c in range(1, ws.max_column + 1) if ws.cell(1, c).value}
    c_as, c_at = hdr.get("비고"), hdr.get("팔렛트 수량")
    rows = []
    for r in range(2, ws.max_row + 1):
        name = ws.cell(r, 6).value
        if not name:
            continue
        d = {"name": str(name).strip(), "lot": str(ws.cell(r, 8).value or "").strip(), "zone": ws.cell(r, 3).value,
             "G": num(wsv.cell(r, 7).value), "L": num(wsv.cell(r, 12).value), "AT": None, "AS": None, "color": None}
        if c_at:
            d["AT"] = num(wsv.cell(r, c_at).value)
        if c_as:
            cell = ws.cell(r, c_as)
            d["AS"] = cell.value
            f = cell.fill.fgColor
            if cell.fill.fill_type == "solid" and f.type == "theme":
                d["color"] = (f.theme + 1, round(f.tint, 3))   # openpyxl theme idx → Excel ThemeColor
        rows.append(d)
    return rows


def classify(months):
    if months is None or months >= 12:
        return "①", "① 소진 느림 → 혼적·합적 협의 대상"
    if months >= 3:
        return "②", "② 중간 → 협의 시 포함 여부 판단"
    return "③", "③ 금방 소진 → 합칠 필요 없음"


def analyze_storage(co: Company, it: Item, base, inb_rows, prev_rows, prev_orig_rows):
    rows, tot = stock_sheet(co.wb_v)
    st = [s for s in rows if s["zone"] != "반품존"]
    by_sku = defaultdict(list)
    for s in st:
        by_sku[s["name"]].append(s)

    def cap(name, K):
        b = base.get(name)
        return b["per_plt"] if b and b["inbound_plt"] >= 2 else K

    new = {s["r"]: s["L"] for s in rows}
    note, detail, blabel = {}, {}, {}
    # 1) 행 단독 과다 (입고 기준표 적재량)
    for name, lst in by_sku.items():
        for s in lst:
            c = cap(name, s["K"])
            if not c or not s["L"]:
                continue
            own = math.ceil(s["G"] / c - 1e-9) if s["G"] else 0
            if len(lst) == 1:
                rem = s["G"] - math.floor(s["G"] / c) * c
                if s["G"] >= c and rem <= c * 0.05:
                    own = math.floor(s["G"] / c)
            if s["L"] > own:
                new[s["r"]] = own
                b = base.get(name)
                why = f"입고 {b['inbound_plt']}PLT(파렛트당 {b['per_plt'] // b['carton_qty']}박스) 기준" if b else f"현재고 {s['G']:,.0f} ÷ {c:,.0f}"
                note[s["r"]] = (f"파렛트 수량 {s['L']:.0f}→{own}" + (f". {why}" if b and name.startswith("데일리") else ""), SAME)
                detail[s["r"]] = ("팔레트 수량", f"{s['L']:.0f} → {own}", f"{s['G']:,.0f}개 ÷ {c:,.0f} = {s['G'] / c:.2f} → {own}PLT. {why}", True)
    # 2) 같은 품목 로트 합산
    for name, lst in by_sku.items():
        c = cap(name, lst[0]["K"])
        if not c:
            continue
        total = sum(s["G"] for s in lst)
        proper = math.ceil(total / c - 1e-9) if total else 0
        if len(lst) == 1:
            rem = total - math.floor(total / c) * c
            if total >= c and rem <= c * 0.05:
                proper = math.floor(total / c)
        billed = sum(new[s["r"]] for s in lst)
        over = billed - proper
        for s in sorted(lst, key=lambda x: -x["r"]):
            if over <= 0:
                break
            if new[s["r"]] == 1 and s["r"] not in note:
                new[s["r"]] = 0
                over -= 1
                idx = [x["r"] for x in lst]
                i = idx.index(s["r"])
                if i > 0 and idx[i - 1] == s["r"] - 1:
                    txt = "바로 위에 동일 품목과 합치기"
                elif i < len(idx) - 1 and idx[i + 1] == s["r"] + 1:
                    txt = "바로 아래 동일 품목과 합치기"
                else:
                    txt = f"동일 품목({', '.join(str(x) for x in idx if x != s['r'])}행)과 합치기"
                note[s["r"]] = (f"파렛트 수량 1→0. {txt}", SAME)
                detail[s["r"]] = ("팔레트 수량", "1 → 0", f"같은 품목 합계 {total:,.0f}개 ÷ {c:,.0f} = {total / c:.2f} → {proper}PLT", True)
    # 3) 소진 속도 (전월 → 당월)
    prev_g = defaultdict(float)
    prev_lots = set()
    for p in (prev_orig_rows or prev_rows):
        if p["zone"] != "반품존":
            prev_g[p["name"]] += p["G"]
            prev_lots.add((p["name"], p["lot"]))
    inbound = defaultdict(float)
    for s in st:
        if (s["name"], s["lot"]) not in prev_lots:
            inbound[s["name"]] += s["G"]
    for x in inb_rows:
        for sku in by_sku:
            sn = short_name(sku)
            m = re.search(re.escape(sn) + r"\s*(\d+)\s*ea", x["remark"])
            if m and not any((sku, s["lot"]) not in prev_lots for s in by_sku[sku]):
                inbound[sku] += int(m.group(1))
    speed = {}
    for name, lst in by_sku.items():
        cur = sum(s["G"] for s in lst)
        out = prev_g.get(name, 0) + inbound.get(name, 0) - cur
        months = None if out <= 0 else cur / out
        speed[name] = (max(out, 0), months)
    # 4) 혼적 묶음 — 전월 공유본 AS 색 그룹 승계
    groups = defaultdict(list)
    for p in prev_rows:
        if p["color"] and p["color"] != (SAME[0], round(SAME[1], 3)):
            groups[p["color"]].append(p)
    gi = 0
    gnames = {}
    for color, members in sorted(groups.items(), key=lambda kv: (-kv[0][0], kv[0][1])):
        gi += 1
        names = []
        for p in members:
            if p["name"] not in names:
                names.append(p["name"])
        recv_prev = [p["name"] for p in members if p["AT"] and p["AT"] >= 1 and not str(p["AS"] or "").startswith("파렛트 수량")]
        cur = {n: by_sku.get(n, []) for n in names}
        fill = {n: (sum(s["G"] for s in cur[n]) / (cur[n][0]["K"] or 1)) if cur[n] else 0 for n in names}
        live = [n for n in names if cur[n] and sum(s["G"] for s in cur[n]) > 0]
        recv = next((n for n in recv_prev if n in live), None) or (max(live, key=lambda n: fill[n]) if live else None)
        if not recv:
            continue
        rr = max(cur[recv], key=lambda s: s["G"])["r"]
        label = f"G{gi}. {'느림' if color[0] == SLOW[0] else '중간'} 묶음 → {rr}행 {short_name(recv)} 팔레트에 합적"
        col = (color[0], next(t for t in (SLOW[1], MID[1], color[1]) if round(t, 3) == color[1]))
        gnames[gi] = label
        note.setdefault(rr, (f"소량/적재율 낮은 품목 합치기 (G{gi} 받는 팔레트, 1장 유지)", col))
        blabel[rr] = label
        load = fill[recv]
        for n in names:
            if n == recv or not cur[n]:
                continue
            if fill[n] >= 0.3:
                it.notes.append(f"G{gi} {short_name(n)}: 적재율 {fill[n]:.0%}로 증가 → 묶음에서 제외(1장 유지)")
                continue
            load += fill[n]
            spd = speed.get(n, (0, None))
            lab = "느림" if classify(spd[1])[0] == "①" else ("중간" if classify(spd[1])[0] == "②" else "금방")
            for s in cur[n]:
                if new[s["r"]] >= 1:
                    prevagree = any(p["name"] == n and p["AT"] is not None and p["AT"] < p["L"] for p in prev_rows)
                    new[s["r"]] -= 1
                    note[s["r"]] = (f"파렛트 수량 1→0. 소진 속도 {lab} + 소량/적재율 낮은 품목 합치기", col)
                    detail[s["r"]] = ("팔레트 수량", "1 → 0", ("전월 합의 미반영. " if prevagree else "") + label, True)
                    blabel[s["r"]] = label
        if load > 1:
            co.findings.append(f"G{gi} 묶음 적재율 합 {load:.0%} > 100% — 묶음 재검토")
    # 5) 신규 합적 후보 (느림 + 적재율<30%, 묶음 밖)
    slow_label = next((v for k, v in gnames.items() if "느림" in v), None)
    in_group = {s["r"] for s in st if note.get(s["r"])}
    for name, lst in by_sku.items():
        tot_g = sum(s["G"] for s in lst)
        K = lst[0]["K"]
        if not K or not tot_g or any(s["r"] in in_group for s in lst):
            continue
        if tot_g / K < 0.3 and classify(speed[name][1])[0] == "①" and sum(new[s["r"]] for s in lst) >= 1 and slow_label:
            s = max(lst, key=lambda x: x["G"])
            note[s["r"]] = ("소진 속도 느림 + 소량/적재율 낮은 품목 합치기 (후보, 장수 유지)", SLOW)
            detail[s["r"]] = ("[참고] 합적 후보", "장수 유지", f"적재율 {tot_g / K:.0%}, 소진 느림", False)
            blabel[s["r"]] = slow_label + " (후보)"
    # 6) 마스터·데이터 참고 (입고 기준표와 K 불일치)
    master = {}
    for name, lst in by_sku.items():
        b = base.get(name)
        if b and b["inbound_plt"] >= 2 and lst[0]["K"] and b["per_plt"] != lst[0]["K"]:
            good = b["per_plt"] > lst[0]["K"]
            master[name] = (("" if good else "[보류·참고] ") + "파렛트당 수량", f"K {lst[0]['K']:,.0f} → {b['per_plt']:,}",
                            f"입고 {b['actual_qty']:,}개 = {b['carton_qty']}입 × {b['cartons']}카톤 = {b['inbound_plt']}PLT")
    # 7) 소진 구분 (적재율 30% 미만 행)
    cls = {}
    for s in st:
        if s["K"] and s["G"] and s["G"] / s["K"] < 0.3:
            out, months = speed[s["name"]]
            c, lab = classify(months)
            txt = "당월 출고 0" if out == 0 else (f"출고 {out:,.0f}/월, 약 {months:.0f}개월" if months >= 1 else f"출고 {out:,.0f}/월, 1개월 내")
            cls[s["r"]] = (c, lab, txt)
    # 결과
    prod_total = sum(new[s["r"]] for s in rows)
    billed_prod = tot.get("상품", (None, sum(s["L"] for s in rows)))[1]
    sub = tot.get("부자재", (None, 0))[1]
    correct = prod_total + sub
    it.correct = correct
    it.notes.insert(0, f"상품 {billed_prod:.0f} → {prod_total:.0f}, 부자재 {sub:.0f}, 합계 {billed_prod + sub:.0f} → {correct:.0f} "
                       f"({(billed_prod + sub - correct) * RATE_PLT:,.0f}원)")
    agreed_miss = [p for p in prev_rows if p["AT"] is not None and p["AT"] < p["L"]]
    it.notes.append(f"전월 공유본 합의 {sum(p['L'] - p['AT'] for p in agreed_miss):.0f}장 → 당월 L열 반영 여부는 위 행별 비교")
    # 엑셀 편집
    ws_t = "보관내역"
    E = co.sheet_edits[ws_t]
    for col, h, w in [(44, "현재고/파렛트당 수량", 10.6), (45, "비고", 30.6), (46, "팔렛트 수량", 9.75),
                      (48, "검토 항목", 18), (49, "수정 내용", 34), (50, "근거", 70),
                      (51, "소진 구분 (적재율 30% 미만)", 36), (52, "소진 속도 (전월→당월)", 34), (53, "합적 묶음", 28)]:
        E.append((1, col, h, HDR if col >= 48 else None, True))
        co.widths[ws_t][col] = w
    for s in rows:
        r = s["r"]
        E.append((r, 44, f"=G{r}/K{r}", None, False))
        E.append((r, 46, new[r], None, False))
        if r in note:
            E.append((r, 45, note[r][0], ("theme",) + tuple(note[r][1]), False))
        d = detail.get(r)
        if d and d[0]:
            fill = ORG if d[3] else None
            for col, v in zip((48, 49, 50), d[:3]):
                E.append((r, col, v, fill, False))
        elif s["name"] in master and r == by_sku.get(s["name"], [s])[0]["r"]:
            for col, v in zip((48, 49, 50), master[s["name"]]):
                E.append((r, col, v, None, False))
        if r in cls:
            c, lab, txt = cls[r]
            E += [(r, 51, lab, CLS_FILL[c], False), (r, 52, txt, CLS_FILL[c], False), (r, 6, None, CLS_FILL[c], False)]
        if r in blabel:
            E.append((r, 53, blabel[r], CLS_FILL.get(cls.get(r, ("①",))[0]), False))
        if s["K"] == 0 and s["G"] > 0:
            E += [(r, 48, "마스터 없음", None, False), (r, 49, "I·J·K 입력 필요", None, False), (r, 50, "박스입수·파렛트당 박스 수량 0", None, False)]
    pr, sr = tot.get("상품", (None,))[0], tot.get("부자재", (None,))[0]
    if pr:
        E.append((pr, 46, f"=SUM(AT2:AT{pr - 1})", "FFFFFF00", True))
    if sr:
        E.append((sr, 46, sub, "FFFFFF00", True))
        E.append((sr + 1, 46, f"=SUM(AT{pr}:AT{sr})", "FFFFFF00", True))
        for i, (a, b_, c_) in enumerate([("상품 합계", f"{billed_prod:.0f} → {prod_total:.0f}", "행별 비고·근거 참조"),
                                         ("부자재", f"{sub:.0f}", "월초 부자재현황 없으면 청구값 인정"),
                                         ("보관 PLT 합계", f"{billed_prod + sub:.0f} → {correct:.0f}", f"요약 G25 = {correct:.0f} × 18,000 = {correct * RATE_PLT:,.0f}")]):
            for col, v in zip((48, 49, 50), (a, b_, c_)):
                E.append((pr + i, col, v, ORG, True))
    changed = [(s["r"], s["name"], s["L"], new[s["r"]]) for s in rows if new[s["r"]] != s["L"]]
    return changed, prod_total, billed_prod, sub


# ───────────────────────── 회사별 실행 ─────────────────────────
def run_company(comp, files, ez, cp, extra_vat):
    bill, prev, prev_orig = files[comp]
    co = Company(comp, bill, prev, prev_orig)
    co.wb_v = openpyxl.load_workbook(bill, data_only=True)
    co.wb_f = openpyxl.load_workbook(bill)
    ws_v, ws_f = co.wb_v.worksheets[0], co.wb_f.worksheets[0]
    co.items = parse_summary(ws_v)
    ym = f"{files['year']}-{files['month']:02d}"
    if prev:
        pv = parse_summary(openpyxl.load_workbook(prev, data_only=True).worksheets[0])
        for k, it in co.items.items():
            if k in pv:
                it.prevE, it.prevF, it.prevG = pv[k].E, pv[k].F, pv[k].G
    short = "캐처스" if comp == "캐처스" else "네이처"
    I = co.items
    zero_keys = ["BTOB_PLT", "택배입고", "20PT", "40PT", "임가공", "용차", "택배착불", "택배반품", "다원박스", "재고실사", "클레임"]
    if short == "캐처스":
        zero_keys += ["번들작업", "BTOB", "이동"]
    for k in zero_keys:
        if k in I:
            I[k].r = CRITERIA["zero"]
            I[k].q = "-" if not I[k].G else "발생 — 시트 내역 확인 필요"
            if I[k].G:
                I[k].todo.append(f"{I[k].label} {I[k].G:,.0f}원 발생 → 시트 확인")
    if "WMS" in I:
        it = I["WMS"]; it.r = CRITERIA["WMS"]
        it.q = "-" if (it.prevE is None or (it.E, it.F) == (it.prevE, it.prevF)) else f"수량·단가 변동 ({it.prevE}×{it.prevF} → {it.E}×{it.F})"
    rows, lookup = check_btoc(co, ez, I["BTOC택배비"], short, ym)
    I["BTOC택배비"].r = CRITERIA[f"BTOC택배비_{short}"]
    if "추가운임" in I:
        I["추가운임"].r = CRITERIA["추가운임"]; check_extra_fare(co, I["추가운임"], rows)
    if "포장비" in I:
        it = I["포장비"]; it.r = CRITERIA["포장비"]
        it.q = "-" if it.E == I["BTOC택배비"].E else f"포장비 {it.E:.0f} ≠ BTOC {I['BTOC택배비'].E:.0f}"
    # 반품
    rs = co.wb_v["반품택배"]
    ret = [(r, rs.cell(r, 8).value) for r in range(2, rs.max_row + 1) if rs.cell(r, 1).value and rs.cell(r, 8).value]
    ret_amt = sum(num(rs.cell(r, 33).value) for r, _ in ret)
    if "반품택배" in I:
        it = I["반품택배"]; it.r = CRITERIA["반품택배"]
        it.q = "-" if abs(it.G - ret_amt / 1.1) < 1 else f"반품택배 시트 {ret_amt / 1.1:,.0f} ≠ 요약 {it.G:,.0f}"
        it.notes.append(f"반품 {len(ret)}건, 운임 {ret_amt:,.0f}원")
    if "반품작업비" in I:
        it = I["반품작업비"]; it.r = CRITERIA["반품작업비"]
        it.q = "-" if it.E == len(ret) else f"작업비 {it.E:.0f} ≠ 반품 {len(ret)}건"
    # PLT 보관
    if "PLT보관" in I:
        it = I["PLT보관"]; it.r = CRITERIA["PLT보관"]
        kw = co.wb_v["KPP,아주"]
        daily = [tuple(num(kw.cell(r, c).value) for c in (2, 3, 4)) for r in range(2, kw.max_row + 1) if isinstance(kw.cell(r, 1).value, dt.datetime)]
        s_aj_kpp = sum(a + b for a, b, _ in daily)
        uniq = set(daily)
        store = I["보관료"].E
        q = []
        if abs(s_aj_kpp - it.E) > 0.5:
            q.append(f"시트 AJ+KPP {s_aj_kpp:.0f} ≠ 요약 {it.E:.0f}")
        if len(uniq) == 1:
            a, b, c = next(iter(uniq))
            it.notes.append(f"일별 고정 AJ {a:.0f} / KPP {b:.0f} / 일회용 {c:.0f} = {a + b + c:.0f} (보관료 {store:.0f})")
            if a + b + c != store:
                q.append(f"파렛트 합계 {a + b + c:.0f} ≠ 보관료 PLT {store:.0f}")
        else:
            it.notes.append(f"일별 값 {len(uniq)}종 (월말 고정 방식과 다름)")
        it.q = "; ".join(q) if q else "-"
    # 부자재
    btoc_chg = (I["BTOC택배비"].E / I["BTOC택배비"].prevE - 1) if I["BTOC택배비"].prevE else 0
    for k, it in I.items():
        if not k.startswith("부자재:"):
            continue
        it.r = CRITERIA["부자재"]
        if it.prevE is None:
            it.q = "-"; continue
        chg = (it.E / it.prevE - 1) if it.prevE else (1 if it.E else 0)
        if it.E > it.prevE and chg - btoc_chg > 0.3:
            it.q = f"부자재 {it.prevE:.0f}→{it.E:.0f} (BTOC {btoc_chg:+.0%}) 문의 대상"
        elif btoc_chg >= 0.2 and it.E == it.prevE and it.E > 0:
            it.q = f"- (체크: BTOC {btoc_chg:+.0%}인데 사용량 동일)"
        else:
            it.q = "-"
    # 회사별
    if short == "캐처스":
        it = I["보관료"]; it.r = CRITERIA["보관료_캐처스"]
        big_io = I.get("입고").E if "입고" in I else 0
        it.q = "보관료 세부 내역 없음"
        it.notes.append(f"전월 {it.prevE} → 당월 {it.E:.0f} PLT, 입고 {big_io:.0f} PLT")
        if "입고" in I:
            I["입고"].r = CRITERIA["입고"]
            I["입고"].q = "-" if not I["입고"].G else "입고 시트 확인 (운영자 생산 대조)"
    else:
        base = load_baseline()
        cj = rows
        if "번들작업" in I:
            I["번들작업"].r = CRITERIA["번들작업"]; check_bundle(co, I["번들작업"], cp, ez, cj)
        brows = []
        if "BTOB" in I:
            I["BTOB"].r = CRITERIA["BTOB_네이처"]; brows = check_btob(co, I["BTOB"], ez, cp)
        if "이동" in I:
            I["이동"].r = CRITERIA["이동_네이처"]; check_move(co, I["이동"], ym, brows)
        stock_rows, _ = stock_sheet(co.wb_v)
        prev_rows = prev_shared_stock(prev) if prev else []
        prev_orig_rows = None
        if prev_orig:
            try:
                prev_orig_rows = [{"name": p["name"], "lot": p["lot"], "zone": p["zone"], "G": p["G"]} for p in prev_shared_stock(prev_orig)]
            except Exception:
                prev_orig_rows = None
        prev_lots = {(p["name"], p["lot"]) for p in (prev_orig_rows or prev_rows)}
        if "입고" in I:
            I["입고"].r = CRITERIA["입고"]; check_inbound_nature(co, I["입고"], base, stock_rows, prev_lots)
        # 보관료
        it = I["보관료"]; it.r = CRITERIA["보관료_네이처"]
        # 입고 기준표로 확정된 품목 반영: 입고 PLT 정정이 있으면 보관에도 같은 기준 적용(기준표 per_plt 사용)
        changed, prod_new, prod_billed, sub = analyze_storage(co, it, base, inbound_rows(co), prev_rows, prev_orig_rows)
        it.changed = changed
        g25f = str(ws_f["G25"].value)
        m = re.search(r"-\s*(\d{4,})", g25f)
        corr_amt = it.correct * RATE_PLT
        q = [f"보관 PLT {it.E:.0f}=>{it.correct:.0f} (상품 {prod_billed:.0f}=>{prod_new:.0f})"]
        if m:
            q.append(f"G25 수식에 {int(m.group(1)):,}원 차감이 남아 있음(전월 수식 잔존 의심) → 정정 시 {corr_amt:,.0f}")
            co.findings.append(f"요약 G25 `{g25f}` — 차감 {int(m.group(1)):,}원이 보관료 수식에 포함")
        it.q = "; ".join(q)
        # 전월 차감
        if "전월차감" in I and prev:
            it2 = I["전월차감"]; it2.r = CRITERIA["전월차감"]
            pv_shared = openpyxl.load_workbook(prev, data_only=True).worksheets[0]
            pv_orig_E = num(openpyxl.load_workbook(prev_orig, data_only=True).worksheets[0]["E25"].value) if prev_orig else None
            claimed = (pv_orig_E - num(pv_shared["E25"].value)) * RATE_PLT if pv_orig_E else None
            msg = []
            if claimed is not None:
                msg.append(f"전월 클레임 {pv_orig_E:.0f}→{num(pv_shared['E25'].value):.0f}장 = {claimed:,.0f}원 / 반영 {-it2.G:,.0f}원"
                           + (" 일치" if abs(claimed + it2.G) < 1 else " 불일치"))
            if extra_vat:
                sup = round(extra_vat / 1.1)
                msg.append(f"소급 미수령 {extra_vat:,.0f}원(부가세 포함) → 공급가 {sup:,.0f} 추가 시 G47 = {it2.G - sup:,.0f}")
            it2.q = "; ".join(msg) if msg else "운영자 확인"
            it2.todo.append("전월 공유본이 태영에 보낸 최종본인지 확인")
    return co


# ───────────────────────── 출력 ─────────────────────────
def to_bgr(rgb):
    rgb = rgb[-6:]
    return int(rgb[0:2], 16) + int(rgb[2:4], 16) * 256 + int(rgb[4:6], 16) * 65536


def write_excel(co: Company, dst: Path):
    import win32com.client as w
    shutil.copyfile(co.bill, dst)
    xl = w.DispatchEx("Excel.Application")
    xl.Visible = False; xl.DisplayAlerts = False; xl.AskToUpdateLinks = False
    try:
        wb = xl.Workbooks.Open(str(dst), UpdateLinks=0)
        ws = wb.Worksheets(1)
        for col, h in zip("KLMOPQR", ["수량", "단가", "금액", "GAP", "GAP(%)", "검토 결과", "판단 기준"]):
            ws.Range(f"{col}24").Value = h
        for it in co.items.values():
            r = it.row
            if it.prevE is not None:
                ws.Range(f"K{r}").Value = it.prevE or None
                ws.Range(f"L{r}").Value = it.prevF or None
                ws.Range(f"M{r}").Value = it.prevG
            ws.Range(f"O{r}").Formula = f"=G{r}-M{r}"
            ws.Range(f"P{r}").Formula = f'=IFERROR(G{r}/M{r}-1,"")'
            ws.Range(f"Q{r}").Value = it.q
            ws.Range(f"R{r}").Value = it.r
        for sheet, edits in co.sheet_edits.items():
            s = wb.Worksheets(sheet)
            for r, c, v, fill, bold in edits:
                cell = s.Cells(r, c)
                if v is not None:
                    cell.Formula = v if isinstance(v, str) else v
                if fill:
                    if isinstance(fill, tuple):
                        cell.Interior.ThemeColor = fill[1]; cell.Interior.TintAndShade = fill[2]
                    else:
                        cell.Interior.Color = to_bgr(fill)
                if bold:
                    cell.Font.Bold = True
            for c, wd in co.widths.get(sheet, {}).items():
                s.Columns(c).ColumnWidth = wd
        wb.Save(); wb.Close(False)
    finally:
        xl.Quit()


def report(cos, files, out: Path):
    L = [f"# 태영 {files['year']}-{files['month']:02d} 청구서 검토 결과 (자동)", "",
         "기준: `reference/billing_review_criteria.md`. Q = 요약 시트 검토 결과 초안.", ""]
    for co in cos:
        L += [f"## {co.name}", "", "| 행 | 항목 | 당월 | 전월 | Q (검토 결과) |", "|---|---|---|---|---|"]
        for it in sorted(co.items.values(), key=lambda x: x.row):
            pv = "" if it.prevG is None else f"{it.prevG:,.0f}"
            L.append(f"| {it.row} | {it.label} | {it.G:,.0f} | {pv} | {it.q} |")
        L += ["", "### 근거"]
        for it in sorted(co.items.values(), key=lambda x: x.row):
            if it.notes:
                L.append(f"- **{it.label} ({it.row}행)**: " + " / ".join(it.notes))
            for c in getattr(it, "changed", []):
                L.append(f"  - 보관내역 {c[0]}행 {c[1]}: {c[2]:.0f} → {c[3]}")
        todo = [(it.label, t) for it in co.items.values() for t in it.todo]
        if todo or co.findings:
            L += ["", "### 확인 필요"]
            L += [f"- [{a}] {t}" for a, t in todo]
            L += [f"- {f}" for f in co.findings]
        L.append("")
    out.write_text("\n".join(L), encoding="utf-8")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("month_dir")
    ap.add_argument("--extra-deduction-vat", type=float, default=0, help="이전 소급 미수령분(부가세 포함)")
    ap.add_argument("--no-excel", action="store_true")
    ap.add_argument("--out-dir", help="출력 폴더 (기본: 월 폴더/검토)")
    a = ap.parse_args()
    md = Path(a.month_dir)
    files = find_files(md)
    ez = load_ez(files["ez"])
    cp = coupang_month(files["coupang"], files["year"], files["month"]) if files["coupang"] else {}
    cos = []
    for comp in ("캐처스", "네이처뉴트리션"):
        if files[comp][0]:
            cos.append(run_company(comp, files, ez, cp, a.extra_deduction_vat if comp != "캐처스" else 0))
    od = Path(a.out_dir) if a.out_dir else md / "검토"
    od.mkdir(parents=True, exist_ok=True)
    out = od / f"Claude_검토결과_{files['year']}-{files['month']:02d}.md"
    report(cos, files, out)
    print("report:", out)
    if not a.no_excel:
        for co in cos:
            dst = od / f"{co.bill.stem} - 검토 (Claude 작성).xlsx"
            write_excel(co, dst)
            print("excel:", dst)


if __name__ == "__main__":
    main()
