# -*- coding: utf-8 -*-
"""
이익률 계산기 — Streamlit 웹앱

실행:  웹앱실행.bat  더블클릭
       또는  streamlit run app.py

계산 로직은 엔진.py 를 그대로 쓴다 (배치 버전과 결과 동일).
"""

import io
import json
import os
import sys
import time
from datetime import datetime
from pathlib import Path

# 웹 서버(Streamlit Cloud)는 시간대가 UTC 라 시각이 9시간 늦게 나왔다 → 한국 시간으로 맞춘다.
# (Windows 에는 tzset 이 없지만 PC 자체가 한국 시간이라 그대로 둔다)
os.environ["TZ"] = "Asia/Seoul"
if hasattr(time, "tzset"):
    time.tzset()


def kst(dt):
    """DB 에서 온 시각(UTC) → 한국 시간으로 표시용"""
    if dt is not None and getattr(dt, "tzinfo", None) is not None:
        return dt.astimezone()
    return dt

import pandas as pd
import streamlit as st

BASE = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE))

import engine as E  # noqa: E402
import auth  # noqa: E402
import db  # noqa: E402
import card_capture as CC  # noqa: E402
import streamlit.components.v1 as _components  # noqa: E402

# 캡쳐 후 Ctrl+V 로 바로 이미지를 받는 칸 (paste_image/index.html)
_paste_image = _components.declare_component(
    "paste_image", path=str(Path(__file__).parent / "paste_image"))

MASTER = BASE / "이익률 마스터.xlsx"
OVERRIDE = BASE / "원가보정.xlsx"
CONFIG = BASE / "입력" / "설정.xlsx"
OUT_DIR = BASE / "결과"

st.set_page_config(page_title="이익률 계산기", page_icon="📊", layout="wide")

WON = "{:,.0f}"

# ---------------------------------------------------------------- 화면 스타일
def apply_theme():
    """theme.css 를 읽어 적용 (없으면 기본 모양 그대로)"""
    f = BASE / "theme.css"
    if f.exists():
        st.markdown("<style>{}</style>".format(f.read_text(encoding="utf-8")),
                    unsafe_allow_html=True)


apply_theme()

# ---- 비밀번호를 통과해야 아래 화면이 보인다
if not auth.require_password():
    st.stop()

USE_DB = db.enabled()


# Supabase 읽기 캐시 — 화면을 누를 때마다(Streamlit 은 매번 처음부터 다시 실행)
# DB 에 새로 접속해 같은 파일을 또 받아오지 않도록 결과를 잠시 기억해 둔다.
# 저장·계산·삭제 뒤에는 db_fresh() 로 비워서 최신 값이 바로 보이게 한다.
@st.cache_data(ttl=600, show_spinner=False)
def db_read(fn_name, *args):
    return getattr(db, fn_name)(*args)


def db_fresh():
    db_read.clear()



# ---------------------------------------------------------------- 설정 읽기/쓰기
@st.cache_data(show_spinner=False)
def read_config_defaults(mtime):
    """입력/설정.xlsx 에서 기본값을 읽어온다 (없으면 엔진 기본값)"""
    sources = [("마진율표", "2026년 유통 마진율 및 예외단가리스트.xlsx"),
               ("구마스터", "이익률 마스터.xlsx")]
    years = E.DEFAULT_YEARS
    channels = [dict(c) for c in E.DEFAULT_CHANNELS]
    cards_all = {}          # {기준월: [(결제수단, 금액, 요율), ...]}
    samples_all = {}        # {기준월: 금액}
    period = datetime.now().strftime("%Y-%m")

    # DB 가 연결돼 있으면 DB 를 먼저 본다 (클라우드에는 설정.xlsx 가 없다)
    if db.enabled():
        try:
            ch = db.load_channels()
            if ch:
                channels = ch
            cards_all = db.load_cards() or {}
            samples_all = db.load_samples() or {}
            period = db.get_setting("period") or period
            return sources, years, channels, cards_all, samples_all, period
        except Exception:
            pass          # DB 가 잠깐 안 되면 파일로 넘어간다

    if not CONFIG.exists():
        return sources, years, channels, cards_all, samples_all, period
    wb = E.open_wb(CONFIG, data_only=True)
    try:
        if "기준파일" in wb.sheetnames:
            ws = wb["기준파일"]
            hr, col = E.find_header(ws, {"name": ["이름"], "path": ["파일경로"]})
            if hr is not None:
                for _f, _al in (("use", ["사용"]), ("years", ["최근연도수"])):
                    _, o2 = E.find_header(ws, {_f: _al})
                    if o2:
                        col.update(o2)
                found = []
                for row in ws.iter_rows(min_row=hr + 1, values_only=True):
                    p = str(E._pick(row, col, "path") or "").strip()
                    if not p:
                        continue
                    if "use" in col and not E.is_yes(E._pick(row, col, "use")):
                        continue
                    nm = str(E._pick(row, col, "name") or "").strip() or Path(p).stem
                    found.append((nm, p))
                    if "years" in col:
                        _n = E.num(E._pick(row, col, "years"))
                        if _n >= 1:
                            years = int(_n)
                if found:
                    sources = found
        if "채널설정" in wb.sheetnames:
            ws = wb["채널설정"]
            hr, col = E.find_header(ws, {
                "name": ["채널명"], "file": ["파일명"], "seller": ["셀러수수료적용"],
                "card": ["카드수수료적용"], "sample": ["샘플비용적용"]})
            if hr is not None:
                _, opt = E.find_header(ws, {"base": ["셀러수수료기본율"]})
                if opt:
                    col.update(opt)
                found = []
                for row in ws.iter_rows(min_row=hr + 1, values_only=True):
                    nm = E._pick(row, col, "name")
                    fn = str(E._pick(row, col, "file") or "").strip()
                    if not nm or not str(nm).strip():
                        continue
                    nm = str(nm).strip()
                    if nm.startswith("*") or not fn:
                        continue
                    found.append({
                        "name": nm, "file": fn,
                        "seller": E.is_yes(E._pick(row, col, "seller")),
                        "card": E.is_yes(E._pick(row, col, "card")),
                        "sample": E.is_yes(E._pick(row, col, "sample")),
                        "fee_base": (E.rate(E._pick(row, col, "base")) or 0.0) if "base" in col else 0.0,
                    })
                if found:
                    channels = found

        if "카드수수료" in wb.sheetnames:
            ws = wb["카드수수료"]
            hr, col = E.find_header(ws, {"method": ["결제수단"],
                                         "amount": ["정상금액", "결제금액", "금액"],
                                         "rate": ["수수료율", "수수료"]})
            if hr is not None:
                _, opt = E.find_header(ws, {"month": ["기준월"]})
                if opt:
                    col.update(opt)
                for row in ws.iter_rows(min_row=hr + 1, values_only=True):
                    m = E._pick(row, col, "method")
                    if not m or not str(m).strip() or E.norm(m) == "합계":
                        continue
                    mon = str(E._pick(row, col, "month") or "").strip() if "month" in col else ""
                    cards_all.setdefault(mon, []).append(
                        (str(m).strip(), E.num(E._pick(row, col, "amount")),
                         E.rate(E._pick(row, col, "rate")) or 0.0))

        if "샘플비용" in wb.sheetnames:
            ws = wb["샘플비용"]
            hr, col = E.find_header(ws, {"item": ["항목"], "amount": ["금액"]})
            if hr is not None:
                _, opt = E.find_header(ws, {"month": ["기준월"]})
                if opt:
                    col.update(opt)
                for row in ws.iter_rows(min_row=hr + 1, values_only=True):
                    it = E._pick(row, col, "item")
                    if not it or not str(it).strip() or E.norm(it) == "합계":
                        continue
                    mon = str(E._pick(row, col, "month") or "").strip() if "month" in col else ""
                    samples_all[mon] = samples_all.get(mon, 0.0) + E.num(E._pick(row, col, "amount"))

        if "기간" in wb.sheetnames:
            for row in wb["기간"].iter_rows(values_only=True):
                if row and E.norm(row[0]) == "기준월":
                    for v in row[1:]:
                        if v is not None and str(v).strip():
                            period = str(v).strip()
                            break
    finally:
        wb.close()
    return sources, years, channels, cards_all, samples_all, period


def save_config(period, sources, years, ch_df, cards_now, smp_year, cards_all, samples_all):
    """현재 화면 값을 입력/설정.xlsx 로 저장.
       카드수수료·샘플비용은 **다른 달 값을 지우지 않고** 이번 달분만 갱신한다."""
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill

    HDR = PatternFill("solid", fgColor="D9E1F2")
    IN = PatternFill("solid", fgColor="FFF2CC")

    def head(ws, row, names, widths):
        from openpyxl.utils import get_column_letter
        for i, n in enumerate(names, start=1):
            c = ws.cell(row, i, n)
            c.font, c.fill = Font(bold=True), HDR
            c.alignment = Alignment(horizontal="center")
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "기간"
    head(ws, 3, ["항목", "값"], [16, 20])
    ws.cell(4, 1, "기준월")
    ws.cell(4, 2, period).fill = IN

    ws = wb.create_sheet("기준파일")
    ws.cell(1, 1, "원가·셀러수수료를 읽어올 파일. 위에 있는 파일이 우선합니다.").font = Font(bold=True)
    ws.cell(2, 1, "* 파일명만 적으면 이 폴더 기준, 전체 경로(공유폴더·OneDrive)도 됩니다.").font = Font(size=9, color="808080")
    ws.cell(5, 1, "* 실행할 때마다 그 경로의 최신 파일을 그대로 읽습니다.").font = Font(size=9, color="808080")
    head(ws, 7, ["순서", "이름", "파일경로", "사용", "최근연도수"], [6, 16, 68, 8, 12])
    for i, (nm, p) in enumerate(sources, start=8):
        ws.cell(i, 1, i - 7)
        ws.cell(i, 2, nm)
        ws.cell(i, 3, p).fill = IN
        c = ws.cell(i, 4, "O")
        c.alignment = Alignment(horizontal="center")
        c.fill = IN
        if i == 8:
            yc = ws.cell(i, 5, int(years))
            yc.alignment = Alignment(horizontal="center")
            yc.fill = IN

    ws = wb.create_sheet("채널설정")
    head(ws, 3, ["채널명", "파일명", "셀러수수료적용", "카드수수료적용", "샘플비용적용",
                 "셀러수수료기본율"], [16, 22, 15, 15, 14, 16])
    for i, (_, row) in enumerate(ch_df.iterrows(), start=4):
        ws.cell(i, 1, str(row["채널명"]))
        ws.cell(i, 2, str(row["파일명"]))
        for j, k in enumerate(["셀러수수료", "카드수수료", "샘플비용"], start=3):
            c = ws.cell(i, j, "O" if bool(row[k]) else "X")
            c.alignment = Alignment(horizontal="center")
            c.fill = IN
        c = ws.cell(i, 6, float(row["셀러수수료 기본율"]))
        c.number_format, c.fill = "0.00%", IN

    # 카드수수료 — 기존 월은 그대로 두고 이번 달만 교체
    merged_cards = {k: list(v) for k, v in (cards_all or {}).items()}
    merged_cards[period] = [(m, a, r) for m, a, r in cards_now]
    ws = wb.create_sheet("카드수수료")
    ws.cell(1, 1, "스룩 결제수단별 금액 (월별로 쌓입니다)").font = Font(bold=True)
    ws.cell(2, 1, "* 웹앱에서 입력하면 자동으로 여기에 저장됩니다.").font = Font(size=9, color="808080")
    head(ws, 4, ["기준월", "결제수단", "정상금액", "수수료율"], [12, 16, 16, 12])
    i = 5
    for mon in sorted(merged_cards, key=lambda x: (x == "", x)):
        for m, a, r in merged_cards[mon]:
            ws.cell(i, 1, mon)
            ws.cell(i, 2, m)
            c = ws.cell(i, 3, float(a))
            c.number_format, c.fill = "#,##0", IN
            c = ws.cell(i, 4, float(r))
            c.number_format, c.fill = "0.00%", IN
            i += 1
    ws.freeze_panes = "A5"

    # 샘플비용 — 화면의 12개월 값으로 그 해를 갱신, 다른 해는 유지
    merged_smp = dict(samples_all or {})
    for mon, amt in (smp_year or {}).items():
        merged_smp[mon] = amt
    ws = wb.create_sheet("샘플비용")
    ws.cell(1, 1, "자체 부담 비용 (월별로 쌓입니다)").font = Font(bold=True)
    ws.cell(2, 1, "* 웹앱에서 입력하면 자동으로 여기에 저장됩니다. 지난 달 값은 지우지 마세요.").font = Font(size=9, color="808080")
    head(ws, 4, ["기준월", "항목", "금액"], [12, 26, 16])
    i = 5
    for mon in sorted(merged_smp, key=lambda x: (x == "", x)):
        ws.cell(i, 1, mon)
        ws.cell(i, 2, "자체샘플+이벤트지원")
        c = ws.cell(i, 3, float(merged_smp[mon]))
        c.number_format, c.fill = "#,##0", IN
        i += 1
    ws.freeze_panes = "A5"

    CONFIG.parent.mkdir(exist_ok=True)
    wb.save(CONFIG)


def append_overrides(typed, names, force=False):
    """화면에서 넣은 원가를 원가보정.xlsx [원가보정] 시트에 추가/갱신한다.
       force=False → 우선적용 X (기준 파일에 값이 없을 때만 쓰임)
       force=True  → 우선적용 O (결과 화면에서 직접 고친 값 — 기준 파일보다 우선)"""
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill

    IN = PatternFill("solid", fgColor="FFF2CC")
    today = datetime.now().strftime("%y.%m.%d")

    if OVERRIDE.exists():
        wb = openpyxl.load_workbook(OVERRIDE)
        ws = wb["원가보정"] if "원가보정" in wb.sheetnames else wb.worksheets[0]
        hr, col = E.find_header(ws, {"code": ["상품코드"], "cost": ["원가"]})
        for f, al in (("force", ["우선적용"]), ("name", ["품목명(참고)", "품목명"]),
                      ("note", ["비고"])):
            _, o = E.find_header(ws, {f: al})
            if o:
                col.update(o)
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "원가보정"
        ws.cell(1, 1, "기준 파일에 없는 원가를 여기에 적습니다").font = Font(bold=True)
        for i, h in enumerate(["상품코드", "원가", "우선적용", "품목명(참고)", "채널", "비고"], 1):
            ws.cell(5, i, h).font = Font(bold=True)
        hr, col = 5, {"code": 1, "cost": 2, "force": 3, "name": 4, "note": 6}

    # 이미 있는 코드는 값만 갱신
    where = {}
    for r in range(hr + 1, ws.max_row + 1):
        k = E.code_key(ws.cell(r, col["code"]).value)
        if k:
            where[k] = r
    nxt = ws.max_row + 1
    n = 0
    for k, v in typed.items():
        raw, nm = names.get(k, (k, ""))
        r = where.get(k)
        if r is None:
            r, nxt = nxt, nxt + 1
            ws.cell(r, col["code"], raw)
        c = ws.cell(r, col["cost"], float(v))
        c.number_format, c.fill = "#,##0", IN
        if "force" in col:
            fc = ws.cell(r, col["force"], "O" if force else "X")
            fc.alignment = Alignment(horizontal="center")
            fc.fill = IN
        if "name" in col and nm:
            ws.cell(r, col["name"], nm)
        if "note" in col:
            ws.cell(r, col["note"], "{} 화면에서 직접 {}".format(today, "수정" if force else "입력"))
        n += 1
    wb.save(OVERRIDE)
    return n


def append_fee_overrides(typed):
    """화면에서 고친 셀러수수료율을 원가보정.xlsx [셀러수수료보정] 시트에 추가/갱신한다."""
    import openpyxl
    from openpyxl.styles import Font
    wb = openpyxl.load_workbook(OVERRIDE) if OVERRIDE.exists() else openpyxl.Workbook()
    if not OVERRIDE.exists():
        wb.active.title = "원가보정"
        for i, h in enumerate(["상품코드", "원가", "우선적용", "품목명(참고)", "채널", "비고"], 1):
            wb.active.cell(5, i, h).font = Font(bold=True)
    if "셀러수수료보정" in wb.sheetnames:
        ws = wb["셀러수수료보정"]
        hr, col = E.find_header(ws, {"code": ["상품코드"], "fee": ["셀러수수료"]})
    else:
        hr, col = None, None
    if hr is None:
        ws = wb.create_sheet("셀러수수료보정") if "셀러수수료보정" not in wb.sheetnames else ws
        ws.cell(1, 1, "상품코드").font = Font(bold=True)
        ws.cell(1, 2, "셀러수수료").font = Font(bold=True)
        hr, col = 1, {"code": 1, "fee": 2}
    where = {E.code_key(ws.cell(r, col["code"]).value): r
             for r in range(hr + 1, ws.max_row + 1) if ws.cell(r, col["code"]).value}
    nxt = ws.max_row + 1
    for k, v in typed.items():
        r = where.get(k)
        if r is None:
            r, nxt = nxt, nxt + 1
            ws.cell(r, col["code"], k)
        ws.cell(r, col["fee"], float(v)).number_format = "0.00%"
    wb.save(OVERRIDE)
    return len(typed)


def remove_file_overrides(cost_codes, fee_codes):
    """원가보정.xlsx 에서 해당 코드 줄을 지운다 (되돌리기)"""
    import openpyxl
    if not OVERRIDE.exists():
        return 0
    wb = openpyxl.load_workbook(OVERRIDE)
    n = 0
    for sheet, codes, al in (("원가보정", cost_codes, {"code": ["상품코드"]}),
                             ("셀러수수료보정", fee_codes, {"code": ["상품코드"]})):
        if not codes or sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        hr, col = E.find_header(ws, al)
        if hr is None:
            continue
        for r in range(ws.max_row, hr, -1):
            if E.code_key(ws.cell(r, col["code"]).value) in codes:
                ws.delete_rows(r)
                n += 1
    wb.save(OVERRIDE)
    return n


def save_report(period, xlsx, summary=""):
    """그 달의 결과 엑셀을 보관"""
    fname = "{} 이익률.xlsx".format(period)
    if db.enabled():
        try:
            db.save_month_report(period, fname, xlsx, summary)
            db_fresh()
            return
        except Exception:
            pass
    try:
        OUT_DIR.mkdir(exist_ok=True)
        (OUT_DIR / fname).write_bytes(xlsx)
    except OSError:
        pass


def load_report(period):
    """(파일명, bytes, 요약, 저장시각) 또는 None"""
    if db.enabled():
        try:
            got = db_read("load_month_report", period)
            if got:
                return got
        except Exception:
            pass
    f = OUT_DIR / "{} 이익률.xlsx".format(period)
    if f.exists():
        import datetime as _dt
        return (f.name, f.read_bytes(), "",
                _dt.datetime.fromtimestamp(f.stat().st_mtime))
    return None


def list_reports():
    if db.enabled():
        try:
            return db_read("list_month_reports")
        except Exception:
            pass
    import datetime as _dt, re as _re
    out = []
    if OUT_DIR.is_dir():
        for f in sorted(OUT_DIR.glob("* 이익률.xlsx"), reverse=True):
            m = _re.match(r"(\d{4}-\d{2})", f.name)
            if m:
                out.append((m.group(1), f.name, "",
                            _dt.datetime.fromtimestamp(f.stat().st_mtime)))
    return out


INPUT_DIR_SAVE = BASE / "결과" / "입력보관"


def save_month_files(period, files):
    """그 달에 쓴 매출 파일을 보관 — 페이지를 나갔다 와도 결과가 남도록"""
    if not files:
        return
    if db.enabled():
        try:
            db.save_month_files(period, files)
            db_fresh()
            return
        except Exception:
            pass
    try:
        d = INPUT_DIR_SAVE / period
        d.mkdir(parents=True, exist_ok=True)
        want = {"{}__{}".format(ch, fn): data for ch, (fn, data) in files.items()}
        for old in d.glob("*"):
            if old.name not in want:          # 이번에 없는 것만 지운다
                old.unlink()
        for name, data in want.items():
            f = d / name
            if not f.exists() or f.read_bytes() != data:
                f.write_bytes(data)           # 똑같으면 안 건드림 -> 파일 시각 보존
    except OSError:
        pass


CHECK_FILE_LOCAL = BASE / "결과" / "원가확인.json"


def load_cost_checks(period):
    """그 달에 원가를 확인한 결과 {"채널|코드": 원가 또는 "file"}"""
    try:
        if db.enabled():
            raw = db.get_setting("cost_check:" + period)
            return json.loads(raw) if raw else {}
        allm = json.loads(CHECK_FILE_LOCAL.read_text(encoding="utf-8"))
        return allm.get(period, {})
    except Exception:
        return {}


def save_cost_checks(period, checks):
    if db.enabled():
        db.save_setting("cost_check:" + period, json.dumps(checks, ensure_ascii=False))
        return "Supabase"
    try:
        allm = json.loads(CHECK_FILE_LOCAL.read_text(encoding="utf-8"))
    except Exception:
        allm = {}
    allm[period] = checks
    CHECK_FILE_LOCAL.parent.mkdir(parents=True, exist_ok=True)
    CHECK_FILE_LOCAL.write_text(json.dumps(allm, ensure_ascii=False, indent=1), encoding="utf-8")
    return "원가확인.json"


def load_month_files(period):
    """{채널명: (파일명, bytes)}  없으면 {}"""
    if db.enabled():
        try:
            got = db_read("load_month_files", period)
            if got:
                return got
        except Exception:
            pass
    out = {}
    try:
        d = INPUT_DIR_SAVE / period
        if d.is_dir():
            for f in d.glob("*__*"):
                ch, fn = f.name.split("__", 1)
                out[ch] = (fn, f.read_bytes())
    except OSError:
        pass
    return out


# 한 채널에 파일을 여러 개 올릴 수 있다. 보관할 때는 '유통', '유통#2', '유통#3' ... 처럼
# 채널명 뒤에 번호를 붙여 따로 저장한다 (DB 표 구조는 그대로).
FILE_NO = "#"


def _file_order(key, name):
    if key == name:
        return 1
    tail = key[len(name) + len(FILE_NO):]
    return int(tail) if tail.isdigit() else 9999


def ch_files(files, name):
    """files 에서 그 채널의 파일 목록 [(파일명, bytes), ...] — 올린 순서대로"""
    keys = [k for k, v in (files or {}).items()
            if (k == name or k.startswith(name + FILE_NO)) and v and v[1]]
    return [files[k] for k in sorted(keys, key=lambda k: _file_order(k, name))]


def ch_file_keys(files, name):
    """ch_files 와 같은 순서의 보관 키 목록 ('유통', '유통#2', ...) — 등록 시각 조회용"""
    keys = [k for k, v in (files or {}).items()
            if (k == name or k.startswith(name + FILE_NO)) and v and v[1]]
    return sorted(keys, key=lambda k: _file_order(k, name))


def pack_ch_files(name, items):
    """[(파일명, bytes), ...] → {'유통': ..., '유통#2': ..., ...}"""
    return {(name if i == 0 else "{}{}{}".format(name, FILE_NO, i + 1)): it
            for i, it in enumerate(items)}


def add_ch_files(items, new_items):
    """기존 파일 목록에 새 파일을 더한다.
       이름이 같아도 내용이 다르면 둘 다 남긴다 (이카운트 파일은 이름이 같은 경우가 많다).
       내용이 똑같은 파일만 두 번 넣지 않는다 (매출 이중 집계 방지).
       반환: (새 목록, 건너뛴 파일명 목록)"""
    out = list(items)
    skipped = []
    for fn, data in new_items:
        if any(d == data for _, d in out):
            skipped.append(fn)
            continue
        out.append((fn, data))
    return out, skipped

def fmt_when(ts):
    """등록 시각을 '2026-12-14 10:44 (오늘)' 처럼 보기 좋게 (한국 시간 기준)"""
    import datetime as _dt
    if not isinstance(ts, _dt.datetime):
        return ""
    if ts.tzinfo:                      # DB 의 timestamptz → 한국 시간으로 환산
        kst = _dt.timezone(_dt.timedelta(hours=9))
        ts, now = ts.astimezone(kst), _dt.datetime.now(kst)
    else:                              # 내 PC 파일 시각은 이미 현지 시간
        now = _dt.datetime.now()
    days = (now.date() - ts.date()).days
    tag = "오늘" if days == 0 else "어제" if days == 1 else (
        "%d일 전" % days if days > 1 else "")
    out = ts.strftime("%Y-%m-%d %H:%M")
    return "%s (%s)" % (out, tag) if tag else out


def load_month_file_times(period):
    """{채널명: 등록 시각}  — 매출 파일을 언제 올렸는지. 없으면 {}"""
    if db.enabled():
        try:
            got = db_read("month_file_times", period)
            if got:
                return got
        except Exception:
            pass
    out = {}
    try:
        import datetime as _dt
        d = INPUT_DIR_SAVE / period
        if d.is_dir():
            for f in d.glob("*__*"):
                ch = f.name.split("__", 1)[0]
                out[ch] = _dt.datetime.fromtimestamp(f.stat().st_mtime)
    except OSError:
        pass
    return out


HISTORY_FILE = BASE / "결과" / "월별추이.json"


def save_history(period, results, total):
    """이 달 결과를 이력에 남긴다 (DB 우선, 없으면 결과/월별추이.json)"""
    rows = [{"period": period, "channel": r["ch"]["name"], "sales": r["sales"],
             "cost": r["cost"], "fee": r["fee"], "card": r.get("card", 0),
             "sample": r.get("sample", 0), "profit": r["profit"],
             "delivery": r["delivery_sales"]} for r in results]
    rows.append({"period": period, "channel": "전체", "sales": total["sales"],
                 "cost": total["cost"], "fee": total["fee"], "card": total["card"],
                 "sample": total["sample"], "profit": total["profit"],
                 "delivery": total["delivery"]})
    if db.enabled():
        try:
            db.save_month_result(period, results, total)
            db_fresh()
            return
        except Exception:
            pass
    try:
        import json
        old = []
        if HISTORY_FILE.exists():
            old = [x for x in json.loads(HISTORY_FILE.read_text(encoding="utf-8"))
                   if x.get("period") != period]
        HISTORY_FILE.parent.mkdir(exist_ok=True)
        HISTORY_FILE.write_text(json.dumps(old + rows, ensure_ascii=False, indent=1),
                                encoding="utf-8")
    except OSError:
        pass


def load_history():
    if db.enabled():
        try:
            return db_read("load_month_results")
        except Exception:
            pass
    try:
        import json
        if HISTORY_FILE.exists():
            return json.loads(HISTORY_FILE.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        pass
    return []


# ---------------------------------------------------------------- 기준 파일 로드 (캐시)
@st.cache_data(show_spinner="기준 파일 읽는 중...")
def load_lookups_cached(blobs):
    """blobs: ((라벨, 바이트, 태그), ...)  — 태그가 바뀌면 다시 읽는다"""
    return E.load_lookups([(lb, io.BytesIO(b)) for lb, b, _t in blobs])


@st.cache_data(show_spinner=False)
def load_override_cached(data, _tag):
    if data is None:
        return {}, {}
    return E.load_overrides(io.BytesIO(data))


def resolve_path(p):
    """설정에 적힌 경로 → 실제 경로 (상대경로는 이 폴더 기준)"""
    f = Path(str(p).strip().strip('"'))
    return f if f.is_absolute() else (BASE / f)


def stat_source(p):
    """경로를 '들여다보기만' 한다 (읽지는 않음). 구글드라이브·공유폴더에서도 빠르다."""
    try:
        f = resolve_path(p)
        if not f.exists():
            return {"path": f, "ok": False, "why": "파일 없음", "mtime": 0, "size": 0}
        s = f.stat()
        return {"path": f, "ok": True, "why": "", "mtime": s.st_mtime, "size": s.st_size}
    except OSError as e:
        return {"path": Path(str(p)), "ok": False, "why": "읽기 실패 ({})".format(e),
                "mtime": 0, "size": 0}


def when(ts):
    return datetime.fromtimestamp(ts).strftime("%Y-%m-%d %H:%M") if ts else "-"


# ---------------------------------------------------------------- 사이드바
NAV = {"데이터 입력": "input", "결과": "result"}
NAV_REV = {v: k for k, v in NAV.items()}


def remember(key, value):
    """다음에 열었을 때도 그대로 나오도록 보관 (DB 가 있을 때만)"""
    if not db.enabled():
        return
    try:
        db.save_setting(key, value)
    except Exception:
        pass


SAMPLE_MANUAL_FILE = BASE / "입력" / "샘플원가_직접입력.json"
SAMPLE_MANUAL_KEY = "sample_manual_cost"


def load_sample_manual():
    """샘플 '원가 못 찾음' 품목에 직접 넣어 기억해 둔 원가 {상품명␟옵션명: 원가}"""
    import json
    if "sample_manual" in st.session_state:
        return st.session_state["sample_manual"]
    data = {}
    try:
        if db.enabled():
            raw = db.get_setting(SAMPLE_MANUAL_KEY)
            data = json.loads(raw) if raw else {}
        elif SAMPLE_MANUAL_FILE.exists():
            data = json.loads(SAMPLE_MANUAL_FILE.read_text(encoding="utf-8"))
    except Exception:
        data = {}
    data = {k: float(v) for k, v in (data or {}).items() if v is not None}
    st.session_state["sample_manual"] = data
    return data


def save_sample_manual(data):
    """직접 넣은 샘플 원가를 보관한다 (DB 가 있으면 DB, 없으면 입력/샘플원가_직접입력.json)"""
    import json
    data = {k: float(v) for k, v in data.items() if v is not None}
    text = json.dumps(data, ensure_ascii=False)
    if db.enabled():
        db.save_setting(SAMPLE_MANUAL_KEY, text)
        where = "Supabase"
    else:
        SAMPLE_MANUAL_FILE.parent.mkdir(exist_ok=True)
        SAMPLE_MANUAL_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=1),
                                      encoding="utf-8")
        where = "입력/샘플원가_직접입력.json"
    st.session_state["sample_manual"] = data
    return where


def _ship_key(period, blob):
    """샘플 배송비 입력칸의 키 — 올린 엑셀 파일마다 다르게.
       파일이 바뀌면 새 칸이 되어 엑셀의 배송비 합계로 다시 채워지고,
       같은 파일에서는 직접 고친 값이 유지된다."""
    import hashlib
    data = blob[1] if blob and len(blob) > 1 and blob[1] else b""
    return "smpship_%s_%s" % (period, hashlib.md5(data).hexdigest()[:10])


def go(view):
    """메뉴와 화면을 함께 바꾼다.
       라디오는 이미 그려진 뒤라 직접 못 고치므로, 다음 실행에 반영되도록 예약한다.
       호출한 쪽에서 st.rerun() 을 해야 한다."""
    st.session_state["view"] = view
    st.session_state["_nav_pending"] = NAV_REV[view]
    st.session_state["_view_saved"] = view
    remember("view", view)


st.sidebar.title("📊 이익률 계산기")

defaults_key = CONFIG.stat().st_mtime if CONFIG.exists() else 0
def_sources, def_years, def_channels, def_cards_all, def_samples_all, def_period = read_config_defaults(defaults_key)
if USE_DB:
    # 위 값은 앱이 처음 켜질 때 한 번 읽어 둔 것이라(클라우드는 설정 파일이 없어 다시 읽지 않음)
    # 다른 달에 저장한 샘플비용·카드수수료가 안 보였다. 월별 값은 DB 에서 새로 읽는다.
    try:
        def_cards_all = db_read("load_cards") or def_cards_all
        def_samples_all = db_read("load_samples") or def_samples_all
    except Exception:
        pass

def split_period(p, fallback=None):
    """'2026-07' → (2026, 7). 이상하면 fallback(또는 오늘)"""
    try:
        return int(str(p)[:4]), int(str(p)[5:7])
    except (ValueError, TypeError):
        n = fallback or datetime.now()
        return n.year, n.month


def kst_now():
    """한국 시간 기준 현재 시각 (Streamlit Cloud 서버는 UTC 라서 월초에 하루 어긋날 수 있음)"""
    try:
        from zoneinfo import ZoneInfo
        return datetime.now(ZoneInfo("Asia/Seoul"))
    except Exception:
        from datetime import timedelta, timezone
        return datetime.now(timezone(timedelta(hours=9)))


# 페이지에 들어오면 마지막으로 골랐던 달이 아니라 항상 '이번 달'로 시작한다
if "period_year" not in st.session_state:
    _today = kst_now()
    _y, _m = _today.year, _today.month
    st.session_state["period_year"] = _y
    st.session_state["period_month"] = _m
if "period_override" in st.session_state:            # 월 버튼으로 옮겨온 경우
    _y, _m = split_period(st.session_state.pop("period_override"))
    st.session_state["period_year"] = _y
    st.session_state["period_month"] = _m

_now = kst_now().year
_years = {int(k[:4]) for k in list(def_cards_all) + list(def_samples_all)
          if len(str(k)) >= 4 and str(k)[:4].isdigit()}
_years |= {_now - 1, _now, _now + 1, st.session_state["period_year"]}
_years = sorted(_years)

st.sidebar.markdown("**기준월**")
_c1, _c2 = st.sidebar.columns(2)
_yy = _c1.selectbox("년", _years, key="period_year",
                    format_func=lambda x: "{}년".format(x), label_visibility="collapsed")
_mm = _c2.selectbox("월", list(range(1, 13)), key="period_month",
                    format_func=lambda x: "{}월".format(x), label_visibility="collapsed")
period = "{:04d}-{:02d}".format(_yy, _mm)
if st.session_state.get("_last_period") != period:
    st.session_state["_last_period"] = period
    remember("period", period)
st.sidebar.caption("결과 파일 이름이 됩니다 → `{} 이익률.xlsx`".format(period))

st.sidebar.divider()

# ---- 왼쪽 상단 메뉴
if "_nav_pending" in st.session_state:
    st.session_state["nav_menu"] = st.session_state.pop("_nav_pending")
if "nav_menu" not in st.session_state:
    _last = "input"
    if USE_DB:
        try:
            _last = db.get_setting("view", "input") or "input"
        except Exception:
            _last = "input"
    st.session_state["nav_menu"] = NAV_REV.get(
        st.session_state.get("view", _last), "데이터 입력")
_pick = st.sidebar.radio("메뉴", list(NAV), key="nav_menu", label_visibility="collapsed")
if st.session_state.get("view") != NAV[_pick]:
    # 결과가 없으면 아래에서 화면을 입력으로 되돌리므로, 여기만 보면 매번 '바뀜'으로 보인다.
    # 같은 값을 클릭마다 DB 에 또 쓰지 않도록 마지막으로 저장한 값과 비교한다.
    if st.session_state.get("_view_saved") != NAV[_pick]:
        st.session_state["_view_saved"] = NAV[_pick]
        remember("view", NAV[_pick])
st.session_state["view"] = NAV[_pick]
if NAV[_pick] == "result" and not st.session_state.get("out"):
    st.sidebar.caption("아직 계산 결과가 없습니다. **데이터 입력** 에서 계산하세요.")
st.sidebar.divider()


# 기준월에 해당하는 값 (없으면 가장 최근 달의 결제수단 구성을 금액 0으로 가져옴)
_extra = st.session_state.get("extra_cards", [])
if period in def_cards_all:
    def_cards = list(def_cards_all[period])
elif def_cards_all:
    _last = sorted(def_cards_all)[-1]
    def_cards = [(m, 0.0, r) for m, _a, r in def_cards_all[_last]]
else:
    def_cards = [(m, 0.0, r) for m, r in E.DEFAULT_CARDS]
_have = {m for m, _a, _r in def_cards}
for m in _extra:
    if m not in _have:
        def_cards.append((m, 0.0, 0.0275))
def_samples_by_month = dict(def_samples_all)

# ---------------------------------------------------------------- 기준 파일
# UI 는 '데이터 입력' 화면 위쪽에 그리고, 조회표 적재는 어느 화면에서든 돌아야 한다.
if USE_DB:
    _expanded, _src_notes, stats = [], [], []
else:
    _expanded, _src_notes = E.expand_sources(def_sources, BASE, def_years)
    stats = [(nm, str(f), stat_source(f)) for nm, f in _expanded]


def source_sig(uploaded=None):
    return ((period,)
            + tuple((nm, str(s["path"]), s["mtime"], s["size"]) for nm, _p, s in stats)
            + tuple((f.name, f.size) for f in (uploaded or [])))


def load_sources(uploaded=None, box=None):
    """기준 원가·요율을 읽어 세션에 담는다. box 가 있으면 오류를 거기 표시."""
    err = (box or st).error
    blobs = [("업로드:" + f.name, f.getvalue()) for f in (uploaded or [])]
    for nm, _p, s in stats:
        if s["ok"]:
            try:
                blobs.append((nm, s["path"].read_bytes()))
            except OSError as e:
                err("{} — 읽기 실패 ({})".format(nm, e))
    try:
        if USE_DB and blobs:
            # 웹에서 올린 기준 파일은 DB 에 보관한다. (전에는 그 화면에서만 쓰이고
            # 새로고침하면 사라져서, 올렸는데 저장이 안 된 것처럼 보였다)
            with st.spinner("올린 기준 파일을 저장하는 중..."):
                srcs = [(lb, io.BytesIO(b)) for lb, b in blobs]
                c, f, _cf, rep, org, nx = E.load_lookups(srcs)
                if not c and not f:
                    raise ValueError("올린 파일에서 원가·요율을 찾지 못했습니다. 마진율표가 맞는지 확인하세요.")
                cand = E.collect_candidates([(lb, io.BytesIO(b)) for lb, b in blobs])
                # 마진율표 형식이 아닌 파일(구마스터 등)은 후보표가 안 나오므로
                # 읽은 원가를 날짜 없는 후보로 넣어 월별 계산에도 쓰이게 한다.
                _have = {x[0] for x in cand}
                cand += [(k, v, org.get(k) or blobs[0][0], None, -1, 900000 + i)
                         for i, (k, v) in enumerate(c.items()) if k not in _have]
                db.save_uploaded_lookups(
                    cand, c, f, org, nx,
                    "웹 업로드 {} — 원가 {:,} / 요율 {:,}".format(
                        ", ".join(lb.replace("업로드:", "") for lb, _b in blobs), len(c), len(f)))
                db_fresh()
            st.session_state["_src_saved_msg"] = (
                "올린 기준 파일을 저장했습니다 — 원가 {:,}건 · 요율 {:,}건. "
                "다음에 열어도, 다른 사람이 열어도 이 원가로 계산됩니다.".format(len(c), len(f)))
            blobs = []          # 아래에서 DB(올린 파일 + 기존 파일 합본)로 다시 읽는다
        if USE_DB and not blobs:
            with st.spinner("기준 원가 불러오는 중..."):
                d_cost, d_fee, d_origin = db.load_lookups_asof(period)
                d_names = db.load_name_index()
            st.session_state["lookups"] = {
                "sig": source_sig(uploaded), "cost": d_cost, "fee": d_fee, "conflicts": [],
                "report": [{"label": "Supabase", "format": "DB", "cost": len(d_cost),
                            "fee": len(d_fee), "cost_new": len(d_cost), "fee_new": len(d_fee)}],
                "origin": d_origin, "names": d_names, "at": datetime.now()}
        elif blobs:
            with st.spinner("기준 파일 읽는 중..."):
                c, f, cf, rep, org, nx = E.load_lookups(
                    [(lb, io.BytesIO(b)) for lb, b in blobs], E.month_cutoff(period))
            st.session_state["lookups"] = {
                "sig": source_sig(uploaded), "cost": c, "fee": f, "conflicts": cf,
                "report": rep, "origin": org, "names": nx, "at": datetime.now()}
    except Exception as e:
        err(str(e))


# 기준월이 바뀌면 그 달 기준으로 원가를 다시 읽는다.
# (마진율표는 기재날짜별로 값이 달라서, 8월 기준 원가로 7월을 계산하면 틀린다)
_lk = st.session_state.get("lookups")
if _lk is not None and _lk.get("sig") and _lk["sig"][0] != period:
    st.session_state["lookups"] = None

# 아직 한 번도 안 읽었으면 어느 화면이든 먼저 읽어둔다
if st.session_state.get("lookups") is None:
    load_sources()

loaded = st.session_state.get("lookups")
cost = fee = conflicts = src_report = origin = None
names = {"exact": {}, "core": {}}
if loaded:
    cost, fee = loaded["cost"], loaded["fee"]
    conflicts, src_report, origin = loaded["conflicts"], loaded["report"], loaded["origin"]
    names = loaded.get("names") or {"exact": {}, "core": {}}


def render_source_panel():
    """데이터 입력 화면 위쪽에 그리는 기준 파일 패널"""
    global cost, fee, conflicts, src_report, origin, loaded, names
    with st.expander("📁 기준 파일 — 원가·셀러수수료를 어디서 읽는지", expanded=False):
        c1, c2 = st.columns([3, 2])
        with c1:
            up_ = st.file_uploader("기준 파일 직접 올리기 (선택 · 최우선 적용 · 올리면 바로 저장)",
                                   type=["xlsx", "xlsm"], accept_multiple_files=True,
                                   key="up_src")
            for nm, p, s in stats:
                if s["ok"]:
                    st.caption("**{}** · 파일 수정 {}".format(nm, when(s["mtime"])))
                else:
                    st.error("{} — {}  ({})".format(nm, s["why"], p))
            for _n in _src_notes:
                if "없" in _n or "못" in _n:
                    st.error(_n)
        with c2:
            b1, b2 = st.columns(2)
            do_up = b1.button("🔄 업데이트", width="stretch",
                              help="기준 파일을 지금 다시 읽습니다")
            if b2.button("상태 새로고침", width="stretch",
                         help="파일이 바뀌었는지만 확인"):
                db_fresh()
                st.rerun()
            # 새로 올린 기준 파일은 버튼을 누르지 않아도 바로 DB 에 저장한다
            _usig = tuple((f.name, f.size) for f in (up_ or []))
            new_up = bool(_usig) and st.session_state.get("src_up_saved") != _usig
            if new_up:
                st.session_state["src_up_saved"] = _usig
                do_up = True
            cur = st.session_state.get("lookups")
            if (cur is not None and cur["sig"] != source_sig(up_) and not do_up
                    and not (USE_DB and _usig)):
                st.warning("기준 파일이 바뀌었습니다. **🔄 업데이트** 를 눌러 반영하세요.")
            if do_up:
                db_fresh()
                load_sources(up_)
                st.rerun()
            if st.session_state.get("_src_saved_msg"):
                st.success(st.session_state.pop("_src_saved_msg"))
            if src_report:
                for r in src_report:
                    st.caption("· {} — 원가 {:,} (신규 {:,}) · 요율 {:,}".format(
                        r["label"], r["cost"], r["cost_new"], r["fee"]))
                st.success("합계 원가 {:,}건 · 셀러수수료 {:,}건".format(len(cost), len(fee)))
                st.caption("읽은 시각 {}".format(cur["at"].strftime("%m-%d %H:%M:%S")))
            elif not stats and not USE_DB:
                st.error("읽을 기준 파일이 없습니다. 입력/설정.xlsx [기준파일] 시트를 확인하세요.")


st.sidebar.divider()
ov_bytes, ov_tag = None, ""
if USE_DB:
    try:
        override, fee_override = db_read("load_overrides")
    except Exception as e:
        override, fee_override = {}, {}
        st.sidebar.error("보정 읽기 실패: {}".format(e))
    st.sidebar.caption("보정(DB) — 원가 {:,}건 · 요율 {:,}건".format(len(override), len(fee_override)))
elif OVERRIDE.exists() and st.sidebar.toggle("원가보정.xlsx 사용", value=True):
    ov_bytes = OVERRIDE.read_bytes()
    ov_tag = "{}:{}".format(OVERRIDE, OVERRIDE.stat().st_mtime)
    override, fee_override = load_override_cached(ov_bytes, ov_tag)
    st.sidebar.caption("보정 — 원가 {:,}건 · 요율 {:,}건".format(len(override), len(fee_override)))
else:
    override, fee_override = load_override_cached(None, "")


st.sidebar.divider()
if USE_DB:
    _ls = None
    try:
        _ls = db_read("last_sync")
    except Exception:
        pass
    st.sidebar.success("☁️ Supabase 연결됨")
    if _ls:
        st.sidebar.caption("마지막 동기화 {} · {}".format(
            kst(_ls["synced_at"]).strftime("%Y-%m-%d %H:%M"), _ls["detail"]))
    else:
        st.sidebar.caption("아직 동기화 기록이 없습니다. 사무실 PC 에서 `동기화.bat` 을 실행하세요.")
else:
    _prob = None
    try:
        _prob = db.url_problem()
    except Exception:
        pass
    if _prob:
        st.sidebar.warning("DB 미연결 — " + _prob)
    st.sidebar.caption("💾 파일 모드 (이 PC 의 엑셀 파일 사용)")
auth.logout_button()


# ---------------------------------------------------------------- 매출통계 캡쳐 → 카드 금액
@st.cache_data(show_spinner="캡쳐에서 숫자 읽는 중...", max_entries=20)
def _read_capture_cached(png_bytes):
    from PIL import Image
    return CC.read_capture(Image.open(io.BytesIO(png_bytes)))


def save_card_amounts(period, def_cards):
    """자동으로 채운 카드 정상금액을 바로 DB 에 저장 (저장 버튼을 안 눌러도 남도록)"""
    if not USE_DB:
        return
    rows = []
    for i, (m, a, r) in enumerate(def_cards):
        amt = st.session_state.get("card_amt_%s_%d" % (period, i), a)
        pct = st.session_state.get("card_rt_%s_%d" % (period, i))
        rows.append((m, float(amt or 0.0), float(pct) / 100.0 if pct is not None else float(r)))
    try:
        db.save_cards(period, rows)
        db_fresh()
    except Exception as e:
        st.session_state["_card_save_err"] = str(e)


def card_capture_box(period, def_cards):
    """'매출내역 기간 통계' 화면을 캡쳐해 붙여넣으면 결제수단별 결제합계를 아래 칸에 채운다."""
    methods = [m for m, _a, _r in def_cards]
    if st.session_state.get("_cap_flash"):
        st.success(st.session_state.pop("_cap_flash"))
    with st.expander("📷 매출통계 화면 캡쳐로 자동 입력 (결제합계 기준)",
                     expanded=bool(st.session_state.get("cap_open_" + period))):
        if not CC.available():
            st.info("이 서버에는 글자인식 프로그램(tesseract)이 없어 캡쳐를 읽을 수 없습니다. "
                    "웹 앱에서는 자동으로 설치되고, 이 PC 에서 쓰려면 "
                    "[Tesseract 설치 파일](https://github.com/UB-Mannheim/tesseract/wiki) 로 "
                    "설치하면서 **Korean** 언어를 체크하세요.")
            return
        st.caption("쇼핑몰 관리자 **매출내역 기간 통계** 표를 캡쳐(Win+Shift+S)한 뒤 "
                   "이 화면에서 바로 **Ctrl+V** 하세요. 결제수단 이름과 **결제합계** 열이 보이게 캡쳐하면 됩니다.")
        pasted = _paste_image(key="cap_paste_%s" % period, default=None)
        img_bytes = None
        if pasted and pasted.get("data"):
            import base64
            img_bytes = base64.b64decode(pasted["data"])
        if not img_bytes:
            return
        _sig = hash(img_bytes)
        if st.session_state.get("cap_applied_" + period) == _sig:
            st.caption("이 캡쳐의 금액은 이미 아래 칸에 채웠습니다. 다른 달이면 새로 캡쳐해 붙여넣으세요.")
            return
        st.session_state["cap_open_" + period] = True
        try:
            got = _read_capture_cached(img_bytes)
        except Exception as e:
            st.error("캡쳐를 읽지 못했습니다 — {}".format(e))
            return
        st.image(img_bytes, width=520)
        if not got["rows"]:
            st.warning("표에서 결제수단별 금액을 찾지 못했습니다. "
                       "**결제건수 ~ 결제합계** 열이 모두 보이게 다시 캡쳐해 주세요.")
            with st.expander("글자인식이 읽은 원본 (잘못 읽을 때 확인용)"):
                st.code("\n".join(got.get("raw") or []) or "(없음)", language=None)
            return

        # 읽은 이름 → 화면의 결제수단. 못 맞추면 순서대로 남은 결제수단을 넣고 표시해 둔다.
        used, rows = set(), []
        for r in got["rows"]:
            m = CC.match_method(r["label"], [x for x in methods if x not in used])
            how = r.get("how", "")
            if m is None:
                m = next((x for x in methods if x not in used), None)
                how = (how + " · " if how else "") + "결제수단은 순서로 추정"
            if m:
                used.add(m)
            rows.append({"결제수단": m, "읽은 이름": r["label"] or "(못 읽음)",
                         "결제합계": r["total"], "확인": how})
        df = pd.DataFrame(rows)
        s_sum = float(df["결제합계"].sum())
        if got["subtotal"] is not None:
            if abs(got["subtotal"] - s_sum) < 1:
                st.success("읽은 금액 합계 {} 원 = 캡쳐의 소계와 일치합니다.".format(WON.format(s_sum)))
            else:
                st.warning("읽은 금액 합계 {} 원이 캡쳐의 소계 {} 원과 다릅니다. "
                           "아래 숫자를 캡쳐와 비교해 고쳐 주세요."
                           .format(WON.format(s_sum), WON.format(got["subtotal"])))
        else:
            st.info("읽은 금액 합계 {} 원 — 캡쳐와 같은지 확인하세요.".format(WON.format(s_sum)))
        ed = st.data_editor(
            df, width="stretch", hide_index=True, key="cap_ed_%s_%d" % (period, hash(img_bytes)),
            disabled=["읽은 이름", "확인"],
            column_config={
                "결제수단": st.column_config.SelectboxColumn(options=methods, required=False),
                "결제합계": st.column_config.NumberColumn(format="%d", min_value=0.0)})
        with st.expander("글자인식이 읽은 원본 (잘못 읽을 때 확인용)"):
            st.code("\n".join(got.get("raw") or []) or "(없음)", language=None)
        if st.button("이 금액으로 카드수수료 칸 채우기", type="primary",
                     key="cap_apply_%s" % period, width="stretch"):
            amt = {}
            for _i, r in ed.iterrows():
                if r["결제수단"] and not pd.isna(r["결제합계"]):
                    amt[r["결제수단"]] = amt.get(r["결제수단"], 0.0) + float(r["결제합계"])
            for i, m in enumerate(methods):
                # 캡쳐에 없는 결제수단은 0 으로 (지난달 값이 남지 않도록)
                st.session_state["card_amt_%s_%d" % (period, i)] = float(amt.get(m, 0.0))
            save_card_amounts(period, def_cards)
            st.session_state["cap_open_" + period] = False
            st.session_state["cap_applied_" + period] = _sig
            st.session_state["_cap_flash"] = "캡쳐의 결제합계로 {}개 결제수단을 채웠습니다.".format(len(amt))
            st.rerun()


# ---------------------------------------------------------------- 본문
def run_calc(snap=None):
    """저장된 입력값으로 계산. 화면에서 직접 넣은 원가(manual_cost)도 함께 적용.
       반환: (성공여부, 사유목록)"""
    snap = snap or st.session_state.get("calc_snapshot")
    if not snap:
        return False, ["계산에 쓸 입력값이 없습니다. 입력 화면에서 다시 계산해 주세요."]

    manual = st.session_state.get("manual_cost", {})
    ov = dict(snap["override"])
    for k, v in manual.items():
        if k and v is not None:
            # 0원도 그대로 적용한다 (원가가 정말 0인 품목이 있다).
            # 우선적용 False → 기준 파일에 값이 생기면 그쪽이 이긴다.
            # 이미 기억해 둔 값을 화면에서 고친 경우도 새 값으로 바꾼다 (우선적용 O 는 그대로).
            if k not in ov or not ov[k][1]:
                ov[k] = (float(v), False)

    checks = load_cost_checks(snap["period"])
    results, errs = [], []
    file_checks = []          # 파일마다 (채널, 파일명, 점검 정보) — 매출 합계 확인용
    for ch in snap["channels"]:
        got = ch_files(snap["files"], ch["name"])
        if not got:
            errs.append("{} — 파일 없음 (건너뜀)".format(ch["name"]))
            continue
        # 여러 파일이면 행을 이어 붙여 한 채널로 계산한다.
        # 하나라도 못 읽으면 일부만 합친 숫자가 나오지 않도록 그 채널은 통째로 건너뛴다.
        rows, bad, infos = [], None, []
        for fname, data in got:
            try:
                _r, _info = E.read_sales_report(io.BytesIO(data), fname)
            except Exception as e:
                bad = "{} ({}) — {}".format(ch["name"], fname, e)
                break
            rows.extend(_r)
            infos.append((ch["name"], fname, _info))
        if bad:
            errs.append(bad + "  → 이 채널은 계산에서 빠졌습니다. 파일을 고쳐 다시 올리거나 지워 주세요.")
            file_checks.append((ch["name"], bad.split(" — ")[0], None))
            continue
        file_checks.extend(infos)
        for _ch, _fn, _i in infos:
            # 계산에서 빠진 매출을 숨기지 않고 알린다
            if _i["nocode_amt"]:
                errs.append("{} ({}) — 품목코드가 빈 줄 {}개, 판매액 {:,.0f}원이 계산에서 빠졌습니다{}. "
                            "이카운트에서 코드를 채워 다시 받으세요."
                            .format(_ch, _fn, _i["nocode_n"], _i["nocode_amt"],
                                    " (예: {})".format(", ".join(_i["nocode_examples"]))
                                    if _i["nocode_examples"] else ""))
            for _t, _n, _a in _i.get("other_sheets", []):
                if _a:
                    errs.append("{} ({}) — '{}' 시트만 읽었습니다. 다른 시트 '{}' 의 판매액 "
                                "{:,.0f}원({}줄)은 계산에 들어가지 않았습니다. 필요하면 따로 저장해 "
                                "파일로 추가해 주세요.".format(_ch, _fn, _i["sheet"], _t, _a, _n))
        results.append(E.calc_channel(ch, rows, snap["cost"], snap["fee"],
                                      ov, snap["fee_override"], snap["origin"], checks))
    if not results:
        st.session_state.pop("out", None)
        return False, errs

    total = E.apply_totals(results, snap["card_total"], snap["sample"])
    wb = E.build_report(results, total, snap["cards"], snap["card_total"],
                        snap["sample_items"], snap["sample"], snap["conflicts"],
                        snap["period"])
    buf = io.BytesIO()
    wb.save(buf)
    st.session_state["out"] = {
        "results": results, "total": total, "errs": errs, "file_checks": file_checks,
        "xlsx": buf.getvalue(), "period": snap["period"],
        "manual_used": {k: v for k, v in manual.items() if v is not None},
    }
    save_history(snap["period"], results, total)     # 월별 추이 그래프용 이력
    save_month_files(snap["period"], snap["files"])   # 다음에 열어도 결과가 보이도록
    save_report(snap["period"], buf.getvalue(),       # 결과 엑셀도 달마다 보관
                "상품매출 {:,.0f} / 이익 {:,.0f} / {:.2f}%".format(
                    total["sales"], total["profit"], total["margin"] * 100))
    return True, errs


_prev = (st.session_state.get("calc_snapshot") or {}).get("files", {})

# ---- 그 달의 저장된 결과를 되살린다
#      처음 열었을 때뿐 아니라 **기준월을 바꿨을 때도** 다시 불러온다.
#      (전에는 한 번만 복원해서, 8월로 바꿔도 7월 결과가 그대로 남아 있었다)
_out_now = st.session_state.get("out")
_stale = (_out_now is None) or (_out_now.get("period") != period)
if _stale and st.session_state.get("restored_for") != period:
    st.session_state["restored_for"] = period
    if _out_now is not None:
        st.session_state.pop("out", None)        # 다른 달 결과가 남지 않게
        st.session_state.pop("calc_snapshot", None)
        st.session_state.pop("manual_cost", None)
    _saved = load_month_files(period)
    if _saved and cost:
        _snap = {
            "channels": [dict(c) for c in def_channels], "files": _saved,
            "cost": cost, "fee": fee, "origin": origin, "conflicts": conflicts or [],
            "override": override, "fee_override": fee_override,
            "cards": [], "card_total": 0.0,
            "sample_items": [], "sample": 0.0, "period": period,
        }
        # 그 달의 비용은 설정에서 다시 읽어 채운다
        _c = def_cards_all.get(period, [])
        _snap["cards"], _snap["card_total"] = E.card_rows_total(_c)
        _sm = float(def_samples_by_month.get(period, 0.0))
        _snap["sample_items"], _snap["sample"] = [("자체샘플+이벤트지원", _sm)], _sm
        _sf = load_month_files(period + "#샘플").get("샘플")
        if _sf and _sf[1] and cost:
            try:
                _sr, _ = E.read_samples(io.BytesIO(_sf[1]))
                _sa = E.match_samples(_sr, period, names, cost,
                                      manual=load_sample_manual())
                _sh = float(st.session_state.get(_ship_key(period, _sf), _sa["ship"]))
                _snap["sample_items"] = [("샘플 상품원가(자체부담)", _sa["goods"]),
                                         ("샘플 배송비", _sh)]
                _snap["sample"] = _sa["goods"] + _sh
            except Exception:
                pass
        with st.spinner("{} 저장된 결과 불러오는 중...".format(period)):
            _ok, _ = run_calc(_snap)
        if _ok:
            st.session_state["calc_snapshot"] = _snap
            st.session_state["restored_from_save"] = True
            if st.session_state.get("view") != "input":
                go("result")
            st.rerun()
    else:
        st.session_state["no_data_for"] = period    # 그 달 자료가 없다

VIEW = st.session_state.setdefault("view", "input")

if VIEW == "result" and not st.session_state.get("out"):
    _miss = st.session_state.get("no_data_for")
    st.session_state["view"] = VIEW = "input"       # 결과가 없으면 입력 화면
    if _miss == period:
        st.warning("**{}** 은 아직 계산한 자료가 없습니다. "
                   "아래에서 매출 파일을 올리고 **이익률 계산** 을 누르세요.".format(period))

if VIEW == "result":
    _o = st.session_state["out"]
    _c1, _c2 = st.columns([3, 1])
    _c1.title("{} 이익률 결과".format(_o["period"]))
    _c2.write("")
    if _c2.button("← 데이터 입력으로", width="stretch"):
        go("input")
        st.rerun()
    if st.session_state.pop("restored_from_save", False):
        st.info("저장해 둔 **{}** 자료로 다시 계산했습니다. "
                "새 자료로 바꾸려면 왼쪽 메뉴의 **데이터 입력** 으로 가서 파일을 다시 올리세요."
                .format(_o["period"]))
else:
    st.title("이익률 계산")
if VIEW == "input":
    st.caption("이카운트 매출 파일을 올리면 채널별 이익률을 계산합니다. "
               "배송비는 매출=원가로 처리하여 이익에서 제외됩니다.")

    render_source_panel()

    # ---- 채널 설정 (업로더보다 먼저 정의해야 하므로 위에 두되, 접어 둔다)
    with st.expander("⚙️ 채널 설정  —  채널을 추가하거나 비용 차감 대상을 바꿀 때만"):
        st.markdown("채널을 추가하거나 비용 차감 대상을 바꿀 때만 수정하세요. "
                    "**카드수수료·샘플비용은 총액이므로 한 채널에만 체크**하는 것이 맞습니다.")
        ch_df = st.data_editor(
            pd.DataFrame([{
                "채널명": c["name"], "파일명": c["file"],
                "셀러수수료": c["seller"], "카드수수료": c["card"], "샘플비용": c["sample"],
                "셀러수수료 기본율": c.get("fee_base", 0.0),
            } for c in def_channels]),
            num_rows="dynamic", width="stretch", key="ch_editor",
            column_config={
                "채널명": st.column_config.TextColumn(required=True),
                "파일명": st.column_config.TextColumn(help="배치 실행 시 입력/ 폴더에서 찾을 이름"),
                "셀러수수료": st.column_config.CheckboxColumn(help="상품별 셀러수수료를 차감"),
                "카드수수료": st.column_config.CheckboxColumn(help="카드수수료 총액을 차감"),
                "샘플비용": st.column_config.CheckboxColumn(help="샘플비용 총액을 차감"),
                "셀러수수료 기본율": st.column_config.NumberColumn(
                    format="percent", min_value=0.0, max_value=1.0, step=0.01,
                    help="기준 파일에 요율이 없을 때 적용 (0.15 = 15%)"),
            })
        channels = [{
            "name": str(r["채널명"]).strip(), "file": str(r["파일명"] or "").strip(),
            "seller": bool(r["셀러수수료"]), "card": bool(r["카드수수료"]),
            "sample": bool(r["샘플비용"]), "fee_base": float(r["셀러수수료 기본율"] or 0.0),
        } for _, r in ch_df.iterrows() if str(r["채널명"]).strip()]

    # ---- ① 매출 파일
    st.subheader("① 이카운트 매출 파일")
    st.caption("채널별로 다운로드한 파일을 올려주세요. 필요한 열: "
               "`품목명[규격]코드` · `수량` · `판매액`  "
               "(`품목그룹3코드` 가 있으면 배송비를 자동 분리합니다)")
    st.caption("올린 파일은 **그 달에 자동으로 보관**됩니다. 새로고침하거나 나갔다 들어와도 그대로 남습니다.")
    st.caption("한 채널에 파일을 **여러 개** 올릴 수 있습니다 (예: 유통 파일 2개). "
               "올린 파일의 매출을 모두 합쳐 그 채널로 계산합니다. "
               "파일을 고쳐 다시 올릴 때는 예전 파일을 **지우기** 로 빼 주세요 (둘 다 남으면 매출이 두 번 더해집니다).")
    kept = load_month_files(period)                  # 그 달에 보관해 둔 파일
    kept_times = load_month_file_times(period)       # 언제 올렸는지
    cols = st.columns(min(len(channels), 4) or 1)

    def _save_channel(name, items):
        """그 채널의 파일 목록만 바꿔서 그 달 보관분 전체를 다시 저장"""
        rest = {k: v for k, v in kept.items()
                if v and v[1] and k != "__없음__"
                and not (k == name or k.startswith(name + FILE_NO))}
        rest.update(pack_ch_files(name, items))
        save_month_files(period, rest or {"__없음__": ("", b"")})

    for i, ch in enumerate(channels):
        name = ch["name"]
        with cols[i % len(cols)]:
            # 올린 파일은 바로 보관 목록으로 옮기고 올리기 칸은 비운다 (번호를 바꿔 새 칸으로)
            nkey = "upn_%s_%s" % (period, name)
            ups = st.file_uploader(name, type=["xlsx", "xlsm", "csv"],
                                   accept_multiple_files=True,
                                   key="upm_%s_%s_%d" % (period, name,
                                                         st.session_state.get(nkey, 0)))
            mine = ch_files(kept, name)
            mine_keys = ch_file_keys(kept, name)   # 시각 조회용 키
            if ups:
                merged, skipped = add_ch_files(mine, [(u.name, u.getvalue()) for u in ups])
                _save_channel(name, merged)
                st.session_state[nkey] = st.session_state.get(nkey, 0) + 1
                if skipped:
                    st.session_state["_up_flash"] = (
                        "{} — 이미 올린 파일과 내용이 같아 건너뛰었습니다: {}"
                        .format(name, ", ".join(skipped)))
                st.rerun()
            # 목록은 st.empty 안에 통째로 그린다. 파일 수가 줄어도 지운 줄이
            # 흐린 채로 화면에 남지 않게 하려는 것 (Streamlit 은 사라진 위젯을 잠시 흐리게 남긴다)
            _box = st.empty().container()
            if mine:
                for j, (_fn, _data) in enumerate(mine):
                    _c = _box.columns([3, 2], vertical_alignment="center")
                    _w = fmt_when(kept_times.get(mine_keys[j])) if j < len(mine_keys) else ""
                    _c[0].caption("✅ {}. **{}** · {:,.0f}KB".format(j + 1, _fn, len(_data) / 1024)
                                  + ("  \n🕒 {} 등록".format(_w) if _w else ""))
                    # 버튼 key 에 파일 내용 크기를 넣어, 지운 뒤 번호가 당겨져도 다른 파일 버튼으로 착각하지 않게
                    if _c[1].button("지우기", key="delfile_%s_%s_%d_%d" % (period, name, j, len(_data))):
                        _save_channel(name, [x for k, x in enumerate(mine) if k != j])
                        st.rerun()
            else:
                _box.caption("아직 없음")

    if st.session_state.get("_up_flash"):
        st.warning(st.session_state.pop("_up_flash"))

    have = ["{}({})".format(ch["name"], len(ch_files(kept, ch["name"])))
            if len(ch_files(kept, ch["name"])) > 1 else ch["name"]
            for ch in channels if ch_files(kept, ch["name"])]
    if have:
        st.success("{} 에 채널 {}개 — {}".format(period, len(have), " · ".join(have)))

    st.divider()

    # ---- ② 비용 입력 (같은 페이지)
    st.subheader("② 비용 입력")
    if True:
        year = period[:4] if len(period) >= 4 and period[:4].isdigit() else str(datetime.now().year)

        st.subheader("카드수수료  ·  {}".format(period))
        st.caption("월을 눌러 옮겨 다니며 입력하세요. 선택한 달이 **기준월**이 되어 계산에 쓰입니다. "
                   "결제수단별 **정상금액**만 채우면 수수료가 자동 계산됩니다.")

        # ---- 스룩페이 매출통계 파일로 자동 입력
        srk = st.file_uploader(
            "스룩페이 매출통계 파일 올리기  (매출/정산 → 엑셀 내려받기)",
            type=["xlsx", "xlsm"], key="up_srook_%s" % period,
            help="결제수단별 [정상금액]을 읽어 아래 칸을 자동으로 채웁니다. "
                 "수수료는 아래 요율로 계산합니다.")
        srk_key = period + "#스룩페이"
        if srk is None:
            # 올려 둔 파일이 있으면 다시 보여 준다 (금액은 이미 저장돼 있어 다시 채우지 않음)
            _kept_srk = load_month_files(srk_key).get("스룩페이")
            if _kept_srk and _kept_srk[1] and ("srook_" + period) not in st.session_state:
                try:
                    st.session_state["srook_" + period] = E.read_srookpay(io.BytesIO(_kept_srk[1]))
                except Exception:
                    pass
            if _kept_srk and _kept_srk[1]:
                _srk_when = fmt_when(load_month_file_times(srk_key).get("스룩페이"))
                st.caption("✅ 보관됨 — **{}**".format(_kept_srk[0])
                           + ("  \n🕒 {} 등록".format(_srk_when) if _srk_when else ""))
        if srk is not None:
            sig = "{}:{}:{}".format(period, srk.name, srk.size)
            try:
                sk = E.read_srookpay(io.BytesIO(srk.getvalue()))
                st.session_state["srook_" + period] = sk
                if st.session_state.get("srook_applied") != sig:
                    # 위치가 아니라 **결제수단 이름**으로 맞춘다 (순서가 다를 수 있음)
                    slot = {E.norm(m): i for i, (m, _a, _r) in enumerate(def_cards)}
                    unmatched = []
                    for m, a, _f, _r in sk["rows"]:
                        i = slot.get(E.norm(m))
                        if i is None:
                            unmatched.append(m)
                            continue
                        st.session_state["card_amt_%s_%d" % (period, i)] = float(a)
                    # 파일에는 없는 결제수단은 0 으로 (지난달 값이 남지 않도록)
                    in_file = {E.norm(m) for m, _a, _f, _r in sk["rows"]}
                    for i, (m, _a, _r) in enumerate(def_cards):
                        if E.norm(m) not in in_file:
                            st.session_state["card_amt_%s_%d" % (period, i)] = 0.0
                    # 파일과 채운 금액을 바로 DB 에 저장
                    save_month_files(srk_key, {"스룩페이": (srk.name, srk.getvalue())})
                    save_card_amounts(period, def_cards)
                    st.session_state["srook_unmatched"] = unmatched
                    st.session_state["srook_applied"] = sig
                    st.rerun()
            except Exception as e:
                st.error("스룩페이 파일을 읽지 못했습니다 — {}".format(e))

        # ---- '매출내역 기간 통계' 화면 캡쳐로 자동 입력 (결제합계 기준)
        card_capture_box(period, def_cards)

        sk = st.session_state.get("srook_" + period)
        if sk:
            pf, pt = sk["period_from"], sk["period_to"]
            want = period                                   # 예: 2026-08
            ok_month = (not pf) or (pf[:7] == want and pt[:7] == want)
            msg = "스룩페이 자료 **{} ~ {}** · 정상금액 합계 {} 원".format(
                pf or "?", pt or "?", WON.format(sk["total_amount"]))
            (st.success if ok_month else st.warning)(msg)
            if not ok_month:
                st.warning("이 파일의 기간이 기준월({})과 다릅니다. 월을 확인하세요.".format(period))
            _um = st.session_state.get("srook_unmatched") or []
            if _um:
                st.warning("아래 목록에 없는 결제수단이라 채우지 못했습니다: **{}**  "
                           "→ [결제수단 추가·삭제] 에서 같은 이름으로 추가하세요.".format(", ".join(_um)))

        # 월 이동 버튼 — 누르면 그 달로 기준월이 바뀐다
        mrow = st.columns(12)
        for m in range(1, 13):
            key_m = "{}-{:02d}".format(year, m)
            label = "{}월{}".format(m, " ●" if key_m == period else "")
            if mrow[m - 1].button(label, key="mtab_%s" % key_m,
                                  type="primary" if key_m == period else "secondary",
                                  width="stretch"):
                st.session_state["period_override"] = key_m
                st.rerun()
        st.write("")

        CARD_W = [2, 2, 1.1, 0.35, 2]        # 결제수단 / 정상금액 / 수수료율 / % / 수수료
        h = st.columns(CARD_W)
        for c, t in zip(h, ["결제수단", "정상금액", "수수료율", "", "수수료"]):
            c.markdown("**{}**".format(t) if t else "")

        cards_in, amt_sum, fee_sum = [], 0.0, 0.0
        for i, (m, a, r) in enumerate(def_cards):
            c = st.columns(CARD_W)
            c[0].markdown("<div style='padding-top:.55rem'>{}</div>".format(m), unsafe_allow_html=True)
            amt = c[1].number_input("정상금액 " + m, min_value=0.0, value=float(a), step=1000.0,
                                    format="%.0f", key="card_amt_%s_%d" % (period, i),
                                    label_visibility="collapsed")
            # 수수료율은 퍼센트로 입력받는다 (2.75 → 0.0275)
            pct = c[2].number_input("수수료율 " + m, min_value=0.0, max_value=100.0,
                                    value=round(float(r) * 100, 4), step=0.05, format="%.2f",
                                    key="card_rt_%s_%d" % (period, i), label_visibility="collapsed")
            c[3].markdown("<div style='padding-top:.55rem;color:#64748B'>%</div>",
                          unsafe_allow_html=True)
            rt = pct / 100.0
            f = amt * rt
            c[4].markdown("<div style='padding-top:.55rem;text-align:right'>{}</div>".format(
                WON.format(f) if f else "-"), unsafe_allow_html=True)
            cards_in.append((m, amt, rt))
            amt_sum += amt
            fee_sum += f

        t = st.columns(CARD_W)
        t[0].markdown("**합계**")
        t[1].markdown("<div style='text-align:right'><b>{}</b></div>".format(WON.format(amt_sum)),
                      unsafe_allow_html=True)
        t[4].markdown("<div style='text-align:right'><b>{}</b></div>".format(WON.format(fee_sum)),
                      unsafe_allow_html=True)
        cards, card_total = E.card_rows_total(cards_in)


        with st.expander("결제수단 추가·삭제"):
            new_m = st.text_input("추가할 결제수단 이름", key="card_new")
            cc = st.columns(2)
            if cc[0].button("추가", key="card_add") and new_m.strip():
                st.session_state["extra_cards"] = st.session_state.get("extra_cards", []) + [new_m.strip()]
                st.rerun()
            if cc[1].button("추가한 결제수단 모두 지우기", key="card_clr"):
                st.session_state["extra_cards"] = []
                st.rerun()
            st.caption("추가한 결제수단은 저장하면 설정.xlsx 에 남습니다.")

        st.divider()

        st.subheader("샘플비용  ·  {}".format(period))
        st.caption("샘플 리스트 엑셀을 올리면 **날짜로 그 달만 골라** '자체부담' 줄을 합산합니다. "
                   "**상품단가가 적힌 줄은 그 금액을 그대로** 쓰고, 비어 있는 줄만 "
                   "기준 파일(마진율표)에서 원가를 찾습니다. 배송비는 따로 입력합니다. "
                   "**기준월({})** 의 금액이 이번 계산에 차감됩니다.".format(period))

        # 월 이동 버튼 (카드수수료와 동일 — 기준월이 함께 바뀝니다)
        srow = st.columns(12)
        for mth in range(1, 13):
            key_m = "{}-{:02d}".format(year, mth)
            if srow[mth - 1].button("{}월{}".format(mth, " ●" if key_m == period else ""),
                                    key="smtab_%s" % key_m,
                                    type="primary" if key_m == period else "secondary",
                                    width="stretch"):
                st.session_state["period_override"] = key_m
                st.rerun()
        st.write("")

        # ---- 샘플 리스트 엑셀 → 자동 계산
        smp_key = period + "#샘플"
        up_smp = st.file_uploader(
            "샘플 발주/지원 리스트 올리기 (선택)", type=["xlsx", "xlsm"],
            key="up_smp_%s" % period,
            help="첫 시트에 날짜·구분·상품명·옵션명이 있는 파일. "
                 "**구분이 '자체부담'인 줄만** 원가에 반영하고, 날짜로 기준월을 가릅니다.")
        smp_blob = None
        if up_smp is not None:
            smp_blob = (up_smp.name, up_smp.getvalue())
            if st.session_state.get("smpfile_saved") != (smp_key, up_smp.name, up_smp.size):
                save_month_files(smp_key, {"샘플": smp_blob})
                st.session_state["smpfile_saved"] = (smp_key, up_smp.name, up_smp.size)
        else:
            _got = load_month_files(smp_key)
            if _got.get("샘플") and _got["샘플"][1]:
                smp_blob = _got["샘플"]

        auto = None
        if smp_blob:
            if not cost:
                st.warning("기준 원가를 먼저 읽어야 샘플 원가를 찾을 수 있습니다.")
            else:
                try:
                    _srows, _ssheet = E.read_samples(io.BytesIO(smp_blob[1]))
                    auto = E.match_samples(_srows, period, names, cost,
                                           manual=load_sample_manual())
                except Exception as e:
                    st.error("샘플 파일을 읽지 못했습니다 — {}".format(e))

        if auto is not None:
            n_ok, n_no = len(auto["items"]), len(auto["missing"])
            st.caption("**{}** · 첫 시트 `{}` · 전체 {:,}줄".format(
                smp_blob[0], _ssheet, len(_srows)))
            if n_ok + n_no == 0:
                st.warning("이 파일에 **{}** 의 '자체부담' 줄이 없습니다. "
                           "위에서 다른 달을 골라 보세요.".format(period))
            _m1, _m2, _m3 = st.columns(3)
            _m1.metric("자체부담 상품원가", WON.format(auto["goods"]) + " 원",
                       help="파일의 상품단가 (비어 있으면 마진율표 원가 x 수량)")
            _m2.metric("파일의 배송비 합계", WON.format(auto["ship"]) + " 원")
            _m3.metric("원가 매칭", "{} / {} 줄".format(n_ok, n_ok + n_no),
                       help="샘플 파일의 줄 중 상품명+옵션명으로 기준 파일에서 원가를 찾은 줄 수")
            smp_manual = load_sample_manual()
            if st.session_state.get("_smp_flash"):
                st.success(st.session_state.pop("_smp_flash"))
            if n_no:
                # 파일의 줄 수(n_no)와 표에 보이는 품목 수(같은 상품명+옵션명은 한 줄)가 달라
                # 헷갈리지 않도록 품목 수를 앞에 쓴다.
                n_no_items = len({mm_["key"] for mm_ in auto["missing"]})
                _no_txt = ("{}개 품목".format(n_no_items) if n_no_items == n_no
                           else "{}개 품목 (파일에서 {}줄)".format(n_no_items, n_no))
                st.warning("**{}**은 기준 파일에서 원가를 찾지 못했습니다. "
                           "아래 `원가(직접입력)` 칸에 1개당 원가를 넣고 "
                           "[입력한 원가 기억하기] 를 누르세요.".format(_no_txt))
                with st.expander("원가를 못 찾은 {} — 직접 입력".format(_no_txt), expanded=True):
                    # 같은 상품명+옵션명은 한 줄로 모아 보여준다
                    _grp = {}
                    for mm_ in auto["missing"]:
                        g = _grp.setdefault(mm_["key"], {"상품명": mm_["name"], "옵션명": mm_["opt"],
                                                        "수량": 0.0, "_key": mm_["key"]})
                        g["수량"] += mm_["qty"] or 1
                    _sdf = pd.DataFrame([{**g, "원가(직접입력)": None} for g in _grp.values()])
                    _sdf["원가(직접입력)"] = pd.to_numeric(_sdf["원가(직접입력)"], errors="coerce")
                    smiss_df = st.data_editor(
                        _sdf, width="stretch", hide_index=True, key="smp_miss_%s_%s" % (period, hash(tuple(sorted(smp_manual.items())))),
                        disabled=["상품명", "옵션명", "수량"],
                        column_order=["상품명", "옵션명", "수량", "원가(직접입력)"],
                        column_config={
                            "수량": st.column_config.NumberColumn(format="%d"),
                            "원가(직접입력)": st.column_config.NumberColumn(
                                format="%d", min_value=0.0, step=100.0, default=None,
                                help="1개당 원가. 수량은 자동으로 곱해집니다. 0 을 넣으면 0원으로 확정."),
                        })
                    s_typed = {}
                    for _i, r in smiss_df.iterrows():
                        v = r["원가(직접입력)"]
                        if v is None or pd.isna(v):
                            continue
                        s_typed[r["_key"]] = float(v)
                    st.caption("넣은 원가는 **기억해 두었다가 다른 달·다음 파일에도 자동으로** 씁니다. "
                               "나중에 기준 파일(마진율표)에 그 품목이 올라오면 **기준 파일 원가가 우선**합니다.")
                    if st.button("입력한 원가 기억하기", type="primary", disabled=not s_typed,
                                 key="smp_manual_save_%s" % period, width="stretch"):
                        try:
                            where = save_sample_manual({**smp_manual, **s_typed})
                            st.success("{} 에 {}건 기억했습니다.".format(where, len(s_typed)))
                            st.rerun()
                        except Exception as e:
                            st.error("저장 실패: {}".format(e))

                    # ── 엑셀로 한꺼번에: 내려받아 원가를 채운 뒤 다시 올리기 ──
                    st.write("")
                    st.markdown("**엑셀로 한꺼번에 넣기** — 목록을 내려받아 "
                                "`원가(직접입력)` 칸을 채운 뒤 그대로 올리세요.")
                    sx1, sx2 = st.columns([1, 2])
                    _sxbuf = io.BytesIO()
                    with pd.ExcelWriter(_sxbuf, engine="openpyxl") as _sxw:
                        _sdf[["상품명", "옵션명", "수량", "원가(직접입력)"]].to_excel(
                            _sxw, index=False, sheet_name="샘플 원가 못찾음")
                        _sws = _sxw.sheets["샘플 원가 못찾음"]
                        for _col, _w in zip("ABCD", [40, 30, 8, 16]):
                            _sws.column_dimensions[_col].width = _w
                    sx1.download_button(
                        "원가 못 찾은 샘플 엑셀 내려받기", data=_sxbuf.getvalue(),
                        file_name="{} 샘플 원가입력.xlsx".format(period),
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        width="stretch", key="smp_miss_dl_%s" % period)
                    up_smiss = sx2.file_uploader(
                        "원가를 채운 엑셀 올리기", type=["xlsx", "xlsm", "csv"],
                        key="smp_miss_up_%s" % period, label_visibility="collapsed")
                    if up_smiss is not None:
                        try:
                            if up_smiss.name.lower().endswith(".csv"):
                                _sudf = pd.read_csv(io.BytesIO(up_smiss.getvalue()), dtype=str)
                            else:
                                _sudf = pd.read_excel(io.BytesIO(up_smiss.getvalue()), dtype=str)
                            _sudf.columns = [str(c).strip() for c in _sudf.columns]
                            _sccol = "원가(직접입력)" if "원가(직접입력)" in _sudf.columns else next(
                                (c for c in _sudf.columns if "원가" in c), None)
                            if "상품명" not in _sudf.columns or _sccol is None:
                                st.error("`상품명` 과 `원가(직접입력)` 열이 있어야 합니다. "
                                         "내려받은 파일을 그대로 쓰세요.")
                            else:
                                s_up, s_up_show = {}, []
                                for _i, r in _sudf.iterrows():
                                    _nm = r["상품명"]
                                    if _nm is None or pd.isna(_nm) or not str(_nm).strip():
                                        continue
                                    _op = r.get("옵션명", "")
                                    _op = "" if _op is None or pd.isna(_op) else str(_op)
                                    _v = r[_sccol]
                                    if isinstance(_v, str):
                                        _v = _v.replace(",", "").replace("원", "").strip() or None
                                    _v = pd.to_numeric(_v, errors="coerce")
                                    if _v is None or pd.isna(_v) or _v < 0:
                                        continue           # 빈칸은 '아직 안 넣음'
                                    s_up[E.sample_key(str(_nm), _op)] = float(_v)
                                    s_up_show.append({"상품명": str(_nm), "옵션명": _op,
                                                      "원가": float(_v)})
                                if not s_up:
                                    st.warning("원가가 채워진 줄이 없습니다. "
                                               "`원가(직접입력)` 칸을 채워 주세요.")
                                else:
                                    _hit = sum(1 for k in s_up if k in _grp)
                                    st.info("엑셀에서 원가 {}건을 읽었습니다 — 원가 못 찾은 {}개 품목 중 "
                                            "{}개가 채워집니다.".format(len(s_up), n_no_items, _hit))
                                    st.dataframe(pd.DataFrame(s_up_show), width="stretch",
                                                 hide_index=True, height=200,
                                                 column_config={"원가": st.column_config.NumberColumn(
                                                     format="%d")})
                                    # 올리면 바로 DB 에 기억 (버튼 없이)
                                    _ssig = (period, up_smiss.name, up_smiss.size)
                                    if st.session_state.get("smp_miss_saved") == _ssig:
                                        st.success("이 엑셀의 샘플 원가는 저장되어 반영됐습니다.")
                                    else:
                                        st.session_state["smp_miss_saved"] = _ssig
                                        try:
                                            where = save_sample_manual({**smp_manual, **s_up})
                                            st.session_state["_smp_flash"] = (
                                                "엑셀에서 샘플 원가 {}건을 {} 에 기억했습니다."
                                                .format(len(s_up), where))
                                            st.rerun()
                                        except Exception as e:
                                            st.error("저장 실패: {}".format(e))
                        except Exception as _ex:
                            st.error("엑셀을 읽지 못했습니다: {}".format(_ex))
            if smp_manual:
                _used = {i["key"] for i in auto["items"] if i["how"] == "직접입력(기억)"}
                _matched = {i["key"] for i in auto["items"] if i["how"] != "직접입력(기억)"}
                with st.expander("직접 입력해 둔 샘플 원가 {}건 — 고치기·지우기".format(len(smp_manual))):
                    _kdf = pd.DataFrame([{
                        "상품명": k.split("␟")[0], "옵션명": k.split("␟")[-1],
                        "원가": v,
                        "상태": ("기준 파일 원가 사용 중" if k in _matched
                                 else "이번 달 적용" if k in _used else "대기"),
                        "지우기": False, "_key": k} for k, v in sorted(smp_manual.items())])
                    kept_df = st.data_editor(
                        _kdf, width="stretch", hide_index=True, key="smp_manual_edit_%s_%s" % (period, hash(tuple(sorted(smp_manual.items())))),
                        disabled=["상품명", "옵션명", "상태"],
                        column_order=["상품명", "옵션명", "원가", "상태", "지우기"],
                        column_config={"원가": st.column_config.NumberColumn(
                            format="%d", min_value=0.0, step=100.0)})
                    st.caption("‘기준 파일 원가 사용 중’ 은 마진율표에 등록돼서 직접 입력값을 쓰지 않는 품목입니다.")
                    if st.button("변경 저장", key="smp_manual_upd_%s" % period):
                        new = {r["_key"]: float(r["원가"]) for _i, r in kept_df.iterrows()
                               if not r["지우기"] and r["원가"] is not None and not pd.isna(r["원가"])}
                        try:
                            save_sample_manual(new)
                            st.rerun()
                        except Exception as e:
                            st.error("저장 실패: {}".format(e))
            with st.expander("이 파일이 담고 있는 달 · 매칭 내역"):
                st.dataframe(pd.DataFrame(
                    [{"월": mm, "자체부담 줄수": v["rows"], "상품원가": v["goods"],
                      "배송비": v["ship"], "못 찾음": v["miss"],
                      "": "◀ 기준월" if mm == period else ""}
                     for mm, v in sorted(auto["months"].items())]),
                    width="stretch", hide_index=True,
                    column_config={"상품원가": st.column_config.NumberColumn(format="%d"),
                                   "배송비": st.column_config.NumberColumn(format="%d")})
                if auto["items"]:
                    st.dataframe(pd.DataFrame(
                        [{"상품명": i["name"], "옵션명": i["opt"], "수량": i["qty"],
                          "낱개원가": round(i["unit"]), "금액": round(i["amount"]),
                          "찾은 방법": i["how"], "상품코드": i["code"]}
                         for i in auto["items"]]),
                        width="stretch", hide_index=True,
                        column_config={"낱개원가": st.column_config.NumberColumn(format="%d"),
                                       "금액": st.column_config.NumberColumn(format="%d")})
                    st.caption("‘세트÷N’ 은 기준 파일이 세트 단가라서 낱개로 나눈 것입니다. "
                               "(예: [7호-나시-단품] ↔ 기준 [7호-나시-3개1세트])")
            if st.button("이 파일 지우고 직접 입력하기", key="smp_clear_%s" % period):
                save_month_files(smp_key, {"샘플": ("", b"")})
                st.session_state.pop("smpfile_saved", None)
                st.rerun()

        st.write("")

        # ---- 이번 달 금액
        smp_year = {"{}-{:02d}".format(year, m): float(def_samples_by_month.get(
            "{}-{:02d}".format(year, m), 0.0)) for m in range(1, 13)}

        if auto is not None:
            gc = st.columns([2, 2, 2, 3])
            gc[0].markdown("<div style='padding-top:.55rem'><b>상품원가</b>"
                           "<div style='font-size:.78rem;color:#64748B'>자동 계산</div></div>",
                           unsafe_allow_html=True)
            gc[1].markdown("<div style='padding-top:.55rem;font-size:1.35rem;"
                           "font-weight:700'>{}</div>".format(WON.format(auto["goods"])),
                           unsafe_allow_html=True)
            gc[2].markdown("<div style='padding-top:.55rem'><b>배송비</b>"
                           "<div style='font-size:.78rem;color:#64748B'>엑셀 자동 · 수정 가능</div></div>",
                           unsafe_allow_html=True)
            ship_in = gc[3].number_input(
                "샘플 배송비 " + period, min_value=0.0, value=float(auto["ship"]),
                step=1000.0, format="%.0f", key=_ship_key(period, smp_blob),
                label_visibility="collapsed",
                help="파일의 배송비 합계를 채워 두었습니다. 필요하면 고치세요.")
            v_now = float(auto["goods"]) + float(ship_in)
            st.markdown(
                "<div style='margin:.4rem 0 .2rem'>샘플비용 합계 "
                "<b style='font-size:1.5rem'>{}</b> 원 "
                "<span style='color:#64748B'>= 상품원가 {} + 배송비 {}</span></div>".format(
                    WON.format(v_now), WON.format(auto["goods"]), WON.format(ship_in)),
                unsafe_allow_html=True)
            sample_items = [("샘플 상품원가(자체부담)", float(auto["goods"])),
                            ("샘플 배송비", float(ship_in))]
        else:
            sc = st.columns([2, 2, 3])
            sc[0].markdown("<div style='padding-top:.55rem'><b>자체샘플+이벤트지원</b></div>",
                           unsafe_allow_html=True)
            v_now = sc[1].number_input("샘플비용 " + period, min_value=0.0,
                                       value=float(def_samples_by_month.get(period, 0.0)),
                                       step=1000.0, format="%.0f", key="smp_%s" % period,
                                       label_visibility="collapsed")
            sample_items = [("자체샘플+이벤트지원", float(v_now))]
            sc[2].markdown("<div style='padding-top:.55rem;color:#64748B'>"
                           "엑셀을 올리면 자동으로 계산됩니다</div>", unsafe_allow_html=True)

        smp_year[period] = v_now
        cum = sum(smp_year.values())
        st.caption("{}년 누적 {} 원".format(year[2:], WON.format(cum)))

        with st.expander("{}년 12개월 한눈에 보기".format(year[2:])):
            st.dataframe(
                pd.DataFrame([{"월": "{}월".format(m),
                               "샘플비용": smp_year["{}-{:02d}".format(year, m)],
                               "": "◀ 이번 계산" if "{}-{:02d}".format(year, m) == period else ""}
                              for m in range(1, 13)]),
                width="stretch", hide_index=True,
                column_config={"샘플비용": st.column_config.NumberColumn(format="%d")})
            st.caption("누적 {} 원".format(WON.format(cum)))

        sample = smp_year.get(period, 0.0)
        st.metric("{} 차감액".format(period), WON.format(sample) + " 원")

        def persist_inputs():
            """이 달의 카드수수료·샘플비용·채널설정을 보관한다."""
            if USE_DB:
                db.save_cards(period, cards_in)
                # 이번 달만 저장한다 (12개월을 통째로 쓰면 다른 달 값을 덮어쓸 수 있다)
                db.save_samples({period: smp_year.get(period, 0.0)})
                db.save_channels(channels)
                db.save_setting("period", period)
                db_fresh()
                return "Supabase"
            save_config(period, def_sources, def_years, ch_df, cards_in, smp_year,
                        def_cards_all, def_samples_all)
            return "입력/설정.xlsx"

        st.session_state["_persist_inputs"] = persist_inputs

        st.divider()
        st.caption("**이익률 계산** 을 누르면 이 값들도 자동으로 그 달에 보관됩니다. "
                   "계산 없이 값만 남기고 싶을 때 아래 버튼을 쓰세요.")
        if st.button("입력한 값 저장", type="primary",
                     help="설정.xlsx 에 저장됩니다. 다음에 열면 그대로 나오고, 배치(실행.bat)도 같은 값을 씁니다."):
            try:
                if USE_DB:
                    db.save_cards(period, cards_in)
                    db.save_samples({period: smp_year.get(period, 0.0)})
                    db.save_channels(channels)
                    db.save_setting("period", period)
                    db_fresh()
                    st.success("Supabase 에 저장했습니다.")
                else:
                    save_config(period, def_sources, def_years, ch_df, cards_in, smp_year,
                                def_cards_all, def_samples_all)
                    st.success("저장했습니다 — 입력/설정.xlsx")
                read_config_defaults.clear()
            except PermissionError:
                st.error("설정.xlsx 가 엑셀에서 열려 있습니다. 닫고 다시 시도하세요.")
            except Exception as e:
                st.error("저장 실패: {}".format(e))

    st.divider()

    def take_snapshot():
        """계산에 필요한 모든 것을 한 덩어리로 담아둔다.
           결과 화면에서는 입력 위젯이 그려지지 않으므로, 재계산 때 이 값을 쓴다."""
        files = {}
        for ch in channels:
            files.update(pack_ch_files(ch["name"], ch_files(kept, ch["name"])))
        return {
            "channels": [dict(c) for c in channels], "files": files,
            "cost": cost, "fee": fee, "origin": origin, "conflicts": conflicts,
            "override": override, "fee_override": fee_override,
            "cards": cards, "card_total": card_total,
            "sample_items": sample_items, "sample": sample, "period": period,
        }


    ready = cost is not None and (
        any(ch_files(kept, ch["name"]) for ch in channels)
        or any(ch_files(_prev, ch["name"]) for ch in channels))
    if st.button("이익률 계산", type="primary", disabled=not ready, width="stretch"):
        # 입력한 카드수수료·샘플비용을 이 달에 자동 보관 —
        # 저장 버튼을 따로 누르지 않아도 새로고침 후에 그대로 남는다
        _pf = st.session_state.get("_persist_inputs")
        if _pf is not None:
            try:
                _pf()
                read_config_defaults.clear()
            except Exception as _e:
                st.warning("입력값 보관 실패 (계산은 계속합니다) — {}".format(_e))
        snap = take_snapshot()
        st.session_state["calc_snapshot"] = snap
        ok, errs = run_calc(snap)
        if ok:
            go("result")                                 # 결과 화면으로 이동
            st.rerun()
        else:
            st.error("계산할 파일이 없습니다. 아래 사유를 확인하세요.")
            for e in errs:
                st.warning(e)

    _keep_n = sum(len(ch_files(kept, ch["name"])) for ch in channels)
    _keep_names = [ch["name"] for ch in channels if ch_files(kept, ch["name"])]
    if _keep_names:
        st.info("{} 에 보관된 매출 파일 **{}개** 로 계산합니다 — {}\n\n"
                "새 파일을 올리면 그 채널에 추가됩니다."
                .format(period, _keep_n, " · ".join(_keep_names)))
    elif not ready:
        if cost is None:
            st.info("먼저 사이드바에서 **이익률 마스터** 를 지정하세요.")
        else:
            st.info("**① 이카운트 매출 파일** 에 파일을 올리면 계산할 수 있습니다.")

    if st.session_state.get("out"):
        st.caption("")
        if st.button("↩ 지난 계산 결과 다시 보기", width="stretch"):
            go("result")
            st.rerun()

    _saved_in = list_reports()
    if _saved_in:
        with st.expander("월별 보관함 — 지난 달 결과 내려받기 ({}개월)".format(len(_saved_in))):
            for _p, _fn, _sm, _at in _saved_in:
                _c = st.columns([1.2, 3.4, 1.4])
                _c[0].markdown("**{}**".format(_p))
                _c[1].markdown("<span style='color:#64748B;font-size:.82rem'>{}</span>"
                               .format(_sm or "-"), unsafe_allow_html=True)
                _got = load_report(_p)
                if _got:
                    _c[2].download_button("내려받기", data=_got[1], file_name=_got[0],
                                          mime="application/vnd.openxmlformats-officedocument."
                                               "spreadsheetml.sheet",
                                          key="dli_%s" % _p, width="stretch")

# ---------------------------------------------------------------- 결과
def profit_rate(profit, sales):
    """이익률. 반품이 판매보다 많아 매출이 마이너스여도 이익이 마이너스면 %도 마이너스로
       (마이너스 ÷ 마이너스 = 플러스로 뒤집히지 않게 매출은 크기만 쓴다)"""
    return profit / abs(sales) if sales else 0.0


def _pct(x):
    return "{:.1f}%".format(x * 100)


def _pp(x):
    return "{:.1f}%p".format(abs(x) * 100)


def _man(x):
    """읽기 쉬운 금액 — 1만원 이상은 '만원' 단위"""
    if abs(x) >= 10000:
        return "{:,.0f}만원".format(x / 10000)
    return "{:,.0f}원".format(x)


def analyze_channel(res, prev=None):
    """채널 이익률이 왜 이렇게 나왔는지 쉬운 말로 정리한다.
       prev: 지난달 같은 채널 이력 {sales, cost, fee, card, sample, profit} 또는 None
       반환: headline · tone · summary · bar · up · down · check · groups · prev"""
    sales, profit = res["sales"], res["profit"]
    base = abs(sales) or 1.0
    rate = profit_rate(profit, sales)
    goods = res["goods"]
    neg = sales <= 0          # 반품이 판매보다 많으면 %·비중은 뜻이 없어 금액으로 설명한다

    # ── 상품군(품목그룹3)별 집계
    grp = {}
    for g in goods:
        k = g.get("group_name") or g["name"] or g["code_raw"]
        a = grp.setdefault(k, {"상품군": k, "판매액": 0.0, "원가": 0.0, "수수료": 0.0,
                               "반품액": 0.0, "직접입력원가": False})
        a["판매액"] += g["amount"]
        a["원가"] += g["cost_sum"]
        a["수수료"] += g["fee_sum"]
        if g["amount"] < 0:
            a["반품액"] += g["amount"]
        if g["cost_src"] == "보정" and g.get("cost_master") is None:
            a["직접입력원가"] = True
    for a in grp.values():
        a["이익"] = a["판매액"] - a["원가"] - a["수수료"]
        a["이익률"] = profit_rate(a["이익"], a["판매액"])
        a["매출비중"] = None if neg else a["판매액"] / base
        # 영향 = (상품군 이익률 − 채널 이익률) × 매출비중 → 채널 이익률을 얼마나 올리고 내렸는지
        a["영향"] = None if neg else (a["이익률"] - rate) * a["매출비중"]
    gdf = pd.DataFrame(list(grp.values()))
    if not gdf.empty:
        gdf = gdf.sort_values("판매액", ascending=False)

    up, down, check = [], [], []

    # ── 반품
    sold = sum(g["amount"] for g in goods if g["amount"] > 0)
    back = [g for g in goods if g["amount"] < 0]
    b_amt = sum(g["amount"] for g in back)
    ex_rate = None
    if back:
        b_profit = sum(g["amount"] - g["cost_sum"] - g["fee_sum"] for g in back)
        ex_rate = profit_rate(profit - b_profit, sales - b_amt)
        if not neg and rate - ex_rate <= -0.005:
            down.append("**반품 {}** — 반품이 없었다면 이익률이 {}였습니다 ({} 낮아짐)"
                        .format(_man(-b_amt), _pct(ex_rate), _pp(rate - ex_rate)))

    # ── 지난달 대비
    cost_r = res["cost"] / base
    fee_r, card_r, smp_r = res["fee"] / base, res["card"] / base, res["sample"] / base
    prev_rows, p_rate = None, None
    if prev and prev.get("sales"):
        pb = abs(prev["sales"]) or 1.0
        p_rate = profit_rate(prev["profit"], prev["sales"])
        items = [("상품원가", cost_r, prev["cost"] / pb),
                 ("셀러수수료", fee_r, prev["fee"] / pb),
                 ("카드수수료", card_r, prev["card"] / pb),
                 ("샘플비용", smp_r, prev["sample"] / pb)]
        prev_rows = pd.DataFrame(
            [{"항목": "상품매출", "이번 달": WON.format(sales), "지난달": WON.format(prev["sales"])},
             {"항목": "이익률", "이번 달": _pct(rate), "지난달": _pct(p_rate)}])
        if not neg:
            for n, a, b in items:
                d = a - b                 # 비용 비중이 늘면 이익률은 그만큼 줄어든다
                if d >= 0.005:
                    down.append("**{} 비중 증가** — 매출 대비 {} → {}로 늘어 "
                                "이익률이 {} 낮아졌습니다".format(n, _pct(b), _pct(a), _pp(d)))
                elif d <= -0.005:
                    up.append("**{} 비중 감소** — 매출 대비 {} → {}로 줄어 "
                              "이익률이 {} 높아졌습니다".format(n, _pct(b), _pct(a), _pp(d)))

    # ── 상품군
    if not gdf.empty and not neg:
        top_grp = gdf.iloc[0]["상품군"]          # gdf 는 판매액 큰 순
        for _i, r in gdf[(gdf["영향"] < -0.005) & (gdf["판매액"] > 0)].sort_values("영향").head(3).iterrows():
            lead = ("가장 많이 팔린 상품군(매출의 {})인데".format(_pct(r["매출비중"]))
                    if r["상품군"] == top_grp else "매출의 {}를 차지하는데".format(_pct(r["매출비중"])))
            down.append("**{}** — {} 이익률이 {}로 채널 평균({})보다 낮아 전체 이익률을 {} 낮췄습니다{}"
                        .format(r["상품군"], lead, _pct(r["이익률"]), _pct(rate), _pp(r["영향"]),
                                " · 직접 넣은 원가" if r["직접입력원가"] else ""))
        for _i, r in gdf[(gdf["영향"] > 0.005) & (gdf["판매액"] > 0)].sort_values(
                "영향", ascending=False).head(3).iterrows():
            up.append("**{}** — 매출의 {}, 이익률이 {}로 채널 평균({})보다 높아 전체 이익률을 {} 높였습니다"
                      .format(r["상품군"], _pct(r["매출비중"]), _pct(r["이익률"]), _pct(rate),
                              _pp(r["영향"])))
    elif not gdf.empty:
        for _i, r in gdf[gdf["이익"] < 0].sort_values("이익").head(3).iterrows():
            down.append("**{}** — {}이익 **{}**"
                        .format(r["상품군"],
                                "반품 {} · ".format(_man(-r["반품액"])) if r["반품액"] else "",
                                _man(r["이익"])))
        for _i, r in gdf[gdf["이익"] > 0].sort_values("이익", ascending=False).head(3).iterrows():
            up.append("**{}** — {} 팔아 {} 남김 (이익률 {})"
                      .format(r["상품군"], _man(r["판매액"]), _man(r["이익"]), _pct(r["이익률"])))

    # ── 확인해 볼 것
    if not gdf.empty:
        for _i, r in gdf[(gdf["판매액"] > 0) & (gdf["이익"].abs() < 1)].iterrows():
            check.append("**{}** ({}) — 이익이 0원입니다. 원가가 판매가와 똑같이 들어가 있는데 맞는지 "
                         "확인해 보세요.".format(r["상품군"], _man(r["판매액"])))
    n_def = sum(1 for g in goods if g.get("fee_missing"))
    if n_def:
        check.append("셀러수수료를 기준 파일에서 못 찾아 **기본율**로 계산한 상품이 {}건 있습니다 "
                     "(결과 아래 '셀러수수료 기본율' 탭).".format(n_def))
    if res["missing"]:
        check.append("원가를 못 찾은 상품 {}건은 원가 0원으로 계산돼 **이익이 실제보다 크게** "
                     "나왔습니다 ('미매칭' 탭).".format(len(res["missing"])))

    # ── 한 줄 결론 · 요약
    if neg:
        tone = "#EF4444"
        headline = "반품이 판매보다 많아 이번 달은 {} 손실".format(_man(-profit))
        summary = ("반품({})이 판매({})보다 많아 매출이 마이너스({})가 됐습니다. "
                   "이런 달은 이익률(%)보다 **금액**으로 보는 게 정확합니다."
                   .format(_man(-b_amt), _man(sold), _man(sales)))
        if ex_rate is not None:
            summary += " 반품을 빼고 보면 이익률은 **{}**입니다.".format(_pct(ex_rate))
    else:
        tone = ("#10B981" if rate >= 0.25 else "#6366F1" if rate >= 0.15
                else "#F59E0B" if rate >= 0 else "#EF4444")
        headline = "이익률 {}".format(_pct(rate))
        if p_rate is not None:
            d = rate - p_rate
            headline += (" · 지난달({})보다 {} {}".format(_pct(p_rate), _pp(d),
                                                       "올랐습니다" if d > 0 else "내렸습니다")
                         if abs(d) >= 0.001 else " · 지난달과 비슷합니다")
        costs = [("원가", cost_r), ("셀러수수료", fee_r), ("카드수수료", card_r), ("샘플비용", smp_r)]
        costs = [(n, v) for n, v in costs if v]
        summary = ("100원어치 팔면 " + ", ".join(
                       "{} {}원".format(n, "{:.0f}".format(v * 100) if v >= 0.01 else "{:.1f}".format(v * 100))
                       for n, v in costs)
                   + "이 나가고 **{:.0f}원이 남습니다.**".format(rate * 100))
        top = max(costs, key=lambda x: x[1]) if costs else None
        if top and top[0] == "원가":
            summary += " 이익률은 주로 **어떤 상품이 얼마나 팔렸는지(원가율)** 에 따라 달라집니다."
        elif top:
            summary += " 가장 큰 비용은 **{}** 입니다.".format(top[0])

    bar = [] if neg else [(n, v) for n, v in (("상품원가", cost_r), ("셀러수수료", fee_r),
                                              ("카드수수료", card_r), ("샘플비용", smp_r),
                                              ("이익", rate)) if v > 0]
    return {"headline": headline, "tone": tone, "summary": summary, "bar": bar,
            "up_title": "👍 이익을 낸 상품군" if neg else "👍 이익률을 올린 것",
            "down_title": "👎 손실을 낸 상품군" if neg else "👎 이익률을 내린 것",
            "up": up, "down": down, "check": check, "groups": gdf, "prev": prev_rows}


# 결과는 '결과' 화면에서만 그린다.
# (전에는 out 만 보고 그려서 '데이터 입력' 화면 아래에도 같은 결과가 딸려 나왔다)
out = st.session_state.get("out")
if VIEW == "result" and out:
    results, total, errs = out["results"], out["total"], out["errs"]
    for e in errs:
        st.warning(e)

    st.header("{} 결과".format(out["period"]))
    m = st.columns(6)
    m[0].metric("총매출 (배송 포함)", WON.format(total["gross"]) + " 원")
    m[1].metric("상품매출", WON.format(total["sales"]) + " 원")
    m[2].metric("배송매출", WON.format(total["delivery"]) + " 원",
                delta="이익 계산 제외", delta_color="off")
    m[3].metric("총이익액", WON.format(total["profit"]) + " 원")
    m[4].metric("이익률 (배송 제외)", "{:.2f} %".format(profit_rate(total["profit"], total["sales"]) * 100))
    _fc = out.get("file_checks") or []
    if _fc:
        _nc = sum((i or {}).get("nocode_amt", 0) for _, _, i in _fc)
        _os = sum(a for _, _, i in _fc for _, _, a in (i or {}).get("other_sheets", []))
        _bad = sum(1 for _, _, i in _fc if i is None)
        _flags = []
        if _bad:
            _flags.append("읽기 실패 {}개".format(_bad))
        if _nc:
            _flags.append("코드 없어 빠진 판매액 {:,.0f}원".format(_nc))
        if _os:
            _flags.append("읽지 않은 시트 판매액 {:,.0f}원".format(_os))
        with st.expander("파일별 매출 합계 확인 — 파일 {}개 · {}".format(
                len(_fc), ("⚠ " + " · ".join(_flags)) if _flags else "빠진 매출 없음"),
                expanded=bool(_flags)):
            st.caption("이카운트 화면의 채널별 합계와 '계산에 들어간 판매액'을 비교해 보세요. "
                       "총매출은 이 금액들의 합입니다 (배송비 포함).")
            st.dataframe(pd.DataFrame([{
                "채널": c, "파일": f,
                "읽은 시트": (i or {}).get("sheet", "읽기 실패"),
                "읽은 줄": (i or {}).get("rows", 0),
                "계산에 들어간 판매액": (i or {}).get("amount", 0.0),
                "빠진 판매액 (코드 없음)": (i or {}).get("nocode_amt", 0.0),
                "읽지 않은 시트 판매액": sum(a for _, _, a in (i or {}).get("other_sheets", [])),
            } for c, f, i in _fc]), hide_index=True, width="stretch",
                column_config={k: st.column_config.NumberColumn(format="localized")
                               for k in ("계산에 들어간 판매액", "빠진 판매액 (코드 없음)",
                                         "읽지 않은 시트 판매액")})
    miss = E.missing_rows(results)
    sus = E.suspect_rows(results)
    m[5].metric("원가 미매칭", "{}건".format(len(miss) + len(sus)),
                delta=("원가 확인 {}건 포함".format(len(sus)) if sus else
                       "판매액 " + WON.format(sum(x[4] for x in miss)) + "원"),
                delta_color="inverse" if (miss or sus) else "off")

    # ---- 채널별 한눈에 보기
    st.write("")
    st.markdown("##### 채널별")
    ch_cols = st.columns(len(results) or 1)
    for col, res in zip(ch_cols, results):
        rate_ = profit_rate(res["profit"], res["sales"])
        tone = ("#10B981" if rate_ >= 0.25 else "#6366F1" if rate_ >= 0.15
                else "#F59E0B" if rate_ >= 0 else "#EF4444")
        rate_txt = "{:.2f}%".format(rate_ * 100)
        sold = sum(g["amount"] for g in res["goods"] if g["amount"] > 0)
        back = sum(g["amount"] for g in res["goods"] if g["amount"] < 0)
        split_html = ""
        if back:
            split_html = "".join(
                "<div style='display:flex;justify-content:space-between;font-size:.76rem;"
                "color:#94A3B8;margin-bottom:.15rem'><span>{}</span><span>{}</span></div>"
                .format(n, WON.format(v)) for n, v in (("판매", sold), ("반품", back)))
        cuts = []
        if res["fee"]:
            cuts.append(("셀러수수료", res["fee"]))
        if res["card"]:
            cuts.append(("카드수수료", res["card"]))
        if res["sample"]:
            cuts.append(("샘플비용", res["sample"]))
        cut_html = "".join(
            "<div style='display:flex;justify-content:space-between;font-size:.76rem;"
            "color:#94A3B8;margin-top:.15rem'><span>− {}</span><span>{}</span></div>"
            .format(n, WON.format(v)) for n, v in cuts)
        col.markdown(
            "<div style='background:#FFFFFF;border:1px solid #E2E8F0;border-radius:12px;"
            "padding:1.05rem 1.15rem;box-shadow:0 1px 2px rgba(15,23,42,.04)'>"
            "<div style='font-size:.86rem;font-weight:700;color:#0F172A'>{name}</div>"
            "<div style='font-size:1.75rem;font-weight:700;color:{tone};"
            "letter-spacing:-.03em;line-height:1.3;margin:.15rem 0 .5rem'>{rate}</div>"
            "{split}"
            "<div style='display:flex;justify-content:space-between;font-size:.8rem;"
            "color:#64748B'><span>상품매출</span><span style='color:#0F172A'>{sales}</span></div>"
            "<div style='display:flex;justify-content:space-between;font-size:.8rem;"
            "color:#64748B;margin-top:.15rem'><span>상품원가</span><span>{cost}</span></div>"
            "{cuts}"
            "<div style='border-top:1px solid #E2E8F0;margin:.5rem 0 .35rem'></div>"
            "<div style='display:flex;justify-content:space-between;font-size:.86rem;"
            "font-weight:700;color:#0F172A'><span>이익액</span><span>{profit}</span></div>"
            "<div style='display:flex;justify-content:space-between;font-size:.75rem;"
            "color:#94A3B8;margin-top:.3rem'><span>배송매출(제외)</span><span>{deli}</span></div>"
            "</div>".format(
                name=res["ch"]["name"], tone=tone, rate=rate_txt, split=split_html,
                sales=WON.format(res["sales"]), cost=WON.format(res["cost"]),
                cuts=cut_html, profit=WON.format(res["profit"]),
                deli=WON.format(res["delivery_sales"])),
            unsafe_allow_html=True)
    st.caption("이익률 = 이익액 ÷ 상품매출 · 배송은 매출=원가로 처리해 이익에서 제외")

    # ---- 채널별 이익률 분석 — 왜 이 이익률이 나왔는지 쉬운 말로
    st.write("")
    st.markdown("##### 채널별 이익률 분석 — 왜 이 이익률이 나왔을까?")
    _py, _pmo = int(out["period"][:4]), int(out["period"][5:7])
    _pm = "{:04d}-{:02d}".format(_py - 1, 12) if _pmo == 1 else "{:04d}-{:02d}".format(_py, _pmo - 1)
    _prev = {h["channel"]: h for h in load_history() if h.get("period") == _pm}
    BAR_COLORS = {"상품원가": "#94A3B8", "셀러수수료": "#F59E0B", "카드수수료": "#6366F1",
                  "샘플비용": "#EC4899", "이익": "#10B981"}
    for _tab, res in zip(st.tabs([r["ch"]["name"] for r in results]), results):
        with _tab:
            an = analyze_channel(res, _prev.get(res["ch"]["name"]))
            st.markdown(
                "<div style='border-left:4px solid {t};background:#F8FAFC;border-radius:8px;"
                "padding:.75rem 1rem;margin-bottom:.6rem'>"
                "<div style='font-size:1.05rem;font-weight:700;color:{t}'>{h}</div></div>"
                .format(t=an["tone"], h=an["headline"]), unsafe_allow_html=True)
            st.markdown(an["summary"])
            if an["bar"]:
                _tot = sum(v for _n, v in an["bar"]) or 1.0
                st.markdown(
                    "<div style='font-size:.78rem;color:#64748B;margin:.2rem 0 .3rem'>"
                    "매출 100원은 이렇게 나뉩니다</div>"
                    "<div style='display:flex;height:26px;border-radius:6px;overflow:hidden'>"
                    + "".join("<div title='{n} {v:.1f}원' style='width:{w:.2f}%;background:{c};"
                              "color:#fff;font-size:.72rem;display:flex;align-items:center;"
                              "justify-content:center;white-space:nowrap;overflow:hidden'>{lab}</div>"
                              .format(n=n, v=v * 100, w=v / _tot * 100, c=BAR_COLORS[n],
                                      lab="{} {:.0f}원".format(n, v * 100) if v / _tot >= 0.09 else "")
                              for n, v in an["bar"])
                    + "</div><div style='display:flex;flex-wrap:wrap;gap:.8rem;font-size:.74rem;"
                      "color:#64748B;margin-top:.3rem'>"
                    + "".join("<span><span style='display:inline-block;width:9px;height:9px;"
                              "border-radius:2px;background:{c};margin-right:4px'></span>"
                              "{n} {v:.1f}원</span>".format(c=BAR_COLORS[n], n=n, v=v * 100)
                              for n, v in an["bar"])
                    + "</div>", unsafe_allow_html=True)
            st.write("")
            u1, u2 = st.columns(2)
            with u1:
                st.markdown("**{}**".format(an["up_title"]))
                st.markdown("\n".join("- " + x for x in an["up"]) if an["up"]
                            else "<span style='color:#94A3B8'>특별히 없습니다.</span>",
                            unsafe_allow_html=True)
            with u2:
                st.markdown("**{}**".format(an["down_title"]))
                st.markdown("\n".join("- " + x for x in an["down"]) if an["down"]
                            else "<span style='color:#94A3B8'>특별히 없습니다.</span>",
                            unsafe_allow_html=True)
            if an["check"]:
                st.warning("**⚠️ 확인해 볼 것**\n\n" + "\n".join("- " + x for x in an["check"]))
            with st.expander("자세히 보기 — 상품군별 이익 · 지난달 비교"):
                st.caption("상품군별 (매출 큰 순) · 영향 = 이 상품군 때문에 채널 이익률이 "
                           "올라간(+) / 내려간(−) 정도")
                if not an["groups"].empty:
                    st.dataframe(
                        an["groups"][["상품군", "판매액", "반품액", "이익", "이익률", "매출비중", "영향"]],
                        width="stretch", hide_index=True, height=300,
                        column_config={
                            "판매액": st.column_config.NumberColumn(format="%d"),
                            "반품액": st.column_config.NumberColumn(format="%d"),
                            "이익": st.column_config.NumberColumn(format="%d"),
                            "이익률": st.column_config.NumberColumn(format="percent"),
                            "매출비중": st.column_config.NumberColumn(format="percent"),
                            "영향": st.column_config.NumberColumn(format="percent"),
                        })
                st.caption("지난달({}) 비교".format(_pm))
                if an["prev"] is not None:
                    st.dataframe(an["prev"], width="stretch", hide_index=True)
                else:
                    st.info("지난달 결과가 없어 비교할 수 없습니다.")
    st.write("")

    st.download_button(
        "결과 엑셀 다운로드",
        data=out["xlsx"],
        file_name="{} 이익률.xlsx".format(out["period"]),
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary", width="stretch")

    _saved = list_reports()
    if _saved:
        with st.expander("월별 보관함 — 지난 달 결과 내려받기 ({}개월)".format(len(_saved))):
            st.caption("계산할 때마다 그 달의 결과 엑셀이 자동으로 보관됩니다. "
                       "다른 PC에서 접속해도 같은 목록이 보입니다.")
            for _p, _fn, _sm, _at in _saved:
                _c = st.columns([1.2, 3, 1.6, 1.4])
                _c[0].markdown("**{}**".format(_p))
                _c[1].markdown("<span style='color:#64748B;font-size:.82rem'>{}</span>"
                               .format(_sm or "-"), unsafe_allow_html=True)
                _c[2].markdown("<span style='color:#94A3B8;font-size:.78rem'>{}</span>"
                               .format(kst(_at).strftime("%Y-%m-%d %H:%M") if _at else ""),
                               unsafe_allow_html=True)
                _got = load_report(_p)
                if _got:
                    _c[3].download_button("내려받기", data=_got[1], file_name=_got[0],
                                          mime="application/vnd.openxmlformats-officedocument."
                                               "spreadsheetml.sheet",
                                          key="dl_%s" % _p, width="stretch")

    summary = pd.DataFrame([{
        "구분": r["ch"]["name"], "상품매출": r["sales"], "상품원가": r["cost"],
        "셀러수수료": r["fee"], "카드수수료": r["card"], "샘플비용": r["sample"],
        "이익액": r["profit"],
        "이익률": profit_rate(r["profit"], r["sales"]),
        "배송매출": r["delivery_sales"],
    } for r in results] + [{
        "구분": "합계", "상품매출": total["sales"], "상품원가": total["cost"],
        "셀러수수료": total["fee"], "카드수수료": total["card"], "샘플비용": total["sample"],
        "이익액": total["profit"],
        "이익률": profit_rate(total["profit"], total["sales"]),
        "배송매출": total["delivery"],
    }])
    money_cols = ["상품매출", "상품원가", "셀러수수료", "카드수수료", "샘플비용", "이익액", "배송매출"]
    st.dataframe(
        summary, width="stretch", hide_index=True,
        column_config={**{c: st.column_config.NumberColumn(format="%d") for c in money_cols},
                       "이익률": st.column_config.NumberColumn(format="percent")})
    st.caption("* 배송 이익 제외 — 배송매출은 원가와 같게 처리하여 이익 0")

    # ---- 월별 추이
    hist = load_history()
    if hist:
        import altair as alt
        hdf = pd.DataFrame(hist)
        hdf["이익률"] = hdf.apply(
            lambda r: profit_rate(r["profit"], r["sales"]), axis=1)
        months = sorted(hdf["period"].unique())

        if len(months) >= 2:
            st.write("")
            st.markdown("##### 월별 추이")

            INK, MUTED, LINE, SURF = "#0F172A", "#64748B", "#E2E8F0", "#FFFFFF"
            # 검증된 카테고리 순서 (blue → orange → aqua → yellow) + 전체는 강조색
            CH_ORDER = [r["ch"]["name"] for r in results]
            CH_HUES = ["#2a78d6", "#eb6834", "#1baf7a", "#eda100",
                       "#e87ba4", "#008300", "#4a3aa7", "#e34948"][:len(CH_ORDER)]
            AX = alt.Axis(labelColor=MUTED, titleColor=MUTED, tickColor=LINE,
                          domainColor=LINE, labelFontSize=11, titleFontSize=11,
                          grid=True, gridColor=LINE, gridOpacity=.7)

            g1, g2 = st.columns(2)

            # ① 전체 이익률 — 단일 계열이라 범례 없이 제목이 이름을 대신한다
            tot = hdf[hdf["channel"] == "전체"].sort_values("period")
            base = alt.Chart(tot).encode(
                x=alt.X("period:O", title=None, axis=AX),
                y=alt.Y("이익률:Q", title="이익률", axis=alt.Axis(format="%", **{
                    k: v for k, v in AX.to_dict().items() if k != "format"})),
                tooltip=[alt.Tooltip("period:O", title="기준월"),
                         alt.Tooltip("이익률:Q", format=".2%"),
                         alt.Tooltip("sales:Q", title="상품매출", format=",.0f"),
                         alt.Tooltip("profit:Q", title="이익액", format=",.0f")])
            g1.markdown("**전체 이익률**")
            g1.altair_chart(
                (base.mark_line(color="#6366F1", strokeWidth=2, point=alt.OverlayMarkDef(
                    color="#6366F1", size=60, filled=True))
                 + base.mark_text(dy=-14, fontSize=11, color=INK).encode(
                     text=alt.Text("이익률:Q", format=".1%"))
                 ).properties(height=260, background=SURF)
                .configure_view(strokeWidth=0), use_container_width=True)

            # ② 채널별 이익률 — 계열이 곧 주제이므로 categorical
            ch = hdf[hdf["channel"] != "전체"].sort_values(["period", "channel"])
            g2.markdown("**채널별 이익률**")
            g2.altair_chart(
                alt.Chart(ch).mark_line(strokeWidth=2, point=alt.OverlayMarkDef(
                    size=45, filled=True)).encode(
                    x=alt.X("period:O", title=None, axis=AX),
                    y=alt.Y("이익률:Q", title="이익률", axis=alt.Axis(format="%", **{
                        k: v for k, v in AX.to_dict().items() if k != "format"})),
                    color=alt.Color("channel:N", title=None,
                                    scale=alt.Scale(domain=CH_ORDER, range=CH_HUES),
                                    legend=alt.Legend(orient="top", labelColor=MUTED,
                                                      symbolStrokeWidth=2, labelFontSize=11)),
                    tooltip=[alt.Tooltip("period:O", title="기준월"),
                             alt.Tooltip("channel:N", title="채널"),
                             alt.Tooltip("이익률:Q", format=".2%"),
                             alt.Tooltip("profit:Q", title="이익액", format=",.0f")]
                ).properties(height=260, background=SURF)
                .configure_view(strokeWidth=0), use_container_width=True)

            with st.expander("월별 표로 보기"):
                piv = hdf.pivot_table(index="period", columns="channel",
                                      values="이익률", aggfunc="first").reset_index()
                piv = piv.rename(columns={"period": "기준월"})
                st.dataframe(piv, width="stretch", hide_index=True,
                             column_config={c: st.column_config.NumberColumn(format="percent")
                                            for c in piv.columns if c != "기준월"})
        else:
            st.caption("월별 추이 그래프는 **2개월 이상** 계산하면 나타납니다. "
                       "(현재 {}개월 기록)".format(len(months)))

    tabs = st.tabs(["배송비", "미매칭 · 원가확인", "셀러수수료 기본율", "보정적용내역", "중복코드 점검"]
                   + [r["ch"]["name"] for r in results])

    with tabs[0]:
        st.info("배송비는 **매출 = 원가**로 처리해 이익에서 제외합니다 (배송 제외 이익률). "
                "아래는 이번 달 배송 매출 내역입니다.")
        drows = []
        for res in results:
            for d in res["delivery"]:
                drows.append({"채널": res["ch"]["name"], "품목그룹3코드": d["group_code"],
                              "품목명[규격]": d["name"] or d["code_raw"],
                              "수량": d["qty"], "판매액": d["amount"]})
        if not drows:
            st.warning("배송비 행을 찾지 못했습니다. "
                       "이카운트 파일에 `품목그룹3코드` 열이 있고 배송비가 `Z0001` 인지 확인하세요.")
        else:
            dd = pd.DataFrame(drows)
            bych = dd.groupby("채널", as_index=False)[["수량", "판매액"]].sum()
            bych.loc[len(bych)] = ["합계", bych["수량"].sum(), bych["판매액"].sum()]
            c1, c2 = st.columns([1, 2])
            with c1:
                st.markdown("**채널별**")
                st.dataframe(bych, width="stretch", hide_index=True,
                             column_config={k: st.column_config.NumberColumn(format="%d")
                                            for k in ["수량", "판매액"]})
            with c2:
                st.markdown("**품목별**")
                st.dataframe(dd.sort_values("판매액", ascending=False),
                             width="stretch", hide_index=True,
                             column_config={k: st.column_config.NumberColumn(format="%d")
                                            for k in ["수량", "판매액"]})

    with tabs[1]:
        manual = st.session_state.setdefault("manual_cost", {})
        used = out.get("manual_used", {})
        if used:
            st.success("직접 입력한 원가 {}건이 이번 계산에 반영되었습니다.".format(len(used)))

        # ---- 원가 확인 필요: 원가파일 원가가 판매가에 너무 가까운(또는 넘는) 코드
        #      행사·특가처럼 원가가 따로 있는 경우를 잡아 낸다. 선택은 이번 달·그 채널에만 적용.
        _checks = load_cost_checks(out["period"])

        def _save_checks(new, picked=None):
            try:
                before = out["total"]["margin"]
                where = save_cost_checks(out["period"], new)
                ok, _e = run_calc()
                picked = picked or {}
                n_hand = sum(1 for v in picked.values() if v != E.CHECK_FILE)
                n_file = len(picked) - n_hand
                parts = (["수기 원가 {}건".format(n_hand)] if n_hand else []) +                         (["원가파일 원가 그대로 {}건".format(n_file)] if n_file else [])
                after = (st.session_state.get("out") or {}).get("total", {}).get("margin", before)
                msg = "{} 에 저장하고 다시 계산했습니다{}. 이익률 {:.2f}% → {:.2f}%".format(
                    where, " — " + " · ".join(parts) if parts else "", before * 100, after * 100)
                if not n_hand and picked:
                    msg += "  (원가파일 원가를 그대로 쓰면 이익률은 바뀌지 않습니다)"
                st.session_state["_chk_flash"] = msg
                if ok:
                    st.rerun()
            except Exception as ex:
                st.error("저장 실패: {}".format(ex))

        if st.session_state.get("_chk_flash"):
            st.success(st.session_state.pop("_chk_flash"))
        if sus:
            st.warning("**원가 확인이 필요한 {}건** — 원가파일 원가가 판매가의 {:.0f}% 이상이라 "
                       "이익이 거의 없거나 손해입니다. 행사·특가처럼 원가가 따로 있으면 "
                       "`원가(직접입력)` 에 넣고, 원가파일 값이 맞으면 `원가파일 사용` 을 체크하세요. "
                       "**원가파일 원가를 그대로 쓰면 이익률은 바뀌지 않습니다.** "
                       "**이번 달 · 그 채널에만** 적용됩니다. (확인 전에는 원가파일 값으로 계산해 둡니다)"
                       .format(len(sus), (1 - E.SUSPECT_MIN) * 100))
            _sdf = pd.DataFrame([{
                "채널": x["ch"], "상품코드": x["raw"], "품목명[규격]": x["name"],
                "수량": x["qty"], "평균 판매가": x["amt"] / x["qty"],
                "원가파일 원가": x["cost"], "원가 이익률": x["rate"],
                "원가(직접입력)": None, "원가파일 사용": False,
                "_key": E.check_key(x["ch"], x["code"])} for x in sus])
            _sdf["원가(직접입력)"] = pd.to_numeric(_sdf["원가(직접입력)"], errors="coerce")
            _sed = st.data_editor(
                _sdf, hide_index=True, width="stretch",
                key="sus_editor_{}_{}".format(out["period"], len(_checks)),
                column_order=["채널", "상품코드", "품목명[규격]", "수량", "평균 판매가",
                              "원가파일 원가", "원가 이익률", "원가(직접입력)", "원가파일 사용"],
                disabled=["채널", "상품코드", "품목명[규격]", "수량", "평균 판매가",
                          "원가파일 원가", "원가 이익률"],
                column_config={
                    "수량": st.column_config.NumberColumn(format="%d"),
                    "평균 판매가": st.column_config.NumberColumn(format="%d"),
                    "원가파일 원가": st.column_config.NumberColumn(format="%d"),
                    "원가 이익률": st.column_config.NumberColumn(
                        format="percent", help="원가만 뺀 이익률 (수수료 빼기 전)"),
                    "원가(직접입력)": st.column_config.NumberColumn(
                        format="%d", min_value=0.0, step=100.0, default=None,
                        help="이번 달 이 채널에서 쓸 1개당 원가"),
                    "원가파일 사용": st.column_config.CheckboxColumn(
                        help="원가파일 원가가 맞으면 체크 — 다음 계산부터 이 목록에서 빠집니다"),
                })
            _picks = {}
            for _i, r in _sed.iterrows():
                _v = r["원가(직접입력)"]
                if _v is not None and not pd.isna(_v):
                    _picks[r["_key"]] = float(_v)
                elif r["원가파일 사용"]:
                    _picks[r["_key"]] = E.CHECK_FILE
            _c1, _c2 = st.columns([2, 1])
            if _c1.button("입력·체크한 대로 저장 · 다시 계산", type="primary", width="stretch",
                          disabled=not _picks, key="sus_save"):
                _save_checks({**_checks, **_picks}, _picks)
            if _c2.button("나머지 전부 원가파일 원가 사용", width="stretch", key="sus_all_file",
                          help="원가(직접입력)에 넣은 값은 그대로 쓰고, "
                               "비어 있는 줄만 원가파일 원가로 계산합니다."):
                _all = {E.check_key(x["ch"], x["code"]): E.CHECK_FILE for x in sus}
                _all.update(_picks)              # 직접 넣은 원가는 살린다
                _save_checks({**_checks, **_all}, _all)
        if _checks:
            _info = {}
            for _res in results:
                for _g in _res["goods"]:
                    _k = E.check_key(_res["ch"]["name"], _g["code"])
                    _a = _info.setdefault(_k, {"raw": _g["code_raw"], "name": _g["name"],
                                               "file": _g.get("cost_file", _g["cost"]),
                                               "qty": 0.0, "amt": 0.0})
                    _a["qty"] += _g["qty"]
                    _a["amt"] += _g["amount"]
            st.markdown("**이번 달 원가 확인한 코드 {}건**".format(len(_checks)))
            st.caption("`원가(직접입력)` 을 넣거나 고치면 그 값으로, 비워 두면 원가파일 원가로 계산합니다. "
                       "고친 뒤 [저장 · 다시 계산] 을 누르세요. `되돌리기` 를 체크하면 위 확인 목록으로 돌아갑니다.")
            _kdf = pd.DataFrame([{
                "채널": k.split("|", 1)[0],
                "상품코드": _info.get(k, {}).get("raw", k.split("|", 1)[-1]),
                "품목명[규격]": _info.get(k, {}).get("name", ""),
                "평균 판매가": (_info[k]["amt"] / _info[k]["qty"]
                            if k in _info and _info[k]["qty"] else None),
                "원가파일 원가": _info.get(k, {}).get("file"),
                "원가(직접입력)": None if v == E.CHECK_FILE else float(v),
                "되돌리기": False, "_key": k} for k, v in _checks.items()])
            for _c in ("평균 판매가", "원가파일 원가", "원가(직접입력)"):
                _kdf[_c] = pd.to_numeric(_kdf[_c], errors="coerce")
            _ked = st.data_editor(
                _kdf, hide_index=True, width="stretch",
                key="chk_done_{}_{}".format(out["period"], hash(tuple(sorted(
                    (k, str(v)) for k, v in _checks.items()))) % 100000),
                column_order=["채널", "상품코드", "품목명[규격]", "평균 판매가", "원가파일 원가",
                              "원가(직접입력)", "되돌리기"],
                disabled=["채널", "상품코드", "품목명[규격]", "평균 판매가", "원가파일 원가"],
                column_config={
                    "평균 판매가": st.column_config.NumberColumn(format="%d"),
                    "원가파일 원가": st.column_config.NumberColumn(format="%d"),
                    "원가(직접입력)": st.column_config.NumberColumn(
                        format="%d", min_value=0.0, step=100.0, default=None,
                        help="이번 달 이 채널에서 쓸 1개당 원가. 비우면 원가파일 원가"),
                })
            _new, _undo = {}, set()
            for _i, r in _ked.iterrows():
                if r["되돌리기"]:
                    _undo.add(r["_key"])
                    continue
                _v = r["원가(직접입력)"]
                _new[r["_key"]] = E.CHECK_FILE if _v is None or pd.isna(_v) else float(_v)
            _changed = {k: v for k, v in _new.items() if _checks.get(k) != v}
            _b1, _b2 = st.columns([2, 1])
            if _b1.button("저장 · 다시 계산", type="primary", width="stretch",
                          disabled=not _changed, key="chk_save"):
                _save_checks({**_checks, **_changed}, _changed)
            if _b2.button("체크한 줄 되돌리기", width="stretch", disabled=not _undo, key="chk_undo"):
                _save_checks({k: v for k, v in _checks.items() if k not in _undo})
        # 기준 파일에 없어서 직접 넣은(화면·엑셀) 원가로 계산된 품목 — 업로드 뒤에도 보이고 고칠 수 있게
        _ent, _ent_ch = {}, {}
        for _res in results:
            for _g in _res["goods"]:
                if _g["cost_src"] == "보정" and _g.get("cost_master") is None:
                    _a = _ent.setdefault(_g["code"], {"raw": "", "name": "", "qty": 0.0,
                                                      "amt": 0.0, "cost": _g["cost"]})
                    _a["qty"] += _g["qty"]
                    _a["amt"] += _g["amount"]
                    _a["raw"] = _g["code_raw"] or _a["raw"]
                    _a["name"] = _g["name"] or _a["name"]
                    _ent_ch.setdefault(_g["code"], set()).add(_res["ch"]["name"])
        if miss:
            st.error("원가를 못 찾은 {}건 — 원가가 `0` 으로 잡혀 **이익이 과대계상**됩니다. "
                     "아래 `원가(직접입력)` 칸에 넣고 [입력한 원가로 다시 계산] 을 누르세요."
                     .format(len(miss)))
        else:
            st.success("모든 상품의 원가를 찾았습니다."
                       + (" 아래는 기준 파일에 없어서 **직접 넣은 원가**로 계산된 {}건입니다."
                          .format(len(_ent)) if _ent else ""))
        if miss or _ent:
            st.caption("**0원도 넣을 수 있습니다.** 칸을 비워 두면 '아직 안 넣음' 이고, "
                       "`0` 을 적으면 원가가 정말 0원이라는 뜻입니다. "
                       "`입력함` 줄은 지금 쓰고 있는 원가이며, 고쳐서 다시 기억할 수 있습니다.")
            _rows_ = [{"상태": "미매칭", "채널": c, "상품코드": raw, "품목명[규격]": nm,
                       "수량": q, "판매액": a,
                       "원가(직접입력)": (None if manual.get(_k) is None
                                     else float(manual[_k]))}
                      for _k, raw, nm, q, a, c in miss]
            _rows_ += [{"상태": "입력함", "채널": ", ".join(sorted(_ent_ch[_k])),
                        "상품코드": _a["raw"], "품목명[규격]": _a["name"],
                        "수량": _a["qty"], "판매액": _a["amt"], "원가(직접입력)": float(_a["cost"])}
                       for _k, _a in sorted(_ent.items(), key=lambda x: -x[1]["amt"])]
            _mdf = pd.DataFrame(_rows_)
            # 전부 비어 있어도 숫자 열로 잡히도록 (빈칸=안 넣음, 0=원가 0원)
            _mdf["원가(직접입력)"] = pd.to_numeric(_mdf["원가(직접입력)"], errors="coerce")
            _now_cost = {E.code_key(r["상품코드"]): r["원가(직접입력)"]
                         for _i, r in _mdf.iterrows() if r["상태"] == "입력함"}
            miss_df = st.data_editor(
                _mdf,
                width="stretch", hide_index=True, key="miss_editor",
                disabled=["상태", "채널", "상품코드", "품목명[규격]", "수량", "판매액"],
                column_config={
                    "판매액": st.column_config.NumberColumn(format="%d"),
                    "수량": st.column_config.NumberColumn(format="%d"),
                    "원가(직접입력)": st.column_config.NumberColumn(
                        format="%d", min_value=0.0, step=100.0, default=None,
                        help="1개당 원가를 넣으세요. 수량은 자동으로 곱해집니다. "
                             "0 을 넣으면 원가 0원으로 확정합니다."),
                })
            typed = {}
            for _i, r in miss_df.iterrows():
                raw_v = r["원가(직접입력)"]
                if raw_v is None or pd.isna(raw_v):
                    continue                       # 안 넣은 칸은 건너뛴다
                _k = E.code_key(r["상품코드"])
                if _k in _now_cost and float(raw_v) == float(_now_cost[_k]):
                    continue                       # 이미 쓰고 있는 값 그대로면 건너뛴다
                typed[_k] = float(E.num(raw_v))

            def _remember(vals, names, note):
                """원가를 기억(Supabase / 원가보정.xlsx)하고 다시 계산"""
                try:
                    if USE_DB:
                        n = db.upsert_overrides({k: (v, False) for k, v in vals.items()},
                                                names, note=note)
                        where = "Supabase"
                        db_fresh()
                    else:
                        n = append_overrides(vals, names)
                        where = "원가보정.xlsx"
                    st.session_state["manual_cost"] = {**manual, **vals}
                    load_override_cached.clear()
                    st.success("{} 에 {}건 기억했습니다. 다시 계산합니다.".format(where, n))
                    ok, _e = run_calc()
                    if ok:
                        st.rerun()
                except PermissionError:
                    st.error("원가보정.xlsx 가 엑셀에서 열려 있습니다. 닫고 다시 시도하세요.")

            st.caption("넣은 원가는 **기억해 두었다가 다음 달에도 자동으로 씁니다.** "
                       "나중에 기준 파일에 그 코드가 올라오면 **기준 파일 값이 우선**하고 "
                       "여기 값은 자동으로 물러납니다. (우선적용 X)")
            b1, b2 = st.columns([2, 1])
            if b1.button("입력한 원가로 다시 계산 · 기억하기", type="primary",
                         disabled=not typed, width="stretch",
                         help="다음 달부터는 입력하지 않아도 이 원가가 쓰입니다"):
                _remember(typed,
                          {E.code_key(r["상품코드"]): (str(r["상품코드"]), str(r["품목명[규격]"]))
                           for _i, r in miss_df.iterrows()},
                          "화면에서 직접 입력")
            if b2.button("이번 계산에만 쓰기", disabled=not typed, width="stretch",
                         help="기억하지 않고 이번 결과에만 반영합니다"):
                st.session_state["manual_cost"] = {**manual, **typed}
                ok, _e = run_calc()
                if ok:
                    st.rerun()

            # ── 엑셀로 한꺼번에: 내려받아 원가를 채운 뒤 다시 올리기 ──
            st.write("")
            st.markdown("**엑셀로 한꺼번에 넣기·고치기** — 목록을 내려받아 "
                        "`원가(직접입력)` 칸을 채우거나 고친 뒤 그대로 올리세요.")
            x1, x2 = st.columns([1, 2])
            _xbuf = io.BytesIO()
            with pd.ExcelWriter(_xbuf, engine="openpyxl") as _xw:
                _mdf.to_excel(_xw, index=False, sheet_name="미매칭")
                _ws = _xw.sheets["미매칭"]
                for _col, _w in zip("ABCDEFG", [9, 16, 22, 48, 8, 14, 16]):
                    _ws.column_dimensions[_col].width = _w
            x1.download_button(
                "미매칭·입력한 원가 엑셀 내려받기", data=_xbuf.getvalue(),
                file_name="{} 미매칭 원가입력.xlsx".format(out["period"]),
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch")
            up_miss = x2.file_uploader("원가를 채운 엑셀 올리기", type=["xlsx", "xlsm", "csv"],
                                       key="miss_upload", label_visibility="collapsed")
            if up_miss is not None:
                try:
                    if up_miss.name.lower().endswith(".csv"):
                        _udf = pd.read_csv(io.BytesIO(up_miss.getvalue()), dtype={"상품코드": str})
                    else:
                        _udf = pd.read_excel(io.BytesIO(up_miss.getvalue()), dtype={"상품코드": str})
                    _udf.columns = [str(c).strip() for c in _udf.columns]
                    _ccol = "원가(직접입력)" if "원가(직접입력)" in _udf.columns else next(
                        (c for c in _udf.columns if "원가" in c), None)
                    if "상품코드" not in _udf.columns or _ccol is None:
                        st.error("`상품코드` 와 `원가(직접입력)` 열이 있어야 합니다. "
                                 "내려받은 파일을 그대로 쓰세요.")
                    else:
                        up_vals, up_names = {}, {}
                        for _i, r in _udf.iterrows():
                            _code, _v = r["상품코드"], r[_ccol]
                            if _code is None or pd.isna(_code) or not str(_code).strip():
                                continue
                            if isinstance(_v, str):
                                _v = _v.replace(",", "").replace("원", "").strip() or None
                            _v = pd.to_numeric(_v, errors="coerce")
                            if _v is None or pd.isna(_v) or _v < 0:
                                continue           # 빈칸은 '아직 안 넣음'
                            _k = E.code_key(_code)
                            up_vals[_k] = float(_v)
                            up_names[_k] = (str(_code).strip(),
                                            str(r.get("품목명[규격]", "") or ""))
                        if not up_vals:
                            st.warning("원가가 채워진 줄이 없습니다. `원가(직접입력)` 칸을 채워 주세요.")
                        else:
                            _miss_keys = {_k for _k, *_ in miss}
                            _hit = sum(1 for _k in up_vals if _k in _miss_keys)
                            _chg = sum(1 for _k, v in up_vals.items()
                                       if _k in _now_cost and float(v) != float(_now_cost[_k]))
                            st.info("엑셀에서 원가 {}건을 읽었습니다 — 미매칭 {}건 중 {}건 새로 입력, "
                                    "이미 입력한 원가 {}건 변경."
                                    .format(len(up_vals), len(miss), _hit, _chg))
                            st.dataframe(pd.DataFrame(
                                [{"상품코드": up_names[_k][0], "품목명[규격]": up_names[_k][1],
                                  "원가": v} for _k, v in up_vals.items()]),
                                width="stretch", hide_index=True, height=200,
                                column_config={"원가": st.column_config.NumberColumn(format="%d")})
                            # 올리면 바로 DB 에 기억하고 다시 계산 (버튼 없이)
                            _msig = (out["period"], up_miss.name, up_miss.size)
                            if st.session_state.get("miss_upload_saved") != _msig:
                                st.session_state["miss_upload_saved"] = _msig
                                _remember(up_vals, up_names, "엑셀 업로드로 입력")
                            else:
                                st.success("이 엑셀의 원가는 저장되어 계산에 반영됐습니다.")
                except Exception as _ex:
                    st.error("엑셀을 읽지 못했습니다: {}".format(_ex))
        if manual:
            with st.expander("직접 입력한 원가 {}건 — 되돌리기".format(len(manual))):
                st.dataframe(pd.DataFrame([{"상품코드": k, "원가": v}
                                           for k, v in manual.items()
                                           if v is not None]),
                             width="stretch", hide_index=True,
                             column_config={"원가": st.column_config.NumberColumn(format="%d")})
                if st.button("직접 입력한 원가 모두 지우기"):
                    st.session_state["manual_cost"] = {}
                    run_calc()
                    st.rerun()

    with tabs[2]:
        rows = E.fee_default_rows(results)
        if rows:
            st.warning("기준 파일에 요율이 없어 기본율로 계산된 {}건 "
                       "(합계 {} 원)".format(len(rows), WON.format(sum(x[5] for x in rows))))
            st.dataframe(pd.DataFrame(
                [{"채널": a, "상품코드": b, "품목명[규격]": c, "판매액": d,
                  "적용요율": e, "수수료": f} for a, b, c, d, e, f in rows]),
                width="stretch", hide_index=True,
                column_config={"판매액": st.column_config.NumberColumn(format="%d"),
                               "수수료": st.column_config.NumberColumn(format="%d"),
                               "적용요율": st.column_config.NumberColumn(format="percent")})
        else:
            st.success("모든 상품이 기준 파일에서 매칭되었습니다.")

    with tabs[3]:
        rows = E.applied_rows(results)
        if rows:
            over = [r for r in rows if r[6] is not None]
            if over:
                st.warning("기준 파일에 값이 있는데도 보정값으로 덮어쓴 {}건이 있습니다. "
                           "원가 증감 {} 원 — 어느 쪽이 맞는지 확인하세요.".format(
                               len(over), WON.format(sum(r[6] for r in over))))
            st.dataframe(pd.DataFrame(
                [{"채널": a, "상품코드": b, "품목명[규격]": c, "수량": d,
                  "기준 원가": e, "적용 원가": f, "차이(원가합)": g}
                 for a, b, c, d, e, f, g in rows]),
                width="stretch", hide_index=True,
                column_config={k: st.column_config.NumberColumn(format="%d")
                               for k in ["수량", "기준 원가", "적용 원가", "차이(원가합)"]})
        else:
            st.info("적용된 보정이 없습니다.")

    with tabs[4]:
        if not conflicts:
            st.success("중복 등록된 상품코드가 없습니다.")
        else:
            sold = {}
            for res in results:
                for g in res["goods"]:
                    a = sold.setdefault(g["code"], {"qty": 0.0, "amt": 0.0, "name": g["name"]})
                    a["qty"] += g["qty"]
                    a["amt"] += g["amount"]
            hit = [c for c in conflicts if c["code"] in sold]
            risk = sum(sold[c["code"]]["qty"] * c["spread"] for c in hit)
            amt = sum(sold[c["code"]]["amt"] for c in hit)

            st.warning(
                "같은 상품코드가 **서로 다른 원가**로 여러 번 등록되어 있습니다 — "
                "**기재날짜가 가장 최근인 값**을 사용합니다.\n\n"
                "- 중복 코드 **{:,}개** (이번 달 실제 판매된 것 **{:,}개**, 판매액 {} 원)\n"
                "- 어느 값을 쓰느냐에 따라 원가가 최대 **{} 원**까지 달라질 수 있습니다"
                .format(len(conflicts), len(hit), WON.format(amt), WON.format(risk)))

            only_sold = st.checkbox("이번 달 판매된 것만 보기", value=True, key="conf_sold")
            show = hit if only_sold else conflicts
            show = sorted(show, key=lambda c: -(sold.get(c["code"], {}).get("amt", 0)
                                                if only_sold else c["spread"]))
            if not show:
                st.info("이번 달 판매된 상품 중에는 중복 코드가 없습니다.")
            else:
                st.caption("★ 가 실제로 사용된 값입니다. "
                           + ("판매액이 큰 순서" if only_sold else "금액 차이가 큰 순서"))
                rows = []
                for c in show:
                    s = sold.get(c["code"], {})
                    for r in c["rows"]:
                        rows.append({
                            "상품코드": c["code"],
                            "사용": "★" if r.get("used") else "",
                            "기재날짜": r["date_txt"],
                            "시트": r["sheet"],
                            "상품명": r["name"],
                            "옵션명": r["opt"],
                            "원가": r["value"],
                            "최고-최저": c["spread"],
                            "이번달 판매액": s.get("amt", 0),
                            "이번달 수량": s.get("qty", 0),
                        })
                st.dataframe(
                    pd.DataFrame(rows), width="stretch", hide_index=True, height=520,
                    column_config={k: st.column_config.NumberColumn(format="%d")
                                   for k in ["원가", "최고-최저", "이번달 판매액", "이번달 수량"]})
                st.caption("같은 코드에 상품명·옵션명이 다르게 붙어 있다면, "
                           "마진율표에서 `공급처옵션` 코드가 여러 옵션에 공용으로 쓰인 것입니다. "
                           "정확한 원가가 필요하면 옵션별로 코드를 나누거나 "
                           "`원가보정.xlsx` 에 해당 코드를 직접 지정하세요.")

    for i, res in enumerate(results, start=5):
        with tabs[i]:
            ch = res["ch"]
            rows = []
            for g in res["goods"]:
                row = {"품목그룹3": g["group_name"], "상품코드": g["code_raw"],
                       "품목명[규격]": g["name"], "수량": g["qty"], "판매액": g["amount"],
                       "원가": g["cost"], "원가합": g["cost_sum"], "원가출처": g["cost_src"]}
                if ch["seller"]:
                    row["셀러수수료율"] = g["fee_rate"]
                    row["요율출처"] = g["fee_src"]
                    row["셀러수수료"] = g["fee_sum"]
                p = g["amount"] - g["cost_sum"] - g["fee_sum"]
                row["이익액"] = p
                row["이익률"] = p / g["amount"] if g["amount"] else 0.0
                rows.append(row)
            df = pd.DataFrame(rows)
            if "셀러수수료율" in df.columns:
                # 화면에서는 % 숫자로 고치게 한다 (15 = 15%)
                df["셀러수수료율(%)"] = (df["셀러수수료율"].astype(float) * 100).round(4)
                df = df.drop(columns=["셀러수수료율"])
            only_bad = st.checkbox("원가 미매칭만 보기", key="flt_" + ch["name"])
            if only_bad:
                df = df[df["원가출처"] == "미매칭"]
            df = df.reset_index(drop=True)
            cols = [c for c in ["품목그룹3", "상품코드", "품목명[규격]", "수량", "판매액", "원가",
                                "원가합", "원가출처", "셀러수수료율(%)", "요율출처", "셀러수수료",
                                "이익액", "이익률"] if c in df.columns]
            fmt = {c: st.column_config.NumberColumn(format="%d")
                   for c in ["수량", "판매액", "원가합", "셀러수수료", "이익액"] if c in df.columns}
            fmt["원가"] = st.column_config.NumberColumn(
                format="%d", min_value=0.0, step=10.0, help="고치면 기억해 두었다가 다음 계산에도 씁니다")
            fmt["이익률"] = st.column_config.NumberColumn(format="percent")
            if "셀러수수료율(%)" in df.columns:
                fmt["셀러수수료율(%)"] = st.column_config.NumberColumn(
                    format="%.2f%%", min_value=0.0, max_value=100.0, step=0.1,
                    help="15 를 넣으면 15% 입니다. 고치면 기억해 두었다가 다음 계산에도 씁니다")
            st.caption("✏️ **원가**·**셀러수수료율** 칸을 고친 뒤 아래 [수정한 값 기억 · 다시 계산] 을 누르면, "
                       "고친 값은 **기준 파일보다 우선** 적용되고 다음 달에도 계속 쓰입니다.")
            ed = st.data_editor(
                df[cols], width="stretch", hide_index=True, column_config=fmt, height=460,
                disabled=[c for c in cols if c not in ("원가", "셀러수수료율(%)")],
                key="ed_%s_%s_%d" % (ch["name"], out.get("period"), st.session_state.get("ed_ver", 0)))

            # 바뀐 칸만 골라낸다 (상품코드 기준)
            cost_new, fee_new, nm_new = {}, {}, {}
            for i in range(len(df)):
                k = E.code_key(df.at[i, "상품코드"])
                if not k:
                    continue
                v0, v1 = df.at[i, "원가"], ed.at[i, "원가"]
                if v1 is not None and not pd.isna(v1) and abs(float(v1) - float(v0 or 0)) > 1e-9:
                    cost_new[k] = float(v1)
                    nm_new[k] = (str(df.at[i, "상품코드"]), str(df.at[i, "품목명[규격]"]))
                if "셀러수수료율(%)" in df.columns:
                    f0, f1 = df.at[i, "셀러수수료율(%)"], ed.at[i, "셀러수수료율(%)"]
                    if f1 is not None and not pd.isna(f1) and abs(float(f1) - float(f0 or 0)) > 1e-9:
                        fee_new[k] = float(f1) / 100.0
            if cost_new or fee_new:
                st.info("고친 값 — 원가 {}건 · 셀러수수료율 {}건".format(len(cost_new), len(fee_new)))
            if st.button("수정한 값 기억 · 다시 계산", type="primary",
                         disabled=not (cost_new or fee_new), key="ed_save_%s" % ch["name"]):
                try:
                    if USE_DB:
                        if cost_new:
                            db.upsert_overrides({k: (v, True) for k, v in cost_new.items()},
                                                nm_new, note="결과 화면에서 직접 수정")
                        if fee_new:
                            db.upsert_fee_overrides(fee_new, note="결과 화면에서 직접 수정")
                        db_fresh()
                    else:
                        if cost_new:
                            append_overrides(cost_new, nm_new, force=True)
                        if fee_new:
                            append_fee_overrides(fee_new)
                        load_override_cached.clear()
                    snap_ = st.session_state.get("calc_snapshot")
                    if snap_:
                        snap_["override"] = dict(snap_["override"])
                        snap_["fee_override"] = dict(snap_["fee_override"])
                        for k, v in cost_new.items():
                            snap_["override"][k] = (v, True)
                        snap_["fee_override"].update(fee_new)
                        # 이 코드에 남아 있던 '이번 계산에만' 값은 지운다 (새 값이 이기도록)
                        _mc = st.session_state.get("manual_cost", {})
                        for k in cost_new:
                            _mc.pop(k, None)
                    st.session_state["ed_ver"] = st.session_state.get("ed_ver", 0) + 1
                    ok, _e = run_calc()
                    if ok:
                        st.rerun()
                except PermissionError:
                    st.error("원가보정.xlsx 가 엑셀에서 열려 있습니다. 닫고 다시 시도하세요.")
                except Exception as e:
                    st.error("저장 실패: {}".format(e))

            # 직접 수정해 둔 값 되돌리기
            _snap_now = st.session_state.get("calc_snapshot") or {}
            _ov, _fo = _snap_now.get("override", {}), _snap_now.get("fee_override", {})
            _mine = []
            for g in res["goods"]:
                k = g["code"]
                if (k in _ov and _ov[k][1]) or k in _fo:
                    _mine.append({"상품코드": g["code_raw"], "품목명[규격]": g["name"],
                                  "고친 원가": _ov[k][0] if k in _ov and _ov[k][1] else None,
                                  "기준 원가": g.get("cost_master"),
                                  "고친 요율(%)": _fo[k] * 100 if k in _fo else None,
                                  "되돌리기": False, "_k": k})
            if _mine:
                with st.expander("직접 고친 값 {}건 — 되돌리기".format(len(_mine))):
                    _rdf = st.data_editor(
                        pd.DataFrame(_mine), width="stretch", hide_index=True,
                        key="ed_undo_%s_%d" % (ch["name"], st.session_state.get("ed_ver", 0)),
                        disabled=["상품코드", "품목명[규격]", "고친 원가", "기준 원가", "고친 요율(%)"],
                        column_order=["상품코드", "품목명[규격]", "고친 원가", "기준 원가",
                                      "고친 요율(%)", "되돌리기"],
                        column_config={"고친 원가": st.column_config.NumberColumn(format="%d"),
                                       "기준 원가": st.column_config.NumberColumn(format="%d"),
                                       "고친 요율(%)": st.column_config.NumberColumn(format="%.2f%%")})
                    _undo = [r["_k"] for _i, r in _rdf.iterrows() if r["되돌리기"]]
                    st.caption("되돌리면 기준 파일(마진율표) 값으로 다시 계산합니다.")
                    if st.button("선택한 항목 되돌리기", disabled=not _undo,
                                 key="ed_undo_btn_%s" % ch["name"]):
                        try:
                            c_codes = [k for k in _undo if k in _ov and _ov[k][1]]
                            f_codes = [k for k in _undo if k in _fo]
                            if USE_DB:
                                db.delete_overrides(c_codes)
                                db.delete_fee_overrides(f_codes)
                                db_fresh()
                            else:
                                remove_file_overrides(set(c_codes), set(f_codes))
                                load_override_cached.clear()
                            if _snap_now:
                                _snap_now["override"] = {k: v for k, v in _ov.items() if k not in c_codes}
                                _snap_now["fee_override"] = {k: v for k, v in _fo.items() if k not in f_codes}
                            st.session_state["ed_ver"] = st.session_state.get("ed_ver", 0) + 1
                            ok, _e = run_calc()
                            if ok:
                                st.rerun()
                        except PermissionError:
                            st.error("원가보정.xlsx 가 엑셀에서 열려 있습니다. 닫고 다시 시도하세요.")
                        except Exception as e:
                            st.error("되돌리기 실패: {}".format(e))
            if res["delivery"]:
                st.caption("배송비 (이익 계산 제외) — {} 원".format(
                    WON.format(res["delivery_sales"])))
                st.dataframe(pd.DataFrame(
                    [{"품목명[규격]": d["name"], "수량": d["qty"], "판매액": d["amount"]}
                     for d in res["delivery"]]),
                    width="stretch", hide_index=True,
                    column_config={"수량": st.column_config.NumberColumn(format="%d"),
                                   "판매액": st.column_config.NumberColumn(format="%d")})

    if not USE_DB and st.button("결과 폴더에도 저장"):
        OUT_DIR.mkdir(exist_ok=True)
        p = OUT_DIR / "{} 이익률.xlsx".format(out["period"])
        try:
            p.write_bytes(out["xlsx"])
            st.success("저장했습니다 — 결과/{}".format(p.name))
        except PermissionError:
            st.error("'{}' 가 엑셀에서 열려 있습니다. 닫고 다시 시도하세요.".format(p.name))
