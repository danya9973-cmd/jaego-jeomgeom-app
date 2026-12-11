"""재고점검 대시보드 — 받은 파일을 올려 재고점검.py를 돌리고 결과를 보여 준다.

실행:  streamlit run app.py
올린 파일은 세션별 임시 폴더에만 놓는다. 재고점검.py · 재고기준.yaml은 고치지 않는다.
이 폴더에 출력/ 결과가 있으면(로컬) 그것도 볼 수 있다.
"""
import re
from pathlib import Path

import openpyxl
import pandas as pd
import streamlit as st

from app_lib import ROOT, nfc, 분류, 점검, 실행

st.set_page_config(page_title="재고 점검", layout="wide")


def 결과_기준일들(폴더):
    출력 = Path(폴더) / "출력"
    if not 출력.exists():
        return []
    out = []
    for p in 출력.iterdir():
        m = re.fullmatch(r"재고점검_(\d{4}-\d{2}-\d{2})\.xlsx", nfc(p.name))
        if m:
            out.append(m.group(1))
    return sorted(out, reverse=True)


def 결과경로(폴더, T):
    출력 = Path(폴더) / "출력"
    return 출력 / f"재고점검_{T}.xlsx", 출력 / f"품절안내_{T}.md"


@st.cache_data
def 시트_읽기(path: str, mtime: float):
    wb = openpyxl.load_workbook(path, data_only=True)
    out = {}
    for ws in wb:
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        out[ws.title] = rows
    return out


def 표로(rows):
    """첫 행을 헤더로, 빈 행에서 끊는다."""
    rows = [r for r in rows]
    if not rows:
        return pd.DataFrame()
    head = [h if h is not None else f"열{i}" for i, h in enumerate(rows[0])]
    body = []
    for r in rows[1:]:
        if all(x is None for x in r):
            break
        body.append(r)
    df = pd.DataFrame(body, columns=head)
    return df.dropna(axis=1, how="all")


def 요약_파싱(rows):
    할일, 건수, 단종 = [], [], []
    sec = None
    for r in rows:
        v = [x for x in r if x is not None]
        if not v:
            continue
        first = str(v[0])
        if first == "이번 주에 할 일":
            sec = "할일"; continue
        if first == "경고별 건수":
            sec = "건수"; continue
        if first.startswith("단종 품목 재고"):
            sec = "단종"; 단종_제목 = first; continue
        if sec == "할일":
            할일.append(first)
        elif sec == "건수":
            건수.append(r)
        elif sec == "단종":
            단종.append(r)
    return 할일, 건수, 단종


def 날짜정리(df):
    for c in df.columns:
        if pd.api.types.is_datetime64_any_dtype(df[c]):
            df[c] = df[c].dt.strftime("%Y-%m-%d")
    return df


# ── 사이드바 ──────────────────────────────────────────────────
st.sidebar.title("재고 점검")
로컬결과 = 결과_기준일들(ROOT)
모드 = st.sidebar.radio("데이터", ["파일 올려서 점검", "이 폴더 결과 보기"], horizontal=True) if 로컬결과 else "파일 올려서 점검"

if 모드 == "이 폴더 결과 보기":
    작업폴더 = ROOT
else:
    올림 = st.sidebar.file_uploader(
        "받은 파일 올리기", type=["xlsx", "csv"], accept_multiple_files=True,
        help="물류관리.xlsx, WMS_재고현황_로트별_*.xlsx, WMS_수불내역_*.csv, 구매_발주잔량_*.xlsx "
             "(선택: 신규품목_구매팀.xlsx, 지난 결과 재고점검_*.xlsx)",
    )
    files = {nfc(u.name): u.getvalue() for u in (올림 or [])}
    분류표 = [(n, *(분류(n) or ("알 수 없음 — 쓰지 않음", "", None))) for n in files]
    if 분류표:
        with st.sidebar.expander(f"올린 파일 {len(분류표)}개", expanded=False):
            st.dataframe(pd.DataFrame([(n, k, d) for n, k, _, d in 분류표], columns=["파일", "종류", "날짜"]),
                         hide_index=True, width="stretch")
    재고일 = sorted({d for _, k, _, d in 분류표 if k == "재고현황"}, reverse=True)
    if 재고일:
        run_T = st.sidebar.selectbox("기준일 (재고현황 날짜)", 재고일)
        빠짐, 경고들 = 점검(files, run_T)
        for m in 빠짐:
            st.sidebar.error(f"없음: {m}")
        for m in 경고들:
            st.sidebar.warning(m)
        if st.sidebar.button("점검 실행", type="primary", disabled=bool(빠짐)):
            with st.spinner(f"{run_T} 점검 중…"):
                w, code, out, err = 실행(files, run_T, st.session_state.get("work"))
            st.session_state["work"] = str(w)
            st.session_state["last_run"] = (str(run_T), code, out, err)
            st.cache_data.clear()
            st.rerun()
    작업폴더 = Path(st.session_state["work"]) if "work" in st.session_state else None

if 작업폴더 is None or not 결과_기준일들(작업폴더):
    st.title("재고 점검")
    if "last_run" in st.session_state and st.session_state["last_run"][1] != 0:
        _, code, out, err = st.session_state["last_run"]
        st.error(f"재고점검.py가 오류로 멈췄습니다 (종료 코드 {code}). 스크립트는 고치지 않았습니다.")
        st.code((out or "") + "\n" + (err or ""), language=None)
    st.markdown(
        """
왼쪽에서 받은 파일을 한꺼번에 올린 뒤 **점검 실행**을 누르세요.

| 파일 | 이름 | 필수 |
|---|---|---|
| 품목 기준 | `물류관리.xlsx` | ✔ |
| 재고 | `WMS_재고현황_로트별_<기준일 YYYYMMDD>.xlsx` | ✔ |
| 발주잔량 | `구매_발주잔량_<기준일 YYYYMMDD>.xlsx` | ✔ |
| 수불 | `WMS_수불내역_<시작>_<끝>.csv` — 일평균(28일)을 내려면 **지난 주 파일도 함께** | ✔ |
| 신규품목 | `신규품목_구매팀.xlsx` — 기준 없는 품목의 구매팀 값 보기 | |
| 지난 결과 | `재고점검_<지난 기준일>.xlsx` — 지난 주 대비 비교 | |

올린 파일은 이 세션의 서버 임시 폴더에만 놓이고, 다시 실행하면 이전 것은 지워집니다.
"""
    )
    st.stop()

결과들 = 결과_기준일들(작업폴더)
T = st.sidebar.selectbox("볼 결과 (기준일)", 결과들)
xlsx, md = 결과경로(작업폴더, T)

if "last_run" in st.session_state:
    rT, code, out, err = st.session_state["last_run"]
    with st.sidebar.expander(f"마지막 실행 로그 — {rT}", expanded=code != 0):
        if code != 0:
            st.error(f"오류로 멈췄습니다 (종료 코드 {code}). 스크립트는 고치지 않았습니다.")
        st.code(out or "(출력 없음)", language=None)
        errs = "\n".join(l for l in (err or "").splitlines() if "Pandas4Warning" not in l and "dayofweek" not in l)
        if errs.strip():
            st.code(errs, language=None)

st.sidebar.divider()
st.sidebar.download_button("결과 엑셀 받기", xlsx.read_bytes(), file_name=xlsx.name)
if md.exists():
    st.sidebar.download_button("품절안내 MD 받기", md.read_bytes(), file_name=md.name)

# ── 본문 ──────────────────────────────────────────────────────
S = 시트_읽기(str(xlsx), xlsx.stat().st_mtime)
할일, 건수, 단종 = 요약_파싱(S.get("요약", []))
대비시트 = [n for n in S if n.startswith("대비_")]

st.title(f"재고 점검 — {T}")

tabs = st.tabs(["요약", "발주 추천", "품절 경고", "유통기한", "기준 없음", "지난 대비", "품절 안내문", "로트 · 일평균"])

with tabs[0]:
    st.subheader("이번 주에 할 일")
    for s in 할일:
        st.markdown(f"- {s}")

    st.subheader("경고별 건수")
    if 건수:
        df = 표로(건수)
        cols = st.columns(4)
        핵심 = df[df["경고"].isin(["발주 추천", "품절", "유통기한 지남", "폐기 위험"])] if "경고" in df else df.head(0)
        for c, (_, r) in zip(cols, 핵심.iterrows()):
            c.metric(r["경고"], r["건수"], r.get("수량") if pd.notna(r.get("수량")) else None, delta_color="off")
        st.dataframe(df, hide_index=True, width="stretch")

    if 단종:
        st.subheader("단종 품목 재고 (발주하지 않음)")
        st.dataframe(날짜정리(표로(단종)), hide_index=True, width="stretch")

with tabs[1]:
    rows = S.get("발주추천", [])
    idx = next((i for i, r in enumerate(rows) if r and r[0] == "공급사별 합계"), None)
    상세 = 표로(rows[:idx] if idx is not None else rows)
    합계 = 표로(rows[idx + 1:]) if idx is not None else pd.DataFrame()

    if not 합계.empty:
        st.subheader("공급사별 합계")
        c1, c2 = st.columns([2, 3])
        c1.dataframe(합계, hide_index=True, width="stretch")
        chart = 합계[합계["공급사"] != "합계"].set_index("공급사")[["추천박스"]]
        c2.bar_chart(chart, horizontal=True)

    st.subheader(f"품목별 추천 ({len(상세)}개)")
    공급사들 = sorted(상세["공급사"].dropna().unique()) if "공급사" in 상세 else []
    선택 = st.multiselect("공급사", 공급사들)
    view = 상세[상세["공급사"].isin(선택)] if 선택 else 상세
    st.dataframe(view, hide_index=True, width="stretch")

with tabs[2]:
    df = 날짜정리(표로(S.get("품절경고", [])))
    if df.empty:
        st.success("품절 경고가 없습니다.")
    else:
        for k in df["경고"].unique():
            sub = df[df["경고"] == k]
            st.subheader(f"{k} ({len(sub)})")
            st.dataframe(sub.drop(columns="경고"), hide_index=True, width="stretch")

with tabs[3]:
    df = 날짜정리(표로(S.get("유통기한", [])))
    if df.empty:
        st.success("유통기한 경고가 없습니다.")
    else:
        종류 = st.multiselect("경고", list(df["경고"].unique()), default=list(df["경고"].unique()))
        st.dataframe(df[df["경고"].isin(종류)], hide_index=True, width="stretch")

with tabs[4]:
    df = 날짜정리(표로(S.get("기준없음", [])))
    if df.empty:
        st.success("기준 없는 품목이 없습니다.")
    else:
        st.warning(f"품목 시트에 없는 코드 {len(df)}개 — 점검에서 뺐습니다. 물류관리.xlsx 품목 시트에 값을 넣은 뒤 다시 실행하세요.")
        st.dataframe(df, hide_index=True, width="stretch")
        구매 = Path(작업폴더) / "신규품목_구매팀.xlsx"
        if 구매.exists():
            g = pd.read_excel(구매)
            g = g[g["품목코드"].isin(df["품목코드"])]
            if not g.empty:
                st.subheader("구매팀 파일 값 (신규품목_구매팀.xlsx)")
                st.caption("상태 칸은 구매팀 파일에 없어 확인이 필요합니다.")
                st.dataframe(g, hide_index=True, width="stretch")

with tabs[5]:
    if not 대비시트:
        st.info("첫 실행이라 비교 없음")
    for name in 대비시트:
        df = 표로(S[name])
        st.caption(f"시트 «{name}»")
        num = df[df["내용"].isna()].drop(columns="내용")
        lst = df[df["내용"].notna()]
        건 = num[~num["항목"].str.startswith("공급사 박스")]
        박스 = num[num["항목"].str.startswith("공급사 박스")].copy()

        st.subheader("건수 변화")
        cols = st.columns(4)
        for i, (_, r) in enumerate(건.iterrows()):
            cols[i % 4].metric(r["항목"], r["이번"], r["변화"], delta_color="inverse")

        st.subheader("목록 변화")
        for _, r in lst.iterrows():
            with st.expander(f"{r['항목']} — {r['변화']}개"):
                st.write(r["내용"])

        if not 박스.empty:
            st.subheader("공급사 박스 변화")
            박스["공급사"] = 박스["항목"].str.replace("공급사 박스 — ", "", regex=False)
            st.bar_chart(박스.set_index("공급사")[["지난", "이번"]], stack=False)
            st.dataframe(박스[["공급사", "지난", "이번", "변화"]], hide_index=True, width="stretch")

with tabs[6]:
    if md.exists():
        st.markdown(md.read_text(encoding="utf-8"))
    else:
        st.info("품절안내 파일이 없습니다.")

with tabs[7]:
    sub = st.radio("시트", ["로트", "일평균"], horizontal=True)
    df = 날짜정리(표로(S.get(sub, [])))
    q = st.text_input("품목코드 · 품목명 검색")
    if q:
        mask = df.astype(str).apply(lambda c: c.str.contains(q, case=False, na=False)).any(axis=1)
        df = df[mask]
    st.dataframe(df, hide_index=True, width="stretch")
