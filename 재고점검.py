"""재고점검.py — 재고기준.yaml을 따라 로트 상태와 유통기한 경고를 낸다.

사용법:  python 재고점검.py 2026-03-02
결과:    출력/재고점검_2026-03-02.xlsx  (시트: 요약, 발주추천, 품절경고, 유통기한, 기준없음, 대비_MMDD, 로트, 일평균)
         출력/품절안내_2026-03-02.md   (영업팀 안내 문안)

범위: 로트 상태 · 일평균 출고 · 폐기 위험 · 품절 경고 · 발주 추천 · 요약.
받은 파일은 읽기만 한다.
"""
import datetime as dt
import math
import re
import sys
import unicodedata
from pathlib import Path

import pandas as pd
import yaml

ROOT = Path(__file__).resolve().parent
기준파일 = ROOT / "재고기준.yaml"
받은폴더 = ROOT / "받은파일"
출력폴더 = ROOT / "출력"

출고가능, 기한지남, 유통기한지남 = "출고 가능", "출고 기한 지남", "유통기한 지남"


def 파일_찾기(폴더, 패턴):
    """macOS 파일명은 한글이 NFD로 저장되므로 NFC로 맞춰서 정규식으로 찾는다."""
    rx = re.compile(패턴)
    return sorted(p for p in 폴더.iterdir() if rx.fullmatch(unicodedata.normalize("NFC", p.name)))


def 경고(msg):
    print(f"[경고] {msg}")


# ── 설정 ────────────────────────────────────────────────────────
def 설정_읽기():
    y = yaml.safe_load(기준파일.read_text(encoding="utf-8"))
    f = y["파일"]
    return {
        "품목_경로": ROOT / f["품목"]["경로"],
        "품목_시트": f["품목"]["시트"],
        "품목_컬럼": list(f["품목"]["컬럼"]),
        "수불_컬럼": list(f["수불내역"]["컬럼"]),
        "재고_시트": f["재고현황"]["시트"],
        "재고_컬럼": list(f["재고현황"]["컬럼"]),
        "발주_시트": f["발주잔량"]["시트"],
        "발주주기": int(y["규칙"]["발주주기"]["값"]),
        "발주_컬럼": list(f["발주잔량"]["컬럼"]),
        "기간": int(y["규칙"]["일평균_출고"]["분모"]),
        "포함구분": y["규칙"]["일평균_출고"]["포함"],
    }


def 컬럼_확인(df, 필요, 이름):
    없음 = [c for c in 필요 if c not in df.columns]
    if 없음:
        sys.exit(f"[오류] {이름}에 필요한 컬럼이 없습니다: {없음}")


# ── 입력 ────────────────────────────────────────────────────────
def 품목_읽기(cfg):
    it = pd.read_excel(cfg["품목_경로"], sheet_name=cfg["품목_시트"], dtype=object)
    컬럼_확인(it, cfg["품목_컬럼"], "품목 시트")
    it["품목코드"] = it["품목코드"].astype(str).str.strip()
    if it["품목코드"].duplicated().any():
        sys.exit("[오류] 품목 시트에 중복된 품목코드가 있습니다")
    it["유통기한(일)"] = pd.to_numeric(it["유통기한(일)"], errors="coerce")
    return it.set_index("품목코드")


def 수불_읽기(cfg, T):
    """기준일 이하 폴더의 수불 CSV를 모두 합친다. 같은 일자는 더 늦은 폴더 것만 쓴다."""
    조각 = []
    for 폴더 in sorted(받은폴더.iterdir()):
        try:
            폴더일 = pd.Timestamp(dt.date.fromisoformat(폴더.name))
        except ValueError:
            continue
        if 폴더일 > T:
            continue
        for p in 파일_찾기(폴더, r"WMS_수불내역_\d{8}_\d{8}\.csv"):
            df = pd.read_csv(p, dtype=str, encoding="utf-8-sig", keep_default_na=False)
            컬럼_확인(df, cfg["수불_컬럼"], p.name)
            df["_폴더"] = 폴더일
            조각.append(df)
    if not 조각:
        sys.exit(f"[오류] {T:%Y-%m-%d} 이전 폴더에 수불 CSV가 없습니다")
    sb = pd.concat(조각, ignore_index=True)
    sb["일자"] = pd.to_datetime(sb["일자"], format="%Y-%m-%d")
    sb["수량"] = pd.to_numeric(sb["수량"])
    sb["품목코드"] = sb["품목코드"].str.strip()
    # 같은 일자가 여러 파일에 있으면 가장 늦은 폴더 것만
    최신 = sb.groupby("일자")["_폴더"].transform("max")
    겹침 = (sb["_폴더"] != 최신).sum()
    if 겹침:
        경고(f"수불 파일끼리 일자가 겹쳐 이전 파일의 {겹침}행을 뺐습니다")
    sb = sb[sb["_폴더"] == 최신]
    print(f"수불: 파일 {len(조각)}개, {sb['일자'].min():%Y-%m-%d} ~ {sb['일자'].max():%Y-%m-%d}, {len(sb):,}행")
    return sb


def 만료일_변환(v):
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return pd.NaT
    if isinstance(v, (dt.datetime, dt.date)):
        return pd.Timestamp(v)
    s = str(v).strip()
    if s == "":
        return pd.NaT
    for pat, fmt in ((r"\d{8}", "%Y%m%d"), (r"\d{4}\.\d{2}\.\d{2}", "%Y.%m.%d"), (r"\d{4}-\d{2}-\d{2}", "%Y-%m-%d")):
        if re.fullmatch(pat, s):
            return pd.to_datetime(s, format=fmt)
    raise ValueError(s)


def 재고_읽기(cfg, T):
    폴더 = 받은폴더 / f"{T:%Y-%m-%d}"
    찾음 = 파일_찾기(폴더, rf"WMS_재고현황_로트별_{T:%Y%m%d}\.xlsx") if 폴더.exists() else []
    if not 찾음:
        sys.exit(f"[오류] 재고현황 파일이 없습니다: {폴더}/WMS_재고현황_로트별_{T:%Y%m%d}.xlsx")
    p = 찾음[0]
    st = pd.read_excel(p, sheet_name=cfg["재고_시트"], dtype=object)
    컬럼_확인(st, cfg["재고_컬럼"], p.name)
    st["품목코드"] = st["품목코드"].astype(str).str.strip()
    비EA = st["단위"] != "EA"
    if 비EA.any():
        sys.exit(f"[오류] 재고현황 단위가 EA가 아닌 행 {비EA.sum()}개")
    만료, 오류 = [], []
    for i, v in st["유통기한"].items():
        try:
            만료.append(만료일_변환(v))
        except ValueError:
            만료.append(pd.NaT)
            오류.append(i)
    st["만료일"] = 만료
    if 오류:
        경고(f"유통기한을 날짜로 읽지 못한 {len(오류)}행을 뺐습니다: {st.loc[오류, '로트번호'].tolist()}")
        st = st.drop(index=오류)
    st["가용수량"] = pd.to_numeric(st["가용수량"])
    return st


def 발주잔량_읽기(cfg, T, it):
    폴더 = 받은폴더 / f"{T:%Y-%m-%d}"
    찾음 = 파일_찾기(폴더, rf"구매_발주잔량_{T:%Y%m%d}\.xlsx") if 폴더.exists() else []
    if not 찾음:
        sys.exit(f"[오류] 발주잔량 파일이 없습니다: {폴더}/구매_발주잔량_{T:%Y%m%d}.xlsx")
    po = pd.read_excel(찾음[0], sheet_name=cfg["발주_시트"], dtype=object)
    컬럼_확인(po, cfg["발주_컬럼"], 찾음[0].name)
    po["품목코드"] = po["품목코드"].astype(str).str.strip()
    for c in ("발주수량(박스)", "입고수량(박스)", "잔량(박스)"):
        po[c] = pd.to_numeric(po[c])
    po["입고예정일"] = pd.to_datetime(po["입고예정일"])
    틀림 = po["발주수량(박스)"] - po["입고수량(박스)"] != po["잔량(박스)"]
    if 틀림.any():
        경고(f"잔량 ≠ 발주수량 − 입고수량 인 발주 {po.loc[틀림, '발주번호'].tolist()}")
    모름 = po[~po["품목코드"].isin(it.index)].copy()
    if len(모름):
        경고(f"발주잔량에 품목 시트에 없는 코드 {sorted(set(모름['품목코드']))} — 기준 없음으로 빼고 계산합니다")
    po = po[po["품목코드"].isin(it.index) & (po["잔량(박스)"] > 0)].copy()
    po["잔량_EA"] = po["잔량(박스)"] * po["품목코드"].map(it["입수(EA/박스)"])
    지연 = po["입고예정일"] < T
    if 지연.any():
        경고(f"입고예정일이 지났는데 잔량이 남은 발주 {지연.sum()}건")
    return po, 모름


# ── 계산 ────────────────────────────────────────────────────────
def 일평균_계산(sb, it, T, cfg):
    N = cfg["기간"]
    시작, 끝 = T - pd.Timedelta(days=N), T - pd.Timedelta(days=1)
    if sb["일자"].min() > 시작 or sb["일자"].max() < 끝:
        경고(f"수불이 {시작:%Y-%m-%d} ~ {끝:%Y-%m-%d}를 다 덮지 못합니다")
    출고 = sb[sb["구분"].isin(cfg["포함구분"]) & (sb["일자"] <= 끝)]
    합 = 출고[출고["일자"] >= 시작].groupby("품목코드")["수량"].sum()
    첫출고 = 출고.groupby("품목코드")["일자"].min()
    out = pd.DataFrame(index=it.index)
    out["출고합_28일"] = 합.reindex(it.index).fillna(0)
    out["첫출고일"] = 첫출고.reindex(it.index)
    신규 = out["첫출고일"] >= 시작
    out["분모"] = float(N)
    out.loc[신규, "분모"] = (T - out.loc[신규, "첫출고일"]).dt.days
    out["일평균"] = out["출고합_28일"] / out["분모"]
    return out


def 로트_계산(st, it, 평균, T):
    lot = (st.groupby(["품목코드", "로트번호"], as_index=False)
             .agg(수량=("가용수량", "sum"), 만료일=("만료일", "min"), 만료일_수=("만료일", "nunique")))
    if (lot["만료일_수"] > 1).any():
        경고(f"만료일이 둘 이상인 로트: {lot.loc[lot['만료일_수'] > 1, '로트번호'].tolist()} (빠른 날짜 사용)")
    없는코드 = sorted(set(lot["품목코드"]) - set(it.index))
    if 없는코드:
        경고(f"재고현황에 품목 시트에 없는 코드 {없는코드} — 기준 없음으로 빼고 계산합니다")
        lot = lot[lot["품목코드"].isin(it.index)]
    lot["품목명"] = lot["품목코드"].map(it["품목명"])
    lot["상태(품목)"] = lot["품목코드"].map(it["상태"])
    lot["유통기한(일)"] = lot["품목코드"].map(it["유통기한(일)"])
    lot["입수"] = lot["품목코드"].map(it["입수(EA/박스)"])
    lot["일평균"] = lot["품목코드"].map(평균["일평균"])

    기한있음 = lot["유통기한(일)"].notna() & lot["만료일"].notna()
    lot["남은일수"] = (lot["만료일"] - T).dt.days
    lot["마지막출고가능일"] = pd.NaT
    lot.loc[기한있음, "마지막출고가능일"] = [
        e - pd.Timedelta(days=math.ceil(d / 3)) for e, d in zip(lot.loc[기한있음, "만료일"], lot.loc[기한있음, "유통기한(일)"])
    ]
    lot["마지막출고가능일"] = pd.to_datetime(lot["마지막출고가능일"])
    lot["로트상태"] = 출고가능
    lot.loc[기한있음 & (lot["남은일수"] < lot["유통기한(일)"] / 3), "로트상태"] = 기한지남
    lot.loc[기한있음 & (lot["만료일"] < T), "로트상태"] = 유통기한지남
    무기한_만료없음 = lot["유통기한(일)"].notna() & lot["만료일"].isna()
    if 무기한_만료없음.any():
        경고(f"유통기한(일)이 있는데 만료일이 빈 로트 {무기한_만료없음.sum()}개 — 출고 가능으로 둠")

    # 폐기 위험: 출고 가능 로트를 만료일 순으로 일평균만큼 판다
    lot["판매가능수량"] = lot["수량"].astype(float)
    lot["폐기위험수량"] = 0.0
    대상 = lot[(lot["로트상태"] == 출고가능) & 기한있음].sort_values(["품목코드", "만료일", "로트번호"])
    for code, g in 대상.groupby("품목코드", sort=False):
        a, 누적 = float(평균.at[code, "일평균"]), 0.0
        for i, r in g.iterrows():
            일수 = (r["마지막출고가능일"] - T).days + 1          # 기준일과 마지막 출고 가능일 포함
            팔림 = min(r["수량"], max(0.0, a * 일수 - 누적))
            누적 += 팔림
            lot.at[i, "판매가능수량"] = 팔림
            lot.at[i, "폐기위험수량"] = r["수량"] - 팔림
    lot.loc[lot["로트상태"] != 출고가능, "판매가능수량"] = 0.0
    lot["폐기위험수량"] = lot["폐기위험수량"].round(1)
    lot["판매가능수량"] = lot["판매가능수량"].round(1)
    return lot


품절, 입고전품절, 발주해도품절 = "품절", "입고 전 품절", "발주해도 품절"


def 품절_계산(it, 평균, lot, po, T):
    """판매 중이고 일평균 > 0 인 품목만 본다."""
    df = pd.DataFrame(index=it.index)
    df["품목명"] = it["품목명"]
    df["공급사"] = it["공급사"]
    df["리드타임(일)"] = it["리드타임(일)"].astype(int)
    df["입수"] = it["입수(EA/박스)"]
    df["일평균"] = 평균["일평균"]
    df = df[(it["상태"] == "판매") & (df["일평균"] > 0)]
    가능 = lot[lot["로트상태"] == 출고가능].groupby("품목코드")["수량"].sum()
    df["출고가능재고"] = 가능.reindex(df.index).fillna(0)
    df["재고일수"] = df["출고가능재고"] / df["일평균"]
    df["품절예상일"] = T + pd.to_timedelta(df["재고일수"].apply(math.floor), unit="D")
    g = po.groupby("품목코드")
    df["입고예정수량"] = g["잔량_EA"].sum().reindex(df.index).astype(float).fillna(0)
    df["입고예정일"] = g["입고예정일"].min().reindex(df.index)
    df["입고지연"] = (df["입고예정일"] < T).map({True: "예정일 지남", False: ""})
    발주있음 = df["입고예정수량"] > 0
    df["경고"] = ""
    df.loc[~발주있음 & (df["재고일수"] < df["리드타임(일)"]), "경고"] = 발주해도품절
    df.loc[발주있음 & (df["품절예상일"] < df["입고예정일"]), "경고"] = 입고전품절
    df.loc[df["출고가능재고"] == 0, "경고"] = 품절
    df = df[df["경고"] != ""].copy()
    df["오늘발주시_도착일"] = T + pd.to_timedelta(df["리드타임(일)"], unit="D")
    df["_순"] = df["경고"].map({품절: 0, 입고전품절: 1, 발주해도품절: 2})
    df = df.sort_values(["_순", "품절예상일", "공급사"]).drop(columns="_순")
    df["일평균"] = df["일평균"].round(1)
    df["재고일수"] = df["재고일수"].round(1)
    return df.reset_index().rename(columns={"index": "품목코드"})


def 날짜(d):
    return f"{d.month}/{d.day}({'월화수목금토일'[d.dayofweek]})"


def 안내문_저장(sk, T):
    path = 출력폴더 / f"품절안내_{T:%Y-%m-%d}.md"
    n = sk["경고"].value_counts()
    L = [f"# 품절 예상 품목 안내 ({T:%Y-%m-%d} 기준)", "",
         "영업팀 안녕하세요, 물류팀입니다.",
         f"{T.month}월 {T.day}일 아침 재고 기준으로 품절이 예상되는 품목을 알려드립니다. "
         "고객사 주문을 받으실 때 참고 부탁드립니다.", "",
         f"- 지금 품절: {n.get(품절, 0)}개",
         f"- 발주한 물량이 들어오기 전에 품절 예상: {n.get(입고전품절, 0)}개",
         f"- 오늘 발주해도 들어오기 전에 품절 예상: {n.get(발주해도품절, 0)}개", ""]

    def 표(제목, 설명, rows, 헤더, 행):
        if rows.empty:
            return
        L.extend([f"## {제목} ({len(rows)}개)", "", 설명, "", "| " + " | ".join(헤더) + " |",
                  "|" + "---|" * len(헤더)])
        L.extend("| " + " | ".join(행(r)) + " |" for r in rows.itertuples())
        L.append("")

    def 입고(r):
        if pd.isna(r.입고예정일):
            return f"미정 (오늘 발주 시 {날짜(r.오늘발주시_도착일)} 이후)"
        s = f"{날짜(r.입고예정일)} 예정"
        return s + " — 예정일 지남, 확인 중" if r.입고예정일 < T else s

    표("지금 품절", "출고할 수 있는 재고가 없습니다.", sk[sk["경고"] == 품절],
       ["품목", "하루 평균 출고", "재입고"],
       lambda r: [f"{r.품목명} ({r.품목코드})", f"{r.일평균:g}개", 입고(r)])
    표("입고 전 품절 예상", "발주한 물량이 오기 전에 재고가 떨어질 것으로 보입니다.", sk[sk["경고"] == 입고전품절],
       ["품목", "품절 예상", "재입고"],
       lambda r: [f"{r.품목명} ({r.품목코드})", f"{날짜(r.품절예상일)}경", 입고(r)])
    표("오늘 발주해도 품절 예상", "오늘 발주해도 도착 전에 재고가 떨어질 것으로 보입니다.", sk[sk["경고"] == 발주해도품절],
       ["품목", "품절 예상", "재입고"],
       lambda r: [f"{r.품목명} ({r.품목코드})", f"{날짜(r.품절예상일)}경", 입고(r)])
    L.extend(["품절 예상일은 최근 4주 평균 출고량으로 계산한 날짜라 주문 상황에 따라 앞당겨질 수 있습니다. "
              "대량 주문이나 기획전이 잡혀 있으면 물류팀에 미리 알려 주세요.", "", "물류팀 드림"])
    path.write_text("\n".join(L) + "\n", encoding="utf-8")
    return path


# 안전재고 일수 — 재고기준.yaml 규칙.안전재고일수 (작업메모 4)
안전재고일수 = {"냉장": 3, "냉동": 7, "상온": 7}


def 발주_계산(it, 평균, lot, po, cfg):
    """판매 중이고 일평균 > 0 인 품목. 단종은 발주하지 않는다."""
    df = pd.DataFrame(index=it.index)
    for c in ("품목명", "공급사", "보관"):
        df[c] = it[c]
    df["일평균"] = 평균["일평균"]
    df = df[(it["상태"] == "판매") & (df["일평균"] > 0)].copy()
    없는보관 = set(df["보관"]) - set(안전재고일수)
    if 없는보관:
        sys.exit(f"[오류] 안전재고 일수를 모르는 보관 구분: {없는보관}")
    df["리드타임(일)"] = it["리드타임(일)"].astype(int)
    df["안전재고일수"] = df["보관"].map(안전재고일수)
    df["입수"] = it["입수(EA/박스)"].astype(int)
    df["최소발주(박스)"] = it["최소발주(박스)"].astype(int)
    가능 = lot[lot["로트상태"] == 출고가능].groupby("품목코드")["수량"].sum()
    df["출고가능재고"] = 가능.reindex(df.index).astype(float).fillna(0)
    df["입고예정"] = po.groupby("품목코드")["잔량_EA"].sum().reindex(df.index).astype(float).fillna(0)
    df["가용재고"] = df["출고가능재고"] + df["입고예정"]
    df["재주문점"] = df["일평균"] * (df["리드타임(일)"] + df["안전재고일수"])
    df["목표재고"] = df["일평균"] * (df["리드타임(일)"] + df["안전재고일수"] + cfg["발주주기"])
    df = df[df["가용재고"] < df["재주문점"]].copy()
    df["부족수량"] = df["목표재고"] - df["가용재고"]
    df["계산박스"] = [math.ceil(round(x, 9)) for x in df["부족수량"] / df["입수"]]
    df["추천박스"] = df[["계산박스", "최소발주(박스)"]].max(axis=1)
    df["추천수량(EA)"] = df["추천박스"] * df["입수"]
    for c in ("일평균", "재주문점", "목표재고", "부족수량"):
        df[c] = df[c].round(1)
    df = df.reset_index().rename(columns={"index": "품목코드"}).sort_values(["공급사", "품목코드"])
    합계 = (df.groupby("공급사", as_index=False)
              .agg(품목수=("품목코드", "count"), 추천박스=("추천박스", "sum"), **{"추천수량(EA)": ("추천수량(EA)", "sum")})
              .sort_values("추천박스", ascending=False))
    합계 = pd.concat([합계, pd.DataFrame([{"공급사": "합계", "품목수": 합계["품목수"].sum(),
                                          "추천박스": 합계["추천박스"].sum(), "추천수량(EA)": 합계["추천수량(EA)"].sum()}])],
                    ignore_index=True)
    return df, 합계


def 단종_계산(it, lot):
    d = lot[lot["상태(품목)"] == "단종"]
    if d.empty:
        return pd.DataFrame()
    g = d.groupby("품목코드")
    out = pd.DataFrame({
        "품목명": g["품목명"].first(),
        "로트수": g["로트번호"].count(),
        "재고(EA)": g["수량"].sum(),
        "출고가능(EA)": d[d["로트상태"] == 출고가능].groupby("품목코드")["수량"].sum(),
        "출고불가(EA)": d[d["로트상태"] != 출고가능].groupby("품목코드")["수량"].sum(),
        "가장빠른_마지막출고가능일": d[d["로트상태"] == 출고가능].groupby("품목코드")["마지막출고가능일"].min(),
    }).fillna({"출고가능(EA)": 0, "출고불가(EA)": 0})
    out["재고(박스)"] = (out["재고(EA)"] / out.index.map(it["입수(EA/박스)"]).astype(float)).round(1)
    out = out.reset_index().sort_values("재고(EA)", ascending=False)
    return out[["품목코드", "품목명", "로트수", "재고(EA)", "재고(박스)", "출고가능(EA)", "출고불가(EA)",
                "가장빠른_마지막출고가능일"]]


def 요약_만들기(lot, sk, rec, 합계, po, T, 무기준):
    지남 = lot[lot["로트상태"] != 출고가능]
    위험 = lot[lot["폐기위험수량"] > 0]
    위험품목 = 위험.groupby("품목명")["폐기위험수량"].sum().sort_values(ascending=False)
    n = sk["경고"].value_counts()
    지연 = int((po["입고예정일"] < T).sum())
    top = 합계[합계["공급사"] != "합계"].iloc[0] if len(rec) else None
    할일 = [
        (f"발주: {len(rec)}개 품목, {int(rec['추천박스'].sum()):,}박스를 {rec['공급사'].nunique()}개 공급사에 발주합니다"
         + (f" (가장 많은 곳은 {top['공급사']} {int(top['추천박스']):,}박스, {int(top['품목수'])}개 품목)." if top is not None else ".")),
        (f"품절: 지금 품절 {n.get(품절, 0)}개 · 입고 전 품절 {n.get(입고전품절, 0)}개 · 발주해도 품절 {n.get(발주해도품절, 0)}개 품목을 "
         f"영업팀에 알리고(품절안내_{T:%Y-%m-%d}.md), 입고예정일이 지난 발주 {지연}건은 구매팀에 입고 일정을 확인합니다."),
        (f"유통기한: 출고 기한이 지났거나 유통기한이 지난 로트 {len(지남)}개({지남['수량'].sum():,.0f} EA)를 출고 대상에서 빼고 처리 방법을 정하며, "
         f"기한 안에 다 팔지 못할 폐기 위험 {위험['폐기위험수량'].sum():,.0f} EA({len(위험)}개 로트)는 "
         f"{', '.join(위험품목.index[:2])} 등 큰 품목부터 소진 방안을 정합니다."),
    ]
    건수 = pd.DataFrame([
        ("발주", "발주 추천", f"{len(rec)}개 품목", f"{int(rec['추천박스'].sum()):,}박스"),
        ("품절", 품절, f"{n.get(품절, 0)}개 품목", ""),
        ("품절", 입고전품절, f"{n.get(입고전품절, 0)}개 품목", ""),
        ("품절", 발주해도품절, f"{n.get(발주해도품절, 0)}개 품목", ""),
        ("유통기한", 유통기한지남, f"{(lot['로트상태'] == 유통기한지남).sum()}개 로트",
         f"{lot.loc[lot['로트상태'] == 유통기한지남, '수량'].sum():,.0f} EA"),
        ("유통기한", 기한지남, f"{(lot['로트상태'] == 기한지남).sum()}개 로트",
         f"{lot.loc[lot['로트상태'] == 기한지남, '수량'].sum():,.0f} EA"),
        ("유통기한", "폐기 위험", f"{len(위험)}개 로트", f"{위험['폐기위험수량'].sum():,.1f} EA"),
        ("입력", "입고예정일 지난 발주", f"{지연}건", ""),
        ("입력", "기준 없음(품목 시트에 없는 코드)", f"{len(무기준)}개 품목",
         f"{무기준['재고(EA)'].sum():,.0f} EA" if len(무기준) else ""),
    ], columns=["구분", "경고", "건수", "수량"])
    return 할일, 건수


def 요약_시트(wb, T, 할일, 건수, 단종):
    from openpyxl.styles import Font
    ws = wb.create_sheet("요약", 0)
    굵게 = Font(bold=True)
    ws["A1"] = f"재고 점검 요약 — {T:%Y-%m-%d}({'월화수목금토일'[T.dayofweek]}) 기준"
    ws["A1"].font = Font(bold=True, size=14)
    r = 3
    ws.cell(r, 1, "이번 주에 할 일").font = 굵게
    for i, t in enumerate(할일, 1):
        ws.cell(r + i, 1, f"{i}. {t}")
    r += len(할일) + 2
    ws.cell(r, 1, "경고별 건수").font = 굵게
    r += 1
    for j, c in enumerate(건수.columns, 1):
        ws.cell(r, j, c).font = 굵게
    for row in 건수.itertuples(index=False):
        r += 1
        for j, v in enumerate(row, 1):
            ws.cell(r, j, v)
    r += 2
    ws.cell(r, 1, f"단종 품목 재고 ({len(단종)}개 품목, 발주하지 않음)").font = 굵게
    r += 1
    for j, c in enumerate(단종.columns, 1):
        ws.cell(r, j, c).font = 굵게
    for row in 단종.itertuples(index=False):
        r += 1
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, None if pd.isna(v) else v)
            if isinstance(v, (dt.datetime, pd.Timestamp)):
                c.number_format = "yyyy-mm-dd"
    for col, w in zip("ABCDEFGH", (14, 30, 14, 12, 12, 13, 13, 22)):
        ws.column_dimensions[col].width = w


품목시트_필요값 = ["품목명", "카테고리", "보관", "공급사", "리드타임(일)", "입수(EA/박스)", "최소발주(박스)", "유통기한(일)", "상태"]


def 기준없음_계산(it, st, po_모름, sb):
    """품목 시트에 없는 코드. 기준을 추측해서 채우지 않고, 받은 파일에 보이는 사실만 모은다."""
    st_모름 = st[~st["품목코드"].isin(it.index)]
    codes = sorted(set(st_모름["품목코드"]) | set(po_모름["품목코드"]))
    rows = []
    for c in codes:
        s1, p1, b1 = st_모름[st_모름["품목코드"] == c], po_모름[po_모름["품목코드"] == c], sb[sb["품목코드"] == c]
        rows.append({
            "품목코드": c,
            "나온 파일": " · ".join(n for n, d in (("재고현황", s1), ("발주잔량", p1), ("수불", b1)) if len(d)),
            "품목명(재고현황)": s1["품목명"].iloc[0] if len(s1) else "",
            "공급사(발주잔량)": p1["공급사"].iloc[0] if len(p1) else "",
            "재고(EA)": s1["가용수량"].sum(),
            "로트": ", ".join(sorted(set(s1["로트번호"]))),
            "가장빠른_만료일": s1["만료일"].min() if len(s1) else pd.NaT,
            "발주잔량(박스)": p1["잔량(박스)"].sum() if len(p1) else 0,
            "첫입고일(수불)": b1.loc[b1["구분"] == "입고", "일자"].min() if len(b1) else pd.NaT,
            "출고합(수불)": b1.loc[b1["구분"] == "출고", "수량"].sum() if len(b1) else 0,
            "품목 시트에 넣을 값": ", ".join(품목시트_필요값),
        })
    return pd.DataFrame(rows)


def 지난결과_찾기(T):
    후보 = []
    for p in 출력폴더.glob("*.xlsx") if 출력폴더.exists() else []:
        m = re.fullmatch(r"재고점검_(\d{4}-\d{2}-\d{2})\.xlsx", unicodedata.normalize("NFC", p.name))
        if m and pd.Timestamp(m.group(1)) < T:
            후보.append((pd.Timestamp(m.group(1)), p))
    return max(후보) if 후보 else (None, None)


def 비교_계산(T, sk, rec, 합계, lot):
    전일, 경로 = 지난결과_찾기(T)
    if 경로 is None:
        return None, pd.DataFrame()
    try:
        x = pd.read_excel(경로, sheet_name=None)
        전_sk, 전_유 = x["품절경고"], x["유통기한"]
        발 = x["발주추천"]
        끝 = 발.index[발.isna().all(axis=1)]
        전_rec = 발.loc[: 끝[0] - 1] if len(끝) else 발
        전_합 = pd.read_excel(경로, sheet_name="발주추천", skiprows=len(전_rec) + 3)
    except Exception as e:  # 지난 결과 형식이 다르면 비교를 건너뛴다
        경고(f"지난 결과({경로.name})를 읽지 못해 비교를 건너뜁니다: {e}")
        return 전일, pd.DataFrame()
    rows = []

    def 건수(항목, 전, 지금):
        rows.append({"항목": 항목, "지난": int(전), "이번": int(지금), "변화": int(지금 - 전), "내용": ""})

    지금_유 = lot[(lot["로트상태"] != 출고가능) | (lot["폐기위험수량"] > 0)]
    건수("발주 추천 품목", len(전_rec), len(rec))
    건수("발주 추천 박스", int(전_rec["추천박스"].sum()), int(rec["추천박스"].sum()))
    for k in (품절, 입고전품절, 발주해도품절):
        건수(k, int((전_sk["경고"] == k).sum()), int((sk["경고"] == k).sum()))
    for k in (유통기한지남, 기한지남):
        건수(f"{k} 로트", int((전_유["경고"] == k).sum()), int((lot["로트상태"] == k).sum()))
    rows.append({"항목": "폐기 위험 EA", "지난": round(float(전_유["폐기위험수량"].sum()), 1),
                 "이번": round(float(지금_유["폐기위험수량"].sum()), 1), "내용": ""})
    rows[-1]["변화"] = round(rows[-1]["이번"] - rows[-1]["지난"], 1)

    def 목록(항목, 전, 지금, 이름):
        새로, 빠짐 = sorted(set(지금) - set(전)), sorted(set(전) - set(지금))
        for 구분, codes in (("새로", 새로), ("빠짐", 빠짐)):
            if codes:
                rows.append({"항목": f"{항목} — {구분}", "지난": "", "이번": "", "변화": int(len(codes)),
                             "내용": ", ".join(f"{c} {이름.get(c, '')}".strip() for c in codes)})

    이름 = {**dict(zip(전_sk["품목코드"], 전_sk["품목명"])), **dict(zip(전_rec["품목코드"], 전_rec["품목명"])),
           **dict(zip(sk["품목코드"], sk["품목명"])), **dict(zip(rec["품목코드"], rec["품목명"]))}
    목록("발주 추천", 전_rec["품목코드"], rec["품목코드"], 이름)
    for k in (품절, 입고전품절, 발주해도품절):
        목록(k, 전_sk.loc[전_sk["경고"] == k, "품목코드"], sk.loc[sk["경고"] == k, "품목코드"], 이름)
    전_공 = dict(zip(전_합["공급사"], 전_합["추천박스"]))
    for 공, 박스 in zip(합계["공급사"], 합계["추천박스"]):
        if 공 != "합계" and 전_공.get(공, 0) != 박스:
            rows.append({"항목": f"공급사 박스 — {공}", "지난": int(전_공.get(공, 0)), "이번": int(박스),
                         "변화": int(박스) - int(전_공.get(공, 0)), "내용": ""})
    for 공 in set(전_공) - set(합계["공급사"]) - {"합계"}:
        rows.append({"항목": f"공급사 박스 — {공}", "지난": int(전_공[공]), "이번": 0, "변화": -int(전_공[공]), "내용": ""})
    return 전일, pd.DataFrame(rows, columns=["항목", "지난", "이번", "변화", "내용"], dtype=object)


# ── 출력 ────────────────────────────────────────────────────────
def 저장(lot, 평균, sk, rec, 합계, 할일, 건수, 단종, 무기준, 비교, 전일, T):
    출력폴더.mkdir(exist_ok=True)
    path = 출력폴더 / f"재고점검_{T:%Y-%m-%d}.xlsx"
    cols = ["품목코드", "품목명", "상태(품목)", "로트번호", "로트상태", "수량", "만료일", "남은일수",
            "유통기한(일)", "마지막출고가능일", "일평균", "판매가능수량", "폐기위험수량", "입수"]
    경고행 = lot[(lot["로트상태"] != 출고가능) | (lot["폐기위험수량"] > 0)].copy()
    경고행["경고"] =경고행["로트상태"].where(경고행["로트상태"] != 출고가능, "폐기 위험")
    경고행["_순"] = 경고행["경고"].map({유통기한지남: 0, 기한지남: 1, "폐기 위험": 2})
    경고행 = 경고행.sort_values(["_순", "남은일수", "품목코드"])
    경고행 = 경고행[["경고"] + cols]
    전체 = lot.sort_values(["품목코드", "만료일", "로트번호"])[cols]
    평균표 = 평균.reset_index().rename(columns={"index": "품목코드"})
    with pd.ExcelWriter(path, engine="openpyxl", datetime_format="yyyy-mm-dd") as w:
        rec_cols = ["품목코드", "품목명", "공급사", "보관", "일평균", "출고가능재고", "입고예정", "가용재고",
                    "리드타임(일)", "안전재고일수", "재주문점", "목표재고", "부족수량", "입수", "최소발주(박스)",
                    "계산박스", "추천박스", "추천수량(EA)"]
        rec[rec_cols].to_excel(w, sheet_name="발주추천", index=False)
        합계시작 = len(rec) + 3
        w.sheets["발주추천"].cell(합계시작, 1, "공급사별 합계")
        합계.to_excel(w, sheet_name="발주추천", index=False, startrow=합계시작)
        sk[["경고", "품목코드", "품목명", "공급사", "일평균", "출고가능재고", "재고일수", "품절예상일",
            "입고예정일", "입고지연", "입고예정수량", "리드타임(일)", "오늘발주시_도착일"]].to_excel(
            w, sheet_name="품절경고", index=False)
        경고행.to_excel(w, sheet_name="유통기한", index=False)
        if len(무기준):
            무기준.to_excel(w, sheet_name="기준없음", index=False)
        if len(비교):
            비교.to_excel(w, sheet_name=f"대비_{전일:%m%d}", index=False)
        전체.to_excel(w, sheet_name="로트", index=False)
        평균표.to_excel(w, sheet_name="일평균", index=False)
        for ws in w.book.worksheets:
            ws.freeze_panes = "A2"
            for col in ws.columns:
                width = max(len(str(c.value)) if c.value is not None else 0 for c in col[:200])
                ws.column_dimensions[col[0].column_letter].width = min(max(8, width * 1.6), 40)
            for row in ws.iter_rows(min_row=2):
                for c in row:
                    if isinstance(c.value, (dt.datetime, pd.Timestamp)):
                        c.number_format = "yyyy-mm-dd"
        요약_시트(w.book, T, 할일, 건수, 단종)
    return path


def main():
    if len(sys.argv) != 2:
        sys.exit("사용법: python 재고점검.py YYYY-MM-DD")
    try:
        T = pd.Timestamp(dt.date.fromisoformat(sys.argv[1]))
    except ValueError:
        sys.exit("[오류] 기준일은 YYYY-MM-DD 형식이어야 합니다")
    if T.dayofweek != 0:
        경고(f"{T:%Y-%m-%d}은 월요일이 아닙니다")
    cfg = 설정_읽기()
    it = 품목_읽기(cfg)
    sb = 수불_읽기(cfg, T)
    없는코드 = sorted(set(sb["품목코드"]) - set(it.index))
    if 없는코드:
        경고(f"수불에 품목 시트에 없는 코드 {len(없는코드)}개: {없는코드[:10]}")
    st = 재고_읽기(cfg, T)
    평균 = 일평균_계산(sb, it, T, cfg)
    lot = 로트_계산(st, it, 평균, T)
    po, po_모름 = 발주잔량_읽기(cfg, T, it)
    무기준 = 기준없음_계산(it, st, po_모름, sb)
    sk = 품절_계산(it, 평균, lot, po, T)
    rec, 합계 = 발주_계산(it, 평균, lot, po, cfg)
    단종 = 단종_계산(it, lot)
    할일, 건수 = 요약_만들기(lot, sk, rec, 합계, po, T, 무기준)
    전일, 비교 = 비교_계산(T, sk, rec, 합계, lot)
    path = 저장(lot, 평균, sk, rec, 합계, 할일, 건수, 단종, 무기준, 비교, 전일, T)
    md = 안내문_저장(sk, T)

    print(f"\n기준일 {T:%Y-%m-%d} — 로트 {len(lot)}개")
    for s in (출고가능, 기한지남, 유통기한지남):
        g = lot[lot["로트상태"] == s]
        print(f"  {s}: {len(g)}개 로트, {g['수량'].sum():,.0f} EA")
    위험 = lot[lot["폐기위험수량"] > 0]
    print(f"  폐기 위험: {len(위험)}개 로트, {위험['폐기위험수량'].sum():,.1f} EA")
    for k in (품절, 입고전품절, 발주해도품절):
        print(f"  {k}: {(sk['경고'] == k).sum()}개 품목")
    print(f"  발주 추천: {len(rec)}개 품목, {int(rec['추천박스'].sum()):,}박스")
    if len(무기준):
        print(f"\n기준 없음 {len(무기준)}개 품목 (점검에서 뺌, 시트 «기준없음»):")
        for r in 무기준.itertuples():
            print(f"  {r.품목코드} {r[3]} — {r[2]}, 재고 {r[5]:,.0f} EA, 발주잔량 {r[8]}박스")
    if 전일 is None:
        print("\n지난 결과 없음 — 비교 생략")
    elif len(비교):
        print(f"\n{전일:%Y-%m-%d} 대비 (시트 «대비_{전일:%m%d}»):")
        for r in 비교.itertuples():
            if r.내용 == "":
                print(f"  {r.항목}: {r.지난:,} → {r.이번:,} ({r.변화:+,})")
            else:
                항목들 = r.내용.split(", ")
                더 = f" 외 {len(항목들) - 8}개" if len(항목들) > 8 else ""
                print(f"  {r.항목} {r.변화}개: {', '.join(항목들[:8])}{더}")
    print(f"결과: {path.relative_to(ROOT)}, {md.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
