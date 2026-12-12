# 상담원장 정리 스크립트
#
# 결정 기록: d-005 상담원장-정리의-다섯-결정
#            (../my-wiki/decisions/d-005-상담원장-정리의-다섯-결정.md)
#   d-005-1  «종결» = «완료», «대기» = «보류» 로 합친다
#   d-005-2  처리시간 음수는 지우지 않고 값을 두고 맨 끝 _표시 칸에 이유를 적는다
#   d-005-3  만족도 6~10점은 지우지 않고 값을 두고 _표시 칸에 이유를 적는다
#            (평균 만족도를 낼 때 표시한 줄을 빼는 것은 계산할 때 하는 일이다)
#   d-005-4  칸 이름은 원본 그대로. 맨 끝에 _표시 칸만 하나 더한다
#   d-005-5  고객번호의 앞뒤 공백을 없앤다
# 위 다섯 밖의 처리는 원본 파일의 «작성기준» 시트에 적힌 것과, 앞서 정한 표기 통일이다.
#
# 원본(../messy/상담원장_2025.xlsx)은 읽기만 한다.
# 쓰는 곳: 정리본/상담원장_정리.csv · 정리본/지운줄.csv · 정리본/변경요약.md
#
# 실행: python 정리/정리_상담원장.py   (cleaner 폴더 어디서 불러도 된다)

from pathlib import Path
import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parent.parent          # cleaner/
SRC = ROOT.parent / "messy" / "상담원장_2025.xlsx"
OUT = ROOT / "정리본"
OUT.mkdir(exist_ok=True)

MARK = "_표시"
R_NEG = "처리시간이 음수 — 틀린 값이지만 진짜 값은 모름 (d-005-2)"
R_SAT = "만족도가 1~5 밖 — NPS를 잘못 넣은 것으로 보이나 확인 못함, 평균에서 뺌 (d-005-3)"

CHANNEL = {"전화": "전화", "유선": "전화", "전화상담": "전화", "TEL": "전화",
           "챗봇": "챗봇", "chatbot": "챗봇", "Chatbot": "챗봇", "챗 봇": "챗봇",
           "앱": "앱", "모바일앱": "앱", "app": "앱", "APP": "앱",
           "이메일": "이메일", "e-mail": "이메일", "E-mail": "이메일", "메일": "이메일"}
STATUS = {"완료": "완료", "처리완료": "완료", "종결": "완료",              # d-005-1
          "진행중": "진행중", "처리중": "진행중",
          "대기": "보류", "보류": "보류"}                                # d-005-1
YN = {"Y": "Y", "y": "Y", "예": "Y", "TRUE": "Y",
      "N": "N", "n": "N", "아니오": "N", "FALSE": "N"}

to_date = lambda s: pd.to_datetime(
    s.astype("string").str.strip().str.replace(r"[./]", "-", regex=True), errors="coerce")

# ── 읽기 (원본은 읽기만) ────────────────────────────────────────
raw = pd.read_excel(SRC, sheet_name="원장")
cols = list(raw.columns)
df = raw.copy()
df["_행"] = range(len(df))
df["_수정"] = to_date(df["최종수정일"])
S = {"원본 줄": len(df)}

# ── 지울 줄 ────────────────────────────────────────────────────
reason = pd.Series("", index=df.index, dtype=object)

# 작성기준: 상담원ID AG999 는 시스템 점검용 테스트 접수
test = df["상담원ID"] == "AG999"
reason[test] = "테스트 접수 (상담원ID AG999)"

# 작성기준: 같은 접수번호는 최종수정일이 늦은 줄이 최신 · 12월 초 일부는 두 번 추출
rest = df[~test].sort_values(["접수번호", "_수정", "_행"], kind="stable")
keep_idx = rest.drop_duplicates("접수번호", keep="last").index
drop_idx = rest.index.difference(keep_idx)
keep_of = {df.at[i, "접수번호"]: i for i in keep_idx}


def same_row(a, b):
    def key(i):
        r = df.loc[i, cols].astype("string").fillna("").str.strip().copy()
        for c in ["접수일", "가입일", "최종수정일"]:
            v = df.at[i, c]
            r[c] = "" if pd.isna(v) else to_date(pd.Series([v])).iloc[0].strftime("%Y-%m-%d")
        return tuple(r.values)
    return key(a) == key(b)


for i in drop_idx:
    k = keep_of[df.at[i, "접수번호"]]
    if same_row(i, k):
        reason[i] = "중복 추출 (같은 접수번호 · 내용이 같은 줄이 이미 있음)"
    elif df.at[i, "_수정"] < df.at[k, "_수정"]:
        reason[i] = "상태 변경 전 줄 (같은 접수번호에 최종수정일이 더 늦은 줄이 있음)"
    else:
        reason[i] = "기타 중복 (같은 접수번호 · 내용이 다르고 최종수정일이 같음)"

removed = df[reason != ""][cols].copy()
removed["지운 이유"] = reason[reason != ""]
removed.to_csv(OUT / "지운줄.csv", index=False, encoding="utf-8-sig")
S["지운 줄"] = reason[reason != ""].value_counts().to_dict()

k = df.loc[keep_idx].copy()
k = k.sort_values(["접수일", "접수시각", "접수번호"], kind="stable")   # 정리 전 값 기준으로 정렬 (이전 결과와 같은 순서)
before = k.copy()                                                      # 바뀐 줄 수를 세기 위한 정리 전 모습

# ── 값 고치기 ──────────────────────────────────────────────────
d_접수 = to_date(k["접수일"])                  # 7월 경계 판단용 (정리 전 날짜)
for c in ["접수일", "가입일", "최종수정일"]:
    k[c] = to_date(k[c]).dt.strftime("%Y-%m-%d")

k["접수채널"] = k["접수채널"].str.strip().map(CHANNEL)
assert k["접수채널"].notna().all()
k["상담원팀"] = k["상담원팀"].str.replace(" ", "", regex=False)
k["지역"] = k["지역"].replace({"경기도": "경기", "서울시": "서울", "서울특별시": "서울"})
k["월정액"] = pd.to_numeric(k["월정액"].astype(str).str.replace(r"[,원 ]", "", regex=True))
k["처리상태"] = k["처리상태"].str.strip().map(STATUS)
assert k["처리상태"].notna().all()
k["재문의"] = k["재문의"].map(YN)                    # 빈칸은 빈칸 그대로 (2025-03-01 이전은 기록 없음)
k["고객번호"] = k["고객번호"].str.strip()            # d-005-5


def sat(v):                                          # 작성기준: 1~5점, 0 · «-» · «미응답» 은 응답 없음
    if pd.isna(v):
        return np.nan
    s = str(v).strip().replace("점", "")
    try:
        x = float(s)
    except ValueError:
        return np.nan
    return np.nan if x == 0 else x                   # 6~10 은 지우지 않고 남긴다 (d-005-3)


k["만족도"] = before["만족도"].map(sat)

# 작성기준: 2025-07-01 전화 시스템 교체 뒤로 전화 채널은 초 단위 → 분으로
t = before["상담시간"].astype(float)
sent = t == 9999                                     # 9999 는 빈칸 (앞서 정한 처리)
sec = (k["접수채널"] == "전화") & (d_접수 >= "2025-07-01")
t = pd.Series(np.where(sec, t / 60, t), index=k.index)
t[sent] = np.nan
k["상담시간"] = t.round(2)

# d-005-2 · d-005-3: 지우지 않고 _표시 칸에 이유를 적는다
neg = pd.to_numeric(k["처리시간"]) < 0
bad = k["만족도"] > 5
mark = pd.Series("", index=k.index, dtype=object)
mark[neg] = R_NEG
mark[bad] = R_SAT
mark[neg & bad] = R_NEG + " / " + R_SAT
k[MARK] = mark

out = k[cols + [MARK]]                               # d-005-4: 원본 칸 이름 그대로 + 맨 끝 _표시
assert list(out.columns[:-1]) == cols
out.to_csv(OUT / "상담원장_정리.csv", index=False, encoding="utf-8-sig")

# ── 변경요약 (센 값) ───────────────────────────────────────────
b = before
diff = lambda c: int((b[c].astype(str) != k[c].astype(str)).sum())
st_b = b["처리상태"].astype(str)
n_sec = int((sec & ~sent).sum())
ex = k.loc[sec & ~sent].head(3)
ex_rows = [(r["접수번호"], r["접수일"], int(b.at[i, "상담시간"]), r["상담시간"]) for i, r in ex.iterrows()]
nz = reason[reason != ""].value_counts()
mk = out[out[MARK] != ""]

L = []
L.append("# 상담원장 정리 — 변경 요약\n")
L.append("원본: `../messy/상담원장_2025.xlsx` (읽기만 함) · 스크립트: `정리/정리_상담원장.py` · 결정 기록: d-005\n")
L.append("## 줄 수\n")
L.append("| 단계 | 줄 수 |\n|---|---|")
L.append(f"| 원본 | {len(df):,} |")
for name, n in nz.items():
    L.append(f"| − {name} | {n:,} |")
L.append(f"| **정리본** | **{len(out):,}** |\n")
L.append(f"지운 줄은 `정리본/지운줄.csv` ({int(nz.sum()):,}줄, 맨 끝 칸이 지운 이유).\n")
L.append("## 상담시간 칸 — 초에서 분으로\n")
L.append("작성기준: 2025-07-01 전화 시스템 교체 뒤로 전화 채널은 초 단위로 기록됨.\n")
L.append(f"- **2025-07-01 이후 접수된 전화 줄 {n_sec:,}줄**은 원본 값이 초였다. 60으로 나눠 **분으로 바꿨다** (소수 둘째 자리까지).")
L.append("- 그 밖의 줄은 원래 분 단위라 그대로 두었다.")
L.append("- 전화로 본 채널 이름: 전화 · 유선 · 전화상담 · TEL")
L.append("- 예: " + " · ".join(f"{a} ({d}) {int(o)}초 → {m}분" for a, d, o, m in ex_rows))
L.append(f"- 상담시간 9999(빈칸 처리): {int(sent.sum()):,}줄\n")
L.append("## 바꾼 값\n")
L.append("| 칸 | 무엇을 | 바꾼 줄 | 근거 |\n|---|---|---|---|")
L.append(f"| 처리상태 | «종결» → 완료 | {int((st_b.str.strip() == '종결').sum()):,} | d-005-1 |")
L.append(f"| 처리상태 | «대기» → 보류 | {int((st_b.str.strip() == '대기').sum()):,} | d-005-1 |")
L.append(f"| 처리상태 | «처리완료» → 완료 · «처리중» → 진행중 | {int((st_b.str.strip() == '처리완료').sum()):,} · {int((st_b.str.strip() == '처리중').sum()):,} | 앞서 정한 표기 통일 |")
L.append(f"| 고객번호 | 앞뒤 공백 제거 | {diff('고객번호'):,} | d-005-5 |")
L.append(f"| 만족도 | 0 · «-» · «미응답» → 빈칸 | {int(b['만족도'].isin([0, '-', '미응답']).sum()):,} | 작성기준 |")
L.append(f"| 만족도 | «5점» 같은 표기 → 숫자 | {int(b['만족도'].astype(str).str.contains('점').sum()):,} | 앞서 정한 표기 통일 |")
L.append(f"| 접수채널 | 전화·챗봇·앱·이메일 넷으로 통일 | {diff('접수채널'):,} | 앞서 정한 표기 통일 |")
L.append(f"| 상담원팀 · 지역 | 공백 제거 · 서울시→서울 등 | {diff('상담원팀'):,} · {diff('지역'):,} | 앞서 정한 표기 통일 |")
L.append(f"| 월정액 | «33,000원» → 33000 | {int(b['월정액'].astype(str).str.contains('원').sum()):,} | 앞서 정한 표기 통일 |")
L.append(f"| 재문의 | Y · y · 예 · TRUE → Y, N · n · 아니오 · FALSE → N | {int(b['재문의'].isin(['y', '예', 'TRUE', 'n', '아니오', 'FALSE']).sum()):,} | 앞서 정한 표기 통일 |")
L.append(f"| 접수일 · 가입일 · 최종수정일 | 날짜 표기를 YYYY-MM-DD로 | 접수일 {int((~b['접수일'].astype(str).str.fullmatch(r'\d{4}-\d\d-\d\d')).sum()):,} | 앞서 정한 표기 통일 |")
L.append(f"| 상담시간 | 7월 이후 전화 초 → 분 | {n_sec:,} | 작성기준 |\n")
L.append("## 지우지 않고 표시만 한 것 (`_표시` 칸)\n")
L.append(f"`_표시`는 원본에 없던 칸으로 맨 끝에 하나 더했다. 원본 {len(cols)}칸의 이름은 그대로다 (d-005-4). 채워진 줄: **{len(mk):,}줄**.\n")
L.append("| 무엇 | 줄 수 | 근거 |\n|---|---|---|")
L.append(f"| 처리시간 음수 — 값 그대로 | {int(neg.sum()):,} | d-005-2 |")
L.append(f"| 만족도 6~10점 — 값 그대로 | {int(bad.sum()):,} | d-005-3 |\n")
L.append("| 접수번호 | 원래 값 | `_표시` |\n|---|---|---|")
for i, r in mk.iterrows():
    v = f"처리시간 {r['처리시간']}" if neg[i] and not bad[i] else (f"만족도 {r['만족도']:g}" if bad[i] and not neg[i] else f"처리시간 {r['처리시간']} · 만족도 {r['만족도']:g}")
    L.append(f"| {r['접수번호']} | {v} | {r[MARK]} |")
(OUT / "변경요약.md").write_text("\n".join(L) + "\n", encoding="utf-8")

print(f"원본 {len(df):,}줄 → 지운 {int(nz.sum()):,}줄 → 정리본 {len(out):,}줄 · _표시 {len(mk):,}줄")
