"""回帰テスト。dist/ の4ファイルに仮のデータを入れて再計算し、数式とは別の計算と比べる。
使い方: python build.py && python tests/regression.py [フォルダー]   （省略時は dist、LibreOfficeが必要）"""
import datetime as d, glob, os, random, re, shutil, subprocess, sys, tempfile, warnings, zipfile
import openpyxl
warnings.filterwarnings("ignore")
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
JA, JAS, EN, ENS = [os.path.join(ROOT, sys.argv[1] if len(sys.argv) > 1 else "dist", f) for f in ("グループ業務管理表.xlsx", "グループ業務管理表_サンプル入り.xlsx", "Group_Task_Tracker.xlsx", "Group_Task_Tracker_Sample.xlsx")]
D, TD = d.date, d.timedelta
BASE = D(2026, 12, 29)
TMP = tempfile.mkdtemp()
RES = []


def check(no, name, ok, info=""):
    RES.append(ok); print(("OK " if ok else "NG ") + f"{no} {name}" + (f"  → {info}" if info and not ok else ""))


def calc(wb, name):
    src = os.path.join(TMP, name + ".xlsx"); wb.save(src); out = os.path.join(TMP, "o"); os.makedirs(out, exist_ok=True)
    subprocess.run(["soffice", f"-env:UserInstallation=file://{TMP}/lo", "--headless", "--convert-to", "xlsx", "--outdir", out, src], capture_output=True, timeout=600)
    return openpyxl.load_workbook(os.path.join(out, name + ".xlsx"), data_only=True)


def day(v): return v.date() if isinstance(v, d.datetime) else v
def same(a, b):
    a = "" if a is None else a; b = "" if b is None else b
    return abs(a - b) < 1e-6 if isinstance(a, (int, float)) and isinstance(b, (int, float)) else a == b
def mon(x, k): n = x.year * 12 + x.month - 1 + k; return D(n // 12, n % 12 + 1, 1)
def sheets(wb):
    k = "会議 台帳 議事 ガント 担当者 種別 偏り KPI 推移 原因 月報 設定 使い方".split()
    if len(wb.worksheets) <= 12: k.remove("偏り")   # v1.8.0以前
    if len(wb.worksheets) == 11: k.remove("議事")   # v1.6.0以前
    return dict(zip(k, wb.worksheets))


# ---- 仮のデータ（300件）
R = random.Random(20261229)
MEM = ["メンバーA", "メンバーB", "メンバーC", "メンバーD"]
CAT = ["開発・設計", "評価・試験", "調査・解析", "資料作成", "会議・調整", "その他"]
CAU = ["依頼内容・要件の不足", "仕様・優先度の変更", "見積りの甘さ", "他業務の割り込み", "他部署・情報待ち", "確認不足・ミス", "その他"]
SIZE = {"SSS": .25, "SS": .5, "S": 1, "M": 2, "L": 5, "LL": 10, None: 2}
HOL = [D(2026, 12, 30), D(2026, 12, 31), D(2027, 1, 1), D(2027, 1, 11)]
CAP = {"メンバーB": 2, "メンバーD": 4.5}
rows = []
for i in range(300):
    h = BASE - TD(R.randrange(0, 330)); due = h + TD(R.randrange(2, 50)); adj = due + TD(R.randrange(1, 25)) if R.random() < .3 else None
    fin = h + TD(R.randrange(0, 70)); x = R.random()
    st = "Cancelled" if x < .06 else "Completed" if fin <= BASE and x < .9 else R.choice(["In Progress", "In Progress", None])
    done = st == "Completed"
    rows.append(dict(B="依頼者A", C=R.choice(MEM), D=f"業務{i}", E=R.choice(CAT), F=R.choice(["高", "中", "低", None]), G=R.choice(list(SIZE)), H=h, I=due, J=adj,
        K=R.choice(["Completed", "In Progress", None]) if done else st, L=fin if done else None, M=R.choice(["OK", "OK", "差戻し"]) if done else None,
        N=R.choice(["次の一手" * 3, "長い説明。" * 25, "1. 確認\n2. 共有", None]) if st else None, O=BASE + TD(R.randrange(-5, 15)) if R.random() < .5 else None, P=R.choice(CAU) if R.random() < .5 else None))
R3 = random.Random(3)   # 原因2・原因3（同じ原因の重複は入れない）
for x in rows:
    k = R3.sample([c for c in CAU if c != x["P"]], 2); x["Q"], x["R"] = (k[0] if R3.random() < .5 else None, k[1] if R3.random() < .3 else None) if x["P"] else (None, None)
CS = lambda x: [x[k] for k in "PQR" if x.get(k)]
for i, x in enumerate(rows):
    x["no"] = f"T-{i+1:04d}"; x["st"] = "Completed" if x["L"] and x["K"] != "Cancelled" else x["K"] or "Not Started"
    x["due"] = x["J"] or x["I"]; x["open"] = x["st"] in ("Not Started", "In Progress"); x["left"] = (x["due"] - BASE).days if x["open"] else None
    ox = lambda lim: "" if x["st"] == "Cancelled" else ("○" if x["L"] <= lim else "×") if x["L"] else "×" if lim < BASE else ""
    x["U"], x["V"] = ox(x["due"]), ox(x["I"]); x["W"] = {"OK": "○", "差戻し": "×", None: ""}[x["M"]] if x["L"] and x["st"] != "Cancelled" else ""
    a = ""
    if x["st"] == "Completed": a = "原因未入力" if not x["P"] and "×" in (x["U"], x["V"], x["W"]) else ""
    elif x["open"]:
        n = x["left"]
        a = "期限超過" if n < 0 else "本日期限" if n == 0 else "期限間近" if n <= 3 else "次アクション遅れ" if x["O"] and x["O"] < BASE else "着手遅れ" if x["st"] == "Not Started" and n <= 7 else "次アクション未設定" if x["st"] == "In Progress" and not x["N"] else ""
    x["T"] = a
LIVE = [x for x in rows if x["st"] != "Cancelled"]


def fill(path, data=rows):
    w = openpyxl.load_workbook(path); s = sheets(w); t, c = s["台帳"], s["設定"]; c["K25"] = BASE
    for i, x in enumerate(data):
        for k in "BCDEFGHIJKLMNOPQR": t[f"{k}{5+i}"] = x.get(k)
    for i, h in enumerate(HOL): c[f"N{5+i}"] = h
    for m, v in CAP.items(): c[f"D{6+MEM.index(m)}"] = v
    return w, s


def wd(a, b): return sum((a + TD(k)).weekday() < 5 and a + TD(k) not in HOL for k in range((b - a).days + 1)) if b >= a else 0


print("== A 計算 ==")
w, s = fill(JA); s["会議"]["C2"] = "全員"
s["種別"]["B2"], s["種別"]["D2"] = D(2026, 4, 1), D(2027, 3, 1)
W = calc(w, "main"); s = sheets(W); t = s["台帳"]
g = lambda c, i: t[f"{c}{5+i}"].value
for no, nm, col, key in (("A1", "ステータスの自動判定（完了日→Completed）", "AA", "st"), ("A2", "有効期限（調整後→当初）", "T", "due"), ("A3", "残日数", "U", "left"), ("A4", "アラートと優先順", "V", "T"), ("A5", "OTDの○×", "W", "U"), ("A6", "FCAの○×", "X", "V"), ("A7", "FTRの○×", "Y", "W")):
    bad = [x["no"] for i, x in enumerate(rows) if not same(day(g(col, i)), x[key])]; check(no, nm, not bad, bad[:5])
print("   出たアラート:", sorted({x["T"] for x in rows if x["T"]}))

# 入力不備のアラート
base = dict(B="依頼者A", C="メンバーA", D="x", E="その他", H=D(2026, 12, 1), I=D(2027, 2, 1), K="In Progress", N="a")
bads = [("業務内容未入力", dict(D=None)), ("担当者未入力", dict(C=None)), ("期日未入力", dict(I=None)), ("依頼日未入力", dict(H=None)), ("完了日未入力", dict(K="Completed")), ("完了日が未来", dict(L=D(2027, 1, 20))),
        ("初回確認未入力", dict(L=D(2026, 12, 20))), ("原因未入力", dict(L=D(2026, 12, 20), M="差戻し")), ("原因未入力", dict(Q=CAU[1])), ("原因の重複", dict(P=CAU[1], Q=CAU[1])), ("原因の重複", dict(P=CAU[1], R=CAU[1])), ("原因の重複", dict(P=CAU[0], Q=CAU[1], R=CAU[1])), ("", dict(P=CAU[0], Q=CAU[1], R=CAU[2])), ("", dict(P=CAU[1], Q=CAU[1], K="Cancelled")), ("一覧にない値", dict(C="不明な人")), ("一覧にない値", dict(E="不明な種別")), ("一覧にない値", dict(F="最高")), ("", dict(K="Cancelled")), ("期限超過", dict(I=D(2026, 12, 28))), ("本日期限", dict(I=BASE)), ("期限間近", dict(I=D(2027, 1, 1))), ("次アクション遅れ", dict(O=D(2026, 12, 28))), ("着手遅れ", dict(K=None, I=D(2027, 1, 5))), ("次アクション未設定", dict(N=None)), ("", {})]
w, s2 = fill(JA, [dict(base, **b) for _, b in bads]); s2["原因"]["B2"] = "全期間"; B = sheets(calc(w, "bad"))
got = [B["台帳"][f"V{5+i}"].value or "" for i in range(len(bads))]; CB = B["原因"]; check("A32a", "同じ原因を重ねて選んでも1回と数える", {CB[f"B{r}"].value: CB[f"C{r}"].value for r in range(9, 12)} == {CAU[1]: 5, CAU[0]: 2, CAU[2]: 1} and CB["C8"].value == 8, [(CB[f"B{r}"].value, CB[f"C{r}"].value) for r in range(8, 16)])
check("A8", "アラート全16種類を1件ずつ", got == [a for a, _ in bads], [(a, b) for (a, _), b in zip(bads, got) if a != b])


def meeting(sh, who, no):
    P = {"高": 0, "低": .2}; q = [(x["due"].toordinal() + P.get(x["F"], .1) + i / 1e5, x) for i, x in enumerate(rows) if (x["open"] or x["T"]) and x["st"] != "Cancelled" and who in ("全員", x["C"])]
    exp = [x for _, x in sorted(q, key=lambda z: z[0])]; sel = [x for x in LIVE if who in ("全員", x["C"])]; op = [x for x in sel if x["open"]]
    got = {}; cur = None
    for r in range(8, 128):
        if sh[f"B{r}"].value: cur = sh[f"B{r}"].value; got[cur] = ["", ""]
        if cur and sh[f"O{r}"].value not in (None, ""): got[cur][0] += str(sh[f"C{r}"].value or ""); got[cur][1] += str(sh[f"J{r}"].value or "")
    k = list(got)
    if who == "全員": print("   未完了", len(exp), "件のうち", len(k), "件を表示")
    check(no + "a", f"会議ビューの並び順と絞り込み（{who}）", k == [x["no"] for x in exp[:len(k)]] and len(k) > 5, (k[:5], [x["no"] for x in exp[:5]]))
    by = {x["no"]: x for x in rows}; bad = [a for a in k[:-1] if got[a][1] != (by[a]["N"] or "").replace("\n", "") or got[a][0] != by[a]["D"]]
    check(no + "b", f"長い次アクションの全文表示（{who}）", not bad, bad[:3])
    m = re.search(r"(\d+)件あります", str(sh["A6"].value)); hid = int(m[1]) if m else 0
    check(no + "c", f"表示しきれない件数の案内（{who}）", hid in (len(exp) - len(k), len(exp) - len(k) + 1), (hid, len(exp), len(k)))
    ex = [len(op), sum(x["left"] < 0 for x in op), sum(0 <= x["left"] <= 3 for x in op), sum(x["F"] == "高" for x in op), sum(x["T"].endswith("未入力") for x in sel)]
    check(no + "d", f"会議ビューの上の件数（{who}）", [sh[c + "5"].value for c in "ADEGI"] == ex, ([sh[c + "5"].value for c in "ADEGI"], ex))


meeting(s["会議"], "全員", "A9")
w, s2 = fill(JA); s2["会議"]["C2"] = "メンバーB"; meeting(sheets(calc(w, "mb"))["会議"], "メンバーB", "A10")

# 担当者別
z = s["担当者"]; ms = BASE - TD(BASE.weekday()); ok = okl = True; info = []
for i, m in enumerate(MEM):
    q = [x for x in LIVE if x["C"] == m]; op = [x for x in q if x["open"]]
    ex = [len(op), sum(x["st"] == "Not Started" for x in op), sum(x["st"] == "In Progress" for x in op), sum(x["F"] == "高" for x in op), sum(x["left"] < 0 for x in op), sum(0 <= x["left"] <= 7 for x in op), sum(x["T"].endswith("未入力") for x in q)]
    gt = [z[f"{c}{5+i}"].value for c in "BCDEFGH"]; ok &= gt == ex; info += [(m, gt, ex)] if gt != ex else []
    cap = CAP.get(m, 3); rem = 0; wk = [0] * 4
    for x in op:
        v = SIZE[x["G"]] * (.5 if x["st"] == "In Progress" else 1); rem += v; tot = wd(BASE, x["due"])
        for k in range(4):
            st = BASE if k == 0 else ms + TD(7 * k)
            wk[k] += (v if k == 0 else 0) if tot <= 0 else v * wd(st, min(x["due"], ms + TD(7 * k + 6))) / tot
    for k in range(4):
        st = BASE if k == 0 else ms + TD(7 * k); e = wk[k] / (cap * max(1, wd(st, ms + TD(7 * k + 4))) / 5); a = z[f"{'LMNO'[k]}{5+i}"].value
        if not same(a, e): okl = False; info.append((m, k, a, e))
    okl &= same(z[f"P{5+i}"].value, rem)
check("A11", "担当者別の件数", ok, info); check("A12", "負荷率（4週間・休日・使える日数）と残り作業", okl, info[:4])

# KPI
def kpi(q, S, E):
    r = []
    for key, f in (("U", lambda x: x["due"]), ("V", lambda x: x["I"]), ("W", lambda x: x["L"])):
        v = [x[key] for x in q if f(x) and S <= f(x) < E and x[key]]; r += [len(v), v.count("○"), v.count("○") / len(v) if v else "-"]
    return r
z = s["KPI"]; bad = []
for i in range(8, 44):
    m = day(z[f"A{i}"].value)
    if m:
        e = kpi(LIVE, m, mon(m, 1)); a = [z[f"{c}{i}"].value for c in "BCDEFGHIJ"]
        if not all(map(same, a, e)): bad.append((m, a, e))
check("A13", "月次KPI（OTD / FCA / FTR、24か月）", not bad, bad[:1])

z = s["種別"]; S0, E0 = D(2026, 4, 1), D(2027, 4, 1); bad = []
for i, c in enumerate(CAT):
    q = [x for x in LIVE if x["E"] == c]; p = [x for x in q if S0 <= x["due"] < E0]; e = [len(p)] + [sum(x["st"] == y for x in p) for y in ("Completed", "In Progress", "Not Started")] + [sum(x["st"] == "Completed" for x in p) / len(p), sum(x["open"] and x["left"] < 0 for x in p)] + kpi(q, S0, E0)[2::3]
    a = [z[f"{k}{6+i}"].value for k in "BCDEFGHIJ"]
    if not all(map(same, a, e)): bad.append((c, a, e))
check("A14", "業務種別別の進捗とKPI", not bad, bad[:1])

def cover(z, S):
    q = [x for x in LIVE if x["H"] >= S]; bad = []; one = []
    for i, c in enumerate(CAT):
        n = [sum(x["E"] == c and x["C"] == m for x in q) for m in MEM]; t = sum(n); top = MEM[n.index(max(n))] + (" ほか" if n.count(max(n)) > 1 else "") if t else "-"
        ju = "-" if not t else "件数が少ない" if t < 3 else "1人だけ" if sum(v > 0 for v in n) == 1 else "偏り" if max(n) / t >= .7 else "分散"; one += [f"{c}（{top}）"] if ju == "1人だけ" else []
        a = [z[f"{k}{13+i}"].value for k in "BCDEFGHIJ"]; e = [t, sum(v > 0 for v in n), top, max(n) / t if t else "-", ju] + n
        if not all(map(same, a, e)): bad.append((c, a, e))
    if z["A4"].value != ("1人だけの業務種別：" + "、".join(one) if one else "1人だけで担当している業務種別はありません。"): bad.append(z["A4"].value)
    if [z[f"{k}12"].value for k in "GHIJ"] != [len({x["E"] for x in q if x["C"] == m}) for m in MEM]: bad.append("種別の数")
    return bad, {z[f"F{r}"].value for r in range(13, 19)}
b, _ = cover(s["偏り"], mon(BASE, -5)); check("A26", "担当の偏り（直近6か月）", not b, b[:1])
sv = [(x["C"], x["E"]) for x in rows]; k01 = rows[0]["K"], rows[1]["K"]
for i, x in enumerate(rows):   # 5つの判定がすべて出るように担当を偏らせる
    x["E"] = CAT[i % 4] if i > 1 else CAT[4]; x["C"] = {CAT[0]: "メンバーC", CAT[1]: "メンバーB" if i % 16 == 1 else "メンバーA"}.get(x["E"], x["C"])
for x in rows: x["H"], x["_h"] = BASE - TD(3), x["H"]
rows[0]["K"] = rows[1]["K"] = None; w, s2 = fill(JA); s2["偏り"]["B2"] = "全期間"; z = sheets(calc(w, "cv"))["偏り"]; LV = LIVE; b, ju = cover(z, D(1900, 1, 1))
check("A27", "担当の偏りの判定5種類（全期間）", not b and ju == {"-", "件数が少ない", "1人だけ", "偏り", "分散"}, (b[:1], ju))
for x, (c, e) in zip(rows, sv): x["C"], x["E"], x["H"] = c, e, x.pop("_h")
rows[0]["K"], rows[1]["K"] = k01

def trend(z, unit):
    bad = []
    for i in range(5, 17):
        b = 16 - i; S = ms - TD(7 * b) if unit == "週次" else mon(BASE, -b); E = min(BASE, S + TD(6) if unit == "週次" else mon(S, 1) - TD(1))
        op = [x for x in LIVE if x["H"] <= E and not (x["L"] and x["L"] <= E)]; dn = [x for x in LIVE if x["L"] and S <= x["L"] <= E]
        e = [len(op), sum(x["due"] < E for x in op), sum(S <= x["H"] <= E for x in LIVE), len(dn), sum((x["L"] - x["H"]).days for x in dn) / len(dn) if dn else "-"]
        a = [z[f"{c}{i}"].value for c in "BCDEF"]
        if not all(map(same, a, e)): bad.append((S, a, e))
    return bad
b = trend(s["推移"], "月次"); check("A15", "推移グラフ（月次）", not b, b[:1])
w, s2 = fill(JA); s2["推移"]["B2"] = "週次"; s2["原因"]["B2"] = "全期間"; s2["月報"]["K1"] = D(2026, 11, 1); s3 = sheets(calc(w, "wk")); b = trend(s3["推移"], "週次"); check("A16", "推移グラフ（週次）", not b, b[:1])

def cause(z, S, E, one=False):
    w = [x for x in LIVE if x["P"] and S <= x["due"] < E]; q = [c for x in w for c in (CS(x)[:1] if one else CS(x))]; n = [(q.count(c), -i, c) for i, c in enumerate(CAU[:-1])]; rk = sorted(n, reverse=True); e = [(c, a) for a, _, c in rk] + [("その他", len(q) - sum(a for a, _, _ in rk))]
    a = [(z[f"B{r}"].value, z[f"C{r}"].value) for r in range(9, 16)]; cum = 0; f = []
    for _, k in e[:-1]: f.append(k > 0 and round(cum / len(q), 6) < .8); cum += k
    return a == e and z["C8"].value == len(q) and z["D8"].value == f"対象の業務：{len(w)}件" and [z[f"F{r}"].value == "○" for r in range(9, 15)] == f and z["B16"].value in (None, "") and same(z["AD15"].value, 1) and [z[f"AE{r}"].value for r in range(9, 16)] == [c for c, _ in e], (a, e)
o, i_ = cause(s["原因"], mon(BASE, -5), mon(BASE, 1)); check("A17", "原因分析（直近6か月、順位・累積・重点）", o, i_)
o, i_ = cause(s3["原因"], D(1900, 1, 1), D(2999, 1, 1)); check("A18", "原因分析（全期間）", o, i_)
w, s2 = fill(JA); s2["原因"]["B2"] = "全期間"; s2["原因"]["J2"] = "主な原因だけ"; s2["月報"]["K1"] = D(2026, 11, 1); s4 = sheets(calc(w, "one")); o, i_ = cause(s4["原因"], D(1900, 1, 1), D(2999, 1, 1), True); check("A32b", "原因分析（主な原因だけ）", o, i_)
k = [c for x in LIVE if D(2026, 11, 1) <= x["due"] < D(2026, 12, 1) for c in CS(x)]; e = [(CAU[i], -n) for n, i in sorted((-k.count(c), i) for i, c in enumerate(CAU)) if n][:5]; q = s4["月報"]; a = [(q[f"B{r}"].value, q[f"F{r}"].value) for r in range(35, 40) if q[f"B{r}"].value]; check("A32c", "月次報告の原因（上位5件、すべての原因）", a == e, (a, e))
by = {x["no"]: x for x in rows}; a = [(q[f"B{r}"].value, q[f"J{r}"].value or "") for r in range(55, 65) if q[f"B{r}"].value]; check("A32d", "月次報告の明細に原因を並べて出す", len(a) == 10 and all(v == "、".join(CS(by[n])) for n, v in a), a)

def report(q, S):
    E1 = mon(S, 1); E = min(BASE, E1 - TD(1)); op = [x for x in LIVE if x["H"] <= E and not (x["L"] and x["L"] <= E)]; dn = [x for x in LIVE if x["L"] and S <= x["L"] <= E]
    a = [q[c + "5"].value for c in "BDFH"]; e = [sum(S <= x["H"] <= E for x in LIVE), len(dn), len(op), sum(x["due"] < E for x in op)]
    k = kpi(LIVE, S, E1); a2 = [q[f"{c}{r}"].value for r in (10, 11, 12) for c in "KF"]; e2 = [k[j] for j in (0, 2, 3, 5, 6, 8)]
    return a == e and all(map(same, a2, e2)), (a, e, a2, e2)
w, s2 = fill(JA); s2["月報"]["K1"] = D(2026, 12, 1); o, i_ = report(sheets(calc(w, "rp"))["月報"], D(2026, 12, 1)); check("A19", "月次報告（当月）", o, i_)
o, i_ = report(s3["月報"], D(2026, 11, 1)); check("A20", "月次報告（前月）", o, i_)

# ガント
for m in (1, 2, 3, 4, 6, 12):
    w = openpyxl.load_workbook(JAS); s2 = sheets(w); s2["設定"]["K25"] = BASE; s2["設定"]["K27"] = m; s2["ガント"]["O2"] = -3; q = sheets(calc(w, f"g{m}"))["ガント"]
    ds = [day(q.cell(7, n).value) for n in range(7, 72)]; ds = [x for x in ds if x]; sp = 6 if m > 3 else 0; ok = bool(ds); n = 0
    for r in range(8, 58):
        if not q[f"B{r}"].value: continue
        n += 1; due, org = [D(1899, 12, 30) + TD(int(q[f"{c}{r}"].value)) if isinstance(q[f"{c}{r}"].value, (int, float)) else day(q[f"{c}{r}"].value) for c in ("CE", "CD")]; lw = lambda v: v - TD(max(0, v.weekday() - 4))
        for k, x in enumerate(ds): ok &= (q.cell(r, 7 + k).value or "") == ("●" if x <= lw(due) <= x + TD(sp) else "▽" if org != due and x <= lw(org) <= x + TD(sp) else "")
    check("A21", f"ガントチャートの期間{m}か月と●▽の位置", ok and n == 7, (len(ds), n))

# ガントの件数の上限
gd = [dict(x, K="In Progress", L=None) for x in rows[:70]]; w, s2 = fill(JA, gd); q = sheets(calc(w, "g50"))["ガント"]
op = sorted((x["due"], i) for i, x in enumerate(gd)); a = [q[f"B{r}"].value for r in range(8, 58)]
check("A30", "ガントチャートは期限順に50件まで、残りの件数を案内", a == [rows[i]["no"] for _, i in op[:50]] and "残り20件" in q["A5"].value, (a[:3], q["A5"].value))

# 設定チェック
def setting(**ch):
    w = openpyxl.load_workbook(JA); c = sheets(w)["設定"]
    for k, v in {**dict(A5="山田", A6="佐藤", A7=None, C6="鈴木", C7="高橋", C8=None, C9=None, N5=d.datetime.now() + TD(30)), **ch}.items(): c[k] = v
    q = sheets(calc(w, "set"))["設定"]; return [q[f"J{r}"].value for r in range(30, 38) if q[f"K{r}"].value != "OK"]
T = [([], {}), (["仮の名前"], dict(C8="メンバーC")), (["一覧の空欄"], dict(C7=None, C8="高橋")), (["重複・余分な空白"], dict(A6="山田")), (["使える日数"], dict(D20=2)), (["基準の値"], dict(K8=90)), (["業務サイズ"], dict(K18=6)), (["会社の休日"], dict(N5=D(2020, 1, 1))), (["基準日"], dict(K25=D(2026, 1, 5)))]
bad = [(e, a) for e, c in T for a in [setting(**c)] if a != e]; check("A22", "設定チェック8項目", not bad, bad)

# 議事録
def minutes(z, mode, prev):
    k = []
    for i, x in enumerate(rows):
        if x["st"] == "Cancelled": continue
        if x["st"] == "Completed":
            if prev <= x["L"] <= BASE: k.append((0, x["L"], i, x))
        elif prev <= x["H"] <= BASE: k.append((1, x["due"], i, x))
        elif mode == "未完了すべて" or x["T"] or x["F"] == "高" or x["left"] <= 7: k.append((2, x["due"], i, x))
    k.sort(key=lambda q: q[:3]); act = lambda x: ("初回確認：" + (x["M"] or "")) if x["st"] == "Completed" else x["N"] or ""
    got = {}; cur = None
    for r in range(22, 142):
        if z[f"G{r}"].value: cur = z[f"G{r}"].value; got[cur] = [z[f"F{r}"].value, "", "", day(z[f"M{r}"].value)]
        if cur and z[f"O{r}"].value not in (None, ""): got[cur][1] += str(z[f"H{r}"].value or ""); got[cur][2] += str(z[f"L{r}"].value or "")
    g = list(got); ex = {x["no"]: [("完了", "新規", "継続")[a], x["D"], act(x).replace("\n", ""), None if a == 0 else x["O"]] for a, _, _, x in k}
    ok1 = g == [q[3]["no"] for q in k][:len(g)] and len(g) > 5 and all(got[a] == ex[a] or (got[a][3] in (None, "") and got[a][:3] == ex[a][:3] and ex[a][3] is None) for a in g[:-1])
    ln = [z[f"Z{r}"].value for r in range(22, 142) if z[f"Z{r}"].value]
    ok2 = len(ln) == min(120, len(k)) and all(q[3]["no"] in l and q[3]["C"] in l and act(q[3]).replace("\n", " / ") in l and "\n" not in l for q, l in zip(k, ln))
    st = [int(v) for v in re.findall(r"(\d+)件", z["H17"].value)]; ok3 = st[0] == sum(x["open"] for x in LIVE) and st[1:] == [sum(q[0] == n for q in k) for n in (0, 1)]
    return ok1, ok2, ok3, (len(k), len(g), len(ln), st)
prev = BASE - TD(1)
o = minutes(s["議事"], "未完了すべて", prev); check("A24a", "議事録の表（区分・並び・全文）", o[0], o[3]); check("A24b", "議事録の文章（1業務1行、改行なし）", o[1], o[3]); check("A24c", "議事録の全体状況", o[2], o[3])
w, s2 = fill(JA); z = s2["議事"]; z["H2"] = "要対応だけ"; z["K2"] = BASE - TD(20); z["H5"] = "週次 定例"; z["H6"] = "一行目\n二行目"; z["A6"] = "☐"; z["C5"] = z["C7"] = "☑"; s2["設定"]["A7"] = "メンバーC"; z = sheets(calc(w, "mi"))["議事"]
o = minutes(z, "要対応だけ", BASE - TD(20)); check("A25a", "議事録（要対応だけ、前回の会議日を指定）", all(o[:3]), o); check("A25b", "書いた内容が本文と文章に入る", z["H18"].value == "一行目\n二行目" and z["Z18"].value == "決定事項・共有事項：一行目 / 二行目" and z["H19"].value == "なし", (z["H18"].value, z["Z18"].value))
ex = "メンバーA、メンバーC、メンバーD、依頼者A（依頼者）　欠席：メンバーB"; check("A25d", "参加者（欠席、依頼者、両方に名前がある人は1回だけ）", z["H16"].value == ex and z["Z16"].value == "参加者：" + ex, z["H16"].value)
rg = [re.search(r'![A-Z]+\d+:[A-Z]+"&', sheets(w)["議事"][c].value) is not None for c in ("F3", "I3")]; check("A25e", "2つのボタンが、本文の表と文章の範囲を指す", rg == [True, True] and "!F14:M" in sheets(w)["議事"]["F3"].value and "!Z14:Z" in sheets(w)["議事"]["I3"].value, rg)
check("A25c", "件名（会議名の変更、年・日付・曜日）", z["H12"].value == z["Z14"].value == "【議事録】週次 定例 2026/12/29（火）" and s["議事"]["H12"].value.startswith("【議事録】グループ業務 会議 20"), z["H12"].value)

# 上限いっぱい（業務種別20、原因15）
C20 = CAT[:-1] + [f"種別{i}" for i in range(6, 20)] + ["その他"]; P15 = CAU[:-1] + [f"原因{i}" for i in range(7, 15)] + ["その他"]; RR = random.Random(5)
big = [dict(x, E=RR.choices(C20, weights=range(1, 21))[0], P=None, Q=None, R=None) for x in rows]
for x in big: x["P"], x["Q"], x["R"] = [c if RR.random() < .6 else None for c in RR.sample(P15, 3)]
for x in big: x["P"], x["Q"], x["R"] = (CS(x) + [None] * 3)[:3]
bl = [x for x in big if x["st"] != "Cancelled"]
w, s2 = fill(JA, big); st = s2["設定"]
for i, c in enumerate(C20): st[f"E{6+i}"] = c
for i, c in enumerate(P15): st[f"G{5+i}"] = c
s2["種別"]["B2"], s2["種別"]["D2"] = D(2026, 1, 1), D(2027, 3, 1); s2["原因"]["B2"] = s2["偏り"]["B2"] = "全期間"; s2["月報"]["K1"] = D(2026, 12, 1); z = sheets(calc(w, "big"))
lim = lambda a, b, q: [x for x in q if a <= x["due"] < b]; p = lim(D(2026, 1, 1), D(2027, 4, 1), bl)
e = [(c, sum(x["E"] == c for x in p)) for c in C20]; a = [(z["種別"][f"A{r}"].value, z["種別"][f"B{r}"].value) for r in range(6, 26)]
check("A28a", "業務種別20個：業務種別別", a == e and z["種別"]["B26"].value == 0 and z["種別"]["B27"].value == len(p), (a[-3:], e[-3:]))
a = [(z["偏り"][f"A{r}"].value, z["偏り"][f"B{r}"].value) for r in range(13, 33)]; check("A28b", "業務種別20個：担当の偏り", a == [(c, sum(x["E"] == c for x in bl)) for c in C20] and z["偏り"]["B11"].value == len(bl), a[-3:])
q6 = lim(mon(BASE, -5), mon(BASE, 1), bl); e = sorted([(-sum(x["E"] == c for x in q6), i) for i, c in enumerate(C20)])[:8]; a = [(z["月報"][f"B{r}"].value, z["月報"][f"E{r}"].value) for r in range(43, 51)]
check("A28c", "業務種別20個：月次報告は件数の多い8種類", a == [(C20[i], -n) for n, i in e], (a, e))
a = [(z["KPI"][f"L{r}"].value, z["KPI"][f"M{r}"].value) for r in range(6, 21)]; k = [x for x in bl if x["P"] and D(2026, 4, 1) <= x["due"] < D(2028, 4, 1)]
check("A29a", "原因15個：月次KPI", a == [(c, sum(c in CS(x) for x in k)) for c in P15] and z["KPI"]["M21"].value == 0, a[-3:])
pz = [x for x in bl if x["P"]]; e = sorted([(-sum(c in CS(x) for x in pz), i) for i, c in enumerate(P15[:-1])]); a = [(z["原因"][f"B{r}"].value, z["原因"][f"C{r}"].value) for r in range(9, 24)]; h = z["原因"]; lump = h["Z3"].value == 15 and [h[f"AE{r}"].value for r in range(9, 24)] == [h[f"B{r}"].value for r in range(9, 24)] and sum(h[f"AA{r}"].value + h[f"AB{r}"].value for r in range(9, 24)) == sum(len(CS(x)) for x in pz)
check("A29b", "原因15個：原因分析の表とグラフに全部出る", lump and a == [(P15[i], -n) for n, i in e] + [("その他", sum(len(CS(x)) for x in pz) + sum(n for n, _ in e))], (a, e))
bad = [x["no"] for i, x in enumerate(big) if (z["台帳"][f"V{5+i}"].value or "") == "一覧にない値"]; ck = [z["設定"][f"K{r}"].value for r in (31, 32)]; check("A29c", "上限まで入れても「一覧にない値」や要確認にならない", not bad and ck == ["OK", "OK"], (bad[:3], ck))

# グラフの範囲（件数に合わせて伸び縮み）
names = {k: {n: d_.attr_text for n, d_ in z_.defined_names.items() if n.startswith("CH_")} for k, z_ in sheets(openpyxl.load_workbook(JA)).items()}
check("A31a", "グラフの範囲の名前（担当者6、業務種別7、原因5）", {k: len(v) for k, v in names.items() if v} == {"担当者": 6, "種別": 7, "原因": 5} and all("OFFSET(" in t for v in names.values() for t in v.values()), names)
y = s["種別"]; check("A31b", "使っている数だけグラフに出る（4人、6種別、原因6）", (s["担当者"]["Q3"].value, y["AH3"].value, s["原因"]["Z3"].value) == (4, 6, 6 + (s["原因"]["C15"].value > 0)), (s["担当者"]["Q3"].value, y["AH3"].value, s["原因"]["Z3"].value))
check("A31c", "業務種別のグラフ用の値が表と同じ", [[y[f"{c}{r}"].value for c in ("AA", "AB", "AC", "AD")] for r in range(6, 12)] == [[y[f"{c}{r}"].value for c in "ACDE"] for r in range(6, 12)] and z["種別"]["AH3"].value == 20 and z["種別"]["AA25"].value == "その他", y["AA6"].value)

# 新規登録の移動先
w, s2 = fill(JA, rows[:20]);
for k in "BCDEFGHIJKLMNOPQR": s2["台帳"][f"{k}9"] = None
v = sheets(calc(w, "nx"))["台帳"]["A2"].value; check("A23", "＋新規登録が最初の空行を指す", "T-0005" in str(v), v)

print("== B ファイル ==")
wbs = {p: openpyxl.load_workbook(p) for p in (JA, JAS, EN, ENS)}; val = {p: calc(openpyxl.load_workbook(p), f"v{i}") for i, p in enumerate(wbs)}
err = [(os.path.basename(p), z.title, c.coordinate) for p, w in val.items() for z in w for r in z.iter_rows() for c in r if isinstance(c.value, str) and c.value.startswith("#") and c.value != "#"]; check("B1", "数式エラーが0件（4ファイル）", not err, err[:5])
a, b = sheets(val[JAS]), sheets(val[ENS]); diff = [(k, c.coordinate) for k in a for r in a[k].iter_rows() for c in r if isinstance(c.value, (int, float)) and not same(c.value, b[k][c.coordinate].value) and not (k in ("会議", "議事") and 14 < c.column < 26)]; check("B2", "日本語版と英語版の数値が同じ", not diff, diff[:5])
jp = [(z.title, c.coordinate) for p in (EN, ENS) for z in wbs[p] for r in z.iter_rows() for c in r if isinstance(c.value, str) and re.search("[ぁ-んァ-ヶ一-龥]", c.value)]; check("B3", "英語版に日本語が残っていない", not jp, jp[:5])
bad = []
for p, w in wbs.items():
    x = zipfile.ZipFile(p).read("xl/styles.xml").decode(); dx = re.search(r"<dxfs.*?</dxfs>", x, re.S)[0]; n = [f for f in re.findall(r"<fill>.*?</fill>", dx, re.S) if "bgColor" not in f]; bad += n
check("B4", "条件付き書式の色がExcelで出る形式", not bad, len(bad))
bad = []
for p, w in wbs.items():
    s = sheets(w); L = s["台帳"]
    if not all(z.protection.sheet for z in w): bad.append("保護なし")
    if any(L[f"{c}{r}"].protection.locked for c in "BCDEFGHIJKLMNOPQRS" for r in (5, 500, 1004)): bad.append("入力欄がロック")
    if not all(L[f"{c}{r}"].protection.locked for c in ["A", *"TUVWXY", "AA", "AK"] for r in (5, 1004)): bad.append("計算欄が編集可")
    un = {k: [c for c in v if s[k][c].protection.locked] for k, v in {"会議": ["C2"], "議事": ["H2", "K2", "H5", "H6", "H9", "A5", "C5", "A34"], "ガント": ["C2", "E2", "O2"], "種別": ["B2", "D2"], "偏り": ["B2"], "KPI": ["C2", "H2"], "推移": ["B2", "D2", "F2"], "原因": ["B2", "D2", "F2", "J2"], "月報": ["K1", "B68"], "設定": ["A5", "C6", "D6", "E6", "G5", "K8", "K27", "N5"]}.items()}
    bad += [(k, v) for k, v in un.items() if v]
check("B5", "入力欄だけ編集でき、計算欄は保護されている", not bad, bad[:4])
bad = []
for p, w in wbs.items():
    for z in w:
        for r in z.iter_rows(max_row=200):
            for c in r:
                m = re.match(r'=HYPERLINK\("#\'(.+?)\'!', c.value) if isinstance(c.value, str) else None
                if m and m[1] not in w.sheetnames: bad.append((z.title, c.coordinate, m[1]))
check("B6", "リンク先のシートが存在する", not bad, bad[:4])
bad = []
for p in (JA, JAS, EN, ENS):
    s0, s1 = sheets(openpyxl.load_workbook(os.path.join(ROOT, "templates", os.path.basename(p)))), sheets(wbs[p])
    bad += [(os.path.basename(p), c.coordinate) for c in s0["台帳"][4][:15] if c.value != s1["台帳"][c.coordinate].value] + [(os.path.basename(p), f"J{r}") for r in range(5, 28) if s0["設定"][f"J{r}"].value != s1["設定"][f"J{r}"].value]
s1 = sheets(wbs[JAS])
check("B7", "台帳のA〜O列と設定の入力位置が登録済みの版と同じ（移し替え用）", not bad, bad[:5])
n = {k: len(z._charts) for k, z in sheets(openpyxl.load_workbook(JA)).items() if z._charts}; check("B8", "グラフの数", n == {"担当者": 1, "種別": 2, "KPI": 4, "推移": 3, "原因": 1, "月報": 2}, n)
dv = [d_ for d_ in s1["台帳"].data_validations.dataValidation]; cols = {re.match("[A-Z]+", str(d_.sqref))[0] for d_ in dv}; check("B9", "台帳の選択肢・日付の入力制限（B,C,E,F,G,H,I,J,K,L,M,O,P,Q,R）", set("BCEFGHIJKLMOPQR") <= cols, cols)
m = sheets(val[JA]); check("B10", "空欄版にサンプルが残っていない", all(m["台帳"][f"{c}{r}"].value is None for c in "BCDEHI" for r in range(5, 30)))
ex = [str(sheets(wbs[JAS])["会議"]["C2"].value), sheets(wbs[JAS])["設定"]["K25"].value, sheets(wbs[JA])["設定"]["K7"].value]; check("B11", "初期値（全員、基準日=TODAY()、KPI24か月）", ex == ["全員", "=TODAY()", 24], ex)
shutil.rmtree(TMP, ignore_errors=True)
print(f"\n{sum(map(bool, RES))}/{len(RES)} 合格"); sys.exit(not all(RES))
