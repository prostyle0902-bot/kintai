"""資金繰りカレンダー（22期 12月〜8月）の予定を、銀行明細から作る。

    python3 cashcal.py            # 月ごとの合計を表示（確認用）
    GOOGLE_SA_KEY_FILE=/tmp/sa.json python3 cashcal.py            # 振込一覧も読んで表示
    GOOGLE_SA_KEY_FILE=/tmp/sa.json python3 cashcal.py --push     # 資金繰りカレンダー（22期）へ

★定期チェックで新しい銀行明細を取り込んだら --push する。何度やってもよい。
  ・銀行明細が全口座そろっている月（M0 まで）は「実績」。明細の行をそのまま並べる。
  ・M0 の次の月から 2027年8月までが「予定」。下の決まりで作る。直近3か月 = M0 までの3か月。
  ・予定一覧タブは毎回まるごと書き直す。手で足したい予定は「手入力」タブに書いてもらう
    （こちらは触らない。カレンダーの計算には両方が入る）。
  ・設定タブの注意ライン・スポット入金の見込み、カレンダーで選んでいる口座・月は残す。

★考え方（利用者に説明できるように単純にしてある）
  1. 直近3か月のうち2か月以上ある出入りは「毎月の定例」。
       金額 … 直近3か月の合計÷3（引落日が月をまたいでずれても平均が崩れない）。
               売上の入金のように月で波がある入金は「前年同月×伸び率」。
       日付 … 1か月に1回のものは、いつもの日。何回もあるもの（売上入金・返済）は
               直近の月と同じ日に同じ割合で並べる。
  2. 直近では1回以下の【出金】は、前年同月にあれば同じ日・同じ額で入れる
       （消費税の中間納付、年1回の保険など）。
  3. 直近では1回以下の【入金】（工事代金など、毎月は来ない取引先）は1件ずつは入れず、
       本体の「スポット入金の見込み」1行にまとめて月末に置く。金額は過去12か月の平均で、
       設定タブで変えられる（0にすれば一番固い見方になる）。積立からの戻しは入れない。
  4. 借り換え（カシダシと同じ月の大口ヘンサイ 500万円以上）は両方とも外す。
     借り換えの融資取扱手数料、振込が戻ってきて相殺になった組（組戻し）も外す。
     年1回の支払いが今年はもう済んでいる（直近3か月に1回あり、全期間でも2か月以下）なら
     前年同月の分は入れない。
  5. PayPay銀行の振込は振込一覧の合計と比べる。N月タブの「10日払い」は N+2月の10日、
     「月末払い」は N+1月の月末に払う。振込一覧の合計が見込み（1〜20日 / 21日〜末の
     PayPay振込の予定の合計）以上になったら確定とみなして置き換える。少ないうちは
     入力途中とみなして見込みのまま。
  6. 土日祝・年末年始は翌営業日にずらす。ただしPayPay銀行からの振込（自分から払うもの）は
     前の営業日にずらす（月末払いが翌月に回らないように）。
  7. 自社の口座どうしの移動は、過去の明細の金額は使わずに次の決まりで作り直す
     （過去の移動額は月によってばらつきが大きく、そのまま使うと口座の残高が崩れるため）。
       ・各店の口座 … 1〜20日に残った分を20日（給与の前）に、残りを月末に本体へ移す
       ・PayPay銀行 … 10日払い・月末払いのそれぞれで足りない分を、支払い当日に本体から移す
     種類は「口座間移動」。全社の合計では数えない。口座別で見るときだけ意味がある。
  8. 振込一覧に載っていても、払う日より前にもう払ってあるもの（PAID_EARLY）は、
     そのタブの合計から引いて、払った日の出金として置く。
"""
import collections
import datetime as dt
import os
import re
import statistics
import sys

import bank

# 「資金繰りカレンダー（22期）」。PLと同じフォルダにあり、サービスアカウントが書ける
CALENDAR_ID = os.environ.get("CASHCAL_ID", "1FyDRpC720sJK0-goID45MwtE_RGR_Dq3AjvLGlQoHUw")

ACCTS = [("3351509", "本体"), ("PayPay", "PayPay銀行"), ("3543920", "横丁"),
         ("3543939", "焼きたて屋"), ("3546725", "十三里屋"), ("3548060", "タコハイ"),
         ("3555848", "もも焼き"), ("3556801", "りゅうちゃん"), ("3563077", "ハナ")]
NAME = dict(ACCTS)
START, END = dt.date(2026, 12, 1), dt.date(2027, 8, 31)     # カレンダーの期間（固定）
OPEN_DATE = "2026-11-30"                                       # 開始残高の日
ALL_MONTHS = ["2026-12", "2027-01", "2027-02", "2027-03", "2027-04",
              "2027-05", "2027-06", "2027-07", "2027-08"]
FURIKOMI_ID = "1d4s7XqlTb9xK-o3ujDd8PGiDMo23l5TzSg_wpl3DzRU"   # 振込一覧


def _shift(ym, k):
    y, m = map(int, ym.split("-"))
    n = y * 12 + m - 1 + k
    return f"{n // 12}-{n % 12 + 1:02d}"


def last_complete_month():
    """全口座の明細がそろっている最後の月。ファイル名の YYYYMM の、口座ごとの最大の最小。"""
    import glob
    d = os.path.join(os.path.dirname(os.path.abspath(__file__)), "bank")
    latest = {}
    for p in glob.glob(os.path.join(d, "*小見川支店*_*.csv")) + glob.glob(os.path.join(d, "NBG_*.csv")):
        m = re.search(r"_(\d{7})_(\d{6})\.csv$", p) or re.search(r"NBG_()(\d{6})\.csv$", p)
        if not m:
            continue
        a = m.group(1) or "PayPay"
        if a not in dict(ACCTS):
            continue
        ym = f"{m.group(2)[:4]}-{m.group(2)[4:]}"
        latest[a] = max(latest.get(a, ""), ym)
    return min(latest.values())


M0 = last_complete_month()
RECENT = [_shift(M0, -2), _shift(M0, -1), M0]
LY_RECENT = [_shift(m, -12) for m in RECENT]
FORECAST_MONTHS = [m for m in ALL_MONTHS if m > M0]
ACTUAL_MONTHS = [m for m in ALL_MONTHS if m <= M0]


def furikomi_totals():
    """振込一覧の各タブの「10日払い」「月末払い」の総合計 → {(支払月, "10日"/"月末"): 金額}。
    鍵（GOOGLE_SA_KEY_FILE）が無ければ空。"""
    path = os.environ.get("GOOGLE_SA_KEY_FILE")
    if not path or not os.path.exists(path):
        print("※鍵が無いので振込一覧は読まない（見込みのまま）")
        return {}
    from googleapiclient.discovery import build
    import push_sheets
    svc = build("sheets", "v4", credentials=push_sheets._creds(), cache_discovery=False)
    tabs = {}
    for k in range(-2, len(ALL_MONTHS)):
        tab_ym = _shift(ALL_MONTHS[0], k - 1)          # 2026-10 から
        tabs[f"{int(tab_ym[5:])}月"] = tab_ym
    got = svc.spreadsheets().values().batchGet(
        spreadsheetId=FURIKOMI_ID, ranges=[f"'{t}'!A1:T80" for t in tabs]).execute()
    res = {}
    for (t, tab_ym), vr in zip(tabs.items(), got.get("valueRanges", [])):
        rows = vr.get("values", [])
        heads = [i for i, r in enumerate(rows) if r and r[0].strip()]
        for j, i in enumerate(heads):
            lab = rows[i][0]
            kind = "10日" if "10日" in lab else ("月末" if "月末" in lab else None)
            if not kind:
                continue
            end = (heads[j + 1] if j + 1 < len(heads) else len(rows)) - 1
            r = rows[end] if end < len(rows) else []
            v = r[19] if len(r) > 19 else ""
            amt = int(re.sub(r"[^\d-]", "", v) or 0)
            pay = _shift(tab_ym, 2 if kind == "10日" else 1)
            res[(pay, kind)] = amt
    return res

HOLIDAYS = {dt.date(*d) for d in [
    (2026, 12, 31), (2027, 1, 1), (2027, 1, 2), (2027, 1, 3), (2027, 1, 11),
    (2027, 2, 11), (2027, 2, 23), (2027, 3, 22), (2027, 4, 29), (2027, 5, 3),
    (2027, 5, 4), (2027, 5, 5), (2027, 7, 19), (2027, 8, 11), (2027, 9, 20),
    (2027, 9, 23)]}

LABEL = [  # (キーの頭, 表示名, 種類)  キーは bank._key で正規化した摘要
    ("キユウヨシキン", "給与", "給与"),
    ("ヘンサイ", "借入の返済", "借入返済"),
    ("セイサクコウコ", "日本政策金融公庫の返済", "借入返済"),
    ("シヤカイホケンリヨウ", "社会保険料", "税金・社会保険"),
    ("BSフリカド", "freeeカード", "カード"),
    ("JCB", "JCBカード", "カード"),
    ("ツミタテ", "積立へ", "積立"),
    ("CD", "現金の引き出し", "その他"),
    ("ソンポジヤパン", "損保ジャパン", "リース・保険"),
    ("CLCリス", "CLCリース", "リース・保険"),
    ("AD", "売上の入金（カード・電子マネー）", "売上入金"),
    ("カリクルトペイメン", "Airペイの入金", "売上入金"),
    ("AIRペイQR", "AirペイQRの入金", "売上入金"),
    ("振込SBペイメント", "SBペイメントの入金（十三里屋）", "売上入金"),
    ("カデマエカン", "出前館の入金", "売上入金"),
    ("UBEREATS", "Uber Eatsの入金", "売上入金"),
    ("カカメヤ", "かめやからの入金", "売上入金"),
    ("カカタノシヨウテン", "片野商店（ガス）", "仕入・経費"),
    ("ガスリヨウキン", "ガス料金", "仕入・経費"),
    ("カシダシ", "借入（融資の入金）", "借入"),
]
EXCLUDE = ("ユウシトリアツカイ", "カセユキエ", "フリコミクミモドシ")
# 払い方が変わって、もう来ない昔の出金（口座, キー）。前年同月の実績として予定に足さない。
#   今の払い方の行は直近3か月の定例として別に入るので、足すと二重になる。
STOPPED = {
    # ピカピカ … 2026年3月までPayPay銀行から振込、4月から本体の口座振替（DFカピカピカ）
    #   利用者 2026-12-17「今はピカピカは引き落としになってるんだね」→「自動引落に移して」
    ("PayPay", "振込カピカピカ"),
}
INTERNAL = ("フツウWEBフリカエ", "プロスタイルカWEB", "振込プロスタイル", "プロスタイルカ")


def _key(raw):
    k = bank._key(raw)
    return re.sub(r"\d+", "", k)[:14]


def label(acct, key, raw, sign):
    if any(key.startswith(p) for p in INTERNAL):
        if acct == "PayPay":
            return ("本体から受け取り" if sign > 0 else "本体へ戻す"), "口座間移動"
        if key.startswith("プロスタイル") and sign < 0:
            return "PayPay銀行へ資金移動", "口座間移動"
        return ("口座間の振替（受け取り）" if sign > 0 else "口座間の振替（本体などへ）"), "口座間移動"
    if key == "" and sign < 0:
        return "税金（消費税など・電子納税）", "税金・社会保険"
    for p, name, kind in LABEL:
        if key.startswith(p):
            if p == "ツミタテ" and sign > 0:
                return "積立から戻し", "積立"
            return name, kind
    name = raw.replace("振込 ", "").strip() or "（摘要なし）"
    if sign > 0:
        if acct == "3543920":
            return name, "テナント家賃"
        return name, ("取引先からの入金" if acct in ("3351509", "PayPay") else "売上入金")
    return name, ("支払い（振込）" if acct == "PayPay" else "仕入・経費")


def prev_biz(d):
    while d.weekday() >= 5 or d in HOLIDAYS:
        d -= dt.timedelta(days=1)
    return d


def spot_average(tx):
    """本体の「毎月は来ない入金」の過去12か月平均。"""
    g = collections.defaultdict(set)
    for t in tx:
        g[(t["acct"], t["key"], t["amt"] > 0)].add(t["ym"])
    months = sorted({t["ym"] for t in tx})[-12:]
    tot = 0
    for t in tx:
        if t["acct"] != "3351509" or t["amt"] <= 0 or t["ym"] not in months:
            continue
        if label(t["acct"], t["key"], t["raw"], 1)[1] in ("口座間移動", "積立"):
            continue
        if sum(m in g[(t["acct"], t["key"], True)] for m in RECENT) >= 2:
            continue
        tot += t["amt"]
    return int(round(tot / len(months), -4))


SPOT_NAME = "スポット入金の見込み（工事など毎月は来ない入金）"


def biz(d):
    while d.weekday() >= 5 or d in HOLIDAYS:
        d += dt.timedelta(days=1)
    return d


def _day(ym, day, back=False):
    """back=True は自分から出す振込（PayPay銀行）。休みなら前の営業日に払う。"""
    y, m = map(int, ym.split("-"))
    last = (dt.date(y + m // 12, m % 12 + 1, 1) - dt.timedelta(days=1)).day
    d = dt.date(y, m, min(day, last))
    return prev_biz(d) if back else biz(d)


def _ly(ym):
    y, m = map(int, ym.split("-"))
    return f"{y - 1}-{m:02d}"


def load():
    sys.path.insert(0, os.path.dirname(__file__))
    tx = []
    from cashcal_load import load_all
    for t in load_all():
        k = _key(t["raw"])
        if k.startswith("リソク") or "お利息" in t["raw"]:
            continue
        if k.startswith(EXCLUDE):
            continue
        if k.startswith("カシダシ") or (k.startswith("ヘンサイ") and t["amt"] <= -5_000_000):
            continue       # 借り換え（借りて同じ月に大口返済）。両方外す
        t["key"] = k
        t["ym"] = t["date"][:7]
        if t["ym"] > M0:
            continue       # 全口座がそろっていない月は予測の材料に使わない
        t["day"] = int(t["date"][8:10])
        tx.append(t)
    return tx


def actuals():
    """12/1〜M0末の実績。明細の行をそのまま（同じ日・口座・内容はまとめる）。"""
    from cashcal_load import load_all
    agg = collections.OrderedDict()
    for t in load_all():
        if not (START.isoformat() <= t["date"] and t["date"][:7] <= M0) or not t["amt"]:
            continue
        name, kind = label(t["acct"], _key(t["raw"]), t["raw"], 1 if t["amt"] > 0 else -1)
        if kind == "口座間移動" and name.startswith("口座間の振替"):
            name = "口座間の振替（受け取り）" if t["amt"] > 0 else "口座間の振替（送り）"
        k = (dt.date.fromisoformat(t["date"]), t["acct"], name, kind, "実績（銀行明細）")
        agg[k] = agg.get(k, 0) + t["amt"]
    return [(d, a, n, k, amt, why) for (d, a, n, k, why), amt in agg.items()]


def opening(tx):
    """11/30 時点の残高（各口座の最後の行の残高）。"""
    last = {}
    for t in tx:
        if t["date"] <= OPEN_DATE:
            last[t["acct"]] = t          # load_all は口座・日付・明細順に並んでいる
    return {a: (last[a]["bal"], last[a]["date"]) for a in last}


def forecast(tx, furikomi=None):
    groups = collections.defaultdict(list)
    for t in tx:
        groups[(t["acct"], t["key"], 1 if t["amt"] > 0 else -1)].append(t)
    out = []
    for (acct, key, sign), ts in groups.items():
        if (acct, key) in STOPPED:
            continue
        by = collections.defaultdict(list)
        for t in ts:
            by[t["ym"]].append(t)
        rec = [sum(t["amt"] for t in by[m]) for m in RECENT]
        n_rec = sum(1 for m in RECENT if by[m])
        lyr = sum(sum(t["amt"] for t in by[m]) for m in LY_RECENT)
        n_ly = sum(1 for m in LY_RECENT if by[m])
        latest_raw = max(ts, key=lambda t: t["date"])["raw"]
        name, kind = label(acct, key, latest_raw, sign)
        first = min(t["ym"] for t in ts)
        internal = kind == "口座間移動"
        back = acct == "PayPay" and kind == "支払い（振込）"
        if n_rec >= 2 or (internal and n_rec >= 1):
            months_live = [m for m in RECENT if m >= first]
            base = sum(rec) / len(months_live)
            cv = (statistics.pstdev(rec) / abs(base)) if base else 0
            latest = max((m for m in RECENT if by[m]))
            n_per = sum(len(by[m]) for m in RECENT) / n_rec
            days = [t["day"] for m in RECENT for t in by[m]]
            if any(d >= 25 for d in days) and any(d <= 3 for d in days):
                days = [31 if d <= 3 else d for d in days]
            for ym in FORECAST_MONTHS:
                ly = sum(t["amt"] for t in by[_ly(ym)])
                if (sign > 0 and not internal and cv >= 0.15 and ly and lyr and n_ly >= 2):
                    f = max(0.5, min(2.0, sum(rec) / lyr))
                    amt, why = ly * f, f"前年同月の実績×伸び率{f:.2f}"
                else:
                    amt, why = base, f"直近3か月（{int(RECENT[0][5:])}〜{int(M0[5:])}月）の平均"
                if n_per <= 1.4:
                    out.append((_day(ym, int(statistics.median(days)), back), acct, name, kind,
                                round(amt), why))
                else:
                    tmpl = by[latest]
                    tot = sum(t["amt"] for t in tmpl)
                    for t in tmpl:
                        out.append((_day(ym, t["day"], back), acct, name, kind,
                                    round(amt * t["amt"] / tot), why))
        elif sign < 0 and not (n_rec == 0 and n_ly >= 2) and not (
                n_rec == 1 and len({t["ym"] for t in ts}) <= 2):
            for ym in FORECAST_MONTHS:
                for t in by[_ly(ym)]:
                    out.append((_day(ym, t["day"], back), acct, name, kind, t["amt"],
                                "前年同月の実績（年に数回の支払い）"))
    out = [r for r in out if r[3] != "口座間移動"]
    out = apply_furikomi(out, furikomi or {})
    spot = spot_average(tx)
    for ym in FORECAST_MONTHS:
        y, m = map(int, ym.split("-"))
        d = prev_biz(dt.date(y + m // 12, m % 12 + 1, 1) - dt.timedelta(days=1))
        out.append((d, "3351509", SPOT_NAME, "取引先からの入金", spot,
                    "過去12か月の平均（設定タブで変えられます）"))
    out += transfers(out)
    out += actuals()
    # 同じ日・口座・内容はまとめる
    agg = collections.OrderedDict()
    for d, a, n, k, amt, why in out:
        if not (START <= d <= END) or amt == 0:
            continue
        key = (d, a, n, k, why)
        agg[key] = agg.get(key, 0) + amt
    rows = [(d, a, n, k, amt, why) for (d, a, n, k, why), amt in agg.items() if amt]
    order = {a: i for i, (a, _) in enumerate(ACCTS)}
    rows.sort(key=lambda r: (r[0], order[r[1]], -r[4]))
    return rows


# 振込一覧に載っているが、払う日より前にもう払ってあるもの。
#   (振込一覧のタブ, "10日"/"月末", 払った日, 金額, 取引先)
#   そのタブの合計から引き、払った日の出金として置く（同じ額を二度数えないため）。
#   その月の銀行明細が実績になれば、払った日の行は明細のほうに置き換わる。
PAID_EARLY = [
    # 2026-12-14 利用者「もう、払いました」。支払期限は 2027/1/29
    ("12月", "月末", dt.date(2026, 12, 14), 512050, "アートホテル鹿島セントラル"),
]


def apply_furikomi(out, furikomi):
    """docstring の 5。振込一覧の合計が見込み以上なら置き換える。"""
    furikomi = dict(furikomi)
    early = []
    for tab, kind, d, amt, who in PAID_EARLY:
        tab_ym = next(m for m in ALL_MONTHS + [_shift(ALL_MONTHS[0], -1), _shift(ALL_MONTHS[0], -2)]
                      if int(m[5:]) == int(tab[:-1]))
        pay = _shift(tab_ym, 2 if kind == "10日" else 1)
        if (pay, kind) in furikomi:
            furikomi[(pay, kind)] -= amt
        if d.strftime("%Y-%m") in FORECAST_MONTHS:
            early.append((d, "PayPay", f"{who}（先に払った分）", "支払い（振込）", -amt,
                          f"振込一覧「{tab}」タブの{kind}払いに載っているが {d:%m/%d} に払い済み"))
    for ym in FORECAST_MONTHS:
        y, m = map(int, ym.split("-"))
        for kind, lo, hi in (("10日", 1, 20), ("月末", 21, 31)):
            fix = furikomi.get((ym, kind), 0)
            sel = [r for r in out if r[1] == "PayPay" and r[3] == "支払い（振込）"
                   and r[0].strftime("%Y-%m") == ym and lo <= r[0].day <= hi]
            est = -sum(r[4] for r in sel)
            tab = f"{int(_shift(ym, -2 if kind == '10日' else -1)[5:])}月"
            if fix and fix >= est:
                out = [r for r in out if r not in sel]
                d = biz(dt.date(y, m, 10)) if kind == "10日" else prev_biz(
                    dt.date(y + m // 12, m % 12 + 1, 1) - dt.timedelta(days=1))
                out.append((d, "PayPay", f"振込一覧の{kind}払い", "支払い（振込）", -fix,
                            f"振込一覧「{tab}」タブの{kind}払いの合計（確定）"))
            elif fix:
                note = f"（振込一覧「{tab}」タブは入力途中: いま{fix:,}円）"
                out = [r if r not in sel else r[:5] + (r[5] + note,) for r in out]
    return out + early


def transfers(out):
    """口座間移動の行を作る（docstring の 7）。"""
    res = []
    for ym in FORECAST_MONTHS:
        y, m = map(int, ym.split("-"))
        mend = prev_biz(dt.date(y + m // 12, m % 12 + 1, 1) - dt.timedelta(days=1))
        inm = [r for r in out if r[0].strftime("%Y-%m") == ym]
        mid = prev_biz(dt.date(y, m, 20))
        for a, n in ACCTS[2:]:
            first = sum(r[4] for r in inm if r[1] == a and r[0] <= mid)
            whole = sum(r[4] for r in inm if r[1] == a)
            s1 = max(0, min(first, whole))
            s2 = max(0, whole - s1)
            why = "店の口座に残る分を20日と月末に本体へ移す想定"
            for d, amt in ((mid, s1), (mend, s2)):
                if amt:
                    res.append((d, a, "本体へ移す", "口座間移動", -amt, why))
                    res.append((d, "3351509", f"{n}の口座から受け取り", "口座間移動", amt, why))
        for lo, hi, w in ((1, 20, "10日払い"), (21, 31, "月末払い")):
            pp = [r for r in inm if r[1] == "PayPay" and lo <= r[0].day <= hi]
            net = sum(r[4] for r in pp)
            outs = [r for r in pp if r[4] < 0]
            if net < 0 and outs:
                d = min(r[0] for r in outs if r[4] <= -100000) if any(
                    r[4] <= -100000 for r in outs) else min(r[0] for r in outs)
                why = f"PayPay銀行の{w}で足りない分を本体から移す想定"
                res.append((d, "3351509", "PayPay銀行へ資金移動", "口座間移動", net, why))
                res.append((d, "PayPay", "本体から受け取り", "口座間移動", -net, why))
    return res


def check_actual(rows, op):
    """実績の月末残高が明細の残高と合うか（取り込み漏れの確認）。"""
    from cashcal_load import load_all
    last = {}
    for t in load_all():
        if t["date"][:7] <= M0:
            last[t["acct"]] = t["bal"]
    bad = []
    for a, n in ACCTS:
        calc = op[a][0] + sum(r[4] for r in rows if r[1] == a and r[0].strftime("%Y-%m") <= M0)
        if calc != last.get(a):
            bad.append(f"{n}: 計算{calc:,} / 明細{last.get(a, 0):,}")
    return bad


def summary(rows, op):
    print("開始残高", {NAME[a]: v[0] for a, v in op.items()}, sum(v[0] for v in op.values()))
    bal = sum(v[0] for v in op.values())
    for ym in FORECAST_MONTHS:
        rs = [r for r in rows if r[0].strftime("%Y-%m") == ym and r[3] != "口座間移動"]
        inc = sum(r[4] for r in rs if r[4] > 0); exp = sum(r[4] for r in rs if r[4] < 0)
        # 最低残高
        lo = bal; b = bal
        for d in sorted({r[0] for r in rs}):
            b += sum(r[4] for r in rs if r[0] == d); lo = min(lo, b)
        bal += inc + exp
        print(f"{ym} 入金{inc:>12,} 出金{exp:>12,} 月末{bal:>12,} 最低{lo:>12,}  行数{len(rs)}")


if __name__ == "__main__":
    tx = load()
    op = opening(tx)
    rows = forecast(tx, furikomi_totals())
    print(f"実績: {ACTUAL_MONTHS or 'なし'} / 予定: {FORECAST_MONTHS[0]}〜 / 直近3か月: {RECENT}")
    for b in check_actual(rows, op):
        print("※実績の残高が合わない", b)
    if "--push" in sys.argv:
        import cashcal_sheet
        i = sys.argv.index("--push")
        sid = sys.argv[i + 1] if len(sys.argv) > i + 1 else CALENDAR_ID
        cashcal_sheet.push(sid, rows, op)
    else:
        summary(rows, op)
        print("全行数", len(rows))
