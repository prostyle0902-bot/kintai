#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""さわら十三里屋のAirペイ手数料 → 十三里屋「支払手数料（AirPay）」

--- 利用者指示 2026-10-08 ---------------------------------------------------
「エアペイの明細も入れたほうがいいよなぁ」→「全部ダウンロードしたので、フォルダ作成して、
  これも21期に全部反映するようにしてほしい」。最初に置かれたのは「取引集計」CSV
  （日別の売上だけで手数料が無い）だったので、提案「振込明細のほうがいい」→
  「振込明細ダウンロードした」。

--- どの店か -----------------------------------------------------------------
加盟店番号 052393698055 ＝ さわら十三里屋。
（ほかの4店 もも焼き 052616588018／タコハイ 049409198047／ハナ 055210538032／
  りゅうちゃん 052989708086 とは別。2026年3月からクレジットが0になり、2/16に始めた
  PayPay端末＝SBペイメントへ移った時期と合う。利用者も十三里屋として扱っている）
★21期の十三里屋には Airペイの手数料が入っていなかった（既存PLにも無い）ので二重にならない。

--- 月の切り方 -----------------------------------------------------------------
21期は【振込日の月】（kessai.py の冒頭と同じ。ほかの4店の21期も入金日ベース）。
振込明細は1ファイル＝振込日1か月ぶん（月3回の振込）。末尾の合計行
  「売上合計金額, 売上手数料, 振込手数料, 振込金額」の【売上手数料】を入れる。
決済手数料は非課税なので、そのまま税抜として入れる（ほかの店のAirペイと同じ）。

★★2026-12-01 から22期は【使った月】（利用者「これ、使った月にかえたほうがいいね」）。下の split_by_use／USAGE。
  それまでは22期も【振込月】だった（利用者 2026-10-08「入金された月で入れよう」）。
  2026-09-19 に「22期からAirペイは利用月」と決めていたが、十三里屋の振込明細には
  1件ごとの手数料が無く料率も一律でない（売上の2.6〜3.3%）ので、利用月に割り直せない。

--- 元データ -----------------------------------------------------------------
Dropbox ★毎月ここに入れる/09_十三里屋Airペイ（振込明細）/ に置く
  振込明細-052393698055-<ダウンロード日>.csv
取り込んだら 十三里屋カード決済明細/<期>/ へ移す（期は振込日の月）。
CSVはカード番号の下4桁が載るので pl/ には置かない。合計行の数字だけ下の DATA に書く。
新しいCSVが届いたら  python3 airpay13.py <CSV> …  で読み、出た1行を DATA に足す。
"""
import csv
import io
import sys

TAB = "さわら十三里屋"
ROW = "支払手数料（AirPay）"
MERCHANT = "052393698055"
SRC = "Dropbox /※請求書※/十三里屋カード決済明細/{period}/振込明細-052393698055-振込{ym}.csv"

# (振込月, 売上合計金額, 売上手数料, 振込金額, 利用年月日の範囲)
DATA = [
    ("2025-09", 168470, 4480, 163990, "2025-08-20〜2025-09-19"),
    ("2025-10", 263230, 7220, 256010, "2025-09-20〜2025-10-19"),
    ("2025-11", 180180, 4817, 175363, "2025-10-22〜2025-11-19"),
    ("2025-12", 185050, 5158, 179892, "2025-11-20〜2025-12-19"),
    ("2026-01", 168700, 4668, 164032, "2025-12-20〜2026-01-19"),
    ("2026-02", 189460, 5158, 184302, "2026-01-21〜2026-02-16"),
    ("2026-03", 66600, 2152, 64448, "2026-02-20〜2026-03-19"),
    ("2026-04", 58930, 1906, 57024, "2026-03-20〜2026-04-19"),
    ("2026-05", 146010, 4726, 141284, "2026-04-23〜2026-05-18"),
    ("2026-06", 81735, 2645, 79090, "2026-05-20〜2026-06-18"),
    ("2026-07", 50990, 1648, 49342, "2026-06-20〜2026-07-19"),
    ("2026-08", 49440, 1598, 47842, "2026-07-20〜2026-08-16"),
    ("2026-09", 61240, 1980, 59260, "2026-08-21〜2026-09-19"),
    # 2026-11-10 利用者が保管先に直接置いた（新しい形式。課税分の手数料と消費税が別に出る）
    ("2026-10", 68700, 2160, 66479, "2026-09-20〜2026-10-18", 61),
    # 2026-12-01 利用者が 09_ に入れた（振込明細-052393698055-20261201のコピー.csv＝振込11月ぶん）
    ("2026-11", 48470, 1526, 46904, "2026-10-24〜2026-11-16", 40),
    # 2026-12-01 利用者が 09_ に入れた（振込明細-052393698055-20261201.csv）。★12/1の振込1回ぶんだけ。
    #   12月の振込明細を月末以降に取り直したら、この行を置き換える（振込月はキーなので1行だけ）
    ("2026-12", 50530, 1563, 48894, "2026-11-20〜2026-11-29", 73),
]

# 振込月 → {利用月: 売上}（振込明細の1件ずつを利用日の月で足したもの。2026-12-01 に読んだ）
USAGE = {
    "2026-09": {"2026-08": 27460, "2026-09": 33780},
    "2026-10": {"2026-09": 27680, "2026-10": 41020},
    "2026-11": {"2026-10": 15250, "2026-11": 33220},
    "2026-12": {"2026-11": 50530},
}
PIVOT = "2026-09"   # この振込月からは使った月で分ける

PERIODS = {"21期": ("2025-09", "2026-08"), "22期": ("2026-09", "2027-08")}


def period_of(ym):
    for p, (lo, hi) in PERIODS.items():
        if lo <= ym <= hi:
            return p
    return None


# ---------------------------------------------------------------------------
# ★2026-12-01 利用者「これ、使った月にかえたほうがいいね」→ 22期のAirペイは【使った月（利用日の月）】。
#   範囲は十三里屋とほかの4店の22期（利用者の選択）。21期は振込月のまま。
#   振込明細には1件ごとの手数料が無いので、1回の振込月ぶんの手数料を【利用日の月ごとの売上の割合】で分ける
#   （円未満は切り捨て、余りは売上がいちばん多い月へ）。
#   境目：2026年9月に振り込まれた分のうち8月に使った分は【21期の8月】に足す（利用者の選択）。
#   ★使った月 M は、M より後の月に使った分を含む振込明細が届くまで入れない（月末の利用がまだ振り込まれていないかもしれないため）。
def split_by_use(amount, usage):
    """amount を usage {利用月: 売上} の割合で分ける。合計は amount と1円もずれない"""
    total = sum(usage.values())
    out = {m: amount * s // total for m, s in usage.items()}
    big = max(usage, key=lambda m: usage[m])
    out[big] += amount - sum(out.values())
    return out


def _alloc():
    """{利用月: [手数料, 税, 振込月リスト]}（PIVOT 以降の振込を使った月へ）"""
    out = {}
    for ym, sales, fee, pay, used, *tx in DATA:
        if ym < PIVOT:
            continue
        tax = tx[0] if tx else 0
        assert sales - fee - tax == pay, f"{ym}: 売上{sales:,}−手数料{fee:,}−税{tax:,}≠振込{pay:,}"
        u = USAGE[ym]
        assert sum(u.values()) == sales, f"{ym}: 利用月ごとの売上の合計が売上合計と合わない"
        f, t = split_by_use(fee, u), split_by_use(tax, u) if tax else {}
        for m in u:
            a = out.setdefault(m, [0, 0, []])
            a[0] += f[m]; a[1] += t.get(m, 0); a[2].append(ym)
    return out


def _complete(m):
    """使った月 m より後の月に使った分を含む振込があるか"""
    return any(um > m for ym in USAGE for um in USAGE[ym])


def rows(period="21期"):
    """(タブ, PL行, 月, 税抜, 消費税, 取引先, 出どころ, メモ)。
    21期は振込月（PIVOT より前の振込）＋境目の8月利用分。22期は使った月。"""
    al = _alloc()
    for ym, sales, fee, pay, used, *tx in DATA:
        if ym >= PIVOT or period_of(ym) != period:
            continue
        tax = tx[0] if tx else 0
        assert sales - fee - tax == pay, f"{ym}: 売上{sales:,}−手数料{fee:,}−税{tax:,}≠振込{pay:,}"
        extra = al.get(ym, [0, 0, []]) if period == "21期" else [0, 0, []]
        yield (TAB, ROW, f"{int(ym[5:])}月", fee + extra[0], tax + extra[1], "Airペイ（リクルート）",
               SRC.format(period=period, ym=ym.replace("-", "")),
               f"振込明細の売上手数料。振込{ym}（月3回）・利用{used}・売上{sales:,}"
               + (f"＋{'・'.join(extra[2])}振込のうち{ym[5:]}月に使った分{extra[0]:,}（使った月で按分・2026-12-01）"
                  if extra[0] else ""))
    if period == "22期":
        for m, (f, t, yms) in sorted(al.items()):
            if period_of(m) != "22期" or not _complete(m):
                continue
            yield (TAB, ROW, f"{int(m[5:])}月", f, t, "Airペイ（リクルート）",
                   SRC.format(period="22期", ym="・".join(y.replace("-", "") for y in yms)),
                   f"使った月 {m} の売上手数料（振込{'・'.join(yms)}の手数料を利用日の月ごとの売上の割合で分けた）"
                   + (f"・課税分の消費税{t:,}" if t else ""))


def hold_rows(period="22期"):
    """使った月の分の振込がまだそろっていない月"""
    if period != "22期":
        return
    for m, (f, t, yms) in sorted(_alloc().items()):
        if period_of(m) == "22期" and not _complete(m):
            yield (f"{int(m[5:])}月", TAB, f"支払手数料（AirPay）（使った月 {m}・ここまで {f:,}）",
                   "Airペイは使った月で入れる（利用者 2026-12-01）。この月の月末に使った分が入る振込明細がまだ無いので入れない")



def parse(path):
    """振込明細CSVを読んで DATA の1行を返す。"""
    raw = open(path, "rb").read()
    try:
        text = raw.decode("cp932")
    except UnicodeDecodeError:
        text = raw.decode("utf-8-sig")
    rs = list(csv.reader(io.StringIO(text)))
    if rs and rs[0] and rs[0][0] == "振込日":
        return _parse_invoice(rs, path)
    i = next(k for k, r in enumerate(rs) if r and r[0].startswith("売上合計"))
    body = [r for r in rs[1:i] if r]
    day = lambda v: "-".join(f"{int(x):0{2 if i else 4}d}" for i, x in enumerate(v.split("/")))
    pays = sorted({day(r[0])[:7] for r in body})
    assert len(pays) == 1, f"{path}: 振込月が {pays}（1ファイル1か月のはず）"
    uses = sorted(day(r[1]) for r in body)
    sales, fee, _tr, pay = (int(x) for x in rs[i + 1][:4])
    assert sum(int(r[5]) for r in body) == sales, f"{path}: 明細の合計が売上合計と合わない"
    return (pays[0], sales, fee, pay, f"{uses[0]}〜{uses[-1]}")


def _parse_invoice(rs, path):
    """2026-11 から届いた形式（明細1件ずつ＋振込日ごとのインボイス）。
    先頭の明細のすぐ下にある最初の集計（売上合計金額〜振込確定金額）が月の合計。
    売上手数料が「課税10%対象（税込）／うち消費税額／非課税」に分かれている。
    返す行: (振込月, 売上, 手数料の税抜＝非課税＋課税−税, 振込金額, 利用範囲, 消費税)"""
    import re
    cells = [[c for c in r if c != ""] for r in rs]     # 集計行はラベルが途中の列にある
    i = next(k for k, c in enumerate(cells) if c and c[0] == "売上合計金額")
    # 明細は最初の集計より上だけ（下のインボイス欄に振込日ごとの明細がもう一度出る）
    body = [r for r in rs[1:i] if r and re.match(r"\d{4}-\d\d-\d\d$", r[0])]
    kv = {}
    for c in cells[i:i + 8]:
        if len(c) >= 2:
            kv[c[0]] = int(c[1].replace(",", ""))
    pays = sorted({r[0][:7] for r in body})
    assert len(pays) == 1, f"{path}: 振込月が {pays}（1ファイル1か月のはず）"
    uses = sorted(r[4] for r in body)
    sales = kv["売上合計金額"]
    assert sum(int(r[8]) for r in body) == sales, f"{path}: 明細の合計が売上合計と合わない"
    tax = kv["うち消費税額"]
    fee = kv["売上手数料（非課税）"] + kv["売上手数料（課税10%対象）"] - tax
    pay = kv["振込確定金額"]
    assert sales - fee - tax - kv["振込手数料"] == pay
    return (pays[0], sales, fee, pay, f"{uses[0]}〜{uses[-1]}", tax)


if __name__ == "__main__":
    if len(sys.argv) > 1:
        for p in sys.argv[1:]:
            print(parse(p))
    else:
        for p in PERIODS:
            for r in rows(p):
                print(p, r[2], f"{r[3]:,}")
