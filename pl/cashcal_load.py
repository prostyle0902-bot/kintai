import csv, glob, os, re, sys, unicodedata, collections
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import bank
DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "bank")
NAMES = {"3351509":"本体","3543920":"横丁","3543939":"焼きたて屋","3546725":"十三里屋",
         "3548060":"タコハイ","3555848":"もも焼き","3556801":"りゅうちゃん","3563077":"ハナ","PayPay":"PayPay"}
def load_all():
    out = []; seen = set()
    for p in sorted(glob.glob(DIR + "/*小見川支店*.csv")):
        a = bank._acct(p)
        if a not in NAMES: continue
        for i, r in enumerate(csv.DictReader(open(p, encoding="utf-8-sig"))):
            k = (a, r["取引日"], r["摘要"], r["出金金額(円)"], r["入金金額(円)"], r["残高(円)"])
            if k in seen: continue
            seen.add(k)
            amt = int(r["入金金額(円)"] or 0) - int(r["出金金額(円)"] or 0)
            out.append(dict(acct=a, date=r["取引日"].replace("/", "-"), raw=r["摘要"].strip(), amt=amt,
                            bal=int(r["残高(円)"] or 0), memo=r["メモ"].strip()))
    for p in sorted(glob.glob(DIR + "/NBG*.csv")):
        for r in csv.DictReader(open(p, encoding="cp932")):
            d = f"{r['操作日(年)']}-{int(r['操作日(月)']):02d}-{int(r['操作日(日)']):02d}"
            k = ("PayPay", d, r["操作時刻(時)"], r["操作時刻(分)"], r["操作時刻(秒)"], r["取引順番号"], r["摘要"], r["残高"])
            if k in seen: continue
            seen.add(k)
            amt = int(r["お預り金額"] or 0) - int(r["お支払金額"] or 0)
            out.append(dict(acct="PayPay", date=d, raw=r["摘要"].strip(), amt=amt, bal=int(r["残高"] or 0),
                            memo=r["メモ"].strip(), t="%02d%02d%02d%s" % (int(r["操作時刻(時)"]), int(r["操作時刻(分)"]), int(r["操作時刻(秒)"]), r["取引順番号"])))
    out.sort(key=lambda x: (x["acct"], x["date"], x.get("t", "")))
    return out
