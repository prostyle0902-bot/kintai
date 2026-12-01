"""資金繰りカレンダーを Google スプレッドシートに書く（cashcal.py --push から呼ぶ）。

タブ
  カレンダー   … 口座（全社 or 各口座）と月を選ぶと、日ごとの入金・出金・残高が出る
  月別まとめ   … 月ごとの入金・出金・月末残高・月中の最低残高（全社）と、口座別の最低残高
  日別残高     … 12/1〜8/31 の毎日の残高。全部 予定一覧 からの数式
  予定一覧     … 入出金の予定1行ずつ。ここを直せば全部のタブに反映される
  設定         … 11/30 の残高、注意ライン、スポット入金の見込み

  手入力       … 利用者が足す予定。ここは書き換えない。計算には予定一覧と両方入る

★初回はタブと書式を作る。毎回、値と数式を書き直す（何度やってもよい）。
  残すもの … 設定の注意ライン、スポット入金の見込み（利用者が変えていたら）、
             カレンダーで選んでいる口座・月・表示する金額、手入力タブ。
"""
import datetime as dt

import push_sheets

DATA_END = 4000          # 予定一覧の行の上限（数式の範囲）
EPOCH = dt.date(1899, 12, 30)


def _serial(d):
    return (d - EPOCH).days


def _rgb(h):
    h = h.lstrip("#")
    return {"red": int(h[0:2], 16) / 255, "green": int(h[2:4], 16) / 255,
            "blue": int(h[4:6], 16) / 255}


def _rng(sid, r0, r1, c0, c1):
    return {"sheetId": sid, "startRowIndex": r0, "endRowIndex": r1,
            "startColumnIndex": c0, "endColumnIndex": c1}


def _fmt(sid, r0, r1, c0, c1, **f):
    cell, fields = {}, []
    if "bold" in f or "fg" in f or "size" in f:
        tf = {}
        if "bold" in f:
            tf["bold"] = f["bold"]; fields.append("userEnteredFormat.textFormat.bold")
        if "fg" in f:
            tf["foregroundColor"] = _rgb(f["fg"])
            fields.append("userEnteredFormat.textFormat.foregroundColor")
        if "size" in f:
            tf["fontSize"] = f["size"]; fields.append("userEnteredFormat.textFormat.fontSize")
        cell["textFormat"] = tf
    if "bg" in f:
        cell["backgroundColor"] = _rgb(f["bg"]); fields.append("userEnteredFormat.backgroundColor")
    if "num" in f:
        p = f["num"]
        t = "TEXT" if p == "@" else ("NUMBER" if "#" in p else "DATE")
        cell["numberFormat"] = {"type": t, "pattern": f["num"]}
        fields.append("userEnteredFormat.numberFormat")
    if "align" in f:
        cell["horizontalAlignment"] = f["align"]
        fields.append("userEnteredFormat.horizontalAlignment")
    if "valign" in f:
        cell["verticalAlignment"] = f["valign"]
        fields.append("userEnteredFormat.verticalAlignment")
    if "wrap" in f:
        cell["wrapStrategy"] = "WRAP"; fields.append("userEnteredFormat.wrapStrategy")
    return {"repeatCell": {"range": _rng(sid, r0, r1, c0, c1),
                           "cell": {"userEnteredFormat": cell}, "fields": ",".join(fields)}}


def _width(sid, c0, c1, px):
    return {"updateDimensionProperties": {
        "range": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": c0, "endIndex": c1},
        "properties": {"pixelSize": px}, "fields": "pixelSize"}}


def _cf(sid, rngs, formula, bg=None, fg=None, bold=None):
    fmt = {}
    if bg:
        fmt["backgroundColor"] = _rgb(bg)
    if fg or bold:
        fmt["textFormat"] = {}
        if fg:
            fmt["textFormat"]["foregroundColor"] = _rgb(fg)
        if bold:
            fmt["textFormat"]["bold"] = True
    return {"addConditionalFormatRule": {"index": 0, "rule": {
        "ranges": rngs, "booleanRule": {
            "condition": {"type": "CUSTOM_FORMULA", "values": [{"userEnteredValue": formula}]},
            "format": fmt}}}}


TABS = [("カレンダー", 100), ("月別まとめ", 200), ("日別残高", 300), ("予定一覧", 400),
        ("手入力", 450), ("設定", 500)]
MANUAL_END = 500
NUM = '#,##0;-#,##0;""'
NUM0 = "#,##0"
BLUE = "#0000FF"
HEAD = "#1F3864"


def _plan_rows(rows):
    import cashcal
    out = []
    for d, a, name, kind, amt, why in rows:
        if name == cashcal.SPOT_NAME:
            inc = "=設定!$C$17"
        else:
            inc = amt if amt > 0 else ""
        out.append([_serial(d), cashcal.NAME[a], name, inc, -amt if amt < 0 else "", kind, why,
                    ""])
    return out


def _setting_values(op, keep=None):
    import cashcal
    n = len(cashcal.ACCTS)
    keep = keep or {}
    warn = {"3351509": 2000000, "PayPay": 300000}
    v = [["資金繰りカレンダーの設定", "", "", "", ""],
         ["青い字の数字は変えてかまいません。変えるとカレンダー・月別まとめ・日別残高がすべて計算し直されます。",
          "", "", "", ""],
         ["口座", "呼び名", "11/30の残高", "残高の日付", "注意ライン（これを下回ったら赤）"]]
    for a, name in cashcal.ACCTS:
        bal, d = op[a]
        label = f"千葉銀行 小見川支店 {a}" if a != "PayPay" else "PayPay銀行"
        v.append([label, name, bal, d.replace("-", "/"), keep.get(name, warn.get(a, 100000))])
    v.append(["全社（口座の合計）", "全社", f"=SUM(C4:C{3 + n})", "", keep.get("全社", 5000000)])
    v += [["", "", "", "", ""]] * 3
    v.append(["スポット入金の見込み（本体・月あたり）", "", keep.get("spot"), keep.get("spot_auto"),
              "← 右は過去12か月の平均（自動）"])
    v.append(["銀行明細の実績はこの日まで", "", keep.get("actual_end"), "", ""])
    return v


def _explain():
    return [
        ["予定の作り方"],
        ["1. 2026年9〜11月のうち2か月以上ある出入りは毎月の定例として入れた。金額は3か月の平均。日付はいつもの日。"],
        ["   売上の入金のように月で波があるものは、前年同月の実績に伸び率（直近3か月÷前年の同じ3か月）を掛けた。"],
        ["2. 直近で1回以下の支払いは、前年同月にあれば同じ日・同じ額で入れた（消費税の中間納付、年数回の支払いなど）。"],
        ["3. 毎月は来ない入金（工事代金など）は1件ずつは入れず、上の「スポット入金の見込み」1行にまとめて月末に置いた。"],
        ["   0にすると一番固い見方になる。積立からの戻しは入れていない。"],
        ["4. 借り換え（借入と同じ月の大口返済）は外した。"],
        ["5. 12/10 の振込は、振込一覧「10月」タブの10日払いの合計（4,101,557円）に置き換えた。"],
        ["6. 土日祝・年末年始（12/31〜1/3）に当たる日は翌営業日にずらした。"],
        ["7. 口座どうしの移動は、店の口座に残った分を20日と月末に本体へ、PayPay銀行の支払いに足りない分を支払い日に本体から移す想定。"],
        ["   種類「口座間移動」の行は全社の合計に入らない（口座別で見るときだけ使う）。"],
        ["8. 銀行明細がそろった月は「実績」（明細の行そのまま）、その先は「予定」。新しい明細が届くたびに作り直す。"],
        ["9. 予定一覧は作り直すたびに書き換わる。足したい予定・直したい差額は「手入力」タブに書く（作り直しても消えない）。"],
        ["   例：臨時の入金があるなら入金に、予定より多く払うなら出金に差額を書く。口座は呼び名（本体・横丁など）で書く。"],
    ]


def push(sid, rows, op):
    from googleapiclient.discovery import build
    import cashcal
    svc = build("sheets", "v4", credentials=push_sheets._creds(), cache_discovery=False)
    ss = svc.spreadsheets()
    meta = ss.get(spreadsheetId=sid, fields="sheets.properties").execute()
    titles = {s["properties"]["title"]: s["properties"]["sheetId"] for s in meta["sheets"]}
    plan = _plan_rows(rows)
    n_acct = len(cashcal.ACCTS)
    created = "カレンダー" not in titles
    manual_new = created or "手入力" not in titles
    keep = {} if created else _read_keep(ss, sid)
    if not created:
        if manual_new:
            ss.batchUpdate(spreadsheetId=sid, body={"requests": [{"addSheet": {"properties": {
                "sheetId": 450, "title": "手入力", "index": 4,
                "gridProperties": {"rowCount": MANUAL_END + 10, "columnCount": 10}}}}]}).execute()
        for rg in (f"予定一覧!A2:H{DATA_END}", "日別残高!A1:N400", "月別まとめ!A1:K40", "設定!A1:E80"):
            ss.values().clear(spreadsheetId=sid, range=rg).execute()
    if created:
        _create_tabs(ss, sid, meta)
    _write(ss, sid, rows, op, keep, plan, n_acct, created, manual_new)


def _read_keep(ss, sid):
    """作り直しても残す値（利用者が変えられる欄）。"""
    def num(v):
        v = str(v).replace(",", "").replace("¥", "").strip()
        try:
            return int(float(v))
        except ValueError:
            return None
    got = ss.values().batchGet(spreadsheetId=sid, ranges=["設定!A1:E20", "カレンダー!C3:C4",
                                                          "カレンダー!C35"]).execute()["valueRanges"]
    st = got[0].get("values", [])
    keep = {}
    for r in st[3:13]:
        if len(r) >= 5 and num(r[4]) is not None:
            keep[r[1]] = num(r[4])
    sp = st[16] if len(st) > 16 else []
    user = num(sp[2]) if len(sp) > 2 else None
    auto = num(sp[3]) if len(sp) > 3 else None
    if user is not None and auto is not None and user != auto:
        keep["spot_user"] = user           # 利用者が変えた値は残す
    return keep


def _create_tabs(ss, sid, meta):
    first_sid = meta["sheets"][0]["properties"]["sheetId"]
    reqs = [{"updateSpreadsheetProperties": {
        "properties": {"locale": "ja_JP", "timeZone": "Asia/Tokyo",
                       "defaultFormat": {"textFormat": {"fontFamily": "Arial"}}},
        "fields": "locale,timeZone,defaultFormat.textFormat.fontFamily"}}]
    for i, (t, tid) in enumerate(TABS):
        reqs.append({"addSheet": {"properties": {
            "sheetId": tid, "title": t, "index": i,
            "gridProperties": {"rowCount": DATA_END + 10 if t == "予定一覧" else 320,
                               "columnCount": 20}}}})
    reqs.append({"deleteSheet": {"sheetId": first_sid}})
    ss.batchUpdate(spreadsheetId=sid, body={"requests": reqs}).execute()


def _write(ss, sid, rows, op, keep, plan, n_acct, created, manual_new):
    import cashcal

    names = [n for _, n in cashcal.ACCTS]
    days = []
    d = cashcal.START
    while d <= cashcal.END:
        days.append(d); d += dt.timedelta(days=1)
    months = cashcal.ALL_MONTHS
    mlabels = [f"{m[:4]}年{int(m[5:])}月" for m in months]
    data = []

    # ---- 設定
    auto = cashcal.spot_average(cashcal.load())
    m0 = cashcal.M0
    if cashcal.ACTUAL_MONTHS:
        y, m = int(m0[:4]), int(m0[5:])
        actual_end = f"=EOMONTH(DATE({y},{m},1),0)"
    else:
        actual_end = "=DATE(2026,11,30)"
    keep = dict(keep, spot=keep.get("spot_user", auto), spot_auto=auto, actual_end=actual_end)
    sv = _setting_values(op, keep)
    data.append({"range": "設定!A1", "values": sv})
    data.append({"range": "設定!A20", "values": [["月の一覧（カレンダーの選択肢）", "", "月の初日"]] + [
        [lab, "", f"=DATE({m[:4]},{int(m[5:])},1)"] for lab, m in zip(mlabels, months)]})
    data.append({"range": "設定!A32", "values": _explain()})

    # ---- 予定一覧
    data.append({"range": "予定一覧!A1", "values": [
        ["日付", "口座", "内容", "入金", "出金", "種類", "根拠", "メモ"]] + plan})

    # ---- 日別残高
    L = "予定一覧!"
    end = DATA_END
    A, B, D, E, F = (f"{L}$A$2:$A${end}", f"{L}$B$2:$B${end}", f"{L}$D$2:$D${end}",
                     f"{L}$E$2:$E${end}", f"{L}$F$2:$F${end}")
    MA, MB, MD, ME, MF = (f"手入力!$A$2:$A${MANUAL_END}", f"手入力!$B$2:$B${MANUAL_END}",
                          f"手入力!$D$2:$D${MANUAL_END}", f"手入力!$E$2:$E${MANUAL_END}",
                          f"手入力!$F$2:$F${MANUAL_END}")

    def all_(col, x):          # 全社（口座間移動を除く）
        a, m = (D, MD) if col == "in" else (E, ME)
        return f'SUMIFS({a},{A},{x},{F},"<>口座間移動")+SUMIFS({m},{MA},{x},{MF},"<>口座間移動")'

    def acc(col, x, who):      # 口座別
        a, m = (D, MD) if col == "in" else (E, ME)
        return f"SUMIFS({a},{A},{x},{B},{who})+SUMIFS({m},{MA},{x},{MB},{who})"

    head = ["日付", "曜日", "全社の入金", "全社の出金", "全社"] + names
    warn_row = ["注意ライン", "", "", "", "=設定!$E$13"] + [
        f"=INDEX(設定!$E$4:$E$12,MATCH({chr(70 + i)}$1,設定!$B$4:$B$12,0))" for i in range(n_acct)]
    open_row = ["=DATE(2026,11,30)", "11/30の残高", "", "", "=設定!$C$13"] + [
        f"=INDEX(設定!$C$4:$C$12,MATCH({chr(70 + i)}$1,設定!$B$4:$B$12,0))" for i in range(n_acct)]
    body = [head, warn_row, open_row]
    for k, d in enumerate(days):
        r = 4 + k
        row = [_serial(d), f'=TEXT(A{r},"ddd")',
               f"={all_('in', f'$A{r}')}", f"={all_('out', f'$A{r}')}",
               f"=E{r - 1}+C{r}-D{r}"]
        for i in range(n_acct):
            c = chr(70 + i)
            row.append(f"={c}{r - 1}+{acc('in', f'$A{r}', f'{c}$1')}-({acc('out', f'$A{r}', f'{c}$1')})")
        body.append(row)
    last_day_row = 3 + len(days)
    data.append({"range": "日別残高!A1", "values": body})

    # ---- 月別まとめ
    DA = f"日別残高!$A$4:$A${last_day_row}"
    ms = [["月別まとめ（全社。口座間の移動は数えない）"], [],
          ["月", "月の初日", "月初の残高", "入金", "出金", "差し引き", "月末の残高",
           "月中で一番少ない残高", "その日", "実績/予定"]]
    for k, lab in enumerate(mlabels):
        r = 4 + k
        ms.append([lab, f"=設定!C{21 + k}",
                   f"=IF(ROW()=4,設定!$C$13,G{r - 1})",
                   f'=SUMIFS(日別残高!$C$4:$C${last_day_row},{DA},">="&B{r},{DA},"<="&EOMONTH(B{r},0))',
                   f'=SUMIFS(日別残高!$D$4:$D${last_day_row},{DA},">="&B{r},{DA},"<="&EOMONTH(B{r},0))',
                   f"=D{r}-E{r}", f"=C{r}+F{r}",
                   f'=MINIFS(日別残高!$E$4:$E${last_day_row},{DA},">="&B{r},{DA},"<="&EOMONTH(B{r},0))',
                   f'=INDEX(FILTER({DA},{DA}>=B{r},{DA}<=EOMONTH(B{r},0),日別残高!$E$4:$E${last_day_row}=H{r}),1)',
                   f'=IF(EOMONTH(B{r},0)<=設定!$C$18,"実績","予定")'])
    tot = 4 + len(months)
    ms.append(["合計", "", "", f"=SUM(D4:D{tot - 1})", f"=SUM(E4:E{tot - 1})",
               f"=SUM(F4:F{tot - 1})", "", f"=MIN(H4:H{tot - 1})", ""])
    r0 = tot + 3
    ms.append([]); ms.append([])
    ms.append(["口座別：月中で一番少ない残高"])
    ms.append(["月", "月の初日"] + names)
    for k, lab in enumerate(mlabels):
        r = r0 + 2 + k
        row = [lab, f"=B{4 + k}"]
        for i in range(n_acct):
            col = chr(70 + i)
            row.append(f'=MINIFS(日別残高!${col}$4:${col}${last_day_row},{DA},">="&$B{r},{DA},"<="&EOMONTH($B{r},0))')
        ms.append(row)
    data.append({"range": "月別まとめ!A1", "values": ms})

    # ---- カレンダー
    view, mon = "$C$3", "$C$4"
    cal = [["資金繰りカレンダー"], [],
           ["", "表示する口座", "全社" if created else None, "", "", "", "", "", "月の初日", f"=INDEX(設定!$C$21:$C$29,MATCH({mon},設定!$A$21:$A$29,0))"],
           ["", "月", mlabels[0] if created else None,
            f'=IF(EOMONTH(J3,0)<=設定!$C$18,"実績（銀行明細）","予定（見込み）")', "", "", "", "",
            "カレンダーの最初の日", "=J3-WEEKDAY(J3,1)+1"],
           ["", "月初の残高", f"=IFERROR(INDEX(日別残高!$E$3:$N${last_day_row},MATCH(J3-1,日別残高!$A$3:$A${last_day_row},0),MATCH({view},日別残高!$E$1:$N$1,0)),\"\")",
            "この月の入金", "=SUM(B11:H11,B15:H15,B19:H19,B23:H23,B27:H27,B31:H31)",
            "この月の出金", "=SUM(B12:H12,B16:H16,B20:H20,B24:H24,B28:H28,B32:H32)", "",
            "注意ライン", f"=INDEX(日別残高!$E$2:$N$2,MATCH({view},日別残高!$E$1:$N$1,0))"],
           ["", "月末の残高", f"=IFERROR(INDEX(日別残高!$E$3:$N${last_day_row},MATCH(EOMONTH(J3,0),日別残高!$A$3:$A${last_day_row},0),MATCH({view},日別残高!$E$1:$N$1,0)),\"\")",
            "一番少ない残高", "=MIN(B13:H13,B17:H17,B21:H21,B25:H25,B29:H29,B33:H33)",
            "その日", f"=IFERROR(INDEX(FILTER(日別残高!$A$4:$A${last_day_row},日別残高!$A$4:$A${last_day_row}>=$J$3,日別残高!$A$4:$A${last_day_row}<=EOMONTH($J$3,0),INDEX(日別残高!$E$4:$N${last_day_row},0,MATCH({view},日別残高!$E$1:$N$1,0))=$E$6),1),\"\")"],
           [], ["", "日", "月", "火", "水", "木", "金", "土"]]
    cal.append([])          # 9行目（空）
    for w in range(6):
        r = 10 + 4 * w
        drow, irow, orow, brow = ["日付"], ["入金"], ["出金"], ["残高"]
        for c in range(7):
            col = chr(66 + c)
            drow.append(f"=$J$4+{7 * w + c}")
            inm = f"MONTH({col}{r})=MONTH($J$3)"
            x = f"{col}{r}"
            irow.append(f'=IF({inm},IF({view}="全社",{all_("in", x)},{acc("in", x, view)}),"")')
            orow.append(f'=IF({inm},IF({view}="全社",{all_("out", x)},{acc("out", x, view)}),"")')
            brow.append(f"=IF({inm},INDEX(日別残高!$E$3:$N${last_day_row},MATCH({col}{r},日別残高!$A$3:$A${last_day_row},0),MATCH({view},日別残高!$E$1:$N$1,0)),\"\")")
        cal += [drow, irow, orow, brow]
    cal.append([])
    cal.append(["", "この月の予定（金額がこれ以上のもの）", 100000 if created else None])
    cal.append(["", "日付", "口座", "内容", "入金", "出金", "種類"])
    stack = f"{{{L}A2:F{end};手入力!A2:F{MANUAL_END}}}"
    cal.append(["", f'=LET(d,{stack},IFERROR(SORT(FILTER(d,INDEX(d,,1)>=$J$3,INDEX(d,,1)<=EOMONTH($J$3,0),'
                f'(INDEX(d,,4)>=$C$35)+(INDEX(d,,5)>=$C$35),'
                f'IF({view}="全社",INDEX(d,,6)<>"口座間移動",INDEX(d,,2)={view})),1,TRUE),"この月の予定はありません"))'])
    data.append({"range": "カレンダー!A1", "values": cal})

    ss.values().batchUpdate(spreadsheetId=sid, body={
        "valueInputOption": "USER_ENTERED", "data": data}).execute()

    # ---- 書式
    C, M, DB, P, MN, S = (t[1] for t in TABS)
    nplan = len(plan)
    R = []
    # 設定
    R += [_fmt(S, 0, 1, 0, 5, bold=True, size=14),
          _fmt(S, 2, 3, 0, 5, bold=True, bg=HEAD, fg="#FFFFFF"),
          _fmt(S, 3, 13, 2, 3, num=NUM0, fg=BLUE),
          _fmt(S, 3, 13, 4, 5, num=NUM0, fg=BLUE),
          _fmt(S, 12, 13, 0, 5, bold=True), _fmt(S, 12, 13, 2, 3, fg="#000000"),
          _fmt(S, 16, 17, 0, 1, bold=True), _fmt(S, 16, 17, 2, 3, num=NUM0, fg=BLUE, bg="#FFF2CC"),
          _fmt(S, 19, 20, 0, 3, bold=True), _fmt(S, 20, 29, 2, 3, num="yyyy/mm/dd"),
          _fmt(S, 31, 32, 0, 1, bold=True),
          _width(S, 0, 1, 300), _width(S, 1, 2, 110), _width(S, 2, 5, 150)]
    R.append({"updateCells": {"rows": [{"values": [{"note":
        "過去12か月（2025年12月〜2026年11月）に本体へ入った、毎月は来ない入金の平均。"
        "毎月この額が月末に入る想定。固く見るなら0や半分にする。"}]}],
        "fields": "note", "start": {"sheetId": S, "rowIndex": 16, "columnIndex": 2}}})
    R.append({"updateCells": {"rows": [{"values": [{"note":
        "出典: 千葉銀行・PayPay銀行の入出金明細CSV（各口座の11月の最後の行の残高）"}]}],
        "fields": "note", "start": {"sheetId": S, "rowIndex": 2, "columnIndex": 2}}})
    # 予定一覧
    R += [_fmt(P, 0, 1, 0, 8, bold=True, bg=HEAD, fg="#FFFFFF"),
          _fmt(P, 1, end, 0, 1, num="yyyy/mm/dd(ddd)"),
          _fmt(P, 1, end, 3, 5, num=NUM),
          _fmt(P, 1, end, 3, 4, fg="#006100"), _fmt(P, 1, end, 4, 5, fg="#C00000"),
          _width(P, 0, 1, 120), _width(P, 1, 2, 100), _width(P, 2, 3, 300),
          _width(P, 3, 5, 100), _width(P, 5, 6, 120), _width(P, 6, 7, 330), _width(P, 7, 8, 200),
          {"updateSheetProperties": {"properties": {"sheetId": P, "gridProperties": {"frozenRowCount": 1}},
                                     "fields": "gridProperties.frozenRowCount"}},
          {"setBasicFilter": {"filter": {"range": _rng(P, 0, end, 0, 8)}}}]
    R.append({"updateCells": {"rows": [{"values": [{"note":
        "出典: 千葉銀行（小見川支店 8口座）・PayPay銀行の入出金明細CSV 2025年9月〜2026年11月、"
        "振込一覧（10月タブ）。作り方は設定タブの下に書いてある。"}]}],
        "fields": "note", "start": {"sheetId": P, "rowIndex": 0, "columnIndex": 0}}})
    # 日別残高
    nd = last_day_row
    R += [_fmt(DB, 0, 1, 0, 5 + n_acct, bold=True, bg=HEAD, fg="#FFFFFF", align="CENTER"),
          _fmt(DB, 1, 2, 0, 5 + n_acct, fg=BLUE, num=NUM0, bg="#F2F2F2"),
          _fmt(DB, 2, 3, 0, 5 + n_acct, bold=True, num=NUM0),
          _fmt(DB, 2, nd, 0, 1, num="yyyy/mm/dd"),
          _fmt(DB, 3, nd, 2, 4, num=NUM), _fmt(DB, 3, nd, 4, 5 + n_acct, num=NUM0),
          _fmt(DB, 1, 2, 4, 5 + n_acct, fg="#000000"),
          _fmt(DB, 3, nd, 4, 5, bold=True),
          _width(DB, 0, 1, 100), _width(DB, 1, 2, 45), _width(DB, 2, 5 + n_acct, 105),
          {"updateSheetProperties": {"properties": {"sheetId": DB, "gridProperties": {
              "frozenRowCount": 3, "frozenColumnCount": 2}},
              "fields": "gridProperties.frozenRowCount,gridProperties.frozenColumnCount"}},
          _cf(DB, [_rng(DB, 3, nd, 4, 5 + n_acct)], "=E4<E$2", bg="#FCE4D6"),
          _cf(DB, [_rng(DB, 3, nd, 4, 5 + n_acct)], "=E4<0", bg="#F4CCCC", fg="#C00000", bold=True),
          _cf(DB, [_rng(DB, 3, nd, 0, 2)], '=OR($B4="土",$B4="日")', fg="#808080")]
    # 月別まとめ
    nm = len(months)
    R += [_fmt(M, 0, 1, 0, 9, bold=True, size=14),
          _fmt(M, 2, 3, 0, 9, bold=True, bg=HEAD, fg="#FFFFFF", align="CENTER"),
          _fmt(M, 3, 4 + nm, 1, 2, num="yyyy/mm/dd"),
          _fmt(M, 3, 4 + nm, 2, 8, num=NUM0), _fmt(M, 3, 4 + nm, 8, 9, num="m/d(ddd)"),
          _fmt(M, 3 + nm, 4 + nm, 0, 9, bold=True, bg="#F2F2F2"),
          _fmt(M, r0 - 1, r0, 0, 1, bold=True),
          _fmt(M, r0, r0 + 1, 0, 2 + n_acct, bold=True, bg=HEAD, fg="#FFFFFF", align="CENTER"),
          _fmt(M, r0 + 1, r0 + 1 + nm, 1, 2, num="yyyy/mm/dd"),
          _fmt(M, r0 + 1, r0 + 1 + nm, 2, 2 + n_acct, num=NUM0),
          _width(M, 0, 1, 110), _width(M, 1, 2, 95), _width(M, 2, 11, 120),
          _cf(M, [_rng(M, 3, 3 + nm, 7, 8)], "=H4<0",
              bg="#F4CCCC", fg="#C00000", bold=True),
          _cf(M, [_rng(M, r0 + 1, r0 + 1 + nm, 2, 2 + n_acct)], f"=C{r0 + 2}<0",
              bg="#F4CCCC", fg="#C00000", bold=True),
          _cf(M, [_rng(M, 3, 3 + nm, 5, 6)], "=F4<0", fg="#C00000")]
    # 全社の残高の折れ線（日別残高から）
    R.append({"addChart": {"chart": {"spec": {
        "title": "全社の残高（日ごと）", "basicChart": {
            "chartType": "LINE", "legendPosition": "NO_LEGEND", "headerCount": 0,
            "domains": [{"domain": {"sourceRange": {"sources": [_rng(DB, 2, nd, 0, 1)]}}}],
            "series": [{"series": {"sourceRange": {"sources": [_rng(DB, 2, nd, 4, 5)]}},
                        "targetAxis": "LEFT_AXIS"}]}},
        "position": {"overlayPosition": {"anchorCell": {"sheetId": M, "rowIndex": r0 + nm + 3,
                                                        "columnIndex": 0},
                                         "widthPixels": 900, "heightPixels": 320}}}}})
    # カレンダー
    R += [_fmt(C, 0, 1, 0, 8, bold=True, size=16),
          _fmt(C, 2, 4, 1, 2, bold=True), _fmt(C, 2, 4, 2, 3, bold=True, bg="#FFF2CC", fg=BLUE),
          _fmt(C, 4, 6, 1, 2, bold=True), _fmt(C, 4, 6, 3, 4, bold=True), _fmt(C, 4, 6, 5, 6, bold=True),
          _fmt(C, 4, 6, 2, 3, num=NUM0), _fmt(C, 4, 6, 4, 5, num=NUM0),
          _fmt(C, 4, 5, 6, 7, num=NUM0), _fmt(C, 5, 6, 6, 7, num="m/d(ddd)"),
          _fmt(C, 2, 6, 8, 9, fg="#808080"), _fmt(C, 2, 4, 9, 10, num="yyyy/mm/dd", fg="#808080"),
          _fmt(C, 4, 5, 9, 10, num=NUM0, fg="#808080"),
          _fmt(C, 7, 8, 1, 8, bold=True, bg=HEAD, fg="#FFFFFF", align="CENTER"),
          _fmt(C, 7, 8, 1, 2, fg="#FF9999"), _fmt(C, 7, 8, 7, 8, fg="#99CCFF"),
          _width(C, 0, 1, 50), _width(C, 1, 8, 118), _width(C, 8, 9, 140), _width(C, 9, 10, 110),
          _fmt(C, 34, 35, 1, 2, bold=True), _fmt(C, 34, 35, 2, 3, num=NUM0, fg=BLUE, bg="#FFF2CC"),
          _fmt(C, 35, 36, 1, 7, bold=True, bg=HEAD, fg="#FFFFFF"),
          _fmt(C, 36, 600, 1, 2, num="m/d(ddd)"), _fmt(C, 36, 600, 4, 6, num=NUM)]
    for w in range(6):
        r = 9 + 4 * w      # 0-based の日付行
        R += [_fmt(C, r, r + 1, 0, 8, bold=True, num="d", bg="#F2F2F2", align="LEFT"),
              _fmt(C, r, r + 1, 0, 1, num="@", fg="#808080"),
              _fmt(C, r + 1, r + 2, 1, 8, num=NUM, fg="#006100"),
              _fmt(C, r + 2, r + 3, 1, 8, num=NUM, fg="#C00000"),
              _fmt(C, r + 3, r + 4, 1, 8, num=NUM0, bold=True),
              _fmt(C, r + 1, r + 4, 0, 1, fg="#808080"),
              {"updateBorders": {"range": _rng(C, r, r + 4, 1, 8),
                                 "top": {"style": "SOLID", "colorStyle": {"rgbColor": _rgb("#BFBFBF")}},
                                 "bottom": {"style": "SOLID", "colorStyle": {"rgbColor": _rgb("#BFBFBF")}},
                                 "innerVertical": {"style": "SOLID", "colorStyle": {"rgbColor": _rgb("#D9D9D9")}},
                                 "left": {"style": "SOLID", "colorStyle": {"rgbColor": _rgb("#BFBFBF")}},
                                 "right": {"style": "SOLID", "colorStyle": {"rgbColor": _rgb("#BFBFBF")}}}}]
    days_r = [_rng(C, 9 + 4 * w, 10 + 4 * w, 1, 8) for w in range(6)]
    bal_r = [_rng(C, 12 + 4 * w, 13 + 4 * w, 1, 8) for w in range(6)]
    R += [_cf(C, days_r, "=MONTH(B10)<>MONTH($J$3)", fg="#BFBFBF", bg="#FFFFFF"),
          _cf(C, days_r, "=B10=TODAY()", bg="#FFF2CC"),
          _cf(C, bal_r, '=AND(B13<>"",B13<$J$5)', bg="#FCE4D6"),
          _cf(C, bal_r, '=AND(B13<>"",B13<0)', bg="#F4CCCC", fg="#C00000", bold=True),
          _cf(C, [_rng(C, 5, 6, 4, 5)], "=E6<$J$5", bg="#FCE4D6", fg="#C00000", bold=True)]
    R_always = [
        _fmt(S, 16, 17, 3, 4, num=NUM0, fg="#808080"), _fmt(S, 16, 17, 4, 5, fg="#808080"),
        _fmt(S, 17, 18, 0, 1, bold=True), _fmt(S, 17, 18, 2, 3, num="yyyy/mm/dd"),
        _fmt(M, 2, 3, 9, 10, bold=True, bg=HEAD, fg="#FFFFFF", align="CENTER"),
        _fmt(M, 3, 3 + nm, 9, 10, align="CENTER"),
        _fmt(C, 3, 4, 3, 6, bold=True, fg="#7F6000"),
        _fmt(P, 1, end, 0, 1, num="yyyy/mm/dd(ddd)"), _fmt(P, 1, end, 3, 5, num=NUM)]
    R += R_always
    R.append({"setDataValidation": {"range": _rng(C, 2, 3, 2, 3), "rule": {
        "condition": {"type": "ONE_OF_LIST",
                      "values": [{"userEnteredValue": v} for v in ["全社"] + names]},
        "strict": True, "showCustomUi": True}}})
    R.append({"setDataValidation": {"range": _rng(C, 3, 4, 2, 3), "rule": {
        "condition": {"type": "ONE_OF_LIST",
                      "values": [{"userEnteredValue": v} for v in mlabels]},
        "strict": True, "showCustomUi": True}}})
    R.append({"updateSheetProperties": {"properties": {"sheetId": C, "gridProperties": {
        "hideGridlines": True}}, "fields": "gridProperties.hideGridlines"}})
    if not created:
        R = R_always
    if manual_new:
        R += _manual_formats(MN)
    ss.batchUpdate(spreadsheetId=sid, body={"requests": R}).execute()
    print(f"予定一覧 {nplan}行（実績 {cashcal.ACTUAL_MONTHS or 'なし'}）を書き込みました")


def _manual_formats(MN):
    names_note = ("利用者が足す予定。作り直しても消えない。日付・口座（本体・PayPay銀行・横丁など呼び名）・"
                  "内容・入金か出金・種類を書く。予定一覧の金額を直したいときは、ここに差額を書く。"
                  "種類を「口座間移動」にすると全社の合計には入らない。")
    return [
        {"updateCells": {"rows": [{"values": [{"userEnteredValue": {"stringValue": v}} for v in
                                              ["日付", "口座", "内容", "入金", "出金", "種類", "メモ"]]}],
                         "fields": "userEnteredValue", "start": {"sheetId": MN, "rowIndex": 0, "columnIndex": 0}}},
        {"updateCells": {"rows": [{"values": [{"note": names_note}]}], "fields": "note",
                         "start": {"sheetId": MN, "rowIndex": 0, "columnIndex": 0}}},
        _fmt(MN, 0, 1, 0, 7, bold=True, bg=HEAD, fg="#FFFFFF"),
        _fmt(MN, 1, MANUAL_END, 0, 1, num="yyyy/mm/dd(ddd)"),
        _fmt(MN, 1, MANUAL_END, 3, 5, num=NUM0, fg=BLUE),
        _width(MN, 0, 1, 120), _width(MN, 1, 2, 100), _width(MN, 2, 3, 300),
        _width(MN, 3, 5, 100), _width(MN, 5, 6, 120), _width(MN, 6, 7, 300),
        {"updateSheetProperties": {"properties": {"sheetId": MN, "gridProperties": {"frozenRowCount": 1}},
                                   "fields": "gridProperties.frozenRowCount"}},
        {"setDataValidation": {"range": _rng(MN, 1, MANUAL_END, 1, 2), "rule": {
            "condition": {"type": "ONE_OF_LIST", "values": [{"userEnteredValue": v} for v in
                ["本体", "PayPay銀行", "横丁", "焼きたて屋", "十三里屋", "タコハイ", "もも焼き",
                 "りゅうちゃん", "ハナ"]]}, "strict": True, "showCustomUi": True}}},
    ]
