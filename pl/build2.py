#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""損益計算書 21期テスト版 v2 — 共通行＋既存スプシ由来の取引先別行"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import sales

TABS = ["りゅうちゃん", "もも焼きJAPAN", "韓国酒場ハナ", "さわら十三里屋",
        "タコとハイボール", "焼きたて屋", "神栖横丁", "鳥害対策課", "業務課", "本部"]
# 共通行を使わないタブ（既存スプシの構成がまったく違うため専用行のみ）
NO_COMMON = {"本部"}
MONTHS = ["9月","10月","11月","12月","1月","2月","3月","4月","5月","6月","7月","8月"]
MCOL = {m: get_column_letter(3 + i) for i, m in enumerate(MONTHS)}

SEC, IN, FM = "SEC", "IN", "FM"

# 表示書式。マイナスは赤字（利用者指示 2026-08-20）
NUMFMT = "#,##0;[Red]-#,##0"
PCTFMT = "0.0%;[Red]-0.0%"

# 期の表記。new_wb(period=...) で切り替える
PERIODS = {"21期": "21期（2025.9〜2026.8）", "22期": "22期（2026.9〜2027.8）"}
PERIOD = "21期"

# ---- 共通レイアウト（仕様【1】） ----
COMMON_COGS = ["仕入（鹿島食品8%）","仕入（鹿島食品10%）","仕入（藤原ストア）","仕入（平洋酒店）",
               "仕入（六角堂）","仕入（freeeカード）","仕入（現金・米）","仕入（ネット食材）",
               "仕入（やまなか）","仕入（その他）"]
# 会議費は接待交際費のすぐ下。1件5,000円以下の飲食費をここへ回す（利用者指示 2026-08-22）
COMMON_SGA = ["人件費（店長）","人件費（アルバイト）","法定福利費","旅費・交通費","接待交際費","会議費",
              "広告宣伝費（共通宣伝費）","地代家賃（賃料）","地代家賃（駐車場利用料）","共益費",
              "水道光熱費（電気料金）","水道光熱費（水道料金）","水道光熱費（ガス料金）","通信費",
              "消耗品費（freeeカード）","消耗品費","租税公課","減価償却費","保険料",
              "支払手数料（AirPay）","支払手数料（AirPayQR）","警備費","雑費","その他経費"]

# ---- 既存スプシ由来の店舗別 追加行 ----
EXTRA_COGS = {
 # 3件とも既存21期PLにあるのを写した（2026-08-21）
 # 仕入（東総食肉）は 2026-09-01 新設（利用者指示「竜ちゃんに作成」）。
 # 2509月の請求書に「大衆酒場」あて 国産豚肩ロースブロック 4,197（8%）があった
 "りゅうちゃん": ["仕入（鹿島食品）","仕入（東総食肉）","仕入（藤原ストアー値引き）","仕入（現金）"],
 # 仕入（新場水産）は 2026-08-21 新設（利用者指示「その他の下に」＝仕入（その他）の下）
 # 仕入（お米）は 2026-08-22 新設。ヒラノ　タカシへの振込＝もも焼きで買っている
 # お米（利用者確認）。軽減8%。norow.py 参照
 "もも焼きJAPAN": ["仕入（新場水産）",
              "仕入（鹿島食品）","仕入（山食)","仕入（鈴喜）","仕入（日本食研）",
              "仕入（東京さえき）","仕入（京兼醸造）","仕入（東総食肉）",
              "仕入（お米）","仕入（現金）"],
 "韓国酒場ハナ": ["仕入（鹿島食品）","仕入（日本食研）","仕入（山中ストアー）","仕入（東総食肉）",
             "仕入（CQREE）","仕入（現金）"],
 "さわら十三里屋": ["仕入（なめファ8％）","仕入（なめファ10％）","仕入（鹿島食品）"],
 # 仕入（フラバーダイニング）は 2026-08-21 新設（利用者指示「その他の下に」）
 "タコとハイボール": ["仕入（フラバーダイニング）",
                "仕入（インフォマート8％）","仕入（インフォマート10％）",
                "仕入（インフォマート利用料）","仕入（鹿島食品）","仕入（日本食研）","仕入（現金）"],
 "焼きたて屋": ["仕入（インフォマート8％）","仕入（インフォマート10％）","仕入（鹿島食品）","仕入（現金）"],
 "神栖横丁": ["仕入（ビーエム）","ALSOK","ウゴーク","クリーズコネクト（ゴミ）","ダスキン",
          # 千葉銀リース（ど冷えもん冷凍自販機）は 2026-12-01 利用者がDriveの22期に直接足した行（ハナのリース料から移した）。
          #   22期だけの行（21期は dropped_cogs で落とす）
          "グリスト清掃業務課","銚子杉野","千葉銀リース","千葉銀リース（ど冷えもん冷凍自販機）","三井住友リース","鹿島食品",
          "東総食肉センター","EMBER","藤本商会本店",
          # アントラーズビアガーデン2026の飲食代。取引先名で行を新設（利用者指示 2026-08-20）
          # 兵庫衛は 2026-09-01 新設（利用者指示「横丁に作成」）。出演代
          "ガキゲン","居酒屋ドリーム","鉄板焼次郎","ツマギアンズ","兵庫衛",
          # 以下5件は既存21期PLにあるのを写した（2026-08-21）。既存の並び順に合わせている
          "鹿島アントラーズ","シオン","ALホーム","セキネネオン","タカギ",
          # 2608月の請求書で新設。アントラーズビアガーデンのギャラ代。
          # ガキゲン〜ツマギアンズ・鹿島アントラーズと同じビアガーデン関係なので同じ区分にした
          "かりすまーず",
          # ※井上防災工事は 2026-09-10 にここへ作ったが、利用者判断 2026-09-11
          #   「点検かな、修繕費で」により EXTRA_SGA の「修繕費」に移した。
          # ※Cqreeはここに作りかけたが、韓国酒場ハナに既に「仕入（CQREE）」行があるので取りやめ
          # スポット（Locoty保守）は 2026-09-01 新設（利用者指示「按分にしましょう」）。
          # 株式会社SPOTのLocoty WEBサポート年間保守料98,000を12か月に割る。inv11.py 参照
          "スポット（Locoty保守）",
          "その他、仕入（小口）"],
 # 外注費（グリーンフィールド）は 2026-09-01 新設（利用者指示「Green Field→鳥害対策」）
 "鳥害対策課": ["仕入（日本鳩対策センター）","外注費（西尾レントオール）",
           "外注費（グリーンフィールド）","外注費（プロエンジニア）",
           "外注費（ロープワーク）","外注費（サンクトラスト）","外注費（SUN-X）",
           # 外注費（クイック）は 2026-10-16 新設（利用者指示「１で」）。産業廃棄物撤去工事（柏市）
           "外注費（クイック）","その他、仕入（小口）"],
 "業務課": ["仕入（ビーエム）","仕入（グローバルクリーン）","仕入（ニッセーデリカ）",
         "仕入（江東微生物研究所）","仕入（ケミカルテクノロジー）","仕入（モノタロウ）",
         "外注費（ロープワーク）","外注費（増田）","外注費（OnebyOne）","外注費（SIBS）",
         "外注費（ライズ）","外注費（ミノアカ）","外注費（SUN-X）","外注費（ピカピカ）",
         "西尾レントオール","総合環境分析","ササモト技研",
         # 小林塗料は 2026-09-02 新設（利用者指示「小林塗料は業務部に作って」）。自動車補修用塗料
         "小林塗料",
         "トヨタファイナンス（燃料）",
         "陸自総合（高速代）","その他、仕入（小口）"],
 # 本部は既存スプシ「本部 損益計算書2025.9~2026.8」の行構成そのまま。
 # セキショウホンダ・ウェイブは既存に行がないため取引先名で新設（利用者指示 2026-08-18）
 "本部": ["JCBカード","三井住友カード","JBQ","TMAP","オニオン新聞","ジョイント","スギヤマ","セコム",
        "プロセミ","ヤマト運輸","椎名環境","テイクアクション","ニッサン","高塚誠","室田石油","SCPN",
        "バイオラボ","千葉銀リース","ジブラルタ生命","NS会議所（上乗せ労災）","帝国データバンク",
        "リコーリース","三井住友リース","徳栄自動車","ネットバンク手数料","五十嵐商会","いいじま",
        "鹿島アントラーズ","青野税理士","商工会費","フォーゲル弁護士事務所","ピープルフォレスト",
        "リヴィン","CCMOコンサルティング","ノベルティハウス","ナビット","ゴルフフロンティア",
        "プルデンシャル生命","オフィスで野菜","クリーンシステム科学研究所","NTTファイナンス",
        "FM鹿島","チムニータウン","ロータリークラブ","ワンオーナー",
        # 廣瀬造園は 2026-09-01 新設（利用者指示「本部に作って」）。草抜き・清掃
        # 出張旅費は 2026-09-01 新設（利用者指示「新しく項目作って」）。
        # 2026/08/12 に本体口座から4人へ振り込んだ7月の出張旅費。norow.py 参照
        # ★イード（JTOPIA）は一度ここに行を作ったが、利用者確認 2026-09-01
        #   「イードは消耗品」で 業務課「消耗品費」へ移したので消した
        "セキショウホンダ","ウェイブ","廣瀬造園","出張旅費","その他"],
}
EXTRA_SGA = {
 "りゅうちゃん": [],
 # 2026-08-22 新設（利用者指示「行を作成して」）。norow.py 参照
 # 外注費（MEG design office）… イベントサポート業務の請求書3枚
 # ★ヒラノ　タカシ は「もも焼きで買ってるお米」（利用者確認 2026-08-22）なので
 #   販管費ではなく売上原価。EXTRA_COGS の「仕入（お米）」に移した。
 "もも焼きJAPAN": ["消耗品費（関彰商事）","その他経費（華まる支払い）",
              "外注費（MEG design office）"],
 "韓国酒場ハナ": ["リース料",
             # 2026-08-22 新設。12月の片野商店67,210は工事費（利用者確認）
             "工事費"],
 "さわら十三里屋": ["リース料（ダスキン）","廃棄物処分","通信費（USEN、Wi-Fi）","その他経費（ロイヤリティ）",
            # 既存21期PLにあるのを写した（2026-08-21）
            "タカギ（Instagramコンサル）",
            # 諸会費は 2026-09-02 新設（利用者指示「お願いします」）。
            # 佐原中央商店会の商店会費と新橋本区の区費。inv03.py が12か月按分で入れる
            "諸会費",
            # 2026-10-08 新設（利用者指示「焼きたて屋と同じ『支払手数料（Softbank）』の行を
            # 21期・22期の両方に作ってください」）。PayPay決済端末（SBペイメント）の手数料。sbpay.py
            "支払手数料（Softbank）",
            # 2026-12-02 新設（利用者指示「小堀設備は修繕費で」）。小堀電気設備のコンセント増設工事。
            # 神栖横丁・業務課と同じ行名
            "修繕費"],
 # 千葉銀リースは 2026-08-21 新設（利用者指示）。店舗口座から毎月定額で落ちているが
 # 既存スプシに受け皿の行が無かった。神栖横丁・本部には元からある行名にそろえた。
 "タコとハイボール": ["消耗品費（関彰商事）","雑費（本部SV巡回活動費）","支払手数料（出前館）",
                "支払手数料（出前館返金）","支払手数料（UberEats）","保険衛生費",
                "千葉銀リース","ロイヤリティ",
                # 2026-08-22 新設（利用者指示「行を作成して」）。norow.py 参照
                "共済掛金（SMBC）"],
 "焼きたて屋": ["ごみ処分費","千葉銀リース","地代家賃（裏プレハブ賃料）","通信費（POSレジ）","通信費（POSレジ利用料）",
          "外注費（現金輸送費）","支払手数料（かめや）","支払手数料（Softbank）","支払手数料（出前館）",
          "支払手数料（出前館返金）","保険衛生費","ロイヤリティ"],
 "神栖横丁": ["通信費（USEN）","通信費（ダゾーン）","通信費（有線ネット）","通信費（郵便関係・その他）",
          "事務消耗品費","諸会費（Amazon会員）",
          # 既存21期PLにあるのを写した（2026-08-21）。共通宣伝費とは別物
          "広告宣伝費（LINE）",
          # 広告宣伝費は 2026-09-02 新設（利用者指示 セキネネオンの差額100,000について「広告宣伝費」）。
          # 看板まわりの宣伝費の受け皿。LINE・共通宣伝費とは別物
          "広告宣伝費",
          # 修繕費は 2026-09-11 新設（利用者判断「点検かな、修繕費で」）。
          # 井上防災工事（消防設備の点検・誘導灯用LEDランプ交換）の受け皿。
          # 業務課にも同名の行があるので行名はそろえてある
          "修繕費",
          # 支払手数料は 2026-12-02 新設（利用者指示「550円は横丁の支払い手数料で」）。
          # 9月分の電気代（地域創生）が10/27に残高不足で落ちず、11/20にスマートビリングサービスから
          # 再請求された時の上乗せ550円（税込）の受け皿
          "支払手数料"],
 # 支払手数料（クレジット決済）は 2026-09-13 新設（利用者指示
 #   「これ、手数料を鳥害対策課に入力欄作成し、入れておいて」）。
 #   カメイ・テン・サービスのお支払計算書（銀行明細/21期/お支払計算書_*.csv）の
 #   加盟店手数料の受け皿。AirPay・AirPayQRとは別系統なので行を分けてある。kamei.py 参照
 # オリコリースは 2026-11-30 新設（利用者指示「鳥害対策に入れて」）。
 #   オリコオートリースのホンダN-VAN（月27,200・60回）。inv22.py 参照
 "鳥害対策課": ["支払手数料（クレジット決済）", "オリコリース"],
 "本部": ["人件費　社長","人件費　純子","法定福利費","消費税","労働保険料","旅費・交通費",
        "広告宣伝費","接待交際費","会議費","地代家賃（145,000÷3）","通信費","事務消耗品費","租税公課",
        "減価償却費","水道","電気代　地域創生","電気代　東京電力","ガス代","保険料（損保ジャパン）",
        # JCB明細を取引先別に割るため新設（利用者指示 2026-08-20）
        "福利厚生費","ソフトウェア利用料",
        # 会費類の受け皿として新設（利用者指示 2026-08-20）。shokaihi.py 参照
        "諸会費",
        # 外注費は 2026-09-02 新設（利用者指示「ALホームも本部外注費で」）。
        # 本社（小見川）のエアコン取付工事など
        "外注費",
        # 修繕費は 2026-12-14 新設（利用者指示「いや、修繕費で」）。アートホテル鹿島セントラルの請求書
        "修繕費",
        "雑費","その他経費"],
 "業務課": ["事務消耗品費","諸会費（日本ビルメン）","修繕費（リペアボックス）",
         # 修繕費は 2026-09-02 新設（利用者指示「業務課で修繕費に入れといて」）。
         # 空調の修理・点検（三菱電機システムサービス／日本キャリア）の受け皿。
         # 「修繕費（リペアボックス）」は取引先を名前に持つ別の行なので分けた
         "修繕費"],
}


# ---- 使っていない行の削除（利用者指示 2026-08-22）--------------------------
# 「各店舗、事業部で使ってない行は削除しよう。22期も。ただし販管費の行は触らない」
# ★触るのは【売上原価】の行だけ。販管費（COMMON_SGA / EXTRA_SGA）は一切触らない。
#
# 21期の実データで1セルも使われなかった売上原価の行（2026-08-22 実測）。
# ★もも焼きJAPAN・韓国酒場ハナの「仕入（現金）」は削除対象から外した（2026-08-25）。
#   店舗口座のATM引出を現金仕入として入れることにしたため（genkin.py）。
#   焼きたて屋・さわら十三里屋は引出が無いので削除したまま。
UNUSED_COGS = {
    "りゅうちゃん": ["仕入（鹿島食品8%）", "仕入（鹿島食品10%）", "仕入（現金・米）"],
    "もも焼きJAPAN": ["仕入（鹿島食品8%）", "仕入（鹿島食品10%）", "仕入（藤原ストア）",
                  "仕入（平洋酒店）", "仕入（六角堂）", "仕入（現金・米）", "仕入（ネット食材）",
                  "仕入（やまなか）"],
    "韓国酒場ハナ": ["仕入（鹿島食品8%）", "仕入（鹿島食品10%）", "仕入（藤原ストア）",
                "仕入（平洋酒店）", "仕入（六角堂）", "仕入（現金・米）", "仕入（ネット食材）",
                "仕入（やまなか）", "仕入（その他）"],
    "さわら十三里屋": ["仕入（鹿島食品8%）", "仕入（鹿島食品10%）", "仕入（藤原ストア）",
                 "仕入（平洋酒店）", "仕入（六角堂）", "仕入（現金・米）", "仕入（ネット食材）"],
    "タコとハイボール": ["仕入（鹿島食品8%）", "仕入（鹿島食品10%）", "仕入（藤原ストア）",
                  "仕入（平洋酒店）", "仕入（六角堂）", "仕入（現金・米）", "仕入（ネット食材）",
                  "仕入（やまなか）"],
    "焼きたて屋": ["仕入（鹿島食品8%）", "仕入（鹿島食品10%）", "仕入（藤原ストア）",
               "仕入（平洋酒店）", "仕入（六角堂）", "仕入（現金・米）", "仕入（ネット食材）",
               "仕入（やまなか）", "仕入（現金）"],
    "神栖横丁": ["仕入（鹿島食品8%）", "仕入（鹿島食品10%）", "仕入（藤原ストア）",
              "仕入（平洋酒店）", "仕入（六角堂）", "仕入（現金・米）", "仕入（ネット食材）",
              "仕入（やまなか）", "仕入（その他）", "東総食肉センター"],
    # ★「外注費（ロープワーク）」は 2026-09-16 に UNUSED から外した。
    #   21期のロープワークは従来すべて業務課に入れていたので未使用にしてあったが、
    #   2608月フォルダに遅れて届いた7月分（ヒューマンスクエア四街道ピアンテの
    #   鳥害対策 60,000）を、利用者指示「鳥害対策課へ。今回分だけ」で
    #   鳥害対策課に入れることになった（inv7.py）。過去分は業務課のまま。
    "鳥害対策課": ["仕入（鹿島食品8%）", "仕入（鹿島食品10%）", "仕入（藤原ストア）",
               "仕入（平洋酒店）", "仕入（六角堂）", "仕入（現金・米）", "仕入（ネット食材）",
               "仕入（やまなか）", "仕入（その他）", "その他、仕入（小口）"],
    "業務課": ["仕入（鹿島食品8%）", "仕入（鹿島食品10%）", "仕入（藤原ストア）",
             "仕入（平洋酒店）", "仕入（六角堂）", "仕入（現金・米）", "仕入（ネット食材）",
             "仕入（やまなか）", "仕入（その他）"],
    "本部": ["テイクアクション", "ニッサン", "バイオラボ", "鹿島アントラーズ", "ピープルフォレスト"],
}

# 鹿島食品の扱い。利用者指示「22期は8％10％に統一」。
#   21期 … 実データは一括の1行に入っている（税率で分かれていない）。一括行を残す。
#   22期 … 8%と10%の2行を残し、一括行を落とす。最初から税率で分けて入れる。
# 値: 21期で使っている一括行の名前（神栖横丁だけ「鹿島食品」で括弧が無い）
KASHIMA_LUMP = {
    "りゅうちゃん": "仕入（鹿島食品）", "もも焼きJAPAN": "仕入（鹿島食品）",
    "韓国酒場ハナ": "仕入（鹿島食品）", "さわら十三里屋": "仕入（鹿島食品）",
    "タコとハイボール": "仕入（鹿島食品）", "焼きたて屋": "仕入（鹿島食品）",
    "神栖横丁": "鹿島食品",
}
_KASHIMA_SPLIT = ["仕入（鹿島食品8%）", "仕入（鹿島食品10%）"]


def dropped_cogs(tab, period=None):
    """その期で落とす売上原価の行。"""
    period = period or PERIOD
    drop = set(UNUSED_COGS.get(tab, []))
    if period != "21期" and tab in KASHIMA_LUMP:
        drop -= set(_KASHIMA_SPLIT)          # 22期は8%/10%を残す
        drop.add(KASHIMA_LUMP[tab])          # かわりに一括行を落とす
    if period == "21期" and tab == "神栖横丁":
        drop.add("千葉銀リース（ど冷えもん冷凍自販機）")   # 22期だけの行（2026-12-01）
    if period != "21期" and tab == "本部":
        # 22期はカード明細を全部費目に振り分け、分からないものは保留にしている（fill22.post_cards）。
        # 一括行は使わないので消す（利用者指示 2026-10-28）。21期は未分類を一括行に残しているので消さない
        drop |= {"JCBカード", "三井住友カード"}
        # 22期は「ピープルフォレスト」（特定技能の支援料）を使う。21期は1セルも無かったので消したまま。
        # 利用者指示 2026-11-05「Aで」（本部に行を戻して入れる）
        drop.discard("ピープルフォレスト")
    return drop


# Labor比率の分子に使う人件費行（タブごとに行名が違う）
LABOR_ROWS = {t: ["人件費（店長）", "人件費（アルバイト）"] for t in TABS}
LABOR_ROWS["本部"] = ["人件費　社長", "人件費　純子"]


# ===== 合算タブ（利用者指示 2026-09-16）=====
# 「22期からは、ハナとタコハイを今のシートの他に、2店舗合わせたシートも1枚作って
#   ほしい。スタッフを2店舗で交代で入れてるので。」
#
# 中身は【2店舗の足し算の数式】。値を持たないので、もとの2タブを直せば自動で
# 追いかける。転記の仕組み（inv22.py など）は一切触らない＝二重計上にならない。
#
# ★TABS には入れない。入れると全体サマリーが2店舗を二重に数えてしまう。
#   そのかわり new_wb が TABS のうしろに1枚足す。
# ★21期には作らない（利用者指示「22期からは」）。
COMBINED = {
    "ハナ＋タコハイ": ("韓国酒場ハナ", "タコとハイボール"),
}

for _t, _srcs in COMBINED.items():
    # 行は2店舗の【合併】。片方にしか無い行も残す（順番は1店舗目→2店舗目）
    EXTRA_COGS[_t] = list(dict.fromkeys(sum((EXTRA_COGS[x] for x in _srcs), [])))
    EXTRA_SGA[_t] = list(dict.fromkeys(sum((EXTRA_SGA[x] for x in _srcs), [])))
    # 落とす行は【両方で落ちているものだけ】。片方が使っていれば残す
    UNUSED_COGS[_t] = sorted(set.intersection(
        *[set(UNUSED_COGS.get(x, [])) for x in _srcs]))
    # 鹿島食品の8%/10%切り替えも2店舗と同じ扱いにそろえる
    if all(x in KASHIMA_LUMP for x in _srcs):
        assert len({KASHIMA_LUMP[x] for x in _srcs}) == 1, _t
        KASHIMA_LUMP[_t] = KASHIMA_LUMP[_srcs[0]]
    LABOR_ROWS[_t] = ["人件費（店長）", "人件費（アルバイト）"]

ALL_TABS = TABS + list(COMBINED)


# 22期から作った販管費の行。21期のタブには出さない（21期のシートの行がずれないように）
# ★十三里屋の 支払手数料（Softbank）は一度ここに入れたが、同日の追加指示で21期にも作ったので外した
SGA_FROM_22 = {}


def layout_for(tab):
    """店舗ごとの行レイアウトを組み立てる"""
    if tab in NO_COMMON:
        cogs, sga = EXTRA_COGS[tab], EXTRA_SGA[tab]
    else:
        cogs = COMMON_COGS + EXTRA_COGS[tab]
        sga = COMMON_SGA + EXTRA_SGA[tab]
    if PERIOD == "21期":
        sga = [x for x in sga if x not in SGA_FROM_22.get(tab, [])]
    # 使っていない売上原価の行を落とす。★販管費 sga は触らない（利用者指示）
    cogs = [c for c in cogs if c not in dropped_cogs(tab)]
    L = [(SEC, "【売上】", None)]
    parts = []
    for uri, zei in sales.SALES_ROWS[tab]:
        L.append((IN, uri, None))
        if zei:
            L.append((IN, zei, None))
            parts.append("({c}{r_%s}-{c}{r_%s})" % (uri, zei))
        else:
            parts.append("{c}{r_%s}" % uri)
    # 売上合計(1) は税抜。消費税行があるものは 売上(税込)-消費税
    L.append((FM, "売上合計(1)", "=" + "+".join(parts)))
    L.append((SEC, "【売上原価】", None))
    L += [(IN, x, None) for x in cogs]
    L += [(FM, "仕入合計(2)", "=SUM({c}%s:{c}%s)" % ("{r_" + cogs[0] + "}", "{r_" + cogs[-1] + "}")),
          (SEC, "【棚卸】", None), (IN, "期首棚卸し", None), (IN, "期末棚卸し", None),
          (FM, "売上原価(a)", "={c}{r_仕入合計(2)}+{c}{r_期首棚卸し}-{c}{r_期末棚卸し}"),
          (SEC, "【売上総利益】", None),
          (FM, "売上総利益(3)", "={c}{r_売上合計(1)}-{c}{r_売上原価(a)}"),
          (SEC, "【販売費・一般管理費】", None)]
    L += [(IN, x, None) for x in sga]
    L += [(FM, "販管費合計(4)", "=SUM({c}%s:{c}%s)" % ("{r_" + sga[0] + "}", "{r_" + sga[-1] + "}")),
          (SEC, "【利益】", None),
          (FM, "営業利益(5)", "={c}{r_売上総利益(3)}-{c}{r_販管費合計(4)}"),
          (IN, "営業外収益(6)", None), (IN, "営業外費用(7)", None),
          (FM, "経常利益(8)", "={c}{r_営業利益(5)}+{c}{r_営業外収益(6)}-{c}{r_営業外費用(7)}"),
          (IN, "特別利益(9)", None), (IN, "特別損失(10)", None),
          (FM, "税引前当期利益(11)", "={c}{r_経常利益(8)}+{c}{r_特別利益(9)}-{c}{r_特別損失(10)}"),
          (IN, "法人税等(12)", None),
          (FM, "税引後当期利益", "={c}{r_税引前当期利益(11)}-{c}{r_法人税等(12)}"),
          (SEC, "【指標】", None),
          (FM, "Food比率（目標25%）", '=IFERROR({c}{r_売上原価(a)}/{c}{r_売上合計(1)},"")'),
          (FM, "Labor比率（目標35%）",
           '=IFERROR((%s)/{c}{r_売上合計(1)},"")'
           % "+".join("{c}{r_%s}" % x for x in LABOR_ROWS[tab]))]
    return L


def ridx_for(L):
    idx, r = {}, 3
    for _, label, _ in L:
        idx[label] = r; r += 1
    return idx


LAYOUTS = {t: layout_for(t) for t in ALL_TABS}
RIDX = {t: ridx_for(LAYOUTS[t]) for t in ALL_TABS}

F_SEC = PatternFill("solid", fgColor="1F3864"); F_IN = PatternFill("solid", fgColor="FFF7D6")
F_FM = PatternFill("solid", fgColor="E8EDF5"); F_HDR = PatternFill("solid", fgColor="305496")
F_YR = PatternFill("solid", fgColor="D6E4F0"); F_EXTRA = PatternFill("solid", fgColor="FFE9D6")
THIN = Side(style="thin", color="B4C6E7")
BORD = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def render(tpl, col, ridx):
    s = tpl.replace("{c}", col)
    for label, r in sorted(ridx.items(), key=lambda kv: -len(kv[0])):
        s = s.replace("{r_%s}" % label, str(r))
    return s


def build_pl_tab(ws, tab):
    L, ridx = LAYOUTS[tab], RIDX[tab]
    extra = set() if tab in NO_COMMON else set(EXTRA_COGS[tab]) | set(EXTRA_SGA[tab])
    ws.cell(1, 1, f"{tab}　損益計算書　{PERIODS[PERIOD]}／単位：円・税抜（円未満切り捨て）"
            ).font = Font(bold=True, size=13)
    for j, h in enumerate(["勘定科目", "年計"] + MONTHS, start=1):
        c = ws.cell(2, j, h); c.font = Font(bold=True, color="FFFFFF")
        c.fill = F_HDR; c.alignment = Alignment(horizontal="center"); c.border = BORD
    for kind, label, tpl in L:
        r = ridx[label]
        a = ws.cell(r, 1, label); a.border = BORD
        if kind == SEC:
            a.font = Font(bold=True, color="FFFFFF"); a.fill = F_SEC
            for j in range(2, 15):
                cc = ws.cell(r, j); cc.fill = F_SEC; cc.border = BORD
            continue
        a.font = Font(bold=(kind == FM))
        if label in extra:
            a.fill = F_EXTRA          # 既存スプシ由来の店舗固有行
        ratio = "比率" in label
        b = ws.cell(r, 2)
        b.value = f'=IFERROR(AVERAGE(C{r}:N{r}),"")' if ratio else f"=SUM(C{r}:N{r})"
        b.fill = F_YR; b.font = Font(bold=True); b.border = BORD
        b.number_format = PCTFMT if ratio else NUMFMT
        for m in MONTHS:
            col = MCOL[m]; cc = ws[f"{col}{r}"]
            cc.border = BORD; cc.number_format = PCTFMT if ratio else NUMFMT
            if kind == FM:
                cc.value = render(tpl, col, ridx); cc.fill = F_FM; cc.font = Font(bold=True)
            else:
                cc.fill = F_IN
    ws.column_dimensions["A"].width = 28; ws.column_dimensions["B"].width = 12
    for m in MONTHS:
        ws.column_dimensions[MCOL[m]].width = 11
    ws.freeze_panes = "C3"


def build_combined_tab(ws, tab):
    """合算タブ。値は持たず、もとの2タブを足す数式だけを書く。

    ・入力行（IN）… ='韓国酒場ハナ'!C12+'タコとハイボール'!C14 の形。
      片方にしか無い行は、その片方だけを参照する。
    ・小計・利益・比率（FM）… ふつうの店舗タブと同じ式で、この中で計算する。
      2店舗の小計どうしを足すのではなくこの表の中で積み上げるので、
      Food比率・Labor比率も2店舗合算の比率として正しく出る。
    """
    srcs = COMBINED[tab]
    L, ridx = LAYOUTS[tab], RIDX[tab]
    ws.cell(1, 1, f"{tab}　損益計算書　{PERIODS[PERIOD]}／単位：円・税抜（円未満切り捨て）"
            ).font = Font(bold=True, size=13)
    ws.cell(2, 1, "　".join(srcs) + " を足したものです。"
            "数式で参照しているので、もとの2タブを直せばここも直ります（手入力しないでください）"
            ).font = Font(italic=True, color="808080")
    for j, h in enumerate(["勘定科目", "年計"] + MONTHS, start=1):
        c = ws.cell(3, j, h); c.font = Font(bold=True, color="FFFFFF")
        c.fill = F_HDR; c.alignment = Alignment(horizontal="center"); c.border = BORD
    off = 1                      # 2行目に説明を入れたぶん、1行ずつ下にずれる
    rx = {k: v + off for k, v in ridx.items()}
    for kind, label, tpl in L:
        r = ridx[label] + off
        a = ws.cell(r, 1, label); a.border = BORD
        if kind == SEC:
            a.font = Font(bold=True, color="FFFFFF"); a.fill = F_SEC
            for j in range(2, 15):
                cc = ws.cell(r, j); cc.fill = F_SEC; cc.border = BORD
            continue
        a.font = Font(bold=(kind == FM))
        ratio = "比率" in label
        b = ws.cell(r, 2)
        b.value = f'=IFERROR(AVERAGE(C{r}:N{r}),"")' if ratio else f"=SUM(C{r}:N{r})"
        b.fill = F_YR; b.font = Font(bold=True); b.border = BORD
        b.number_format = PCTFMT if ratio else NUMFMT
        for m in MONTHS:
            col = MCOL[m]; cc = ws[f"{col}{r}"]
            cc.border = BORD; cc.number_format = PCTFMT if ratio else NUMFMT
            if kind == FM:
                cc.value = render(tpl, col, rx); cc.fill = F_FM; cc.font = Font(bold=True)
            else:
                # その行を持っている店舗だけを足す
                parts = [f"'{x}'!{col}{RIDX[x][label]}" for x in srcs if label in RIDX[x]]
                assert parts, f"{tab} の「{label}」がどちらの店舗にも無い"
                cc.value = "=" + "+".join(parts)
                cc.fill = F_FM
    ws.column_dimensions["A"].width = 28; ws.column_dimensions["B"].width = 12
    for m in MONTHS:
        ws.column_dimensions[MCOL[m]].width = 11
    ws.freeze_panes = "C4"


def build_summary(ws):
    ws.cell(1, 1, f"全体サマリー　{PERIODS[PERIOD]}／単位：円・税抜").font = Font(bold=True, size=14)
    ws.cell(2, 1, "各店舗タブを参照しています（手入力しないでください）").font = Font(italic=True, color="808080")
    keys = ["売上合計(1)","売上原価(a)","売上総利益(3)","販管費合計(4)","営業利益(5)",
            "Food比率（目標25%）","Labor比率（目標35%）"]
    r = 4
    for key in keys:
        c = ws.cell(r, 1, key); c.font = Font(bold=True, color="FFFFFF"); c.fill = F_SEC
        for j in range(2, 16):
            ws.cell(r, j).fill = F_SEC
        r += 1
        h = ws.cell(r, 1, "店舗"); h.font = Font(bold=True, color="FFFFFF"); h.fill = F_HDR
        for j, m in enumerate(["年計"] + MONTHS, start=2):
            cc = ws.cell(r, j, m); cc.font = Font(bold=True, color="FFFFFF")
            cc.fill = F_HDR; cc.alignment = Alignment(horizontal="center")
        r += 1; first = r
        for tab in TABS:
            ws.cell(r, 1, tab).border = BORD
            src = RIDX[tab][key]
            cc = ws.cell(r, 2, f"='{tab}'!B{src}")
            cc.number_format = PCTFMT if "比率" in key else NUMFMT; cc.border = BORD
            for j, m in enumerate(MONTHS, start=3):
                c2 = ws.cell(r, j, f"='{tab}'!{MCOL[m]}{src}")
                c2.number_format = PCTFMT if "比率" in key else NUMFMT; c2.border = BORD
            r += 1
        if "比率" not in key:
            ws.cell(r, 1, "合計").font = Font(bold=True)
            for j in range(2, 15):
                cc = ws.cell(r, j, f"=SUM({get_column_letter(j)}{first}:{get_column_letter(j)}{r-1})")
                cc.font = Font(bold=True); cc.fill = F_YR
                cc.number_format = NUMFMT; cc.border = BORD
            r += 1
        r += 1
    ws.column_dimensions["A"].width = 20
    for j in range(2, 16):
        ws.column_dimensions[get_column_letter(j)].width = 12


# ===== 22期の全体サマリー（利用者 2026-10-09「全体サマリーがちょっと見づらいので、
#       セルに色を付けるとか、見やすく出来ませんか？」）=====
# ・いちばん上に「全社」（全部門の合計）の6行。下の各ブロックの合計行を参照するだけ
# ・ブロックごとに色を変える（売上＝青／原価＝オレンジ／粗利＝緑／販管費＝紫／営業利益＝濃い緑／比率＝灰）
# ・0 は空欄に見せる（まだ締まっていない月が 0 で埋まって読みにくかった）
# ・営業利益は 黒字＝緑・赤字＝赤 の背景、Food/Labor比率は目標超えを赤（条件付き書式）
# ・見出し（店舗／年計／月）は4行目に1本だけ置いて固定。A〜B列も固定
# ★値（数式）の参照先は今までと同じ各店舗タブの小計行。入力するところは無い。
# ★列幅・固定・枠線なし・条件付き書式は push_sheets.py の「⑤ 見た目」が Sheets に写す（22期の全体サマリーだけ）。
NUM0 = '#,##0;[Red]-#,##0;""'
PCT0 = '0.0%;[Red]-0.0%;""'
SUM_BLOCKS = [  # (小計行のキー, 見出し, 濃い色, 薄い色, 目標)
    ("売上合計(1)", "売上", "1F4E79", "DDEBF7", None),
    ("売上原価(a)", "売上原価", "C55A11", "FBE5D6", None),
    ("売上総利益(3)", "売上総利益（粗利）", "548235", "E2EFDA", None),
    ("販管費合計(4)", "販管費", "7030A0", "E4DFEC", None),
    ("営業利益(5)", "営業利益", "375623", "C6E0B4", None),
    ("Food比率（目標25%）", "Food比率（目標25%）", "595959", "EDEDED", 0.25),
    ("Labor比率（目標35%）", "Labor比率（目標35%）", "595959", "EDEDED", 0.35),
]
G_LINE = Side(style="thin", color="D9D9D9")
G_BORD = Border(left=G_LINE, right=G_LINE, top=G_LINE, bottom=G_LINE)
GOOD = ("E2EFDA", "375623")      # 背景, 文字
BAD = ("FCE4E4", "C00000")


def _fill(hex6):
    return PatternFill("solid", fgColor=hex6)


def build_summary22(ws):
    from openpyxl.formatting.rule import CellIsRule
    last = get_column_letter(2 + len(MONTHS))            # N
    ws.cell(1, 1, f"全体サマリー　{PERIODS[PERIOD]}／単位：円・税抜").font = Font(bold=True, size=14)
    ws.cell(2, 1, "各店舗タブを参照しています（手入力しないでください）。0 の月は空欄で表示").font = \
        Font(italic=True, color="808080")
    ws.cell(3, 1, "色の見方：赤い数字＝マイナス／営業利益の背景 緑＝黒字・赤＝赤字／"
                  "Food・Labor比率 赤＝目標をこえている").font = Font(color="808080")
    # 4行目：見出し（固定する）
    for j, h in enumerate(["店舗・部門", "年計"] + MONTHS, start=1):
        c = ws.cell(4, j, h); c.font = Font(bold=True, color="FFFFFF"); c.fill = _fill("404040")
        c.alignment = Alignment(horizontal="center"); c.border = G_BORD

    # 先に各ブロックの位置を決める（全社ブロックが合計行を参照するため）
    top = 6 + 1 + 6 + 1                  # 全社ブロック（見出し1＋6行）のあと1行あけて
    pos, r = {}, top
    for key, *_ in SUM_BLOCKS:
        ratio = "比率" in key
        pos[key] = (r, r + 1, r + len(TABS), None if ratio else r + 1 + len(TABS))
        r += 1 + len(TABS) + (0 if ratio else 1) + 1

    def bar(row, text, dark):
        c = ws.cell(row, 1, text); c.font = Font(bold=True, color="FFFFFF")
        for j in range(1, 3 + len(MONTHS)):
            cc = ws.cell(row, j); cc.fill = _fill(dark); cc.border = G_BORD

    def good_bad(rng):
        ws.conditional_formatting.add(rng, CellIsRule(
            operator="greaterThan", formula=["0"],
            fill=PatternFill(bgColor=GOOD[0]), font=Font(color=GOOD[1])))
        ws.conditional_formatting.add(rng, CellIsRule(
            operator="lessThan", formula=["0"],
            fill=PatternFill(bgColor=BAD[0]), font=Font(color=BAD[1])))

    # --- 全社（全部門の合計）---
    bar(6, "全社（全部門の合計）", "262626")
    rows_all = [("売上", "売上合計(1)"), ("売上原価", "売上原価(a)"), ("売上総利益（粗利）", "売上総利益(3)"),
                ("販管費", "販管費合計(4)"), ("営業利益", "営業利益(5)"), ("営業利益率", None)]
    for i, (name, key) in enumerate(rows_all):
        rr = 7 + i
        a = ws.cell(rr, 1, name); a.border = G_BORD; a.font = Font(bold=True)
        for j in range(2, 3 + len(MONTHS)):
            col = get_column_letter(j)
            c = ws.cell(rr, j); c.border = G_BORD; c.font = Font(bold=True)
            if key:
                c.value = f"={col}{pos[key][3]}"; c.number_format = NUM0
            else:  # 営業利益率 ＝ 営業利益 ÷ 売上
                c.value = f'=IFERROR({col}{rr-1}/{col}7,"")'; c.number_format = PCT0
            if j == 2:
                c.fill = _fill("F2F2F2")
    good_bad(f"B11:{last}11"); good_bad(f"B12:{last}12")

    # --- 項目ごとのブロック ---
    for key, title, dark, light, goal in SUM_BLOCKS:
        r0, first, lastrow, tot = pos[key]
        ratio = "比率" in key
        bar(r0, title, dark)
        for i, tab in enumerate(TABS):
            rr = first + i
            a = ws.cell(rr, 1, tab); a.border = G_BORD
            src = RIDX[tab][key]
            for j in range(2, 3 + len(MONTHS)):
                col = "B" if j == 2 else MCOL[MONTHS[j - 3]]
                c = ws.cell(rr, j, f"='{tab}'!{col}{src}")
                c.number_format = PCT0 if ratio else NUM0; c.border = G_BORD
                if j == 2:
                    c.fill = _fill("F2F2F2"); c.font = Font(bold=True)
        if tot:
            a = ws.cell(tot, 1, "合計"); a.font = Font(bold=True); a.fill = _fill(light); a.border = G_BORD
            for j in range(2, 3 + len(MONTHS)):
                col = get_column_letter(j)
                c = ws.cell(tot, j, f"=SUM({col}{first}:{col}{lastrow})")
                c.font = Font(bold=True); c.fill = _fill(light)
                c.number_format = NUM0; c.border = G_BORD
        rng = f"B{first}:{last}{lastrow}"
        if key == "営業利益(5)":
            good_bad(rng)
        if goal:
            ws.conditional_formatting.add(rng, CellIsRule(
                operator="greaterThan", formula=[str(goal)],
                fill=PatternFill(bgColor=BAD[0]), font=Font(color=BAD[1], bold=True)))
            ws.conditional_formatting.add(rng, CellIsRule(
                operator="between", formula=["0.0001", str(goal)],
                font=Font(color=GOOD[1])))

    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 13
    for m in MONTHS:
        ws.column_dimensions[MCOL[m]].width = 11
    ws.freeze_panes = "C5"
    ws.sheet_view.showGridLines = False


def new_wb(period="21期"):
    global PERIOD, LAYOUTS, RIDX
    PERIOD = period
    # ★LAYOUTS/RIDX はインポート時に21期で組んである。期を変えたら組み直す。
    #   これが無いと22期でも21期のレイアウトが使われ、鹿島食品が
    #   8%/10%に切り替わらない（2026-08-22 に踏んだ）。
    LAYOUTS = {t: layout_for(t) for t in ALL_TABS}
    RIDX = {t: ridx_for(LAYOUTS[t]) for t in ALL_TABS}
    wb = Workbook(); wb.remove(wb.active)
    (build_summary if period == "21期" else build_summary22)(wb.create_sheet("全体サマリー"))
    for t in TABS:
        build_pl_tab(wb.create_sheet(t), t)
    # 合算タブは22期から（利用者指示 2026-09-16）。全体サマリーには入れない
    if period != "21期":
        for t in COMBINED:
            build_combined_tab(wb.create_sheet(t), t)
    return wb


if __name__ == "__main__":
    wb = new_wb(); wb.save("_skeleton.xlsx")
    for t in TABS:
        print(f"{t:<14} 行数 {len(LAYOUTS[t]):>3}  (固有行 {len(EXTRA_COGS[t])+len(EXTRA_SGA[t]):>2})")
