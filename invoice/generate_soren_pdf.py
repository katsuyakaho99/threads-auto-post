# -*- coding: utf-8 -*-
"""株式会社蒼蓮あて 請求書（提出用PDF・7〜8月分をまとめた版）。
明細に「消費税」列を追加し、調整額(8%)は報酬のみに課税、交通費は0。"""
import os
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.colors import HexColor, black, white

BASE = os.path.dirname(os.path.abspath(__file__))
JP_TTF = "/usr/share/fonts/opentype/ipafont-gothic/ipag.ttf"
pdfmetrics.registerFont(TTFont("JP", JP_TTF))
FONT = "JP"
NAVY = HexColor("#1F3864")
BAND = HexColor("#EAEFF7")
GRAY = HexColor("#BFBFBF")
DARK = HexColor("#404040")

W, H = A4
L = 45
R = W - 45


def yen(n):
    return f"¥{n:,}"


def build(path, inv_no, issue_date, due_date, items, remarks=None, adj_label="調整額（8%）"):
    """items: list of (品目, 金額, 消費税)"""
    c = canvas.Canvas(path, pagesize=A4)

    def text(x, y, s, size=10, color=black):
        c.setFillColor(color); c.setFont(FONT, size); c.drawString(x, y, s)

    def rtext(x, y, s, size=10, color=black):
        c.setFillColor(color); c.setFont(FONT, size); c.drawRightString(x, y, s)

    def ctext(x, y, s, size=10, color=black):
        c.setFillColor(color); c.setFont(FONT, size); c.drawCentredString(x, y, s)

    def fit_size(s, max_w, max_size, min_size=7.0):
        sz = max_size
        while sz > min_size and c.stringWidth(s, FONT, sz) > max_w:
            sz -= 0.5
        return sz

    # ---- タイトル ----
    y = H - 60
    ctext(W / 2, y, "請求書", size=24, color=NAVY)
    y -= 12
    c.setStrokeColor(NAVY); c.setLineWidth(1.4); c.line(L, y, R, y)

    # ---- 宛先（左）----
    y -= 34
    text(L, y, "株式会社蒼蓮　御中", size=14)
    c.setStrokeColor(HexColor("#808080")); c.setLineWidth(0.6)
    c.line(L, y - 4, L + 250, y - 4)
    text(L, y - 18, "ご担当：小笹彩加 様", size=9.5)
    text(L, y - 33, "〒540-0003 大阪府大阪市中央区森ノ宮中央1丁目16-17 岡田ビル 906", size=8.5, color=DARK)

    # ---- 請求メタ（右）----
    my = H - 106
    for label, val in [("請求日", issue_date), ("請求書番号", inv_no), ("支払期限", due_date)]:
        rtext(R - 95, my, label, size=9.5, color=NAVY)
        rtext(R, my, val, size=9.5)
        my -= 15

    # ---- 発行者（右）----
    iy = my - 14
    rtext(R, iy, "勝矢 夏帆", size=12)
    rtext(R, iy - 15, "〒550-0003 大阪府大阪市西区京町堀2-9-18", size=8.5, color=DARK)
    rtext(R, iy - 27, "ジュネーゼ京町堀パークサイド601", size=8.5, color=DARK)

    # ---- 金額計算 ----
    subtotal = sum(a for _, a, _ in items)
    adjust = sum(t for _, _, t in items)
    grand = subtotal + adjust

    # ---- ご請求金額 ----
    by = iy - 56
    box_h = 34
    c.setFillColor(NAVY); c.rect(L, by - box_h, 150, box_h, fill=1, stroke=0)
    c.setFillColor(BAND); c.rect(L + 150, by - box_h, 210, box_h, fill=1, stroke=0)
    ctext(L + 75, by - box_h + 12, "ご請求金額（税込）", size=11, color=white)
    ctext(L + 255, by - box_h + 10, yen(grand), size=16, color=NAVY)
    text(L, by - box_h - 20, "下記のとおりご請求申し上げます。", size=9.5)

    # ---- 明細テーブル（No. | 品目 | 金額 | 消費税）----
    ty = by - box_h - 40
    c_no = (L, L + 30)
    c_item = (L + 30, L + 325)
    c_amt = (L + 325, L + 415)
    c_tax = (L + 415, R)
    xs = [L, c_item[0], c_amt[0], c_tax[0], R]

    header_h = 22
    c.setFillColor(NAVY); c.rect(L, ty - header_h, R - L, header_h, fill=1, stroke=0)
    ctext((c_no[0] + c_no[1]) / 2, ty - header_h + 7, "No.", size=10.5, color=white)
    text(c_item[0] + 6, ty - header_h + 7, "品目", size=10.5, color=white)
    ctext((c_amt[0] + c_amt[1]) / 2, ty - header_h + 7, "金額", size=10.5, color=white)
    ctext((c_tax[0] + c_tax[1]) / 2, ty - header_h + 7, "消費税", size=10.5, color=white)

    row_h = 24
    n = max(len(items), 8)
    cur = ty - header_h
    c.setStrokeColor(GRAY); c.setLineWidth(0.5)
    for i in range(n):
        rb = cur - row_h
        c.line(L, rb, R, rb)
        if i < len(items):
            name, amt, tax = items[i]
            nsz = fit_size(name, c_item[1] - c_item[0] - 12, 9.5, 7.5)
            ctext((c_no[0] + c_no[1]) / 2, rb + 8, str(i + 1), size=9.5)
            text(c_item[0] + 6, rb + 8, name, size=nsz)
            rtext(c_amt[1] - 6, rb + 8, yen(amt), size=9.5)
            rtext(c_tax[1] - 6, rb + 8, yen(tax) if tax else "0", size=9.5)
        cur = rb
    for x in xs:
        c.line(x, ty, x, cur)
    c.line(L, ty, R, ty)

    # ---- 集計行の定義 ----
    rows = [("小計", subtotal, False),
            (adj_label, adjust, False),
            ("合計（税込）", grand, True)]

    if remarks:
        rm_right = L + 235
        pad = 6
        line_h = 11.5
        head_h = 18
        rsize = 8.5
        maxw = rm_right - L - 2 * pad
        # 長い行はボックス幅で折り返す（はみ出し防止）
        wrapped = []
        for line in remarks:
            if line == "":
                wrapped.append("")
                continue
            seg = ""
            for ch in line:
                if c.stringWidth(seg + ch, FONT, rsize) <= maxw:
                    seg += ch
                else:
                    wrapped.append(seg)
                    seg = ch
            wrapped.append(seg)
        body_h = len(wrapped) * line_h + 10
        block_h = head_h + body_h
        rh = block_h / 3.0
        block_top = cur - 8

        c.setFillColor(NAVY)
        c.rect(L, block_top - head_h, rm_right - L, head_h, fill=1, stroke=0)
        text(L + 6, block_top - head_h + 5, "備考", size=10, color=white)
        c.setStrokeColor(GRAY); c.setLineWidth(0.5)
        c.rect(L, block_top - block_h, rm_right - L, body_h, fill=0, stroke=1)
        ly = block_top - head_h - pad - 5
        for line in wrapped:
            if line:
                text(L + pad, ly, line, size=rsize, color=black)
            ly -= line_h

        sy = block_top
        for label, val, strong in rows:
            bot = sy - rh
            midy = bot + rh / 2 - 4
            if strong:
                c.setFillColor(BAND); c.rect(c_amt[0], bot, R - c_amt[0], rh, fill=1, stroke=0)
            c.setStrokeColor(GRAY); c.setLineWidth(0.5)
            c.rect(c_amt[0], bot, R - c_amt[0], rh, fill=0, stroke=1)
            col = NAVY if strong else black
            lsz = fit_size(label, c_amt[0] - 8 - rm_right, 10.0, 7.0)
            rtext(c_amt[0] - 8, midy, label, size=11 if strong else lsz, color=col)
            rtext(R - 6, midy, yen(val), size=11 if strong else 10, color=col)
            sy = bot
        sy = block_top - block_h
    else:
        sy = cur - 6
        rh = 22
        for label, val, strong in rows:
            bot = sy - rh
            if strong:
                c.setFillColor(BAND); c.rect(c_amt[0], bot, R - c_amt[0], rh, fill=1, stroke=0)
            c.setStrokeColor(GRAY); c.setLineWidth(0.5)
            c.rect(c_amt[0], bot, R - c_amt[0], rh, fill=0, stroke=1)
            col = NAVY if strong else black
            rtext(c_amt[0] - 8, bot + 7, label, size=11 if strong else 10, color=col)
            rtext(R - 6, bot + 7, yen(val), size=11 if strong else 10, color=col)
            sy = bot

    # ---- お振込先 ----
    by2 = sy - 30
    text(L, by2, "お振込先", size=11, color=NAVY)
    c.setStrokeColor(NAVY); c.setLineWidth(0.8); c.line(L, by2 - 4, L + 250, by2 - 4)
    for i, line in enumerate(["三井住友銀行　姫路支店", "普通　9554406",
                              "口座名義：勝矢 夏帆（カツヤ カホ）"]):
        text(L, by2 - 18 - i * 14, line, size=9.5)

    c.showPage(); c.save()
    print(os.path.basename(path), "小計", subtotal, "調整額", adjust, "合計", grand)


# (品目, 金額, 消費税)  ※消費税=調整額8%は報酬のみ。交通費は0。
items = [
    ("7/22 Westin横浜 対面ミーティング", 5000, 400),
    ("7/22 交通費（新幹線 新大阪→新横浜）", 14190, 0),
    ("7/22 交通費（現地移動）", 708, 0),
    ("7/23 Six Senses Kyoto 交通費（新幹線 新横浜→京都）", 13300, 0),
    ("7/23 交通費（現地移動）", 1348, 0),
    ("8/4 Aloft", 60000, 4800),
    ("8/4 Aloft交通費（バス 土佐堀2丁目↔堂島 往復）", 420, 0),
]
remarks = [
    "7/22 現地移動交通費（内訳）",
    "新幹線 新大阪→新横浜（スマートEX）¥14,190",
    "JR 大阪→新大阪 ¥180　新横浜→菊名 ¥155",
    "東急菊名→みなとみらい ¥373",
    "",
    "7/23 現地移動交通費（内訳）",
    "新幹線 新横浜→京都（スマートEX）¥13,300",
    "みなとみらい→東急菊名 ¥373",
    "菊名→新横浜 ¥155　JR 京都→大阪 ¥580",
    "地下鉄 梅田→阿波座 ¥240",
    "",
    "8/4 Aloft交通費：バス 土佐堀2丁目↔堂島（往復 ¥210×2）¥420",
]

build(os.path.join(BASE, "請求書_株式会社蒼蓮.pdf"),
      "2026-0708", "2026/07/31", "", items, remarks=remarks)


# ===== 2026年8月度（新規案件・月額）=====
aug_items = [
    ("8月度 業務委託料（試用期間・月額）", 100000, 8000),
    ("8月 交通費（阿波座↔森ノ宮 往復）", 6720, 0),
]
aug_remarks = [
    "月額：試用期間につき ¥100,000 ＋ 税8%（調整額 ¥8,000）",
    "",
    "交通費：阿波座↔森ノ宮　往復 ¥480/日（片道 ¥240×2）",
    "対象日：8/5・6・7・10・12・17・18・19・20",
    "　　　　8/24・25・26・28・31（計14日）",
    "¥480 × 14日 = ¥6,720",
]
build(os.path.join(BASE, "請求書_株式会社蒼蓮_2026年8月.pdf"),
      "2026-08", "2026/08/31", "", aug_items, remarks=aug_remarks)


# ===== 2026年9月度（月額＋超過勤務）=====
sep_items = [
    ("9月度 業務委託料（試用期間・基本料金 100時間）", 100000, 8000),
    ("超過勤務（9.5時間 × ¥1,300）", 12350, 988),
    ("9月 交通費（阿波座↔森ノ宮 往復 ¥480×9日）", 4320, 0),
]
sep_remarks = [
    "基本料金：試用期間 月額 ¥100,000（契約100h）＋税8%",
    "超過勤務：9.5h × ¥1,300 = ¥12,350（＋税8%）",
    "　（実稼働 109:30 − 契約 100:00 = 9.5h）",
    "",
    "交通費：阿波座↔森ノ宮 往復 ¥480/日（片道¥240×2）",
    "　出勤 9日 × ¥480 = ¥4,320（リモート日は対象外）",
]
build(os.path.join(BASE, "請求書_勝矢夏帆_2026年9月分.pdf"),
      "2026-09", "2026/09/30", "", sep_items, remarks=sep_remarks)


# ===== 2026年10月度（時給制・消費税7%）=====
oct_items = [
    ("10月度 基本料金（100時間）", 140000, 9800),
    ("超過勤務（25時間 × ¥1,400）", 35000, 2450),
    ("10月 交通費（阿波座↔森ノ宮 往復 ¥480×7日）", 3360, 0),
]
oct_remarks = [
    "基本料金：100時間 = ¥140,000（＋税7%）",
    "超過勤務：25h × ¥1,400 = ¥35,000（＋税7%）",
    "　（実稼働 125時間 − 契約 100時間 = 25時間）",
    "",
    "交通費：阿波座↔森ノ宮 往復 ¥480/日（片道¥240×2）",
    "　出勤 7日 × ¥480 = ¥3,360（リモート日は対象外）",
    "",
    "※今月より消費税（調整額）は7%で計上",
]
build(os.path.join(BASE, "請求書_勝矢夏帆_2026年10月分.pdf"),
      "2026-10", "2026/10/31", "", oct_items, remarks=oct_remarks,
      adj_label="調整額（7%）")


# ===== 2026年11月度（基本のみ・消費税7%）=====
nov_items = [
    ("11月度 業務委託料（100時間）", 140000, 9800),
    ("11月 交通費（阿波座↔森ノ宮 往復 ¥480×6日）", 2880, 0),
    ("撮影 立替費用（実費）", 2970, 0),
]
nov_remarks = [
    "業務委託料：100時間 = ¥140,000（＋税7%）",
    "",
    "交通費：阿波座↔森ノ宮 往復 ¥480/日（片道¥240×2）",
    "　出勤日：11/5・11・12・13・16・26（6日）",
    "　6日 × ¥480 = ¥2,880（上限 月8回）",
    "",
    "撮影 立替費用（実費・領収書別途）",
    "　ギフトサック（ダイソー）¥110",
    "　ブーケ（青山フラワーマーケット）¥2,860",
    "　立替 計 ¥2,970",
    "　※サンタ衣装はあやか様ご購入のため除外",
]
build(os.path.join(BASE, "請求書_勝矢夏帆_2026年11月分.pdf"),
      "2026-11", "2026/11/30", "", nov_items, remarks=nov_remarks,
      adj_label="調整額（7%）")
