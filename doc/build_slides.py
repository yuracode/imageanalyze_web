# -*- coding: utf-8 -*-
"""中学生向け・画像解析AIアプリ「課題」説明スライド生成スクリプト。

明るく楽しい雰囲気で、デモの全ステップ（ラベル→顔→日本語→翻訳→有名人→実況）を
ステップ形式で紹介し、途中の2つの穴埋め課題（japanese.py / text.py）を強調する。

    ./venv/Scripts/python.exe build_slides.py
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

# ---------------------------------------------------------------------------
# 色・フォント
# ---------------------------------------------------------------------------
INK      = RGBColor(0x22, 0x22, 0x2A)   # 濃い文字色
WHITE    = RGBColor(0xFF, 0xFF, 0xFF)
CREAM    = RGBColor(0xFF, 0xFD, 0xF5)
CODE_BG  = RGBColor(0x1E, 0x1E, 0x2E)
CODE_TX  = RGBColor(0xE6, 0xE6, 0xF0)
CODE_CMT = RGBColor(0x8A, 0x8A, 0xA0)
GREENOK  = RGBColor(0x22, 0xC5, 0x5E)
REDNG    = RGBColor(0xFF, 0x5A, 0x5A)

# ビビッドなアクセント色（ステップごとに切り替えて元気に）
BLUE   = RGBColor(0x2E, 0x86, 0xFF)
GREEN  = RGBColor(0x22, 0xC5, 0x5E)
ORANGE = RGBColor(0xFF, 0x8A, 0x1A)
PINK   = RGBColor(0xFF, 0x4D, 0x8D)
PURPLE = RGBColor(0xA8, 0x55, 0xF7)
TEAL   = RGBColor(0x14, 0xB8, 0xA6)
YELLOW = RGBColor(0xF5, 0xB3, 0x00)
RED    = RGBColor(0xFF, 0x52, 0x52)

FONT      = "Meiryo"
FONT_BOLD = "Meiryo"
FONT_CODE = "Consolas"

# ---------------------------------------------------------------------------
prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)
SW, SH = prs.slide_width, prs.slide_height
BLANK = prs.slide_layouts[6]


def slide(bg=CREAM):
    s = prs.slides.add_slide(BLANK)
    r = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SW, SH)
    r.fill.solid(); r.fill.fore_color.rgb = bg
    r.line.fill.background()
    r.shadow.inherit = False
    return s


def rect(s, shape, x, y, w, h, fill=None, line=None, line_w=None, round_=0.12):
    sp = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid(); sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line; sp.line.width = Pt(line_w or 1.5)
    sp.shadow.inherit = False
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        try:
            sp.adjustments[0] = round_
        except Exception:
            pass
    return sp


def _set_run(r, text, size, color, bold, font, italic=False):
    r.text = text
    r.font.size = Pt(size)
    r.font.color.rgb = color
    r.font.bold = bold
    r.font.italic = italic
    r.font.name = font
    # 日本語も同じフォントに
    rPr = r._r.get_or_add_rPr()
    ea = rPr.makeelement(qn('a:ea'), {'typeface': font})
    cs = rPr.makeelement(qn('a:cs'), {'typeface': font})
    rPr.append(ea); rPr.append(cs)


def text(s, x, y, w, h, lines, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
         wrap=True):
    """lines: [(text, size, color, bold, font?), ...] or list of paragraphs
    where each paragraph is a list of run-tuples."""
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Emu(0)
    tf.margin_top = tf.margin_bottom = Emu(0)
    def flatten(para):
        # run-tuple = tuple whose first element is a str
        if isinstance(para, tuple) and para and isinstance(para[0], str):
            return [para]
        out = []
        for el in para:
            out.extend(flatten(el))
        return out

    first = True
    for para in lines:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.alignment = align
        for spec in flatten(para):
            t, sz, col, bd = spec[0], spec[1], spec[2], spec[3]
            fnt = spec[4] if len(spec) > 4 else FONT
            r = p.add_run()
            _set_run(r, t, sz, col, bd, fnt)
    return tb


def emoji_badge(s, x, y, d, color, glyph):
    """丸い色付きバッジに絵文字。"""
    rect(s, MSO_SHAPE.OVAL, x, y, d, d, fill=color)
    text(s, x, y, d, d, [[(glyph, d * 46, WHITE, True)]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def confetti(s, colors):
    """画面隅に小さな丸を散らして楽しい雰囲気。"""
    import random
    random.seed(7)
    for _ in range(26):
        x = random.uniform(0, 13.0)
        y = random.uniform(0, 7.2)
        if 2.2 < x < 11 and 1.2 < y < 6.2:   # 中央は避ける
            continue
        d = random.uniform(0.12, 0.28)
        rect(s, MSO_SHAPE.OVAL, x, y, d, d, fill=random.choice(colors))


# ===========================================================================
# 1. タイトル
# ===========================================================================
s = slide(RGBColor(0x0E, 0x12, 0x2B))
confetti(s, [BLUE, GREEN, ORANGE, PINK, PURPLE, TEAL, YELLOW])
text(s, 0.8, 1.7, 11.7, 1.2,
     [[("🚀 AIエンジニア 見習いミッション", 30, YELLOW, True)]],
     align=PP_ALIGN.CENTER)
text(s, 0.6, 2.6, 12.1, 2.0,
     [[("画像を丸ごと", 54, WHITE, True)],
      [("AIで解析せよ！", 66, RGBColor(0x6E, 0xC8, 0xFF), True)]],
     align=PP_ALIGN.CENTER)
rect(s, MSO_SHAPE.ROUNDED_RECTANGLE, 3.9, 5.2, 5.5, 0.9, fill=PINK, round_=0.5)
text(s, 3.9, 5.2, 5.5, 0.9,
     [[("キミはこのアプリを完成できるか⁉", 20, WHITE, True)]],
     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
text(s, 0.6, 6.5, 12.1, 0.6,
     [[("カメラ × クラウドAI（AWS）で遊ぶ Web アプリ", 16,
        RGBColor(0xBB, 0xC4, 0xE0), False)]],
     align=PP_ALIGN.CENTER)

# ===========================================================================
# 2. 今日のミッション
# ===========================================================================
s = slide(CREAM)
rect(s, MSO_SHAPE.ROUNDED_RECTANGLE, 0.7, 0.5, 12.0, 1.1, fill=BLUE, round_=0.25)
text(s, 0.7, 0.5, 12.0, 1.1,
     [[("🎯 今日のミッション", 34, WHITE, True)]],
     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

text(s, 1.0, 1.9, 11.3, 1.2,
     [[("カメラで写した写真を、", 26, INK, False)],
      [("AI が「これ何？」を次々に言い当てる", 30, BLUE, True)],
      [[("アプリを ", 26, INK, False), ("キミの手で完成させよう！", 28, PINK, True)]]])

cards = [
    (ORANGE, "🧩", "2つの機能が\nわざと壊してある"),
    (GREEN,  "🔧", "コードを直して\n復活させる"),
    (PURPLE, "🎉", "最後はAIが写真を\n実況してフィナーレ"),
]
cx = 1.0
for col, gl, tx in cards:
    rect(s, MSO_SHAPE.ROUNDED_RECTANGLE, cx, 3.6, 3.6, 3.0, fill=WHITE,
         line=col, line_w=3, round_=0.10)
    emoji_badge(s, cx + 1.3, 3.9, 1.0, col, gl)
    text(s, cx + 0.2, 5.1, 3.2, 1.4,
         [[(line, 20, INK, True)] for line in tx.split("\n")],
         align=PP_ALIGN.CENTER)
    cx += 3.95

# ===========================================================================
# 3. どんなアプリ？
# ===========================================================================
s = slide(WHITE)
rect(s, MSO_SHAPE.ROUNDED_RECTANGLE, 0.7, 0.5, 12.0, 1.1, fill=TEAL, round_=0.25)
text(s, 0.7, 0.5, 12.0, 1.1,
     [[("📱 どんなアプリ？", 34, WHITE, True)]],
     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

text(s, 1.0, 1.9, 11.3, 0.9,
     [[[("スマホやPCのカメラで撮る → ", 24, INK, False),
        ("クラウドのAIが解析", 26, TEAL, True),
        (" → 結果が画面に！", 24, INK, False)]]])

items = [
    (BLUE,   "🤖", "AWS Rekognition", "モノ・顔・文字・有名人を見つける"),
    (ORANGE, "🌐", "AWS Translate", "外国語を日本語にほんやく"),
    (PINK,   "🔊", "AWS Polly", "文章を声にする（音声合成）"),
    (PURPLE, "✨", "生成AI Claude", "写真を見て考え、しゃべる"),
]
y = 3.1
for col, gl, name, desc in items:
    rect(s, MSO_SHAPE.ROUNDED_RECTANGLE, 1.0, y, 11.3, 0.85, fill=CREAM,
         line=col, line_w=2, round_=0.5)
    emoji_badge(s, 1.15, y + 0.11, 0.62, col, gl)
    text(s, 2.05, y, 10.0, 0.85,
         [[[(name + "　", 21, col, True), (desc, 19, INK, False)]]],
         anchor=MSO_ANCHOR.MIDDLE)
    y += 1.02

# ===========================================================================
# 4. ステップ地図（全体像）
# ===========================================================================
s = slide(RGBColor(0x0E, 0x12, 0x2B))
text(s, 0.7, 0.5, 12.0, 1.0,
     [[("🗺 ステップ地図 ぜんぶで6ステージ", 32, YELLOW, True)]],
     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

steps = [
    (BLUE,   "🏷", "STEP 1", "物体検出", "写ってるモノを当てる"),
    (GREEN,  "😀", "STEP 2", "顔検出", "年齢・気持ちを推定"),
    (ORANGE, "🈁", "STEP 3", "日本語よみとり", "★課題① 文字を読む"),
    (PINK,   "🌐", "STEP 4", "翻訳", "★課題② 和訳する"),
    (PURPLE, "⭐", "STEP 5", "有名人検出", "だれか当てる"),
    (RED,    "🎤", "STEP 6", "AI実況", "写真をしゃべる！"),
]
# 3列×2段のカード
col_w, row_h = 3.85, 2.55
x0, y0 = 0.85, 1.75
for i, (col, gl, tag, name, desc) in enumerate(steps):
    r, c = divmod(i, 3)
    x = x0 + c * (col_w + 0.05)
    y = y0 + r * (row_h + 0.2)
    star = tag in ("STEP 3", "STEP 4") if False else name in ("日本語よみとり", "翻訳")
    rect(s, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, col_w, row_h, fill=WHITE,
         line=(YELLOW if star else col), line_w=(4 if star else 2), round_=0.09)
    emoji_badge(s, x + 0.25, y + 0.25, 0.85, col, gl)
    text(s, x + 1.25, y + 0.28, col_w - 1.4, 0.8,
         [[(tag, 16, col, True)], [(name, 22, INK, True)]])
    text(s, x + 0.3, y + 1.5, col_w - 0.6, 0.9,
         [[(desc, 17, (PINK if star else INK), star)]])
text(s, 0.7, 6.95, 12.0, 0.5,
     [[("★ の2ステージがキミの課題だ！", 18, YELLOW, True)]],
     align=PP_ALIGN.CENTER)


# ---------------------------------------------------------------------------
# ステップ詳細スライドの共通レイアウト
# ---------------------------------------------------------------------------
def step_slide(accent, tag, glyph, title, lead, bullets, note=None):
    s = slide(WHITE)
    # 左の色帯
    rect(s, MSO_SHAPE.RECTANGLE, 0, 0, 3.6, 7.5, fill=accent)
    emoji_badge(s, 1.1, 1.0, 1.4, WHITE, glyph)
    # バッジの絵文字は白背景だと見えないので上書き
    text(s, 1.1, 1.0, 1.4, 1.4, [[(glyph, 60, accent, True)]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    text(s, 0.3, 2.7, 3.0, 1.2,
         [[(tag, 24, WHITE, True)]], align=PP_ALIGN.CENTER)
    text(s, 0.25, 3.3, 3.1, 2.0,
         [[(title, 34, WHITE, True)]], align=PP_ALIGN.CENTER)
    # 右側 本文
    text(s, 4.1, 0.7, 8.7, 1.2, [[(lead, 26, accent, True)]])
    y = 2.0
    for b in bullets:
        rect(s, MSO_SHAPE.OVAL, 4.1, y + 0.12, 0.22, 0.22, fill=accent)
        text(s, 4.55, y, 8.3, 0.9, [[(b, 20, INK, False)]],
             anchor=MSO_ANCHOR.TOP)
        y += 0.85
    if note:
        rect(s, MSO_SHAPE.ROUNDED_RECTANGLE, 4.1, 6.3, 8.7, 0.85,
             fill=CREAM, line=accent, line_w=2, round_=0.3)
        text(s, 4.4, 6.3, 8.1, 0.85, [[(note, 17, INK, True)]],
             anchor=MSO_ANCHOR.MIDDLE)
    return s


# ===========================================================================
# 5. STEP1 物体検出
# ===========================================================================
step_slide(BLUE, "STEP 1", "🏷", "物体検出",
           "写ってるモノを AI が当てる！",
           ["カメラや画像の中の「モノ」を見つけるよ",
            "「人」「車」「イヌ」…を 日本語ラベル で一覧表示",
            "AWS Rekognition が検出 → Translate が和訳",
            "まずは一番かんたん。ここでウォームアップ！"],
           note="💡 英語のラベルを日本語に直して見せているよ")

# ===========================================================================
# 6. STEP2 顔検出
# ===========================================================================
step_slide(GREEN, "STEP 2", "😀", "顔検出",
           "顔から気持ちまで読む！",
           ["顔の位置を四角で囲むよ",
            "年齢・性別を推定してくれる",
            "「笑ってる？」「おこってる？」感情まで当てる",
            "みんなの顔で試すと超盛り上がる場面！"],
           note="😲 自分の“推定年齢”が出た瞬間、教室がざわつく…！")

# ===========================================================================
# 7. STEP3 日本語よみとり ← 課題①
# ===========================================================================
s = slide(WHITE)
rect(s, MSO_SHAPE.RECTANGLE, 0, 0, 13.333, 1.25, fill=ORANGE)
text(s, 0.6, 0, 12.1, 1.25,
     [[[("🈁 STEP 3　日本語よみとり　", 30, WHITE, True),
        ("★課題①", 30, RGBColor(0xFF, 0xF0, 0x00), True)]]],
     anchor=MSO_ANCHOR.MIDDLE)
text(s, 0.7, 1.5, 12.0, 0.7,
     [[[("生成AI（Claude）が写真の中の", 22, INK, False),
        ("日本語の文字", 24, ORANGE, True),
        ("を読む！", 22, INK, False)]]])

# 壊れているコード
rect(s, MSO_SHAPE.ROUNDED_RECTANGLE, 0.7, 2.35, 5.85, 2.7, fill=CODE_BG, round_=0.06)
text(s, 0.95, 2.5, 5.4, 0.5, [[[("😵 いまの状態（動かない）", 16, REDNG, True)]]])
text(s, 0.95, 3.05, 5.4, 2.0,
     [[[("def read_japanese_text(img):", 12.5, CODE_TX, False, FONT_CODE)]],
      [[('    text = ""', 13, REDNG, True, FONT_CODE)]],
      [[("    # text = invoke_bedrock_", 12.5, CODE_CMT, False, FONT_CODE)]],
      [[("    #   vision(...)", 12.5, CODE_CMT, False, FONT_CODE)]]])

# 直したコード
rect(s, MSO_SHAPE.ROUNDED_RECTANGLE, 6.85, 2.35, 5.75, 2.7, fill=CODE_BG, round_=0.06)
text(s, 7.1, 2.5, 5.3, 0.5, [[[("😆 こう直す（復活！）", 16, GREENOK, True)]]])
text(s, 7.1, 3.05, 5.3, 2.0,
     [[[("def read_japanese_text(img):", 12.5, CODE_TX, False, FONT_CODE)]],
      [[("    text = invoke_bedrock_", 13, GREENOK, True, FONT_CODE)]],
      [[("      vision(", 13, GREENOK, True, FONT_CODE)]],
      [[("        img, _PROMPT,", 13, GREENOK, True, FONT_CODE)]],
      [[('        media_type="image/jpeg")', 12.5, GREENOK, True, FONT_CODE)]]])

rect(s, MSO_SHAPE.ROUNDED_RECTANGLE, 0.7, 5.35, 11.9, 1.7, fill=CREAM,
     line=ORANGE, line_w=2.5, round_=0.12)
text(s, 1.0, 5.5, 11.4, 1.5,
     [[[("やること：", 20, ORANGE, True),
        ('　text = "" を消して、コメント「#」を外すだけ！', 20, INK, True)]],
      [[("ポイント：", 18, ORANGE, True),
        ("　Claude に画像とお願い文を渡すと、文字を読んで返してくれる。", 18, INK, False)]],
      [[("　　　　　　Rekognition は日本語が苦手 → だから生成AIの出番！", 16, RGBColor(0x66,0x66,0x66), False)]]])

# ===========================================================================
# 8. STEP4 翻訳 ← 課題②
# ===========================================================================
s = slide(WHITE)
rect(s, MSO_SHAPE.RECTANGLE, 0, 0, 13.333, 1.25, fill=PINK)
text(s, 0.6, 0, 12.1, 1.25,
     [[[("🌐 STEP 4　翻訳　", 30, WHITE, True),
        ("★課題②", 30, RGBColor(0xFF, 0xF0, 0x00), True)]]],
     anchor=MSO_ANCHOR.MIDDLE)
text(s, 0.7, 1.5, 12.0, 0.7,
     [[[("画像の中の文字を見つけて、", 22, INK, False),
        ("日本語に翻訳", 24, PINK, True),
        ("して重ねて表示！", 22, INK, False)]]])

rect(s, MSO_SHAPE.ROUNDED_RECTANGLE, 0.7, 2.35, 5.85, 2.7, fill=CODE_BG, round_=0.06)
text(s, 0.95, 2.5, 5.4, 0.5, [[[("😵 いまの状態（動かない）", 16, REDNG, True)]]])
text(s, 0.95, 3.1, 5.4, 2.0,
     [[[("def translate_text(img):", 12.5, CODE_TX, False, FONT_CODE)]],
      [[('    resp = {"Text', 13, REDNG, True, FONT_CODE)]],
      [[('        Detections": []}', 13, REDNG, True, FONT_CODE)]],
      [[("    # resp = rekognition()", 12.5, CODE_CMT, False, FONT_CODE)]],
      [[("    #   .detect_text(...)", 12.5, CODE_CMT, False, FONT_CODE)]]])

rect(s, MSO_SHAPE.ROUNDED_RECTANGLE, 6.85, 2.35, 5.75, 2.7, fill=CODE_BG, round_=0.06)
text(s, 7.1, 2.5, 5.3, 0.5, [[[("😆 こう直す（復活！）", 16, GREENOK, True)]]])
text(s, 7.1, 3.1, 5.3, 2.0,
     [[[("def translate_text(img):", 12.5, CODE_TX, False, FONT_CODE)]],
      [[("    resp = rekognition()", 13, GREENOK, True, FONT_CODE)]],
      [[("      .detect_text(", 13, GREENOK, True, FONT_CODE)]],
      [[("        Image={", 13, GREENOK, True, FONT_CODE)]],
      [[('        "Bytes": ...})', 13, GREENOK, True, FONT_CODE)]]])

rect(s, MSO_SHAPE.ROUNDED_RECTANGLE, 0.7, 5.35, 11.9, 1.7, fill=CREAM,
     line=PINK, line_w=2.5, round_=0.12)
text(s, 1.0, 5.5, 11.4, 1.5,
     [[[("やること：", 20, PINK, True),
        ("　空っぽの resp を、ちゃんと文字検出する行に入れかえる！", 20, INK, True)]],
      [[("ポイント：", 18, PINK, True),
        ("　Rekognition で文字を検出 → Translate で日本語に → 画像に重ねる。", 18, INK, False)]],
      [[("　　　　　　検出できないと resp が空 → 何も翻訳されない、が今の状態。", 16, RGBColor(0x66,0x66,0x66), False)]]])

# ===========================================================================
# 9. STEP5 有名人検出
# ===========================================================================
step_slide(PURPLE, "STEP 5", "⭐", "有名人検出",
           "この人、だあれ？",
           ["写真の顔が 有名人 かどうかを判定",
            "当たると名前が出る！",
            "スポーツ選手や俳優の写真で試すと大盛り上がり",
            "AWS Rekognition の“有名人モード”を使うよ"],
           note="🌟 「うわ当たった！」がいちばん出るステージ")

# ===========================================================================
# 10. STEP6 フィナーレ AI実況
# ===========================================================================
s = slide(RGBColor(0x1A, 0x0B, 0x2E))
confetti(s, [PINK, PURPLE, YELLOW, TEAL, GREEN, ORANGE])
text(s, 0.7, 0.7, 12.0, 1.0,
     [[("🎤 STEP 6　フィナーレ：AI実況ガイド", 34, YELLOW, True)]],
     align=PP_ALIGN.CENTER)
text(s, 0.7, 1.9, 12.0, 1.2,
     [[("これまでの全部が合体！", 30, WHITE, True)],
      [("AIが写真を見て“しゃべって実況”＆質問にも答える", 24, RGBColor(0xCF,0xB8,0xFF), True)]],
     align=PP_ALIGN.CENTER)

combo = [
    (PURPLE, "✨", "生成AI", "写真を見て\n言葉を考える"),
    (BLUE,   "＋", "", ""),
    (ORANGE, "🔊", "音声合成", "その言葉を\n声に出す"),
    (RED,    "＝", "", ""),
    (PINK,   "🎤", "AI実況", "写真を\nしゃべる！"),
]
x = 1.15
for col, gl, name, desc in combo:
    if name == "":
        text(s, x, 3.7, 0.9, 1.2, [[(gl, 44, WHITE, True)]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        x += 1.05
        continue
    rect(s, MSO_SHAPE.ROUNDED_RECTANGLE, x, 3.35, 3.0, 2.4, fill=WHITE,
         line=col, line_w=3, round_=0.1)
    emoji_badge(s, x + 1.05, 3.55, 0.9, col, gl)
    text(s, x + 0.1, 4.55, 2.8, 0.5, [[(name, 22, col, True)]],
         align=PP_ALIGN.CENTER)
    text(s, x + 0.1, 5.0, 2.8, 0.8,
         [[(ln, 15, INK, False)] for ln in desc.split("\n")],
         align=PP_ALIGN.CENTER)
    x += 3.35

text(s, 0.7, 6.5, 12.0, 0.7,
     [[("👏 ここまで動かせたら、キミはもう立派なAIエンジニア！", 22, YELLOW, True)]],
     align=PP_ALIGN.CENTER)

# ===========================================================================
# 11. 課題まとめ（どこを直す？）
# ===========================================================================
s = slide(WHITE)
rect(s, MSO_SHAPE.ROUNDED_RECTANGLE, 0.7, 0.5, 12.0, 1.1, fill=INK, round_=0.25)
text(s, 0.7, 0.5, 12.0, 1.1,
     [[("🧩 キミの課題は この2ヶ所だけ！", 32, WHITE, True)]],
     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

for i, (col, gl, f, name, todo) in enumerate([
    (ORANGE, "🈁", "detectors/japanese.py", "課題① 日本語よみとり",
     'text = "" を消して invoke_bedrock_vision(...) を復活'),
    (PINK,   "🌐", "detectors/text.py", "課題② 翻訳",
     "空の resp を rekognition().detect_text(...) に入れかえ"),
]):
    y = 2.0 + i * 2.4
    rect(s, MSO_SHAPE.ROUNDED_RECTANGLE, 0.9, y, 11.5, 2.1, fill=CREAM,
         line=col, line_w=3, round_=0.08)
    emoji_badge(s, 1.2, y + 0.55, 1.0, col, gl)
    text(s, 2.5, y + 0.25, 9.7, 0.7, [[(name, 26, col, True)]])
    text(s, 2.5, y + 0.95, 9.7, 0.5,
         [[[("ファイル：", 17, INK, True), (f, 18, col, True, FONT_CODE)]]])
    text(s, 2.5, y + 1.45, 9.7, 0.5,
         [[[("やること：", 17, INK, True), (todo, 17, INK, False)]]])

text(s, 0.7, 6.95, 12.0, 0.5,
     [[("直したらアプリを再読み込み → 動くか試そう！", 18, INK, True)]],
     align=PP_ALIGN.CENTER)

# ===========================================================================
# 12. やってみよう（進め方）
# ===========================================================================
s = slide(RGBColor(0x0E, 0x12, 0x2B))
text(s, 0.7, 0.6, 12.0, 1.0,
     [[("🏁 さあ、やってみよう！", 34, YELLOW, True)]],
     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

flow = [
    (BLUE,   "1", "アプリを起動", "ブラウザで開く"),
    (GREEN,  "2", "動くステップで遊ぶ", "ラベル・顔で慣れる"),
    (ORANGE, "3", "課題①②を直す", "コードを2ヶ所"),
    (PINK,   "4", "もう一回ためす", "全部動くか確認"),
    (PURPLE, "5", "AI実況で優勝", "フィナーレ🎉"),
]
x = 0.7
for col, num, title, desc in flow:
    rect(s, MSO_SHAPE.ROUNDED_RECTANGLE, x, 2.3, 2.35, 3.0, fill=WHITE,
         line=col, line_w=3, round_=0.1)
    emoji_badge(s, x + 0.75, 2.55, 0.85, col, num)
    text(s, x + 0.1, 3.6, 2.15, 0.9, [[(title, 18, INK, True)]],
         align=PP_ALIGN.CENTER)
    text(s, x + 0.1, 4.5, 2.15, 0.7, [[(desc, 14, RGBColor(0x55,0x55,0x66), False)]],
         align=PP_ALIGN.CENTER)
    x += 2.5

text(s, 0.7, 6.0, 12.0, 1.0,
     [[("こまったら…「どこが違う？」を先生やAIに聞いてOK！", 22, WHITE, True)],
      [("まちがえても大丈夫。試して直すのがプログラミング！", 20, RGBColor(0x9A,0xC4,0xFF), True)]],
     align=PP_ALIGN.CENTER)

# ===========================================================================
# 13. 完成おめでとう
# ===========================================================================
s = slide(RGBColor(0x10, 0x25, 0x1E))
confetti(s, [YELLOW, GREEN, TEAL, ORANGE, PINK, BLUE])
text(s, 0.6, 2.3, 12.1, 2.2,
     [[("🎉 かんせい おめでとう！ 🎉", 46, YELLOW, True)],
      [("キミの手でAIアプリがフル稼働！", 30, WHITE, True)]],
     align=PP_ALIGN.CENTER)
rect(s, MSO_SHAPE.ROUNDED_RECTANGLE, 3.4, 4.9, 6.5, 0.95, fill=PINK, round_=0.5)
text(s, 3.4, 4.9, 6.5, 0.95,
     [[("次はどんな機能を足す？ 🤔", 22, WHITE, True)]],
     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

# ---------------------------------------------------------------------------
OUT = "課題ステップ説明_中学生向け.pptx"
prs.save(OUT)
print("saved:", OUT, "/ slides:", len(prs.slides._sldIdLst))
