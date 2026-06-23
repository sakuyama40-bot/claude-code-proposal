from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

# ===== カラー定義（ライトテーマ）=====
BG_MAIN    = RGBColor(0xF2, 0xF6, 0xFC)   # メイン背景：淡い青白
BG_CARD    = RGBColor(0xFF, 0xFF, 0xFF)   # カード：白
BG_HEADER  = RGBColor(0xE4, 0xED, 0xFA)   # ヘッダー帯：薄青
DARK_TEXT  = RGBColor(0x0D, 0x1B, 0x3E)   # 濃紺テキスト
MID_TEXT   = RGBColor(0x3A, 0x4A, 0x6A)   # 中間テキスト
LIGHT_TEXT = RGBColor(0x66, 0x77, 0x99)   # 薄いテキスト
ACC_BLUE   = RGBColor(0x00, 0x6E, 0xE6)   # アクセントブルー
ACC_TEAL   = RGBColor(0x00, 0xA8, 0x88)   # ティール
ACC_ORANGE = RGBColor(0xF0, 0x6A, 0x20)   # オレンジ
ACC_YELLOW = RGBColor(0xF5, 0xA6, 0x00)   # ゴールド
ACC_GREEN  = RGBColor(0x22, 0xA3, 0x5E)   # グリーン
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
BORDER     = RGBColor(0xC8, 0xD8, 0xF0)   # 薄ボーダー

prs = Presentation()
prs.slide_width  = Inches(13.33)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]

# ===== ユーティリティ =====
def rect(slide, l, t, w, h, fill=None, border=None, bw=1.0):
    s = slide.shapes.add_shape(1, Inches(l), Inches(t), Inches(w), Inches(h))
    if fill:
        s.fill.solid(); s.fill.fore_color.rgb = fill
    else:
        s.fill.background()
    if border:
        s.line.color.rgb = border; s.line.width = Pt(bw)
    else:
        s.line.fill.background()
    return s

def txt(slide, text, l, t, w, h, size=14, bold=False, color=DARK_TEXT,
        align=PP_ALIGN.LEFT, italic=False, wrap=True, font="Yu Gothic"):
    tb = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = wrap
    p = tf.paragraphs[0]; p.alignment = align
    r = p.add_run()
    r.text = text
    r.font.size = Pt(size); r.font.bold = bold; r.font.italic = italic
    r.font.color.rgb = color; r.font.name = font
    return tb

def light_bg(slide):
    rect(slide, 0, 0, 13.33, 7.5, fill=BG_MAIN)

def top_bar(slide, color=ACC_BLUE, h=0.07):
    rect(slide, 0, 0, 13.33, h, fill=color)

def bottom_bar(slide):
    rect(slide, 0, 7.18, 13.33, 0.32, fill=BG_HEADER)
    txt(slide, "株式会社ラフ  |  Claude Code 導入支援コンサルティング",
        0, 7.21, 13.33, 0.27, size=9, color=LIGHT_TEXT, align=PP_ALIGN.CENTER)

def badge(slide, label, l, t, color=ACC_BLUE):
    rect(slide, l, t, 2.4, 0.32, fill=color)
    txt(slide, label, l+0.05, t+0.02, 2.3, 0.28, size=10, bold=True,
        color=WHITE, align=PP_ALIGN.CENTER)

def card(slide, l, t, w, h, fill=BG_CARD, border=ACC_BLUE, bw=1.5):
    rect(slide, l, t, w, h, fill=fill, border=border, bw=bw)

def heading(slide, text, l=0.35, t=0.5):
    txt(slide, text, l, t, 12.5, 0.75, size=26, bold=True, color=DARK_TEXT)

# ===========================================================
# Slide 1: タイトル
# ===========================================================
s1 = prs.slides.add_slide(BLANK)
light_bg(s1)
# 左帯
rect(s1, 0, 0, 5.2, 7.5, fill=ACC_BLUE)
rect(s1, 5.2, 0, 0.12, 7.5, fill=ACC_TEAL)

# 左側（白文字）
txt(s1, "株式会社ラフ　presents", 0.4, 0.5, 4.5, 0.5, size=11,
    color=RGBColor(0xBB,0xDD,0xFF), italic=True)
txt(s1, "Claude Code で実現する", 0.4, 1.2, 4.8, 0.8, size=26, bold=True, color=WHITE)
txt(s1, "業務自動化革命", 0.4, 1.95, 4.8, 1.1, size=46, bold=True, color=WHITE)
rect(s1, 0.4, 3.1, 4.2, 0.05, fill=RGBColor(0xAA,0xDD,0xFF))
txt(s1, "コピペ・手作業ゼロへ。AIが現場を変える",
    0.4, 3.2, 4.8, 0.55, size=13, color=RGBColor(0xCC,0xEE,0xFF), italic=True)

# 右側（淡背景）
card(s1, 5.6, 0.6, 7.4, 6.0, fill=BG_CARD, border=BORDER, bw=1)
txt(s1, "このご提案でわかること", 5.85, 0.85, 6.9, 0.45,
    size=15, bold=True, color=ACC_BLUE)
rect(s1, 5.85, 1.28, 6.8, 0.04, fill=ACC_BLUE)

bullets = [
    ("Claude Code が業務自動化の中心になる理由"),
    ("情報収集から実行まで一気通貫でできる仕組み"),
    ("コピペ作業が完全になくなるメカニズム"),
    ("御社でそのまま使える自動化の具体例"),
    ("導入プランと投資対効果"),
]
for i, b in enumerate(bullets):
    card(s1, 5.85, 1.4 + i*0.9, 6.8, 0.75,
         fill=BG_HEADER, border=BORDER, bw=1)
    txt(s1, "  " + b, 5.95, 1.48 + i*0.9, 6.6, 0.6,
        size=12, color=DARK_TEXT)

bottom_bar(s1)

# ===========================================================
# Slide 2: 問題提起①（画像：同じ定型作業繰り返し）
# ===========================================================
s2a = prs.slides.add_slide(BLANK)
light_bg(s2a)
top_bar(s2a, ACC_ORANGE)
badge(s2a, "PROBLEM  1/3", 0.35, 0.13, ACC_ORANGE)
txt(s2a, "今の業務、こんな悩みはありませんか？", 3.0, 0.13, 9.8, 0.38,
    size=16, bold=True, color=DARK_TEXT)

s2a.shapes.add_picture(
    "C:/Users/sakuy/OneDrive/Desktop/同じ定型作業繰り返し.png",
    Inches(1.0), Inches(0.6), Inches(11.33), Inches(6.55))

bottom_bar(s2a)

# ===========================================================
# Slide 3: 問題提起②（画像：外注はコスト高い）
# ===========================================================
s2b = prs.slides.add_slide(BLANK)
light_bg(s2b)
top_bar(s2b, ACC_ORANGE)
badge(s2b, "PROBLEM  2/3", 0.35, 0.13, ACC_ORANGE)
txt(s2b, "今の業務、こんな悩みはありませんか？", 3.0, 0.13, 9.8, 0.38,
    size=16, bold=True, color=DARK_TEXT)

s2b.shapes.add_picture(
    "C:/Users/sakuy/OneDrive/Desktop/外注はコスト高い.png",
    Inches(1.0), Inches(0.6), Inches(11.33), Inches(6.55))

bottom_bar(s2b)

# ===========================================================
# Slide 4: 現状の課題まとめ（4グリッド）
# ===========================================================
s2 = prs.slides.add_slide(BLANK)
light_bg(s2)
top_bar(s2, ACC_ORANGE)
badge(s2, "PROBLEM  3/3", 0.35, 0.13, ACC_ORANGE)
heading(s2, "今の業務、こんな悩みはありませんか？")

problems = [
    ("📋", "AIコードのコピペ作業が終わらない",
     "Gemini・ChatGPTで生成 → VS Codeへ手動貼り付け → エラー修正 → また貼り直し…\nこの往復が毎回発生しており、本来の業務が進まない"),
    ("⏱", "同じ定型作業を毎日繰り返している",
     "メール返信・日報作成・請求書処理・報告書まとめ…\n誰かがやらないといけない反復業務が積み重なり続ける"),
    ("🔄", "AIツールが増えて管理が煩雑になった",
     "Gemini / ChatGPT / NotebookLM / GAS… \nツール間の連携がなく、人間が「つなぎ役」になっている"),
    ("💰", "自動化したいが、外注するとコストと時間がかかる",
     "外注すると数十万〜、納期も数ヶ月…\n社内に技術者がいないと手が出せない現実"),
]
for i, (icon, title, desc) in enumerate(problems):
    col = i % 2; row = i // 2
    l = 0.35 + col * 6.5; t = 1.4 + row * 2.85
    card(s2, l, t, 6.2, 2.65, fill=BG_CARD, border=ACC_ORANGE, bw=1.5)
    txt(s2, icon + "  " + title, l+0.2, t+0.18, 5.8, 0.48,
        size=13, bold=True, color=ACC_ORANGE)
    rect(s2, l+0.2, t+0.65, 5.8, 0.03, fill=BORDER)
    txt(s2, desc, l+0.2, t+0.75, 5.8, 1.7, size=11, color=MID_TEXT)

bottom_bar(s2)

# ===========================================================
# Slide 3: パソコン環境設定相関図
# ===========================================================
s3 = prs.slides.add_slide(BLANK)
light_bg(s3)
top_bar(s3, ACC_BLUE)
badge(s3, "SOLUTION", 0.35, 0.13, ACC_BLUE)
heading(s3, "Claude Code が「業務自動化の司令塔」になる")

s3.shapes.add_picture(
    "C:/Users/sakuy/OneDrive/Desktop/パソコン環境設定相関図.png",
    Inches(0.3), Inches(1.35), Inches(6.8), Inches(5.0))

txt(s3, "各ツールの役割", 7.35, 1.35, 5.7, 0.45,
    size=14, bold=True, color=ACC_BLUE)
rect(s3, 7.35, 1.78, 5.7, 0.04, fill=ACC_BLUE)

roles = [
    ("Claude Code", ACC_BLUE,
     "全体を指揮するAI司令塔。コード生成・実行・修正・\nファイル操作を自律的に完結させる"),
    ("VS Code", ACC_TEAL,
     "Claude Codeが常駐する「作業部屋」。\nターミナルからClaude Codeに指示を出す"),
    ("Node.js", ACC_GREEN,
     "自動化スクリプトの実行エンジン。\nAPIの呼び出し・データ処理を担当"),
    ("GitHub", ACC_ORANGE,
     "コードの保存・バージョン管理。\n変更履歴を自動で記録しチームで共有"),
]
for i, (name, color, desc) in enumerate(roles):
    t = 1.9 + i * 1.3
    card(s3, 7.35, t, 5.7, 1.18, fill=BG_CARD, border=color, bw=2)
    txt(s3, name, 7.55, t+0.1, 5.3, 0.38, size=12, bold=True, color=color)
    txt(s3, desc, 7.55, t+0.5, 5.3, 0.6, size=10, color=MID_TEXT)

bottom_bar(s3)

# ===========================================================
# Slide 4: NotebookLM → Claude Code 相関図
# ===========================================================
s4 = prs.slides.add_slide(BLANK)
light_bg(s4)
top_bar(s4, ACC_TEAL)
badge(s4, "WORKFLOW", 0.35, 0.13, ACC_TEAL)
heading(s4, "情報収集から業務適用まで — 一気通貫の自動化サイクル")

s4.shapes.add_picture(
    "C:/Users/sakuy/OneDrive/Desktop/NotebookLMからclaude codeへの相関図.png",
    Inches(0.3), Inches(1.35), Inches(7.7), Inches(4.8))

steps = [
    ("STEP 1", "INPUT", ACC_BLUE,
     "YouTube動画・音声・文書を\nNotebookLMに読み込み\n自動で要点を整理・要約"),
    ("STEP 2", "GENERATE", ACC_TEAL,
     "Claude Codeが要約をもとに\n業務用スクリプト・ツールを\n自動生成"),
    ("STEP 3", "APPLY", ACC_GREEN,
     "生成ツールを御社の実業務に\n即時適用。改善サイクルを\n継続的に回す"),
]
for i, (step, label, color, desc) in enumerate(steps):
    t = 1.45 + i * 1.95
    card(s4, 8.25, t, 4.75, 1.8, fill=BG_CARD, border=color, bw=2)
    rect(s4, 8.25, t, 1.1, 1.8, fill=color)
    txt(s4, step, 8.25, t+0.35, 1.1, 0.4, size=9, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    txt(s4, label, 9.4, t+0.15, 3.4, 0.45, size=16, bold=True, color=color)
    txt(s4, desc, 9.4, t+0.62, 3.4, 1.1, size=10, color=MID_TEXT)
    if i < 2:
        txt(s4, "▼", 10.45, t+1.83, 0.6, 0.3,
            size=14, bold=True, color=color, align=PP_ALIGN.CENTER)

bottom_bar(s4)

# ===========================================================
# Slide 5: コピペ → Claude Code
# ===========================================================
s5 = prs.slides.add_slide(BLANK)
light_bg(s5)
top_bar(s5, ACC_BLUE)
badge(s5, "TRANSFORMATION", 0.35, 0.13, ACC_BLUE)
heading(s5, "「コピペ地獄」からの解放 — すべて VS Code 内で自律完結")

# Before
rect(s5, 0.35, 1.42, 5.9, 0.38, fill=ACC_ORANGE)
txt(s5, "BEFORE  — コピペの往復地獄", 0.55, 1.45, 5.7, 0.32,
    size=12, bold=True, color=WHITE)
card(s5, 0.35, 1.82, 5.9, 5.0, fill=RGBColor(0xFF,0xF5,0xF0), border=ACC_ORANGE, bw=1.5)
before = [
    "Geminiで「概要まとめ・コード生成」を依頼",
    "コードをコピーして VS Code に手動貼り付け",
    "実行 → エラー発生",
    "エラー内容をまたGeminiに貼り付けて修正依頼",
    "修正コードをまた VS Code に貼り付け",
    "この往復を何度も繰り返す...",
]
nums = ["1", "2", "3", "4", "5", "!"]
for i, (n, s) in enumerate(zip(nums, before)):
    clr = ACC_ORANGE if i==5 else DARK_TEXT
    bd = True if i==5 else False
    txt(s5, n + ".  " + s, 0.55, 1.98 + i*0.72, 5.6, 0.62,
        size=11, bold=bd, color=clr)

# Arrow
txt(s5, "⟹", 6.35, 3.8, 0.9, 0.9, size=38, bold=True,
    color=ACC_TEAL, align=PP_ALIGN.CENTER)

# After
rect(s5, 7.35, 1.42, 5.65, 0.38, fill=ACC_TEAL)
txt(s5, "AFTER  — Claude Code が全て自律完結", 7.5, 1.45, 5.5, 0.32,
    size=12, bold=True, color=WHITE)
card(s5, 7.35, 1.82, 5.65, 5.0, fill=RGBColor(0xF0,0xFD,0xF8), border=ACC_TEAL, bw=1.5)
after = [
    ("日本語で指示するだけ", "「〇〇の自動化スクリプトを作って」"),
    ("Claude Codeが直接ファイルを生成", "VS Code内のファイルに自動書き込み"),
    ("Node.jsでテスト実行", "エラーがあれば原因を特定して即修正"),
    ("成功するまで自律ループ", "コピペ不要・人間の手作業ゼロ"),
    ("完成！", "コードも完成品も全てローカルに自動保存"),
]
for i, (title, sub) in enumerate(after):
    t = 1.95 + i * 0.82
    rect(s5, 7.5, t+0.08, 0.05, 0.5, fill=ACC_TEAL)
    txt(s5, title, 7.65, t, 5.2, 0.38, size=12, bold=True, color=ACC_TEAL)
    txt(s5, sub, 7.65, t+0.38, 5.2, 0.38, size=10, color=MID_TEXT)

bottom_bar(s5)

# ===========================================================
# Slide 6: 活用事例 Page 1（6事例）
# ===========================================================
s6 = prs.slides.add_slide(BLANK)
light_bg(s6)
top_bar(s6, ACC_YELLOW)
badge(s6, "USE CASES  1/2", 0.35, 0.13, ACC_YELLOW)
heading(s6, "御社でそのまま使える — 業務自動化の具体例")

usecases = [
    ("📧", "メール・問い合わせ自動処理",
     "受信メールを自動分類\n定型返信・転送・タスク登録まで自動化"),
    ("📄", "報告書・書類の自動作成",
     "現場情報を入力するだけで\nWord・PDF報告書を自動生成"),
    ("📊", "データ集計・グラフ自動化",
     "Excelデータを読み込み\n集計・グラフ作成・送信まで自動"),
    ("🗓", "スケジュール・日報自動化",
     "カレンダーと連携して\n日報・週報を自動作成し関係者に配信"),
    ("🔔", "通知・リマインダー自動化",
     "期日・イベントをトリガーに\nLINE・メール・Slackへ自動通知"),
    ("🌐", "Web情報収集・要約",
     "競合情報・ニュースを自動収集し\n要約レポートを毎朝自動生成"),
]
for i, (icon, title, desc) in enumerate(usecases):
    col = i % 3; row = i // 3
    l = 0.35 + col * 4.35; t = 1.45 + row * 2.85
    card(s6, l, t, 4.1, 2.65, fill=BG_CARD, border=ACC_BLUE, bw=1.5)
    rect(s6, l, t, 4.1, 0.6, fill=BG_HEADER)
    txt(s6, icon + "  " + title, l+0.15, t+0.1, 3.8, 0.45,
        size=12, bold=True, color=DARK_TEXT)
    txt(s6, desc, l+0.15, t+0.72, 3.8, 1.8, size=11, color=MID_TEXT)

bottom_bar(s6)

# ===========================================================
# Slide 7: 活用事例 Page 2（追加4事例）
# ===========================================================
s7 = prs.slides.add_slide(BLANK)
light_bg(s7)
top_bar(s7, ACC_YELLOW)
badge(s7, "USE CASES  2/2", 0.35, 0.13, ACC_YELLOW)
heading(s7, "御社でそのまま使える — 業務自動化の具体例（続き）")

usecases2 = [
    ("📱", "SNS投稿の自動化",
     ACC_TEAL,
     "X（Twitter）・Instagram・Facebook など複数SNSへの投稿を自動化。"
     "NoLang・NotebookLMで作成した動画・画像コンテンツを\nスケジュール通りに自動投稿。毎週の更新が「仕組み」で回る。"),
    ("📂", "メール依頼 → 一覧表＆フォルダ自動転記",
     ACC_BLUE,
     "受信メールの内容を自動で解析し、案件名・担当者・期日などを\nExcel一覧表に自動転記。同時に案件フォルダを自動生成して"
     "\n添付ファイルを整理保存。手作業のファイル管理が完全ゼロに。"),
    ("🖥", "プレゼン資料の自動作成",
     ACC_ORANGE,
     "「こういう内容で提案書を作って」と指示するだけで、\nPowerPointスライド（PPTX）を自動生成。"
     "\n図・色・レイアウトも自動調整。このスライド自体がClaude Codeで作成されています。"),
    ("🎮", "ゲーム・LINEスタンプ等の販促物を自動生成",
     ACC_GREEN,
     "プロンプト設計＋画像生成AIと連携し、LINEスタンプ・バナー・"
     "\nチラシ・SNS広告素材などを量産。\nキャラクター・世界観を統一したまま大量制作が可能になる。"),
]

for i, (icon, title, color, desc) in enumerate(usecases2):
    col = i % 2; row = i // 2
    l = 0.35 + col * 6.5; t = 1.42 + row * 2.85
    card(s7, l, t, 6.2, 2.68, fill=BG_CARD, border=color, bw=2)
    rect(s7, l, t, 6.2, 0.58, fill=BG_HEADER)
    txt(s7, icon + "  " + title, l+0.18, t+0.1, 5.8, 0.42,
        size=13, bold=True, color=color)
    txt(s7, desc, l+0.18, t+0.68, 5.8, 1.85, size=10.5, color=MID_TEXT)

bottom_bar(s7)

# ===========================================================
# Slide 8: ROI・導入効果
# ===========================================================
s8 = prs.slides.add_slide(BLANK)
light_bg(s8)
top_bar(s8, ACC_TEAL)
badge(s8, "ROI", 0.35, 0.13, ACC_TEAL)
heading(s8, "導入で得られる効果 — 時間・コスト・品質の三拍子")

kpis = [
    ("⏱", "時間削減", "定型作業の\n最大80%削減", ACC_BLUE),
    ("💰", "コスト削減", "外注費・人件費\n年間数百万削減可能", ACC_TEAL),
    ("✅", "品質向上", "手作業ミスゼロ\n24時間365日稼働", ACC_GREEN),
]
for i, (icon, label, value, color) in enumerate(kpis):
    l = 0.35 + i * 4.35
    card(s8, l, 1.42, 4.1, 2.1, fill=BG_CARD, border=color, bw=2.5)
    rect(s8, l, 1.42, 4.1, 0.55, fill=color)
    txt(s8, icon + "  " + label, l+0.15, 1.48, 3.8, 0.43,
        size=15, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    txt(s8, value, l+0.15, 2.05, 3.8, 0.85,
        size=14, color=color, align=PP_ALIGN.CENTER, bold=True)

txt(s8, "実際の業務変革イメージ", 0.35, 3.65, 12.5, 0.42,
    size=14, bold=True, color=ACC_BLUE)
rect(s8, 0.35, 4.05, 12.6, 0.04, fill=BORDER)

comparisons = [
    ("メール対応", "1件15分 × 20件 = 300分/日", "ルール設定後は自動返信\n監視だけで完結"),
    ("報告書作成", "テンプレ探し+入力+確認\n合計2〜3時間/件", "情報入力→30秒で完成\nPDFで自動保存・送信"),
    ("データ集計", "Excel手作業2〜4時間/週", "ボタン1つで即集計\nグラフも自動更新"),
]
for i, (task, before, after) in enumerate(comparisons):
    l = 0.35 + i * 4.35
    card(s8, l, 4.12, 4.1, 2.75, fill=BG_CARD, border=BORDER, bw=1)
    rect(s8, l, 4.12, 4.1, 0.4, fill=BG_HEADER)
    txt(s8, task, l+0.15, 4.17, 3.8, 0.32, size=12, bold=True, color=DARK_TEXT)
    txt(s8, "Before:  " + before, l+0.15, 4.58, 3.8, 0.75, size=10, color=ACC_ORANGE)
    rect(s8, l+0.15, 5.38, 3.7, 0.03, fill=BORDER)
    txt(s8, "After:  " + after, l+0.15, 5.45, 3.8, 0.9, size=10, color=ACC_TEAL)

bottom_bar(s8)

# ===========================================================
# Slide 9: 導入プランと料金
# ===========================================================
s9 = prs.slides.add_slide(BLANK)
light_bg(s9)
top_bar(s9, ACC_BLUE)
badge(s9, "PRICING", 0.35, 0.13, ACC_BLUE)
heading(s9, "導入プランと料金 — 3つのステップで選べる")

plans = [
    {
        "name": "プランA",
        "label": "まず試したい方",
        "price": "100,000",
        "features": [
            "Claude Code 環境構築",
            "初期設定・動作確認",
            "基本操作レクチャー",
            "操作マニュアル提供",
        ],
        "color": ACC_TEAL,
        "popular": False,
    },
    {
        "name": "プランB",
        "label": "しっかり使いこなしたい方",
        "price": "200,000",
        "features": [
            "プランA の全内容",
            "オンライン相談 3回",
            "（2時間×3回 合計6時間）",
            "具体的な業務への適用サポート",
        ],
        "color": ACC_BLUE,
        "popular": True,
    },
    {
        "name": "プランC",
        "label": "すぐに成果を出したい方",
        "price": "500,000",
        "features": [
            "プランB の全内容",
            "簡易プロジェクト 2項目",
            "完成品として納品",
            "御社業務に合わせた自動化ツール構築",
        ],
        "color": ACC_ORANGE,
        "popular": False,
    },
]

for i, plan in enumerate(plans):
    l = 0.4 + i * 4.3
    color = plan["color"]
    card(s9, l, 1.42, 4.1, 5.45, fill=BG_CARD, border=color, bw=2.5)

    if plan["popular"]:
        rect(s9, l+1.1, 1.3, 1.9, 0.3, fill=ACC_BLUE)
        txt(s9, "★  おすすめ", l+1.1, 1.3, 1.9, 0.3,
            size=10, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    rect(s9, l, 1.42, 4.1, 0.5, fill=color)
    txt(s9, plan["name"], l+0.15, 1.45, 3.8, 0.42,
        size=18, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    txt(s9, plan["label"], l+0.15, 1.98, 3.8, 0.38,
        size=10, color=LIGHT_TEXT, align=PP_ALIGN.CENTER)

    txt(s9, "¥ " + plan["price"], l+0.15, 2.38, 3.8, 0.72,
        size=30, bold=True, color=color, align=PP_ALIGN.CENTER)
    txt(s9, "（税別）", l+0.15, 3.05, 3.8, 0.3,
        size=10, color=LIGHT_TEXT, align=PP_ALIGN.CENTER)
    rect(s9, l+0.25, 3.38, 3.6, 0.04, fill=BORDER)

    for j, feature in enumerate(plan["features"]):
        txt(s9, "  " + feature, l+0.2, 3.5 + j*0.55, 3.7, 0.48,
            size=10.5, color=MID_TEXT)

txt(s9, "※ 消費税は別途申し受けます　|　株式会社ラフへの直接ご発注の場合の料金",
    0.35, 7.05, 12.6, 0.28, size=9, color=LIGHT_TEXT, align=PP_ALIGN.CENTER)

bottom_bar(s9)

# ===========================================================
# Slide 10: 次のステップ
# ===========================================================
s10 = prs.slides.add_slide(BLANK)
light_bg(s10)
rect(s10, 0, 0, 5.0, 7.5, fill=ACC_BLUE)
rect(s10, 5.0, 0, 0.12, 7.5, fill=ACC_TEAL)

txt(s10, "まずは無料相談から", 0.4, 0.75, 4.3, 0.75, size=22, bold=True, color=WHITE)
txt(s10, "御社の課題をヒアリングして\n最適なプランをご提案します",
    0.4, 1.5, 4.3, 0.9, size=13, color=RGBColor(0xBB,0xDD,0xFF), italic=True)

steps_data = [
    ("01", "お問い合わせ",
     "下記連絡先からお気軽にご連絡ください。業種・規模を問わず幅広く対応いたします"),
    ("02", "無料ヒアリング（60分）",
     "現在の業務フローをお伺いし、自動化できる箇所を一緒に洗い出します"),
    ("03", "プランご提案",
     "御社に最適なプランと投資対効果を明確にご提示します"),
    ("04", "契約・着手",
     "ご契約後、最短1週間で環境構築・初期設定を完了します"),
]
for i, (num, title, desc) in enumerate(steps_data):
    t = 0.65 + i * 1.5
    rect(s10, 5.35, t, 0.65, 1.28, fill=ACC_BLUE)
    txt(s10, num, 5.35, t+0.35, 0.65, 0.55,
        size=18, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    card(s10, 6.05, t, 7.0, 1.28, fill=BG_CARD, border=BORDER, bw=1)
    txt(s10, title, 6.2, t+0.1, 6.6, 0.42, size=13, bold=True, color=ACC_BLUE)
    txt(s10, desc, 6.2, t+0.55, 6.6, 0.65, size=10.5, color=MID_TEXT)
    if i < 3:
        txt(s10, "▼", 9.3, t+1.32, 0.6, 0.35,
            size=14, color=ACC_TEAL, align=PP_ALIGN.CENTER)

# 連絡先
rect(s10, 0.35, 6.45, 12.6, 0.68, fill=BG_HEADER, border=BORDER, bw=1)
txt(s10, "株式会社ラフ　代表取締役　作山 哲　｜　所在地：岐阜市六条北3丁目19-9",
    0.5, 6.52, 12.3, 0.55, size=11, color=DARK_TEXT, align=PP_ALIGN.CENTER)

bottom_bar(s10)

# ===========================================================
# 保存
# ===========================================================
output = "C:/Users/sakuy/OneDrive/Desktop/Claude_Code_提案書.pptx"
prs.save(output)
print("Saved: " + output)
