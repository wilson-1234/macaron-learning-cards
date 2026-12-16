"""
Q版療癒手繪風 16:9 PPTX 生成腳本 — 《從零開始申請交換學生：東華大學完全指南》
依據 .gemini/skills/chibi-handdrawn-pptx/SKILL.md 與去 AI 味設計紀律產出 22 頁簡報：
- 淺色奶油系手繪背景輪替（嚴禁深色封面）
- 標題下方不放制式細橫線
- 一頁一圖清晰呈現 12 張實戰截圖
- 搭配 14 款已去背 Q 版貼圖與暖色對話框進行情境演出
"""

from pathlib import Path
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

ROOT = Path(__file__).resolve().parent.parent
BG_DIR = ROOT / "assets" / "chibi-handdrawn" / "bg"
CHAR_DIR = ROOT / "assets" / "chibi-handdrawn" / "characters"
IMG_DIR = ROOT / "assets" / "notes-images" / "ndhu-exchange-guide"
OUT_PPTX = ROOT / "pptx" / "ndhu-exchange-guide.pptx"

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

FONT_TITLE = "jf open 粉圓 2.1"
FONT_BODY = "芫荽"

# 溫柔手繪色票（嚴禁純黑 #000000）
INK = RGBColor(0x4A, 0x3B, 0x32)        # 深咖啡主文字
MUTED = RGBColor(0x7A, 0x66, 0x5A)      # 暖棕次要文字
PAPER = RGBColor(0xFF, 0xFD, 0xF8)      # 暖白紙張卡片
CREAM = RGBColor(0xFF, 0xF5, 0xE6)      # 奶油便利貼
BORDER = RGBColor(0xE0, 0xCA, 0xB8)     # 暖米紙邊框

CORAL = RGBColor(0xD9, 0x73, 0x62)
CORAL_BG = RGBColor(0xFD, 0xEC, 0xE8)
HONEY = RGBColor(0xC8, 0x84, 0x32)
HONEY_BG = RGBColor(0xFE, 0xF2, 0xD6)
SAGE = RGBColor(0x55, 0x84, 0x60)
SAGE_BG = RGBColor(0xEB, 0xF4, 0xEC)
SKY = RGBColor(0x52, 0x7A, 0x9E)
SKY_BG = RGBColor(0xEA, 0xF2, 0xF8)
LAVENDER = RGBColor(0x88, 0x6B, 0x9C)
LAVENDER_BG = RGBColor(0xF3, 0xEE, 0xF7)

BG_MAP = {
    "cream": BG_DIR / "01_奶油白_16比9.jpg",
    "peach": BG_DIR / "02_淡粉橘_16比9.jpg",
    "milktea": BG_DIR / "03_奶茶淺棕_16比9.jpg",
    "taupe": BG_DIR / "05_淺灰棕_16比9.jpg",
    "yellow": BG_DIR / "06_柔和淡黃_16比9.jpg",
    "oat": BG_DIR / "07_男生淺奶茶灰棕_16比9.jpg",
    "olive": BG_DIR / "08_淺橄欖綠_16比9.jpg",
    "oat_gray": BG_DIR / "09_奶油灰_16比9.jpg",
}


def clean_shadow(shape) -> None:
    shape.shadow.inherit = False


def new_slide(prs: Presentation, bg_key: str, page_num: int | None = None, total: int = 24):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg_path = BG_MAP[bg_key]
    pic = slide.shapes.add_picture(str(bg_path), 0, 0, width=SLIDE_W, height=SLIDE_H)
    clean_shadow(pic)
    if page_num is not None:
        add_footer(slide, page_num, total)
    return slide


def add_footer(slide, page_num: int, total: int) -> None:
    tb_l = slide.shapes.add_textbox(Inches(0.68), Inches(6.92), Inches(6.0), Inches(0.32))
    tf_l = tb_l.text_frame
    tf_l.word_wrap = True
    p_l = tf_l.paragraphs[0]
    r_l = p_l.add_run()
    r_l.text = "從零開始申請交換學生 ｜ 東華大學經驗分享"
    r_l.font.name = FONT_BODY
    r_l.font.size = Pt(10.5)
    r_l.font.color.rgb = MUTED

    tb_r = slide.shapes.add_textbox(Inches(11.3), Inches(6.92), Inches(1.35), Inches(0.32))
    tf_r = tb_r.text_frame
    p_r = tf_r.paragraphs[0]
    p_r.alignment = PP_ALIGN.RIGHT
    r_r = p_r.add_run()
    r_r.text = f"{page_num:02d} / {total}"
    r_r.font.name = FONT_TITLE
    r_r.font.size = Pt(10.5)
    r_r.font.color.rgb = MUTED


def add_pill(slide, left, top, width, height, text, fill_rgb, text_rgb, border_rgb=None, font_size=11.5):
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    sh.adjustments[0] = 0.5
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill_rgb
    if border_rgb:
        sh.line.color.rgb = border_rgb
        sh.line.width = Pt(1.2)
    else:
        sh.line.fill.background()
    clean_shadow(sh)
    tf = sh.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.08)
    tf.margin_right = Inches(0.08)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text
    r.font.name = FONT_TITLE
    r.font.size = Pt(font_size)
    r.font.bold = True
    r.font.color.rgb = text_rgb
    return sh


def add_header(slide, badge_text, title_text, badge_bg=CORAL_BG, badge_fg=CORAL, subtitle=None):
    """頁首：小膠囊 + 粉圓體大標題（嚴禁下方加制式細橫線）"""
    add_pill(
        slide,
        Inches(0.68),
        Inches(0.48),
        Inches(max(1.45, 0.22 * len(badge_text) + 0.45)),
        Inches(0.36),
        badge_text,
        badge_bg,
        badge_fg,
        border_rgb=badge_fg,
        font_size=11.5,
    )
    tb = slide.shapes.add_textbox(Inches(0.68), Inches(0.90), Inches(11.9), Inches(0.68))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_top = 0
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = title_text
    r.font.name = FONT_TITLE
    r.font.size = Pt(28)
    r.font.bold = True
    r.font.color.rgb = INK

    if subtitle:
        tb2 = slide.shapes.add_textbox(Inches(0.70), Inches(1.52), Inches(11.8), Inches(0.36))
        tf2 = tb2.text_frame
        tf2.word_wrap = True
        tf2.margin_left = 0
        tf2.margin_top = 0
        p2 = tf2.paragraphs[0]
        r2 = p2.add_run()
        r2.text = subtitle
        r2.font.name = FONT_BODY
        r2.font.size = Pt(14.5)
        r2.font.color.rgb = MUTED


def add_paper_card(slide, left, top, width, height, fill_rgb=PAPER, border_rgb=BORDER, radius=0.06, rotation=0.0, border_pt=1.4):
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    sh.adjustments[0] = radius
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill_rgb
    if border_rgb:
        sh.line.color.rgb = border_rgb
        sh.line.width = Pt(border_pt)
    else:
        sh.line.fill.background()
    if rotation:
        sh.rotation = rotation
    clean_shadow(sh)
    return sh


def add_callout_ribbon(slide, left, top, width, height, text, fill_rgb=HONEY_BG, bar_rgb=HONEY, font_size=14.5):
    """左色條便條紙重點條（無死板大圓角）"""
    card = add_paper_card(slide, left, top, width, height, fill_rgb=fill_rgb, border_rgb=BORDER, radius=0.14)
    bar = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, Inches(0.11), height)
    bar.adjustments[0] = 0.5
    bar.fill.solid()
    bar.fill.fore_color.rgb = bar_rgb
    bar.line.fill.background()
    clean_shadow(bar)

    tb = slide.shapes.add_textbox(left + Inches(0.24), top + Inches(0.06), width - Inches(0.36), height - Inches(0.12))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = text
    r.font.name = FONT_BODY
    r.font.size = Pt(font_size)
    r.font.color.rgb = INK
    return card


def fit_image_in_box(img_path: Path, box_left, box_top, box_w, box_h, h_align="center", v_align="center"):
    with Image.open(img_path) as im:
        iw, ih = im.size
    ratio = iw / ih
    bw = box_w
    bh = box_h
    if bw / bh > ratio:
        target_h = bh
        target_w = bh * ratio
    else:
        target_w = bw
        target_h = bw / ratio

    if h_align == "center":
        x = box_left + (bw - target_w) / 2
    elif h_align == "right":
        x = box_left + (bw - target_w)
    else:
        x = box_left

    if v_align == "center":
        y = box_top + (bh - target_h) / 2
    elif v_align == "bottom":
        y = box_top + (bh - target_h)
    else:
        y = box_top
    return x, y, target_w, target_h


def add_framed_screenshot(slide, img_name: str, left, top, width, height, caption: str | None = None):
    """將截圖放入暖白手繪相框，嚴格維持原始寬高比"""
    frame = add_paper_card(slide, left, top, width, height, fill_rgb=PAPER, border_rgb=BORDER, radius=0.04, border_pt=1.6)
    pad = Inches(0.14)
    cap_h = Inches(0.34) if caption else Inches(0.0)
    x, y, w, h = fit_image_in_box(
        IMG_DIR / img_name,
        left + pad,
        top + pad,
        width - 2 * pad,
        height - 2 * pad - cap_h,
    )
    pic = slide.shapes.add_picture(str(IMG_DIR / img_name), x, y, width=w, height=h)
    clean_shadow(pic)

    if caption:
        tb = slide.shapes.add_textbox(left + pad, top + height - Inches(0.38), width - 2 * pad, Inches(0.30))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = caption
        r.font.name = FONT_BODY
        r.font.size = Pt(11.5)
        r.font.color.rgb = MUTED
    return frame


def add_chibi(slide, char_filename: str, left, top, box_w, box_h, rotation=0.0, h_align="center", v_align="bottom"):
    path = CHAR_DIR / char_filename
    x, y, w, h = fit_image_in_box(path, left, top, box_w, box_h, h_align=h_align, v_align=v_align)
    pic = slide.shapes.add_picture(str(path), x, y, width=w, height=h)
    if rotation:
        pic.rotation = rotation
    clean_shadow(pic)
    return pic


def add_speech_bubble(slide, left, top, width, height, text, fill_rgb=PAPER, border_rgb=CORAL, font_size=13.5, rotation=0.0):
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    sh.adjustments[0] = 0.25
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill_rgb
    sh.line.color.rgb = border_rgb
    sh.line.width = Pt(1.6)
    if rotation:
        sh.rotation = rotation
    clean_shadow(sh)
    tf = sh.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.16)
    tf.margin_right = Inches(0.16)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text
    r.font.name = FONT_BODY
    r.font.size = Pt(font_size)
    r.font.color.rgb = INK
    return sh


def add_bullets(slide, left, top, width, height, items: list[tuple[str, str]], font_size=15.0, space_after=8):
    """items: list of (bold_prefix, body_text)"""
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_top = 0
    for idx, (prefix, body) in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        p.line_spacing = 1.25
        if prefix:
            r1 = p.add_run()
            r1.text = f"• {prefix}："
            r1.font.name = FONT_TITLE
            r1.font.size = Pt(font_size)
            r1.font.bold = True
            r1.font.color.rgb = INK
            r2 = p.add_run()
            r2.text = body
            r2.font.name = FONT_BODY
            r2.font.size = Pt(font_size)
            r2.font.color.rgb = INK
        else:
            r2 = p.add_run()
            r2.text = f"• {body}"
            r2.font.name = FONT_BODY
            r2.font.size = Pt(font_size)
            r2.font.color.rgb = INK
    return tb


def add_text_block(slide, left, top, width, height, text, font_name=FONT_BODY, font_size=15.0, bold=False, color=INK, align=PP_ALIGN.LEFT):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_top = 0
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = 1.25
    r = p.add_run()
    r.text = text
    r.font.name = font_name
    r.font.size = Pt(font_size)
    r.font.bold = bold
    r.font.color.rgb = color
    return tb


def build_deck() -> None:
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    # =========================================================
    # P01 封面（淺奶油白，嚴禁深色封面）
    # =========================================================
    s = new_slide(prs, "cream")
    add_pill(s, Inches(0.85), Inches(1.15), Inches(2.85), Inches(0.42), "NDHU EXCHANGE GUIDE", HONEY_BG, HONEY, border_rgb=HONEY, font_size=12)

    tb_t = s.shapes.add_textbox(Inches(0.85), Inches(1.85), Inches(7.5), Inches(1.75))
    tf = tb_t.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = "從零開始\n申請交換學生"
    r.font.name = FONT_TITLE
    r.font.size = Pt(46)
    r.font.bold = True
    r.font.color.rgb = INK

    add_text_block(
        s, Inches(0.88), Inches(3.75), Inches(7.4), Inches(0.55),
        "東華申請流程 × 重要時程 × 語言檢定選擇 × 備考經驗與資源",
        font_name=FONT_BODY, font_size=17, color=MUTED,
    )

    add_callout_ribbon(
        s, Inches(0.88), Inches(4.75), Inches(7.72), Inches(0.72),
        "自資系 陳琮崴 ｜ 對象：AI 與科技輔助英語學習一級 AJ ｜ 約 10 分鐘（不含 Q&A）",
        fill_rgb=PAPER, bar_rgb=CORAL, font_size=13.0,
    )

    add_speech_bubble(
        s, Inches(8.55), Inches(1.10), Inches(3.85), Inches(0.88),
        "嗨！跟著這份手繪筆記，\n一步一步規劃你的交換之旅吧！",
        fill_rgb=PAPER, border_rgb=CORAL, font_size=14.5, rotation=-2.0,
    )
    add_chibi(s, "打招呼.png", Inches(8.35), Inches(2.05), Inches(4.2), Inches(4.65), rotation=1.5)

    # =========================================================
    # P02 今天會聊到的五件事（錯落便條紙 + 貼圖，打破五格並列）
    # =========================================================
    s = new_slide(prs, "oat_gray", 2)
    add_header(s, "OVERVIEW", "今天會聊到的五件事")

    parts = [
        ("PART 01", "流程與資格", "東華交換申請條件\n與四大階段", CORAL, CORAL_BG, Inches(0.68), Inches(1.78)),
        ("PART 02", "重要時程", "從考語檢到出發的\n關鍵時間節點", HONEY, HONEY_BG, Inches(4.75), Inches(1.78)),
        ("PART 03", "語言檢定", "4 種英文檢定與\n德／法等外語門檻", SAGE, SAGE_BG, Inches(8.82), Inches(1.78)),
        ("PART 04", "備考與資源", "我的準備方法與\n實測推薦工具清單", SKY, SKY_BG, Inches(0.68), Inches(3.88)),
        ("PART 05", "常見 Q&A", "補助經費、學雜費\n與國外住宿開銷", LAVENDER, LAVENDER_BG, Inches(4.75), Inches(3.88)),
    ]
    for tag, ttl, desc, fg, bg, lx, ty in parts:
        add_paper_card(s, lx, ty, Inches(3.82), Inches(1.85), fill_rgb=PAPER, border_rgb=BORDER, radius=0.07)
        add_pill(s, lx + Inches(0.22), ty + Inches(0.20), Inches(1.18), Inches(0.32), tag, bg, fg, font_size=10.5)
        add_text_block(s, lx + Inches(0.22), ty + Inches(0.60), Inches(3.38), Inches(0.40), ttl, font_name=FONT_TITLE, font_size=18.5, bold=True)
        add_text_block(s, lx + Inches(0.22), ty + Inches(1.04), Inches(3.38), Inches(0.68), desc, font_name=FONT_BODY, font_size=14, color=MUTED)

    # 右下角角色對話 + 底部目標橫幅
    add_speech_bubble(s, Inches(8.88), Inches(3.85), Inches(3.72), Inches(0.86), "聽完就能列出自己的檢定與準備表！", fill_rgb=CREAM, border_rgb=HONEY, font_size=13.5, rotation=-1.2)
    add_chibi(s, "開心.png", Inches(9.45), Inches(4.65), Inches(2.9), Inches(2.05))
    add_callout_ribbon(
        s, Inches(0.68), Inches(5.96), Inches(8.05), Inches(0.76),
        "目標：聽完這 10 分鐘，你能馬上列出自己的目標檢定、準備時間表，並知道第一步要去哪裡查簡章。",
        fill_rgb=HONEY_BG, bar_rgb=HONEY, font_size=14.5,
    )

    # =========================================================
    # P03 東華大學交換學生：資格與四大流程
    # =========================================================
    s = new_slide(prs, "peach", 3)
    add_header(s, "PROCESS & ELIGIBILITY", "東華大學交換學生：資格與四大流程")

    # 資格門檻列（非方塊，改用膠囊＋紙條）
    add_pill(s, Inches(0.68), Inches(1.66), Inches(1.45), Inches(0.38), "資格門檻", HONEY_BG, HONEY, border_rgb=HONEY, font_size=12)
    add_text_block(
        s, Inches(2.26), Inches(1.69), Inches(10.3), Inches(0.36),
        "在學學位生（專班除外）  ｜  出國時須為大二（含）以上  ｜  歷年 GPA ≥ 2.5 / 4.5  ｜  符合姊妹校語言門檻",
        font_name=FONT_BODY, font_size=14.5, color=INK,
    )

    steps = [
        ("1", "校內甄選（線上申請）", "詳閱國際處簡章與「交換學校一覽表」，登入系統填寫志願，上傳成績單、語言證明、讀書計畫與家長同意書等。", CORAL, CORAL_BG, Inches(0.68), Inches(2.22)),
        ("2", "校內審查與推薦分發", "國際處進行資格審查，由校內委員會評選後公布錄取與推薦名單，並完成志願確認與分發。", HONEY, HONEY_BG, Inches(6.75), Inches(2.22)),
        ("3", "姊妹校正式申請", "獲推薦後，依姊妹校要求備齊財力證明、英文在學證明、護照影本等文件，經國際處協助送件。", SAGE, SAGE_BG, Inches(0.68), Inches(4.06)),
        ("4", "取得入學許可與行前準備", "收到 Acceptance Letter 後，即可辦理簽證、選課規劃、保險、住宿申請並參加行前說明會。", SKY, SKY_BG, Inches(6.75), Inches(4.06)),
    ]
    for num, ttl, desc, fg, bg, lx, ty in steps:
        add_paper_card(s, lx, ty, Inches(5.88), Inches(1.65), fill_rgb=PAPER, border_rgb=BORDER, radius=0.07)
        c = s.shapes.add_shape(MSO_SHAPE.OVAL, lx + Inches(0.22), ty + Inches(0.22), Inches(0.42), Inches(0.42))
        c.fill.solid()
        c.fill.fore_color.rgb = fg
        c.line.fill.background()
        clean_shadow(c)
        tfc = c.text_frame
        tfc.vertical_anchor = MSO_ANCHOR.MIDDLE
        pc = tfc.paragraphs[0]
        pc.alignment = PP_ALIGN.CENTER
        rc = pc.add_run()
        rc.text = num
        rc.font.name = FONT_TITLE
        rc.font.size = Pt(15)
        rc.font.bold = True
        rc.font.color.rgb = PAPER

        add_text_block(s, lx + Inches(0.76), ty + Inches(0.24), Inches(4.9), Inches(0.38), ttl, font_name=FONT_TITLE, font_size=17.5, bold=True)
        add_text_block(s, lx + Inches(0.26), ty + Inches(0.74), Inches(5.38), Inches(0.80), desc, font_name=FONT_BODY, font_size=14, color=MUTED)

    add_callout_ribbon(
        s, Inches(0.68), Inches(5.94), Inches(10.55), Inches(0.74),
        "小提醒：交換學校一覽表中的「先鋒計畫」姊妹校，國際處在獎補助上通常會優先考量，選校時可以特別留意！",
        fill_rgb=CREAM, bar_rgb=SAGE, font_size=14,
    )
    add_chibi(s, "雙手舉高歡呼.png", Inches(11.35), Inches(5.40), Inches(1.45), Inches(1.45))

    # =========================================================
    # P04 國際處官網導覽（一頁一圖：左圖右筆記）
    # =========================================================
    s = new_slide(prs, "olive", 4)
    add_header(s, "OFFICIAL PORTAL", "幾乎所有申請資料都能在國際處網站找到")

    add_framed_screenshot(
        s, "04-ndhu-oia.png",
        Inches(0.68), Inches(1.75), Inches(8.35), Inches(4.85),
        caption="國立東華大學 國際事務處「出國交換計畫」官方頁面",
    )

    add_paper_card(s, Inches(9.25), Inches(1.75), Inches(3.40), Inches(2.90), fill_rgb=PAPER, border_rgb=BORDER, radius=0.07)
    add_pill(s, Inches(9.45), Inches(1.95), Inches(1.65), Inches(0.34), "右側選單重點", SAGE_BG, SAGE, font_size=11.5)
    add_bullets(
        s, Inches(9.45), Inches(2.42), Inches(3.00), Inches(2.05),
        [
            ("簡章與說明會", "每學期最新申請時程"),
            ("學校一覽表", "查語言門檻與名額"),
            ("出國交換補助", "機票與學海計畫辦法"),
            ("心得＆影片", "看學長姐真實經驗"),
        ],
        font_size=13.5, space_after=6,
    )
    add_chibi(s, "雙手拿著小花.png", Inches(9.80), Inches(4.72), Inches(2.35), Inches(2.05))

    # =========================================================
    # P05 重要時程總覽（5 節點水平時間軸）
    # =========================================================
    s = new_slide(prs, "yellow", 5)
    add_header(s, "TIMELINE", "重要時程總覽（以主要甄選梯次為例）")

    # 水平連接線
    conn = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.7), Inches(2.28), Inches(9.9), Inches(0.05))
    conn.fill.solid()
    conn.fill.fore_color.rgb = HONEY
    conn.line.fill.background()
    clean_shadow(conn)

    tl_nodes = [
        ("1", "申請前 6 個月＋", "持續提升英文能力", "瀏覽姊妹校門檻、維持 GPA，提前考到有效語言成績單。", False),
        ("2", "學期初", "開放線上申請", "開學前後通常舉辦說明會，於系統截止前完成上傳與選填。", False),
        ("3", "截止後一週起", "審查與分發", "校內審查評分、公告推薦名單，確認最終推薦學校。", False),
        ("4", "收到通知後", "姊妹校申請與簽證", "依目標校截止日補齊文件、等入學許可、申辦簽證與找宿舍。", True),
        ("5", "完成申請後", "行前說明與啟程", "參加行前說明會、確認機票／保險／學分抵免，正式出發！", False),
    ]
    for i, (num, when, ttl, desc, is_me) in enumerate(tl_nodes):
        lx = Inches(0.68) + i * Inches(2.44)
        card_fill = CORAL_BG if is_me else PAPER
        card_bd = CORAL if is_me else BORDER
        add_paper_card(s, lx, Inches(2.60), Inches(2.26), Inches(2.85), fill_rgb=card_fill, border_rgb=card_bd, radius=0.08, border_pt=2.0 if is_me else 1.4)

        circle = s.shapes.add_shape(MSO_SHAPE.OVAL, lx + Inches(0.84), Inches(2.02), Inches(0.58), Inches(0.58))
        circle.fill.solid()
        circle.fill.fore_color.rgb = CORAL if is_me else INK
        circle.line.color.rgb = PAPER
        circle.line.width = Pt(2.5)
        clean_shadow(circle)
        tfc = circle.text_frame
        tfc.vertical_anchor = MSO_ANCHOR.MIDDLE
        pc = tfc.paragraphs[0]
        pc.alignment = PP_ALIGN.CENTER
        rc = pc.add_run()
        rc.text = num
        rc.font.name = FONT_TITLE
        rc.font.size = Pt(17)
        rc.font.bold = True
        rc.font.color.rgb = PAPER

        add_text_block(s, lx + Inches(0.14), Inches(2.74), Inches(1.98), Inches(0.32), when, font_name=FONT_TITLE, font_size=12, bold=True, color=CORAL if is_me else HONEY, align=PP_ALIGN.CENTER)
        add_text_block(s, lx + Inches(0.14), Inches(3.08), Inches(1.98), Inches(0.45), ttl, font_name=FONT_TITLE, font_size=15.5, bold=True, align=PP_ALIGN.CENTER)
        add_text_block(s, lx + Inches(0.16), Inches(3.58), Inches(1.94), Inches(1.50), desc, font_name=FONT_BODY, font_size=13, color=MUTED)
        if is_me:
            add_pill(s, lx + Inches(0.33), Inches(4.96), Inches(1.60), Inches(0.34), "★ 我在這邊!!!", CORAL, PAPER, font_size=11)

    add_callout_ribbon(
        s, Inches(0.68), Inches(5.72), Inches(6.95), Inches(0.92),
        "核心觀念：交換申請通常比實際出國早約半年到一年，語言成績最好提前考，避免卡在截止日前等成績單。",
        fill_rgb=PAPER, bar_rgb=CORAL, font_size=14,
    )
    add_paper_card(s, Inches(7.80), Inches(5.72), Inches(3.35), Inches(0.92), fill_rgb=CREAM, border_rgb=BORDER, radius=0.10)
    add_text_block(
        s, Inches(7.95), Inches(5.82), Inches(3.05), Inches(0.75),
        "※ 每學期時程與名額（含是否有第二梯次餘額甄選）以東華國際事務處官網最新簡章為準。",
        font_name=FONT_BODY, font_size=12.5, color=MUTED,
    )
    add_chibi(s, "雙手舉高歡呼.png", Inches(11.25), Inches(5.18), Inches(1.55), Inches(1.55))

    # =========================================================
    # P06 四大英文檢定怎麼選（暖手繪表格）
    # =========================================================
    s = new_slide(prs, "cream", 6)
    add_header(s, "ENGLISH TESTS", "四大英文檢定怎麼選？")

    rows, cols = 5, 5
    tbl_shape = s.shapes.add_table(rows, cols, Inches(0.68), Inches(1.72), Inches(11.97), Inches(3.65))
    tbl = tbl_shape.table
    col_widths = [Inches(1.65), Inches(3.15), Inches(1.90), Inches(2.55), Inches(2.72)]
    for idx, w in enumerate(col_widths):
        tbl.columns[idx].width = w

    table_data = [
        ["檢定", "測驗內容與特色", "計分 / 效期", "常見適用地區", "適合誰？"],
        ["全民英檢\nGEPT", "台灣在地分級（初～優）；分初試（聽讀）與複試（說寫）", "通過級別\n無統一國際效期", "台灣校內門檻、部分亞洲學校參考", "想先檢視基礎能力、校內申請有採認者"],
        ["多益\nTOEIC", "偏重職場與生活情境；最常見為聽讀測驗，說寫另考", "10–990 分\n效期 2 年", "台灣、日本、韓國及部分歐洲學校", "預算考量、目標學校明確採認多益聽讀者"],
        ["雅思\nIELTS", "學術組（Academic）；聽讀寫說四科，口說為真人對談", "0–9.0 級分\n效期 2 年", "英國、歐洲、澳洲、紐西蘭及多數地區", "歐澳交換首選，偏好自然對話式口說者"],
        ["托福\nTOEFL iBT", "偏重學術校園情境；聽讀寫說四科，全程電腦作答", "0–120 分\n效期 2 年", "美國、加拿大及全球多數英語授課校", "美加交換首選，打字快、適應對螢幕說寫者"],
    ]
    for r_idx, row_vals in enumerate(table_data):
        for c_idx, val in enumerate(row_vals):
            cell = tbl.cell(r_idx, c_idx)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.10)
            cell.margin_right = Inches(0.10)
            cell.margin_top = Inches(0.06)
            cell.margin_bottom = Inches(0.06)
            cell.fill.solid()
            if r_idx == 0:
                cell.fill.fore_color.rgb = HONEY_BG
            elif r_idx % 2 == 1:
                cell.fill.fore_color.rgb = PAPER
            else:
                cell.fill.fore_color.rgb = CREAM
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            run = p.add_run()
            run.text = val
            run.font.name = FONT_TITLE if (r_idx == 0 or c_idx == 0) else FONT_BODY
            run.font.size = Pt(13.5 if r_idx == 0 else 13.0)
            run.font.bold = (r_idx == 0 or c_idx == 0)
            run.font.color.rgb = INK

    add_callout_ribbon(
        s, Inches(0.68), Inches(5.72), Inches(10.15), Inches(0.84),
        "選檢定黃金原則：先查目標姊妹校的採認清單與單科門檻（例如雅思總分 6.5、各科不低於 6.0），再決定報名哪一種！",
        fill_rgb=HONEY_BG, bar_rgb=HONEY, font_size=14.5,
    )
    add_chibi(s, "雙手托著臉頰.png", Inches(11.08), Inches(5.52), Inches(1.52), Inches(1.30))

    # =========================================================
    # P07 其他語言檢定：德語、法文與常見門檻
    # =========================================================
    s = new_slide(prs, "taupe", 7)
    add_header(s, "OTHER LANGUAGES", "其他語言檢定：德語、法文與常見門檻")

    # 左：德語手寫筆記卡
    add_paper_card(s, Inches(0.68), Inches(1.74), Inches(5.80), Inches(3.56), fill_rgb=PAPER, border_rgb=BORDER, radius=0.06)
    add_pill(s, Inches(0.92), Inches(1.96), Inches(1.90), Inches(0.34), "GERMAN ｜ 德語", CORAL_BG, CORAL, font_size=11.5)
    add_text_block(s, Inches(0.92), Inches(2.40), Inches(5.2), Inches(0.45), "歌德檢定 / TestDaF", font_name=FONT_TITLE, font_size=21, bold=True)
    add_bullets(
        s, Inches(0.92), Inches(2.94), Inches(5.25), Inches(2.20),
        [
            ("Goethe-Zertifikat", "依 CEFR 分 A1–C2，全球認可度高，申請德國交換與打工度假常用。"),
            ("TestDaF（德福）", "偏學術導向，分級對應 B2–C1，適合申請德語授課課程。"),
            ("常見需求", "英語授課學程多看英文檢定，但基礎 A1–A2 德語會讓生活輕鬆很多。"),
        ],
        font_size=14.0, space_after=7,
    )

    # 右：法文手寫筆記卡
    add_paper_card(s, Inches(6.82), Inches(1.74), Inches(5.80), Inches(3.56), fill_rgb=PAPER, border_rgb=BORDER, radius=0.06)
    add_pill(s, Inches(7.06), Inches(1.96), Inches(1.90), Inches(0.34), "FRENCH ｜ 法文", SAGE_BG, SAGE, font_size=11.5)
    add_text_block(s, Inches(7.06), Inches(2.40), Inches(5.2), Inches(0.45), "DELF / DALF", font_name=FONT_TITLE, font_size=21, bold=True)
    add_bullets(
        s, Inches(7.06), Inches(2.94), Inches(5.25), Inches(2.20),
        [
            ("DELF（A1–B2）/ DALF（C1–C2）", "法國教育部頒發之官方文憑，終身有效。"),
            ("TCF", "標準化程度測驗，成績效期 2 年，部分院校亦採認。"),
            ("常見需求", "申請法語授課多要求 B2（部分學校接受 B1）；英語授課仍建議附英文證明。"),
        ],
        font_size=14.0, space_after=7,
    )

    add_callout_ribbon(
        s, Inches(0.68), Inches(5.60), Inches(10.35), Inches(0.95),
        "補充參考：若目標為東北亞，常見對應檢定為日語 JLPT（N1–N5）、韓語 TOPIK（1–6 級）；歐洲語系則大多能以 CEFR（B1＝基礎獨立、B2＝進階流暢）對照門檻。",
        fill_rgb=CREAM, bar_rgb=SKY, font_size=14,
    )
    add_chibi(s, "害羞.png", Inches(11.20), Inches(5.46), Inches(1.45), Inches(1.36))

    # =========================================================
    # P08 我自己如何準備英文考試？（階梯感設計，避免三欄等高無聊感）
    # =========================================================
    s = new_slide(prs, "peach", 8)
    add_header(s, "STUDY PLAN", "我自己如何準備英文考試？")

    phases = [
        ("PHASE 1｜打底與定位", "先做一份裸考模考", [
            ("定座標", "了解目前分數與目標分數"),
            ("找弱科", "鎖定最弱項目（如寫作／口說）"),
            ("算時間", "盤點每周可讀書時數"),
        ], CORAL, CORAL_BG, Inches(0.68), Inches(2.10), Inches(3.42)),
        ("PHASE 2｜分科輸入輸出", "聽讀寫說這樣配", [
            ("聽", "每天聽廣播、短劇、演講"),
            ("讀", "找自己有興趣的英文新聞"),
            ("說", "挑自己喜歡的主題練跟讀"),
            ("寫", "整理萬用架構與高頻詞"),
        ], HONEY, HONEY_BG, Inches(4.75), Inches(1.90), Inches(3.62)),
        ("PHASE 3｜考前衝刺", "全真模擬＋錯題本", [
            ("計時考", "比照正式考試時間完整做完"),
            ("用資源", "善用英協備考網站模擬題"),
            ("寫規則", "把「為什麼錯」寫成一句規則"),
            ("極簡化", "考前 1 週只複習錯題與模板"),
        ], SAGE, SAGE_BG, Inches(8.82), Inches(1.70), Inches(3.82)),
    ]
    for tag, ttl, bullets, fg, bg, lx, ty, h_box in phases:
        add_paper_card(s, lx, ty, Inches(3.82), h_box, fill_rgb=PAPER, border_rgb=fg, radius=0.07, border_pt=1.8)
        add_pill(s, lx + Inches(0.22), ty + Inches(0.20), Inches(2.25), Inches(0.34), tag, bg, fg, font_size=11)
        add_text_block(s, lx + Inches(0.22), ty + Inches(0.64), Inches(3.38), Inches(0.42), ttl, font_name=FONT_TITLE, font_size=18.5, bold=True)
        add_bullets(s, lx + Inches(0.22), ty + Inches(1.16), Inches(3.38), h_box - Inches(1.30), bullets, font_size=14, space_after=6)

    add_callout_ribbon(
        s, Inches(0.68), Inches(5.84), Inches(10.15), Inches(0.78),
        "核心心法：了解自身的實力  ×  明確自己的目標  ×  擬定學習的計畫",
        fill_rgb=HONEY_BG, bar_rgb=HONEY, font_size=16,
    )
    add_chibi(s, "吐舌頭.png", Inches(11.12), Inches(5.58), Inches(1.48), Inches(1.26))

    # =========================================================
    # P09 備考工具 1 — Cambridge Dictionary（上大圖 + 下角色心得）
    # =========================================================
    s = new_slide(prs, "oat_gray", 9)
    add_header(s, "TOOL 01｜線上查字", "Cambridge Dictionary（劍橋詞典）", subtitle="https://dictionary.cambridge.org/")

    add_framed_screenshot(
        s, "09-cambridge-dict.png",
        Inches(0.68), Inches(1.94), Inches(9.75), Inches(4.78),
    )
    add_speech_bubble(
        s, Inches(10.58), Inches(2.05), Inches(2.10), Inches(2.20),
        "聽到不知道意思的單字就馬上查，很快就能累積一個屬於自己的單字本！",
        fill_rgb=CREAM, border_rgb=SKY, font_size=14, rotation=1.2,
    )
    add_chibi(s, "雙手托著臉頰.png", Inches(10.55), Inches(4.42), Inches(2.15), Inches(2.25))

    # =========================================================
    # P10 備考工具 2 — 東華 Easy Test（左圖 + 右側痛點吐嘈角色）
    # =========================================================
    s = new_slide(prs, "olive", 10)
    add_header(s, "TOOL 02｜校內題庫", "東華 Easy Test 線上學習測驗平台")

    add_framed_screenshot(
        s, "10-easy-test.png",
        Inches(0.68), Inches(1.78), Inches(8.65), Inches(4.75),
        caption="東華學生登入即可免費使用的全真線上模擬測驗資源",
    )
    add_paper_card(s, Inches(9.52), Inches(1.80), Inches(3.15), Inches(2.20), fill_rgb=PAPER, border_rgb=BORDER, radius=0.07)
    add_pill(s, Inches(9.72), Inches(2.00), Inches(1.45), Inches(0.32), "使用實測心得", HONEY_BG, HONEY, font_size=11)
    add_bullets(
        s, Inches(9.72), Inches(2.44), Inches(2.75), Inches(1.40),
        [
            ("題庫豐富", "雅思、托福各有三回模擬題"),
            ("小缺點", "口說與寫作沒有自動評分功能"),
        ],
        font_size=14, space_after=8,
    )
    add_speech_bubble(
        s, Inches(9.55), Inches(4.15), Inches(3.10), Inches(0.74),
        "說跟寫要另外找老師或 AI 幫忙批改喔！",
        fill_rgb=CORAL_BG, border_rgb=CORAL, font_size=13, rotation=-1.0,
    )
    add_chibi(s, "哭哭.png", Inches(10.05), Inches(4.92), Inches(2.05), Inches(1.85))

    # =========================================================
    # P11 備考工具 3 — English Pro Tips（左圖 + 右開放條列）
    # =========================================================
    s = new_slide(prs, "yellow", 11)
    add_header(s, "TOOL 03｜社群學習", "English Pro Tips（FB 粉專）", subtitle="www.facebook.com/EnglishProTips")

    add_framed_screenshot(
        s, "11-english-pro-tips.png",
        Inches(0.68), Inches(1.94), Inches(7.25), Inches(4.80),
    )
    add_paper_card(s, Inches(8.18), Inches(1.94), Inches(4.45), Inches(2.55), fill_rgb=PAPER, border_rgb=BORDER, radius=0.07)
    add_pill(s, Inches(8.42), Inches(2.14), Inches(1.40), Inches(0.34), "粉專亮點", SAGE_BG, SAGE, font_size=11.5)
    add_bullets(
        s, Inches(8.42), Inches(2.60), Inches(4.00), Inches(1.75),
        [
            ("真人口說", "主打自然真人對話示範"),
            ("寫作教學", "提供詳細結構拆解教學"),
            ("免費資源", "大量免費英文學習懶人包"),
        ],
        font_size=15, space_after=9,
    )
    add_speech_bubble(
        s, Inches(8.18), Inches(4.72), Inches(2.75), Inches(1.35),
        "最輕鬆的做法：追蹤＋按讚，訓練你的演算法不斷推薦這些資源給你！",
        fill_rgb=CREAM, border_rgb=HONEY, font_size=13.5, rotation=-1.5,
    )
    add_chibi(s, "開心.png", Inches(10.95), Inches(4.65), Inches(1.78), Inches(2.05))

    # =========================================================
    # P12 備考頻道 1 — Smooth English Learning（左欄筆記 + 右大圖）
    # =========================================================
    s = new_slide(prs, "cream", 12)
    add_header(s, "YOUTUBE 01｜高品質演講", "流暢英語學習 Smooth English Learning")

    add_paper_card(s, Inches(0.68), Inches(1.78), Inches(3.55), Inches(2.55), fill_rgb=HONEY_BG, border_rgb=HONEY, radius=0.07)
    add_pill(s, Inches(0.90), Inches(1.98), Inches(1.50), Inches(0.32), "頻道特色", PAPER, HONEY, font_size=11)
    add_bullets(
        s, Inches(0.90), Inches(2.44), Inches(3.10), Inches(1.75),
        [
            ("演講精選", "每天聽半小時英語新聞與高品質演講"),
            ("重點筆記", "整理實用單字與道地片語"),
        ],
        font_size=14.5, space_after=10,
    )
    add_chibi(s, "雙手拿著小花.png", Inches(1.20), Inches(4.42), Inches(2.45), Inches(2.35))

    add_framed_screenshot(
        s, "12-smooth-english.png",
        Inches(4.45), Inches(1.78), Inches(8.20), Inches(4.90),
        caption="高品質演講看這邊，還有單字片語整理！",
    )

    # =========================================================
    # P13 備考頻道 2 — English Podcast 1314（大圖為主 + 趴著休息角色）
    # =========================================================
    s = new_slide(prs, "milktea", 13)
    add_header(s, "YOUTUBE 02｜長篇聽力", "English Podcast 1314")

    add_framed_screenshot(
        s, "13-english-podcast-1314.png",
        Inches(0.68), Inches(1.78), Inches(9.20), Inches(4.92),
    )
    add_speech_bubble(
        s, Inches(10.05), Inches(1.95), Inches(2.62), Inches(2.25),
        "長篇生活化播客！\n通勤或休息時放來聽，錯過 ICRT 就來聽這一頻道～",
        fill_rgb=PAPER, border_rgb=CORAL, font_size=14.5, rotation=-1.0,
    )
    add_chibi(s, "趴著休息.png", Inches(9.98), Inches(4.45), Inches(2.75), Inches(2.15))

    # =========================================================
    # P14 備考頻道 3 — LIKE A NATIVE（左卡片 + 右大圖）
    # =========================================================
    s = new_slide(prs, "oat", 14)
    add_header(s, "YOUTUBE 03｜跟讀練習", "像學母語一樣學英語 LIKE A NATIVE")

    add_paper_card(s, Inches(0.68), Inches(1.78), Inches(3.55), Inches(2.55), fill_rgb=PAPER, border_rgb=BORDER, radius=0.07)
    add_pill(s, Inches(0.90), Inches(1.98), Inches(1.55), Inches(0.32), "推薦用法", CORAL_BG, CORAL, font_size=11)
    add_bullets(
        s, Inches(0.90), Inches(2.44), Inches(3.10), Inches(1.75),
        [
            ("適中難度", "適合中間程度的練習與跟讀"),
            ("故事題材", "各種名人傳記與寓言故事可挑選"),
        ],
        font_size=14.5, space_after=10,
    )
    add_chibi(s, "撒嬌.png", Inches(1.25), Inches(4.42), Inches(2.35), Inches(2.35))

    add_framed_screenshot(
        s, "14-like-a-native.png",
        Inches(4.45), Inches(1.78), Inches(8.20), Inches(4.90),
        caption="搭配故事題材做 Shadowing 跟讀，培養語感不無聊！",
    )

    # =========================================================
    # P15 推薦學習資源清單總覽（四大類 2×2 + 角色）
    # =========================================================
    s = new_slide(prs, "peach", 15)
    add_header(s, "RESOURCE MAP", "推薦學習資源清單總覽")

    res_cards = [
        ("OFFICIAL & MOCK TESTS", "官方題庫與資訊", [
            ("British Council / IDP 官網", "雅思官方樣題與評分標準"),
            ("ETS 官網", "TOEFL iBT / TOEIC 官方範例題"),
            ("GEPT / Goethe / 法國教育中心", "各語檢官方模擬試題"),
        ], CORAL, CORAL_BG, Inches(0.68), Inches(1.68), Inches(2.76)),
        ("LISTENING & SPEAKING", "聽力與口說練習", [
            ("BBC 6 Minute English / TED", "累積議題詞彙與句型"),
            ("Shadowing 跟讀法", "挑喜歡 Podcast 模仿語調停頓"),
            ("AI 對話練習", "設定考官角色模擬 Q&A 與潤稿"),
        ], HONEY, HONEY_BG, Inches(5.30), Inches(1.68), Inches(2.76)),
        ("READING & WRITING", "閱讀與寫作升級", [
            ("The Economist / BBC News", "訓練長文邏輯與國際事務用字"),
            ("寫作自我批改", "先寫初稿，再請工具標出重複字與斷層"),
        ], SAGE, SAGE_BG, Inches(0.68), Inches(4.58), Inches(2.14)),
        ("VOCABULARY & HABITS", "單字與進度管理", [
            ("Anki / Quizlet", "間隔重複記憶，建立專屬生詞牌組"),
            ("善用學校資源", "語言中心講座、寫作諮詢與學長姐心得"),
        ], SKY, SKY_BG, Inches(5.30), Inches(4.58), Inches(2.14)),
    ]
    for tag, ttl, blts, fg, bg, lx, ty, h_card in res_cards:
        add_paper_card(s, lx, ty, Inches(4.42), h_card, fill_rgb=PAPER, border_rgb=BORDER, radius=0.07)
        add_pill(s, lx + Inches(0.20), ty + Inches(0.14), Inches(2.30), Inches(0.28), tag, bg, fg, font_size=9.5)
        add_text_block(s, lx + Inches(0.20), ty + Inches(0.46), Inches(4.00), Inches(0.34), ttl, font_name=FONT_TITLE, font_size=17.0, bold=True)
        add_bullets(s, lx + Inches(0.20), ty + Inches(0.84), Inches(4.02), h_card - Inches(0.92), blts, font_size=12.4, space_after=3)

    add_speech_bubble(
        s, Inches(9.92), Inches(1.88), Inches(2.72), Inches(1.50),
        "接下來四頁帶大家直接看實戰網站長什麼樣子！",
        fill_rgb=CREAM, border_rgb=CORAL, font_size=14, rotation=1.2,
    )
    add_chibi(s, "雙手舉高歡呼.png", Inches(9.95), Inches(3.55), Inches(2.68), Inches(3.10))

    # =========================================================
    # P16 推薦網站 1 — 4Tests（左大圖 + 右筆記）
    # =========================================================
    s = new_slide(prs, "oat_gray", 16)
    add_header(s, "SITE 01｜免費模考", "4Tests 托福免費模擬考網站", subtitle="https://www.4tests.com/toefl")

    add_framed_screenshot(
        s, "16-4tests-toefl.png",
        Inches(0.68), Inches(1.94), Inches(9.20), Inches(4.78),
    )
    add_paper_card(s, Inches(10.05), Inches(1.96), Inches(2.60), Inches(2.25), fill_rgb=PAPER, border_rgb=BORDER, radius=0.07)
    add_pill(s, Inches(10.22), Inches(2.14), Inches(1.45), Inches(0.32), "網站怎麼用", SKY_BG, SKY, font_size=11)
    add_text_block(
        s, Inches(10.22), Inches(2.58), Inches(2.26), Inches(1.50),
        "可自由勾選聽力、閱讀、結構等分項進行免費線上練習，適合考前刷題抓手感！",
        font_name=FONT_BODY, font_size=13.5, color=INK,
    )
    add_chibi(s, "雙手托著臉頰.png", Inches(10.20), Inches(4.40), Inches(2.35), Inches(2.25))

    # =========================================================
    # P17 推薦網站 2 — 英語學習資源導航（上寬圖 + 下紙條）
    # =========================================================
    s = new_slide(prs, "yellow", 17)
    add_header(s, "SITE 02｜資源百寶箱", "英語學習資源導航（Podcast 一站式整理）", subtitle="https://en.knowledgefxg.com/")

    add_framed_screenshot(
        s, "17-knowledgefxg.png",
        Inches(0.68), Inches(1.92), Inches(9.65), Inches(4.78),
    )
    add_speech_bubble(
        s, Inches(10.50), Inches(2.05), Inches(2.16), Inches(2.15),
        "裡面收錄超多經典播客資源（BBC、VOA、6 Minute English），依程度分類超好找！",
        fill_rgb=PAPER, border_rgb=HONEY, font_size=13.5, rotation=-1.2,
    )
    add_chibi(s, "開心.png", Inches(10.45), Inches(4.35), Inches(2.25), Inches(2.30))

    # =========================================================
    # P18 推薦網站 3 — BBC 6 Minute English（左說明 + 右大圖）
    # =========================================================
    s = new_slide(prs, "olive", 18)
    add_header(s, "SITE 03｜精聽與跟讀", "BBC Learning English — 6 Minute English", subtitle="https://www.bbc.co.uk/learningenglish/english/")

    add_paper_card(s, Inches(0.68), Inches(1.94), Inches(3.25), Inches(2.45), fill_rgb=PAPER, border_rgb=BORDER, radius=0.07)
    add_pill(s, Inches(0.88), Inches(2.14), Inches(1.55), Inches(0.32), "每日 6 分鐘", SAGE_BG, SAGE, font_size=11)
    add_bullets(
        s, Inches(0.88), Inches(2.58), Inches(2.85), Inches(1.65),
        [
            ("下載三寶", "PDF + 音檔 + 逐字稿免費下載"),
            ("議題多元", "生活、氣候、科技時事全都練"),
        ],
        font_size=14, space_after=8,
    )
    add_chibi(s, "打招呼.png", Inches(1.05), Inches(4.48), Inches(2.35), Inches(2.25))

    add_framed_screenshot(
        s, "18-bbc-6min-english.png",
        Inches(4.12), Inches(1.94), Inches(8.53), Inches(4.78),
    )

    # =========================================================
    # P19 推薦網站 4 — British Council 英協網站（左大圖 + 右說明）
    # =========================================================
    s = new_slide(prs, "cream", 19)
    add_header(s, "SITE 04｜官方備考", "British Council（英協網站）")

    add_framed_screenshot(
        s, "19-british-council.png",
        Inches(0.68), Inches(1.78), Inches(8.75), Inches(4.92),
        caption="英國文化協會官方提供的各程度免費英語學習與雅思資源",
    )
    add_paper_card(s, Inches(9.62), Inches(1.80), Inches(3.05), Inches(2.35), fill_rgb=HONEY_BG, border_rgb=HONEY, radius=0.07)
    add_pill(s, Inches(9.82), Inches(2.00), Inches(1.55), Inches(0.32), "考雅思必看", PAPER, HONEY, font_size=11)
    add_text_block(
        s, Inches(9.82), Inches(2.44), Inches(2.65), Inches(1.55),
        "想考雅思的同學，官方網站有最準確的題型介紹、評分標準與免費分級練習！",
        font_name=FONT_BODY, font_size=14, color=INK,
    )
    add_chibi(s, "雙手拿著小花.png", Inches(9.95), Inches(4.32), Inches(2.40), Inches(2.38))

    # =========================================================
    # P20 常見 Q&A：補助經費與住宿費用
    # =========================================================
    s = new_slide(prs, "taupe", 20)
    add_header(s, "COMMON Q&A", "常見 Q&A：補助經費與住宿費用")

    add_paper_card(s, Inches(0.68), Inches(1.74), Inches(5.80), Inches(3.72), fill_rgb=PAPER, border_rgb=BORDER, radius=0.07)
    add_pill(s, Inches(0.92), Inches(1.94), Inches(1.15), Inches(0.32), "FAQ 01", CORAL_BG, CORAL, font_size=11)
    add_text_block(s, Inches(0.92), Inches(2.34), Inches(5.3), Inches(0.40), "東華交換生有補助什麼經費？", font_name=FONT_TITLE, font_size=18.5, bold=True)
    add_bullets(
        s, Inches(0.92), Inches(2.84), Inches(5.32), Inches(2.48),
        [
            ("校內交換補助", "來回經濟艙直航機票（歐美約 35,000、日韓東南亞約 20,000、大陸約 15,000 元）"),
            ("教育部「學海飛颺」", "具我國國籍且設戶籍學生，補助機票、生活費等"),
            ("教育部「學海惜珠」", "弱勢身分學生專屬（低收／中低收／身障等），補助更高"),
            ("院系／先鋒計畫補助", "部分學院或特定姊妹校另有加碼獎助"),
        ],
        font_size=13.0, space_after=5,
    )

    add_paper_card(s, Inches(6.82), Inches(1.74), Inches(5.80), Inches(3.72), fill_rgb=PAPER, border_rgb=BORDER, radius=0.07)
    add_pill(s, Inches(7.06), Inches(1.94), Inches(1.15), Inches(0.32), "FAQ 02", SAGE_BG, SAGE, font_size=11)
    add_text_block(s, Inches(7.06), Inches(2.34), Inches(5.3), Inches(0.40), "學費、住宿與其他費用怎麼算？", font_name=FONT_TITLE, font_size=18.5, bold=True)
    add_bullets(
        s, Inches(7.06), Inches(2.84), Inches(5.32), Inches(2.48),
        [
            ("學費", "依互惠原則，繳交東華全額學雜費，免繳姊妹校學費（仍可能有保險或行政雜費）"),
            ("住宿費", "國外宿舍或校外租屋原則上自理；少數姊妹校名額含免宿舍費，依一覽表為準"),
            ("生活與雜支", "機票差額、簽證、海外保險、教材與日常餐飲交通需預先編列預算"),
        ],
        font_size=13.0, space_after=7,
    )

    add_callout_ribbon(
        s, Inches(0.68), Inches(5.68), Inches(10.35), Inches(0.84),
        "※ 實際補助名額、金額上限與申請條件，依教育部年度預算及東華國際事務處當學期公告為準；建議校內交換甄選時同步申請補助。",
        fill_rgb=CREAM, bar_rgb=HONEY, font_size=13.5,
    )
    add_chibi(s, "雙手托著臉頰.png", Inches(11.18), Inches(5.52), Inches(1.48), Inches(1.32))

    # =========================================================
    # P21 補助實戰範例 — 學海飛颺通知與核銷流程（一頁一圖）
    # =========================================================
    s = new_slide(prs, "peach", 21)
    add_header(s, "REAL CASE｜學海飛颺", "實際補助通知與核銷三階段範例")

    add_framed_screenshot(
        s, "21-moe-scholarship-mail.png",
        Inches(0.68), Inches(1.78), Inches(7.85), Inches(4.90),
        caption="東華國際處全球移動組寄發之「學海飛颺補助」實際通知信",
    )

    add_paper_card(s, Inches(8.72), Inches(1.78), Inches(3.93), Inches(3.35), fill_rgb=PAPER, border_rgb=BORDER, radius=0.07)
    add_pill(s, Inches(8.92), Inches(1.98), Inches(1.85), Inches(0.32), "補助金額 NT$60,000", CORAL_BG, CORAL, font_size=11)
    add_bullets(
        s, Inches(8.92), Inches(2.42), Inches(3.55), Inches(2.55),
        [
            ("① 兩次核撥", "出國前先領 80%，返國完成核銷後再領剩餘 20%"),
            ("② 出國前繳交", "「暫借款申請單」＋「行政契約書」（須本人與保證人簽章）"),
            ("③ 返國兩週內", "繳交補助收據、登機證存根、電子機票、購票收據與付款證明"),
        ],
        font_size=13.5, space_after=7,
    )
    add_chibi(s, "感謝.png", Inches(9.55), Inches(5.12), Inches(2.35), Inches(1.65))

    # =========================================================
    # P22 校外圓夢經費 1 — Jamie's Gapyear Program（左圖右卡）
    # =========================================================
    s = new_slide(prs, "oat_gray", 22)
    add_header(s, "EXTRA FUNDING 01｜校外百萬圓夢", "Jamie's Gapyear Program", subtitle="https://gapyear.tw")

    add_framed_screenshot(
        s, "22-jamie-gapyear.png",
        Inches(0.68), Inches(1.94), Inches(8.25), Inches(4.78),
        caption="AppWorks 創辦人林之晨發起：鼓勵大學生勇敢實踐開創計畫的百萬圓夢金",
    )
    add_paper_card(s, Inches(9.12), Inches(1.94), Inches(3.53), Inches(2.85), fill_rgb=PAPER, border_rgb=BORDER, radius=0.07)
    add_pill(s, Inches(9.32), Inches(2.14), Inches(1.85), Inches(0.32), "補助新台幣 100 萬元", CORAL_BG, CORAL, font_size=11)
    add_bullets(
        s, Inches(9.32), Inches(2.58), Inches(3.15), Inches(2.05),
        [
            ("申請資格", "21 歲（含）以下大學生，須配合休學一年或保留學籍全心投入兩學期"),
            ("三不原則", "不用還、不報帳、不設商業回饋條件，附定期導師晤談與夥伴交流"),
        ],
        font_size=13.2, space_after=8,
    )
    add_chibi(s, "雙手舉高歡呼.png", Inches(9.75), Inches(4.86), Inches(2.25), Inches(1.92))

    # =========================================================
    # P23 校外圓夢經費 2 — 青年百億海外圓夢基金計畫（左卡右圖）
    # =========================================================
    s = new_slide(prs, "olive", 23)
    add_header(s, "EXTRA FUNDING 02｜國家級計畫", "教育部「青年百億海外圓夢基金計畫」", subtitle="https://twpathfinder.yda.gov.tw")

    add_paper_card(s, Inches(0.68), Inches(1.94), Inches(3.75), Inches(2.85), fill_rgb=PAPER, border_rgb=BORDER, radius=0.07)
    add_pill(s, Inches(0.88), Inches(2.14), Inches(1.85), Inches(0.32), "15–30 歲本國籍青年", SAGE_BG, SAGE, font_size=11)
    add_bullets(
        s, Inches(0.88), Inches(2.58), Inches(3.35), Inches(2.05),
        [
            ("築夢工場組", "自主提案海外圓夢（2 週～6 個月），經審查最高可獲百萬元級支持"),
            ("海外翱翔組", "部會開缺國際見習培訓，補助來回機票、保險與海外生活費"),
        ],
        font_size=13.2, space_after=8,
    )
    add_chibi(s, "開心.png", Inches(1.30), Inches(4.86), Inches(2.35), Inches(1.92))

    add_framed_screenshot(
        s, "23-twpathfinder.png",
        Inches(4.62), Inches(1.94), Inches(8.03), Inches(4.78),
        caption="教育部青年發展署「青年百億海外圓夢基金計畫」官方報名與簡章平台",
    )

    # =========================================================
    # P24 結尾：謝謝聆聽，歡迎提問！（明亮暖底收尾）
    # =========================================================
    s = new_slide(prs, "cream", 24)
    add_pill(s, Inches(0.85), Inches(1.05), Inches(2.25), Inches(0.40), "THANK YOU & Q&A", HONEY_BG, HONEY, border_rgb=HONEY, font_size=12)

    add_text_block(s, Inches(0.85), Inches(1.68), Inches(7.2), Inches(0.85), "謝謝聆聽，歡迎提問！", font_name=FONT_TITLE, font_size=40, bold=True)
    add_text_block(
        s, Inches(0.88), Inches(2.60), Inches(7.1), Inches(0.55),
        "你想去哪個國家交換？目前最卡關的是選校、英檢還是預算？",
        font_name=FONT_BODY, font_size=17, color=MUTED,
    )

    add_paper_card(s, Inches(0.85), Inches(3.55), Inches(7.00), Inches(2.55), fill_rgb=PAPER, border_rgb=BORDER, radius=0.07)
    bar_c = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.85), Inches(3.55), Inches(7.00), Inches(0.10))
    bar_c.adjustments[0] = 0.5
    bar_c.fill.solid()
    bar_c.fill.fore_color.rgb = CORAL
    bar_c.line.fill.background()
    clean_shadow(bar_c)

    add_text_block(s, Inches(1.20), Inches(3.88), Inches(6.3), Inches(0.45), "國立東華大學 國際事務處 全球移動組", font_name=FONT_TITLE, font_size=20, bold=True)
    add_bullets(
        s, Inches(1.20), Inches(4.46), Inches(6.3), Inches(1.45),
        [
            ("地點", "行政大樓 601 室"),
            ("信箱", "issa@gms.ndhu.edu.tw"),
            ("網站", "https://oia.ndhu.edu.tw/"),
        ],
        font_size=15, space_after=6,
    )

    add_speech_bubble(
        s, Inches(8.35), Inches(1.25), Inches(4.10), Inches(0.86),
        "祝大家都能順利考過門檻，\n飛向夢想中的姊妹校！",
        fill_rgb=CORAL_BG, border_rgb=CORAL, font_size=14.5, rotation=-1.5,
    )
    add_chibi(s, "雙手比愛心.png", Inches(8.35), Inches(2.20), Inches(4.15), Inches(4.40))

    OUT_PPTX.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(OUT_PPTX))
    print(f"🎉 已成功生成 Q 版療癒手繪風簡報：{OUT_PPTX} (共 {len(prs.slides)} 頁)")


if __name__ == "__main__":
    build_deck()
