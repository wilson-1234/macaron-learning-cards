"""
Markdown 筆記轉 HTML 圖卡工具 (build_html.py)
專為初學者設計：完全使用 Python 內建標準庫，不需要額外安裝任何套件。
支援將 notes/*.md 自動填入 templates/base.html，並依據 card_id 自動輪替馬卡龍口味與幾何構圖。

使用方式：
  python scripts/build_html.py notes/card-workflow-guide.md
  python scripts/build_html.py notes/card-workflow-guide.md --theme blueberry
"""

import html
import os
import re
import sys

DEFAULT_EMOJIS = ["🎯", "⚡", "🧘", "💡"]

# 4 種馬卡龍口味與對應 4 套不重複 3D 果凍構圖
THEMES = ["strawberry", "peach", "blueberry", "lemon"]
LAYOUT_SHAPES = {
    "layout-1": [
        '<div class="geo-3d shape-sphere pos-tr"></div>',
        '<div class="geo-3d shape-pill pos-ml"></div>',
        '<div class="geo-3d shape-cube pos-br"></div>',
        '<div class="geo-3d shape-mini pos-bl"></div>',
        '<div class="geo-3d shape-bubble pos-b1"></div>',
        '<div class="geo-3d shape-bubble pos-b2"></div>',
    ],
    "layout-2": [
        '<div class="geo-3d shape-donut pos-tr"></div>',
        '<div class="geo-3d shape-sphere pos-bl"></div>',
        '<div class="geo-3d shape-pill pos-mr"></div>',
        '<div class="geo-3d shape-mini pos-br"></div>',
        '<div class="geo-3d shape-bubble pos-b1"></div>',
        '<div class="geo-3d shape-bubble pos-b2"></div>',
    ],
    "layout-3": [
        '<div class="geo-3d shape-pill pos-tr"></div>',
        '<div class="geo-3d shape-blob pos-ml"></div>',
        '<div class="geo-3d shape-sphere pos-br"></div>',
        '<div class="geo-3d shape-cube pos-bl"></div>',
        '<div class="geo-3d shape-bubble pos-b1"></div>',
        '<div class="geo-3d shape-bubble pos-b2"></div>',
    ],
    "layout-4": [
        '<div class="geo-3d shape-cube pos-tr"></div>',
        '<div class="geo-3d shape-donut pos-ml"></div>',
        '<div class="geo-3d shape-pill pos-br"></div>',
        '<div class="geo-3d shape-mini pos-bl"></div>',
        '<div class="geo-3d shape-bubble pos-b1"></div>',
        '<div class="geo-3d shape-bubble pos-b2"></div>',
    ],
}


def parse_frontmatter(text):
    """解析 Markdown 開頭的 --- YAML 區塊 ---"""
    meta = {
        "title": "未命名學習圖卡",
        "category": "知識筆記",
        "tags": [],
        "card_id": "01",
    }
    match = re.match(r"^---\s*\n(.*?)\n---\s*\n(.*)$", text, re.DOTALL)
    if not match:
        return meta, text

    raw_meta, body = match.group(1), match.group(2)
    for line in raw_meta.splitlines():
        if ":" not in line:
            continue
        key, val = line.split(":", 1)
        key = key.strip()
        val = val.strip()

        if val.startswith("[") and val.endswith("]"):
            items = [item.strip().strip('"').strip("'") for item in val[1:-1].split(",")]
            meta[key] = [item for item in items if item]
        else:
            meta[key] = val.strip('"').strip("'")

    return meta, body


def md_bold_to_html(text):
    """將 Markdown 的 **粗體** 與 `行內碼` 轉為乾淨 HTML"""
    escaped = html.escape(text)
    escaped = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", escaped)
    escaped = re.sub(r"`(.+?)`", r"\1", escaped)
    return escaped


def parse_sections(body):
    """從 Markdown 內文拆解出：核心定義、要點列表(或表格+重點條)、記憶口訣"""
    definition = ""
    points = []
    table_data = None
    insights = []
    formula = ""

    h2_blocks = re.split(r"(?m)^##\s+", body)
    for block in h2_blocks:
        if not block.strip():
            continue
        lines = block.splitlines()
        heading = lines[0].strip()
        content = "\n".join(lines[1:]).strip()

        if "定義" in heading:
            quote_lines = [
                re.sub(r"^>\s*", "", ln).strip()
                for ln in content.splitlines()
                if ln.strip().startswith(">")
            ]
            raw_def = " ".join(quote_lines) if quote_lines else content
            raw_def = re.sub(r"^\*\*核心定義[：:]\*\*\s*", "", raw_def)
            definition = md_bold_to_html(raw_def)

        elif "口訣" in heading:
            quote_lines = [
                re.sub(r"^>\s*", "", ln).strip()
                for ln in content.splitlines()
                if ln.strip().startswith(">")
            ]
            raw_formula = " ".join(quote_lines) if quote_lines else lines[1].strip()
            raw_formula = raw_formula.replace("**", "").strip("「」\"'")
            # 依「、」或「，」切分完整分句，用 .keep-phrase 包裹以確保換行時不從句中切斷
            tokens = re.split(r"([、，])", raw_formula)
            phrases = []
            for i in range(0, len(tokens), 2):
                seg = tokens[i]
                punct = tokens[i + 1] if i + 1 < len(tokens) else ""
                combined = (seg + punct).strip()
                if combined:
                    phrases.append(f'<span class="keep-phrase">{html.escape(combined)}</span>')
            formula = "".join(phrases) if phrases else html.escape(raw_formula)

        elif "|" in content and re.search(r"(?m)^\|[\s:\-\|]+\|$", content):
            # 解析 Markdown 表格
            table_lines = [ln.strip() for ln in content.splitlines() if ln.strip().startswith("|")]
            if len(table_lines) >= 3:
                headers = [c.strip() for c in table_lines[0].strip("|").split("|")]
                rows = []
                for row_ln in table_lines[2:]:
                    cells = [c.strip() for c in row_ln.strip("|").split("|")]
                    if any(cells):
                        rows.append(cells)
                table_data = {"headers": headers, "rows": rows}

        elif "###" in content:
            h3_blocks = re.split(r"(?m)^###\s+", content)
            for sub in h3_blocks:
                if not sub.strip():
                    continue
                sub_lines = sub.splitlines()
                sub_title = sub_lines[0].strip()

                emoji = DEFAULT_EMOJIS[len(points) % len(DEFAULT_EMOJIS)]
                num_emoji_match = re.match(r"^(\d+\.\s*)([^\w\s\d\.\u4e00-\u9fff]+)\s*(.+)$", sub_title)
                emoji_match = re.match(r"^([^\w\s\d\.\u4e00-\u9fff]+)\s*(.+)$", sub_title)
                if num_emoji_match:
                    emoji = num_emoji_match.group(2).strip()
                    sub_title = f"{num_emoji_match.group(1)}{num_emoji_match.group(3).strip()}"
                elif emoji_match:
                    emoji = emoji_match.group(1).strip()
                    sub_title = emoji_match.group(2).strip()
                sub_title = sub_title.replace("`", "")

                bullets = []
                for ln in sub_lines[1:]:
                    ln_strip = ln.strip()
                    if ln_strip == "---" or ln_strip.startswith("---"):
                        continue
                    if ln_strip.startswith(("* ", "- ")):
                        bullets.append(re.sub(r"^[\*\-]\s*", "", ln_strip))

                points.append({
                    "emoji": emoji,
                    "title": sub_title,
                    "bullets": bullets,
                })

        else:
            # 表格下方的補充重點條 (例如 * **模型分工**：...)，條數依內容自然決定
            for ln in content.splitlines():
                ln_strip = ln.strip()
                if ln_strip.startswith(("* ", "- ")):
                    item_txt = re.sub(r"^[\*\-]\s*", "", ln_strip)
                    m = re.match(r"^(?:\*\*)?([^：:]+?)(?:\*\*)?[：:]\s*(.+)$", item_txt)
                    if m:
                        insights.append((m.group(1).strip(), m.group(2).strip()))
                    else:
                        insights.append(("重點提醒", item_txt))

    return definition, points, table_data, insights, formula


def render_table_and_insights_html(table_data, insights):
    """將表格與選用重點條渲染為果凍表格 HTML"""
    ths = "".join(f"<th>{md_bold_to_html(h)}</th>" for h in table_data["headers"])
    trs = []
    for r_idx, row in enumerate(table_data["rows"]):
        tds = []
        for c_idx, cell in enumerate(row):
            cell_html = md_bold_to_html(cell)
            if c_idx == 0:
                clean_label = html.escape(cell.replace("**", ""))
                tds.append(f'<td><span class="tier-pill tier-{(r_idx % 5) + 1}">{clean_label}</span></td>')
            elif c_idx == 1 and ("NT$" in cell or "$" in cell):
                tds.append(f'<td style="font-weight:800; color:#1E293B; white-space:nowrap;">{cell_html}</td>')
            else:
                tds.append(f"<td>{cell_html}</td>")
        trs.append(f"<tr>{''.join(tds)}</tr>")

    table_html = (
        '<div class="jelly-table-wrap">\n'
        '  <table class="jelly-table">\n'
        f'    <thead><tr>{ths}</tr></thead>\n'
        f'    <tbody>{"".join(trs)}</tbody>\n'
        '  </table>\n'
        '</div>'
    )

    if not insights:
        return table_html

    ins_items = []
    for idx, (label, text) in enumerate(insights):
        ins_items.append(
            f'<div class="insight-item">\n'
            f'  <span class="ins-badge ins-{(idx % 4) + 1}">{html.escape(label)}</span>\n'
            f'  <span class="ins-text">{md_bold_to_html(text)}</span>\n'
            f'</div>'
        )
    insights_html = '<div class="insights-strip">\n  ' + "\n  ".join(ins_items) + "\n</div>"
    return f"{table_html}\n      {insights_html}"


def render_point_html(index, point):
    """將單一要點轉換為 HTML 卡片"""
    bullets_html = []
    for b in point["bullets"]:
        m = re.match(r"^(?:\*\*)?(原理|解法)(?:\*\*)?[：:]\s*(.+)$", b)
        if m:
            label, text = m.group(1), m.group(2)
            badge_cls = "badge-principle" if label == "原理" else "badge-solution"
            bullets_html.append(
                f'<p><span class="{badge_cls}">{label}</span>'
                f'<span class="bullet-text">{md_bold_to_html(text)}</span></p>'
            )
        else:
            bullets_html.append(f"<p>{md_bold_to_html(b)}</p>")

    return (
        f'<div class="point-card point-{index}">\n'
        f'  <div class="point-title"><span>{point["emoji"]}</span> {html.escape(point["title"])}</div>\n'
        f'  <div class="point-desc">\n'
        f'    {"".join(bullets_html)}\n'
        f'  </div>\n'
        f'</div>'
    )


def pick_theme_and_layout(meta, cli_theme=None):
    """根據 card_id 自動輪替馬卡龍口味與幾何構圖，也支援手動指定"""
    try:
        card_num = int(re.sub(r"\D", "", str(meta.get("card_id", "1"))) or "1")
    except ValueError:
        card_num = 1

    # 讓 #02 維持 strawberry + layout-1，#03 自動輪替為 peach + layout-2
    variant_idx = (card_num - 2) % len(THEMES)

    theme_name = cli_theme or meta.get("theme") or THEMES[variant_idx]
    if theme_name not in THEMES:
        theme_name = THEMES[variant_idx]

    layout_keys = list(LAYOUT_SHAPES.keys())
    layout_name = meta.get("layout") or layout_keys[variant_idx % len(layout_keys)]
    if layout_name not in LAYOUT_SHAPES:
        layout_name = layout_keys[variant_idx % len(layout_keys)]

    return f"theme-{theme_name}", layout_name, "\n      ".join(LAYOUT_SHAPES[layout_name])


def build_html_from_md(md_path, template_path="templates/base.html", output_dir="html", cli_theme=None):
    """讀取 Markdown 檔案，套用模板並輸出至 html/ 資料夾"""
    with open(md_path, "r", encoding="utf-8") as f:
        raw_text = f.read()

    with open(template_path, "r", encoding="utf-8") as f:
        template_html = f.read()

    meta, body = parse_frontmatter(raw_text)
    definition_html, points, table_data, insights, formula = parse_sections(body)
    theme_class, layout_class, bg_shapes_html = pick_theme_and_layout(meta, cli_theme)

    tags_html = "\n          ".join(
        f'<span class="tag topic-tag">{html.escape(tag)}</span>'
        for tag in meta.get("tags", [])[:3]
    )

    if table_data:
        extra_canvas_class = "has-table"
        body_html = render_table_and_insights_html(table_data, insights)
    else:
        extra_canvas_class = ""
        cards_html = "\n        ".join(
            render_point_html((i % 4) + 1, pt) for i, pt in enumerate(points)
        )
        body_html = f'<div class="points-grid">\n        {cards_html}\n      </div>'

    replacements = {
        "{{title}}": html.escape(meta.get("title", "")),
        "{{category}}": html.escape(meta.get("category", "")),
        "{{tags_html}}": tags_html,
        "{{definition_html}}": definition_html,
        "{{body_html}}": body_html,
        "{{formula}}": formula,
        "{{card_id}}": html.escape(str(meta.get("card_id", "01"))),
        "{{theme_class}}": theme_class,
        "{{layout_class}}": layout_class,
        "{{extra_canvas_class}}": extra_canvas_class,
        "{{bg_shapes_html}}": bg_shapes_html,
    }

    output_html = template_html
    for placeholder, value in replacements.items():
        output_html = output_html.replace(placeholder, value)

    os.makedirs(output_dir, exist_ok=True)
    base_name = os.path.splitext(os.path.basename(md_path))[0]
    out_path = os.path.join(output_dir, f"{base_name}.html")

    with open(out_path, "w", encoding="utf-8") as f:
        f.write(output_html)

    print(f"✅ 成功生成 HTML 圖卡：{out_path}（口味：{theme_class}，構圖：{layout_class}）")
    return out_path


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("💡 使用方式：python scripts/build_html.py notes/你的筆記.md [--theme 口味名稱]")
        print("可用口味：strawberry (草莓薄荷), peach (蜜桃蘇打), blueberry (藍莓優格), lemon (檸檬抹茶)")
        sys.exit(0)

    target_md = sys.argv[1]
    chosen_theme = None
    if "--theme" in sys.argv:
        idx = sys.argv.index("--theme")
        if idx + 1 < len(sys.argv):
            chosen_theme = sys.argv[idx + 1]

    if not os.path.exists(target_md):
        print(f"❌ 找不到檔案：{target_md}")
        sys.exit(1)

    build_html_from_md(target_md, cli_theme=chosen_theme)
