"""
自動生成「Q版療癒手繪風」多頁簡報的手機免下載輪播檢視頁 (HTML Viewer)
用法：
  python scripts/build_pptx_viewer.py <主題slug> --title "簡報標題" [--folder "png子資料夾名稱"] [--subtitle "副標題說明"]

範例：
  python scripts/build_pptx_viewer.py ndhu-exchange-guide --folder 從零開始申請交換學生 --title "從零開始申請交換學生：東華大學完全指南"

功能：
1. 自動偵測 `png/<folder>/<slug>-01.png` ~ `NN.png` 的總頁數（若無 --folder 則自動搜尋 png/ 與子資料夾）。
2. 自動套用符合 Modern Web Guidance 規範的原生 CSS Scroll-Snap 左右滑動輪播＋全部展開雙模式，
   輸出至 `html/<slug>-viewer.html`，方便推送至 GitHub Pages 供手機免下載瀏覽。
"""

import argparse
import html
from pathlib import Path
import re

ROOT = Path(__file__).resolve().parent.parent
PNG_DIR = ROOT / "png"
HTML_DIR = ROOT / "html"

VIEWER_TEMPLATE = """<!DOCTYPE html>
<html lang="zh-TW">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>{safe_title}（{total} 頁 Q 版手繪簡報）</title>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Zen+Maru+Gothic:wght@500;700;900&family=Noto+Sans+TC:wght@400;500;700;900&display=swap" rel="stylesheet">
  <style>
    :root {{
      --bg: #FFF5EC;
      --paper: #FFFDF8;
      --ink: #4A3B32;
      --muted: #7A665A;
      --border: #E5D1C0;
      --coral: #D97362;
      --coral-bg: #FDECE8;
      --honey: #C88432;
      --honey-bg: #FEF2D6;
    }}

    * {{ box-sizing: border-box; margin: 0; padding: 0; }}

    body {{
      font-family: 'Zen Maru Gothic', 'Noto Sans TC', -apple-system, BlinkMacSystemFont, sans-serif;
      background: linear-gradient(180deg, #FFF7F0 0%, #FDEEE4 100%);
      color: var(--ink);
      min-height: 100dvh;
      padding: 16px 14px 40px;
    }}

    .container {{
      max-width: 1060px;
      margin: 0 auto;
    }}

    .topbar {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      margin-bottom: 14px;
    }}
    .back-link {{
      display: inline-flex;
      align-items: center;
      gap: 6px;
      min-height: 38px;
      padding: 6px 14px;
      border-radius: 999px;
      background: var(--paper);
      border: 1.5px solid var(--border);
      color: var(--ink);
      text-decoration: none;
      font-size: 13.5px;
      font-weight: 700;
      transition: background 0.15s ease;
    }}
    .back-link:hover {{ background: var(--honey-bg); }}
    .back-link:focus-visible,
    button:focus-visible {{
      outline: 3px solid var(--coral);
      outline-offset: 2px;
    }}

    .mode-switch {{
      display: inline-flex;
      gap: 6px;
      background: var(--paper);
      border: 1.5px solid var(--border);
      padding: 4px;
      border-radius: 999px;
    }}
    .mode-btn {{
      font-family: inherit;
      font-size: 13px;
      font-weight: 700;
      min-height: 32px;
      padding: 4px 14px;
      border-radius: 999px;
      border: none;
      background: transparent;
      color: var(--muted);
      cursor: pointer;
      touch-action: manipulation;
    }}
    .mode-btn[aria-pressed="true"] {{
      background: var(--coral);
      color: #FFFFFF;
    }}

    .deck-header {{
      background: var(--paper);
      border: 1.5px solid var(--border);
      border-radius: 20px;
      padding: 16px 20px;
      margin-bottom: 16px;
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
    }}
    .deck-badge {{
      display: inline-block;
      font-size: 11.5px;
      font-weight: 800;
      padding: 3px 10px;
      border-radius: 999px;
      background: var(--coral-bg);
      color: var(--coral);
      border: 1px solid var(--coral);
      margin-bottom: 6px;
    }}
    .deck-header h1 {{
      font-size: clamp(18px, 3vw, 24px);
      font-weight: 900;
      line-height: 1.3;
    }}
    .deck-sub {{
      font-size: 13px;
      color: var(--muted);
      margin-top: 3px;
    }}
    .page-counter {{
      font-size: 15px;
      font-weight: 900;
      padding: 6px 14px;
      border-radius: 12px;
      background: var(--honey-bg);
      color: var(--ink);
      border: 1.5px solid var(--border);
      white-space: nowrap;
    }}

    .carousel-shell {{
      position: relative;
    }}
    .carousel-track {{
      display: flex;
      gap: 16px;
      overflow-x: auto;
      scroll-snap-type: x mandatory;
      overscroll-behavior-x: contain;
      touch-action: manipulation;
      border-radius: 20px;
      scrollbar-width: none;
    }}
    .carousel-track::-webkit-scrollbar {{ display: none; }}

    @media (prefers-reduced-motion: no-preference) {{
      .carousel-track {{ scroll-behavior: smooth; }}
    }}

    .slide-item {{
      flex: 0 0 100%;
      scroll-snap-align: center;
      background: var(--paper);
      border: 1.5px solid var(--border);
      border-radius: 20px;
      overflow: hidden;
      box-shadow: 0 10px 24px rgba(74, 59, 50, 0.08);
    }}
    .slide-item img {{
      width: 100%;
      height: auto;
      aspect-ratio: 16 / 9;
      display: block;
      object-fit: contain;
      background: #FFFDF8;
    }}

    .carousel-controls {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      margin-top: 12px;
    }}
    .nav-btn {{
      font-family: inherit;
      font-size: 14px;
      font-weight: 800;
      min-width: 104px;
      min-height: 44px;
      padding: 8px 18px;
      border-radius: 999px;
      border: 1.5px solid var(--border);
      background: var(--paper);
      color: var(--ink);
      cursor: pointer;
      touch-action: manipulation;
      transition: background 0.15s ease, transform 0.1s ease;
    }}
    .nav-btn:hover:not(:disabled) {{
      background: var(--honey-bg);
    }}
    .nav-btn:disabled {{
      opacity: 0.4;
      cursor: not-allowed;
    }}

    .swipe-hint {{
      font-size: 12.5px;
      color: var(--muted);
      text-align: center;
      font-weight: 700;
    }}

    .carousel-markers {{
      display: flex;
      flex-wrap: wrap;
      justify-content: center;
      gap: 6px;
      margin-top: 14px;
      padding: 10px 12px;
      background: var(--paper);
      border: 1.5px solid var(--border);
      border-radius: 16px;
    }}
    .marker-btn {{
      font-family: inherit;
      font-size: 12px;
      font-weight: 800;
      min-width: 32px;
      min-height: 32px;
      padding: 4px 6px;
      border-radius: 8px;
      border: 1.5px solid var(--border);
      background: #FFF9F2;
      color: var(--muted);
      cursor: pointer;
      touch-action: manipulation;
      transition: all 0.15s ease;
    }}
    .marker-btn[aria-current="true"] {{
      background: var(--coral);
      color: #FFFFFF;
      border-color: var(--ink);
      transform: scale(1.08);
    }}

    .carousel-shell.vertical-mode .carousel-track {{
      flex-direction: column;
      overflow-x: visible;
      scroll-snap-type: none;
      gap: 18px;
    }}
    .carousel-shell.vertical-mode .slide-item {{
      flex: none;
      width: 100%;
    }}
    .carousel-shell.vertical-mode .carousel-controls,
    .carousel-shell.vertical-mode .carousel-markers {{
      display: none;
    }}

    .visually-hidden {{
      position: absolute;
      width: 1px;
      height: 1px;
      padding: 0;
      margin: -1px;
      overflow: hidden;
      clip: rect(0, 0, 0, 0);
      white-space: nowrap;
      border: 0;
    }}
  </style>
</head>
<body>
  <div class="container">
    <nav class="topbar" aria-label="頁面操作列">
      <a class="back-link" href="../index.html">← 回到圖卡作品集</a>
      <div class="mode-switch" role="group" aria-label="閱讀模式切換">
        <button type="button" class="mode-btn" id="btnSwipeMode" aria-pressed="true">📱 左右滑動</button>
        <button type="button" class="mode-btn" id="btnListMode" aria-pressed="false">📜 全部展開</button>
      </div>
    </nav>

    <header class="deck-header">
      <div>
        <span class="deck-badge">Q版療癒手繪風 · 16:9 簡報（共 {total} 頁）</span>
        <h1>{safe_title}</h1>
        <p class="deck-sub">{safe_subtitle}</p>
      </div>
      <div class="page-counter" id="pageCounter">01 / {total_padded}</div>
    </header>

    <section class="carousel-shell" id="carouselShell" aria-roledescription="carousel" aria-label="{safe_title}簡報頁面">
      <div class="carousel-controls">
        <button type="button" class="nav-btn" id="prevBtn" aria-label="上一頁">← 上一頁</button>
        <span class="swipe-hint">手機可左右滑動換頁，或點下方頁碼跳轉</span>
        <button type="button" class="nav-btn" id="nextBtn" aria-label="下一頁">下一頁 →</button>
      </div>

      <div class="carousel-track" id="track" tabindex="0" role="group" aria-label="簡報投影片" style="margin-top: 12px;">
      </div>

      <p class="visually-hidden" id="liveStatus" role="status" aria-live="polite"></p>

      <nav class="carousel-markers" id="markers" aria-label="選擇簡報頁碼"></nav>
    </section>
  </div>

  <script type="module">
    const slug = {js_slug};
    const folderPrefix = {js_folder_prefix};
    const safeAltPrefix = {js_title};
    const totalSlides = {total};
    const totalPadded = String(totalSlides).padStart(2, '0');
    const track = document.getElementById('track');
    const markers = document.getElementById('markers');
    const prevBtn = document.getElementById('prevBtn');
    const nextBtn = document.getElementById('nextBtn');
    const pageCounter = document.getElementById('pageCounter');
    const liveStatus = document.getElementById('liveStatus');
    const shell = document.getElementById('carouselShell');
    const btnSwipeMode = document.getElementById('btnSwipeMode');
    const btnListMode = document.getElementById('btnListMode');

    const slides = [];
    const markerButtons = [];

    for (let i = 1; i <= totalSlides; i++) {{
      const num = String(i).padStart(2, '0');
      const slide = document.createElement('div');
      slide.className = 'slide-item';
      slide.setAttribute('role', 'group');
      slide.setAttribute('aria-roledescription', 'slide');
      slide.setAttribute('aria-label', `第 ${{i}} 頁，共 ${{totalSlides}} 頁`);

      const img = document.createElement('img');
      img.src = `../png/${{folderPrefix}}${{slug}}-${{num}}.png`;
      img.alt = `${{safeAltPrefix}} 第 ${{i}} 頁`;
      img.loading = i <= 3 ? 'eager' : 'lazy';
      slide.appendChild(img);
      track.appendChild(slide);
      slides.push(slide);

      const mBtn = document.createElement('button');
      mBtn.type = 'button';
      mBtn.className = 'marker-btn';
      mBtn.textContent = num;
      mBtn.setAttribute('aria-label', `跳至第 ${{i}} 頁`);
      mBtn.addEventListener('click', () => goToSlide(i - 1, true));
      markers.appendChild(mBtn);
      markerButtons.push(mBtn);
    }}

    let pendingTarget = null;
    let lastSettled = 0;
    let rafPending = false;
    let scrollFallbackTimer = null;

    function getCurrentIndex() {{
      const center = track.scrollLeft + track.clientWidth / 2;
      let best = 0;
      let bestDist = Infinity;
      for (let i = 0; i < slides.length; i++) {{
        const sCenter = slides[i].offsetLeft + slides[i].offsetWidth / 2;
        const d = Math.abs(sCenter - center);
        if (d < bestDist) {{
          bestDist = d;
          best = i;
        }}
      }}
      return best;
    }}

    function syncMarkersAndCounter(idx) {{
      pageCounter.textContent = `${{String(idx + 1).padStart(2, '0')}} / ${{totalPadded}}`;
      markerButtons.forEach((b, i) => {{
        if (i === idx) b.setAttribute('aria-current', 'true');
        else b.removeAttribute('aria-current');
      }});
    }}

    function syncButtons(idx) {{
      const prevWasFocused = document.activeElement === prevBtn;
      const nextWasFocused = document.activeElement === nextBtn;
      prevBtn.disabled = idx <= 0;
      nextBtn.disabled = idx >= totalSlides - 1;
      if (prevBtn.disabled && prevWasFocused) nextBtn.focus();
      if (nextBtn.disabled && nextWasFocused) prevBtn.focus();
    }}

    function goToSlide(targetIdx, announce = false) {{
      const clamped = Math.max(0, Math.min(totalSlides - 1, targetIdx));
      pendingTarget = clamped;
      syncMarkersAndCounter(clamped);
      const slide = slides[clamped];
      const delta = (slide.offsetLeft + slide.offsetWidth / 2) - (track.scrollLeft + track.clientWidth / 2);
      track.scrollBy({{ left: delta }});
      if (announce) {{
        liveStatus.textContent = `第 ${{clamped + 1}} 頁，共 ${{totalSlides}} 頁`;
      }}
    }}

    function handleSettled() {{
      const idx = getCurrentIndex();
      pendingTarget = null;
      syncMarkersAndCounter(idx);
      syncButtons(idx);
      if (idx !== lastSettled) {{
        lastSettled = idx;
        liveStatus.textContent = `第 ${{idx + 1}} 頁，共 ${{totalSlides}} 頁`;
      }}
    }}

    prevBtn.addEventListener('click', () => {{
      const base = pendingTarget !== null ? pendingTarget : getCurrentIndex();
      goToSlide(base - 1, true);
    }});

    nextBtn.addEventListener('click', () => {{
      const base = pendingTarget !== null ? pendingTarget : getCurrentIndex();
      goToSlide(base + 1, true);
    }});

    track.addEventListener('scroll', () => {{
      if (pendingTarget === null && !rafPending) {{
        rafPending = true;
        requestAnimationFrame(() => {{
          rafPending = false;
          syncMarkersAndCounter(getCurrentIndex());
        }});
      }}
      if (!('onscrollend' in window)) {{
        clearTimeout(scrollFallbackTimer);
        scrollFallbackTimer = setTimeout(handleSettled, 120);
      }}
    }});

    if ('onscrollend' in window) {{
      track.addEventListener('scrollend', handleSettled);
    }}

    track.addEventListener('keydown', (e) => {{
      if (e.key === 'ArrowRight') {{
        e.preventDefault();
        const base = pendingTarget !== null ? pendingTarget : getCurrentIndex();
        goToSlide(base + 1, true);
      }} else if (e.key === 'ArrowLeft') {{
        e.preventDefault();
        const base = pendingTarget !== null ? pendingTarget : getCurrentIndex();
        goToSlide(base - 1, true);
      }}
    }});

    btnSwipeMode.addEventListener('click', () => {{
      shell.classList.remove('vertical-mode');
      btnSwipeMode.setAttribute('aria-pressed', 'true');
      btnListMode.setAttribute('aria-pressed', 'false');
    }});

    btnListMode.addEventListener('click', () => {{
      shell.classList.add('vertical-mode');
      btnSwipeMode.setAttribute('aria-pressed', 'false');
      btnListMode.setAttribute('aria-pressed', 'true');
    }});

    syncMarkersAndCounter(0);
    syncButtons(0);
  </script>
</body>
</html>
"""


def detect_slide_count(slug: str, folder: str | None = None) -> tuple[int, str | None]:
    pattern = re.compile(rf"^{re.escape(slug)}-(\d+)\.png$")
    search_dirs: list[tuple[Path, str | None]] = []
    if folder:
        search_dirs.append((PNG_DIR / folder, folder))
    else:
        search_dirs.append((PNG_DIR / slug, slug))
        search_dirs.append((PNG_DIR, None))
        if PNG_DIR.exists():
            for sub in sorted(PNG_DIR.iterdir()):
                if sub.is_dir() and sub.name != slug:
                    search_dirs.append((sub, sub.name))

    for d, resolved_folder in search_dirs:
        if not d.exists():
            continue
        nums = [int(m.group(1)) for p in d.iterdir() if (m := pattern.match(p.name))]
        if nums:
            return max(nums), resolved_folder

    raise FileNotFoundError(f"在 {PNG_DIR} 找不到 {slug}-01.png 等對應圖檔，請先執行階段 3 匯出。")


def build_viewer(slug: str, title: str, subtitle: str, pages: int | None = None, folder: str | None = None) -> Path:
    import json

    detected_total, resolved_folder = detect_slide_count(slug, folder=folder)
    total = pages if pages is not None else detected_total
    folder_prefix = f"{resolved_folder}/" if resolved_folder else ""
    out_path = HTML_DIR / f"{slug}-viewer.html"
    HTML_DIR.mkdir(parents=True, exist_ok=True)
    rendered = VIEWER_TEMPLATE.format(
        safe_title=html.escape(title),
        safe_subtitle=html.escape(subtitle),
        total=total,
        total_padded=f"{total:02d}",
        js_slug=json.dumps(slug, ensure_ascii=False),
        js_folder_prefix=json.dumps(folder_prefix, ensure_ascii=False),
        js_title=json.dumps(title, ensure_ascii=False),
    )
    out_path.write_text(rendered, encoding="utf-8")
    print(f"✨ 已生成手機滑動檢視頁：{out_path.relative_to(ROOT)}（共 {total} 頁，來源：png/{folder_prefix}）")
    return out_path


def main() -> None:
    parser = argparse.ArgumentParser(description="生成 Q 版療癒手繪風多頁簡報之手機免下載輪播檢視頁")
    parser.add_argument("slug", help="主題檔名前綴（對應 png/<folder>/<slug>-01.png）")
    parser.add_argument("--title", required=True, help="簡報頁面標題")
    parser.add_argument("--subtitle", default="手機免下載直覺檢視｜支援左右滑動換頁與全部展開模式", help="副標題說明")
    parser.add_argument("--folder", default=None, help="png/ 下的簡報子資料夾名稱（省略則自動偵測）")
    parser.add_argument("--pages", type=int, default=None, help="總頁數（省略則自動掃描 png/ 目錄）")
    args = parser.parse_args()
    build_viewer(args.slug, args.title, args.subtitle, args.pages, args.folder)


if __name__ == "__main__":
    main()
