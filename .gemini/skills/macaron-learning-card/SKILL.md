---
name: macaron-learning-card
description: "將跨領域學習筆記轉換為固定風格「清新馬卡龍冰淇淋風 (Q彈幾何立體版)」的單頁 HTML 學習圖卡。依據 AGENTS.md 規範嚴格執行階段審查，確保橫式 16:9 電腦簡報視覺品質。"
---

# 清新馬卡龍風 HTML 學習圖卡製作技能 (Macaron Learning Card Skill)

本技能規範專門用於將 `notes/*.md` 的結構化筆記，渲染為統一樣式、高質感的單頁 HTML 學習圖卡（橫式 16:9 電腦簡報比例），輸出至 `html/*.html`。

---

## 視覺風格規範 (Style Manifest)

本專案全面固定採用 **「清新馬卡龍冰淇淋風 (Q彈幾何立體版)」**：
1. **背景幾何與極光流體層 (`.bg-gradient-mesh`)**：
   * 內建 **4 種馬卡龍口味變奏**（`theme-strawberry` 草莓薄荷、`theme-peach` 蜜桃蘇打、`theme-blueberry` 藍莓優格、`theme-lemon` 檸檬抹茶）與 **4 套不重複邊角構圖**（`layout-1` ~ `layout-4`），由 `build_html.py` 依 `card_id` 自動輪替（亦可於 Frontmatter 用 `theme:` / `layout:` 或 `--theme` 指定），確保同系列風格統一但每張卡背景不撞衫。
   * 3D 果凍幾何元件包含：高光圓球、流光膠囊、Chubby 方塊、立體曲面甜甜圈環、胖水滴軟糖與反光氣泡。
2. **前景資訊層 (`.content-container`)**：
   * 採用半透明白色果凍卡片（Glassmorphism）與模糊光暈（`backdrop-filter: blur(14px)`），背景若隱若現但保證文字極度清晰。
   * **禁止非文字方塊遮擋插圖（重要）**：頂部標題區嚴禁放置多餘的 Emoji 裝飾方塊（Badge），必須完整釋放右上角視野，讓右上角精緻的 3D 馬卡龍高光果凍球自然展露，保持視覺純淨與通透感。
   * 頂邊彩虹飾條：各要點卡片依序循環套用粉櫻、湖水綠、香芋紫、奶油黃的雙色漸層頂條。
   * **核心要點數量依資料內容自然決定（重要）**：每張圖卡的核心要點卡片數量**必須依據原始資料來源的邏輯結構自然呈現**（例如：2 點對比、3 大機制、4 個步驟或 5 項原則皆可），**嚴禁為了排版整齊而刻意硬湊成 3 點或刪減重要重點**。橫式與直式版面皆採彈性自動適應排版。
   * **矩陣表格版型規範（`card_type: "table"`）**：
     * 適用「多組對象 × 多個相同比較維度」之內容，採半透明毛玻璃果凍表格（`.jelly-table-wrap`）、馬卡龍漸層表頭與交錯淡底列；首欄層級可使用漸層膠囊（`.tier-pill`），價格與關鍵數字加粗並套用 `white-space: nowrap`。
     * **防爆版與文字分流**：儲存格只放精煉關鍵詞與數字；較長的補充說明或提醒分流至表格下方的 **「精簡重點提醒條（`.insights-strip`）」**，**條數完全依內容自然調整（不固定 3 條，可 1～N 條或省略）**，橫式依條數自動均分欄寬（`auto-fit`），A4 直式轉為垂直單欄並維持懸掛對齊。
   * **進階圖表版型與插圖資源庫（參考 `馬卡龍主題範例.pptx`）**：
     * **擴充圖表範本**：遇到適合視覺化的主題時，可使用馬卡龍風格的 **長條圖（Bar Chart）**、**折線圖（Line Chart）**、**心智圖（Mind Map）**、**SWOT 四象限** 或 **白板便利貼（Sticky Notes）** 呈現。
     * **內建插圖與圖示庫**：`assets/macaron-illustrations/` 存有 12 張透明去背馬卡龍插圖，`assets/macaron-icons/` 存有 16 個極簡線性 SVG 圖示，可直接嵌入圖卡，或以此「`#3C3C3D` 石墨灰線條 ＋ 馬卡龍粉彩填充」風格繪製同款 SVG 插圖（須注意不遮擋右上角果凍幾何視野）。
3. **字型與文字色塊排版規範**：
   * 優先載入 Google Fonts `Zen Maru Gothic` 與 `Noto Sans TC`，主要文字採用石墨灰 `#3C3C3D`。
   * **防止文字色塊折行斷裂與精簡長度（重要）**：所有行內重點強調色塊、文字標籤（`.tag`、`.badge-principle`、`.badge-solution`、`strong` 強調底色）必須加上 `white-space: nowrap;` 與 `box-decoration-break: clone;`，嚴格防止文字底色跨行遭生硬切斷；`strong` 強調詞組應精簡（建議 2～8 字），避免過長導致提早折行。
   * **內文換行懸掛對齊（重要）**：帶有前綴標籤的內文（`核心定義：`、`[原理]`/`[解法]` 膠囊、`✨ 實踐口訣：`）必須使用 Flex 分欄對齊，確保換行後的第二行文字對齊首行內文起點，嚴禁貼回最左側標籤下方。
   * **重要句子與分句完整保護（重要）**：標題（套用 `text-wrap: balance;`）與實踐口訣等重要句子，須確保換行時保留完整分句（以 `.keep-phrase` 包裹完整子句），不硬性指定每行句數，但嚴禁從詞組或句子中間切斷，並搭配 `line-break: strict;` 遵守中文避頭尾規則。

---

## 運作流程與品質門禁守則

### 門禁規則（嚴格遵循 AGENTS.md）
* **禁止未確認自動推進行程**：在生成 HTML 圖卡前，必須確認「階段 1：筆記草稿 (Markdown)」已獲得使用者認可。
* **生成 HTML 後**：必須向使用者提供可點擊的本地預覽檔案路徑（如 `[html/filename.html](file:///...)`），請使用者確認視覺和文字排版無誤。

---

## 檔案與資料夾路徑

* **CSS 樣式源檔**：`templates/macaron-style.css`
* **HTML 基礎模板**：`templates/base.html`
* **輸入筆記目錄**：`notes/*.md`
* **輸出 HTML 目錄**：`html/*.html`

---

## Markdown 輸入規範 (Frontmatter & 結構)

輸入的 `.md` 必須符合以下 YAML Frontmatter 格式，以利精確解析為圖卡組件：

```markdown
---
title: "卡片主標題"
category: "學科或領域分類"
tags: ["標籤1", "標籤2", "標籤3"]
emoji: "🍅"
card_id: "01"
---

## 核心定義
一句話清晰定義，字數約 30～60 字，點出核心本質。

## 核心要點拆解（數量依資料來源自然決定，不固定 3 點）
### 1. [Emoji] 要點一標題
- 原理：解釋底層機轉
- 解法：具體做法

### 2. [Emoji] 要點二標題
- 原理：解釋底層機轉
- 解法：具體做法

<!-- 依實際內容自然增減，例如只有 2 點對比就停在 2 點，有 4~5 個步驟或原則就如實列出 -->

## 記憶口訣
一句朗朗上口的口訣或行動清單（例如：只盯計時器、雜念先寫下、鈴響立刻停、四顆大休息！）
```

---

## 生成單頁 HTML 與 A4 PNG 導出指南

1. **雙模版響應式設計 (`templates/macaron-style.css`)**：
   - **寬螢幕 (`>= 761px`)**：預設為 **16:9 電腦橫式簡報**，核心要點呈橫向多欄並排。
   - **窄螢幕 / 列印 (`@media (max-width: 760px), print`)**：自動切換為 **A4 直式圖卡 (`680x962`)**，核心要點轉為垂直堆疊，並隱藏外圍深色背景。
2. **一鍵轉換 Markdown 為 HTML (`scripts/build_html.py`)**：
   - 使用純 Python 內建標準庫，執行 `python scripts/build_html.py notes/<檔名>.md` 即可輸出至 `html/<檔名>.html`。
3. **階段 3 導出 PNG（`scripts/export_png.py`）**：
   - **A4 直式（預設）**：確認階段 2 HTML 預覽無誤後，執行 `python scripts/export_png.py html/<檔名>.html png/<檔名>.png`，以 `680x962` 視窗搭配 `scale=2` 輸出 `1360x1924` 高解析度 PNG。
   - **16:9 橫式（加選）**：若使用者需要橫式版本，加上 `--landscape` 參數：`python scripts/export_png.py html/<檔名>.html png/<檔名>-landscape.png --landscape`，輸出 `2400x1350` 高解析度橫式 PNG。
