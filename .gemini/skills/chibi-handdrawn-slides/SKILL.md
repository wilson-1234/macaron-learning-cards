---
name: chibi-handdrawn-slides
description: 用「Q 版療癒手繪風」做 16:9 HTML 簡報（Claude Slides 或離線 HTML）：寫大綱、每頁配背景與角色、排版、去 AI 味改字、檢查後匯出 PDF／PPTX。使用者說做簡報、Q 版、療癒手繪風時使用。
---

# Q 版療癒手繪風簡報

把一份內容（筆記、報告、專題說明）做成奶油色系、手繪 Q 版角色的 16:9 簡報。
期末專題《數據不出門》17 頁是用這套流程做的，下面的範例取自那份簡報，換題材時照步驟重來即可。

## 和 chibi-handdrawn-pptx 的關係

同資料夾的 `.gemini/skills/chibi-handdrawn-pptx` 是用 python-pptx 產 PPTX 的路線。這份是 HTML 路線（Claude Slides 或每頁一個 HTML），視覺規範相同，另外多了「每頁配背景與角色表」和「去 AI 味改字」兩步。要交 PPTX 原生檔用那份，要線上簡報、在 Claude 裡做或快速出 PDF 用這份。

## 素材在哪裡

素材都在本資料夾（antigravity圖卡工作流）的 `assets/`：

| 位置 | 內容 |
|---|---|
| `assets/chibi-handdrawn/bg/` | 1920×1080 底圖，檔名格式 `編號_色名_16比9.jpg`（如 `01_奶油白_16比9.jpg`） |
| `assets/chibi-handdrawn/characters/` | 去背 Q 版角色 PNG，檔名就是角色的動作或情緒（如 `打招呼.png`） |
| `assets/chibi-handdrawn/deco/` | 手繪裝飾（選用） |
| `assets/fonts/jf-openhuninn-2.1.ttf` | jf open 粉圓 2.1（標題） |
| `assets/fonts/iansui/Iansui-Regular.ttf` | 芫荽（內文），OFL 授權 |

貼圖會陸續增加，**不要照記憶或這份文件挑圖**。每次開始配圖前，先列出 `bg/` 和 `characters/` 現有的檔案，從檔名判斷顏色和角色動作，再排配圖表。唯一固定規則：**檔名含「柔和咖啡色」的背景（目前是 04）太深，不用。**

在別的專案（例如 Claude 雲端對話）用這份技能時，先把要用的背景、角色、字型上傳過去，或連上這台電腦取用。新增貼圖時照 chibi-handdrawn-pptx 的做法先跑 `python scripts/prepare_chibi_assets.py` 去背分類。

## 流程

### 1. 寫大綱（先給使用者看）

- 先問清楚：給誰看、報告幾分鐘、要不要講稿、哪些數字或名稱已定案。
- 一頁一個重點，頁數照內容來，不硬湊。常見骨架：封面 → 問題 → 原則／目標 → 做法 → 成果（可多頁）→ 數據 → 心得 → 下一步 → 結語。
- 大綱用表格列：頁序、檔名（英文短字，如 `cover`、`problem`）、標題、這頁要講的一句話、要放的圖或數據。
- 使用者看過大綱再往下做。

### 2. 每頁配背景與角色

- 先列出資料夾裡現有的背景和角色，再排一張「頁 → 背景 → 角色」表，確認後再排版。範例（取自期末專題，實際用哪些看當時資料夾裡有什麼）：

  | 頁 | 背景 | 角色 |
  |---|---|---|
  | cover | 01 奶油白 | 打招呼 |
  | problem | 02 淡粉橘 | 雙手托著臉頰 |
  | pipeline | 03 奶茶淺棕 | 開心 |
  | 表格頁 | 06 柔和淡黃 | （不放角色） |
  | end | 02 淡粉橘 | 感謝 |

- 規則：每頁最多一款角色；角色情緒要對上那頁內容（問題頁托臉頰、成果頁歡呼、結語感謝）；相鄰兩頁不用同一張背景；表格多的頁可以不放角色。

### 3. 排版

- 畫布 1920×1080，內縮白色圓角框（left 64、top 48、圓角 36）。
- 色票：主文字 #4A3B32、次要文字 #7A685D、卡片 #FFFDF9、框線 #E6D5C3；點綴蜜桃 #F4A29E、奶茶 #E8B48A、鼠尾草綠 #9BB899、奶油黃 #F3D078。
- 標題用粉圓，內文用芫荽。不用純黑、不用深色封面、標題下不加細線。
- 頁首放一顆膠囊標籤（`.pill`）＋標題；內容用 `.note` 卡片或 `.bar` 橫條。
- 卡片可微旋轉 ±1.2°；對話泡泡 −2°、蜜桃色框，寫角色說的一句話。
- 角色固定在右側；有直式資訊圖卡或截圖時，圖放右邊，說明小卡和角色放左邊較窄的空間。
- 不要連續出現三欄等寬卡片；內文字級不小於 26px。
- 頁尾左邊放「簡報名稱｜報告人」，右邊放兩位數頁碼。講稿寫在 `<aside>`。

#### 共用樣式 deck.css

```css
:root{--ink:#4A3B32;--sub:#7A685D;--card:#FFFDF9;--line:#E6D5C3;--peach:#F4A29E;--tea:#E8B48A;--sage:#9BB899;--yellow:#F3D078;}
section{box-sizing:border-box;padding:128px 160px;color:var(--ink);font-family:'Iansui','jf-openhuninn-2.1',sans-serif;background:#FBF1E6;}
.bg{position:absolute;left:0;top:0;width:1920px;height:1080px;object-fit:cover;}
.frame{position:absolute;left:64px;top:48px;width:1792px;height:984px;box-sizing:border-box;border:3px solid rgba(255,253,249,.75);border-radius:36px;}
h1,h2,h3,.hand{font-family:'jf-openhuninn-2.1','Iansui',sans-serif;color:var(--ink);margin:0;font-weight:400;}
h1{font-size:120px;line-height:1.3;}
h2{font-size:72px;line-height:1.3;}
h3{font-size:44px;line-height:1.35;}
p,li{font-size:36px;line-height:1.6;color:var(--ink);margin:0;}
.sub{color:var(--sub);}
.pill{display:inline-block;margin:0;padding:10px 44px;border:3px solid var(--tea);background:#FFF3DC;border-radius:999px;font-family:'jf-openhuninn-2.1',sans-serif;font-size:30px;letter-spacing:2px;color:#9A5B22;}
.pill.peach{border-color:var(--peach);background:#FDE7E3;color:#A8463E;}
.pill.sage{border-color:var(--sage);background:#EEF4EA;color:#4E6B4C;}
.note{background:var(--card);border:3px solid var(--line);border-radius:28px;padding:40px 48px;box-sizing:border-box;box-shadow:0 6px 0 rgba(122,104,93,.12);}
.bar{background:var(--card);border:3px solid var(--line);border-left:14px solid var(--peach);border-radius:20px;padding:24px 40px;box-sizing:border-box;}
.bubble{position:absolute;background:var(--card);border:4px solid var(--peach);border-radius:28px;padding:28px 40px;box-sizing:border-box;transform:rotate(-2deg);}
.bubble p{font-size:32px;line-height:1.5;text-align:center;}
.chara{position:absolute;object-fit:contain;}
.foot{position:absolute;left:160px;bottom:64px;width:1600px;margin:0;font-size:24px;color:var(--sub);}
.pg{position:absolute;right:160px;bottom:64px;margin:0;font-size:24px;color:var(--sub);}
.tilt-l{transform:rotate(-1.2deg);}
.tilt-r{transform:rotate(1.2deg);}
.pop{animation:pop .6s ease both;}
.d1{animation-delay:.15s}.d2{animation-delay:.3s}.d3{animation-delay:.45s}
@keyframes pop{from{opacity:0;transform:translateY(20px)}}
.qt{width:100%;border-collapse:collapse;}
.qt th{font-family:'jf-openhuninn-2.1',sans-serif;font-weight:400;font-size:30px;color:var(--sub);text-align:left;padding:12px 16px;border-bottom:3px dashed var(--line);}
.qt td{font-size:30px;padding:16px;border-bottom:2px dashed var(--line);}
.qt tr:last-child td{border-bottom:none;}
.qt.sm th{font-size:26px;padding:8px 14px;}
.qt.sm td{font-size:26px;padding:11px 14px;}
.tag{display:inline-block;padding:2px 18px;border-radius:999px;border:2px solid;font-size:24px;white-space:nowrap;}
.t-l{background:#EEF4EA;border-color:var(--sage);color:#4E6B4C;}
.t-c{background:#FDE7E3;border-color:var(--peach);color:#A8463E;}
```

離線 HTML 要自己載入字型，放在 deck.css 最前面：

```css
@font-face{font-family:'jf-openhuninn-2.1';src:url('assets/fonts/jf-openhuninn-2.1.ttf');}
@font-face{font-family:'Iansui';src:url('assets/fonts/iansui/Iansui-Regular.ttf');}
```

#### 一頁的寫法（封面範例）

```html
<section id="cover">
<img class="bg" src="assets/chibi-handdrawn/bg/01_奶油白_16比9.jpg" alt="" data-alt="decorative">
<div class="frame"></div>
<div style="position:absolute;left:160px;top:190px;width:1040px;display:flex;flex-direction:column;gap:36px;align-items:flex-start;">
  <p class="pill">課程名稱｜期末專題</p>
  <h1 style="font-size:150px;line-height:1.15;">主標題</h1>
  <h3 style="font-size:56px;">副標題</h3>
  <p class="sub">一句話說明在做什麼</p>
  <div class="bar" style="width:1000px;"><p style="font-size:32px;">報告人 姓名（學號）｜單位</p></div>
</div>
<div class="bubble" style="left:1200px;top:150px;width:560px;"><p>角色說的一句具體的話</p></div>
<img class="chara pop" src="assets/chibi-handdrawn/characters/打招呼.png" alt="Q 版角色揮手打招呼" style="left:1260px;top:380px;width:520px;height:642px;">
<aside>講稿：開場要說的話。</aside>
</section>
```

一般內頁：左上 `left:160px;top:100px` 放 `.pill`＋`h2`；內容區約 left 160～1310；右側 1390 以後放泡泡和角色（角色寬約 340、泡泡寬約 380）。

### 4. 去 AI 味改字

照 humanizer-zh（https://github.com/op7418/humanizer-zh）的原則，每頁逐句檢查：

1. 不寫「不是 X，而是 Y」這種只為抬高語氣的假對比。
2. 刪掉只在預告下文的句子（「讓我們來看看」「以下是重點」）。
3. 標籤用短名詞，不用英文＋中文雙標題（「WHY｜為什麼要做」→「問題」）。
4. 對話泡泡寫具體情況，不寫空泛感嘆（「影片一支幾十分鐘，裡面還有學生的臉」）。
5. 不硬湊三段式，項目數照實際內容。
6. 不加原文沒有的數字或結論；推估要標「未實測」「推測」。
7. 少用破折號製造懸念，限定詞不疊加（「也許可能會」→「可能」）。

改寫範例：

| 改寫前 | 改寫後 |
|---|---|
| 嗨！這次要介紹我幫老師做的「影片自動變筆記」工作流～ | 這學期我幫楊老師實驗室做了一套整理錄影的工具 |
| 老師很在意資安，可是影片真的好多啊… | 影片一支幾十分鐘，裡面還有學生的臉 |
| 但資料不能外流 | 資料不能外流 |
| AI 可以幫老師看完所有錄影，但資料應該一直留在老師的電腦裡。 | AI 幫老師看完錄影，資料留在老師的電腦裡。 |

另外：專有名詞第一次出現寫全名，之後跟使用者確認的寫法一致；人名、單位名照使用者給的寫。

### 5. 檢查與匯出

- 每頁截圖檢查：字有沒有超出卡片、角色有沒有擋到字、圖卡有沒有被裁、頁碼連續。
- 確認所有數字都有出處，推測的有標註。
- 匯出：
  - 在 Claude 裡做的話，用 Slides 簡報格式（`deck.json` 定頁序與字型、`deck.css` 共用樣式、`slides/*.html` 一頁一檔），再用 Export 匯出 PDF 或 PPTX（PPTX 有 Current Fonts／Basic Fonts／Slides as Pictures 三種，Slides as Pictures 把每頁轉成圖片，字型不會跑掉，但字不能再改）。
  - 離線的話，每頁 HTML 用 headless Chrome 以 1920×1080 輸出 PDF。
- 成品放回專案資料夾，附一份 README 寫明每頁用的背景和角色，方便之後改版。
