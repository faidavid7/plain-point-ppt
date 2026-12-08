---
name: plain-point-ppt
description: "做 plain point 風格的 PPT：一頁一個重點、標題是結論句、數字用圖表、PowerPoint 內建空白模板。自動判斷三種類型（進度 progress／paper survey 與領域或論文 introduction／proposal），各有章節結構與樣式（標楷體 + Times New Roman、大綱頁、講稿）；用 python-pptx 或 PowerPoint COM 建檔，交付前逐頁檢查渲染圖。觸發：「進度報告」「週報」「做 PPT / 投影片 / 簡報」「proposal PPT」「survey PPT」「論文介紹」, progress / survey / proposal deck."
---

# Plain Point PPT

本檔說明 plain point 風格的 deck 長什麼樣、怎麼做、怎麼驗收。
deck 分三種：進度、survey／introduction、proposal。第 1 節教你自動判斷。
沒有檔案存取權的 AI 用 `references/portable-prompt.md`，整份貼給它。

## 0. 先記住的 12 條

1. **一頁只有一個重點。** 標題就是那個重點，寫成一句完整的結論。例：「accuracy 從 62% 升到 71%：超過目標」。不寫「實驗結果」這種名詞標題。
2. 「一頁一個重點」不等於「一章一頁」。一章有三個重點就做三頁。
3. **投影片裡要有一頁「大綱」。** 順序是 high level 到 low level。
4. **數字一律用圖或表。** 不能只用文字。頁面文字極少，解釋放講稿。
5. 字型固定：中文標楷體，英文、數字、數學 Times New Roman。每個 run 都寫 latin + ea + cs。
6. 用 PowerPoint 內建空白模板。不套外部模板。不用卡片、陰影、漸層。
7. 「plain PPT」的意思是真的 .pptx 檔。不是黑白極簡重設計。不做 web slides。
8. 不重複上次報告。延續的內容全部加起來最多 1 頁。trivial 的不放。
9. **同一份 deck 改同一個檔名。** 不出 `_v2`、`_v3`。使用者手改過就在他的版本上改。
10. 交付 .pptx 加 .pdf。交付前逐頁看過渲染圖。
11. 「需要使用者決定的事」不放進 deck。在對話裡跟他說。
12. 風格不確定時，照使用者上一份同類 deck。不自己換風格。

## 1. 先判斷這份 deck 是哪一種

deck 有三種。動手前先分類，再讀對應的 type 檔。
在回報的第一行寫出分類與理由，例：「分類：進度 deck，因為要講上次報告之後新增的實驗」。
使用者不需要告訴你類型。你自己判斷。

**判斷方法：問「這份 deck 回答哪一個問題？」**

| 類型 | 它回答的問題 | 內容來源 | 讀這個檔 |
|---|---|---|---|
| **P 進度** | 這段時間多了什麼？ | 自己的實驗、log、結果檔 | `references/type-progress.md` |
| **S survey／introduction** | 這個領域（或這篇論文）是什麼？ | 別人的論文，或一篇已完成的論文 | `references/type-survey-intro.md` |
| **R proposal** | 我們打算做什麼？值不值得做？ | 問題、方法設計、初步或預期結果 | `references/type-proposal.md` |

**訊號（依強度排列）**

1.使用者直接說了類型：「進度」「週報」「progress」→ P。「survey」「趨勢」「介紹」「introduction」「讓我理解這篇」→ S。「proposal」「提案」「計畫書」→ R。
2. 檔名或資料夾：`progress_*`、`weekly_*` → P。`*_survey_*`、`*_trends_*`、`*_intro` → S。`*_proposal*` → R。
3. 他指定的範本 deck 屬於哪一種，新 deck 就是那一種。
4. 輸入材料：
   - 結果檔、log、commit、「從 X 日開始做的事」→ P。
   - 一批 paper PDF、arXiv 連結、引用圖譜、Overleaf 專案 → S。
   - 資料集說明、課程或計畫的繳交要求、「expected results」→ R。
5. 有沒有「上一次報告」：有，而且要接著講 → P。

**容易混淆的情況**

| 情況 | 分類 | 理由 |
|---|---|---|
| 介紹自己已經做完的論文（有完整實驗結果） | S（introduction） | 目的是讓人看懂，不是爭取同意 |
| 同一個題目，結果還沒做完，要說服別人值得做 | R | 重點是預期與計畫 |
| 進度報告裡順便提到一篇新讀的 paper | P | 那篇 paper 只佔 1 頁 |
| 讀 6 篇 paper，每篇做一份 deck | S（單篇 paper） | 用 type-survey-intro 的「單篇」結構 |
| 「把這兩天的進度做成 proposal 給評審看」 | R | 對象與目的是提案；進度當作 preliminary results |
| 對外的成果展示（很多影片） | P | 內容是自己的成果；用樣式 A 的影片規則 |
| 教學 deck | 不屬於三種 | 見第 5 節最後一項 |

兩種類型一樣可能時，選訊號 1–5 中編號最小的那個訊號指向的類型。
直接做，並在回報第一行寫出分類。使用者會在那裡糾正。

**類型決定樣式**

| 類型 | 樣式 | 引擎 |
|---|---|---|
| P 進度 | **A：plain 版** | python-pptx（`scripts/deck_base.py`） |
| S survey（一個領域） | **A 加紅色標註**（見 type 檔） | python-pptx |
| S introduction（一篇論文） | **B：accent 版** | PowerPoint COM |
| R proposal | **B：accent 版** | PowerPoint COM |

例外：
- 他指定某份舊 deck 當範本 → 照那份。
- 參考檔是 beamer，或他說「用 latex」→ xelatex + xeCJK。
- 給一堆來源，要 AI 摘要成敘事或 podcast → 不用本 skill。

## 2. 兩套樣式共用的規格

- 頁面 16:9，13.333 × 7.5 in。
- 字型：Latin 與 cs 寫 `Times New Roman`。ea 寫 `標楷體`（python-pptx 寫 `DFKai-SB`）。講稿也要設。
- 標題靠左，封面例外。
- 中文敘述，技術名詞留英文（`AUROC`、`ablation`、`seed`）。
- 表格：無填色、細線。python-pptx 預設的藍色條紋表是錯的。
- matplotlib 圖：`font.family = ["Times New Roman", "DFKai-SB"]`，先 `addfont("C:/Windows/Fonts/kaiu.ttf")`。拿掉上框與右框。長條上直接標數值。目標值畫紅色虛線。只給要強調的那一根上色。
- 每頁都有中文講稿（speaker notes）。講稿寫口語的完整句子：這張圖怎麼讀、每個數字是多少、結論是什麼。
- 檔名：`<主題>_<YYYYMMDD>.pptx`。放專案的 `decks/` 或 `reports/`。不放桌面。
- builder script 放 `decks/src/`。圖放 `decks/fig/`。

## 3. 樣式 A：plain 版

起手式：`scripts/deck_base.py`。

- 顏色只有兩個：黑 `000000`、灰 `555555`。圖表內可用一個強調色。
- 邊界 0.70 in。標題用預設 Title placeholder，30 pt，靠左。
- 封面：置中。主標是這次的結論或問題。副標是「組別｜日期｜一句最重要的數字」。
- 大綱頁：第一條寫「方向」，子項寫「這次」的結果數字，之後列 1–6 節。字級 24 pt，子項 20 pt。
- 內文頁只有四種，一頁選一種：
  - `nums`：2–3 個大數字（60 pt 粗體；3 個以上用 48 pt），下面 22 pt 灰色標籤。
  - `flow`：3–5 個方框加箭頭。框線黑 1.5 pt、無填色。框內第一行 24 pt 粗體，第二行 17 pt 灰色。
  - `picture`：一張圖佔滿內容區。
  - `tbl`：一張簡單的表，20 pt。不放多列的參數表。
- 每頁底部一行 22 pt 灰色置中字，寫「為什麼」。只寫一行。
- 內文字級不小於 24 pt（表格與框內第二行除外）。
- 講稿每頁結尾固定加：`【停一下】先問有沒有問題再往下。`
- 最後一頁是「下一步」，用 `flow` 編號 1–4。
- 影片 deck 的規則：
  - 影片真的嵌入。先轉檔，再加一條靜音 AAC 音軌（PowerPoint 不播只有 video 的 MP4）。加 faststart、JPEG poster、autoplay。
  - 影片用原速。不要加速。
  - 影片要多、要夠長、要多樣。成功與失敗都放。一頁 2 支：一支成功、一支失敗。
  - 影片分批時，在頁面上標批次。
  - 整份 deck 小於 30 MiB。
  - 順序：結論 → 很多影片 → 分析與限制。

## 4. 樣式 B：accent 版

- 引擎：`win32com.client` 開 PowerPoint，`Presentations.Add()`，版面用內建 Title Only（layout 11）或 Blank（layout 12）。
- 顏色四個：墨黑 `222222`、暗紅 `A93226`、灰 `7F7F7F`、淺灰 `BFBFBF`。暗紅是唯一的強調色。
- 每頁固定元件（單位 in）：
  - 左上 section 名：(0.4, 0.12)，12 pt 灰。例：`2 Proposed method`。
  - 標題：(0.4, 0.4)，寬 12.5，26–28 pt 粗體墨黑，靠左。用 PowerPoint 的標題 placeholder。
  - 右上分頁標籤：一排小方框，12 pt。目前那一格暗紅底白字粗體，其餘淺灰框灰字。標籤是資料類別或 pipeline 的 block。
  - 左下頁尾註記：(0.4, 7.1)，11 pt 灰。寫資料來源、樣本數、圖例。
  - 右下頁碼：(12.4, 7.1)，11 pt 灰。封面不放。
- 封面：左邊放一張真實影像，佔滿高度。右邊放標題（粗體）、類型與 venue、一行灰色說明、日期。
- 大綱頁：`Outline`，列出所有 section，中英並列。**每個 section 開始前再放一次**。目前的 section 粗黑，其餘淡灰。
- 內容頁版型：
  - 圖加大數字：圖佔 6–7 成寬。右邊一個小標、一個 54–60 pt 的暗紅大數字、幾行 12–14 pt 說明。
  - 紅色左欄列表：左欄暗紅粗體標籤（「為什麼」「怎麼做」「為什麼做」「測什麼」），右欄黑字。
  - 方法 block 頁：左邊「為什麼／怎麼做」，右邊放 pipeline 縮圖，用紅框標出目前的 block。底下放灰底例子框。
  - 前後對照頁：左「原本」右「經過方法之後」，中間一條細線加箭頭。
  - 問題頁：問題寫在標題。右邊放來源頁的縮圖，標「← 第 N 頁 圈起來的地方」，再放紅色大數字。
- 動畫只用 PowerPoint 原生動畫（Fade、Wipe）。每頁最多 3 個。
  - 資料頁：講完後用紅圈圈出待會要討論的點。
  - 比例或關鍵數字：按一下才出現。
  - 第二個相關重點：用動畫帶出，不同時顯示。
- 圖：用真實照片或公開授權圖。授權寫在講稿。不放自己畫的醜示意圖。不要有 AI 感。
- 不確定的元件用虛線框。預期值用紅色斜線長條，現況用實心長條。
- 每個影像頁標清楚用的是哪一種資料。標籤要和實際一致。
- 專有名詞第一次出現時解釋（例：`AUROC`）。
- 比例與正例數旁邊放樣本數。

## 5. 章節結構

章節結構依類型而定。讀第 1 節選出的 type 檔：

- P 進度 → `references/type-progress.md`
- S survey／introduction → `references/type-survey-intro.md`
- R proposal → `references/type-proposal.md`

三種共用的原則：high level 到 low level。先結論與總數字，再拆解，最後細節。

**教學 deck（不屬於三種）**
- 照課程既有的模板 deck。
- 講解版：每頁有講稿與頁碼。
- 學生版：刪掉講稿再轉 PDF。

## 6. 工作流程

1. **分類。** 照第 1 節判斷類型，讀對應的 type 檔。
2. **讀風格來源。** 打開使用者上一份同類 deck 的 PDF。不要請他重講風格。
3. **判斷是新 deck 還是改舊 deck。**
   - 新一期報告：新檔名，日期用報告日。
   - 同一份 deck 再改：同檔名。
4. **檢查使用者有沒有手改。** 比對現檔的 md5 與 `<deck>.pptx.built.md5`。
   - 不同：他改過。用 python-pptx 或 COM 在他的檔上就地編輯。不要從 builder 重生。
   - 相同：改 builder，重建，覆寫。
   - 兩種情況都先複製一份 `.bak-<YYYYMMDD>`。
   - 檔案被 PowerPoint 鎖住時，不要關他的 PowerPoint。告訴他，等他說「我關掉了」。
5. **先寫大綱檔** `<deck>_outline.md`：
   - 這次的 high-level 方向，1–3 行。
   - 這次的 improve。
   - 每頁一行：標題（結論句），標 NEW 或 CONTINUED。
   - 和上一份 deck 的標題逐條比。重複的刪掉，或合併成 1 頁延續。
   - 刪掉 trivial 的頁（例行檢查、小參數調整、重算的數字）。
6. **新風格或大改時，先給計畫。** 給頁面清單與 1–2 頁示意圖，等他確認。小改直接做。
7. **畫圖。** 每個數字都要有圖或表。數字從結果檔讀（json、log），不手打。
8. **建 deck。** 存 .pptx，轉 .pdf（PowerPoint COM `SaveAs(path, 32)`），寫 `.built.md5`。
9. **逐頁驗收。** 把 PDF 每頁轉成圖，一頁一頁看。檢查：
   - 這頁只有一個重點嗎？標題是結論句嗎？
   - 3 秒內看得懂在講什麼嗎？
   - 數字有圖或表嗎？有沒有整段文字？
   - 中文是標楷體嗎？英文是 Times New Roman 嗎？有沒有豆腐字？
   - 文字有沒有溢出、被截斷、蓋到圖？
   - 標籤和實際內容一致嗎？
   - 有大綱頁嗎？有頁碼嗎（樣式 B）？有講稿嗎？
   - 和上一份 deck 重複的頁超過 1 頁嗎？
   有問題就改 builder，重建，再看。最多 3 輪。3 輪還不過就把問題頁列給他。
10. **回報。** 第一行寫分類與理由。再寫檔案路徑、用了哪個樣式、頁數、和上次相比新增了什麼、需要使用者決定的事。

## 7. 最常被退件的原因

| 問題 | 改法 |
|---|---|
| 一頁塞了兩個以上的重點 | 拆頁 |
| 把整章壓成一頁 | 一個重點一頁 |
| 文字多、解讀多、圖表少 | 改成圖或表，解釋搬到講稿 |
| 只寫了大綱檔，deck 裡沒有大綱頁 | 加「大綱」頁 |
| 大綱太空泛 | 大綱寫出這次的具體結果 |
| 產生 `_v2`、`_v3` 新版本檔 | 同檔名加 `.bak` |
| 自己畫的示意圖粗糙 | 換真實照片或別人的圖 |
| 圖上的標籤和實際資料不一致 | 逐頁核對標籤 |
| 名詞沒解釋，聽眾看不懂 | 第一次出現就解釋，加樣本數 |
| proposal 用了樣式 A | 看第 1 節「類型決定樣式」 |
| 方法型 proposal 套了 dataset 型結構 | 看 `type-proposal.md` 的兩種子型 |
| 沒被要求就換了風格 | 不要自己換風格 |
| 影片少、短、被加速 | 多、長、原速、多樣 |
| 檔案放在專案資料夾以外 | 放專案 `decks/` |
| Method 章節放了數值結果 | 數值放 Experiments |

## 8. 硬限制

- 含敏感資料的專案：deck 只放彙總數字，不放個別樣本。資料不上傳到外部服務。
- 不覆蓋使用者手改的內容。改前留 `.bak-<日期>`。
- 不關使用者的 PowerPoint。
- 數字不推測。沒有的數字寫「未測」。

## 9. 不用本 skill 的情況

- 來源摘要型 deck 或 podcast。
- 海報。
- 只檢查既有檔案的渲染。
- 加註課程講義。
- 只替既有 deck 寫講稿。
