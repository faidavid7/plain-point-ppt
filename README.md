# Plain Point PPT

一個給 AI agent 用的 skill：照「plain point」風格做 PowerPoint。
一頁只有一個重點。標題是一句結論。數字用圖或表。用 PowerPoint 內建空白模板。

AI 會先自動判斷 deck 屬於哪一種，再照對應的章節結構做：

| 類型 | 它回答的問題 |
|---|---|
| 進度（progress） | 這段時間多了什麼？ |
| survey／introduction | 這個領域（或這篇論文）是什麼？ |
| proposal | 我們打算做什麼？值不值得做？ |

## 內容

| 檔案 | 用途 |
|---|---|
| `SKILL.md` | 主檔：共通規則、自動分類、兩套樣式、工作流程、常見退件原因 |
| `references/type-progress.md` | 進度 deck 的章節結構 |
| `references/type-survey-intro.md` | survey 與 introduction deck 的章節結構 |
| `references/type-proposal.md` | proposal deck 的章節結構 |
| `references/portable-prompt.md` | 獨立版。不需要檔案存取，整份貼給任何 AI |
| `scripts/deck_base.py` | 樣式 A 的 python-pptx 起手式 |

## 下載

按綠色 `Code` → `Download ZIP`，或：

```
git clone https://github.com/faidavid7/plain-point-ppt.git
```

## 解壓縮

把 `.zip` 解壓縮，會得到一個 `plain-point-ppt/` 資料夾。

## 選擇資料夾

把整個資料夾放到你的 agent 讀 skill 的位置：

- Claude Code：`~/.claude/skills/plain-point-ppt/`
- Codex：`~/.agents/skills/plain-point-ppt/`
- 其他 AI（ChatGPT、Gemini 等）：不用安裝。打開 `references/portable-prompt.md`，整份貼進對話。

## 用法

對 agent 說「做一份進度 PPT」「做一份 proposal PPT」「幫我把這幾篇 paper 做成 survey PPT」。
agent 會在回報第一行寫出它判斷的類型。判斷錯了就直接糾正它。

`scripts/deck_base.py` 的最小範例：

```python
from deck_base import *

cover("把 accuracy 推到 70% 的進度", "組別｜2026-01-15｜62% → 71%")
outline(["方向：在現有資料上把 accuracy 推到 70%", ("這次：62% → 71%", 1), "1. 目標", "2. 結果", "3. 下一步"],
        "上次講 proposal；這次只講新的結果。")
nums("accuracy 從 62% 升到 71%：超過目標", [("62%", "上次"), ("71%", "這次")], "增益主要來自新特徵", "先講結論。")
finish("progress_20260115.pptx")   # 存 .pptx、轉 .pdf、寫 .built.md5
```

需求：Windows、PowerPoint（轉 PDF 用）、Python 3.10+、`pip install python-pptx pillow`。
字型：標楷體（DFKai-SB）與 Times New Roman。

## 授權

Licensed under the MIT + NO CLAUDE License (MITNC-1.0)。詳見 [LICENSE](LICENSE)。
