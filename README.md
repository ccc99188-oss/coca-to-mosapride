# 從古柯葉到 Mosapride

一份藥物化學演化史的整理：從安地斯山脈的古柯葉，一路追到 1998 年在日本上市的腸胃促動劑 mosapride citrate。

**網頁版 → [https://ccc99188-oss.github.io/coca-to-mosapride/](https://ccc99188-oss.github.io/coca-to-mosapride/)**

## 這條線在講什麼

| 世代 | 年代 | 解決了什麼 | 留下的問題 |
|---|---|---|---|
| Cocaine | 約 1860 | 第一個能做局部麻醉的物質 | 成癮、毒性 |
| Procaine | 1905 | 可注射、低毒、不成癮 | 作用時間短、易過敏 |
| Procainamide | 1950 年代 | 酯鍵換成醯胺鍵，穩定得多 | 轉向心臟用藥 |
| Metoclopramide | 約 1964 | 止吐、促進胃排空 | 錐體外症狀 |
| Cisapride | 1980 年代 | 去掉 D₂，沒有中樞副作用 | 阻斷 hERG，2000 年撤市 |
| Mosapride | 1998 | 保留 5-HT₄，大幅降低 hERG 親和力 | 作用偏上消化道；歐美未核准 |

## 內容

網頁分成四段：

1. **故事年表** — 從八千年前的古柯葉咀嚼，到 2000 年 cisapride 撤市
2. **結構的演化** — 依年代等比排列的時間軸，加上六個世代的結構示意圖。橘色標出每一代相對上一代改掉的地方
3. **Metoclopramide 之後的兩條分支** — 含 D₂ 與 5-HT₄ 的解剖定位圖與腸壁組織切面
4. **Mosapride citrate** — 規格、三個設計重點、適應症與市場

所有插圖都是手寫的 inline SVG，沒有用繪圖函式庫。

## 檔案

```
docs/index.html                      網頁（GitHub Pages 由這裡發布）
src/make_doc.py                      產生 Word 檔的程式，內容全部寫在這支程式裡
src/lineage.png                      Word 檔摘要用的演化脈絡圖
重新產生.ps1                          執行 make_doc.py，重新產生 Word 檔
從古柯植物到Mosapride citrate.docx     Word 版成品
```

重新產生 Word 檔：

```powershell
pip install python-docx
python src\make_doc.py
```

## 關於內容的可靠性

內容是依已知資料整理，**沒有逐條查證原始文獻**。標「約」的年份在不同文獻中有一、兩年的差異。

結構示意圖只畫出各世代之間**有改變的部分**，並非完整結構式，也不包含任何合成資訊。

仍待查證：Niemann 分離古柯鹼、Einhorn procaine 專利的確切年份。
