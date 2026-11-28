"""產生「從古柯植物到Mosapride citrate.docx」。

用法：python src/make_doc.py            → 輸出到專案資料夾
      python src/make_doc.py 其他路徑.docx → 輸出到指定位置

所有內容都寫在這支程式裡。要修改文字，直接改下面的 h() / body() / table() 內容。
"""
import os
import sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "..", "從古柯植物到Mosapride citrate.docx")
FONT = "標楷體"
LATIN = "Times New Roman"
BLUE = (0x1F, 0x4E, 0x79)

doc = Document()
sec = doc.sections[0]
sec.page_height, sec.page_width = Cm(29.7), Cm(21.0)
sec.top_margin = sec.bottom_margin = Cm(2.0)
sec.left_margin = sec.right_margin = Cm(2.2)

st = doc.styles["Normal"]
st.font.name = LATIN
st.font.size = Pt(12)
st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
st.paragraph_format.space_after = Pt(0)
st.paragraph_format.line_spacing = 1.35


# ---------------- 排版工具 ----------------
def run(p, text, size=None, bold=False, color=None, italic=False):
    r = p.add_run(text)
    r.font.name = LATIN
    r._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    if size:
        r.font.size = Pt(size)
    r.bold = bold
    r.italic = italic
    if color:
        r.font.color.rgb = RGBColor(*color)
    return r


def rich(p, text, size=None):
    """支援 **粗體** 標記的文字。"""
    parts = text.split("**")
    for i, part in enumerate(parts):
        if part:
            run(p, part, size, bold=(i % 2 == 1))


def para(text="", size=None, bold=False, align=None, indent=False, before=0, after=0):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    if indent:
        p.paragraph_format.first_line_indent = Pt(24)
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    if text:
        if bold:
            run(p, text, size, bold)
        else:
            rich(p, text, size)
    return p


def shade(cell, hexcolor):
    tcPr = cell._element.get_or_add_tcPr()
    s = OxmlElement("w:shd")
    s.set(qn("w:val"), "clear")
    s.set(qn("w:color"), "auto")
    s.set(qn("w:fill"), hexcolor)
    tcPr.append(s)


def cell_text(cell, text, bold=False, size=11, align=None):
    cell.text = ""
    for i, line in enumerate(text.split("\n")):
        p = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
        p.paragraph_format.line_spacing = 1.15
        if align is not None:
            p.alignment = align
        if bold:
            run(p, line, size, True)
        else:
            rich(p, line, size)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def table(rows, widths_cm):
    widths = [Cm(w) for w in widths_cm]
    t = doc.add_table(rows=len(rows), cols=len(widths))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    for i, r in enumerate(rows):
        for j, v in enumerate(r):
            c = t.cell(i, j)
            c.width = widths[j]
            cell_text(c, v, bold=(i == 0), align=WD_ALIGN_PARAGRAPH.CENTER if i == 0 else None)
            if i == 0:
                shade(c, "DCE6F1")
    para(after=4)
    return t


def h(text):
    """章標題：■ 加藍色底線。"""
    p = para(before=12, after=4)
    run(p, "■ " + text, 14, True, BLUE)
    pPr = p._p.get_or_add_pPr()
    bdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    b.set(qn("w:val"), "single"); b.set(qn("w:sz"), "6"); b.set(qn("w:space"), "1"); b.set(qn("w:color"), "1F4E79")
    bdr.append(b); pPr.append(bdr)


def h2(text):
    """小節標題：【】。"""
    p = para(before=8, after=2)
    run(p, f"【{text}】", 12.5, True, BLUE)


def body(text):
    para(text, indent=True, after=4)


def bullets(items):
    for it in items:
        p = para(after=2)
        p.paragraph_format.left_indent = Pt(18)
        p.paragraph_format.first_line_indent = Pt(-12)
        rich(p, "・" + it)
    para(after=2)


def numbered(items):
    for n, it in enumerate(items, 1):
        p = para(after=2)
        p.paragraph_format.left_indent = Pt(24)
        p.paragraph_format.first_line_indent = Pt(-18)
        rich(p, f"{n}. " + it)
    para(after=2)


def checklist(items):
    for it in items:
        p = para(after=2)
        p.paragraph_format.left_indent = Pt(18)
        p.paragraph_format.first_line_indent = Pt(-14)
        rich(p, "☐ " + it)
    para(after=2)


# ================= 封面標題 =================
para("從古柯植物到 Mosapride citrate", 20, True, WD_ALIGN_PARAGRAPH.CENTER, after=2)
para("一條藥物化學演化史", 14, False, WD_ALIGN_PARAGRAPH.CENTER, after=2)
para("整理日期：2026 年 11 月 28 日", 10.5, False, WD_ALIGN_PARAGRAPH.CENTER, after=8)

# ================= 摘要 =================
h("摘要")
body("Mosapride citrate（1998 年在日本上市的胃腸促動劑）的化學源頭，可以一路追溯到安地斯山脈的古柯葉。這條路線有四個轉折點：古柯鹼被分離並用於局部麻醉、為了取代古柯鹼而合成 procaine、把 procaine 改成醯胺得到 procainamide 和 metoclopramide，最後為了心臟安全而發展出選擇性 5-HT₄ 促效劑。")
body("每一步都是在解決上一代藥物的缺點：古柯鹼會成癮，procaine 作用短又易過敏，metoclopramide 有錐體外症狀，cisapride 會造成心律不整。")

p = para(align=WD_ALIGN_PARAGRAPH.CENTER, before=6, after=2)
p.add_run().add_picture(os.path.join(HERE, "lineage.png"), width=Cm(15.5))
para("圖：從古柯葉到 mosapride 的演化脈絡", 10, False, WD_ALIGN_PARAGRAPH.CENTER, after=4)

body("本文內容根據已知的資料整理，沒有逐條上網查證；標示「約」的年份在不同文獻中有一、兩年的差異。")

# ================= 第一章 =================
h("一、古柯植物：安地斯山脈的古老作物")
body("人類咀嚼古柯葉至少有約 8,000 年的歷史，比古柯鹼被分離出來早了數千年。")
bullets([
    "**植物**：古柯樹（Erythroxylum coca 等），原產於今天的秘魯、玻利維亞、哥倫比亞一帶。1786 年由法國博物學家 Lamarck 命名。",
    "**考古證據**：秘魯北部的遺址出土了約 8,000 年前被咀嚼過的古柯葉和石灰；智利、秘魯的古代木乃伊頭髮中也驗出古柯鹼代謝物。",
    "**傳統用法**：古柯葉和石灰或植物灰（llipta）一起含在口中，鹼性物質幫助生物鹼釋出。用來減輕疲勞、飢餓、寒冷，幫助適應高山缺氧。",
    "**印加帝國**：古柯是神聖植物，用於祭祀和占卜，早期多限於貴族和祭司使用。",
    "**西班牙殖民（16 世紀）**：教會起初想禁止，後來殖民者改為課稅，並供應給波托西（Potosí）銀礦的礦工。",
    "**傳入歐洲**：西班牙醫師 Nicolás Monardes 在 16 世紀後期介紹古柯，但葉子經過長途海運後容易變質，之後近三百年在歐洲都沒有流行。",
])

# ================= 第二章 =================
h("二、古柯鹼的分離與醫學應用（1855–1914）")
body("約 1860 年 Albert Niemann 分離出純古柯鹼，1884 年 Carl Koller 用它做眼科麻醉，開啟了現代局部麻醉。")
table([
    ["年代", "人物", "事件"],
    ["1855", "Friedrich Gaedcke", "從古柯葉萃取出不純的生物鹼 erythroxyline"],
    ["約 1860", "Albert Niemann", "在 Wöhler 實驗室分離出純古柯鹼，描述舌頭麻木"],
    ["1862", "Merck 公司", "開始小量生產古柯鹼"],
    ["1863", "Angelo Mariani", "推出含古柯的 Vin Mariani 葡萄酒"],
    ["1884", "佛洛伊德", "發表《論古柯》，推崇它治療憂鬱和嗎啡成癮"],
    ["1884", "Carl Koller", "用古柯鹼做眼科局部麻醉成功"],
    ["1886", "John Pemberton", "發明可口可樂，初期配方含古柯萃取物"],
    ["1887 前後", "Wilhelm Filehne", "發現麻醉作用與分子中的苯甲酸酯部分有關"],
    ["1898", "Richard Willstätter", "解出古柯鹼的化學結構"],
    ["1914", "美國國會", "通過 Harrison 麻醉品法，開始管制古柯鹼"],
], [2.6, 4.4, 9.6])
body("古柯鹼的三個問題，推動了下一章的合成替代品研究：")
bullets([
    "**成癮**：外科醫師 William Halsted 用它做神經阻斷麻醉，自己嚴重成癮。",
    "**毒性**：可能引起中樞興奮、心律不整，甚至死亡。",
    "**不穩定又昂貴**：溶液加熱滅菌時會分解。",
])
body("Niemann 在 1861 年就去世了，沒能看到古柯鹼後來在醫學上的影響。")

# ================= 第三章 =================
h("三、合成局麻藥與 Procaine 的誕生（1890–1905）")
body("1905 年 Alfred Einhorn 合成的 procaine（Novocain®）是第一個可注射、低毒、不成癮的合成局麻藥。")
body("關鍵的想法是：不必重現古柯鹼複雜的環狀結構，只要保留「芳香酸酯加上胺基」的組合。")
table([
    ["年代", "藥物", "開發者", "問題或突破"],
    ["1890（1902 上市）", "Benzocaine（Anästhesin）", "Eduard Ritsert", "幾乎不溶於水，只能外用"],
    ["1903", "Amylocaine（Stovaine）", "Ernest Fourneau（法國）", "第一個實用的合成局麻藥，但有組織刺激性"],
    ["1905", "**Procaine**（Novocain）", "Alfred Einhorn，赫斯特公司上市", "水溶、可注射、低毒"],
], [3.2, 4.4, 4.4, 4.6])
body("Einhorn 的設計是把 **對胺基苯甲酸（PABA）** 和 **二乙胺基乙醇** 結合成酯：")
bullets([
    "芳香環的部分保留麻醉活性，和 benzocaine 相同。",
    "三級胺可以做成水溶性鹽類，因此能夠注射。",
    "名稱來自拉丁文 novus（新的）加上 cocaine。",
])
body("外科醫師 **Heinrich Braun** 在 1905 年發表臨床經驗。他在 1903 年就提出在局麻藥中加入腎上腺素，以延長作用時間。")
body("Procaine 的缺點是作用時間短，代謝後產生的 PABA 容易引起過敏。1943 年 Nils Löfgren 與 Bengt Lundqvist 合成的醯胺類局麻藥 **lidocaine**，在 1948 年上市後逐漸取代了它。")

# ================= 第四章 =================
h("四、Procainamide 與 Metoclopramide：苯甲醯胺類的起點（1950–1960 年代）")
body("把 procaine 的酯鍵換成醯胺鍵，得到的苯甲醯胺骨架後來發展出了一整個藥物家族。")
bullets([
    "**Procainamide（1950 年代）**：醯胺鍵比酯鍵穩定，不易在體內水解。主要用於**抗心律不整**。研究人員發現它和相關衍生物有止吐、影響中樞的作用。",
    "**Metoclopramide（約 1964 年）**：法國 Laboratoires Delagrange 的 Justin-Besançon 與 Laville 等人修飾 procainamide，在苯環上加入甲氧基和氯，以 Primperan 上市。",
])
p = para(after=2); p.paragraph_format.left_indent = Pt(36); p.paragraph_format.first_line_indent = Pt(-12)
rich(p, "－ 作用：**D₂ 拮抗**（止吐、促進上消化道蠕動），後來發現也有 5-HT₄ 促效和 5-HT₃ 拮抗作用。")
p = para(after=4); p.paragraph_format.left_indent = Pt(36); p.paragraph_format.first_line_indent = Pt(-12)
rich(p, "－ 問題：會通過血腦障壁，可能造成**錐體外症狀**（例如遲發性運動障礙）和泌乳素升高，FDA 後來加上黑框警語。")
body("藥物化學上，metoclopramide 屬於**鄰位甲氧基苯甲醯胺**（orthopramides），這是後來整個家族共同的核心結構。")

# ================= 第五章 =================
h("五、苯甲醯胺類的兩條分支（1960–2000 年代）")
body("Metoclopramide 之後，這個骨架分成兩條線：中樞方向發展成抗精神病藥，腸胃方向則逐步去掉 D₂ 作用，走向 5-HT₄ 促效劑。")
h2("分支一：抗精神病藥")
table([
    ["藥物", "年代", "特點"],
    ["Sulpiride（舒必利）", "1960 年代後期", "第一個抗精神病苯甲醯胺；低劑量用於憂鬱、腸胃症狀"],
    ["Tiapride、Sultopride", "1970 年代", "用於運動障礙、躁動、精神病"],
    ["Raclopride", "1980 年代", "沒有成為藥物，但是 PET 造影常用的 D₂ 放射配體"],
    ["Amisulpride（Solian）", "1980–1990 年代", "選擇性 D₂/D₃ 拮抗，屬非典型抗精神病藥"],
    ["Remoxipride（Astra）", "約 1990", "因再生不良性貧血在 1993 年撤市"],
], [4.6, 3.2, 8.8])
h2("分支二：胃腸促動劑")
numbered([
    "**第一代：D₂ 拮抗為主**。Metoclopramide、clebopride、bromopride，都有中樞副作用。",
    "**轉折：發現 5-HT₄ 受體（1980 年代後期）**。研究證實促蠕動作用主要來自活化腸肌神經叢的 5-HT₄ 受體，讓乙醯膽鹼釋放增加，而不是靠 D₂ 拮抗。",
    "**Cisapride（Janssen，1980 年代）**。幾乎沒有 D₂ 作用，促動效果強，1990 年代廣泛使用（美國商品名 Propulsid）。",
    "**Cisapride 撤市（2000 年）**。它會阻斷心臟 hERG 鉀通道，造成 QT 延長和致命性心律不整，在美國等地撤市或嚴格限制。",
    "**心臟安全的新一代**。Itopride（北陸製藥，日本 1995 年，D₂ 拮抗加乙醯膽鹼酯酶抑制）、**mosapride**（日本 1998 年）、prucalopride（benzofuran carboxamide，歐盟 2009 年、美國 2018 年上市）。",
])
body("苯甲醯胺骨架也出現在其他領域，例如抗憂鬱藥 moclobemide（約 1990 年）和 HDAC 抑制劑 chidamide（西達本胺，2014 年在中國上市）。")

# ================= 第六章 =================
h("六、Mosapride citrate 的開發（1980 年代後期至今）")
body("Mosapride 是日本大日本製藥開發的選擇性 5-HT₄ 促效劑，1998 年以 Gasmotin® 在日本上市。它在 cisapride 撤市後留在市場上，主要是因為心臟安全性較好。")
table([
    ["項目", "內容"],
    ["開發代號", "AS-4370"],
    ["原開發公司", "大日本製藥（2005 年合併為大日本住友製藥，現稱住友製藥）"],
    ["文獻", "Kato S. 等人約 1990–1991 年發表於 Journal of Medicinal Chemistry"],
    ["日本上市", "1998 年，用於慢性胃炎相關的消化道症狀"],
    ["新增適應症", "鋇劑灌腸 X 光檢查前腸道清潔的輔助用藥（2000 年代後期）"],
    ["市場", "日本、中國、韓國、台灣、東南亞、印度等；**美國 FDA 與歐盟 EMA 均未核准**"],
], [3.6, 13.0])
h2("設計重點")
bullets([
    "**沒有 D₂ 拮抗作用**：避開 metoclopramide 的錐體外症狀和泌乳素升高。",
    "**對 hERG 親和力低**：臨床劑量下較少引起 QT 延長，避開 cisapride 的心臟風險。",
    "**主要作用在上消化道**：刺激腸肌神經叢的 5-HT₄ 受體，促進乙醯膽鹼釋放，加快胃排空。",
    "**活性代謝物 M1**：有 5-HT₃ 拮抗作用，可能和止吐效果有關。",
])
body("後續研究探討過功能性消化不良、胃食道逆流輔助治療、糖尿病胃輕癱、便秘等用途，各國核准的適應症不同。")

# ================= 結語 =================
h("結語")
body("這段約 140 年的藥物化學史（1860–1998），主軸是從「多重作用、副作用多」走向「受體選擇性高」。")
table([
    ["世代", "藥物", "要解決的問題"],
    ["天然物", "古柯鹼", "—"],
    ["合成局麻藥", "Procaine", "古柯鹼的成癮與毒性"],
    ["醯胺化", "Procainamide → Metoclopramide", "酯鍵不穩定；發現止吐促動作用"],
    ["5-HT₄ 促效劑", "Cisapride", "metoclopramide 的 D₂ 中樞副作用"],
    ["選擇性 5-HT₄ 促效劑", "Mosapride", "cisapride 的 hERG 心臟毒性"],
], [4.2, 5.6, 6.8])
h2("待查證事項")
checklist([
    "Niemann 分離古柯鹼、Einhorn procaine 專利的確切年份",
])
h2("參考文獻方向")
bullets([
    "Kato S, et al. J Med Chem（約 1990–1991）：mosapride（AS-4370）的合成與構效關係",
    "住友製藥 Gasmotin 仿單與藥品資訊（IF）",
    "日本 PMDA 藥品審查資料",
])

doc.save(OUT)
print("saved", OUT)
