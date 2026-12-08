"""Plain Point PPT deck base（樣式 A：plain）。需要 Windows + PowerPoint（轉 PDF 用）、python-pptx、Pillow。python-pptx + PowerPoint 預設模板。
用法：from deck_base import *  →  cover/outline/nums/flow/picture/tbl  →  finish("out.pptx")
finish() 會：寫講稿、表格改 plain grid、每個 run 寫 latin+ea+cs 字型、存檔、轉 PDF（PowerPoint COM）、寫 .built.md5。
"""
import hashlib, pathlib, subprocess
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

LATIN, EA = "Times New Roman", "DFKai-SB"          # DFKai-SB = 標楷體
BLACK, GREY = RGBColor(0, 0, 0), RGBColor(0x55, 0x55, 0x55)
PLAIN_TABLE = "{5940675A-B579-460E-94D1-54222C63F5DA}"   # 無填色、黑格線
STOP = "\n\n【停一下】先問有沒有問題再往下。"
prs = Presentation()                                 # PowerPoint 預設模板，不套外部模板
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
L_TITLE, L_CONTENT, L_TITLE_ONLY = prs.slide_layouts[0], prs.slide_layouts[1], prs.slide_layouts[5]
M = Inches(0.7)
W = prs.slide_width - 2 * M
_NOTES = []


def _fix(sl, size=30):
    for ph in sl.placeholders:
        ph.left, ph.width, ph.top, ph.height = M, W, ph.top, ph.height
    for p in sl.shapes.title.text_frame.paragraphs:
        p.alignment = PP_ALIGN.LEFT
        for r in p.runs:
            r.font.size = Pt(size)


def _txt(sl, x, y, w, h, text, size, bold=False, color=BLACK, align=PP_ALIGN.CENTER):
    tf = sl.shapes.add_textbox(int(x), int(y), int(w), int(h)).text_frame
    tf.word_wrap = True
    for i, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text, p.alignment = line, align
        for r in p.runs:
            r.font.size, r.font.bold, r.font.color.rgb = Pt(size), bold, color


def _new(title, notes):
    sl = prs.slides.add_slide(L_TITLE_ONLY)
    sl.shapes.title.text = title
    _fix(sl)
    _NOTES.append((sl, notes + STOP))
    return sl


def _why(sl, line):                                  # 底下一行灰字：為什麼
    if line:
        _txt(sl, M, prs.slide_height - Inches(1.15), W, Inches(0.8), line, 22, color=GREY)


def cover(title, sub, notes=""):                     # sub 例：「組別｜2026-01-15｜一句最重要的數字」
    sl = prs.slides.add_slide(L_TITLE)
    sl.shapes.title.text, sl.placeholders[1].text = title, sub
    for ph in sl.placeholders:                       # 四個值一起設；只設 left/width 會把 top 寫成 0
        ph.left, ph.width, ph.top, ph.height = M, W, ph.top, ph.height
    _NOTES.append((sl, notes + STOP))
    return sl


def outline(items, notes, title="大綱", size=24):   # items: str 或 (str, level)
    sl = prs.slides.add_slide(L_CONTENT)
    sl.shapes.title.text = title
    tf = sl.placeholders[1].text_frame
    tf.clear()
    for i, it in enumerate(items):
        t, lvl = it if isinstance(it, tuple) else (it, 0)
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text, p.level = t, lvl
        for r in p.runs:
            r.font.size = Pt(size if lvl == 0 else size - 4)
    _fix(sl)
    _NOTES.append((sl, notes + STOP))
    return sl


def nums(title, items, why, notes):                  # items: [(大數字, 標籤)]，2–3 個
    sl = _new(title, notes)
    cw = W / len(items)
    for i, (v, lab) in enumerate(items):
        _txt(sl, M + cw * i, Inches(2.0), cw, Inches(1.5), v, 60 if len(items) < 3 else 48, True)
        _txt(sl, M + cw * i, Inches(3.6), cw, Inches(1.4), lab, 22, color=GREY)
    _why(sl, why)
    return sl


def flow(title, steps, why, notes):                  # steps: ["標題\n說明", ...]，3–5 個 box→arrow
    sl = _new(title, notes)
    n, aw = len(steps), Inches(0.35)
    bw, y, h = (W - aw * (n - 1)) / n, Inches(2.0), Inches(2.6)
    for i, s in enumerate(steps):
        x = M + (bw + aw) * i
        b = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, int(x), int(y), int(bw), int(h))
        b.fill.background(); b.line.color.rgb = BLACK; b.line.width = Pt(1.5)
        tf = b.text_frame; tf.word_wrap = True
        for j, l in enumerate(s.split("\n")):
            p = tf.paragraphs[0] if j == 0 else tf.add_paragraph()
            p.text, p.alignment = l, PP_ALIGN.CENTER
            for r in p.runs:
                r.font.size, r.font.bold = Pt(24 if j == 0 else 17), j == 0
                r.font.color.rgb = BLACK if j == 0 else GREY
        if i < n - 1:
            a = sl.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, int(x + bw + Inches(0.04)),
                                    int(y + h / 2 - Inches(0.15)), int(aw - Inches(0.08)), int(Inches(0.3)))
            a.fill.solid(); a.fill.fore_color.rgb = BLACK; a.line.fill.background()
    _why(sl, why)
    return sl


def picture(title, img, why, notes, top=1.35):       # 一張圖佔滿，底下一行為什麼
    sl = _new(title, notes)
    iw, ih = Image.open(img).size
    ah, aw = prs.slide_height - Inches(top) - Inches(1.25), W
    h = min(ah, int(aw * ih / iw)); w = int(h * iw / ih)
    sl.shapes.add_picture(str(img), int((prs.slide_width - w) / 2), int(Inches(top)), w, h)
    _why(sl, why)
    return sl


def tbl(title, hdr, rows, widths, why, notes, fs=20, row_h=0.55, top=1.6):
    sl = _new(title, notes)
    g = sl.shapes.add_table(len(rows) + 1, len(hdr), M, Inches(top), W, Inches(row_h) * (len(rows) + 1)).table
    for c, n in enumerate(hdr):
        g.columns[c].width = int(W * widths[c] / sum(widths))
    for r, row in enumerate([hdr] + list(rows)):
        for c, v in enumerate(row):
            g.cell(r, c).text = str(v)
            for p in g.cell(r, c).text_frame.paragraphs:
                for run in p.runs:
                    run.font.size, run.font.bold, run.font.color.rgb = Pt(fs), r == 0, BLACK
    _why(sl, why)
    return sl


def finish(out, pdf=True):
    out = pathlib.Path(out).resolve()
    for sl, t in _NOTES:
        sl.notes_slide.notes_text_frame.text = t
    for s in prs.slides:
        for owner in [s] + ([s.notes_slide] if s.has_notes_slide else []):
            for sh in owner.shapes:
                if sh.has_table:
                    pr = sh.table._tbl.tblPr
                    for a in ("firstRow", "bandRow", "firstCol", "bandCol"):
                        pr.attrib.pop(a, None)
                    sid = pr.find(qn("a:tableStyleId"))
                    if sid is None:
                        sid = pr.makeelement(qn("a:tableStyleId"), {}); pr.append(sid)
                    sid.text = PLAIN_TABLE
                frames = ([sh.text_frame] if sh.has_text_frame else []) + \
                         ([c.text_frame for r in sh.table.rows for c in r.cells] if sh.has_table else [])
                for tf in frames:
                    for p in tf.paragraphs:
                        for run in p.runs:
                            rPr = run._r.get_or_add_rPr()
                            for tag, face in (("a:latin", LATIN), ("a:ea", EA), ("a:cs", LATIN)):
                                el = rPr.find(qn(tag))
                                if el is None:
                                    el = rPr.makeelement(qn(tag), {}); rPr.append(el)
                                el.set("typeface", face)
    prs.save(out)
    pathlib.Path(str(out) + ".built.md5").write_text(hashlib.md5(out.read_bytes()).hexdigest())
    if pdf:
        ps = (f"$p=New-Object -ComObject PowerPoint.Application; $d=$p.Presentations.Open('{out}',$true,$false,$false); "
              f"$d.SaveAs('{out.with_suffix('.pdf')}',32); $d.Close(); $p.Quit()")
        subprocess.run(["powershell", "-NoProfile", "-Command", ps], check=True)
    print("slides:", len(prs.slides), out)
