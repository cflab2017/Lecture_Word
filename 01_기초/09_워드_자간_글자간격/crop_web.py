"""강의 페이지용 그림 — 실습 · 정답.docx 를 숨긴 워드로 PDF 로 내보내 첫 쪽 위쪽을 그림으로(보이는 워드 창을 띄우지 않음).
실습(위) · 정답(아래)을 세로로 놓고, 안내 단락의 마지막 줄과 주소 단락 첫 줄을 빨간 테두리로.
결과 coding-now public/lectures/word/basic-09-before-after.png (폭 1400px = 화면 700px 의 2배). 실행: python crop_web.py (pywin32 · pymupdf · pillow)"""
import io, os, tempfile
from collections import defaultdict
import pymupdf
import pythoncom
import win32com.client as win32
from PIL import Image, ImageDraw, ImageFont

HERE = os.path.dirname(os.path.abspath(__file__))
DST = r"F:\_GIT_Projects\05_content\content_hub\homepage\public\lectures\word"
WIDTH = 1400


def to_pdf(name):
    out = os.path.join(tempfile.mkdtemp(), name.replace(".docx", ".pdf"))
    doc = wd.Documents.Open(os.path.join(HERE, name), False, True, False)
    doc.ExportAsFixedFormat(out, 17)
    doc.Close(False)
    return out


def line_boxes(words):
    g = defaultdict(list)
    for w in words:  # 같은 높이의 낱말을 한 줄로(양쪽 맞춤으로 벌어진 줄은 pymupdf 가 줄을 나눠 버린다)
        g[round((w[1] + w[3]) / 2 / 4)].append(w)
    rows = []
    for ws in g.values():
        rows.append(((min(x[0] for x in ws), min(x[1] for x in ws), max(x[2] for x in ws), max(x[3] for x in ws)),
                     " ".join(x[4] for x in ws)))
    return sorted(rows, key=lambda r: (r[0][1], r[0][0]))


def page_png(pdf, mark):
    d = pymupdf.open(pdf)
    pg = d[0]
    words = pg.get_text("words")
    rows = line_boxes(words)
    left = min(r[0][0] for r in rows)
    right = max(r[0][2] for r in rows)
    z = WIDTH / (right - left + 40)
    pix = pg.get_pixmap(matrix=pymupdf.Matrix(z, z))
    im = Image.open(io.BytesIO(pix.tobytes("png"))).convert("RGB")
    dr = ImageDraw.Draw(im)
    for box, text in rows:
        if mark(text):
            x0, y0, x1, y1 = (v * z for v in box)
            dr.rectangle((x0 - 6, y0 - 5, x1 + 6, y1 + 5), outline=(220, 30, 30), width=4)
    top = min(r[0][1] for r in rows)
    last = max(r[0][3] for r in rows)
    return im.crop((int((left - 20) * z), int((top - 16) * z), int((left - 20) * z) + WIDTH, int((last + 16) * z)))


pythoncom.CoInitialize()
wd = win32.DispatchEx("Word.Application")
try:
    wd.Visible = False
    wd.DisplayAlerts = 0
    a = to_pdf("실습.docx")
    b = to_pdf("정답.docx")
finally:
    wd.Quit()

im_a = page_png(a, lambda t: t.strip() == "요." or t.startswith("참가"))
im_b = page_png(b, lambda t: t.endswith("주세요.") or t.startswith("참가"))
try:
    f = ImageFont.truetype("malgunbd.ttf", 30)
except OSError:
    f = ImageFont.load_default()
head, gap = 56, 28
H = head + im_a.height + gap + head + im_b.height + 12
out = Image.new("RGB", (WIDTH, H), "white")
d = ImageDraw.Draw(out)
d.text((8, 12), "실습.docx — 안내 단락 4줄(마지막 줄 '요.'), 주소 단락 양쪽 맞춤", fill=(60, 60, 60), font=f)
out.paste(im_a, (0, head))
y = head + im_a.height + gap
d.text((8, y + 12), "정답.docx — 간격 좁게 0.1pt → 3줄, 주소 단락 왼쪽 맞춤", fill=(60, 60, 60), font=f)
out.paste(im_b, (0, y + head))
d.rectangle((0, head - 1, WIDTH - 1, head + im_a.height), outline=(200, 200, 200), width=2)
d.rectangle((0, y + head - 1, WIDTH - 1, y + head + im_b.height), outline=(200, 200, 200), width=2)
out.save(os.path.join(DST, "basic-09-before-after.png"))
print("basic-09-before-after.png", out.size)
