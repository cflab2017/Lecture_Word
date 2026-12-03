"""워드 기초 9강(자간 · 글자 간격) 실습 · 정답 파일 — 가상 걷기 모임 12월 송년 산책 안내(실제 모임 아님).
실습: 제목 + 안내 단락(이 PC 워드 기본 서식에서 4줄, 마지막 줄 '요.' 두 글자 — measure.json) + 주소가 든 양쪽 맞춤 단락.
정답: 제목 간격 넓게 2pt, 안내 단락 간격 좁게 0.1pt(3줄), 주소 단락 왼쪽 맞춤. 작성자 · 마지막 수정한 사람은 CODINGNOW.
실행: python make_files.py  (pywin32)"""
import json, os, re, shutil, sys, tempfile, zipfile
import pythoncom
import win32com.client as win32

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
M = json.load(open(os.path.join(HERE, "measure.json"), encoding="utf-8"))
TITLE = "12월 걷기 모임 송년 산책 안내"
BODY = M["practice_text"]  # measure.py 가 고른 문장(마지막 줄 두 글자)
JUST = ("참가 신청은 모임 누리집 https://walk-club.example.com/2026/december-year-end-walk/sign-up 에서 받습니다. "
        "주소처럼 긴 낱말이 통째로 다음 줄로 넘어가면 윗줄 띄어쓰기가 크게 벌어집니다.")


def fix_core(path):
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".docx").name
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w") as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "docProps/core.xml":
                s = data.decode("utf-8")
                for tag in ("dc:creator", "cp:lastModifiedBy"):
                    s = re.sub(f"<{tag}>[^<]*</{tag}>", f"<{tag}>CODINGNOW</{tag}>", s)
                data = s.encode("utf-8")
            zout.writestr(info, data, compress_type=info.compress_type)
    shutil.move(tmp, path)


pythoncom.CoInitialize()
wd = win32.DispatchEx("Word.Application")
try:
    wd.Visible = False
    wd.DisplayAlerts = 0
    for answer, name in ((False, "실습.docx"), (True, "정답.docx")):
        doc = wd.Documents.Add()
        doc.Content.Text = "\r".join([TITLE, BODY, JUST])
        t = doc.Paragraphs(1).Range
        t.Font.Bold = True
        t.Font.Size = 14
        doc.Paragraphs(3).Range.ParagraphFormat.Alignment = 3  # 실습: 양쪽 맞춤(띄어쓰기가 넓어진 모습)
        if answer:
            t.Font.Spacing = 2  # 제목 넓게 2pt
            doc.Paragraphs(2).Range.Font.Spacing = -0.1  # 안내 단락 좁게 0.1pt → 3줄
            doc.Paragraphs(3).Range.ParagraphFormat.Alignment = 0  # 왼쪽 맞춤
        doc.Repaginate()
        print(name, "안내 단락 줄 수", doc.Paragraphs(2).Range.ComputeStatistics(1))
        doc.BuiltInDocumentProperties("Author").Value = "CODINGNOW"
        path = os.path.join(HERE, name)
        if os.path.exists(path):
            os.remove(path)
        doc.SaveAs2(path, 16)
        doc.Close(False)
        fix_core(path)
        print("saved", name)
finally:
    wd.Quit()
