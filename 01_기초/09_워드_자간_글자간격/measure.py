"""워드 기초 9강 자간(글자 간격) — 강의에 적은 값을 워드(Microsoft 365)로 직접 잰다. 결과: measure.json
워드를 따로(보이지 않게, Visible=False) 띄워 새 문서를 만들고 저장하지 않고 닫는다. Normal.dotm(기본 서식 파일)은 건드리지 않는다.
잰 것: 기본 글꼴 · 크기 · 맞춤 · 간격 · 배율 · 커닝, 마지막 줄에 두세 글자만 넘어간 단락을 만들어
간격(좁게 0.1 ~ 1pt) · 배율(99 ~ 90 %)마다 줄 수와 첫 줄 글자 수, 넓게(+) 했을 때 줄 수,
양쪽 맞춤 단락에서 띄어쓰기 한 칸 너비(왼쪽 맞춤과 비교), 단축키가 무슨 명령인지(Ctrl+D · Ctrl+] · 한글의 Alt+Shift+N · W · J · K).
실행: python measure.py  (pywin32)"""
import itertools, json, os, sys
import pythoncom
import win32com.client as win32

sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
R = {}
VPOS, HPOS = 6, 5  # wdVerticalPositionRelativeToPage · wdHorizontalPositionRelativeToPage

TITLE = "12월 걷기 모임 송년 산책 안내"
# 가상 모임(실제 모임 아님). [] 안 낱말을 넣고 빼며 마지막 줄에 두세 글자만 넘어가는 문장을 찾는다.
HEAD = ("올해 마지막 정기 걷기는 12월 19일(토) 오전 9시 30분에 시민공원 정문에서 출발합니다. "
        "코스는 호수 둘레길 6km이고, 걷기가 끝나면 근처 식당에서 송년 점심을 함께합니다. ")
OPT = ["점심값은 회비에서 내니 따로 준비하지 않으셔도 됩니다. ", "점심값은 회비에서 냅니다. "]
TAIL_OPT = [["", "꼭 "], ["", "미리 "], ["", "단체 대화방이나 "], ["", "전화로 "]]
TAIL = "참석 여부는 {0}{1}12월 15일까지 {2}총무에게 {3}알려 주세요."
JUST = ("참가 신청은 모임 누리집 https://walk-club.example.com/2026/december-year-end-walk/sign-up 에서 받습니다. "
        "주소처럼 긴 낱말이 통째로 다음 줄로 넘어가면 윗줄 띄어쓰기가 크게 벌어집니다.")


def lines_of(rng):
    """단락 범위를 줄마다 나눈 글자 목록(문단 기호 뺌)."""
    out, cur, top = [], "", None
    for i in range(1, rng.Characters.Count + 1):
        ch = rng.Characters(i)
        t = ch.Text
        if t == "\r":
            break
        y = round(ch.Information(VPOS), 1)
        if top is not None and abs(y - top) > 0.5:
            out.append(cur); cur = ""
        top = y; cur += t
    out.append(cur)
    return out


def nlines(rng):
    return rng.ComputeStatistics(1)  # wdStatisticLines


pythoncom.CoInitialize()
w = win32.DispatchEx("Word.Application")
try:
    w.Visible = False
    w.DisplayAlerts = 0
    R["version"] = f"{w.Version} build {w.Build}"
    doc = w.Documents.Add()
    doc.ActiveWindow.View.Type = 3  # 인쇄 모양
    st = doc.Styles(-1)  # 표준 스타일
    ps = doc.PageSetup
    R["normal"] = {
        "font": st.Font.Name, "font_fareast": st.Font.NameFarEast, "size": st.Font.Size,
        "alignment": st.ParagraphFormat.Alignment,  # 0 왼쪽 · 1 가운데 · 2 오른쪽 · 3 양쪽
        "spacing_pt": st.Font.Spacing, "scaling_pct": st.Font.Scaling, "kerning_pt": st.Font.Kerning,
        "page_mm": [round(ps.PageWidth / 72 * 25.4, 1), round(ps.PageHeight / 72 * 25.4, 1)],
        "margin_lr_mm": [round(ps.LeftMargin / 72 * 25.4, 1), round(ps.RightMargin / 72 * 25.4, 1)],
        "text_width_pt": round(ps.PageWidth - ps.LeftMargin - ps.RightMargin, 1),
    }

    # ① 마지막 줄에 두세 글자만 넘어가는 단락 찾기
    found = None
    for opt in OPT:
        for combo in itertools.product(*TAIL_OPT):
            body = HEAD + opt + TAIL.format(*combo)
            doc.Content.Text = TITLE + "\r" + body
            doc.Repaginate()
            p = doc.Paragraphs(2).Range
            ls = lines_of(p)
            if 2 <= len(ls[-1]) <= 3:
                found = body
                break
        if found:
            break
    R["practice_text"] = found
    if not found:
        raise SystemExit("마지막 줄 두세 글자 단락을 못 찾음 — OPT · TAIL_OPT 를 늘려 다시")
    p = doc.Paragraphs(2).Range
    base = lines_of(p)
    R["default"] = {"lines": len(base), "line_chars": [len(x) for x in base], "last_line": base[-1]}

    def try_font(spacing=0.0, scaling=100):
        p = doc.Paragraphs(2).Range
        p.Font.Spacing = spacing
        p.Font.Scaling = scaling
        doc.Repaginate()
        ls = lines_of(p)
        r = {"lines": len(ls), "first_line_chars": len(ls[0]), "last_line": ls[-1], "read_back": [p.Font.Spacing, p.Font.Scaling]}
        p.Font.Spacing = 0; p.Font.Scaling = 100
        return r

    # ② 간격 좁게(음수 pt) — 대화상자의 '좁게 0.3pt' 는 Font.Spacing = -0.3
    R["condensed"] = {f"좁게 {v}pt": try_font(spacing=-v) for v in (0.1, 0.2, 0.3, 0.4, 0.5, 0.75, 1.0)}
    # ③ 넓게(양수 pt)
    R["expanded"] = {f"넓게 {v}pt": try_font(spacing=v) for v in (0.5, 1.0, 2.0)}
    # ④ 배율(가로 폭 %) — 한글의 장평
    R["scaling"] = {f"배율 {v}%": try_font(scaling=v) for v in (99, 98, 97, 95, 90)}

    # ⑤ 제목만 넓게 — 제목 글자 폭(첫 글자 왼쪽 ~ 마지막 글자 왼쪽, pt)
    t = doc.Paragraphs(1).Range
    def title_width():
        doc.Repaginate()
        n = t.Characters.Count - 1
        return round(t.Characters(n).Information(HPOS) - t.Characters(1).Information(HPOS), 1)
    tw = {}
    for v in (0, 2, 4):
        t.Font.Spacing = v
        tw[f"간격 {v}pt"] = title_width()
    t.Font.Spacing = 0
    R["title_width"] = {"chars": t.Characters.Count - 1, **tw}

    # ⑥ 양쪽 맞춤 단락의 띄어쓰기 너비 — 긴 주소 앞 줄
    doc.Content.Text = JUST
    doc.Repaginate()
    q = doc.Paragraphs(1).Range

    def space_widths():
        doc.Repaginate()
        first_top = round(q.Characters(1).Information(VPOS), 1)
        ws = []
        n = q.Characters.Count
        for i in range(1, n):
            a, b = q.Characters(i), q.Characters(i + 1)
            if round(b.Information(VPOS), 1) != first_top:
                break
            if a.Text == " ":
                ws.append(round(b.Information(HPOS) - a.Information(HPOS), 2))
        return ws

    out = {}
    for al, name in ((3, "양쪽 맞춤"), (0, "왼쪽 맞춤")):
        q.ParagraphFormat.Alignment = al
        sw = space_widths()
        out[name] = {"first_line_spaces": len(sw), "space_pt": sw[:4], "avg": round(sum(sw) / len(sw), 2) if sw else None,
                     "first_line": lines_of(q)[0]}
    R["justify_spaces"] = out

    # ⑦ 단축키가 묶인 명령
    CTRL, SHIFT, ALT = 512, 256, 1024
    # BuildKeyCode 에는 수식키를 따로따로 넘긴다(합쳐 넘기면 '매개 변수가 잘못' — 8강 README)
    keys = {
        "Ctrl+D": (CTRL, 68), "Ctrl+Shift+F": (CTRL, SHIFT, 70), "Ctrl+]": (CTRL, 221), "Ctrl+[": (CTRL, 219),
        "Ctrl+Shift+>": (CTRL, SHIFT, 190), "Ctrl+Shift+<": (CTRL, SHIFT, 188), "Ctrl+Space": (CTRL, 32),
        "Alt+Shift+N": (ALT, SHIFT, 78), "Alt+Shift+W": (ALT, SHIFT, 87), "Alt+Shift+J": (ALT, SHIFT, 74), "Alt+Shift+K": (ALT, SHIFT, 75),
    }
    R["shortcuts"] = {}
    for name, parts in keys.items():
        try:
            R["shortcuts"][name] = w.FindKey(w.BuildKeyCode(*parts)).Command or "(없음)"
        except Exception as e:
            R["shortcuts"][name] = f"error {e}"

    # ⑧ 리본 이름(한국어 화면)
    R["labels"] = {}
    for mso in ["GroupFont", "FontDialog", "FontSizeIncreaseWord", "FontSizeDecreaseWord", "ClearFormatting", "TabHome"]:
        try:
            R["labels"][mso] = w.CommandBars.GetLabelMso(mso)
        except Exception:
            R["labels"][mso] = None
    doc.Close(0)
finally:
    w.Quit(0)

json.dump(R, open(os.path.join(HERE, "measure.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print(json.dumps(R, ensure_ascii=False, indent=1))
