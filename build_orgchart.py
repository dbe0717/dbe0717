# -*- coding: utf-8 -*-
"""조달청 조직도 PPT 생성 스크립트 (이미지 재현)."""
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn

# ---------- 좌표 매핑 (원본 이미지 1536 x 1004 px 기준) ----------
IMG_W, IMG_H = 1536, 1004
EMU_PER_IN = 914400
SLIDE_W_IN = 13.333
SCALE = SLIDE_W_IN / IMG_W  # inch per px

def X(px):  # px -> Emu
    return Emu(int(px * SCALE * EMU_PER_IN))
Y = X  # 동일 스케일 (정사각 픽셀)

# ---------- 색상 ----------
RED     = RGBColor(0xD3, 0x2C, 0x3C)
NAVY    = RGBColor(0x1D, 0x2E, 0x50)
CHARCOAL= RGBColor(0x2C, 0x32, 0x3E)
BLUE    = RGBColor(0x2C, 0x5B, 0x9E)
WHITE   = RGBColor(0xFF, 0xFF, 0xFF)
LIGHTBLUE = RGBColor(0xE6, 0xEE, 0xF8)   # 아이콘 원 배경 (밝은 박스)
BORDER_GRAY = RGBColor(0xD9, 0xE0, 0xEA)
TEXT_DARK = RGBColor(0x22, 0x2A, 0x3A)
TEXT_GRAY = RGBColor(0x6B, 0x74, 0x83)
DETAIL_LIGHT = RGBColor(0xD9, 0xDE, 0xE8)  # 진한박스 안 상세 텍스트
TABLE_HEAD_BG = RGBColor(0xEC, 0xF0, 0xF6)
TABLE_LINE = RGBColor(0xE3, 0xE8, 0xEF)
INFO_BG = RGBColor(0xEE, 0xF1, 0xF6)
LINE_GRAY = RGBColor(0xB9, 0xC1, 0xCD)
DOT_GRAY = RGBColor(0xE9, 0xED, 0xF3)

FONT = "맑은 고딕"

# ---------- Presentation ----------
prs = Presentation()
prs.slide_width = X(IMG_W)
prs.slide_height = Y(IMG_H)
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank


def set_font(run, size, bold=False, color=TEXT_DARK, name=FONT):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = name
    rPr = run._r.get_or_add_rPr()
    for tag in ('a:latin', 'a:ea', 'a:cs'):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {})
            rPr.append(el)
        el.set('typeface', name)


def add_textbox(x, y, w, h, lines, anchor=MSO_ANCHOR.MIDDLE, wrap=True):
    """lines: list of (text, size, bold, color, align)"""
    tb = slide.shapes.add_textbox(X(x), Y(y), X(w), Y(h))
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    tf.margin_left = 0; tf.margin_right = 0
    tf.margin_top = 0; tf.margin_bottom = 0
    for i, (text, size, bold, color, align) in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        r = p.add_run(); r.text = text
        set_font(r, size, bold, color)
    return tb


def add_round_rect(x, y, w, h, fill, line=None, line_w=1.0, radius=0.12, shadow=False):
    sp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, X(x), Y(y), X(w), Y(h))
    sp.adjustments[0] = radius
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid(); sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line; sp.line.width = Pt(line_w)
    sp.shadow.inherit = False
    return sp


def add_circle(x, y, d, fill, line=None):
    sp = slide.shapes.add_shape(MSO_SHAPE.OVAL, X(x), Y(y), X(d), Y(d))
    sp.fill.solid(); sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line; sp.line.width = Pt(1)
    sp.shadow.inherit = False
    return sp


def add_line(x1, y1, x2, y2, color=LINE_GRAY, w=1.5):
    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, X(x1), Y(y1), X(x2), Y(y2))
    ln.line.color.rgb = color; ln.line.width = Pt(w)
    ln.shadow.inherit = False
    return ln


# ---------- 아이콘 그리기 (흰 원 안에 심플 도형) ----------
def icon_circle(cx, cy, d=52, bg=WHITE):
    add_circle(cx - d/2, cy - d/2, d, bg)


def icon_person(cx, cy, d=52, bg=WHITE, fg=None):
    icon_circle(cx, cy, d, bg)
    fg = fg or bg  # placeholder
    # 진한 박스는 fg를 박스색으로 하여 실루엣 표현
    add_circle(cx - 6, cy - 15, 12, fg)                       # 머리
    body = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, X(cx-12), Y(cy+1), X(24), Y(16))
    body.adjustments[0] = 0.5
    body.fill.solid(); body.fill.fore_color.rgb = fg
    body.line.fill.background(); body.shadow.inherit = False


def icon_megaphone(cx, cy, d=52, bg=WHITE, fg=NAVY):
    icon_circle(cx, cy, d, bg)
    # 나팔 몸통 (사다리꼴, 오른쪽으로 벌어짐)
    horn = slide.shapes.add_shape(MSO_SHAPE.TRAPEZOID, X(cx-11), Y(cy-10), X(24), Y(20))
    horn.rotation = 90
    horn.adjustments[0] = 0.35
    horn.fill.solid(); horn.fill.fore_color.rgb = fg
    horn.line.fill.background(); horn.shadow.inherit = False
    # 손잡이
    handle = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, X(cx-15), Y(cy-3), X(7), Y(6))
    handle.adjustments[0] = 0.5
    handle.fill.solid(); handle.fill.fore_color.rgb = fg
    handle.line.fill.background(); handle.shadow.inherit = False


def icon_clipboard(cx, cy, d=52, bg=LIGHTBLUE, fg=BLUE):
    icon_circle(cx, cy, d, bg)
    bd = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, X(cx-11), Y(cy-13), X(22), Y(28))
    bd.adjustments[0] = 0.18
    bd.fill.solid(); bd.fill.fore_color.rgb = fg
    bd.line.fill.background(); bd.shadow.inherit = False
    clip = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, X(cx-5), Y(cy-17), X(10), Y(7))
    clip.adjustments[0] = 0.4
    clip.fill.solid(); clip.fill.fore_color.rgb = fg
    clip.line.fill.background(); clip.shadow.inherit = False


def icon_gear(cx, cy, d=52, bg=LIGHTBLUE, fg=BLUE):
    icon_circle(cx, cy, d, bg)
    g = slide.shapes.add_shape(MSO_SHAPE.GEAR_6, X(cx-14), Y(cy-14), X(28), Y(28))
    g.fill.solid(); g.fill.fore_color.rgb = fg
    g.line.fill.background(); g.shadow.inherit = False


def icon_building(cx, cy, d=52, bg=WHITE, fg=CHARCOAL):
    icon_circle(cx, cy, d, bg)
    b = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, X(cx-11), Y(cy-14), X(22), Y(28))
    b.fill.solid(); b.fill.fore_color.rgb = fg
    b.line.fill.background(); b.shadow.inherit = False
    # 창문 (배경색 점)
    for wx in (-6, 2):
        for wy in (-9, -1, 7):
            w_ = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, X(cx+wx), Y(cy+wy), X(4), Y(4))
            w_.fill.solid(); w_.fill.fore_color.rgb = bg
            w_.line.fill.background(); w_.shadow.inherit = False


def icon_people(cx, cy, d=52, bg=WHITE, fg=BLUE):
    icon_circle(cx, cy, d, bg)
    for dx in (-9, 9):
        add_circle(cx+dx-5, cy-13, 10, fg)
        bdy = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, X(cx+dx-9), Y(cy+0), X(18), Y(13))
        bdy.adjustments[0] = 0.5
        bdy.fill.solid(); bdy.fill.fore_color.rgb = fg
        bdy.line.fill.background(); bdy.shadow.inherit = False


def icon_info(cx, cy, d=44, bg=BLUE):
    icon_circle(cx, cy, d, bg)
    tb = slide.shapes.add_textbox(X(cx-d/2), Y(cy-d/2-1), X(d), Y(d))
    tf = tb.text_frame; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left=0; tf.margin_right=0; tf.margin_top=0; tf.margin_bottom=0
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = "i"
    set_font(r, 20, True, WHITE, name="Georgia")


# ================= 배경 장식 (우상단 점 패턴) =================
import itertools
for gx, gy in itertools.product(range(0, 6), range(0, 3)):
    add_circle(1400 + gx*22, 20 + gy*22, 4, DOT_GRAY)

# ================= 타이틀 =================
add_textbox(30, 30, 500, 60, [("조달청 조직도", 34, True, NAVY, PP_ALIGN.LEFT)])
add_textbox(34, 95, 500, 34, [("주요 부서 및 담당자 안내", 15, False, TEXT_GRAY, PP_ALIGN.LEFT)])


# ============ 공통: 진한/컬러 박스 (아이콘+제목+상세) ============
def dark_box(x, y, w, h, fill, title, detail, icon_fn, icon_bg=WHITE, icon_fg=None,
             title_color=WHITE, detail_color=DETAIL_LIGHT, title_size=21, detail_size=12.5):
    add_round_rect(x, y, w, h, fill, radius=0.10)
    cy = y + h/2
    icon_fn(x + 74, cy, 52, icon_bg, icon_fg) if icon_fg is not None else icon_fn(x + 74, cy, 52, icon_bg)
    # 텍스트 영역 (아이콘 오른쪽 ~ 박스끝 중앙정렬)
    tx = x + 100
    tw = w - 112
    add_textbox(tx, y + h*0.18, tw, h*0.34,
                [(title, title_size, True, title_color, PP_ALIGN.CENTER)], wrap=False)
    add_textbox(tx, y + h*0.54, tw, h*0.32,
                [(detail, detail_size, False, detail_color, PP_ALIGN.CENTER)], wrap=False)


# ============ 밝은 박스 (테두리) ============
def light_box(x, y, w, h, title, detail, icon_fn):
    add_round_rect(x, y, w, h, WHITE, line=BORDER_GRAY, line_w=1.25, radius=0.12)
    cy = y + h/2
    icon_fn(x + 66, cy, 50)
    tx = x + 92; tw = w - 104
    add_textbox(tx, y + h*0.15, tw, h*0.40,
                [(title, 18, True, TEXT_DARK, PP_ALIGN.CENTER)], wrap=False)
    add_textbox(tx, y + h*0.55, tw, h*0.36,
                [(detail, 11.5, False, TEXT_GRAY, PP_ALIGN.CENTER)], wrap=False)


# ---------------- 연결선 (박스보다 먼저 그려 뒤에 배치) ----------------
# 조달청장 하단 -> 차장 상단
add_line(752, 155, 752, 285)
# 조달청장/차장 사이 라인에서 대변인으로 (분기점 y≈218)
add_line(752, 218, 1035, 218)
add_circle(752-4, 218-4, 8, LINE_GRAY)
add_circle(1035-4, 218-4, 8, LINE_GRAY)
# 차장 하단 -> 감사담당관 / 운영지원과
add_line(752, 400, 752, 430)
add_line(455, 430, 1055, 430)
add_line(455, 430, 455, 460)   # 감사담당관
add_line(1055, 430, 1055, 460) # 운영지원과
add_circle(455-4, 460-4, 8, LINE_GRAY)
add_circle(1055-4, 460-4, 8, LINE_GRAY)
# 감사담당관 하단 -> 기술서비스국 / 기술서비스총괄과
add_line(455, 560, 455, 600)
add_line(340, 600, 690, 600)
add_line(340, 600, 340, 635)   # 기술서비스국
add_line(690, 600, 690, 625)   # 기술서비스총괄과

# ================= 박스들 =================
# 조달청장 (빨강)
dark_box(490, 40, 525, 115, RED, "조달청장", "홍길동   |   청장   |   042-724-7100",
         icon_person, icon_bg=WHITE, icon_fg=RED)
# 대변인 (네이비)
dark_box(1035, 178, 385, 96, NAVY, "대변인", "박철수  |  대변인  |  042-724-7077",
         icon_megaphone, icon_bg=WHITE, icon_fg=NAVY, title_size=19, detail_size=10)
# 차장 (네이비)
dark_box(490, 285, 525, 115, NAVY, "차장", "김상민   |   차장   |   042-724-7110",
         icon_person, icon_bg=WHITE, icon_fg=NAVY)
# 감사담당관 (밝음)
light_box(235, 460, 450, 100, "감사담당관", "윤일수  |  감사담당관  |  042-724-7007", icon_clipboard)
# 운영지원과 (밝음)
light_box(830, 460, 450, 100, "운영지원과", "김지나  |  운영지원과장  |  042-724-7006", icon_gear)
# 기술서비스국 (차콜)
dark_box(130, 635, 410, 95, CHARCOAL, "기술서비스국", "임현택 | 기술서비스국장 | 042-724-6100",
         icon_building, icon_bg=WHITE, icon_fg=CHARCOAL, title_size=18, detail_size=10)


# ================= 기술서비스총괄과 (블루 헤더 + 표) =================
GX, GW = 605, 805        # 좌측 x, 폭
HEAD_Y, HEAD_H = 625, 118
TBL_Y = HEAD_Y + HEAD_H  # 743
TBL_BOTTOM = 990
# 흰색 컨테이너 (헤더+표를 감싸는 라운드)
add_round_rect(GX, HEAD_Y, GW, TBL_BOTTOM - HEAD_Y, WHITE, line=BORDER_GRAY, line_w=1.25, radius=0.045)
# 파란 헤더 (상단만 둥글게 위해 라운드 사각형 위에 겹침)
head = add_round_rect(GX, HEAD_Y, GW, HEAD_H, BLUE, radius=0.06)
# 헤더 하단 직각 보정용 사각형
head2 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, X(GX), Y(HEAD_Y+HEAD_H/2), X(GW), Y(HEAD_H/2))
head2.fill.solid(); head2.fill.fore_color.rgb = BLUE
head2.line.fill.background(); head2.shadow.inherit=False
# 헤더 아이콘/텍스트
icon_people(GX + 55, HEAD_Y + HEAD_H/2, 54, WHITE, BLUE)
add_textbox(GX + 95, HEAD_Y + 22, 400, 36, [("기술서비스총괄과", 20, True, WHITE, PP_ALIGN.LEFT)])
add_textbox(GX + 97, HEAD_Y + 66, 460, 30,
            [("유광욱  |  기술서비스총괄과장  |  042-724-6111", 12.5, False, DETAIL_LIGHT, PP_ALIGN.LEFT)])

# ---- 표 컬럼 정의 (컨테이너 내부 패딩 적용) ----
PAD = 14
ix0 = GX + PAD
ix1 = GX + GW - PAD
# 컬럼 경계: icon | 직위 | 이름 | 담당업무 | 전화번호
col_bounds = [ix0, ix0+68, ix0+198, ix0+316, ix0+566, ix1]
col_center = [(col_bounds[i]+col_bounds[i+1])/2 for i in range(5)]
headers = ["", "직위", "이름", "담당업무", "전화번호"]

rows = [
    ("서기관", "김보은", "기술서비스 기획 및 총괄", "042-724-6141"),
    ("사무관", "김형국", "기술서비스 운영 및 지원", "042-724-6112"),
    ("사무관", "하은혜", "기술서비스 평가 및 관리", "042-724-7133"),
]

HROW_Y, HROW_H = TBL_Y + 4, 46
ROW_H = (TBL_BOTTOM - (HROW_Y+HROW_H) - 6) / 3

# 헤더 행 배경
hdr = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, X(ix0), Y(HROW_Y), X(ix1-ix0), Y(HROW_H))
hdr.fill.solid(); hdr.fill.fore_color.rgb = TABLE_HEAD_BG
hdr.line.fill.background(); hdr.shadow.inherit = False
for c in range(1, 5):
    add_textbox(col_bounds[c], HROW_Y, col_bounds[c+1]-col_bounds[c], HROW_H,
                [(headers[c], 12.5, True, TEXT_GRAY, PP_ALIGN.CENTER)])

# 데이터 행
for ri, row in enumerate(rows):
    ry = HROW_Y + HROW_H + ri*ROW_H
    # 사람 아이콘 (밝은 파랑 원)
    icon_people(col_center[0], ry + ROW_H/2, 34, LIGHTBLUE, BLUE)
    for c in range(1, 5):
        color = TEXT_DARK if c != 3 else TEXT_GRAY
        add_textbox(col_bounds[c], ry, col_bounds[c+1]-col_bounds[c], ROW_H,
                    [(row[c-1], 11.5, False, color, PP_ALIGN.CENTER)], wrap=False)
    # 행 구분선
    if ri < len(rows):
        add_line(ix0+8, ry, ix1-8, ry, TABLE_LINE, 1.0)

# ================= 하단 안내 박스 =================
add_round_rect(40, 885, 415, 92, INFO_BG, radius=0.14)
icon_info(92, 931, 44, BLUE)
add_textbox(132, 900, 305, 62,
            [("연락 시 업무 효율을 위해", 12.5, False, TEXT_DARK, PP_ALIGN.LEFT),
             ("소속과 성함을 함께 말씀해 주세요.", 12.5, False, TEXT_DARK, PP_ALIGN.LEFT)])

prs.save("조달청_조직도.pptx")
print("saved 조달청_조직도.pptx")
