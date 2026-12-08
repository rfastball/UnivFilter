# raw shots (cap.ps1) -> manual images: crop, scale, red boxes, callouts
# 사용: python post.py <raw 폴더> <images 폴더>
# 좌표는 창 2065x1400(물리 픽셀, 배율 175%) 기준. 창 크기나 배율이 달라지면 아래 숫자를 다시 잰다.
import sys, pathlib
from PIL import Image, ImageDraw, ImageFilter, ImageFont

raw, out = pathlib.Path(sys.argv[1]), pathlib.Path(sys.argv[2])
RED = (221, 34, 34)
CROP_W, WIN_H = 1260, 1400          # 'win' 그림: 창 왼쪽 1260px -> 폭 1000
ROW0, ROW_H = 408, 41               # 1행 위쪽, 행 높이
S1 = dict(A=(53, 206), B=(207, 374), C=(375, 486), D=(487, 668), E=(669, 836), F=(837, 964), G=(965, 1092), H=(1093, 1220))
S2 = dict(A=(53, 206), B=(207, 374), C=(375, 486), D=(487, 626), E=(627, 754), F=(755, 882))
ACCOUNT = (1570, 6, 1765, 58)       # 제목 표시줄의 계정 이름

def save(im, name):                 # 256색 팔레트: 무손실 저장보다 1/4 크기
    im.convert("RGB").quantize(256, dither=Image.Dither.NONE).save(out / f"{name}.png", optimize=True)

def cells(cols, c0, c1, p0, p1):    # 열 c0~c1, 화면에서 p0~p1번째 줄
    return (cols[c0][0] - 3, ROW0 + ROW_H * (p0 - 1) - 3, cols[c1][1] + 3, ROW0 + ROW_H * p1 + 3)

def status_box(im):                 # 상태 표시줄의 글 끝까지
    px, last = im.convert("L").load(), 60
    for x in range(20, 1200):
        if x - last > 120: break
        if any(px[x, y] < 140 for y in range(1366, 1392)): last = x
    return (5, 1359, last + 16, 1397)

def boxes(im, rects, k=1.0):
    d = ImageDraw.Draw(im)
    for r in rects:
        d.rounded_rectangle([int(v * k) for v in r], radius=6, outline=RED, width=3)

def win(name, rects=(), status=False, src=None):
    im = Image.open(raw / f"{src or name[:2]}.png").convert("RGB")
    rects = list(rects) + ([status_box(im)] if status else [])
    k = 1000 / CROP_W
    im = im.crop((0, 0, CROP_W, WIN_H)).resize((1000, round(WIN_H * k)), Image.LANCZOS)
    boxes(im, rects, k)
    save(im, name)

def popup(name, dlg):               # 창 + 알림: 창 밖은 흰색, 계정 이름은 흐리게, 1/1.75
    im = Image.open(raw / f"{name[:2]}.png").convert("RGB")
    bg = Image.new("RGB", im.size, "white")
    bg.paste(im.crop((0, 0, 2065, WIN_H)), (0, 0))
    bg.paste(im.crop(dlg), dlg[:2])
    bg.paste(bg.crop(ACCOUNT).filter(ImageFilter.GaussianBlur(9)), ACCOUNT[:2])
    save(bg.resize((round(bg.width / 1.75), round(bg.height / 1.75)), Image.LANCZOS), name)

def form(name, src, rects=(), marks=()):
    im = Image.open(raw / f"{src}.png").convert("RGB")
    boxes(im, rects)
    d, font = ImageDraw.Draw(im), ImageFont.truetype("arialbd.ttf", 17)
    for n, (x, y) in marks:
        d.ellipse((x - 14, y - 14, x + 14, y + 14), fill=RED, outline="white", width=2)
        d.text((x, y), str(n), fill="white", font=font, anchor="mm")
    save(im, name)

win("11_copy_codes", [cells(S1, "A", "A", 17, 20)])
win("12_click_a2", [cells(S1, "A", "A", 2, 2)])
popup("13_quick_popup", (1655, 891, 2088, 1190))
win("14_quick_result", status=True)
im = Image.open(raw / "15.png").convert("RGB").crop((0, 0, 1300, 705)); boxes(im, [(1116, 122, 1236, 162)])
save(im.resize((1000, 542), Image.LANCZOS), "15_data_tab")
win("16b_form_over_sheet", src="16b")
form("17b_form_callouts", "f_open", marks=[(1, (215, 97)), (2, (325, 93)), (3, (165, 146)), (4, (325, 143)), (5, (490, 197)),
                                           (6, (112, 686)), (7, (252, 506)), (8, (240, 546)), (9, (258, 586)), (10, (325, 688)), (11, (500, 660))])
form("18_form_exclude", "18")
win("20_exclude_result", status=True)
form("21_form_partial", "21")
win("22_partial_result", status=True)
form("23_form_stack", "23")
win("24_stack_result", status=True)
form("26_form_corr_on", "f_open", rects=[(24, 488, 244, 526)])
win("27_corr_result", status=True)
popup("28_outside_popup", (1548, 891, 2193, 1190))
win("29_scatter_select")
win("30_compact_copy", status=True)
win("31_compact_paste", [cells(S2, "F", "F", 2, 4)])
win("32_vp_filtered_copy", [cells(S2, "A", "A", 9, 12)])
win("33_vp_pasted", [cells(S2, "D", "D", 2, 5)], status=True)
win("34_vp_undo", [cells(S2, "D", "D", 2, 5)])
win("35_vp_unfiltered", [cells(S2, "D", "D", 2, 13)])
win("50_align_copy", [cells(S1, "G", "H", 1, 1)])
save(Image.open(raw / "51.png"), "51_align_confirm")
win("52_align_result", [(50, ROW0 - 3, 403, ROW0 + ROW_H * 13 + 3)], status=True)
win("53_align_undo", status=True)
if (raw / "keys.png").exists():     # 단축키 바꾸기 창(16장): 줄 하나를 고른 모습
    form("60_keys_form", "keys")
if (raw / "gh.png").exists():       # 릴리스 페이지의 Assets 목록 (Edge headless 1300x2600). 세로 위치는 릴리스 글 길이에 따라 다시 잰다
    # 이름 열만 자른다: 해시 열까지 넣으면 이 그림이 든 설명서와 zip의 해시가 그림 속 값과 맞을 수 없다
    im = Image.open(raw / "gh.png").convert("RGB").crop((44, 1236, 804, 1790)); boxes(im, [(22, 288, 738, 328)])
    save(im, "00_release_assets")
