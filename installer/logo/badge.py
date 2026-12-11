import math, sys, cairocffi as cairo

S = 1024
LABEL = sys.argv[1] if len(sys.argv) > 1 else "엑셀도구"
OUT = sys.argv[2] if len(sys.argv) > 2 else "/home/claude/logo/badge.png"
MODE = sys.argv[3] if len(sys.argv) > 3 else "full"
SMALL = MODE in ("small", "tiny")   # 작은 아이콘용: 이름 띠 없이 그림을 크게

surf = cairo.ImageSurface(cairo.FORMAT_ARGB32, S, S)
c = cairo.Context(surf)
cx = cy = S / 2

def rrect(x, y, w, h, r):
    c.new_sub_path()
    c.arc(x + w - r, y + r, r, -math.pi / 2, 0)
    c.arc(x + w - r, y + h - r, r, 0, math.pi / 2)
    c.arc(x + r, y + h - r, r, math.pi / 2, math.pi)
    c.arc(x + r, y + r, r, math.pi, 3 * math.pi / 2)
    c.close_path()

def rgb(h, a=1):
    h = h.lstrip('#'); return tuple(int(h[i:i+2], 16) / 255 for i in (0, 2, 4)) + (a,)

INK = rgb('1c1c1c')
G_DARK, G_MID, G_LIGHT = rgb('0d6b40'), rgb('148a52'), rgb('1fa364')

# ── 배지 바탕 ──
R = S * 0.47
# 바깥 그림자
c.arc(cx, cy + S * 0.012, R, 0, 2 * math.pi); c.set_source_rgba(0, 0, 0, 0.18); c.fill()
# 바깥 원
g = cairo.LinearGradient(0, 0, 0, S); g.add_color_stop_rgba(0, *G_MID); g.add_color_stop_rgba(1, *G_DARK)
c.arc(cx, cy, R, 0, 2 * math.pi); c.set_source(g); c.fill()
# 흰 링
c.arc(cx, cy, R * 0.86, 0, 2 * math.pi); c.set_source_rgba(1, 1, 1, 1); c.set_line_width(S * 0.022); c.stroke()
# 안쪽 원 (조금 밝게)
g2 = cairo.RadialGradient(cx - S * 0.1, cy - S * 0.14, S * 0.05, cx, cy, R * 0.8)
g2.add_color_stop_rgba(0, *G_LIGHT); g2.add_color_stop_rgba(1, *G_MID)
c.arc(cx, cy, R * 0.80, 0, 2 * math.pi); c.set_source(g2); c.fill()
# 윗부분 하이라이트
c.save(); c.arc(cx, cy, R * 0.80, 0, 2 * math.pi); c.clip()
hl = cairo.LinearGradient(0, cy - R, 0, cy); hl.add_color_stop_rgba(0, 1, 1, 1, 0.16); hl.add_color_stop_rgba(1, 1, 1, 1, 0)
c.rectangle(0, 0, S, cy); c.set_source(hl); c.fill(); c.restore()

k = 1.06 if SMALL else 1.0           # 그림 배율
oy = S * 0.06 if SMALL else 0        # 작은 아이콘은 그림을 아래로

def T(x, y): return cx + (x - cx) * k, cy + (y - cy) * k + oy

# ── 스프레드시트 종이 ──
if MODE == "tiny":
    tsz = S * 0.50
    tx0, ty0 = cx - tsz / 2 - S * 0.012, cy - tsz / 2 - S * 0.012
    rrect(tx0 + S * 0.03, ty0 + S * 0.03, tsz, tsz, S * 0.09); c.set_source_rgba(*INK); c.fill()
    rrect(tx0, ty0, tsz, tsz, S * 0.09); c.set_source_rgba(1, 1, 1, 1); c.fill_preserve()
    c.set_source_rgba(*INK); c.set_line_width(S * 0.035); c.stroke()
    c.select_font_face("Liberation Serif", cairo.FONT_SLANT_NORMAL, cairo.FONT_WEIGHT_BOLD); c.set_font_size(tsz * 0.8)
    xb, yb, ew, eh, xa, ya = c.text_extents("V"); c.move_to(tx0 + tsz / 2 - ew / 2 - xb, ty0 + tsz / 2 - eh / 2 - yb); c.show_text("V")
    surf.write_to_png(OUT); print(OUT); sys.exit()
c.save()
px, py = T(S * 0.45, S * 0.23)
c.translate(px, py); c.rotate(math.radians(7))
pw, ph = S * 0.34 * k, S * 0.42 * k
rrect(S * 0.012, S * 0.016, pw, ph, S * 0.03); c.set_source_rgba(0, 0, 0, 0.22); c.fill()
rrect(0, 0, pw, ph, S * 0.03); c.set_source_rgba(*rgb('fbfaf6')); c.fill_preserve()
c.set_source_rgba(*INK); c.set_line_width(S * 0.012); c.stroke()
# 머리 행
rrect(S * 0.03 * k, S * 0.05 * k, pw - S * 0.06 * k, S * 0.06 * k, S * 0.012); c.set_source_rgba(*rgb('1f9a5c')); c.fill()
# 격자
c.set_source_rgba(*rgb('c9cdd1')); c.set_line_width(S * 0.006)
x0, x1 = S * 0.03 * k, pw - S * 0.03 * k
for i in range(5):
    yy = S * (0.15 + i * 0.055) * k
    c.move_to(x0, yy); c.line_to(x1, yy); c.stroke()
for fx in (0.38, 0.68):
    xx = pw * fx
    c.move_to(xx, S * 0.11 * k); c.line_to(xx, S * 0.37 * k); c.stroke()
# 채워진 칸
c.set_source_rgba(*rgb('cfe9d9'))
c.rectangle(pw * 0.38 + 2, S * 0.205 * k + 2, pw * 0.30 - 4, S * 0.055 * k - 4); c.fill()
# 번개
bx, by, bs = pw * 0.80, S * 0.075 * k, S * 0.05 * k
c.restore()

# 번개 (종이 오른쪽 위, 노란색)
c.save()
lx, ly = T(S * 0.73, S * 0.26)
c.translate(lx, ly); c.rotate(math.radians(7)); sc = S * 0.0011 * k
pts = [(10, -50), (-22, 6), (2, 6), (-10, 52), (26, -10), (2, -10), (16, -50)]
c.move_to(pts[0][0] * sc, pts[0][1] * sc)
for x, y in pts[1:]: c.line_to(x * sc, y * sc)
c.close_path(); c.set_source_rgba(*rgb('ffc83d')); c.fill_preserve()
c.set_source_rgba(*rgb('d99a00')); c.set_line_width(S * 0.004); c.stroke()
c.restore()

# ── V 타일 (노션 느낌: 흰 바탕 + 굵은 검은 테두리 + 진한 그림자) ──
tx, ty = T(S * 0.20, S * 0.34)
ts = S * 0.27 * k
rrect(tx + S * 0.022 * k, ty + S * 0.022 * k, ts, ts, S * 0.05 * k); c.set_source_rgba(*INK); c.fill()
rrect(tx, ty, ts, ts, S * 0.05 * k); c.set_source_rgba(1, 1, 1, 1); c.fill_preserve()
c.set_source_rgba(*INK); c.set_line_width(S * 0.016 * k); c.stroke()
c.select_font_face("Liberation Serif", cairo.FONT_SLANT_NORMAL, cairo.FONT_WEIGHT_BOLD)
c.set_font_size(ts * 0.78)
xb, yb, ew, eh, xa, ya = c.text_extents("V")
c.move_to(tx + ts / 2 - ew / 2 - xb, ty + ts / 2 - eh / 2 - yb)
c.set_source_rgba(*INK); c.show_text("V")

# ── 펜 ──
c.save()
ex, ey = T(S * 0.71, S * 0.57)
c.translate(ex, ey); c.rotate(math.radians(-58)); L, Wd = S * 0.24 * k, S * 0.042 * k
rrect(-L / 2 + S * 0.01, -Wd / 2 + S * 0.012, L, Wd, Wd / 2); c.set_source_rgba(0, 0, 0, 0.22); c.fill()
rrect(-L / 2, -Wd / 2, L, Wd, Wd / 2); c.set_source_rgba(*INK); c.fill()
c.rectangle(-L / 2 + L * 0.62, -Wd / 2, L * 0.06, Wd); c.set_source_rgba(*rgb('c8ccd0')); c.fill()
# 펜촉
c.move_to(-L / 2 + Wd * 0.15, -Wd / 2); c.line_to(-L / 2 - Wd * 0.9, 0); c.line_to(-L / 2 + Wd * 0.15, Wd / 2); c.close_path()
c.set_source_rgba(*rgb('e9ecef')); c.fill_preserve(); c.set_source_rgba(*INK); c.set_line_width(S * 0.006); c.stroke()
c.arc(-L / 2 - Wd * 0.75, 0, Wd * 0.12, 0, 2 * math.pi); c.set_source_rgba(*INK); c.fill()
c.restore()

# ── 이름 띠 ──
if not SMALL:
    c.select_font_face("NanumSquareRound", cairo.FONT_SLANT_NORMAL, cairo.FONT_WEIGHT_BOLD)
    c.set_font_size(S * 0.082)
    xb, yb, ew, eh, xa, ya = c.text_extents(LABEL)
    bw, bh = max(S * 0.42, xa + S * 0.12), S * 0.13
    bx, by = cx - bw / 2, S * 0.735
    rrect(bx, by + S * 0.008, bw, bh, bh / 2); c.set_source_rgba(0, 0, 0, 0.22); c.fill()
    rrect(bx, by, bw, bh, bh / 2); c.set_source_rgba(1, 1, 1, 1); c.fill_preserve()
    c.set_source_rgba(*G_DARK); c.set_line_width(S * 0.012); c.stroke()
    c.move_to(cx - xa / 2, by + bh / 2 - eh / 2 - yb)
    c.set_source_rgba(*rgb('16352a')); c.show_text(LABEL)

surf.write_to_png(OUT)
print(OUT)
