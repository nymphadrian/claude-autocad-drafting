# -*- coding: utf-8 -*-
"""autocad-drafting 스킬 데모 — 가상의 '데모 플레이트' 제작도 1장을 그린다.

스킬 규칙 풀세트 시연: 레이어/치수 스타일, 콜아웃, 절단 화살표(A-A),
투상 정렬 중심선(평면→단면), 해치 단면(카운터보어), 뷰 제목(밑줄),
오른쪽 세로 표제란(fit_text 자동 축소), UCSICON off, ZOOM E, 스크린샷.

요구: Windows + 정품 AutoCAD 실행 가능 + pywin32 + pyautogui.
사용: python draw_example.py [screenshot.png]
"""
import math
import os
import sys
import tempfile
import time

import pythoncom
import win32com.client
from win32com.client import VARIANT

VT = pythoncom.VT_ARRAY | pythoncom.VT_R8


def pt(x, y, z=0.0):
    return VARIANT(VT, (float(x), float(y), float(z)))


def flat(*xy):
    return VARIANT(VT, tuple(float(v) for v in xy))


def C(fn, *args):  # retry wrapper: AutoCAD busy -> RPC_E_CALL_REJECTED / AttributeError
    for _ in range(60):
        try:
            return fn(*args)
        except pythoncom.com_error as e:
            if e.args and e.args[0] == -2147418111:
                time.sleep(0.3)
                continue
            raise
        except AttributeError:
            time.sleep(0.3)
    return fn(*args)


try:
    acad = win32com.client.GetActiveObject('AutoCAD.Application')
except Exception:
    acad = win32com.client.Dispatch('AutoCAD.Application')
acad.Visible = True

for _ in range(8):  # close stale demo/junk docs (file lock, active-doc confusion)
    try:
        d = acad.ActiveDocument
        if d.Name.startswith(('autocad_skill_demo', 'Drawing')):
            d.Close(False)
            time.sleep(1.2)
            continue
    except Exception:
        pass
    break

doc = C(lambda: acad.Documents.Add())
ms = C(lambda: doc.ModelSpace)
C(lambda: doc.Name)

# ---- scale & styles -------------------------------------------------------
S = 2.0  # plot 1:2 on A3
H_NOTE, H_LABEL = 3.5 * S, 5.0 * S
D1, D2 = 10 * S, 18 * S

C(lambda: doc.TextStyles.Item('Standard').SetFont('Malgun Gothic', False, False, 129, 34))
for lt in ('CENTER', 'HIDDEN'):
    try:
        C(doc.Linetypes.Load, lt, 'acadiso.lin')
    except Exception:
        pass
for name, color, lt, lw in [('OUT', 7, 'Continuous', 50), ('CEN', 1, 'CENTER', 18),
                            ('HID', 2, 'HIDDEN', 25), ('DIM', 3, 'Continuous', 18),
                            ('TXT', 4, 'Continuous', 18), ('HAT', 8, 'Continuous', 13),
                            ('TTL', 7, 'Continuous', 50)]:
    ly = C(doc.Layers.Add, name)
    C(setattr, ly, 'color', color)
    C(setattr, ly, 'Linetype', lt)
    C(setattr, ly, 'Lineweight', lw)
for var, val in [('DIMSCALE', S), ('DIMTXT', 2.5), ('DIMASZ', 2.5), ('DIMEXO', 1.0),
                 ('DIMEXE', 1.25), ('DIMGAP', 1.0), ('DIMDEC', 0), ('DIMZIN', 8),
                 ('DIMTAD', 1), ('DIMTIH', 0), ('DIMTOH', 0), ('LTSCALE', S)]:
    C(doc.SetVariable, var, val)


def layer(name):
    C(setattr, doc, 'ActiveLayer', C(doc.Layers.Item, name))


def dim(p1, p2, ploc, rot=0.0):
    return C(ms.AddDimRotated, p1, p2, ploc, rot)


def poly(*xy):
    p = C(ms.AddLightWeightPolyline, flat(*xy))
    C(setattr, p, 'Closed', True)
    return p


def est_w(text, h):  # fallback width estimate (CJK ~1.35em, ascii ~0.55em)
    return sum(1.35 * h if ord(ch) > 127 else 0.55 * h for ch in text)


def vtitle(cx, y, text):  # underlined view title
    layer('TXT')
    w = est_w(text, H_LABEL)
    C(ms.AddText, text, pt(cx - w / 2, y), H_LABEL)
    C(ms.AddLine, pt(cx - w / 2 - 4, y - 4), pt(cx + w / 2 + 4, y - 4))


def callout(x, y, ex, ey, lines):  # manual leader with horizontal stub
    layer('DIM')
    C(ms.AddLine, pt(x, y), pt(ex, ey))
    sx = ex + 18
    C(ms.AddLine, pt(ex, ey), pt(sx, ey))
    layer('TXT')
    for i, ln in enumerate(lines):
        C(ms.AddText, ln, pt(sx + 2, ey + 1.5 - i * (H_NOTE + 3)), H_NOTE)


# ---- demo part geometry (fictional) --------------------------------------
W, H, T = 300.0, 200.0, 15.0        # plate
AX = AY = 40.0                      # corner-hole edge distance
RA = 9.0                            # corner holes Ø18
RB, RCB, CB_D = 13.0, 20.0, 8.0     # center Ø26 + C-BORE Ø40 x 8
CY = H / 2
SEC_Y1, SEC_Y0 = -70.0, -70.0 - T
TTL_BAND = (-48.0, -26.0)           # view-title band: break projection lines here

layer('OUT')
poly(0, 0, W, 0, W, H, 0, H)
a_pts = [(AX, AY), (W - AX, AY), (AX, H - AY), (W - AX, H - AY)]
for x, y in a_pts:
    C(ms.AddCircle, pt(x, y), RA)
C(ms.AddCircle, pt(W / 2, CY), RB)
C(ms.AddCircle, pt(W / 2, CY), RCB)

layer('CEN')
for x, y in a_pts:
    ext = RA + 3 * S
    C(ms.AddLine, pt(x - ext, y), pt(x + ext, y))
    if y == AY:  # bottom row: projection line down into the section
        C(ms.AddLine, pt(x, y + ext), pt(x, SEC_Y0 - 3 * S))
    else:
        C(ms.AddLine, pt(x, y - ext), pt(x, y + ext))
ext = RCB + 3 * S
C(ms.AddLine, pt(W / 2 - ext, CY), pt(W / 2 + ext, CY))
C(ms.AddLine, pt(W / 2, CY + ext), pt(W / 2, TTL_BAND[1]))   # break at view title
C(ms.AddLine, pt(W / 2, TTL_BAND[0]), pt(W / 2, SEC_Y0 - 3 * S))

# cut marks A-A (arrows outside the plate only)
layer('CEN')
C(ms.AddLine, pt(-6 * S, CY), pt(0, CY))
C(ms.AddLine, pt(W, CY), pt(W + 6 * S, CY))
layer('OUT')
for x in (-6 * S, W + 6 * S):
    C(ms.AddLine, pt(x, CY), pt(x, CY - 5 * S))
    C(ms.AddLine, pt(x, CY - 5 * S), pt(x - 1.2 * S, CY - 3 * S))
    C(ms.AddLine, pt(x, CY - 5 * S), pt(x + 1.2 * S, CY - 3 * S))
layer('TXT')
for x in (-6 * S, W + 6 * S):
    C(ms.AddText, 'A', pt(x - 1.8 * S, CY - 5 * S - H_NOTE - 2 * S), H_NOTE)

# dims
layer('DIM')
xs = [0, AX, W - AX, W]
for a, b in zip(xs, xs[1:]):
    dim(pt(a, H), pt(b, H), pt(0, H + D1))
dim(pt(0, H), pt(W, H), pt(0, H + D2))
ys = [0, AY, H - AY, H]
for a, b in zip(ys, ys[1:]):
    dim(pt(0, a), pt(0, b), pt(-D1, 0), math.pi / 2)
dim(pt(0, 0), pt(0, H), pt(-D2, 0), math.pi / 2)

# hole callouts
tlx, tly = a_pts[2]
callout(tlx + RA * 0.7, tly - RA * 0.7, tlx + 45, tly - 40, ['4-Ø18 관통'])
callout(W / 2 + RCB * 0.7, CY + RCB * 0.7, W / 2 + 55, CY + 45, ['Ø26 관통'])

vtitle(W / 2, -40, '플레이트 PLATE')

# ---- section A-A (all holes projected) -----------------------------------
layer('OUT')
fr = poly(0, SEC_Y0, W, SEC_Y0, W, SEC_Y1, 0, SEC_Y1)
inner = []
for hx in (AX, W - AX):
    inner.append(poly(hx - RA, SEC_Y0, hx + RA, SEC_Y0, hx + RA, SEC_Y1, hx - RA, SEC_Y1))
hx = W / 2
inner.append(poly(hx - RB, SEC_Y0, hx + RB, SEC_Y0, hx + RB, SEC_Y1 - CB_D, hx + RCB, SEC_Y1 - CB_D,
                  hx + RCB, SEC_Y1, hx - RCB, SEC_Y1, hx - RCB, SEC_Y1 - CB_D, hx - RB, SEC_Y1 - CB_D))
layer('HAT')
hatch = C(ms.AddHatch, 0, 'ANSI31', True)
C(setattr, hatch, 'PatternScale', S)
C(hatch.AppendOuterLoop, VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, (fr,)))
for hp in inner:
    C(hatch.AppendInnerLoop, VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, (hp,)))
C(hatch.Evaluate)
layer('DIM')
dim(pt(W, SEC_Y0), pt(W, SEC_Y1), pt(W + D1, 0), math.pi / 2)
callout(hx + 8, SEC_Y1 - 6, hx + 60, SEC_Y1 - 40, ['C-BORE Ø40 깊이 8'])
vtitle(W / 2, SEC_Y0 - 14 - H_LABEL, 'A - A')

# ---- A3 frame + right vertical title strip -------------------------------
layer('TTL')
FX0, FY0 = -240.0, -234.0
FW, FH = 420 * S, 297 * S
poly(FX0, FY0, FX0 + FW, FY0, FX0 + FW, FY0 + FH, FX0, FY0 + FH)

SX1 = FX0 + FW
SX0 = SX1 - 50 * S
poly(SX0, FY0, SX1, FY0, SX1, FY0 + FH, SX0, FY0 + FH)
spad = 3 * S
STRIP_MAXW = 50 * S - 2 * spad


def fit_text(x, y, text, h, maxw=STRIP_MAXW, center_x=None):
    layer('TXT')
    tx = C(ms.AddText, text, pt(x, y), h)
    try:
        mn, mx = C(tx.GetBoundingBox)
        w = mx[0] - mn[0]
        if w > maxw:
            C(setattr, tx, 'Height', h * maxw / w * 0.97)
            mn, mx = C(tx.GetBoundingBox)
            w = mx[0] - mn[0]
        if center_x is not None:
            C(setattr, tx, 'InsertionPoint', pt(center_x - w / 2, y))
    except Exception as e:
        print('fit skip:', e)
    return tx


def cell_text(yc, text, h):
    fit_text(SX0 + spad, yc - h / 2, text, h, center_x=(SX0 + SX1) / 2)


cells = [('client', 30), ('project', 25), ('sign', 30), ('note', None), ('rev', 20),
         ('stage', 15), ('scale', 15), ('title', 30), ('dwgno', 15), ('firm', 25)]
fixed = sum(h for _, h in cells if h) * S
note_h = FH - fixed
ys_map = {}
y = FY0 + FH
for name, h in cells:
    hh = note_h if h is None else h * S
    ys_map[name] = (y - hh, y)
    y -= hh
    layer('TTL')
    C(ms.AddLine, pt(SX0, y), pt(SX1, y))

b, t = ys_map['client']
cell_text(t - 12, '(주)발주사명', H_NOTE * 1.2)
cell_text(t - 30, '부서·연구실명', H_NOTE * 0.9)
b, t = ys_map['project']
cell_text(t - 14, '프로젝트명', H_NOTE)
cell_text(t - 30, '데모 플레이트 제작', H_NOTE)
b, t = ys_map['sign']
rh = (t - b) / 3
layer('TTL')
C(ms.AddLine, pt(SX0 + 32, b), pt(SX0 + 32, t))
for i, (role, who) in enumerate([('작성', '홍길동'), ('검토', ''), ('승인', '')]):
    yy = t - rh * (i + 1)
    if i < 2:
        C(ms.AddLine, pt(SX0, yy), pt(SX1, yy))
    layer('TXT')
    C(ms.AddText, role, pt(SX0 + spad, yy + rh / 2 - H_NOTE / 2), H_NOTE)
    if who:
        C(ms.AddText, who, pt(SX0 + 40, yy + rh / 2 - H_NOTE / 2), H_NOTE)
    layer('TTL')
b, t = ys_map['note']
layer('TXT')
C(ms.AddText, 'NOTE', pt(SX0 + spad, t - 8 - H_NOTE), H_NOTE)
for i, ln in enumerate(['1. 재질 SS275, t15.',
                        '2. 모든 홀 관통.',
                        '3. 버 제거. 미표기',
                        '   공차 KS 보통급.']):
    fit_text(SX0 + spad, t - 8 - H_NOTE - 14 - i * (H_NOTE + 4), ln, H_NOTE * 0.95)
b, t = ys_map['rev']
fit_text(SX0 + spad, t - 6 - H_NOTE, 'REV.', H_NOTE * 0.9)
fit_text(SX0 + spad, b + 4, 'v1  2026-08-08  최초 작성', H_NOTE * 0.85)
b, t = ys_map['stage']
cell_text((b + t) / 2, '제  작  도', H_NOTE * 1.2)
b, t = ys_map['scale']
cell_text(t - 10, 'SCALE 1:2 (A3) · mm', H_NOTE * 0.9)
cell_text(b + 8, 'DATE 2026-08-08', H_NOTE * 0.9)
b, t = ys_map['title']
cell_text((b + t) / 2, '데모 플레이트', H_LABEL)
b, t = ys_map['dwgno']
cell_text((b + t) / 2, 'EX-P01 (v1)', H_NOTE)
b, t = ys_map['firm']
cell_text((b + t) / 2, '(주)설계사명', H_NOTE * 1.1)

# ---- save & verify --------------------------------------------------------
out_dwg = os.path.join(tempfile.gettempdir(), 'autocad_skill_demo.dwg')
if os.path.exists(out_dwg):
    os.remove(out_dwg)
C(doc.SaveAs, out_dwg)
print('saved:', out_dwg)

time.sleep(1.0)
import win32con
import win32gui
import pyautogui

hwnd = win32gui.FindWindow(None, C(lambda: acad.Caption))
if hwnd:
    win32gui.ShowWindow(hwnd, win32con.SW_MAXIMIZE)
    try:
        win32gui.SetForegroundWindow(hwnd)
    except Exception:
        pyautogui.press('alt')
        win32gui.SetForegroundWindow(hwnd)
    time.sleep(1.0)
    pyautogui.press('esc')
    pyautogui.press('esc')
    time.sleep(0.4)
    pyautogui.typewrite('ucsicon\n', interval=0.06)
    time.sleep(0.4)
    pyautogui.typewrite('off\n', interval=0.06)
    time.sleep(0.4)
    pyautogui.typewrite('zoom\n', interval=0.06)
    time.sleep(0.5)
    pyautogui.typewrite('e\n', interval=0.06)
    time.sleep(2.5)
    shot = sys.argv[1] if len(sys.argv) > 1 else 'demo.png'
    pyautogui.screenshot().save(shot)
    print('screenshot:', shot)
