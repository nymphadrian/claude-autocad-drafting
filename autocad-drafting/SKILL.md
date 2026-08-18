---
name: autocad-drafting
description: >
  AutoCAD로 제작도면·구조도면(DWG)을 그릴 때 사용. "오토캐드로 그려줘", "DWG로 도면
  만들어", "캐드 도면" 요청 시 반드시 이 규칙을 따른다. pywin32 COM으로 AutoCAD를 직접
  제어하며(MCP 서버 불필요), KS 제도 관례(레이어·선굵기·문자높이·치수·배치·A판형 도곽)를
  코드로 강제한다. 실무 납품 도면에서 추출한 규칙.
---

# AutoCAD 제도 스킬 (COM 직접 제어)

## 요구사항

- Windows + **정품 AutoCAD** (COM 지원 버전에서 확인됨). **AutoCAD LT는 COM 미지원이라 불가.**
- Python 3 + `pywin32` + `pyautogui`
- 한글 문자는 Malgun Gothic 전제 — 다른 언어권은 `SetFont` 부분만 교체하면 됨.

## 제1원칙 — 도면은 읽는 사람의 작업 지시서다

도면은 그리는 사람의 자료가 아니다. "이 도면을 받은 사람(제작자·시공자)이 물건을
만들기 위해 꼭 알아야 하는 정보"만 쓴다.

- **주기(NOTES)는 3~5줄.** 재질·두께·수량, 특수 가공 지시(현물 전사 등), 공차·마감만.
- **금지**: 설계 근거, 내부 진행상태("~확인 필요"), 기준 출처(KS B ISO …), 조달·구매
  정보, 프로젝트 메모. → 검토서·체크리스트에 쓴다.
- **홀 규격은 콜아웃(지시선)으로 해당 홀에 직접**: `4-Ø30 관통`, `2-Ø17 관통 (현물 전사)`.
  수량-규격 형식. 주기에 늘어놓지 않는다.
- **단면 형상의 상세(카운터보어 깊이 등)는 그 단면도에** 붙인다. 평면에는 관통 정보만.
- **뷰 제목은 이름만**: "하 판 LOWER". 설명·규격을 제목에 붙이지 않는다.
- 참고 치수는 괄호: `dim.TextOverride = '(70)'`.

## 제2원칙 — 배치와 여백

잘 그린 도면은 시트의 60~75%만 쓰고 나머지는 여백이다. 콘텐츠가 도곽에 닿으면 실패.

- **시트 선택**: 뷰(치수·콜아웃 포함 외곽)가 A3에 안 들어가면 **척도를 줄이지 말고
  시트를 키운다(A3→A2→A1) 또는 부재별로 시트를 나눈다**(제작도 관례). 표준 척도
  {1,2,2.5,5,10…} 유지.
- **여백**: 뷰 외곽(주석 포함) ↔ 도곽 ≥ 15mm(출력 기준), 뷰 사이 ≥ 20mm.
- **콜아웃은 빈 공간으로**: 지시선·문자가 다른 홀·중심선·치수와 교차하는지 배치 전에
  좌표로 확인한다. 오른쪽 끝 뷰는 왼쪽 인출도 고려.
- **뷰 제목 형식**: 뷰 아래 중앙, 자간 벌림 + 밑줄 (`하 판  LOWER`, `A - A`).
  척도가 뷰마다 다르면 제목 아래 `S = 1:n` 추가.
- **표제란 = 오른쪽 세로 스트립** (학교시설·건축도면 표준 양식, 폭 50mm×S, 도곽 우변에
  전체 높이로 부착). 칸 구성 위→아래 (print mm, NOTE가 나머지 흡수):
  발주기관(30) / 프로젝트명(25) / 서명표 작성·검토·승인 3행(30) / **NOTE(주기가 여기 들어감)** /
  REV.(20) / 설계단계 "제 작 도"(15) / SCALE·DATE(15) / **도면명 크게**(30) / 도번(15) / 설계사명(25).
  주기(NOTES)는 본문이 아니라 이 NOTE 칸에 쓴다 — 칸 폭에 맞게 짧은 줄로 나눔.
- **문자 폭은 추정하지 말고 실측**: `AddText` 후 `GetBoundingBox`로 재고, 칸 폭 초과 시
  `Height`를 비례 축소 후 `InsertionPoint`로 재배치(중앙정렬). Malgun 한글 실폭 ≈ 1.35×높이라
  추정만으로는 반드시 넘친다.

```python
def fit_text(x, y, text, h, maxw, center_x=None):
    tx = C(ms.AddText, text, pt(x, y), h)
    mn, mx = C(tx.GetBoundingBox)
    w = mx[0] - mn[0]
    if w > maxw:
        C(setattr, tx, 'Height', h * maxw / w * 0.97)
        mn, mx = C(tx.GetBoundingBox); w = mx[0] - mn[0]
    if center_x is not None:
        C(setattr, tx, 'InsertionPoint', pt(center_x - w / 2, y))
    return tx
```

- 부재 여러 개면 **부재목록 표**(마크/명칭/단면/길이/수량) + 원형 마크 벌룬 사용.
- 절단선: 절단 위치 양끝에 화살표(투상 방향)+문자만 판 밖에 표시(판을 가로지르는 선은
  생략 가능). 단면 라벨 `A-A`. 단면과 평면의 대응은 **구멍 중심선을 평면에서 단면까지
  내려(투상 정렬선)** 보여줄 수 있다.

## 주석 크기 — 출력 기준 × 척도(S)

모델공간 1:1(mm). 모든 주석은 "출력 크기 × S". 임의 크기 금지.

| 항목 | 출력(mm) | 모델 |
|---|---|---|
| 치수 문자 DIMTXT | 2.5 | DIMSCALE로 자동 |
| 주기·콜아웃·표제란 | 3.5 | 3.5·S |
| 뷰 제목·부재 라벨 | 5.0 | 5.0·S |
| 도면 제목 | 7.0 | 7.0·S |

도곽 = 판형(mm) × S. A3=420×297, A2=594×420, A1=841×594.

## 레이어 (색깔별 선굵기 관례)

| 레이어 | 색(ACI) | 선종류 | 굵기 | 용도 |
|---|---|---|---|---|
| OUT | 7 흰 | Continuous | 0.50 | 외형선·절단선 화살표 |
| CEN | 1 빨강 | CENTER | 0.18 | 중심선(원 밖 3mm·S 연장)·투상 정렬선 |
| HID | 2 노랑 | HIDDEN | 0.25 | 숨은선 |
| DIM | 3 초록 | Continuous | 0.18 | 치수·지시선 |
| TXT | 4 하늘 | Continuous | 0.18 | 문자·주기·제목 밑줄 |
| HAT | 8 회색 | Continuous | 0.13 | 해치(ANSI31, PatternScale=S) |
| TTL | 7 흰 | Continuous | 0.50 | 도곽·표제란 |

레이어 0에 그리지 않는다. `doc.Linetypes.Load('CENTER','acadiso.lin')` (try/except),
`LTSCALE = S`.

## 문자·치수 스타일

```python
doc.TextStyles.Item('Standard').SetFont('Malgun Gothic', False, False, 129, 34)
for var, val in [('DIMSCALE',S),('DIMTXT',2.5),('DIMASZ',2.5),('DIMEXO',1.0),
                 ('DIMEXE',1.25),('DIMGAP',1.0),('DIMDEC',0),('DIMZIN',8),
                 ('DIMTAD',1),('DIMTIH',0),('DIMTOH',0),('LTSCALE',S)]:
    doc.SetVariable(var, val)
```

DIMTAD=1(문자 치수선 위)·DIMTIH/TOH=0(치수선 방향 정렬) = KS식.
치수선 이격: 부재에서 10mm·S, 누진 단마다 8mm·S. 세로 치수는 `math.pi/2`.

## COM 연결과 함정 (전부 실전 검증 — 그대로 따를 것)

```python
import math, time, pythoncom, win32com.client
from win32com.client import VARIANT
VT = pythoncom.VT_ARRAY | pythoncom.VT_R8
def pt(x, y, z=0.0):  # 좌표는 반드시 VARIANT
    return VARIANT(VT, (float(x), float(y), float(z)))
def flat(*xy):        # LWPolyline용
    return VARIANT(VT, tuple(float(v) for v in xy))

def C(fn, *args):     # 모든 COM 호출을 이 재시도 래퍼로 감싼다
    for _ in range(60):
        try:
            return fn(*args)
        except pythoncom.com_error as e:
            if e.args and e.args[0] == -2147418111:  # 바쁨: 호출 거부
                time.sleep(0.3); continue
            raise
        except AttributeError:  # 바쁠 때 dynamic dispatch도 이렇게 실패함
            time.sleep(0.3)
    return fn(*args)

acad = win32com.client.GetActiveObject('AutoCAD.Application')  # 꺼져 있으면 Dispatch
```

- `pythoncom.IID_IMessageFilter` 없음 — 위 래퍼가 유일한 방법.
- `acad.Documents` 순회·`.Count` 불가 — `acad.ActiveDocument`만. 새 문서 생성 직후 재시도 필요.
- `doc.SendCommand` 없음(dynamic dispatch) — 쓰지 말 것.
- 명령행에 미완료 명령이 걸리면 모든 호출 거부 → 창 포커스 후 `pyautogui.press('esc')` 2회.
- **줌 API(ZoomExtents/ZoomWindow/ActiveViewport) 전부 불안정** — 최종 뷰 맞춤은 키보드로:
  포커스 → `pyautogui.typewrite('zoom\n')` → `typewrite('e\n')` → 2.5초 대기.
- **UCS 아이콘(X/Y축 표시)은 끈다**: 키보드 `ucsicon` → `off`. 도면 캡처·납품 화면에 거슬림.
- 다른 DWG를 참고용으로 열었으면 작업 전에 `Close(False)` — 활성 문서가 바뀌면 이후 호출이 엉뚱한 문서에 간다.
- 같은 이름 DWG가 열려 있으면 SaveAs 잠김 → 먼저 `doc.Close(False)`.
- 해치: `ms.AddHatch(0,'ANSI31',True)` + Append{Outer,Inner}Loop에
  `VARIANT(VT_ARRAY|VT_DISPATCH, (poly,))` + `Evaluate()`. 카운터보어는 계단형 폐합
  폴리라인 하나로 내부 루프를 만든다.

## 3D 모델에서 2D 도면 이관 (Fusion 360 → AutoCAD)

정투상 뷰를 손으로 다시 그리지 말 것 — 모델 형상을 그대로 뽑아 옮긴다.

1. Fusion에서 기준평면(XY/XZ/YZ)에 스케치를 만들고 대상 body를 투상 → DXF 저장

```python
sk = root.sketches.add(root.xYConstructionPlane)
for b in bodies:
    sk.project(b)          # 외형 부품만. 내부 기구까지 넣으면 뭉갠다
sk.saveAsDXF(path)
```

2. DXF를 파싱해 좌표변환 후 AutoCAD COM으로 재작도(LWPOLYLINE+bulge / CIRCLE / ARC).
3. 제3각법 배치 변환: `FRONT (x, -y)` / `TOP (x, y+ΔY)` / `RIGHT (y+ΔX, -x)`.

**함정 (전부 실전에서 겪음)**

- **Fusion 도면 API(`adsk.drawing`)는 PDF만 내보낸다** — DWG/DXF 직수출 없음. 그래서 위 경로를 쓴다.
- ⚠**`sketch.project()`는 edge만 투상한다 — 곡면 실루엣은 빠진다.** 굽은 관·구면의 정점은
  모서리가 없어 누락된다(실제로 굽은 Ø10 손잡이 정점 5mm가 사라짐).
  → **투상 결과의 extents를 모델 bounding box와 반드시 대조**하고, 빠진 실루엣은 호로 보완할 것.
- **은선 처리(HLR)가 없다** — 모든 edge가 실선으로 나온다. 내부 기구는 빼고 외형만 투상하고,
  뺀 것은 NOTE에 "내부 상세는 3D 모델을 따른다"로 명시한다.
- 좌표계를 미러링하는 뷰(FRONT·RIGHT)는 **bulge 부호를 뒤집어야**(det = -1) 원호 방향이 맞는다.
- DXF 단위는 문서 단위를 따른다 — 스케일을 가정하지 말고 extents를 실제 치수와 대조해 확인할 것.
- xref 조립체(f3z)는 로컬 임포트가 막힌다("local file containing external references")
  → `DataFolder.uploadFile()`로 클라우드 업로드가 유일한 경로.

## 검증 (필수)

1. 전체 1장 + **구역별 확대 캡처로 치수 문자를 실제로 읽어** 원본 수치와 대조.
   안 읽히는 배율로 검증을 끝내지 말 것.
2. 캡처: `win32gui.FindWindow(None, acad.Caption)` → `ShowWindow(SW_MAXIMIZE)` →
   `SetForegroundWindow`(실패 시 `press('alt')` 후 재시도) → `pyautogui.screenshot()`.
3. 겹침 점검: 콜아웃/치수/제목이 서로·홀·중심선·도곽과 겹치는지 확대해서 확인.

## 치수 값 원칙

도면·문서에서 확정된 값만. 미확정 값은 넘겨짚지 말고 묻거나, 내부 문서에 "확인 필요"로
남긴다(도면에는 쓰지 않는다). 규격 유도값(통과홀 지름 등)은 내부 기록에 출처를 남긴다.
