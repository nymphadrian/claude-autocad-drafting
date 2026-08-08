# claude-autocad-drafting

Claude Code용 **AutoCAD 제도 스킬**. MCP 서버 없이 pywin32 COM으로 AutoCAD를 직접
제어해서, KS 제도 관례(레이어·선굵기·문자높이·치수 스타일·배치·A판형 도곽·세로 표제란)를
지키는 제작도면(DWG)을 그리게 합니다. 실무 납품 도면에서 추출한 규칙 기반입니다.

*A Claude Code skill that drives full AutoCAD directly over COM (no MCP server) and
enforces Korean (KS) drafting conventions — layers, line weights, annotation sizes,
dimension style, sheet layout, and the vertical title strip. Skill text is in Korean.*

![데모 도면](docs/demo.png)

위 도면은 `examples/draw_example.py`가 그린 것입니다 — 치수·콜아웃·절단 화살표(A-A)·
투상 정렬 중심선·해치 단면(카운터보어)·밑줄 뷰 제목·세로 표제란까지 전부 코드로 생성.

## 뭐가 들어있나

- **제1원칙** — 도면은 읽는 사람(제작자)의 작업 지시서: 주기 3~5줄 제한, 설계 근거·내부
  메모 금지, 홀 규격은 콜아웃으로, 단면 상세는 단면에.
- **배치·여백 규칙** — 시트의 60~75%만 사용, 안 들어가면 척도를 줄이지 말고 시트를
  키우거나 나눔, 뷰·도곽 최소 간격.
- **오른쪽 세로 표제란** — 발주기관/프로젝트/서명/NOTE/REV/단계/축척/도면명/도번/설계사
  칸 구성(치수 포함), 문자 폭 실측(`GetBoundingBox`) 기반 자동 축소.
- **주석 크기 체계** — 모델공간 1:1, 모든 문자·치수는 "출력 크기 × 척도"로 통일.
- **레이어 표준** — 색깔별 선굵기 관례 7개 레이어.
- **COM 함정 모음** — 전부 실전에서 겪고 검증한 것: 바쁨 거부(RPC_E_CALL_REJECTED)
  재시도 래퍼, 줌 API 불안정 → 키보드 폴백, 해치 루프, UCSICON off, 문서 잠금 등.
- **검증 절차** — 확대 캡처로 치수 문자를 실제로 읽어 대조.

## 요구사항

- Windows + **정품 AutoCAD** (AutoCAD 2027에서 검증. **LT는 COM 미지원이라 불가**)
- Python 3 + `pywin32` + `pyautogui`
- [Claude Code](https://claude.com/claude-code)
- 한글 문자는 Malgun Gothic 전제 — 타 언어권은 SKILL.md의 `SetFont` 한 줄만 교체

## 설치

```
git clone https://github.com/nymphadrian/claude-autocad-drafting
```

`autocad-drafting/` 폴더를 통째로 `~/.claude/skills/`에 복사:

```
cp -r claude-autocad-drafting/autocad-drafting ~/.claude/skills/
```

## 사용

AutoCAD를 켜두고 Claude Code에서:

> "오토캐드로 베이스플레이트 제작도 그려줘. 400×250 t20, 모서리에서 50 위치에 M28용 Ø30 관통홀 4개."

스킬이 자동으로 로드되어 위 규칙대로 그립니다. 스킬 없이 직접 돌려보려면:

```
python examples/draw_example.py
```

## 한계

- Windows 전용 (COM). AutoCAD LT 불가.
- 스크린샷 검증은 화면 포커스를 잠깐 가져갑니다 (pyautogui).
- 문자 폭 실측·재시도 래퍼 등은 AutoCAD 2027 + pywin32 기준 — 다른 버전에서는
  일부 상수(폰트 폭 비율 등) 조정이 필요할 수 있습니다.

## License

MIT
