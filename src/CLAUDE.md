# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project

`UnivFilter` — Excel VBA add-in that adds a custom Universal Filter (context menu + global shortcuts) to any ListObject/AutoFilter range. The shipping artifact is the `.xlam` add-in built by `vbaloop dist` (plus the installer). `../UnivFilter.xlsm` is the development workbook; the files under `src/` are the source of truth for its modules.

2026-07-09 엔진 백지 재설계 완료: 서식 예측/타입 판별 기반의 구 엔진을 걷어내고
**표시 문자열 우주** 기반으로 재구축했다. 설계 근거는 전부 자매 프로젝트 실측이다.

## Build / Test Workflow

개발 루프는 `vbaloop` (루트 `../CLAUDE.md`의 관리 블록 참조): 편집 → `vbaloop push` → `vbaloop test` → green이면 commit.

- 테스트는 `Public Sub Test_*()` (인자 없음), 단언은 `LogShim.AssertEq`.
- 시트를 만드는 테스트는 각자 스크래치 시트를 만들고 **반드시 삭제**한다 (떠돌이 문서 모듈이 `--prune`을 막는다). 캐시 무효화는 수동 호출이 불필요하다 — 신선도를 지문 관측이 담당하므로 값·서식을 바꾸면 다음 `GetColumnAsset`이 자동 감지한다 (시트 재생성 간 결정성만 필요하면 `modCache.ClearCache`).
- 상태바를 띄우는 핸들러(`CompactCopy`, `VisiblePaste`, `UndoVisiblePaste`, `ColAlign`, `UndoAlign`, 키 처리기, `UndoRowOrder`)를 부른 테스트는 끝에서 `modReport.ClearStatusBar`로 7초 뒤 소거 예약을 지운다. vbaloop는 이벤트를 끈 채 통합 문서를 닫아 `Workbook_BeforeClose`가 돌지 않고, 예약이 남으면 Excel이 닫힌 통합 문서를 그 시각에 다시 열어 쓰기 잠금을 잡는다 (실측 2026-12-03, rfastball/vbaloop#10).
- 모듈 삭제(prune) 직후 스위트가 이유 없이 크래시하면 stale p-code 의심: 재push + `vbaloop session stop/start`.
- 수동 동기화 도구는 폐지했다. 소스 동기화는 vbaloop push/pull/diff만 사용한다.

## 실측 원장 (설계의 유일한 근거 - 수정 전 필독)

AutoFilterTest 프로젝트가 측정한 사실이 이 엔진의 존재 이유다:
- 61-포맷 전수: `../../AutoFilterTest/src/docs/reference/winner_table.csv`
- 갭 프로브 P1~P22: `../../AutoFilterTest/src/docs/reference/gap-probe-findings.md`

핵심 사실:
1. **AutoFilter 등호/xlFilterValues는 렌더링된 표시 문자열로 매칭한다** (값 아님).
   표시가 같으면 타입 불문 충돌(숫자 1,000 = 텍스트 "1,000"), 표시가 다르면 같은 값도 분리(0.50 vs 50%).
2. 표시 키 규칙: 숫자 셀의 키는 모든 서식에서 `TEXT(Value2, NormFmt(fmtLocal))` 캐논형이다(`*` 패딩 서식(회계)은
   접힌형, `@` 서식의 숫자는 General 렌더 - P11). 열 너비와 무관해 AutoFit 재독이 없고, `Range.Text`는 미지 에러 코드와
   TEXT가 빈 문자열을 내는 서식(`[색]` 등)의 폴백에만 쓴다. 접힌형은 배열 안에서도 매칭된다.
3. 날짜 전용 경로 불필요: Criteria2 날짜 페어는 이 환경에서 1004, 표시 문자열 배열이 날짜를 직접 매칭.
4. 배열은 **65,536개까지** 온전하다(20k/39ms). 넘으면 오류 없이 앞의 (항목 수 - 65,536)개만 적용되고 중복/빈칸 항목도
   개수에 든다(P21, `docs/reference/2026-12-04_ghost_bug_candidates.md`) → `ApplyDisplays`가 적용 전에 거부.
   **255자 초과 항목은 조용히 0건** → 등호 스칼라(<=2건) 특례.
5. 빈칸은 배열 항목 `"="`로 포함.
6. **와일드카드(P15/P15c/P15d)**: 등호 스칼라와 **2항목 이하** 배열(빈칸 `"="` 포함 개수)은
   `*` `?`를 패턴으로 해석하고, **3항목 이상** 배열은 리터럴 값 목록이다. 패턴 쪽만
   `~`/`*`/`?`를 이스케이프하되, 와일드카드가 없는 값의 `~`는 리터럴이라 그대로 둔다
   (`modApply.EscapeWildcards`). 3항목 이상 배열을 이스케이프하면 0건이 된다.
7. **텍스트 셀도 표시 문자열이 키(P13/P14)**: 텍스트 섹션 서식(`"ID-"@`, `;;;`, 회계 `_-@_-` 등)의
   텍스트 셀은 `TEXT(표식 ChrW(&HE000) & 값, NormFmt(fmtLocal))`에서 표식을 지운 값이 키
   (`modColumnScan.TextKey`/`RenderTextBlock`). 표식이 숫자/날짜 강제 해석을 막는다. 판정은 `TEXT(표식&"x")` 불변 여부.
8. **공백(P16/P16b)**: AutoFilter는 앞뒤 ASCII 공백만 무시한다("a" = "a " = " a", "1,234 " = "1,234",
   공백만 셀 = 빈칸). 전각 공백/NBSP/탭/줄바꿈/내부 공백은 구분. 그래서 모든 키와 검색어는
   `modTextKey.TrimSpaces`(ASCII 공백만)로 다듬고 그보다 넓은 정규화는 금지. VBA `Trim$`은 전각 공백(U+3000)도
   지워 엑셀이 구분하는 값을 합치므로 키에 쓰지 않는다(T6, 회귀 소유자 `Test_PL_EdgeWideSpace`).
   표기는 따로 두고 판정만 매칭 키가 가장자리 전각 공백을 같게 본다(12번).
9. **렌더 서식 = 로컬 + 토큰 치환(P17/P17b, 이슈 #1)**: 영문 `NumberFormat`은 내장 로캘 서식(짧은 날짜
   ID 14/22, 통화 5/7, 회계 44)을 미국식으로 돌려줘 틀린다(`1/3/2024`, `($1,234)`). 로컬 서식은 맞지만 TEXT가
   못 읽는 토큰 3종만 `modColumnScan.NormFmt`가 바꾼다: 따옴표 밖 이스케이프 `!c` -> `"c"`(구 `!` 일괄 제거는
   `0\0`을 `12`로 조용히 틀림), 로컬 색 이름(`[빨강]`, `[녹청]`, `[색N]` 등 9종) -> 영문, `G/표준` -> `General`.
10. **연산자로 시작하는 값(P19)**: 배열 항목은 항목 수와 무관하게 앞 글자 `<` `>`면 오류 1004, `=`면 등호
   연산자로 소비된다(`"=x"`가 `x`를 매칭). 그런 항목만 앞에 `=`를 하나 더 붙이면 리터럴로 매칭된다
   (`modApply.ApplyDisplays`). 와일드카드 규칙(6번)과는 독립이다.
11. **전각/반각(P20)**: AutoFilter는 대소문자만 무시하고
   전각/반각은 구분한다(`（주）` ≠ `(주)`, `ＡBC` ≠ `ABC`, `ｶﾅ` ≠ `カナ` - 배열 1항목/2항목/등호 스칼라 모두 0행).
   엔진은 전각/반각을 같은 값으로 찾아 준다. 그래서 조건에는 검색어가 아니라 **열의 실제 표기**를 넘긴다
   (`clsColAsset.ScanOne`/`ScanCount`/`ScanKeys`가 표기 수집 -> `modMatch.AddSpellings` -> `Matched`).
   열에 두 표기가 다 있으면 둘 다 조건에 들어간다.
   **인덱스와 집합은 표기 단위(이진 Dictionary)다**: 표기를 텍스트 비교로 합치면 제외/부분일치의 조건에서 한쪽 표기가
   빠져 그 행이 숨는다(T7, 회귀 소유자 `Test_PL_MixedWidthIndex`). 같음의 판정은 검색어가 어느 표기를 가리키는지
   정할 때만 쓴다.
12. **같음의 판정은 매칭 키(P20/P22, 상세 `docs/reference/2026-12-04_text_equiv_survey.md`)**: VBA의 텍스트
   비교는 평범한 글자(ASCII 인쇄 문자, 한글 음절) 안에서만 엑셀과 같다. 그 밖에서 `StrComp`는 느슨하고(`①` = `1`,
   `m²` = `m2`, 히라가나 = 가타카나 등 517자) 텍스트 Dictionary는 깐깐하다(소프트 하이픈/BOM/LRM이 낀 값, `\`와 `₩`,
   `㎏`와 `kg` 등 4,074자). 검색어가 1개냐 여럿이냐에 따라 결과가 달라지던 원인이다. 완전일치의 판정은
   `modTextKey.MatchKey`(Windows 정렬 키, 사용자 로캘, 대소문자 무시)로 한다. 엑셀의 판정과 같고, 반각 변환을 먼저 해
   전각/반각과 가장자리 전각 공백만 더 같게 본다. 열과 검색어가 전부 평범한 글자면 세 비교의 판정이 같아 텍스트 비교
   스캔을 그대로 쓴다(`clsColAsset.IsPlain`, 10만 행 2 ms). 조건 1~2항목과 등호 스칼라도 판정이 같다(조사 문서 4.5).
   부분일치는 `InStr(vbTextCompare)`로 표기마다 판정한 뒤, 고른 표기와 매칭 키가 같은 열의 다른 표기를 함께 넣는다
   (`clsColAsset.AddKeyTwins` - 한쪽만 넣으면 엑셀이 다른 쪽 행도 보여 제외가 실패한다, `Test_PL_PartialTwins`).
   회귀 소유자: `Test_PL_PairTable`(실무형 45쌍),
   `Test_TK_PlainAgreesWithTextCompare`(평범한 글자에서 세 비교가 같다는 전제). 구현 기록과 비용:
   `docs/tasks/2026-12-04_match_key_impl.md`.

**이 사실들에 반하는 "개선"(서식 파싱 재도입, 타입 잠금 부활, 날짜 특례 추가)을 하지 말 것.**
새 동작 의문이 생기면 추측하지 말고 AutoFilterTest에 프로브를 추가해 실측한다.

## Architecture

### 지배 원리 (지연 우주 - docs/tasks/2026-07-10_lazy_universe_design.md)

```
universe  = 열의 행별 렌더키 배열 RenderedVec (modColumnScan이 블록별
            Application.Text(배열) 1회로 관측 - 91k행 ~100ms, 폭/CF/화면 무관 캐논형.
            에러/불리언은 코드 매핑, @숫자는 General 렌더 - P11/P12)
집합/지도 = 우주가 아니라 우주에 대한 '지연 인덱스' - 요구하는 소비자(제외/부분일치)가
            최초 접근할 때 1회 구축(고카디널 ~180ms), 자산에 캐시
matched   = 표시레인(토큰 멤버십 스캔, 행계수 부산물) UNION
            값레인(파싱값 -> 블록서식 RenderValueKey 후보키 -> 멤버십)
판정      = 열과 검색어가 평범한 글자(ASCII, 한글 음절)뿐이면 텍스트 비교 스캔,
            아니면 행별 매칭 키 배열 멤버십(키 배열은 지연 구축 - 10만 행 +115ms 1회, 자산에 캐시)
적용      = xlFilterValues(matched)            [포함, matched = 판정이 같다고 본 열의 표기 전부]
          = xlFilterValues(universe - matched) [제외, 표기 단위 여집합 + 빈칸 "="]
missing   = 양 레인 0건 토큰 (팝업만 - 클립보드는 다음 누름의 목록이라 쓰지 않는다)
corrected = 값 레인으로만 매칭된 토큰 ("1000" -> "1,000" 자동보정 리포트)
```

실측(지출 fixture 91k행/고유 47k, 2026-07-10 .Text 우회 로드맵 완료 후): 퀵 콜드
1,006 -> **164ms**, 웜 **59ms**(매칭 ~4ms), 편집 1셀 후 재스캔 **19.5ms**(증분 패치),
@숫자 28k 열 콜드 1.4s급 병리 -> 47ms. 제외는 여집합 배열 유지 - **P10 실측으로
`"<>"` 스칼라 기각**(부등호는 값 강제 의미론: 표시쌍둥이 과소/값쌍둥이 과잉 제외,
회계 접힌형 매칭 불가). 고카디널 제외의 적용은 47,396조건에 216ms다(2026-10-22, 조건 배열을
For Each로 만들게 고친 뒤. 그 전 3.8s - 설계 문서 1.2절).
폼 모드는 오픈 직후 프리웜으로 콜드가 체감에서 은폐된다.

### Two entry paths share one pipeline

```
[Context menu]                          [Ctrl+Shift+U]     [Ctrl+Shift+Q/W, Ctrl+Alt+Shift+Q/W, A, E]
   modUnivFilter.CallFilterFromMenu      UnivFilter_UIHandler   modShortcuts.UnivFilter_*Handler -> KeyFilter
              │                                │                              │
              └──────────► frmFilter01 ◄───────┘                              │
                  (UI만: Range 주입/토글/위임 - 자산 미보유)                    │
                                    │                                         │
                                    ▼                                         ▼
                     modFilterRun.RunFilter (폼/키 공용, bMatchOnly: 맞춰 보기만 - 행 순서 맞춤/없는 값 복사)
                      │           │           │          │
                      ▼           ▼           ▼          ▼
                 modCache    modInputParse  modMatch   modApply -> modReport
              (지문검증+재빌드)  (토큰/값해석)   (2레인)    (xlFilterValues)
```

- 타입 잠금(HYBRID/ROUNDED/DATE)은 **제거됨** — 표시 키 매칭에서는 어떤 열이든 완전일치가 안전하다(실측 P5/P6). 부활시키지 말 것.
- 모듈마다 맡은 일은 `CODEBASE_MAP.md`에 있다.

### Column data lifecycle + 지문(Signature) 계약

`modCache.GetColumnAsset(rng)`이 열 읽기의 단일 관문. 캐시 키는 열의 첫 칸 주소(`rng.Cells(1, 1).Address(External:=True)`)다. 표에 행이 늘어도 같은 열은 같은 자리를 써서 예전 길이의 항목이 상한(32개, 가장 오래 쓰지 않은 것부터 빠짐)까지 쌓이지 않는다. 회귀 소유자: `Test_G2_GrowthKeepsOneSlot`, `Test_G2_LruEvict`.

- **지문 계약**: 신선도는 예측이 아니라 **관측**이다. `GetColumnAsset`이 매 접근에 `ComputeSignature`(값싼 prefix: Value2 벌크 + NumberFormatLocal, 렌더 없음)로 현재 지문을 계산해 캐시된 자산의 지문과 `Matches`로 대조하고, 불일치면 값만 바뀐 경우(행수/서식 구조 동일) **증분 패치**(`TryPatchAsset` - 변경 행만 캐논 재렌더, 키가 (값,서식) 순수 함수라는 P11/P12가 근거), 그 외 **조용히 재스캔**(지문 재사용해 Value2 재독 없음)한다. 불변식은 객체 신원이 아니라 내용 신선도 - 파이프라인이 실행 시점마다 캐시를 통과하므로 "낡은 스냅샷으로 필터"는 구조적으로 불가능(`Test_Generation2`가 고정).
- **정합성 최대 고정**(설계 근거: `docs/tasks/2026-07-09_cache_fingerprint_design.md`): 지문 = RowCount + ContentVec(Value2 배열 저장-비교, 충돌0) + 서식rep(균일=문자열/혼합=블록목록). 값·서식 변경을 전부 관측으로 잡는다. **이벤트/세대 없음** — 무효화를 미검증 이벤트 경로에 맡기지 않는다. CF는 우주 불변(P8 실측)이라 지문 대상 아님. CF 열 렌더는 `.Text`(CF 추종) 대신 `WText(기본서식)`(P8 결론2/P9 수정 완료).
- 스캔은 **주입 범위를 신뢰**한다(끝쪽 빈칸도 필터 대상 행). 범위 경계의 진실은 호출부 소유: ListObject는 DataBodyRange, AutoFilter는 AutoFilter.Range에서 헤더 제외.

### 기능별 계약 (docs/contracts/)

기능의 동작, 실측 근거, 한계는 기능마다 아래 파일 한 곳에만 적는다. 그 기능의 코드를 고치기 전에 해당 파일을 읽고, 동작을 바꾸면 그 파일을 함께 고친다.

- **행 거르기 실행** - `docs/contracts/filter_run.md` (`modFilterRun.RunFilter`, 키와 창 공통).
  남는 행이 없으면 걸지 않는다(B1). 결과내는 지금 보이는 표만 새 시트에 복사해 새검색으로 거른 것과 같다.
  거르기와 행 순서 맞춤은 클립보드와 복사 상태를 들어올 때와 같게 두고 나간다. 상태 표시줄 문구, 자동 필터 켜기와 끄기도 여기 있다.
  회귀 소유자: `Test_PL_NoRowsLeft`, `Test_Stack`, `Test_PL_KeyRestoresCopy`, `Test_PL_StatusText`, `Test_PL_EnsureAutoFilter`.
- **키와 메뉴** - `docs/contracts/keys.md` (`modShortcuts`).
  키의 뜻은 누른 키만으로 정한다: 완전일치 고정, 창의 모드와 순서 정렬 옵션은 읽지도 바꾸지도 않고 자동보정만 따른다.
  없는 값 복사, 단축키 걸기와 바꾸기(`BindKeys`, `SetKey`, `frmKeys`), 우클릭 메뉴 네 줄도 여기 있다.
  회귀 소유자: `Test_KS_IsolationAndCopy`, `Test_KS_MissingSame`, `Test_CM_KeyBindings`, `Test_CM_KeyOverride`.
- **목록 순서 정렬** - `docs/contracts/row_order.md` (`modRowOrder`).
  창의 옵션과 행 순서 맞춤 키(Ctrl+Shift+A)가 같은 코드를 탄다. 보조 순번열에 쓰고 네이티브 정렬 1회.
  정렬하면 값이 달라질 수 있는 수식이 있으면 정렬하지 않는다(`SortSafeFormulas`). 실행 취소(OnUndo)도 여기 있다.
  회귀 소유자: `Test_PasteOrder`, `Test_KS_RowOrder`, `Test_KS_RowOrderUndo`, `Test_KS_RowOrderGuards`.
- **값 레인(자동보정)** - `docs/contracts/value_lane.md` (`modMatch`, `modInputParse.ReadNotation`).
  원문 토큰이 표시키에 있으면 그 표시만 고르고, 없으면 읽은 값을 열에서 관측한 서식으로 렌더한 후보키를 찾는다.
  서식 문자열은 해석하지 않는다. 부분일치는 보정하지 않는다.
  회귀 소유자: `Test_CS_FallbackMatch`, `Test_MT_ValueBridge`.
- **실행 중단과 설정 복원** - `docs/contracts/interrupt.md`.
  Esc/Ctrl+Break는 시트를 바꾸지 않는 구간에서만 오류 18로 받고, 적용 단계부터는 xlDisabled다(반쯤 적용된 필터 없음).
  회귀 소유자: `Test_PL_RestoresSettings`, `Test_VP_FailRollback`.
- **보이는 칸 복사** - `docs/contracts/compact_copy.md` (`modCompactCopy`, Ctrl+Shift+C).
  영역마다 Excel에 텍스트를 렌더시켜 보이는 칸만 모은 뒤 복사 모드를 끄고 텍스트로 클립보드를 덮어쓴다.
  클립보드 경합과 재시도, Link의 이름이 ANSI라는 실측도 여기 있다.
  회귀 소유자: `Test_CompactCopy`, `Test_CC_LossySheetName`, `Test_VP_LossyLinkName`.
- **보이는 칸 붙여넣기** - `docs/contracts/visible_paste.md` (`modVisiblePaste`, Ctrl+Shift+V).
  숨김 이유와 무관하게 활성 셀부터 보이는 행/열에만 쓴다. 원본은 2경로다(Link 원본의 `Value2`, 아니면 클립보드 텍스트).
  남은 보이는 행 알림, 보이는 행 판정(`modCopySource.VisibleRowNos`), 자체 실행 취소도 여기 있다.
  회귀 소유자: `Test_VisiblePaste`, `Test_VP_Undo`, `Test_VP_UndoBlock`, `Test_VP_RowsLeft`, `Test_VP_VisibleRowNos`.
- **열 맞춤** - `docs/contracts/col_align.md` (`modColAlign`, Ctrl+Shift+H).
  결과는 목록에만 달려 있다. 정렬이 아니라 열을 잘라내어 끼워 넣는다. 옮길 것이 있는데 병합된 칸이나 본문 수식이 있으면 시작하지 않는다.
  되거나 안 되거나(오류는 이동 기록을 역순으로 되옮긴다). 실행 취소와 확인 창도 여기 있다.
  회귀 소유자: `Test_ColAlign`, `Test_CA_PairTable`, `Test_CA_ConfirmText`.

## Conventions specific to this codebase

- 주석·로그·사용자 문자열은 전부 **한국어**.
- 기능 이름은 여섯이다(설계 `docs/tasks/2026-12-05_join_surface_design.md`의 "정할 것" 1번): 행 거르기(창은 행 거르기 설정), 행 순서 맞춤, 없는 값 복사, 열 맞춤, 보이는 칸 복사, 보이는 칸 붙여넣기. 상태 표시줄과 실행 취소 문구가 이 이름을 쓴다. 알림 창 제목은 `UnivFilter` 하나(`AutoCloseMsgBox_Popup`이 고정)이고 종류는 본문으로 가른다. 스스로 올린 오류(vbObjectError 기반)는 번호 없이 설명만 보인다.
- 모듈 헤더/프로시저 `@desc`는 상위 `VBA_Projects/CLAUDE.md` §2 스키마를 따른다.
- em dash(U+2014)/이모지 등 CP949 밖 문자 소스 사용 금지 — `vbaloop push`가 거부. 원화 기호는 `ChrW(8361)`.
- VBA `And`/`Or`는 단락평가가 없다 — Null/Nothing 가드는 중첩 If로.
- 폼 기능키는 F1~F4(모드)와 F5(실행)뿐이다. **옵션 항목과 옵션 펼치기에는 기능키를 붙이지 않는다**(신규 옵션 포함).
- 행 거르기 설정 창(`frmFilter01`)은 **모드리스**(`.Show vbModeless`). `G_OpenForms` 재활성화 경로를 이해하기 전에 모달 전환 금지. 단축키 바꾸기 창(`frmKeys`)만 모달이다.
- 문자열 간접 호출(OnKey/OnAction/OnTime)은 모두 `Utilities.MacroRef("모듈.프로시저")`로 통합 문서까지 한정한다 (다른 열린 통합 문서의 동명 매크로와 분리). 대상 Sub 이름을 바꾸면 그 문자열도 함께 갱신.
- `Public` const/enum 전역: `LogLevel`(modLogger). 구 `FilterDataType`/`ModePolicy`는 삭제됨.

## 설계 문서

- 기능별 계약: `docs/contracts/` (위 "기능별 계약")
- 설계와 구현 기록: `docs/tasks/` (파일명 `날짜_주제.md`)
- 실측 기록과 프로브 산출물: `docs/reference/`
