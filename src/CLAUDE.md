# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project

`UnivFilter` — Excel VBA add-in that adds a custom Universal Filter (context menu + global shortcuts) to any ListObject/AutoFilter range. The shipping artifact is `../UnivFilter.xlsm`; the files under `src/` are the source of truth for that workbook's modules.

2026-07-09 엔진 백지 재설계 완료: 서식 예측/타입 판별 기반의 구 엔진을 걷어내고
**표시 문자열 우주** 기반으로 재구축했다. 설계 근거는 전부 자매 프로젝트 실측이다.

## Build / Test Workflow

개발 루프는 `vbaloop` (루트 `../CLAUDE.md`의 관리 블록 참조): 편집 → `vbaloop push` → `vbaloop test` → green이면 commit.

- 테스트는 `Public Sub Test_*()` (인자 없음), 단언은 `LogShim.AssertEq`.
- 시트를 만드는 테스트는 각자 스크래치 시트를 만들고 **반드시 삭제**한다 (떠돌이 문서 모듈이 `--prune`을 막는다). 캐시 무효화는 수동 호출이 불필요하다 — 신선도를 지문 관측이 담당하므로 값·서식을 바꾸면 다음 `GetColumnAsset`이 자동 감지한다 (시트 재생성 간 결정성만 필요하면 `modCache.ClearCache`).
- 상태바를 띄우는 핸들러(`CompactCopy`, `VisiblePaste`, `UndoVisiblePaste`, `ColAlign`, 키 처리기, `UndoRowOrder`)를 부른 테스트는 끝에서 `modReport.ClearStatusBar`로 7초 뒤 소거 예약을 지운다. vbaloop는 이벤트를 끈 채 통합 문서를 닫아 `Workbook_BeforeClose`가 돌지 않고, 예약이 남으면 Excel이 닫힌 통합 문서를 그 시각에 다시 열어 쓰기 잠금을 잡는다 (실측 2026-12-03, rfastball/vbaloop#10).
- 모듈 삭제(prune) 직후 스위트가 이유 없이 크래시하면 stale p-code 의심: 재push + `vbaloop session stop/start`.
- 수동 동기화 도구는 폐지했다. 소스 동기화는 vbaloop push/pull/diff만 사용한다.

## 실측 원장 (설계의 유일한 근거 - 수정 전 필독)

AutoFilterTest 프로젝트가 측정한 사실이 이 엔진의 존재 이유다:
- 61-포맷 전수: `../../AutoFilterTest/src/docs/reference/winner_table.csv`
- 갭 프로브 P1~P22: `../../AutoFilterTest/src/docs/reference/gap-probe-findings.md`

핵심 사실:
1. **AutoFilter 등호/xlFilterValues는 렌더링된 표시 문자열로 매칭한다** (값 아님).
   표시가 같으면 타입 불문 충돌(숫자 1,000 = 텍스트 "1,000"), 표시가 다르면 같은 값도 분리(0.50 vs 50%).
2. 표시 키 규칙: `*` 패딩 서식(회계)은 `TEXT(Value2, NormFmt(fmtLocal))` 접힌형이 키,
   그 외는 `Range.Text`가 키. #-런(좁은 열)은 AutoFit 재독. 접힌형은 배열 안에서도 매칭된다.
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
회계 접힌형 매칭 불가). 고카디널 제외 ~4.4s(apply 지배)는 문서화된 한계.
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

- **키 여섯 문장**(설계 `docs/tasks/2026-12-05_join_surface_design.md`의 "단축키 재설계"): 거르기 넷 Ctrl+Shift+Q(포함, 새검색), Ctrl+Shift+W(제외, 새검색), Ctrl+Alt+Shift+Q(포함, 결과내), Ctrl+Alt+Shift+W(제외, 결과내), 행 순서 맞춤 Ctrl+Shift+A, 없는 값 복사 Ctrl+Shift+E. 조합마다 얇은 처리기가 `modShortcuts.KeyFilter`에 인자를 글자 그대로 넘긴다. 키의 뜻은 누른 키만으로 정한다: 완전일치 고정, 창의 모드(`G_LastExcludeMode`, `G_LastStackMode`)와 순서 정렬(`G_PasteOrder`)은 읽지도 바꾸지도 않고 자동보정만 따른다. 회귀 소유자: `Test_KS_IsolationAndCopy`(값을 뒤집어도 결과가 같고 그대로인지, 자동보정만 따르는지, 복사 상태).
- **행 순서 맞춤**(Ctrl+Shift+A, `KeyFilter`의 `bMatchOnly`+`bOrder` -> `RunFilter`의 맞춰 보기만 하는 길): 필터는 그대로 두고 보이는 행을 목록 순서로 놓는다(목록에 없는 보이는 행은 원래 순서로 뒤, 목록에 같은 값이 둘이면 처음 자리). 필터 없는 일반 범위에서도 되고 필터를 켜지 않는다(대상은 `ResolveFilterTarget`, 안 되면 `AutoFilterCandidate`의 현재 영역). 완전일치 고정, 찾음은 보이는 행 기준(결과내처럼 `VisibleOnly`로 다시 맞춘다), 없는 값은 열 전체 기준. 상태 표시줄 `행 순서 맞춤: 3건 찾음(4행), 없는 값 1건, 목록에 없는 96행은 뒤에`. 보이는 행에 맞는 값이 없거나 정렬을 거절하면(아래 순서 정렬 계약) 표는 그대로이고 `NoApplyMessage`로 알린다(`목록의 값이 지금 보이는 행에는 없습니다.`). 필터 없는 일반 범위의 머리글은 현재 영역의 첫 줄이라는 짐작이라, 첫 줄에 빈 칸이 있으면(제목 줄, 병합 포함) `KeyFilter`가 행을 옮기지 않고 알린 뒤 Nothing을 돌려준다(없는 값 복사는 행을 옮기지 않아 검사하지 않는다). 회귀 소유자: `Test_KS_RowOrder`, `Test_KS_RowOrderTitle`, `Test_KS_Flow`.
- **없는 값 복사**(Ctrl+Shift+E, `modShortcuts.MissingCopy`): 목록에만 있는 값(열 전체 기준)을 `modReport.CopyMissing`으로 클립보드에 넣는다. 표는 건드리지 않고 필터를 켜지 않는다. 없는 값은 목록과 열 전체만으로 정해져 거른 뒤나 행 순서 맞춤 뒤에 눌러도 거르기가 알린 것과 같다. 0건이면 클립보드를 그대로 둔다. 알림은 상태 표시줄뿐: `없는 값 복사: 12개 중 3건` / `없는 값 복사: 목록의 12개가 모두 이 열에 있습니다.`(개수는 목록의 토큰 수). 회귀 소유자: `Test_KS_MissingSame`.
- **남는 행이 없으면 걸지 않는다(B1, 키와 창 공통 - `RunFilter`)**: 맞는 값이 0건이면(포함/제외 모두), 또는 제외했을 때 남는 행이 없으면(열의 값이 모두 목록에 있고 빈칸 행도 없음) 아무것도 적용하지 않고 `NoApplyMessage`를 `ShowResult`의 팝업으로 알린다. 다른 열의 조건도 그대로다. 새검색의 판정은 열 전체 기준이고, 결과내는 지금 보이는 행 기준이다(아래). 회귀 소유자: `Test_PL_NoRowsLeft`, `Test_ST_NoApplyRepro`.
- **결과내는 지금 보이는 표 안에서 거른다**(`RunFilter`의 `bStack`, 키와 창 공통, 설계 `docs/tasks/2026-12-05_join_surface_design.md`의 같은 이름 절, 실측 `docs/reference/2026-12-05_stack_probe_findings.md`): 결과는 지금 보이는 표만 새 시트에 복사해 새검색으로 거른 것과 같다.
  1. 열 전체에서 맞춘다(없는 값과 0건 판정은 열 전체 기준). 2. 보이는 행(`modApply.VisibleRowMask`, 보이는 조각마다 표시 - 행마다 셀을 읽지 않는다. 본문이 한 행이거나 필터 범위의 열이 모두 숨었거나 보호된 시트라 `SpecialCells`가 1004면 행의 숨김을 하나씩 읽는다)만 남긴 자산(`clsColAsset.VisibleOnly`, 숨은 행은 빈 표기)으로 다시 맞춘다. 자동보정도 보이는 행 기준이라 기준(복사해 거름)과 같다(보정 후보의 서식도 보이는 행이 걸친 블록만 - 셀별 폴백 열만 열 전체 서식, `shortcut:` 주석). 3. 보이는 행 가운데 남길 행(포함은 맞은 행, 제외는 맞지 않은 행)의 표기만 이 열의 조건으로 건다. 다른 열의 조건은 그대로이고 행을 직접 숨기지 않는다. 이 열에 걸려 있던 조건은 값 목록으로 바뀐다.
  4. 건 뒤 보이는 행이 기대(255자 넘어 조건에서 빠진 표기의 행은 뺀다)보다 많으면 그대로 두고 경고한다(`WarningMessage`, 결과내는 자가검증을 하지 않아 두 번 뜨지 않는다). 이 열에 값 목록 아닌 조건이 있었으면 `이 열의 {종류}가 풀렸습니다.` / `한 열에 {종류}와 값 필터를 함께 걸 수 없어, 숨어 있던 N행이 함께 보입니다.`(종류는 걸기 전에 읽은 `Filter.Operator`: 색 필터, 아이콘 필터, 숫자 조건 필터, 날짜 필터 - 경고 문장에만 쓰고 결과를 내거나 되돌리는 데 쓰지 않는다), 값 목록이거나 조건이 없던 열이면 `손으로 숨겨 둔 N행이 함께 보입니다.`(엑셀은 이 열의 조건을 바꿀 때 손으로 숨긴 행을 다시 보여 준다 - 실측 T).
  5. 보이는 행에 맞는 값이 없으면(포함과 제외 모두) `목록의 값이 지금 보이는 행에는 없습니다.` / `필터는 그대로 두었습니다.`, 제외해서 보이는 행이 남지 않으면 새검색과 같은 제외 문구로 걸지 않는다.
  알림: 열에는 있지만 숨은 행에만 있는 값을 없는 값 앞에 `다음 N건은 지금 숨은 행에만 있습니다:`로 나열한다(제외도 같다). 상태 표시줄 `행 거르기: N건 찾음(M행), 숨은 행에만 N건, 없는 값 N건` - 찾음과 제외 수는 보이는 행 기준, 없는 값은 열 전체 기준, 괄호는 건 뒤 실제로 보이는 행 수(필터 범위의 열이 모두 숨으면 셀 수 없어 괄호를 생략하고 4번 경고도 판정하지 않는다). 255자 넘는 값과 65,536개 한도는 새검색과 같은 규칙이고 남길 표기가 보이는 표기라 열 전체보다 적다(거부되면 표는 그대로). 10만 행 비용: 지금보다 45~190 ms 더(2026-12-05 같은 세션 대조). 헤드리스로 재지 못한 것: 머리글 단추의 날짜 묶음. 회귀 소유자: `Test_Stack`.
- **거르기와 행 순서 맞춤은 클립보드를 바꾸지 않는다**: 없는 값은 알림에 나열만 한다(`modReport.CopyMissing`은 없는 값 복사 키의 부품). `RunFilter`(키와 창 공통, 맞춰 보기만 하는 길 포함 - 정렬도 복사 상태를 지운다, K8/K11/K12)가 들어올 때 복사 중이면 복사 모드/Link 원본/텍스트를 읽어 두고 나갈 때 `modCopySource.RestoreCopy`로 되살린다(0건/거절/오류도 같다). 조건 적용뿐 아니라 `OptimizedMode`의 계산 모드 대입만으로도 복사 상태가 지워지기 때문이다. 텍스트만 있던 클립보드는 아무도 지우지 않는다(K7). 다시 복사한 텍스트가 원래와 다르면(같은 시트에서 대상과 행이 겹친 원본은 숨은 행이 빠진다, K6) 텍스트로 되살리고 복사 모드는 0이 된다(실측). 클립보드 읽기는 경합으로 실패할 수 있어(아래 클립보드 경합) 읽었는지를 따로 받는다(`ClipboardAPI.TryGetClipboardText`): 복사 모드가 남아 있으면 손대지 않고, 원래 텍스트를 읽지 못했으면 원본을 다시 복사만 하고 텍스트로 덮어쓰지 않는다. 다시 복사한 텍스트를 읽지 못하면 세 번까지 다시 복사하고 그래도 못 읽으면 복사한 채로 둔다. 키가 목록을 읽지 못하면 빈 클립보드와 가르고 `클립보드를 읽지 못했습니다. 다시 시도해 주세요.`로 알린다. 회귀 소유자: `Test_PL_KeyRestoresCopy`, `Test_PL_FormRestoresCopy`, `Test_KS_RestoreUnread`(읽기 실패는 일으키지 못해 읽었는지를 인자로 넘긴다).
- 상태 표시줄(머리는 결과의 `Verb`: `행 거르기` 또는 `행 순서 맞춤`): `행 거르기: 3건 찾음(4행), 없는 값 1건`(괄호는 건 뒤 지금 보이는 행 수, 결과내는 다른 열 조건까지 걸린 뒤, 결과내는 `숨은 행에만 N건`이 없는 값 앞에 붙는다), 제외는 `행 거르기: 3건 제외, 없는 값 1건`, 순서 정렬을 했으면 `, 목록 순서로 정렬`. 회귀 소유자: `Test_PL_StatusText`.
- 자동 필터 켜기(`modUnivFilter.EnsureAutoFilter`): 표 밖이고 시트에 자동 필터가 없으면 폼/퀵 진입 시 `CurrentRegion`(2행 이상)에 켠다. 다른 범위에 필터가 있으면 켜지 않는다(시트당 1개 - 기존 조건 보존). 퀵이 걸지 않았거나(남는 행 없음)/오류/빈 클립보드면 켰던 필터를 끈다. 창은 그 창이 켠 필터를 걸린 조건 없이 닫으면 끈다(B2, 켠 표시는 `modUnivFilter.PrepareFilterForm`, 끄기는 `frmFilter01.ReleaseAutoFilter`). 같은 시트에 열린 다른 창이 있으면 끄지 않고 끄는 일을 그 창에 넘긴다(시트가 지워진 창은 건너뛴다)(회귀 소유자 `Test_PL_FormAutoFilterOff`). Excel은 필터를 켤 때 복사 모드와 클립보드를 비우므로 `SetAutoFilter`가 복사 중이면 Link 원본을 다시 복사하고, 원본을 못 찾으면 텍스트만 되살린다(`modCopySource.RestoreCopy`, 회귀 소유자 `Test_VP_LossyLinkName`). 보호된 시트는 `CurrentRegion`부터 1004라(실측) 켜지 않고 `NoTargetMessage`가 보호 해제를 안내한다. 회귀 소유자: `Test_PL_EnsureAutoFilter`.
- 타입 잠금(HYBRID/ROUNDED/DATE)은 **제거됨** — 표시 키 매칭에서는 어떤 열이든 완전일치가 안전하다(실측 P5/P6). 부활시키지 말 것.
- 단축키/메뉴 바인딩: `현재_통합_문서.Workbook_Open`이 `modShortcuts.BindKeys True`로 `KeyBindings`의 열 키(기본 Q, W, Ctrl+Alt+Shift+Q/W, A, E, U, C, V, H)를 걸고 SetupContextMenu, 해제는 Workbook_BeforeClose(`BindKeys False`). 키 입력은 헤드리스로 누르지 못해 `Test_CM_KeyBindings`는 기본 키와 매크로의 짝을 글자 그대로 보고 매크로가 있는지 본다(인자를 하나 더 준 `Application.Run`이 있는 매크로는 실행하지 않고 450, 없으면 1004 - 실측). 거르기 처리기 넷은 `Test_CM_FilterHandlersRun`이 `Application.Run`으로 불러 결과를 본다.
  **단축키 바꾸기**: 기본 키는 `DefaultBindings`(키, 매크로, 기능 이름)이고 `KeyBindings`가 사용자 저장값(`GetSetting("UnivFilter", "Keys", 매크로 이름)`, 빈 문자열은 끈 키)으로 덮는다. 기본값과 같은 키는 저장하지 않는다(`SetKey`가 지운다). `SetKey`는 저장만 하고 우리 열 기능끼리 겹치는 키만 거절한다(Excel 자체 단축키와의 겹침은 알 길이 없다). 거는 일은 `BindKeys`뿐이다: `frmKeys`(행 거르기 설정 창의 옵션 `단축키 바꾸기...`, 모달)가 열릴 때 모두 풀고 닫힐 때 바뀐 키로 다시 건다. 틀린 저장값은 `BindKeys`가 오류 없이 건너뛴다. 받는 키는 `KeyFromCode`의 Ctrl/Alt가 든 글자, 숫자, F1~F12. `frmKeys`의 원본은 `forms/frmKeys.json`, `forms/frmKeys.vba`(`vbaloop form build --force`로 다시 만든다). 창에서 실제로 키를 눌러 잡는 것(Ctrl+Alt+Shift 조합 포함)은 손으로 확인한 기록이 없다. 회귀 소유자: `Test_CM_KeyOverride`, `Test_CM_KeysForm`.
  우클릭 메뉴는 네 줄이다: `값 목록으로 행 거르기...`(창) / `복사한 목록대로 행 순서 맞추기` / `복사한 머리글대로 열 맞추기` / `목록에서 이 열에 없는 값만 복사`. 메뉴에 동작이 다 있고 창은 거르기의 설정을 다 가진다. 키는 지름길이다.
  열린 통합 문서를 모두 닫으면 Excel이 VBA로 붙인 우클릭 메뉴를 지우므로(실측), `AppEvents_WorkbookActivate`가 매번 SetupContextMenu로 다시 붙인다(중복 없음은 Test_ContextMenu).

### 실행 중단과 설정 복원

RunFilter(폼/퀵 공용)는 EnableCancelKey를 xlErrorHandler로 바꾸어 Esc/Ctrl+Break를
오류 18로 받고, 알림 없이(ErrMsg 빈 문자열, Excel 기본 동작처럼 조용히) 실패 결과로 반환한다.
중단은 스캔/토큰화/매칭(시트를 바꾸지 않는 구간)에서만 받는다. 적용 단계부터는 xlDisabled라 Esc가
"전혀 안 바뀜" 아니면 "끝까지 적용" 둘 중 하나가 된다(반쯤 적용된 필터 없음, 되돌리기 없음). 오류 처리/복원 동안 xlDisabled로 재중단을 막는다.
Utilities가 원래 계산/화면 갱신/이벤트를 복원한 뒤 호출자의 중단 설정을 돌려준다.
커서는 변경하지 않는다. 회귀 소유자는 Test_PL_RestoresSettings이며 실제 키 및 재중단
검증 기록은 [중단 복원 검증](docs/tasks/2026-10-22_interrupt_restore.md)에 있다.

나머지 진입점도 같은 방식(xlErrorHandler -> 오류 18)이다. 보이는 칸 붙여넣기(`PasteVisible`)는 중단되면
스냅숏으로 되돌리고(스냅숏을 찍다 끊기면 되돌리지 않고 이전 실행 취소도 버린다), 보이는 칸 복사(`CompactText`)는
복사 모드/화면 갱신을 정리한다(영역별 `Range.Copy`가 이미 클립보드를 덮었으므로 클립보드는 빈 채로 남는다).
둘 다 Excel 기본 동작처럼 알림 없이 조용히 끝난다.
두 단축키 핸들러는 그 앞뒤의 선택/알림 구간을 xlDisabled로 막는다. 폼 프리웜은 오류 18을 조용히 넘긴다.
이 세 경로는 실제 키 검증 기록이 없다. 회귀 소유자: `Test_VP_FailRollback`(되돌리기와 설정 복원), 핸들러의 중단 키 복원 단언.

### 모듈 지도

| 모듈 | 역할 |
|---|---|
| `modFilterRun` | 파이프라인 오케스트레이션 (폼/퀵 공용 진입점, 자가검증 포함) |
| `modInputParse` | 토큰화(개행/탭, 콤마는 구분자 아님) + 표기 목록 읽기(`ReadNotation`: 숫자/날짜/시간, 목록 밖은 읽지 않음) |
| `modMatch` | 2레인 매칭: 완전일치는 멤버십 스캔(행계수 부산물. 평범한 글자는 렌더키 텍스트 비교, 그 밖은 매칭 키), 값 브리지는 RenderValueKey 후보키, 부분일치는 지연 인덱스 InStr + 매칭 키가 같은 표기 더하기 |
| `modColumnScan` | 열 1회 스캔: 블록별 Application.Text(배열) 벌크로 캐논 렌더키 배열 생산 (에러=코드매핑/불리언=TRUE·FALSE/@숫자=General - P11/P12). `ComputeSignature`(값싼 prefix)/`BuildAssetFromSig`(suffix) 분할, `TryPatchAsset`(증분 재렌더), 병리적/벌크실패는 셀별 폴백(fmtLocal+WText 캐논, .Text 아님) |
| `modTextKey` | 키와 검색어의 가장자리 ASCII 공백 다듬기(`TrimSpaces`), 평범한 글자 판별(`IsPlain`), 매칭 키(`MatchKey`/`FillMatchKeys` - Windows 정렬 키) |
| `modApply` | xlFilterValues 단일 Tier 적용, 255자 특례, 65,536개 한도 거부, 조건 풀기, 가시행 계수와 행별 보임 표시(`VisibleRowMask`, 결과내), 목록 순서 정렬과 그 실행 취소(OnUndo) |
| `modReport` | 상태/없는 값/보정/경고 메시지 구성 + 없는 값 클립보드 복사(없는 값 복사 키용) + 결과 알림(`ShowResult` - 폼/키 공용, 정렬했으면 OnUndo를 건다) + 상태바 표시와 소거 예약(전 기능 공용) |
| `modCache` | 자산 캐시 + 지문 신선도 관측. 불일치면 값만 변경 시 **증분 패치**(변경 행만 재렌더, 1,000행 상한), 그 외 **투명 재스캔** (이벤트/세대 없음) |
| `clsColAsset` | RenderedVec(행별 렌더키) + 지연 인덱스(RowCountByKey: 표기 -> 행수, 이진) + BlankCount + 지문 스탬프 + 멤버십 스캔 프리미티브(ScanOne/ScanCount, 매칭 키 판 ScanKeys) + 지연 매칭 키 배열(IsPlain이 False인 열만, 프리웜은 WarmMatchKeys) + 매칭 키가 같은 표기 묶음(AddKeyTwins, 부분일치용) + 숨은 행을 비운 사본(VisibleOnly, 결과내) |
| `clsColSig` | 열 지문: RowCount + ContentVec(Value2 배열) + 서식rep. `Matches` 저장-비교(충돌0) |
| `frmFilter01` | UI 전용: Range 주입받아 RunFilter 위임, 결과 팝업 |
| `frmKeys` | 단축키 바꾸기 창: 기능 목록에서 누른 조합을 `modShortcuts.SetKey`로 저장 (원본은 `forms/`) |
| `modUnivFilter` | 셀 기준 대상 해석/자동 필터 켜기/폼 재사용/메뉴/폼 위치(DPI), 전역 상태 G_LastExcludeMode/G_LastStackMode/G_PasteOrder/G_OpenForms, 자동보정 설정 `ValueCorrection`(SaveSetting, 기본 켬) |
| `modShortcuts` | 단축키 표(`DefaultBindings`, 사용자 저장값을 덮은 `KeyBindings`)와 걸기/풀기(`BindKeys`), 키 바꾸기 부품(`SetKey`, `KeyFromCode`, `KeyLabel`), 키 여섯 문장 + U의 처리기 (대상/폼은 modUnivFilter 공용 진입점에 위임). 공용 몸통 `KeyFilter`(포함/제외, 새검색/결과내, 맞춰 보기만/순서를 인자 그대로 `RunFilter`에 넘김), 없는 값 복사 `MissingCopy` |
| `modCompactCopy` | Ctrl+Shift+C 보이는 칸 복사: 영역마다 Excel에 텍스트를 렌더시켜 보이는 셀만 행/열 좌표로 모아 TSV로 클립보드에 씀 |
| `modVisiblePaste` | Ctrl+Shift+V 보이는 칸 붙여넣기: 활성 셀부터 보이는 행/열에만 값을 쓰고 자체 실행 취소(OnUndo) 제공 |
| `modColAlign` | Ctrl+Shift+H 열 맞춤: 복사한 머리글 목록의 열만 보이게 하고 그 순서로 표 앞쪽에 잘라 끼워 넣음, 자체 실행 취소(OnUndo) 제공 |
| `modCopySource` | 엑셀 복사 원본 공용 부품: 클립보드 Link가 가리키는 원본 범위(`LinkSource`), 원본의 보이는 행 x 열 값(`SourceGrid`), 복사 상태 되살리기(`OutsideSource`/`RestoreCopy`). 붙여넣기/열 맞춤/자동 필터 켜기/행 거르기 키가 함께 쓴다 |

인프라(불변): `LogShim`(vbaloop 관리), `modLogger`(기본 OFF), Win32 shim 3종, `Utilities.OptimizedMode`.

### Column data lifecycle + 지문(Signature) 계약

`modCache.GetColumnAsset(rng)`이 열 읽기의 단일 관문. 캐시 키는 열의 첫 칸 주소(`rng.Cells(1, 1).Address(External:=True)`)다. 표에 행이 늘어도 같은 열은 같은 자리를 써서 예전 길이의 항목이 상한(32개, 가장 오래 쓰지 않은 것부터 빠짐)까지 쌓이지 않는다. 회귀 소유자: `Test_G2_GrowthKeepsOneSlot`, `Test_G2_LruEvict`.

- **지문 계약**: 신선도는 예측이 아니라 **관측**이다. `GetColumnAsset`이 매 접근에 `ComputeSignature`(값싼 prefix: Value2 벌크 + NumberFormatLocal, 렌더 없음)로 현재 지문을 계산해 캐시된 자산의 지문과 `Matches`로 대조하고, 불일치면 값만 바뀐 경우(행수/서식 구조 동일) **증분 패치**(`TryPatchAsset` - 변경 행만 캐논 재렌더, 키가 (값,서식) 순수 함수라는 P11/P12가 근거), 그 외 **조용히 재스캔**(지문 재사용해 Value2 재독 없음)한다. 불변식은 객체 신원이 아니라 내용 신선도 - 파이프라인이 실행 시점마다 캐시를 통과하므로 "낡은 스냅샷으로 필터"는 구조적으로 불가능(`Test_Generation2`가 고정).
- **정합성 최대 고정**(설계 근거: `docs/tasks/2026-07-09_cache_fingerprint_design.md`): 지문 = RowCount + ContentVec(Value2 배열 저장-비교, 충돌0) + 서식rep(균일=문자열/혼합=블록목록). 값·서식 변경을 전부 관측으로 잡는다. **이벤트/세대 없음** — 무효화를 미검증 이벤트 경로에 맡기지 않는다. CF는 우주 불변(P8 실측)이라 지문 대상 아님. CF 열 렌더는 `.Text`(CF 추종) 대신 `WText(기본서식)`(P8 결론2/P9 수정 완료).
- 스캔은 **주입 범위를 신뢰**한다(끝쪽 빈칸도 필터 대상 행). 범위 경계의 진실은 호출부 소유: ListObject는 DataBodyRange, AutoFilter는 AutoFilter.Range에서 헤더 제외.

### 값 레인 계약

- **자동보정 옵션**: 설정은 `modUnivFilter.ValueCorrection`(`SaveSetting`/`GetSetting`, 사용자 레지스트리,
  저장값이 없으면 켬). 전역 변수 없이 쓸 때마다 읽어 Excel을 닫아도, 새 판을 깔아도 남는다. 폼과 행 거르기 키가 공유한다.
  `Execute`/`RunFilter`의 `bValueCorrection` 인자 기본값은 False 그대로다. OFF는 표시키만 매칭한다.
  폼 하단 옵션 안의 숫자·날짜 자동보정은 기존 Label 체크 표시로 구현한다. 테스트가 설정을 바꾸면 저장값(없었으면 없음)으로 되돌린다.
  부분일치에서는 옵션을 비활성화하고 값 보정을 하지 않는다.
- **완전일치 보정 ON 계약**: 원문 토큰이 표시키에 있으면 그 표시만 선택한다. 없으면 입력
  표기 목록으로 읽은 값 v(`modInputParse.ReadNotation`, 설계 `docs/tasks/2026-12-05_join_surface_design.md`의
  "자동보정의 범위")를 열에서 관측한 각 서식 f로 `RenderValueKey(v, f)` 렌더링하고, 그 표시도 `ReadNotation`으로
  읽혀 종류(숫자/날짜/시간)가 같을 때만 후보로 삼아 열 전체 표시키에 존재하는 후보를 선택한다. 서식 문자열은 해석하지 않는다.
  원시 숫자값의 존재는 요구하지 않는다. 예: 값 1.41 / 서식 0.0 / 입력 "1.44"는
  표시키 "1.4"로 자동보정한다. 후보가 없으면 누락, 표시 적중이면 보정하지 않는다.
- **벌크/셀별 폴백 공통**: 둘 다 RenderedVec 자산을 만들고 ExecuteScan을 사용한다.
  균일/혼합 서식은 지문의 블록 서식을 사용한다. 분할 예산 초과 시에는 셀별 스캔에서
  숫자/텍스트/빈칸을 포함한 모든 행의 고유 서식을 관측해 FallbackFormats에 보관한다.
  후보 멤버십은 해당 서식의 행에 한정하지 않고 열 전체에서 판정한다.
- **수동 인덱스 자산**: Init으로 직접 주입한 자산(렌더 배열 없음)은 표시 레인만 쓴다.
  값 레인 검증은 시트를 스캔한 자산으로 한다(Test_MT_ValueBridge).
- **부분일치**: 기존 표시키 부분 문자열 검색을 유지하며 값 보정을 하지 않는다.

회귀 소유자: Test_CS_FallbackMatch. 강제 폴백 훅과 분할 실패 지문을 사용해
Matched / Missing / Corrections 및 매칭 행수를 벌크 경로와 대조한다.

### 목록 순서 정렬 계약 (AutoFilterTest P18)

- **두 길이 같은 코드**: 창의 옵션 `G_PasteOrder`(세션 기본 OFF, 키는 읽지 않는다)는 거른 뒤에, 행 순서 맞춤 키(Ctrl+Shift+A)는 거르지 않고 `SortVisibleByRank`를 부른다. 창의 옵션은 **포함 + 완전일치**에서만
  동작(부분일치는 키 하나에 여러 토큰이 걸려 순번이 모호, 제외의 가시행은 목록의 값이 아님).
- **순번**: `modMatch.ExecuteScan`이 `KeyRank`(열의 표기 -> 그 표기를 처음 매칭한 토큰의 붙여넣기 순번,
  보정 후보키의 표기 포함, 이진)를 반환. 같은 순번 행은 원래 순서 유지(정렬 안정성 실측).
- **정렬**(`modApply.SortVisibleByRank`): 필터 중 정렬은 가시행끼리만 자리를 바꾸고 숨김행/필터는 그대로다.
  필터 범위 배열 쓰기는 가시 Area마다 첫 원소부터 다시 채우므로 **보조 순번열에 가시 Area별 조각 쓰기**
  후 네이티브 정렬 1회. 보이는 행은 보조열이 아니라 필터 범위의 보이는 열로 정해(`VisibleRowMask`) 이어진 보이는 행마다
  쓴다(숨긴 오른쪽 열을 보조열로 쓰면 그 열에는 보이는 셀이 없다). 보이는 행마다 순번이 들어가지 않았으면 정렬하지 않는다.
  보호된 시트는 보조열 쓰기가 1004라 `목록 순서로 정렬하지 못했습니다(오류 1004: ...)`로 거절된다(필터를 허용한 보호에서
  결과내도 엑셀의 보호 오류로 끝난다 - 실측). 일반 범위는 바로 오른쪽 열이 비어 있을 때만 보조열로 쓰고(아니면 안내 후 건너뜀),
  `Range.Sort`는 생략한 인수를 시트의 마지막 정렬 설정에서 가져오므로(좌우 정렬 뒤 행이 정렬되지 않음 - 실측) 방향을 명시한다.
  표는 빈 오른쪽 열을 `lo.Resize`로 잠시 편입했다 되돌린다(인접 셀 쓰기는 표 자동 확장, 표 밖 열 키 정렬은 1004).
  오른쪽 열이 차 있는 표만 `ListColumns.Add/Delete`(실 fixture 86ms 대 Resize 8ms). `CustomOrder`/`AddCustomList`는
  콤마 분해/등록 한도로 기각. 실 fixture 91k행 추가 비용: 일반 범위 붙여넣기 20/200/2000개 12/18/82ms, 표 17/48/113ms,
  가시 8.2만행이 3천 Area로 흩어진 최악 437ms. 많은 행이 옮겨지면 다음 필터 1회가 재스캔(+80ms).
- **수식**(`modApply.SortSafeFormulas`): 본문(필터 범위에서 머리글과 표의 요약 행을 뺀 행)에 정렬하면 값이 달라질 수 있는
  수식이 있으면 정렬하지 않고 필터만 건 채 안내한다. 표의 특정 칸이나 다른 행을 가리키는 수식은 정렬 뒤 다른 행의 값을
  읽고(필터로 숨은 행의 계산값도 바뀐다) 글자는 그대로라 알아챌 수 없다(실측). 같은 행에서 정렬되는 범위 안의 칸만 참조하는
  수식은 값이 유지되므로 허용한다(실측: 같은 행 계산, 열 전체를 찾는 VLOOKUP/SUMIF/RANK, 표의 `[@열]`, 다른 시트의 같은 행).
  같은 시트에서 범위 밖 열의 같은 행(`=G2`, R1C1 `RC[3]`)은 정렬 뒤 다른 행을 읽어 값이 바뀐다(실측 2026-12-06) - 같은 행 참조
  (`RC`, `RC[n]`, `RCn`)마다 가리키는 열이 필터 범위 밖이면 거절한다(다른 시트의 `!` 바로 뒤는 받고, 앞뒤에 글자가 붙어 가려낼 수 없으면 거절, 회귀 소유자 `Test_PO_SameRowOutside`). 자기 시트 이름이 붙은 같은 행 참조(`=Sheet1!B2`, R1C1 `Sheet1!RC[-1]`)는 범위 안의 열이어도 정렬 뒤 주소가 그대로라 다른 행을 읽는다(실측 2026-12-06: 8행 중 5행, 일반 범위와 표 모두) - `!` 앞이 자기 시트 이름으로 끝나면 거절한다. **판별은 R1C1 글자**: 다른 행이나 고정된
  행을 가리킬 때만 R 뒤에 대괄호나 숫자가 붙는다(`R[-1]C`, `R2C3`). 여기에 `OFFSET(`, `INDIRECT(`, `ROW(`를 더해 거절한다
  (연번 `=ROW()-1`도 거절 - `=INDEX(C:C,ROW()-1)`과 글자로 구분되지 않는다, 사용자 결정). 다른 시트의 고정 범위나 고정 칸
  (`$A$1`)을 가리키는 수식은 안전해도 거절된다. 상대 참조로 정의한 이름은 놓친다. 열마다 수식 하나만 읽고 나머지는
  `ColumnDifferences`로 같은 수식인지 본다(10만 행 x 10열: 값만 14ms, 수식 5열 137ms. `SpecialCells(수식)`는 수식이 많으면
  690ms라 첫 칸이 값인 열에만 쓴다). 한 열에 서로 다른 수식이 섞였거나 다른 칸 조각이 1000개를 넘으면 따져 보지 않고
  거절하고, 보호된 시트는 수식이 있으면 거절한다. 표 밖에서 표를 가리키는 수식은 보지 않는다(손으로 정렬해도 같은
  결과다 - 사용자 결정).
- 실패는 창의 옵션이면 필터를 유지한 채 `WarningMessage`로, 키면 `NoApplyMessage`로 안내한다(정렬 시점에는 RunFilter가 중단 키를 막고 있다. 직접 호출 시의 오류 18만 호출부로 전파).
- **실행 취소(Ctrl+Z, 키와 창 공통)**: 보조열의 키를 `순번 x (행 수 + 1) + 원래 자리`로 써서 행마다 키가 다르고, 정렬 뒤 보조열을 한 번 읽어 행마다 원래 자리를 기억한다(10만 행에서 눈금 16 ms 아래). `ShowResult`가 정렬했으면 마지막에 `Application.OnUndo "행 순서 맞춤 취소"`를 건다. 되돌리기(`modApply.UndoRowOrder`/`UndoRowOrderCore`)는 원래 자리를 보이는 행의 보조열에 써서 같은 길로 다시 정렬한다(실측: 숨은 행을 포함한 값, 수식, 색, 숨김이 전과 같다 - `docs/reference/2026-12-05_stack_probe_findings.md`). 정렬 직후와 견주어 대상 열의 값이나 보이는 행, 표나 본문에 걸친 자동 필터 범위의 주소(행을 더하면 바뀐다 - 기억한 주소로 되돌리면 표가 줄어든다)가 바뀌었으면 되돌리지 않고 `행 순서 맞춤 뒤에 표가 바뀌어 되돌리지 않았습니다.`로 알린다. 거절된 정렬은 표가 그대로라 앞의 되돌리기를 지우지 않는다(거절된 실행 뒤에도 엑셀의 실행 취소 목록에 `행 순서 맞춤 취소`가 남는다 - 실측). 엑셀의 실행 취소 목록은 실행 취소 단추(`CommandBars.FindControl(ID:=128)`)의 펼침 목록으로 헤드리스에서 읽는다(`Test_CM_MenuActionsRun`). 10만 행: 순서 맞춤(맞추기 포함) 범위 361 ms/표 482 ms/보이는 조각 2만 889 ms, 되돌리기 118/185/720 ms. 실제 Ctrl+Z 키 입력과 창에 포커스가 있는 채의 Ctrl+Z는 재지 못했다. 회귀 소유자: `Test_PasteOrder`, `Test_KS_RowOrderUndo`, `Test_KS_RowOrderGuards`.

### 보이는 칸 복사 계약 (docs/tasks/2026-12-01_multiarea_copy_probe.md)

- Excel은 다중 영역 복사의 텍스트/HTML/Biff12를 감싸는 사각형 전체로 렌더하고(사이 행 포함), 엑셀 안 붙여넣기만
  내부 원본 참조로 압축한다. 렌더는 Excel 소유의 지연 렌더라 형식 일부만 고칠 수 없다.
- 그래서 `modCompactCopy`는 연속 영역마다 `Range.Copy` -> 텍스트를 받아(서식/따옴표/숨김 행 제외가 Excel 그대로)
  `modInputParse.SplitGrid`로 필드를 나누고 보이는 행/열 좌표로 다시 모은 뒤, **복사 모드를 끄고**
  클립보드를 텍스트로 덮어쓴다. 복사 모드를 남기면 엑셀 안 붙여넣기가 마지막 영역을 붙인다.
- 결과: 보이는 행/열만, 행/열 번호 순(선택 순서 무시), 겹친 선택은 한 번, 열 전체 선택은 UsedRange까지.
  엑셀 안에 붙이면 값만 들어간다(서식 유지는 일반 Ctrl+C 몫). 우클릭 메뉴 없음. 회귀 소유자: `Test_CompactCopy`.
- **클립보드 경합**: 클립보드 감시 프로세스(Logi Options+, 클립보드 기록 svchost)가 변경 직후 클립보드를 잡아
  복사 300회 중 약 3%가 열기 실패했다. `ClipboardAPI`는 열기를 2초 재시도하고(0.5초를 넘긴 경우가 있었다), 엑셀 복사 중인데
  텍스트 형식이 없으면 0.5초까지 다시 읽고 실패로 돌려준다(`TryGetClipboardText` - 다른 프로세스가 잡은 뒤 텍스트 형식이 없는 채로
  2초 넘게 남는 경우가 있었다, 실측 2026-12-06). 복사 직후 거르기/순서 맞춤 400회: 고치기 전 목록 못 읽음 3/복사 모드 잃음 9/
  텍스트 다름 2, 고친 뒤 4/0/4(고친 뒤의 4는 처리기 전에 이미 텍스트 형식이 없던 복사로, 읽지 못했다고 알리고 그대로 둔 것). 보이는 칸 복사는 `Range.Copy`가
  반영되지 않아 이전 영역 내용이 남는 경우를 막으려고 Link(`[통합문서]시트!R1C1`)가 이 영역을 가리킬 때까지
  1초 동안 다시 복사한다. Link를 텍스트보다 먼저 확인해야 텍스트도 이 복사의 것이다.
- **Link의 이름은 ANSI(실측)**: Excel은 Link를 ANSI로 쓰고 CP949에 없는 글자를 비슷한 글자 대체 없이 `?`로 바꾼다
  (간체/e 악센트/NBSP -> `?`, 이모지 -> `??`). `StrConv` 왕복은 비슷한 글자로 바꾸므로(e 악센트 -> e) 쓰지 못한다.
  이름을 Link와 견줄 때는 `ClipboardAPI.LinkName`(글자별 왕복, 안 돌아오면 `?`)을 거친다. `modCopySource.LinkSource`는
  서로 다른 이름이 같아질 수 있어 열린 통합 문서/시트 중 하나로 정해질 때만 원본으로 쓴다(아니면 텍스트 경로).
  회귀 소유자: `Test_CC_LossySheetName`, `Test_VP_LossyLinkName`.
- **숨김이 섞인 영역(3차 실측)**: 필터는 Link를 보이는 셀 사각형으로 줄이고, 수동 숨김 행으로 시작하면 텍스트 앞에
  빈 줄이 붙는다. 그래서 통째 복사는 Link가 범위 또는 보이는 사각형이고 텍스트가 보이는 행 x 열과 꼭 맞을 때만 쓰고,
  아니면 `SpecialCells(xlCellTypeVisible)`의 완전히 보이는 조각마다 복사한다(필터 연속 범위는 통째 1회로 끝남).

### 보이는 칸 붙여넣기 계약 (docs/tasks/2026-12-01_filtered_paste_probe.md)

- Excel의 여러 행 붙여넣기는 필터/수동 숨김/표, 엑셀 복사/외부 텍스트 모두 숨은 행을 덮어쓴다. 한 값 붙여넣기와
  채우기만 필터를 존중하고 수동 숨김은 무시한다. `modVisiblePaste`는 숨김 이유와 무관하게 활성 셀부터 보이는 행/열에만 쓴다.
- **원본 2경로**: 같은 Excel의 복사 중(`CutCopyMode` 켜짐)이고 Link 원본을 찾으면 텍스트를 보지 않고 원본의 보이는
  행 x 열을 `Value2`로 쓴다(서식 반올림 없음, 텍스트는 Excel이 바꿔 버린 것만 `'` 접두로 지킴). 아니면 클립보드 텍스트를
  입력처럼 쓴다(Excel 텍스트 붙여넣기와 같은 변환, 텍스트 서식 셀 유지). Ctrl로 띄엄띄엄 고른 원본은 Link가 감싸는
  사각형이라 사각형 전체가 들어간다(Excel 텍스트와 같음). 원본 모양을 텍스트에서 얻지 않는 이유: 수동 숨김 행으로 시작하면
  텍스트 앞에 빈 줄이 붙고(3차, 4차 실측), 수동 숨김 열로 시작하면 한 줄로 뭉친다(5차 실측). 원본의 끝은 Excel 텍스트처럼
  사용 범위 끝에서 자른다(열/행 전체 선택이 104만 행으로 번지지 않게).
  회귀 소유자: `Test_VP_SourceLeadingHidden`, `Test_VP_SourceLeadingHiddenCol`, `Test_VP_SourceWholeColumn`.
- **범위**: 표 안이면 표 본문 끝, 자동 필터 범위 안이면 그 끝까지. 붙여넣을 행이 남은 보이는 행보다 많으면 아무것도 쓰지 않는다.
  열은 오른쪽으로 숨긴 열을 건너뛴다. 연속 보이는 행 x 열 묶음마다 배열 한 번에 쓴다.
- **남은 보이는 행 알림**(설계 `docs/tasks/2026-12-05_join_surface_design.md`의 N4): 붙인 뒤 필터 범위(위의 끝까지)에 보이는 행이
  남으면 상태 표시줄에 적는다: `보이는 칸 붙여넣기: 3행 x 1열, 아래에 보이는 행 1개 남음`. 거절이 아니라 알림이다(중간부터 붙이는
  정상적인 경우가 있다). 키가 겹친 받는 표(A, B, B, D에 값 3개)는 거절 없이 한 행씩 밀려 들어가는데(실측 D1, D4) 이 꼬리가 그것을
  드러낸다. 남지 않거나 필터 범위 밖(손으로 숨긴 행만 있는 범위 포함)이면 꼬리가 없다. 셈은 보이는 첫 열의 보이는 칸
  (`SpecialCells`, 10만 행 조각 5만 개에 +10 ms 안팎. 행마다 숨김을 읽으면 250 ms - 실측), 한 칸이거나 보호된 시트면 행마다 읽는다.
  회귀 소유자: `Test_VP_RowsLeft`.
- **보이는 행 판정**: 보이는 칸 복사, 붙여넣기의 받는 쪽, 복사 원본(`SourceGrid`)은 `modCopySource.VisibleRowNos`로
  보이는 열 하나의 보이는 칸 조각(`SpecialCells`)을 한 번 물어 행 번호를 얻는다(10만 행: 조각 1개 4 ms, 5만 개 109 ms.
  행마다 숨김을 읽으면 227 ms - 실측. 순서까지 행마다 읽은 결과와 같다). 범위의 `Hidden`은 섞여 있어도 Null이 아니라
  참/거짓 하나라 표시 형식처럼 반씩 갈라 찾을 수 없다(실측). 한 칸, 숨긴 열, 보호된 시트는 행마다 읽는다.
  회귀 소유자: `Test_VP_VisibleRowNos`.
- **실행 취소**: 쓰기 전 대상 셀의 값(수식이면 수식)과 표시 형식을 저장하고 `Application.OnUndo`로 Ctrl+Z에 연결한다.
  쓰기 중 오류도 이 스냅숏으로 되돌린다. 스냅숏과 되돌리기는 쓰기와 같은 묶음(보이는 행 묶음 x 열 묶음) 단위다:
  수식이 없고 표시 형식이 하나인 묶음은 값 배열과 형식을 한 번에 읽고 쓰고, 섞인 묶음(`HasFormula`/`NumberFormat`이 Null)과
  한 칸짜리 묶음은 칸마다 한다(10만 행 한 열 되돌리기 3.1초 -> 0.2초 - 실측). 되돌릴 때 지금 형식이 원래와 같으면 형식을 쓰지 않는다:
  같은 형식을 다시 써도 쓰기 값이 그대로 든다(5만 칸 668 ms, 읽기는 129 ms). 묶음이 칸인 한 줄 건너 한 줄 5만 행의 되돌리기가
  한 열 1.4초 -> 0.6초, 세 열 1.9초 -> 0.75초이고, 붙인 값이 형식을 바꿨으면(날짜꼴 글자) 읽기가 더해져 1.6초 -> 1.7초다(실측).
  회귀 소유자: `Test_VP_Undo`(섞인 묶음), `Test_VP_UndoBlock`(묶음 단위). 되돌리기(`UndoVisiblePaste`)는 `xlDisabled`로 중단 키를 막고 화면 갱신과
  계산을 멈춘 채 끝까지 되돌린다. 회귀 소유자: `Test_VisiblePaste`.

### 열 맞춤 계약 (docs/tasks/2026-12-03_col_align_design.md, 실측 docs/reference/2026-12-03_col_probe_findings.md)

v1.2.0부터 정식 기능이다. 실제 Ctrl+Z 키 입력, Ctrl+Shift+H 충돌, 확인 창 모양과 Enter, 우클릭 메뉴의 구분선 위치는
손으로 확인한 기록이 없다(2026-12-04 사용자 결정으로 건너뜀). 자동 테스트는 이 넷을 재지 못한다.

- **결과는 목록에만 달려 있다**: 목록에 있는 열은 보이고(미리 숨겨져 있었어도) 목록 순서로 대상의 첫 열부터 채운다.
  나머지는 원래 순서로 뒤에 숨긴다. 같은 이름 머리글은 모두 가져온다. 비교는 행 거르기와 같은 매칭 키다(`NormKey`:
  칸 안 줄바꿈을 공백으로 바꾼 뒤 `modTextKey.MatchKey`, 실측 원장 12번, 설계 `docs/tasks/2026-12-05_join_surface_design.md`의
  "정할 것" 8번(B4)): 앞뒤 공백/대소문자/줄바꿈에 더해 전각/반각(`금액（원）` = `금액(원)`), `㎏` = `kg`, `₩` = 역슬래시도 같다
  (실측 16쌍 `docs/reference/2026-12-05_stack_probe_findings.md`, 회귀 소유자 `Test_CA_PairTable`). 그래서 폭만 다른 같은 이름의
  머리글 두 열이 한 표에 있으면 둘 다 온다. CRLF가 든 머리글은 공백 둘이 되어 공백 하나짜리 이름과 맞지 않는다(그대로 둔다).
  숫자/날짜 머리글은 Value2와 표시 문자열(`RenderValueKey`, 숨긴 열의 `.Text`는 빈 문자열) 어느 쪽이든 맞으면 같고
  (표시 문자열도 매칭 키라 전각 숫자 목록이 맞는다), 확인 창에는 표시 문자열 그대로 적는다.
- **옮기는 방법**: 정렬이 아니라 범위 부분의 열을 잘라내어 끼워 넣는다(표에서 되고 열 간 수식이 따라온다. 좌우 정렬은
  표에서 1004이고 열 간 수식을 `#REF!`로 만든다). 범위 밖 셀은 움직이지 않는다. 너비와 숨김은 위치에 남아 직접 옮긴다.
  **Range 변수는 옮겨진 셀을 따라가며 모양이 바뀐다(실측)** - 옮긴 뒤에는 기억한 주소로 범위를 다시 잡는다.
- **끼워 넣는 자리**(`MoveCol`): 첫 열과 마지막 열 자리는 바로 안쪽에 끼운 뒤 가장자리 열을 그 뒤로 넘긴다. 범위의 바깥
  가장자리에 끼운 열은 표 전체를 가리키던 범위 참조에서 빠지고(`=SUM(A2:E2)`가 `=SUM(C2:E2)`) 되돌려도 안 돌아온다(실측).
  2열 범위는 안쪽 자리가 없어 그대로 끼운다.
- **대상**(`TargetArea`): 표(본문이 없어도), 자동 필터 범위, `AutoFilterCandidate`가 고른 현재 영역 순. 필터 없는 일반 범위는
  맞춤이 성공한 뒤에만 필터를 켠다(0건/이미 맞음/취소/실패에서 끌 것이 없다). 보호된 시트는 시작 전에 안내한다.
- **목록**(`HeaderNames`): 복사 중이고 Link 원본을 찾으면 원본의 첫 보이는 행(한 열이면 그 열), 아니면 클립보드 텍스트의
  이름이 나온 첫 줄(한 열짜리면 전체). 숨긴 열로 시작하는 여러 행 복사는 텍스트가 한 줄로 뭉쳐 데이터가 섞인다.
- **필터**: 옮길 것이 있을 때만 조건을 푼다(필터로 숨은 행이 있으면 옮기기가 1004). 시트 자동 필터는 껐다가 같은 범위에
  다시 켠다(켠 채 첫 열 자리에 끼워 넣으면 필터 범위가 오른쪽으로 밀린다). 다른 범위의 필터는 건드리지 않는다.
  숨김만으로 끝나면 조건을 그대로 둔다. 풀린 조건은 되돌리기로 돌아오지 않고 확인 창이 미리 알린다.
- **병합**: 옮길 것이 있고 범위에 병합된 칸이 있으면 시작하지 않는다. 병합 칸의 열을 떼어 옮기면 1004이고, 병합 칸 사이에
  끼워 넣으면 오류 없이 병합이 풀리며 되돌려도 돌아오지 않는다(실측).
- **수식**: 옮길 것이 있고 본문(표는 `DataBodyRange`, 범위는 머리글 아래)에 수식이 있으면 시작하지 않는다
  (`Utilities.AnyFormula`). 표의 일부 열만 가리키는 범위 참조(`=SUM(B2:D2)`)는 옮기면 글자가 바뀌고 되돌려도 안 돌아온다(실측).
  숨김만으로 끝나면 진행한다. 표의 요약 행(구조적 참조)과 표 밖의 수식은 보지 않는다(사용자 결정). 표 밖 수식의 실측:
  한 칸/한 열/표 전체 너비 참조는 따라가거나 그대로이고, 일부 열 범위와 그런 이름 정의는 글자가 바뀐 채 남으며,
  열 전체 참조(`C:C`)와 열 번호를 박은 수식(VLOOKUP의 n번째 열)은 맞춘 동안 다른 열을 읽고 되돌리면 돌아온다.
- **되거나 안 되거나**: 옮기기부터 `xlDisabled`, 오류는 이동 기록을 역순으로 되옮겨 원래대로 둔다.
- **복사 상태**: 열 옮기기와 필터 켜기가 복사 모드와 클립보드를 지우므로 끝난 뒤 원본을 다시 복사한다. 대상 범위 안의
  원본과 텍스트만 있던 클립보드는 텍스트로 되살린다(`modCopySource.OutsideSource`, `RestoreCopy`).
- **실행 취소**: `Application.OnUndo`. 맞춘 직후의 머리글과 다르면(그 사이 열이 바뀜, 같음은 위 매칭 키라 폭만 바꾼 머리글은 같은 열로 보고 되돌린다) 되돌리지 않고 안내한다. 이번에 켠
  필터는 끈다. 100행 x 200열 20개 맞춤 557 ms, 되돌리기 377 ms.
- **확인 창**: 핸들러(`ColAlign`)만 `MsgBox`를 띄운다. 계획(`PlanAlign`), 문구(`ConfirmText`), 실행(`ApplyAlign`),
  되돌리기(`UndoCore`)는 창 없이 테스트한다. 회귀 소유자: `Test_ColAlign`.
  목록의 한 이름에 열이 둘 이상 맞으면 `숨길 열` 아래에 `  같은 이름의 머리글: 금액(2열)`을 적는다(보이는 열이 목록보다 많아
  두 열을 붙이면 거절 없이 한 열씩 밀린다 - 실측 같은 문서 "같은 이름의 머리글이 둘일 때"). 이름은 맞은 첫 열의 머리글이고,
  그런 이름이 여럿이면 한 줄에 `, `로 잇는다(`PlanAlign`의 `Dups`, 다섯 개 넘으면 `외 N개`). 회귀 소유자: `Test_CA_ConfirmText`.
- 한계: 숨김과 너비는 시트 열 단위라 같은 열에 걸친 표 밖 데이터도 함께 숨고 너비가 바뀐다. Ctrl+Z를 놓치면 열 순서가
  남는다.

## Conventions specific to this codebase

- 주석·로그·사용자 문자열은 전부 **한국어**.
- 기능 이름은 여섯이다(설계 `docs/tasks/2026-12-05_join_surface_design.md`의 "정할 것" 1번): 행 거르기(창은 행 거르기 설정), 행 순서 맞춤, 없는 값 복사, 열 맞춤, 보이는 칸 복사, 보이는 칸 붙여넣기. 상태 표시줄과 실행 취소 문구가 이 이름을 쓴다. 알림 창 제목은 `UnivFilter` 하나(`AutoCloseMsgBox_Popup`이 고정)이고 종류는 본문으로 가른다. 스스로 올린 오류(vbObjectError 기반)는 번호 없이 설명만 보인다.
- 모듈 헤더/프로시저 `@desc`는 상위 `VBA_Projects/CLAUDE.md` §2 스키마를 따른다.
- em dash(U+2014)/이모지 등 CP949 밖 문자 소스 사용 금지 — `vbaloop push`가 거부. 원화 기호는 `ChrW(8361)`.
- VBA `And`/`Or`는 단락평가가 없다 — Null/Nothing 가드는 중첩 If로.
- 폼 기능키는 F1~F4(모드)와 F5(실행)뿐이다. **옵션 항목과 옵션 펼치기에는 기능키를 붙이지 않는다**(신규 옵션 포함).
- 폼은 **모드리스**(`.Show vbModeless`). `G_OpenForms` 재활성화 경로를 이해하기 전에 모달 전환 금지.
- 문자열 간접 호출(OnKey/OnAction/OnTime)은 모두 `Utilities.MacroRef("모듈.프로시저")`로 통합 문서까지 한정한다 (다른 열린 통합 문서의 동명 매크로와 분리). 대상 Sub 이름을 바꾸면 그 문자열도 함께 갱신.
- `Public` const/enum 전역: `LogLevel`(modLogger). 구 `FilterDataType`/`ModePolicy`는 삭제됨.

## 설계 문서

- `docs/tasks/2026-12-04_match_key_impl.md` — 매칭 키 구현 기록: 설계안과 달라진 것, 비용 실측, 권고대로 정한 것
- `docs/tasks/2026-12-03_col_align_design.md` — 열 맞춤 확정 설계(ColFilterTest 사본) + UnivFilter 구현에서 달라진 것
- `docs/tasks/2026-07-10_text_bypass_plan.md` — .Text 우회 + 고정비 감량: P11/P12 캐논 게이트, 행숨김 이력 .Text 저하 실측, 증분 패치 (완료)
- `docs/tasks/2026-07-10_lazy_universe_design.md` — 지연 우주 재설계: 실측 기록 + 스테이지 구현 (완료)
- `docs/tasks/2026-07-09_cache_fingerprint_design.md` — 캐시 지문 재설계 관측기록 + 결정 (P8 실측 완료)
- `docs/tasks/2026-07-09_cache_fingerprint_impl_plan.md` — 캐시 지문 구현 계획 (승인, 스테이지 A~D)
- `docs/tasks/2026-07-09_engine_rebuild_plan.md` — 백지 재설계 승인 플랜 + 스테이지 기록
