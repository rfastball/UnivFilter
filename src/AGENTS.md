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
- 모듈 삭제(prune) 직후 스위트가 이유 없이 크래시하면 stale p-code 의심: 재push + `vbaloop session stop/start`.
- 수동 동기화 도구는 폐지했다. 소스 동기화는 vbaloop push/pull/diff만 사용한다.

## 실측 원장 (설계의 유일한 근거 - 수정 전 필독)

AutoFilterTest 프로젝트가 측정한 사실이 이 엔진의 존재 이유다:
- 61-포맷 전수: `../../AutoFilterTest/src/docs/reference/winner_table.csv`
- 갭 프로브 P1~P6: `../../AutoFilterTest/src/docs/reference/gap-probe-findings.md`

핵심 사실:
1. **AutoFilter 등호/xlFilterValues는 렌더링된 표시 문자열로 매칭한다** (값 아님).
   표시가 같으면 타입 불문 충돌(숫자 1,000 = 텍스트 "1,000"), 표시가 다르면 같은 값도 분리(0.50 vs 50%).
2. 표시 키 규칙: `*` 패딩 서식(회계)은 `TEXT(Value2, fmtLocal에서 ! 제거)` 접힌형이 키,
   그 외는 `Range.Text`가 키. #-런(좁은 열)은 AutoFit 재독. 접힌형은 배열 안에서도 매칭된다.
3. 날짜 전용 경로 불필요: Criteria2 날짜 페어는 이 환경에서 1004, 표시 문자열 배열이 날짜를 직접 매칭.
4. 배열 용량 사실상 무제한(20k/39ms). **255자 초과 항목만 조용히 0건** → 등호 스칼라(<=2건) 특례.
5. 빈칸은 배열 항목 `"="`로 포함.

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
적용      = xlFilterValues(matched)            [포함]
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

- 키 여섯 문장: 거르기 넷 Ctrl+Shift+Q(포함, 새검색)/W(제외, 새검색), Ctrl+Alt+Shift+Q(포함, 결과내)/W(제외, 결과내), 행 순서 맞춤 Ctrl+Shift+A, 없는 값 복사 Ctrl+Shift+E. 얇은 처리기가 `modShortcuts.KeyFilter`에 인자를 글자 그대로 넘긴다. 완전일치 고정, 창의 모드와 순서 정렬 값은 읽지도 바꾸지도 않고 자동보정만 따른다(`Test_KS_IsolationAndCopy`).
- 행 순서 맞춤(`RunFilter`의 `bMatchOnly`+`bPasteOrder`): 필터는 그대로 두고 보이는 행을 목록 순서로 놓는다(목록에 없는 행은 원래 순서로 뒤). 필터 없는 일반 범위에서도 되고 필터를 켜지 않는다. 상태 표시줄 `행 순서 맞춤: 3건 찾음(4행), 없는 값 1건, 목록에 없는 96행은 뒤에`. 보이는 행에 맞는 값이 없거나 정렬을 거절하면 표는 그대로다(`Test_KS_RowOrder`). 필터 없는 일반 범위의 첫 줄에 빈 칸이 있으면(제목 줄, 병합 포함) 머리글을 짐작하지 않고 `KeyFilter`가 알린 뒤 Nothing을 돌려준다(`Test_KS_RowOrderTitle`).
- 없는 값 복사(`modShortcuts.MissingCopy`): 목록에만 있는 값(열 전체 기준)을 클립보드에 넣는다. 표는 건드리지 않고, 0건이면 클립보드를 그대로 둔다. 알림은 상태 표시줄뿐(`Test_KS_MissingSame`).
- 복사 상태는 `RunFilter`(키와 창 공통)가 들어올 때 읽어 두고 나갈 때 되살린다(`modCopySource.RestoreCopy`, 다시 복사한 텍스트가 다르면 텍스트로). 클립보드 읽기는 경합으로 실패할 수 있어 읽었는지를 따로 받고(`ClipboardAPI.TryGetClipboardText`), 읽지 못한 텍스트로는 덮어쓰지 않는다.
- **남는 행이 없으면 걸지 않는다(키와 창 공통)**: 맞는 값 0건(포함/제외), 또는 제외하면 남는 행이 없을 때 아무것도 적용하지 않고 알린다. 새검색은 열 전체 기준, 결과내는 지금 보이는 행 기준이다. 거르기는 없는 값을 클립보드에 쓰지 않는다.
- **결과내는 지금 보이는 표 안에서 거른다**(`RunFilter`의 `bStack`): 보이는 행만 새 시트에 복사해 거른 것과 같다. 보이는 행에서 다시 맞추고(`clsColAsset.VisibleOnly`) 남길 행의 표기를 이 열의 조건으로 건다(다른 열 조건은 그대로, 행을 직접 숨기지 않는다). 건 뒤 전에 안 보이던 행이 나타나면 그대로 두고 경고한다(값 목록 아닌 조건이 풀림/손으로 숨긴 행). 열에는 있지만 숨은 행에만 있는 값은 없는 값과 따로 알린다. 회귀 소유자: `Test_Stack`.
- 자동 필터 켜기(`modUnivFilter.EnsureAutoFilter`): 표 밖이고 시트에 자동 필터가 없으면 폼/퀵 진입 시 `CurrentRegion`(2행 이상)에 켠다. 다른 범위에 필터가 있으면 켜지 않는다(시트당 1개 - 기존 조건 보존). 퀵이 걸지 않았거나(남는 행 없음)/오류/빈 클립보드면 켰던 필터를 끈다. 창은 그 창이 켠 필터를 걸린 조건 없이 닫으면 끈다(B2, `PrepareFilterForm`/`ReleaseAutoFilter`). 같은 시트에 열린 다른 창이 있으면 그 창에 넘긴다(시트가 지워진 창은 건너뛴다). Excel은 필터를 켤 때 복사 모드와 클립보드를 비우므로 `SetAutoFilter`가 복사 중이면 Link 원본을 다시 복사한다. 회귀 소유자: `Test_PL_EnsureAutoFilter`.
- 타입 잠금(HYBRID/ROUNDED/DATE)은 **제거됨** — 표시 키 매칭에서는 어떤 열이든 완전일치가 안전하다(실측 P5/P6). 부활시키지 말 것.
- 단축키/메뉴 바인딩: `현재_통합_문서.Workbook_Open`이 `modShortcuts.BindKeys True`로 `KeyBindings`의 키를 걸고 SetupContextMenu, 해제는 Workbook_BeforeClose(`BindKeys False`).
  **단축키 바꾸기**: 기본 키는 `DefaultBindings`(키, 매크로, 기능 이름)이고 `KeyBindings`가 사용자 저장값(`GetSetting("UnivFilter", "Keys", 매크로 이름)`, 빈 문자열은 끈 키)으로 덮는다. 기본값과 같은 키는 저장하지 않는다(`SetKey`가 지운다). `SetKey`는 저장만 하고 우리 열 기능끼리 겹치는 키만 거절한다(Excel 자체 단축키와의 겹침은 알 길이 없다). 거는 일은 `BindKeys`뿐이다: `frmKeys`(행 거르기 설정 창의 옵션 `단축키 바꾸기...`, 모달)가 열릴 때 모두 풀고 닫힐 때 바뀐 키로 다시 건다. 틀린 저장값은 `BindKeys`가 오류 없이 건너뛴다. 받는 키는 `KeyFromCode`의 Ctrl/Alt가 든 글자, 숫자, F1~F12. `frmKeys`의 원본은 `forms/frmKeys.json`, `forms/frmKeys.vba`(`vbaloop form build --force`로 다시 만든다). 창에서 실제로 키를 눌러 잡는 것(Ctrl+Alt+Shift 조합 포함)은 손으로 확인한 기록이 없다. 회귀 소유자: `Test_CM_KeyOverride`, `Test_CM_KeysForm`.
  우클릭 메뉴는 네 줄: `값 목록으로 행 거르기...`(창) / `복사한 목록대로 행 순서 맞추기` / `복사한 머리글대로 열 맞추기` / `목록에서 이 열에 없는 값만 복사`.
  열린 통합 문서를 모두 닫으면 Excel이 VBA로 붙인 우클릭 메뉴를 지우므로(실측), `AppEvents_WorkbookActivate`가 매번 SetupContextMenu로 다시 붙인다(중복 없음은 Test_ContextMenu).

### 실행 중단과 설정 복원

RunFilter(폼/퀵 공용)는 EnableCancelKey를 xlErrorHandler로 바꾸어 Esc/Ctrl+Break를
오류 18로 받고, 실패 결과로 반환한다. 오류 처리/복원 동안 xlDisabled로 재중단을 막는다.
Utilities가 원래 계산/화면 갱신/이벤트를 복원한 뒤 호출자의 중단 설정을 돌려준다.
커서는 변경하지 않는다. 회귀 소유자는 Test_PL_RestoresSettings이며 실제 키 및 재중단
검증 기록은 [중단 복원 검증](docs/tasks/2026-10-22_interrupt_restore.md)에 있다.

### 모듈 지도

| 모듈 | 역할 |
|---|---|
| `modFilterRun` | 파이프라인 오케스트레이션 (폼/퀵 공용 진입점, 자가검증 포함) |
| `modInputParse` | 토큰화(개행/탭, 콤마는 구분자 아님) + 값 후보 해석(통화/괄호음수/%/날짜) |
| `modMatch` | 2레인 매칭: 완전일치는 렌더키 멤버십 스캔(행계수 부산물), 값 브리지는 RenderValueKey 후보키, 부분일치는 지연 인덱스 InStr |
| `modColumnScan` | 열 1회 스캔: 블록별 Application.Text(배열) 벌크로 캐논 렌더키 배열 생산 (에러=코드매핑/불리언=TRUE·FALSE/@숫자=General - P11/P12). `ComputeSignature`(값싼 prefix)/`BuildAssetFromSig`(suffix) 분할, `TryPatchAsset`(증분 재렌더), 병리적/벌크실패는 셀별 폴백(fmtLocal+WText 캐논, .Text 아님) |
| `modApply` | xlFilterValues 단일 Tier 적용, 255자 특례, 조건 풀기, 가시행 계수와 행별 보임 표시(결과내), 목록 순서 정렬과 그 실행 취소(OnUndo) |
| `modReport` | 상태/없는 값/보정/경고 메시지 구성 + 없는 값 클립보드 복사(없는 값 복사 키용) |
| `modCache` | 자산 캐시 + 지문 신선도 관측. 불일치면 값만 변경 시 **증분 패치**(변경 행만 재렌더, 1,000행 상한), 그 외 **투명 재스캔** (이벤트/세대 없음) |
| `clsColAsset` | RenderedVec(행별 렌더키) + 지연 인덱스(Displays/ValueMap/RowCountByKey) + BlankCount + 지문 스탬프 + 멤버십 스캔 프리미티브(ScanOne/ScanCount) + 숨은 행을 비운 사본(VisibleOnly, 결과내) |
| `clsColSig` | 열 지문: RowCount + ContentVec(Value2 배열) + 서식rep. `Matches` 저장-비교(충돌0) |
| `frmFilter01` | UI 전용: Range 주입받아 RunFilter 위임, 결과 팝업 |
| `modUnivFilter` | 셀 기준 대상 해석/폼 재사용/메뉴/폼 위치(DPI), 전역 상태 G_LastExcludeMode/G_LastStackMode/G_OpenForms |
| `modShortcuts` | 단축키 표(`DefaultBindings`, 사용자 저장값을 덮은 `KeyBindings`)와 걸기/풀기(`BindKeys`), 키 바꾸기 부품(`SetKey`, `KeyFromCode`, `KeyLabel`), 키 여섯 문장 + U의 처리기. 공용 몸통 `KeyFilter`, 없는 값 복사 `MissingCopy` |
| `modCompactCopy` | Ctrl+Shift+C 보이는 칸 복사: 영역마다 Excel에 텍스트를 렌더시켜 보이는 셀만 행/열 좌표로 모아 TSV로 클립보드에 씀 |
| `modVisiblePaste` | Ctrl+Shift+V 보이는 칸 붙여넣기: 활성 셀부터 보이는 행/열에만 값을 쓰고 자체 실행 취소(OnUndo) 제공 |

인프라(불변): `LogShim`(vbaloop 관리), `modLogger`(기본 OFF), Win32 shim 3종, `Utilities.OptimizedMode`.

### Column data lifecycle + 지문(Signature) 계약

`modCache.GetColumnAsset(rng)`이 열 읽기의 단일 관문. 캐시 키는 `rng.Address(External:=True)`.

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
- **수동 인덱스 자산**: 테스트/벤치가 Init으로 직접 주입한 자산은 기존 ValueMap 조회를
  유지한다. 실제 비어 있지 않은 열을 스캔한 자산은 이 경로를 사용하지 않는다.
- **부분일치**: 기존 표시키 부분 문자열 검색을 유지하며 값 보정을 하지 않는다.

회귀 소유자: Test_CS_FallbackMatch. 강제 폴백 훅과 분할 실패 지문을 사용해
Matched / Missing / Corrections 및 매칭 행수를 벌크 경로와 대조한다.

### 목록 순서 정렬 계약 (AutoFilterTest P18)

- **두 길이 같은 코드**: 창의 옵션 `G_PasteOrder`(세션 기본 OFF, 키는 읽지 않는다)는 거른 뒤에, 행 순서 맞춤 키는 거르지 않고 `SortVisibleByRank`를 부른다. 창의 옵션은 **포함 + 완전일치**에서만
  동작(부분일치는 키 하나에 여러 토큰이 걸려 순번이 모호, 제외의 가시행은 목록의 값이 아님).
- **순번**: `modMatch.ExecuteScan`이 `KeyRank`(표시키 -> 그 키를 처음 매칭한 토큰의 붙여넣기 순번,
  보정 후보키 포함, vbTextCompare)를 반환. 같은 순번 행은 원래 순서 유지(정렬 안정성 실측).
- **정렬**(`modApply.SortVisibleByRank`): 필터 중 정렬은 가시행끼리만 자리를 바꾸고 숨김행/필터는 그대로다.
  필터 범위 배열 쓰기는 가시 Area마다 첫 원소부터 다시 채우므로 **보조 순번열에 가시 Area별 조각 쓰기**
  후 네이티브 정렬 1회. 일반 범위는 바로 오른쪽 열이 비어 있을 때만 보조열로 쓰고(아니면 안내 후 건너뜀),
  표는 빈 오른쪽 열을 `lo.Resize`로 잠시 편입했다 되돌린다(인접 셀 쓰기는 표 자동 확장, 표 밖 열 키 정렬은 1004).
  오른쪽 열이 차 있는 표만 `ListColumns.Add/Delete`(실 fixture 86ms 대 Resize 8ms). `CustomOrder`/`AddCustomList`는
  콤마 분해/등록 한도로 기각. 실 fixture 91k행 추가 비용: 일반 범위 붙여넣기 20/200/2000개 12/18/82ms, 표 17/48/113ms,
  가시 8.2만행이 3천 Area로 흩어진 최악 437ms. 많은 행이 옮겨지면 다음 필터 1회가 재스캔(+80ms).
- **수식**(`modApply.SortSafeFormulas`): 정렬 뒤 다른 행을 읽을 수 있는 수식이 본문에 있으면 정렬하지 않는다. 같은 행에서 필터 범위 안의 칸만 참조하는 수식, 열 전체 참조, 표의 `[@열]`, 다른 시트의 같은 행은 허용한다. 같은 시트에서 범위 밖 열의 같은 행(`=G2`, R1C1 `RC[3]`)은 값이 바뀌므로(실측 2026-12-06) 같은 행 참조(`RC`, `RC[n]`, `RCn`)마다 열이 범위 밖이면 거절한다. 판별은 R1C1 글자이고 가려낼 수 없으면 거절 쪽이다(상세는 CLAUDE.md).
- 실패는 창의 옵션이면 필터를 유지한 채 `WarningMessage`로, 키면 `NoApplyMessage`로 안내하고, Esc(오류 18)만 RunFilter 중단으로 전파한다.
- **실행 취소(Ctrl+Z, 키와 창 공통)**: 보조열 키에 원래 자리를 붙여 정렬 뒤 한 번 읽어 기억하고, `ShowResult`가 마지막에 `Application.OnUndo "행 순서 맞춤 취소"`를 건다. 되돌리기(`modApply.UndoRowOrder`)는 원래 자리로 다시 정렬한다. 정렬 직후와 대상 열의 값이나 보이는 행, 표/필터 범위 주소가 다르면 되돌리지 않고 알린다. 거절된 정렬은 앞의 되돌리기를 지우지 않는다. 보이는 행은 필터 범위로 정해 보조열에 쓴다(숨긴 오른쪽 열). 회귀 소유자: `Test_PasteOrder`, `Test_KS_RowOrderUndo`, `Test_KS_RowOrderGuards`.

## Conventions specific to this codebase

- 주석·로그·사용자 문자열은 전부 **한국어**.
- 기능 이름은 여섯이다(설계 `docs/tasks/2026-12-05_join_surface_design.md`의 "정할 것" 1번): 행 거르기(창은 행 거르기 설정), 행 순서 맞춤, 없는 값 복사, 열 맞춤, 보이는 칸 복사, 보이는 칸 붙여넣기. 상태 표시줄과 실행 취소 문구가 이 이름을 쓴다. 알림 창 제목은 `UnivFilter` 하나(`AutoCloseMsgBox_Popup`이 고정)이고 종류는 본문으로 가른다. 스스로 올린 오류(vbObjectError 기반)는 번호 없이 설명만 보인다.
- 모듈 헤더/프로시저 `@desc`는 상위 `VBA_Projects/CLAUDE.md` §2 스키마를 따른다.
- em dash(U+2014)/이모지 등 CP949 밖 문자 소스 사용 금지 — `vbaloop push`가 거부. 원화 기호는 `ChrW(8361)`.
- VBA `And`/`Or`는 단락평가가 없다 — Null/Nothing 가드는 중첩 If로.
- 폼 기능키는 F1~F4(모드)와 F5(실행)뿐이다. **옵션 항목과 옵션 펼치기에는 기능키를 붙이지 않는다**(신규 옵션 포함).
- 폼은 **모드리스**(`.Show vbModeless`). `G_OpenForms` 재활성화 경로를 이해하기 전에 모달 전환 금지.
- `OnAction` 문자열 간접 호출: 컨텍스트 메뉴 → `CallFilterFromMenu`. 해당 Public Sub 이름 변경 시 `modUnivFilter`의 `.OnAction =` 할당도 함께 갱신.
- `Public` const/enum 전역: `LogLevel`(modLogger). 구 `FilterDataType`/`ModePolicy`는 삭제됨.

## 설계 문서

- `docs/tasks/2026-07-10_text_bypass_plan.md` — .Text 우회 + 고정비 감량: P11/P12 캐논 게이트, 행숨김 이력 .Text 저하 실측, 증분 패치 (완료)
- `docs/tasks/2026-07-10_lazy_universe_design.md` — 지연 우주 재설계: 실측 기록 + 스테이지 구현 (완료)
- `docs/tasks/2026-07-09_cache_fingerprint_design.md` — 캐시 지문 재설계 관측기록 + 결정 (P8 실측 완료)
- `docs/tasks/2026-07-09_cache_fingerprint_impl_plan.md` — 캐시 지문 구현 계획 (승인, 스테이지 A~D)
- `docs/tasks/2026-07-09_engine_rebuild_plan.md` — 백지 재설계 승인 플랜 + 스테이지 기록
