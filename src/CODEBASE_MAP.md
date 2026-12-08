# CODEBASE_MAP

모듈마다 맡은 일. 아키텍처와 실측 원장은 `CLAUDE.md`, 기능별 계약은 `docs/contracts/`.

| 모듈 | 역할 |
|---|---|
| `modFilterRun` | 파이프라인 오케스트레이션 (폼/퀵 공용 진입점, 자가검증 포함) |
| `modInputParse` | 토큰화(개행/탭, 콤마는 구분자 아님) + 표기 목록 읽기(`ReadNotation`: 숫자/날짜/시간, 목록 밖은 읽지 않음) |
| `modMatch` | 2레인 매칭: 완전일치는 멤버십 스캔(행계수 부산물. 평범한 글자는 렌더키 텍스트 비교, 그 밖은 매칭 키), 값 브리지는 RenderValueKey 후보키, 부분일치는 지연 인덱스 InStr + 매칭 키가 같은 표기 더하기 |
| `modColumnScan` | 열 1회 스캔: 블록별 Application.Text(배열) 벌크로 캐논 렌더키 배열 생산 (에러=코드매핑/불리언=TRUE·FALSE/@숫자=General - P11/P12). `ComputeSignature`(값싼 prefix)/`BuildAssetFromSig`(suffix) 분할, `TryPatchAsset`(증분 재렌더), 병리적/벌크실패는 셀별 폴백(fmtLocal+WText 캐논, .Text 아님) |
| `modTextKey` | 키와 검색어의 가장자리 ASCII 공백 다듬기(`TrimSpaces`), 평범한 글자 판별(`IsPlain`), 매칭 키(`MatchKey`/`FillMatchKeys` - Windows 정렬 키) |
| `modApply` | xlFilterValues 단일 Tier 적용, 255자 특례, 65,536개 한도 거부, 조건 풀기, 가시행 계수와 행별 보임 표시(`VisibleRowMask`, 결과내) |
| `modRowOrder` | 목록 순서 정렬(`SortVisibleByRank`: 보조 순번열에 쓰고 네이티브 정렬 1회), 정렬해도 값이 유지되는 수식인지 판정(`SortSafeFormulas`), 그 실행 취소(`UndoRowOrder`, OnUndo) |
| `modReport` | 상태/없는 값/보정/경고 메시지 구성 + 없는 값 클립보드 복사(없는 값 복사 키용) + 결과 알림(`ShowResult` - 폼/키 공용, 정렬했으면 OnUndo를 건다) + 상태바 표시와 소거 예약(전 기능 공용) |
| `modCache` | 자산 캐시 + 지문 신선도 관측. 불일치면 값만 변경 시 **증분 패치**(변경 행만 재렌더, 1,000행 상한), 그 외 **투명 재스캔** (이벤트/세대 없음) |
| `clsColAsset` | RenderedVec(행별 렌더키) + 지연 인덱스(RowCountByKey: 표기 -> 행수, 이진) + BlankCount + 지문 스탬프 + 멤버십 스캔 프리미티브(ScanOne/ScanCount, 매칭 키 판 ScanKeys) + 지연 매칭 키 배열(IsPlain이 False인 열만, 프리웜은 WarmMatchKeys) + 매칭 키가 같은 표기 묶음(AddKeyTwins, 부분일치용) + 숨은 행을 비운 사본(VisibleOnly, 결과내) |
| `clsColSig` | 열 지문: RowCount + ContentVec(Value2 배열) + 서식rep. `Matches` 저장-비교(충돌0) |
| `frmFilter01` | UI 전용: Range 주입받아 RunFilter 위임, 결과 팝업 |
| `frmKeys` | 단축키 바꾸기 창: 기능 목록에서 누른 조합을 `modShortcuts.SetKey`로 저장 (원본은 저장소 루트의 `../forms/`) |
| `modUnivFilter` | 셀 기준 대상 해석/자동 필터 켜기/폼 재사용/메뉴/폼 위치(DPI), 전역 상태 G_LastExcludeMode/G_LastStackMode/G_PasteOrder/G_OpenForms, 자동보정 설정 `ValueCorrection`과 우클릭 메뉴 보이기 `ContextMenuOn`(SaveSetting, 기본 켬) |
| `modShortcuts` | 단축키 표(`DefaultBindings`, 사용자 저장값을 덮은 `KeyBindings`)와 걸기/풀기(`BindKeys`), 키 바꾸기 부품(`SetKey`, `KeyFromCode`, `KeyLabel`), 키 여섯 문장 + U의 처리기 (대상/폼은 modUnivFilter 공용 진입점에 위임). 공용 몸통 `KeyFilter`(포함/제외, 새검색/결과내, 맞춰 보기만/순서를 인자 그대로 `RunFilter`에 넘김), 없는 값 복사 `MissingCopy` |
| `modCompactCopy` | Ctrl+Shift+C 보이는 칸 복사: 영역마다 Excel에 텍스트를 렌더시켜 보이는 셀만 행/열 좌표로 모아 TSV로 클립보드에 씀 |
| `modVisiblePaste` | Ctrl+Shift+V 보이는 칸 붙여넣기: 활성 셀부터 보이는 행/열에만 값을 쓰고 자체 실행 취소(OnUndo) 제공 |
| `modColAlign` | Ctrl+Shift+H 열 맞춤: 복사한 머리글 목록의 열만 보이게 하고 그 순서로 표 앞쪽에 잘라 끼워 넣음, 자체 실행 취소(OnUndo) 제공 |
| `modCopySource` | 엑셀 복사 원본 공용 부품: 클립보드 Link가 가리키는 원본 범위(`LinkSource`), 원본의 보이는 행 x 열 값(`SourceGrid`), 복사 상태 되살리기(`OutsideSource`/`RestoreCopy`). 보이는 칸 복사와 붙여넣기/열 맞춤/자동 필터 켜기/행 거르기(키와 창 공용 `RunFilter`)가 함께 쓴다 |
| `현재_통합_문서` | 열 때 단축키와 우클릭 메뉴 걸기, 닫을 때 풀기 |
| `modPerfProbe` | 스캔 병목 계측 프로브(개발용, 배포 제외) |

인프라(불변): `LogShim`(vbaloop 관리), `modLogger`(기본 OFF), Win32 shim 3종, `Utilities.OptimizedMode`.
