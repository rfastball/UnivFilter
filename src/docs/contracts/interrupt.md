# 실행 중단과 설정 복원

RunFilter(폼/퀵 공용)는 EnableCancelKey를 xlErrorHandler로 바꾸어 Esc/Ctrl+Break를
오류 18로 받고, 알림 없이(ErrMsg 빈 문자열, Excel 기본 동작처럼 조용히) 실패 결과로 반환한다.
중단은 스캔/토큰화/매칭(시트를 바꾸지 않는 구간)에서만 받는다. 적용 단계부터는 xlDisabled라 Esc가
"전혀 안 바뀜" 아니면 "끝까지 적용" 둘 중 하나가 된다(반쯤 적용된 필터 없음, 되돌리기 없음). 오류 처리/복원 동안 xlDisabled로 재중단을 막는다.
Utilities가 원래 계산/화면 갱신/이벤트를 복원한 뒤 호출자의 중단 설정을 돌려준다.
커서는 변경하지 않는다. 회귀 소유자는 Test_PL_RestoresSettings이며 실제 키 및 재중단
검증 기록은 [중단 복원 검증](../tasks/2026-10-22_interrupt_restore.md)에 있다.

보이는 칸 붙여넣기와 보이는 칸 복사도 같은 방식(xlErrorHandler -> 오류 18)이다. 열 맞춤(`ColAlign`)과 세 가지
되돌리기(`UndoAlign`, `UndoRowOrder`, `UndoVisiblePaste`)는 처음부터 xlDisabled로 중단 키를 막는다. 보이는 칸 붙여넣기(`PasteVisible`)는 중단되면
스냅숏으로 되돌리고(스냅숏을 찍다 끊기면 되돌리지 않고 이전 실행 취소도 버린다), 보이는 칸 복사(`CompactText`)는
복사 모드/화면 갱신을 정리한다(영역별 `Range.Copy`가 이미 클립보드를 덮었으므로 클립보드는 빈 채로 남는다).
둘 다 Excel 기본 동작처럼 알림 없이 조용히 끝난다.
두 단축키 핸들러는 그 앞뒤의 선택/알림 구간을 xlDisabled로 막는다. 폼 프리웜은 오류 18을 조용히 넘긴다.
이 세 경로는 실제 키 검증 기록이 없다. 회귀 소유자: `Test_VP_FailRollback`(되돌리기와 설정 복원), 핸들러의 중단 키 복원 단언.
