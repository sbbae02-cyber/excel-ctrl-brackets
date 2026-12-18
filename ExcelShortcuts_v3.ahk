; ============================================================
; 엑셀 Ctrl+[ / Ctrl+] 확장 + 색 담기/붓기  v3
; AutoHotkey v1.1.36.02용 - COM 방식, QAT 필요 없음
; 넣는 곳: 이 파일을 더블클릭해서 실행 (작업 표시줄 오른쪽에 H 아이콘 뜨는지 확인)
;          엑셀에서만 작동해요. 다른 프로그램에서는 원래 키 그대로예요.
; v2에서 고친 것:
;  1) 중복 실행 방지: 매크로가 돌고 있을 때 키를 또 눌러도 겹치지 않아요.
;  2) 엑셀이 바쁘면 기다렸다가 실행해요. COM 오류가 나면 트레이로만 알려요.
;  3) Ctrl+Alt+R = 종속 인덱스 다시 만들기, Ctrl+Alt+D = 이동 진단
;  4) 색만: Ctrl+Alt+C/B = 채우기 담기/붓기, Ctrl+Alt+Q/W = 채우기+글자색 한 번에
; ============================================================

#SingleInstance Force
#NoEnv
#Persistent
SetBatchLines, -1

Busy := false

#IfWinActive ahk_class XLMAIN
^[::RunMacro("StepPrev")
^]::RunMacro("StepNext")
^!c::RunMacro("색_담기")
^!b::RunMacro("색_붓기")
^!r::RunMacro("인덱스_다시만들기")
^!d::RunMacro("이동_진단")
^!q::RunMacro("색_한번에담기")
^!w::RunMacro("색_한번에붓기")
#IfWinActive

RunMacro(name) {
    global Busy
    if (Busy) {
        return
    }
    Busy := true
    try {
        xl := ComObjActive("Excel.Application")
        if (!xl) {
            TrayTip, 엑셀 매크로, 엑셀이 열려 있지 않아요., 2
            Busy := false
            return
        }
        ; 엑셀이 계산 중이면 잠깐 기다려요.
        Loop, 10 {
            if (xl.Ready) {
                break
            }
            Sleep, 100
        }
        xl.Run("PERSONAL.XLSB!" . name)
    } catch e {
        TrayTip, 엑셀 매크로, 매크로를 실행하지 못했어요. PERSONAL.XLSB에 매크로가 있는지 확인해주세요., 3
    }
    Busy := false
}
