# Manual screenshots, in the order they were taken for v1.3.0 (2026-12-07).
# Before: copy UnivFilter_연습파일.xlsx somewhere outside docs, open it in Excel (add-in loaded), then run this.
# After:  python post.py $env:TEMP\univfilter_shots ..\images ; close the copy without saving.
# The sequence was run piece by piece, not as one script. Click coordinates are screen pixels for a
# 3840x2160 screen at 175% with the window placed by Place below: re-measure them on another setup.
. "$PSScriptRoot\cap.ps1"
function ClearF { Hot alt; Hot a; Hot c; Start-Sleep -Milliseconds 600; Click 195 127 }   # Data > Clear, back to Home tab
function Paste([string]$s) { Set-Clipboard $s; Hot ctrl v }   # the form's text box garbles injected Hangul, so paste
Front; Place 60 40 2065 1400

# sheet 1: row filter (ch.5)
GoTo 'A17:A20'; Hot ctrl c; Shot 11
GoTo 'A2'; Shot 12
Hot ctrl shift q; [void](WaitDialog); Shot 13 all; Start-Sleep 3; Shot 14
Click 740 128; Shot 15                       # Data tab
Click 1237 182; Click 195 127; Hot esc       # Clear, Home tab

# settings form (ch.3, 6, 7)
GoTo 'A2'; Hot ctrl shift u; [void](WaitDialog); Shot 16b all
Click 174 1029; Shot f_open top 12           # options expanded
Click 179 1205; Hot esc                      # collapse, close
GoTo 'A17:A20'; Hot ctrl c; GoTo 'A2'; Hot ctrl shift u; [void](WaitDialog); Hot ctrl v; Hot f2; Shot 18 top 12; Hot f5; Start-Sleep 2; Shot 20
GoTo 'B2'; Hot ctrl shift u; [void](WaitDialog); Hot f1; Hot f3; Hot tab; Paste '상사'; Shot 21 top 12; Hot f5; Start-Sleep 2; Shot 22
GoTo 'C2'; Hot ctrl shift u; [void](WaitDialog); Hot f4; Paste '서울'; Shot 23 top 12; Hot f5; Start-Sleep 2; Shot 24
ClearF; GoTo 'D17:D18'; Hot ctrl c; GoTo 'D2'; Hot ctrl shift q; Start-Sleep 2; Shot 27
ClearF; Hot esc; GoTo 'H10'; Hot ctrl shift q; [void](WaitDialog); Shot 28 all; Hot enter

# column align (ch.12)
GoTo 'G1'; Paste "주문금액`t고객명"; Hot ctrl c; Shot 50
GoTo 'A2'; Hot ctrl shift h; [void](WaitDialog); Shot 51 top; Hot enter; Start-Sleep 2; Shot 52
Hot ctrl z; Start-Sleep 2; Shot 53

# sheet 2: visible copy and paste (ch.10, 11)
Hot ctrl pgdn; Start-Sleep 1; Hot esc
GoTo 'B3,B6,B11'; Shot 29
Hot ctrl shift c; Start-Sleep 1; Shot 30
GoTo 'F2'; Hot ctrl v; Shot 31; Hot ctrl z
GoTo 'C2'; Hot ctrl c; Hot ctrl shift q; Start-Sleep 3; GoTo 'A17:A20'; Hot ctrl c; Shot 32
GoTo 'D2'; Hot ctrl shift v; Start-Sleep 1; Shot 33
Hot ctrl z; Start-Sleep 1; Shot 34
GoTo 'A17:A20'; Hot ctrl c; GoTo 'D2'; Hot ctrl shift v; Start-Sleep 1; ClearF; Shot 35

# leave the form as it opens by default (include, new search)
Hot ctrl shift u; [void](WaitDialog); Hot f1; Hot f3; Hot esc

# release page (appendix A-1): raw gh.png
& "C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe" --headless --disable-gpu --hide-scrollbars --window-size=1300,2600 --virtual-time-budget=10000 "--screenshot=$env:TEMP\univfilter_shots\gh.png" "https://github.com/rfastball/UnivFilter/releases/latest"
