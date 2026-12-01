# 설치 파일 자가 검증: /DTEST 빌드로 시험용 레지스트리/폴더에서 설치, 업그레이드, Excel 실행 중 거부, 제거를 확인한다.
# 실제 Excel 설정(HKCU\...\Office\16.0)과 AddIns 폴더는 건드리지 않는다.
$ErrorActionPreference = 'Stop'
$iscc = "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe"
if (-not (Test-Path $iscc)) { $iscc = 'iscc' }
$here = $PSScriptRoot
$out = Join-Path $env:TEMP 'UnivFilterInstallerTest-build'
$root = 'HKCU:\Software\UnivFilterInstallerTest'
$opt = "$root\Excel\Options"
$mgr = "$root\Excel\Add-in Manager"
$base = "$env:LOCALAPPDATA\UnivFilterInstallerTest"
$xlam = "$base\AddIns\UnivFilter.xlam"
$flag = "$base\excel-running"
$fail = 0

function Check($name, $actual, $expected) {
    if ("$actual" -ceq "$expected") { Write-Host "ok   $name" }
    else { Write-Host "FAIL $name`n     expected: $expected`n     actual:   $actual"; $script:fail++ }
}
function OpenValues {
    $p = Get-ItemProperty $opt -ErrorAction SilentlyContinue
    $vals = @(); $i = 0
    while ($true) {
        $n = if ($i -eq 0) { 'OPEN' } else { "OPEN$i" }
        if ($null -eq $p -or $null -eq $p.$n) { break }
        $vals += $p.$n; $i++
    }
    # 번호가 빈 뒤에 남은 OPEN이 있으면 드러나게
    if ($p) { $extra = $p.PSObject.Properties.Name | Where-Object { $_ -like 'OPEN*' -and $_ -notin (0..($i-1) | ForEach-Object { if ($_ -eq 0) {'OPEN'} else {"OPEN$_"} }) }
              if ($extra) { $vals += "GAP:$($extra -join ',')" } }
    $vals -join ' | '
}
function MgrNames { (Get-Item $mgr -ErrorAction SilentlyContinue).Property -join ' | ' }
function Run($exe, $wantOk) {
    $p = Start-Process $exe -ArgumentList '/VERYSILENT','/SUPPRESSMSGBOXES','/NORESTART' -Wait -PassThru
    # 제거 프로그램은 임시 복사본으로 다시 실행되고 원본은 바로 끝난다 - 그 복사본이 끝날 때까지 기다린다
    for ($t = 0; $t -lt 50 -and (Get-Process -Name '_iu*' -ErrorAction SilentlyContinue); $t++) { Start-Sleep -Milliseconds 200 }
    Check "$(Split-Path $exe -Leaf) exit ok=$wantOk" ($p.ExitCode -eq 0) $wantOk
}
function Reset {
    Remove-Item $root -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue
    New-Item $base -ItemType Directory -Force | Out-Null
}

& $iscc /Q /DTEST /DAppVersion=0.0.0-test "/DSourceXlam=$here\..\LICENSE" "/O$out" "$here\UnivFilter.iss"
if ($LASTEXITCODE -ne 0) { throw "ISCC 실패 $LASTEXITCODE" }
$setup = "$out\UnivFilter_v0.0.0-test_setup.exe"
$unins = "$base\App\unins000.exe"

Write-Host '--- 1. 기존 등록이 있는 상태에서 설치'
Reset
New-Item $opt -Force | Out-Null; New-Item $mgr -Force | Out-Null
Set-ItemProperty $opt OPEN '"A.xlam"'
Set-ItemProperty $opt OPEN1 '"UnivFilter_v1.0.0.xlam"'
Set-ItemProperty $opt OPEN2 '/R "C:\old dir\UnivFilter.xlam"'
Set-ItemProperty $opt OPEN3 '"B.xlam"'
Set-ItemProperty $mgr 'C:\old\UnivFilter.xlam' ''
Set-ItemProperty $mgr 'Other.xlam' ''
New-Item "$base\AddIns" -ItemType Directory -Force | Out-Null
'old' | Set-Content "$base\AddIns\UnivFilter_v1.0.0.xlam"
'other' | Set-Content "$base\AddIns\Other.xlam"
Run $setup $true
Check '옛 버전 사본 삭제' (Test-Path "$base\AddIns\UnivFilter_v1.0.0.xlam") $false
Check '다른 애드인 유지' (Test-Path "$base\AddIns\Other.xlam") $true
Check 'OPEN 값' (OpenValues) "`"A.xlam`" | `"$xlam`" | `"B.xlam`""
Check 'Add-in Manager' (MgrNames) 'Other.xlam'
Check 'xlam 복사' (Test-Path $xlam) $true

Write-Host '--- 2. 다시 설치(업그레이드)해도 중복 없음'
Run $setup $true
Check 'OPEN 값' (OpenValues) "`"A.xlam`" | `"$xlam`" | `"B.xlam`""

Write-Host '--- 3. Excel 실행 중이면 설치/제거 거부, 그대로 둠'
New-Item $flag -ItemType File | Out-Null
Run $setup $false
Run $unins $false
Check 'OPEN 값' (OpenValues) "`"A.xlam`" | `"$xlam`" | `"B.xlam`""
Check 'xlam 유지' (Test-Path $xlam) $true
Remove-Item $flag

Write-Host '--- 4. 제거하면 UnivFilter만 빠지고 번호가 당겨짐'
Run $unins $true
Check 'OPEN 값' (OpenValues) '"A.xlam" | "B.xlam"'
Check 'xlam 삭제' (Test-Path $xlam) $false

Write-Host '--- 5. Excel을 한 번도 안 연 PC(키 없음)에 설치'
Reset
Run $setup $true
Check 'OPEN 값' (OpenValues) "`"$xlam`""
Run $unins $true
Check 'OPEN 값' (OpenValues) ''

Reset
Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue
Remove-Item $out -Recurse -Force -ErrorAction SilentlyContinue
if ($fail) { Write-Host "$fail 실패"; exit 1 } else { Write-Host '모두 통과' }
