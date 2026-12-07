# 릴리스 자산 9개를 dist\release-v<버전>\에 만든다. 시작할 때 dist\를 통째로 비우므로 산출물이 쌓이지 않는다.
# 사용: .\release.ps1   (버전은 vbaloop.toml [dist] version)
# 전제: 버전 문자열 바꾸기와 설명서 빌드(python docs/manual/build.py)를 커밋한 깨끗한 작업 트리 - dist가 git rev를 박는다
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
Set-Location $root

$ver = (Select-String "$root\vbaloop.toml" -Pattern '^version\s*=\s*"([^"]+)"').Matches[0].Groups[1].Value
if (-not $ver) { throw 'vbaloop.toml에서 [dist] version을 찾지 못했습니다' }
if (git status --porcelain) { throw '커밋하지 않은 변경이 있습니다. 커밋한 뒤 다시 실행하세요' }
$man = "$root\docs\manual"
if (-not (Select-String -Path "$man\UnivFilter_사용설명서.html" -Pattern "v$ver 기준" -SimpleMatch -Quiet)) {
    throw "설명서가 v$ver 로 빌드되지 않았습니다. 버전 문자열을 바꾸고 python docs/manual/build.py 를 실행하세요"
}

$vbaloop = (Get-Command vbaloop -ErrorAction SilentlyContinue).Source
if (-not $vbaloop) { $vbaloop = "$env:LOCALAPPDATA\vbaloop\bin\vbaloop.exe" }
function Invoke-Vbaloop {
    $r = & $vbaloop @args --json | Out-String | ConvertFrom-Json
    if (-not $r.ok) { throw "vbaloop $($args -join ' ') 실패: $($r.hint)" }
}
$iscc = "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe"
if (-not (Test-Path $iscc)) { $iscc = 'iscc' }

$dist = "$root\dist"
$out = "$dist\release-v$ver"
if (Test-Path $dist) { Remove-Item $dist -Recurse -Force }
New-Item $out -ItemType Directory | Out-Null
$name = "UnivFilter_v$ver"

Write-Host "--- v$ver 빌드"
try {
    Invoke-Vbaloop push
    Invoke-Vbaloop dist --out "$out\$name.xlam"
    Invoke-Vbaloop dist --out "$out\$name.txt"
} finally { & $vbaloop lease release --json | Out-Null }

Write-Host '--- 설치 파일 시험'
& "$root\installer\test-installer.ps1"
if ($LASTEXITCODE) { throw '설치 파일 시험 실패' }
& $iscc /Q "/DAppVersion=$ver" "/DSourceXlam=$out\$name.xlam" "/O$out" "$root\installer\UnivFilter.iss"
if ($LASTEXITCODE) { throw "ISCC 실패 $LASTEXITCODE" }

Copy-Item "$man\UnivFilter_사용설명서.pdf" "$out\${name}_manual.pdf"
Copy-Item "$man\UnivFilter_사용설명서.html" "$out\${name}_manual.html"
Copy-Item "$man\UnivFilter_연습파일.xlsx" "$out\UnivFilter_practice.xlsx"
Copy-Item "$root\LICENSE" $out

$stage = Join-Path $env:TEMP "UnivFilter-release-$ver"
if (Test-Path $stage) { Remove-Item $stage -Recurse -Force }
New-Item $stage -ItemType Directory | Out-Null
Copy-Item "$out\$name.xlam" "$stage\UnivFilter.xlam"
Copy-Item "$root\README.md", "$root\LICENSE", "$man\UnivFilter_사용설명서.pdf", "$man\UnivFilter_연습파일.xlsx" $stage
Compress-Archive "$stage\*" "$out\$name.zip"
Remove-Item $stage -Recurse -Force

$assets = "${name}_setup.exe", "${name}_manual.pdf", "${name}_manual.html", 'UnivFilter_practice.xlsx',
          "$name.zip", "$name.xlam", "$name.txt", 'LICENSE'
$sums = $assets | ForEach-Object { "$((Get-FileHash "$out\$_" -Algorithm SHA256).Hash.ToLower())  $_" }
[IO.File]::WriteAllText("$out\SHA256SUMS.txt", ($sums -join "`n") + "`n")

$files = Get-ChildItem $out
if ($files.Count -ne 9) { throw "자산이 9개가 아니라 $($files.Count)개입니다" }
$files | Format-Table Name, Length -AutoSize
Write-Host @"
다음 단계(직접 확인하고 실행):
  git push origin main
  git tag -a v$ver -m "UnivFilter v$ver"; git push origin v$ver
  gh release create v$ver --title "UnivFilter v$ver" --notes-file <릴리스 글> dist\release-v$ver\*
"@
