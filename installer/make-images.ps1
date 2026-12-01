param([string]$Out)
Add-Type -AssemblyName System.Drawing
$teal  = [Drawing.Color]::FromArgb(15,118,110)
$teal2 = [Drawing.Color]::FromArgb(17,78,74)
New-Item $Out -ItemType Directory -Force | Out-Null

function New-G($bmp) { $g = [Drawing.Graphics]::FromImage($bmp); $g.SmoothingMode = 'AntiAlias'; $g.TextRenderingHint = 'AntiAliasGridFit'; $g.InterpolationMode = 'HighQualityBicubic'; $g }
function Draw-Funnel($g, [float]$x, [float]$y, [float]$s, $brush) {
    $p = @(@(0.14,0.20),@(0.86,0.20),@(0.58,0.52),@(0.58,0.78),@(0.42,0.88),@(0.42,0.52)) |
        ForEach-Object { New-Object Drawing.PointF ($x + $_[0]*$s), ($y + $_[1]*$s) }
    $g.FillPolygon($brush, [Drawing.PointF[]]$p)
}
function Rounded($x,$y,$w,$h,$r) {
    $gp = New-Object Drawing.Drawing2D.GraphicsPath
    $gp.AddArc($x,$y,2*$r,2*$r,180,90); $gp.AddArc($x+$w-2*$r,$y,2*$r,2*$r,270,90)
    $gp.AddArc($x+$w-2*$r,$y+$h-2*$r,2*$r,2*$r,0,90); $gp.AddArc($x,$y+$h-2*$r,2*$r,2*$r,90,90); $gp.CloseFigure(); $gp
}
function Draw-Badge($g, $s) {
    $g.FillPath((New-Object Drawing.SolidBrush $teal), (Rounded 0 0 ($s-1) ($s-1) ($s*0.22)))
    Draw-Funnel $g ($s*0.12) ($s*0.10) ($s*0.76) ([Drawing.Brushes]::White)
}

# 큰 그림(완료 화면 왼쪽), 작은 그림(머리글 오른쪽) - 100/150/200%
foreach ($k in @(@(100,164,314,55), @(150,246,471,83), @(200,328,628,110))) {
    $pct,$w,$h,$sm = $k
    $b = New-Object Drawing.Bitmap $w,$h; $g = New-G $b
    $g.FillRectangle((New-Object Drawing.Drawing2D.LinearGradientBrush (New-Object Drawing.Rectangle 0,0,$w,$h), $teal, $teal2, 90), 0,0,$w,$h)
    $fs = $w*0.46; Draw-Funnel $g (($w-$fs)/2) ($h*0.24) $fs ([Drawing.Brushes]::White)
    $sf = New-Object Drawing.StringFormat; $sf.Alignment = 'Center'
    $g.DrawString('UnivFilter', (New-Object Drawing.Font 'Segoe UI Semibold', ($w*0.115), ([Drawing.GraphicsUnit]::Pixel)), [Drawing.Brushes]::White, (New-Object Drawing.RectangleF 0, ($h*0.56), $w, ($w*0.2)), $sf)
    $g.DrawString('Excel 추가 기능', (New-Object Drawing.Font 'Malgun Gothic', ($w*0.068), ([Drawing.GraphicsUnit]::Pixel)), (New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(200,230,226))), (New-Object Drawing.RectangleF 0, ($h*0.56 + $w*0.16), $w, ($w*0.15)), $sf)
    $b.Save("$Out\wizard-$pct.bmp", [Drawing.Imaging.ImageFormat]::Bmp); $g.Dispose(); $b.Dispose()

    # 머리글 칸 가장자리에 붙지 않게 여백을 둔다
    $b = New-Object Drawing.Bitmap $sm,$sm; $g = New-G $b; $g.Clear([Drawing.Color]::White)
    $pad = [int]($sm*0.14); $g.TranslateTransform($pad, $pad); Draw-Badge $g ($sm - 2*$pad)
    $b.Save("$Out\wizard-small-$pct.bmp", [Drawing.Imaging.ImageFormat]::Bmp); $g.Dispose(); $b.Dispose()
}

# 아이콘: PNG 항목을 담은 ICO (Vista 이상)
$sizes = 16,24,32,48,256; $pngs = @()
foreach ($s in $sizes) {
    $b = New-Object Drawing.Bitmap $s,$s; $g = New-G $b; $g.Clear([Drawing.Color]::Transparent); Draw-Badge $g $s
    $ms = New-Object IO.MemoryStream; $b.Save($ms, [Drawing.Imaging.ImageFormat]::Png); $pngs += ,$ms.ToArray(); $g.Dispose(); $b.Dispose()
}
$fs = [IO.File]::Create("$Out\UnivFilter.ico"); $bw = New-Object IO.BinaryWriter $fs
$bw.Write([uint16]0); $bw.Write([uint16]1); $bw.Write([uint16]$sizes.Count)
$off = 6 + 16*$sizes.Count
for ($i=0; $i -lt $sizes.Count; $i++) {
    $s = $sizes[$i] % 256
    $bw.Write([byte]$s); $bw.Write([byte]$s); $bw.Write([byte]0); $bw.Write([byte]0)
    $bw.Write([uint16]1); $bw.Write([uint16]32); $bw.Write([uint32]$pngs[$i].Length); $bw.Write([uint32]$off); $off += $pngs[$i].Length
}
foreach ($p in $pngs) { $bw.Write($p) }
$bw.Close()
Get-ChildItem $Out | Select-Object Name,Length
