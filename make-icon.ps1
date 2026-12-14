# Genera corbolcalc.ico (multi-risoluzione, PNG interni) e un'anteprima icon-preview.png
# Disegno: un foglio a griglia con la riga d'intestazione colorata.
Add-Type -AssemblyName System.Drawing
$ErrorActionPreference = 'Stop'
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path

function New-RoundRect([float]$x, [float]$y, [float]$w, [float]$h, [float]$r) {
    $p = New-Object System.Drawing.Drawing2D.GraphicsPath
    $d = $r * 2
    $p.AddArc($x, $y, $d, $d, 180, 90)
    $p.AddArc($x + $w - $d, $y, $d, $d, 270, 90)
    $p.AddArc($x + $w - $d, $y + $h - $d, $d, $d, 0, 90)
    $p.AddArc($x, $y + $h - $d, $d, $d, 90, 90)
    $p.CloseFigure()
    return $p
}

# Documento con l'angolo in alto a destra piegato
function New-DocPath([float]$x, [float]$y, [float]$w, [float]$h, [float]$fold) {
    $p = New-Object System.Drawing.Drawing2D.GraphicsPath
    $p.AddLine($x, $y, $x + $w - $fold, $y)
    $p.AddLine($x + $w - $fold, $y, $x + $w, $y + $fold)
    $p.AddLine($x + $w, $y + $fold, $x + $w, $y + $h)
    $p.AddLine($x + $w, $y + $h, $x, $y + $h)
    $p.CloseFigure()
    return $p
}

function New-IconBitmap([int]$s) {
    $bmp = New-Object System.Drawing.Bitmap $s, $s, ([System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = 'AntiAlias'
    $g.PixelOffsetMode = 'HighQuality'
    $g.Clear([System.Drawing.Color]::Transparent)

    $m = [Math]::Max(0.5, $s * 0.03)
    $w = $s - 2 * $m
    $rect = New-Object System.Drawing.RectangleF $m, $m, $w, $w
    $bg = New-RoundRect $m $m $w $w ($s * 0.22)

    # Sfondo: gradiente diagonale verde smeraldo -> verde acqua
    $grad = New-Object System.Drawing.Drawing2D.LinearGradientBrush $rect,
        ([System.Drawing.Color]::FromArgb(255, 16, 185, 129)),
        ([System.Drawing.Color]::FromArgb(255, 13, 148, 136)), 45.0
    $g.FillPath($grad, $bg)
    $hl = New-Object System.Drawing.Drawing2D.LinearGradientBrush $rect,
        ([System.Drawing.Color]::FromArgb(70, 255, 255, 255)),
        ([System.Drawing.Color]::FromArgb(0, 255, 255, 255)), 90.0
    $g.FillPath($hl, $bg)

    # Foglio bianco con una griglia: intestazione colorata e celle
    $px = $s * 0.18; $py = $s * 0.18; $pw = $s * 0.64; $ph = $s * 0.64
    if ($s -lt 24) { $px = $s * 0.14; $py = $s * 0.14; $pw = $s * 0.72; $ph = $s * 0.72 }
    $r = [Math]::Max(1.0, $s * 0.05)
    $g.FillPath([System.Drawing.Brushes]::White, (New-RoundRect $px $py $pw $ph $r))
    $accent = [System.Drawing.Color]::FromArgb(255, 5, 150, 105)
    $hb = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(90, 5, 150, 105))
    $g.FillRectangle($hb, $px, $py + $r, $pw, $ph * 0.25 - $r)
    $g.FillPath($hb, (New-RoundRect $px $py $pw ($ph * 0.25) $r))
    $lw = [Math]::Max(1.0, $s * 0.035)
    $pen = New-Object System.Drawing.Pen $accent, $lw
    $n = 3; if ($s -lt 24) { $n = 2 }
    for ($i = 1; $i -lt $n + 1; $i++) {
        $ly = $py + $ph * (0.25 + ($i - 1) * (0.75 / $n))
        if ($i -gt 1) { $g.DrawLine($pen, $px, $ly, $px + $pw, $ly) }
    }
    $g.DrawLine($pen, $px, $py + $ph * 0.25, $px + $pw, $py + $ph * 0.25)
    $g.DrawLine($pen, $px + $pw * 0.38, $py, $px + $pw * 0.38, $py + $ph)
    $g.Dispose()
    return $bmp
}

$sizes = 16, 20, 24, 32, 40, 48, 64, 128, 256
$pngs = @()
foreach ($s in $sizes) {
    $b = New-IconBitmap $s
    $ms = New-Object System.IO.MemoryStream
    $b.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
    $pngs += , $ms.ToArray()
    $b.Dispose()
}

$out = New-Object System.IO.MemoryStream
$bw = New-Object System.IO.BinaryWriter $out
$bw.Write([UInt16]0); $bw.Write([UInt16]1); $bw.Write([UInt16]$sizes.Count)
$offset = 6 + 16 * $sizes.Count
for ($i = 0; $i -lt $sizes.Count; $i++) {
    $s = $sizes[$i]; $d = $pngs[$i]
    $bw.Write([byte]($s % 256)); $bw.Write([byte]($s % 256))
    $bw.Write([byte]0); $bw.Write([byte]0)
    $bw.Write([UInt16]1); $bw.Write([UInt16]32)
    $bw.Write([UInt32]$d.Length); $bw.Write([UInt32]$offset)
    $offset += $d.Length
}
foreach ($d in $pngs) { $bw.Write($d) }
$bw.Flush()
[System.IO.File]::WriteAllBytes((Join-Path $dir 'corbolcalc.ico'), $out.ToArray())

$pw = 20; foreach ($s in $sizes) { $pw += $s + 20 }
$prev = New-Object System.Drawing.Bitmap $pw, 620
$pg = [System.Drawing.Graphics]::FromImage($prev)
$pg.Clear([System.Drawing.Color]::FromArgb(245, 245, 245))
$pg.FillRectangle((New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(32, 32, 32))), 0, 310, $pw, 310)
$x = 20
foreach ($s in $sizes) {
    $b = New-IconBitmap $s
    $pg.DrawImage($b, $x, 290 - $s); $pg.DrawImage($b, $x, 600 - $s)
    $x += $s + 20; $b.Dispose()
}
$prev.Save((Join-Path $dir 'icon-preview.png'), [System.Drawing.Imaging.ImageFormat]::Png)
Write-Output "Creati corbolcalc.ico e icon-preview.png"
