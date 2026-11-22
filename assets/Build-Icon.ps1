<#
Renders assets\icon.svg to:
  assets\icon.png                                          256x256, for the README;
  desktop\E2e4.Office.Reflow.Desktop\Assets\Reflow.ico     16 to 256 px, the desktop app's exe and window icon.
Run from the repository root with Windows PowerShell:  powershell -STA -File assets\Build-Icon.ps1 [-PreviewPath <png>]
-PreviewPath also writes every size side by side, to check legibility (not committed).
Supports the SVG subset used in icon.svg, as E2e4.Chess's Branding\Build-Icons.ps1 does: rect, circle, ellipse, path with fill,
fill-opacity, stroke, stroke-width, stroke-linejoin and stroke-linecap.
#>
param([string]$PreviewPath)

Add-Type -AssemblyName PresentationCore, WindowsBase
$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$root = Split-Path -Parent $here
$inv = [Globalization.CultureInfo]::InvariantCulture
function Num($e, $n, $d = 0) { if ($e.HasAttribute($n)) { [double]::Parse($e.GetAttribute($n), $inv) } else { $d } }

function New-Brush($color, $opacity) {
    $b = New-Object Windows.Media.SolidColorBrush ([Windows.Media.ColorConverter]::ConvertFromString($color))
    $b.Opacity = $opacity; $b.Freeze(); $b
}

[xml]$svg = Get-Content (Join-Path $here 'icon.svg') -Raw -Encoding UTF8
$elements = @($svg.svg.ChildNodes | Where-Object { $_.NodeType -eq 'Element' })
$viewSize = [double]::Parse(($svg.svg.viewBox -split ' ')[2], $inv)

function Render($size) {
    $dv = New-Object Windows.Media.DrawingVisual
    $dc = $dv.RenderOpen()
    $k = $size / $viewSize
    $dc.PushTransform((New-Object Windows.Media.ScaleTransform $k, $k))
    foreach ($e in $elements) {
        $fill = $null; $pen = $null
        if ($e.HasAttribute('fill') -and $e.GetAttribute('fill') -ne 'none') { $fill = New-Brush $e.GetAttribute('fill') (Num $e 'fill-opacity' 1) }
        if ($e.HasAttribute('stroke')) {
            $pen = New-Object Windows.Media.Pen (New-Brush $e.GetAttribute('stroke') 1), (Num $e 'stroke-width' 1)
            if ($e.GetAttribute('stroke-linejoin') -eq 'round') { $pen.LineJoin = 'Round' }
            if ($e.GetAttribute('stroke-linecap') -eq 'round') { $pen.StartLineCap = 'Round'; $pen.EndLineCap = 'Round' }
            $pen.Freeze()
        }
        switch ($e.LocalName) {
            'rect' {
                $r = New-Object Windows.Rect (Num $e 'x'), (Num $e 'y'), (Num $e 'width'), (Num $e 'height')
                $dc.DrawRoundedRectangle($fill, $pen, $r, (Num $e 'rx'), (Num $e 'ry' (Num $e 'rx')))
            }
            'circle' {
                $c = New-Object Windows.Point (Num $e 'cx'), (Num $e 'cy')
                $dc.DrawEllipse($fill, $pen, $c, (Num $e 'r'), (Num $e 'r'))
            }
            'ellipse' {
                $c = New-Object Windows.Point (Num $e 'cx'), (Num $e 'cy')
                $dc.DrawEllipse($fill, $pen, $c, (Num $e 'rx'), (Num $e 'ry'))
            }
            'path' { $dc.DrawGeometry($fill, $pen, [Windows.Media.Geometry]::Parse($e.GetAttribute('d'))) }
            default { throw "Unsupported SVG element <$($e.LocalName)>" }
        }
    }
    $dc.Pop(); $dc.Close()
    $bmp = New-Object Windows.Media.Imaging.RenderTargetBitmap $size, $size, 96, 96, ([Windows.Media.PixelFormats]::Pbgra32)
    $bmp.Render($dv)
    $bmp.Freeze()
    $bmp
}

function PngBytes($bmp) {
    $enc = New-Object Windows.Media.Imaging.PngBitmapEncoder
    $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bmp))
    $ms = New-Object IO.MemoryStream
    $enc.Save($ms)
    , $ms.ToArray()
}

[IO.File]::WriteAllBytes((Join-Path $here 'icon.png'), (PngBytes (Render 256)))
'Wrote assets\icon.png'

# An .ico of PNG-compressed images (supported since Windows Vista): a 6-byte header, a 16-byte entry per image, then the images.
$sizes = 16, 20, 24, 32, 40, 48, 64, 256
$images = @($sizes | ForEach-Object { , (PngBytes (Render $_)) })
$ico = New-Object IO.MemoryStream
$w = New-Object IO.BinaryWriter $ico
$w.Write([uint16]0); $w.Write([uint16]1); $w.Write([uint16]$sizes.Count)
$offset = 6 + 16 * $sizes.Count
for ($i = 0; $i -lt $sizes.Count; $i++) {
    $px = if ($sizes[$i] -ge 256) { 0 } else { $sizes[$i] }
    $w.Write([byte]$px); $w.Write([byte]$px); $w.Write([byte]0); $w.Write([byte]0)
    $w.Write([uint16]1); $w.Write([uint16]32)
    $w.Write([uint32]$images[$i].Length); $w.Write([uint32]$offset)
    $offset += $images[$i].Length
}
foreach ($image in $images) { $w.Write($image) }
$w.Flush()
$icoPath = Join-Path $root 'desktop\E2e4.Office.Reflow.Desktop\Assets\Reflow.ico'
New-Item -ItemType Directory -Force -Path (Split-Path -Parent $icoPath) | Out-Null
[IO.File]::WriteAllBytes($icoPath, $ico.ToArray())
'Wrote desktop\E2e4.Office.Reflow.Desktop\Assets\Reflow.ico (' + ($sizes -join ', ') + ' px)'

if ($PreviewPath) {
    $width = 8 + ($sizes | Measure-Object -Sum).Sum + 8 * $sizes.Count
    $dv = New-Object Windows.Media.DrawingVisual
    $dc = $dv.RenderOpen()
    $dc.DrawRectangle((New-Brush '#f4f4f4' 1), $null, (New-Object Windows.Rect 0, 0, $width, 272))
    $x = 8
    foreach ($px in $sizes) {
        $dc.DrawImage((Render $px), (New-Object Windows.Rect $x, 8, $px, $px))
        $x += $px + 8
    }
    $dc.Close()
    $bmp = New-Object Windows.Media.Imaging.RenderTargetBitmap $width, 272, 96, 96, ([Windows.Media.PixelFormats]::Pbgra32)
    $bmp.Render($dv)
    [IO.File]::WriteAllBytes($PreviewPath, (PngBytes $bmp))
    "Wrote preview $PreviewPath"
}
