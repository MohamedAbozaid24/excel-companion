Add-Type -AssemblyName System.Drawing
$sz = 256
$bmp = New-Object System.Drawing.Bitmap($sz, $sz)
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.SmoothingMode = 'AntiAlias'

function RoundedRectPath($x,$y,$w,$h,$r){
  $p = New-Object System.Drawing.Drawing2D.GraphicsPath
  $d = $r*2
  $p.AddArc($x,$y,$d,$d,180,90)
  $p.AddArc($x+$w-$d,$y,$d,$d,270,90)
  $p.AddArc($x+$w-$d,$y+$h-$d,$d,$d,0,90)
  $p.AddArc($x,$y+$h-$d,$d,$d,90,90)
  $p.CloseFigure()
  return $p
}

$bg = RoundedRectPath 8 8 240 240 48
$rect = New-Object System.Drawing.Rectangle(8,8,240,240)
$c1 = [System.Drawing.Color]::FromArgb(13,110,130)
$c2 = [System.Drawing.Color]::FromArgb(24,90,180)
$brush = New-Object System.Drawing.Drawing2D.LinearGradientBrush($rect, $c1, $c2, [System.Drawing.Drawing2D.LinearGradientMode]::ForwardDiagonal)
$g.FillPath($brush, $bg)

$bub = RoundedRectPath 48 52 160 110 28
$tail = New-Object System.Drawing.Drawing2D.GraphicsPath
$tail.AddPolygon([System.Drawing.Point[]]( @( (New-Object System.Drawing.Point(78,150)), (New-Object System.Drawing.Point(78,196)), (New-Object System.Drawing.Point(122,150)) ) ))
$white = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::White)
$g.FillPath($white, $bub)
$g.FillPath($white, $tail)

$gx=64; $gy=70; $cw=42; $ch=36
for($r=0;$r -lt 2;$r++){ for($c=0;$c -lt 3;$c++){
  $cell = New-Object System.Drawing.Rectangle(($gx+$c*$cw),($gy+$r*$ch),$cw,$ch)
  if($r -eq 0 -and $c -eq 1){ $gb = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(52,168,83)) } else { $gb = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(178,205,220)) }
  $g.FillRectangle($gb,$cell)
  $pen = New-Object System.Drawing.Pen ([System.Drawing.Color]::White),3
  $g.DrawRectangle($pen,$cell)
}}

$g.Dispose()
foreach($s in @(16,32,64,80,256)){
  $out = New-Object System.Drawing.Bitmap($s,$s)
  $og = [System.Drawing.Graphics]::FromImage($out)
  $og.InterpolationMode = 'HighQualityBicubic'
  $og.DrawImage($bmp,0,0,$s,$s)
  $og.Dispose()
  if($s -eq 256){ $out.Save("F:\excel-companion\assets\icon-source.png",[System.Drawing.Imaging.ImageFormat]::Png) }
  else { $out.Save("F:\excel-companion\assets\icon-$s.png",[System.Drawing.Imaging.ImageFormat]::Png) }
  $out.Dispose()
}
$bmp.Dispose()
Write-Output "icons done"
Get-ChildItem F:\excel-companion\assets | Select-Object Name,Length
