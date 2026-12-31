param(
  [Parameter(Mandatory=$true)][string]$InputPath,
  [string]$OutputPath = (Join-Path $PSScriptRoot '../public/school-logo.png')
)

Add-Type -AssemblyName System.Drawing
$source = [System.Drawing.Bitmap]::FromFile((Resolve-Path -LiteralPath $InputPath).Path)
$result = [System.Drawing.Bitmap]::new(256, 256, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
$graphics = [System.Drawing.Graphics]::FromImage($result)
$attributes = [System.Drawing.Imaging.ImageAttributes]::new()
$clip = [System.Drawing.Drawing2D.GraphicsPath]::new()
try {
  $graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
  $graphics.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
  $graphics.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
  $graphics.Clear([System.Drawing.Color]::Transparent)
  $graphics.FillEllipse([System.Drawing.Brushes]::White, 1, 1, 254, 254)
  $clip.AddEllipse(1, 1, 254, 254)
  $graphics.SetClip($clip)
  $attributes.SetColorKey([System.Drawing.Color]::Black, [System.Drawing.Color]::Black)
  $destination = [System.Drawing.Rectangle]::new(5, 5, 246, 246)
  $graphics.DrawImage($source, $destination, 0, 0, $source.Width, $source.Height, [System.Drawing.GraphicsUnit]::Pixel, $attributes)
  $result.Save([System.IO.Path]::GetFullPath($OutputPath), [System.Drawing.Imaging.ImageFormat]::Png)
} finally {
  $clip.Dispose()
  $attributes.Dispose()
  $graphics.Dispose()
  $result.Dispose()
  $source.Dispose()
}
