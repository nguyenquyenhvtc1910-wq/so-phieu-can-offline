Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null=[Windows.Storage.StorageFile,Windows.Storage,ContentType=WindowsRuntime]
$null=[Windows.Globalization.Language,Windows.Globalization,ContentType=WindowsRuntime]
$null=[Windows.Graphics.Imaging.BitmapDecoder,Windows.Foundation,ContentType=WindowsRuntime]
$null=[Windows.Media.Ocr.OcrEngine,Windows.Foundation,ContentType=WindowsRuntime]
$script:asTask=([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.IsGenericMethod -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' } | Select-Object -First 1)
function Await-WinRT($operation,$resultType) {
 $task=$script:asTask.MakeGenericMethod($resultType).Invoke($null,@($operation)); $task.Wait(); return $task.Result
}
function Read-PhotoPass([string]$path) {
 $file=Await-WinRT ([Windows.Storage.StorageFile]::GetFileFromPathAsync($path)) ([Windows.Storage.StorageFile])
 $stream=Await-WinRT ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
 try {
  $decoder=Await-WinRT ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
  $bitmap=Await-WinRT ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
  try {
   $engine=[Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage([Windows.Globalization.Language]::new('en-US'))
   if(!$engine){throw 'Máy chưa có bộ đọc chữ English của Windows. Vào Settings > Language > English > Language options để thêm Optical character recognition.'}
   if($bitmap.PixelWidth -gt [Windows.Media.Ocr.OcrEngine]::MaxImageDimension -or $bitmap.PixelHeight -gt [Windows.Media.Ocr.OcrEngine]::MaxImageDimension){throw 'Ảnh quá lớn. Hãy chọn ảnh dưới 2600 pixel mỗi cạnh.'}
   $result=Await-WinRT ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
   $lines=@(foreach($line in $result.Lines){
    $words=@(foreach($w in $line.Words){@{text=$w.Text;x=$w.BoundingRect.X;y=$w.BoundingRect.Y;width=$w.BoundingRect.Width;height=$w.BoundingRect.Height}})
    @{text=$line.Text;words=$words}
   })
   return @{text=$result.Text;lines=$lines;language=$engine.RecognizerLanguage.LanguageTag}
  } finally {if($bitmap){$bitmap.Dispose()}}
 } finally {$stream.Dispose()}
}
function Read-Photo([string]$path) {
 $original=Read-PhotoPass $path
 # A second local pass enlarges print and raises contrast without changing the saved photo.
 Add-Type -AssemblyName System.Drawing
 $image=$null;$enhanced=$null;$graphics=$null;$attributes=$null
 $temp=[IO.Path]::Combine([IO.Path]::GetDirectoryName($path),('ocr-enhanced-'+[Guid]::NewGuid().ToString('N')+'.png'))
 try {
  $image=[Drawing.Image]::FromFile($path)
  $scale=[Math]::Min(1.7,2500.0/[Math]::Max($image.Width,$image.Height))
  $enhanced=[Drawing.Bitmap]::new([int]($image.Width*$scale),[int]($image.Height*$scale))
  $graphics=[Drawing.Graphics]::FromImage($enhanced)
  $graphics.InterpolationMode=[Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
  $graphics.PixelOffsetMode=[Drawing.Drawing2D.PixelOffsetMode]::HighQuality
  $matrix=[Drawing.Imaging.ColorMatrix]::new()
  $matrix.Matrix00=1.12;$matrix.Matrix11=1.12;$matrix.Matrix22=1.12
  $matrix.Matrix40=-0.04;$matrix.Matrix41=-0.04;$matrix.Matrix42=-0.04
  $attributes=[Drawing.Imaging.ImageAttributes]::new();$attributes.SetColorMatrix($matrix)
  $graphics.DrawImage($image,[Drawing.Rectangle]::new(0,0,$enhanced.Width,$enhanced.Height),0,0,$image.Width,$image.Height,[Drawing.GraphicsUnit]::Pixel,$attributes)
  $enhanced.Save($temp,[Drawing.Imaging.ImageFormat]::Png)
  $second=Read-PhotoPass $temp
  return @{text=$original.text;lines=$original.lines;language=$original.language;variants=@($original,$second)}
 } catch {
  # Retain usable recognition if an optional enhancement fails.
  return $original
 } finally {
  if($attributes){$attributes.Dispose()};if($graphics){$graphics.Dispose()};if($enhanced){$enhanced.Dispose()};if($image){$image.Dispose()}
  if([IO.File]::Exists($temp)){[IO.File]::Delete($temp)}
 }
}
