param([int]$Port=8765,[switch]$NoBrowser,[string]$DataDirectory='')
$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[Text.Encoding]::UTF8
$root=$PSScriptRoot
. "$root\ocr.ps1"
. "$root\workbook.ps1"
if(!$DataDirectory){$DataDirectory=Join-Path $root 'data'}
$dataPath=[IO.Path]::GetFullPath($DataDirectory)
$null=New-Item -ItemType Directory -Force -Path $dataPath,(Join-Path $dataPath 'photos'),(Join-Path $dataPath 'backups')
$store=Join-Path $dataPath 'records.json';$book=Join-Path $dataPath 'So-nhap-rac.xlsx'
if(!(Test-Path $store) -and !(Test-Path $book)){
 New-Report $book @()
 [IO.File]::WriteAllText($store,'[]',[Text.UTF8Encoding]::new($false))
}elseif(!(Test-Path $store) -or !(Test-Path $book)){
 throw 'Thiếu một phần dữ liệu trong thư mục data. Hãy giữ lại thư mục này và khôi phục bản sao lưu; ứng dụng không tự ghi đè dữ liệu cũ.'
}
$loaded=Get-Content -LiteralPath $store -Raw -Encoding UTF8 | ConvertFrom-Json
$script:records=if($null -eq $loaded){@()}else{@($loaded)}
$script:token=[Guid]::NewGuid().ToString('N')
$script:running=$true
function Save-Records($next,[string]$sourceBook=''){
 $stamp=[DateTime]::Now.ToString('yyyyMMdd-HHmmss-fff');$backup=Join-Path $dataPath ('backups\'+$stamp)
 $null=New-Item -ItemType Directory -Path $backup
 Copy-Item -LiteralPath $store -Destination (Join-Path $backup 'records.json')
 Copy-Item -LiteralPath $book -Destination (Join-Path $backup 'So-nhap-rac.xlsx')
 $tempBook=Join-Path $dataPath 'book-writing.tmp';$tempStore=Join-Path $dataPath 'records-writing.tmp'
 try{
  if(!$sourceBook){$sourceBook=$book};Set-BookRecords $sourceBook $tempBook $next
  [IO.File]::WriteAllText($tempStore,(ConvertTo-Json -InputObject @($next) -Depth 12),[Text.UTF8Encoding]::new($false))
  [IO.File]::Replace($tempBook,$book,(Join-Path $backup 'book-before-replace.xlsx'))
  try{[IO.File]::Replace($tempStore,$store,(Join-Path $backup 'records-before-replace.json'))}catch{Copy-Item -LiteralPath (Join-Path $backup 'So-nhap-rac.xlsx') -Destination $book -Force;throw}
  $script:records=@($next)
 }catch{throw ('Không lưu được. Hãy đóng bản Excel của ứng dụng nếu đang mở, rồi thử lại. '+$_.Exception.Message)}
}
function Validate-Record($r){
 foreach($key in @('date','ticket','plate','item','supplier')){if([string]::IsNullOrWhiteSpace([string]$r.$key)){throw "Thiếu trường $key"};if(([string]$r.$key).Length -gt 200){throw 'Nội dung một ô quá dài.'}}
 $d=[datetime]::MinValue;if(![datetime]::TryParseExact([string]$r.date,'yyyy-MM-dd',[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::None,[ref]$d)){throw 'Ngày không hợp lệ.'}
 if([string]$r.ticket -notmatch '^\d+$'){throw 'Số phiếu chỉ gồm chữ số.'}
 foreach($key in @('tare','net','gross')){if($null -eq $r.$key -or [string]$r.$key -eq ''){throw 'Chưa nhập đủ ba số cân.'};$n=0.0;if(![double]::TryParse([string]$r.$key,[Globalization.NumberStyles]::Float,[Globalization.CultureInfo]::InvariantCulture,[ref]$n) -or [double]::IsNaN($n) -or [double]::IsInfinity($n) -or $n -lt 0 -or $n -gt 10000000){throw 'Số cân phải là số không âm, tối đa 10.000.000 kg.'}}
 if([Math]::Abs([double]$r.gross-[double]$r.tare-[double]$r.net) -gt 1 -and !$r.weightConfirmed){throw 'Tổng cân khác KL Bì + KL Hàng. Cần kiểm tra và xác nhận.'}
}
function Ticket-Number($s){$number=[regex]::Match([string]$s,'\d+');if($number.Success){return $number.Value};return ''}
function Ticket-Key($s){return Ticket-Number $s}
function Search-Key($s){$decomposed=([string]$s).Normalize([Text.NormalizationForm]::FormD);return (($decomposed -replace '\p{M}','' -replace '[đĐ]','d').ToLowerInvariant() -replace '[^a-z0-9/.,:\s-]','' -replace '\s+',' ').Trim()}
function Filter-Records($q){
 return @($script:records | Where-Object {
  (!$q['from'] -or $_.date -ge $q['from']) -and (!$q['to'] -or $_.date -le $q['to']) -and (!$q['month'] -or $_.date.StartsWith($q['month'])) -and (!$q['item'] -or $_.item -eq $q['item']) -and (!$q['supplier'] -or $_.supplier -eq $q['supplier']) -and (!$q['search'] -or (Search-Key ($_.ticket+' '+$_.plate+' '+$_.item+' '+$_.supplier)).Contains((Search-Key $q['search'])))
 })
}
function Send-Bytes($ctx,[byte[]]$bytes,[string]$type,[int]$status=200){
 $ctx.Response.StatusCode=$status;$ctx.Response.ContentType=$type;$ctx.Response.ContentLength64=$bytes.Length
 $ctx.Response.Headers['Cache-Control']='no-store';$ctx.Response.Headers['X-Content-Type-Options']='nosniff'
 $ctx.Response.Headers['Content-Security-Policy']="default-src 'self'; img-src 'self' data: blob:; style-src 'self' 'unsafe-inline'; script-src 'self'; connect-src 'self'; object-src 'none'; base-uri 'none'; frame-ancestors 'none'"
 $ctx.Response.OutputStream.Write($bytes,0,$bytes.Length);$ctx.Response.Close()
}
function Send-Json($ctx,$obj,[int]$status=200){Send-Bytes $ctx ([Text.Encoding]::UTF8.GetBytes((ConvertTo-Json -InputObject $obj -Depth 15 -Compress))) 'application/json; charset=utf-8' $status}
function Read-Body($ctx){
 if($ctx.Request.ContentLength64 -gt 280000000){throw 'Tệp quá lớn (tối đa 200 MB).'}
 $reader=[IO.StreamReader]::new($ctx.Request.InputStream,[Text.Encoding]::UTF8);try{$text=$reader.ReadToEnd();if($text.Length -gt 280000000){throw 'Tệp quá lớn.'};return ($text|ConvertFrom-Json)}finally{$reader.Dispose()}
}
# Normalize older ticket suffixes once, preserving all other fields and making the usual backup.
$changed=$false;$normalized=@(foreach($record in $script:records){$copy=$record|Select-Object *;$digits=Ticket-Number $copy.ticket;if($digits -and $digits -ne $copy.ticket){$copy.ticket=$digits;$changed=$true};$copy})

$listener=[Net.HttpListener]::new();$listener.Prefixes.Add("http://localhost:$Port/")
try{$listener.Start()}catch{
 try{$existing=Invoke-RestMethod "http://localhost:$Port/api/health" -TimeoutSec 2;if($existing.app -eq 'phieu-can-quyen'){if(!$NoBrowser){Start-Process "http://localhost:$Port"};exit 0}}catch{}
 throw 'Không mở được ứng dụng. Cổng đang được dùng hoặc Windows chặn kết nối nội bộ.'
}
if($changed){$keys=@{};foreach($r in $normalized){$key=$r.date+'|'+$r.ticket;if($keys.ContainsKey($key)){throw 'Có số phiếu trùng sau khi bỏ phần chữ. Cần kiểm tra lại trước khi chuyển đổi.'};$keys[$key]=$true};Save-Records $normalized}
Write-Output "APP_READY http://localhost:$Port"
if(!$NoBrowser){Start-Process "http://localhost:$Port"}
try{
 while($script:running){
  $ctx=$listener.GetContext()
  try{
   $req=$ctx.Request;$path=$req.Url.AbsolutePath;$method=$req.HttpMethod
   if($req.Url.Host -ne 'localhost'){Send-Json $ctx @{error='Địa chỉ không hợp lệ.'} 403;continue}
   if($method -ne 'GET'){
    if($req.Headers['X-App-Token'] -ne $script:token){Send-Json $ctx @{error='Hãy tải lại ứng dụng rồi thử lại.'} 403;continue}
    if($req.Headers['Origin'] -and $req.Headers['Origin'] -ne "http://localhost:$Port"){Send-Json $ctx @{error='Nguồn yêu cầu không hợp lệ.'} 403;continue}
   }
   if($path -eq '/api/health'){Send-Json $ctx @{app='phieu-can-quyen';version='1.1'};continue}
   if($path -eq '/api/state' -and $method -eq 'GET'){Send-Json $ctx @{records=@($script:records);token=$script:token;book=$book;offline=$true;languages=@([Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages|ForEach-Object{$_.LanguageTag})};continue}
   if($path -eq '/api/ocr' -and $method -eq 'POST'){
    $body=Read-Body $ctx;$bytes=[Convert]::FromBase64String($body.image);$temp=Join-Path $dataPath 'reading-photo.jpg'
    try{[IO.File]::WriteAllBytes($temp,$bytes);$result=Read-Photo $temp;Send-Json $ctx $result}finally{if(Test-Path $temp){[IO.File]::Delete($temp)}};continue
   }
   if($path -eq '/api/save' -and $method -eq 'POST'){
    $body=Read-Body $ctx;$r=$body.record;$r.ticket=Ticket-Number $r.ticket;Validate-Record $r
    $old=@($script:records|Where-Object{$_.id -eq $r.id});$id=if($old.Count){$old[0].id}else{[Guid]::NewGuid().ToString('N')}
    $duplicate=@($script:records|Where-Object{$_.id -ne $id -and $_.date -eq $r.date -and (Ticket-Key $_.ticket) -eq (Ticket-Key $r.ticket)})
    if($duplicate.Count){Send-Json $ctx @{error='Phiếu này đã có trong sổ. Hãy mở dòng cũ để sửa nếu cần.';duplicate=$duplicate[0].id} 409;continue}
    $rn=if($old.Count){[int]$old[0].row}else{[Math]::Max(4,1+[int](($script:records|Measure-Object row -Maximum).Maximum))}
    # Refuse to overwrite a total or occupied row in the template.
    if(!$old.Count){$z=Open-Book $book;try{[xml]$s=Read-ZipText $z 'xl/worksheets/sheet1.xml';while($true){$occupied=$s.SelectSingleNode('//*[local-name()="row" and @r="'+$rn+'"]/*[local-name()="c" and (starts-with(@r,"B") or starts-with(@r,"C") or starts-with(@r,"F") or starts-with(@r,"G") or starts-with(@r,"H"))]/*[local-name()="f" or local-name()="v"]');if(!$occupied){break};$rn++}}finally{$z.Dispose()}}
    $image=if($old.Count){[string]$old[0].image}else{''}
    if($body.image){$bytes=[Convert]::FromBase64String($body.image);$hash=[Security.Cryptography.SHA256]::Create();try{$image=([BitConverter]::ToString($hash.ComputeHash($bytes))).Replace('-','').ToLowerInvariant()+'.jpg'}finally{$hash.Dispose()};[IO.File]::WriteAllBytes((Join-Path $dataPath ('photos\'+$image)),$bytes)}
    $record=[pscustomobject]@{id=$id;date=[string]$r.date;ticket=([string]$r.ticket).Trim();plate=([string]$r.plate).Trim().ToUpperInvariant();item=([string]$r.item).Trim();supplier=([string]$r.supplier).Trim();tare=[double]$r.tare;net=[double]$r.net;gross=[double]$r.gross;row=$rn;image=$image;source='Phiếu cân';ocrRaw=$r.ocrRaw;weightConfirmed=[bool]$r.weightConfirmed;createdAt=$(if($old.Count){$old[0].createdAt}else{[DateTime]::UtcNow.ToString('o')});updatedAt=[DateTime]::UtcNow.ToString('o')}
    $next=@($script:records|Where-Object{$_.id -ne $id})+@($record);Save-Records $next;Send-Json $ctx @{ok=$true;record=$record};continue
   }
   if($path -eq '/api/delete' -and $method -eq 'POST'){$body=Read-Body $ctx;if(!@($script:records|Where-Object{$_.id -eq $body.id}).Count){throw 'Không tìm thấy phiếu.'};Save-Records @($script:records|Where-Object{$_.id -ne $body.id});Send-Json $ctx @{ok=$true};continue}
   if($path -eq '/api/export' -and $method -eq 'GET'){
    $report=Join-Path $dataPath 'report-export.tmp';New-Report $report (Filter-Records $req.QueryString)
    $ctx.Response.Headers['Content-Disposition']='attachment; filename="Bao-cao-nhap-rac.xlsx"';Send-Bytes $ctx ([IO.File]::ReadAllBytes($report)) 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';[IO.File]::Delete($report);continue
   }
   if($path -eq '/api/workbook' -and $method -eq 'GET'){$ctx.Response.Headers['Content-Disposition']='attachment; filename="So-nhap-rac.xlsx"';Send-Bytes $ctx ([IO.File]::ReadAllBytes($book)) 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';continue}
   if($path -eq '/api/backup' -and $method -eq 'GET'){
    $memory=[IO.MemoryStream]::new();$zip=[IO.Compression.ZipArchive]::new($memory,[IO.Compression.ZipArchiveMode]::Create,$true)
    try{foreach($p in @($store,$book)+@(Get-ChildItem -LiteralPath (Join-Path $dataPath 'photos') -File|ForEach-Object{$_.FullName})){$name=if($p.StartsWith((Join-Path $dataPath 'photos'))){'photos/'+[IO.Path]::GetFileName($p)}else{[IO.Path]::GetFileName($p)};[void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip,$p,$name)}}finally{$zip.Dispose()}
    $ctx.Response.Headers['Content-Disposition']='attachment; filename="Sao-luu-phieu-can.zip"';try{Send-Bytes $ctx $memory.ToArray() 'application/zip'}finally{$memory.Dispose()};continue
   }
   if($path -eq '/api/restore' -and $method -eq 'POST'){
    $body=Read-Body $ctx;$memory=[IO.MemoryStream]::new([Convert]::FromBase64String($body.archive));$zip=[IO.Compression.ZipArchive]::new($memory,[IO.Compression.ZipArchiveMode]::Read)
    try{
     $total=0L;foreach($e in $zip.Entries){$total+=$e.Length;if($e.FullName -notmatch '^(records\.json|So-nhap-rac\.xlsx|photos/[a-f0-9]{64}\.jpg)$' -or $e.Length -gt 40000000 -or $total -gt 200000000){throw 'Bản sao lưu không hợp lệ hoặc quá lớn.'}}
     $loadedRestore=(Read-ZipText $zip 'records.json')|ConvertFrom-Json;$restored=@($loadedRestore);$ids=@{};$rows=@{};$keys=@{}
     foreach($r in $restored){$r.ticket=Ticket-Number $r.ticket;Validate-Record $r;if($ids.ContainsKey([string]$r.id) -or $rows.ContainsKey([int]$r.row) -or [int]$r.row -lt 3){throw 'Bản sao lưu chứa mã hoặc dòng trùng.'};$key=$r.date+'|'+(Ticket-Key $r.ticket);if($keys.ContainsKey($key)){throw 'Bản sao lưu có phiếu trùng.'};$keys[$key]=$true;$ids[[string]$r.id]=$true;$rows[[int]$r.row]=$true;if($r.image -and $r.image -notmatch '^[a-f0-9]{64}\.jpg$'){throw 'Tên ảnh không hợp lệ.'}}
     if(!$zip.GetEntry('records.json') -or !$zip.GetEntry('So-nhap-rac.xlsx')){throw 'Thiếu dữ liệu trong bản sao lưu.'}
     # Save-Records stages a new workbook and makes a reversible backup first.
     foreach($e in $zip.Entries){if($e.FullName.StartsWith('photos/')){$dest=Join-Path $dataPath ($e.FullName -replace '/','\');$src=$e.Open();$out=[IO.File]::Create($dest);try{$src.CopyTo($out)}finally{$src.Dispose();$out.Dispose()}}}
     $restoreBook=Join-Path $dataPath 'restore-source.tmp';$entryStream=$zip.GetEntry('So-nhap-rac.xlsx').Open();$restoreStream=[IO.File]::Create($restoreBook);try{$entryStream.CopyTo($restoreStream)}finally{$entryStream.Dispose();$restoreStream.Dispose()}
     try{Save-Records $restored $restoreBook;Send-Json $ctx @{ok=$true;count=$restored.Count}}finally{if(Test-Path $restoreBook){[IO.File]::Delete($restoreBook)}}
    }finally{$zip.Dispose();$memory.Dispose()};continue
   }
   if($path -match '^/photos/([a-f0-9]{64}\.jpg)$' -and $method -eq 'GET'){$photo=Join-Path $dataPath ('photos\'+$Matches[1]);if(Test-Path $photo){Send-Bytes $ctx ([IO.File]::ReadAllBytes($photo)) 'image/jpeg'}else{Send-Json $ctx @{error='Không tìm thấy ảnh.'} 404};continue}
   if($path -eq '/api/stop' -and $method -eq 'POST'){Send-Json $ctx @{ok=$true};$script:running=$false;continue}
   $static=@{'/'='index.html';'/app.js'='app.js';'/parser.js'='parser.js';'/style.css'='style.css';'/guide.html'='guide.html'}
   if($method -eq 'GET' -and $static.ContainsKey($path)){$file=Join-Path $root ('web\'+$static[$path]);$type=if($path.EndsWith('.js')){'application/javascript; charset=utf-8'}elseif($path.EndsWith('.css')){'text/css; charset=utf-8'}else{'text/html; charset=utf-8'};Send-Bytes $ctx ([IO.File]::ReadAllBytes($file)) $type;continue}
   Send-Json $ctx @{error='Không tìm thấy.'} 404
  }catch{try{Send-Json $ctx @{error=$_.Exception.Message} 400}catch{}}
 }
}finally{$listener.Stop();$listener.Close()}
