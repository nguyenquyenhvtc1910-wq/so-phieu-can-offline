$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[Text.Encoding]::UTF8
$repo=Split-Path $PSScriptRoot -Parent
. "$repo\PhieuCan\workbook.ps1"
$testRoot=Join-Path $repo ('.test-output\'+[Guid]::NewGuid().ToString('N'))
$null=New-Item -ItemType Directory -Force -Path $testRoot
$port=18765;$base="http://localhost:$port"
function Assert($condition,$message){if(!$condition){throw "FAIL: $message"};Write-Output "PASS: $message"}
function Post($route,$body){Invoke-RestMethod ($base+$route) -Method Post -ContentType 'application/json; charset=utf-8' -Headers @{'X-App-Token'=$script:token} -Body ([Text.Encoding]::UTF8.GetBytes((ConvertTo-Json -InputObject $body -Depth 10 -Compress)))}
$serverFile=Join-Path $repo 'PhieuCan\server.ps1'
$arguments=@('-NoProfile','-ExecutionPolicy','Bypass','-STA','-File',('"'+$serverFile+'"'),'-NoBrowser','-Port',[string]$port,'-DataDirectory',('"'+$testRoot+'"'))
$process=Start-Process -FilePath "$env:WINDIR\System32\WindowsPowerShell\v1.0\powershell.exe" -ArgumentList $arguments -WindowStyle Hidden -PassThru -RedirectStandardOutput (Join-Path $testRoot 'server.log') -RedirectStandardError (Join-Path $testRoot 'error.log')
try{
 $ready=$false;for($i=0;$i -lt 40;$i++){try{$null=Invoke-RestMethod "$base/api/health" -TimeoutSec 1;$ready=$true;break}catch{Start-Sleep -Milliseconds 200}}
 Assert $ready 'Fresh server starts without a personal workbook'
 $state=Invoke-RestMethod "$base/api/state";$script:token=$state.token
 Assert ($state.records.Count -eq 0) 'A new installation starts with an empty ledger'
 Assert (Test-Path (Join-Path $testRoot 'So-nhap-rac.xlsx')) 'Excel workbook is created automatically'
 $r=@{date='2024-02-29';ticket='00123/HD';plate='11A12345';item='Nguyên liệu A';supplier='Nhà cung cấp A';tare=1200;net=3400;gross=4600}
 $saved=Post '/api/save' @{record=$r}
 Assert ($saved.record.ticket -eq '00123') 'Numeric ticket preserves leading zeros and removes suffix'
 $written=Import-Book (Join-Path $testRoot 'So-nhap-rac.xlsx')
 Assert ($written.Count -eq 1 -and $written[0].net -eq 3400 -and $written[0].date -eq '2024-02-29') 'First save writes correct values and date into a fresh workbook'
 $z=Open-Book (Join-Path $testRoot 'So-nhap-rac.xlsx');try{[xml]$sheet=Read-ZipText $z 'xl/worksheets/sheet1.xml';$cell=$sheet.SelectSingleNode('//*[local-name()="c" and @r="A4"]');Assert ($cell.s -eq '2') 'Fresh workbook uses a valid date style'}finally{$z.Dispose()}
 try{Post '/api/save' @{record=$r}|Out-Null;throw 'Duplicate accepted'}catch{Assert ($_.Exception.Response.StatusCode.value__ -eq 409) 'Duplicate ticket is rejected'}
 $r.id=$saved.record.id;$r.net=3500;$r.gross=4700
 $edit=Post '/api/save' @{record=$r};Assert ($edit.record.net -eq 3500) 'Editing a record updates the ledger'
 $r.net=1
 try{Post '/api/save' @{record=$r}|Out-Null;throw 'Mismatch accepted'}catch{Assert ($_.Exception.Response.StatusCode.value__ -eq 400) 'Unconfirmed weight mismatch is rejected'}
 $backup=Join-Path $testRoot 'backup.zip';Invoke-WebRequest "$base/api/backup" -UseBasicParsing -OutFile $backup
 [void](Post '/api/delete' @{id=$saved.record.id});$state=Invoke-RestMethod "$base/api/state";Assert ($state.records.Count -eq 0) 'Deleting the last record returns to an empty ledger'
 $restore=Post '/api/restore' @{archive=[Convert]::ToBase64String([IO.File]::ReadAllBytes($backup))};Assert ($restore.count -eq 1) 'Backup restore works on the shared edition'
 $report=Join-Path $testRoot 'report.xlsx';Invoke-WebRequest "$base/api/export?from=2024-02-29&to=2024-02-29" -UseBasicParsing -OutFile $report
 $z=Open-Book $report;try{[xml]$sheet=Read-ZipText $z 'xl/worksheets/sheet1.xml';Assert ($sheet.worksheet.sheetData.row.Count -eq 3 -and $sheet.worksheet.sheetData.row[2].c[6].v -eq '3500') 'Filtered Excel export contains the selected record'}finally{$z.Dispose()}
 Write-Output 'ALL SHARED-EDITION CHECKS PASSED'
}finally{try{if($script:token){[void](Post '/api/stop' @{})}}catch{};if(!$process.HasExited){[void]$process.WaitForExit(3000)}}
