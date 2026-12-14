$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.IO.Compression
$repo=Split-Path $PSScriptRoot -Parent
$allow=@('Mo-so-phieu-can.cmd','README.md','PhieuCan/Chan-doan.cmd','PhieuCan/Khoi-dong.ps1','PhieuCan/Mo-ung-dung.cmd','PhieuCan/Mo-ung-dung.vbs','PhieuCan/ocr.ps1','PhieuCan/server.ps1','PhieuCan/workbook.ps1','PhieuCan/web/index.html','PhieuCan/web/app.js','PhieuCan/web/parser.js','PhieuCan/web/style.css','PhieuCan/web/guide.html')
$out=Join-Path $repo 'dist';$null=New-Item -ItemType Directory -Force -Path $out
$path=Join-Path $out 'So-phieu-can-offline.zip'
$file=[IO.File]::Create($path);$zip=[IO.Compression.ZipArchive]::new($file,[IO.Compression.ZipArchiveMode]::Create)
try{foreach($name in $allow){$source=Join-Path $repo ($name -replace '/','\');if(!(Test-Path -LiteralPath $source)){throw "Missing source: $name"};[void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip,$source,$name)}}finally{$zip.Dispose();$file.Dispose()}
Write-Output $path
