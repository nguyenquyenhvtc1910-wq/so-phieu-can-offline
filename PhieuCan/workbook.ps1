Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$script:sheetNS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
function Open-Book([string]$path) {
 $stream=[IO.File]::Open($path,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::ReadWrite)
 return [IO.Compression.ZipArchive]::new($stream,[IO.Compression.ZipArchiveMode]::Read)
}
function Read-ZipText($zip,[string]$name){
 $entry=$zip.GetEntry($name); if(!$entry){return ''}; $reader=[IO.StreamReader]::new($entry.Open()); try{return $reader.ReadToEnd()}finally{$reader.Dispose()}
}
function Import-Book([string]$path){
 $z=Open-Book $path
 try {
  [xml]$strings=Read-ZipText $z 'xl/sharedStrings.xml'
  $texts=@($strings.sst.si | Where-Object {$null -ne $_} | ForEach-Object {($_.SelectNodes('.//*[local-name()="t"]') | ForEach-Object {$_.InnerText}) -join ''})
  [xml]$sheet=Read-ZipText $z 'xl/worksheets/sheet1.xml'
  $records=@(foreach($row in $sheet.worksheet.sheetData.row){
   if([int]$row.r -lt 3){continue}; $v=@{}
   foreach($c in $row.c){$col=$c.r -replace '\d',''; $value=[string]$c.v; if($c.t -eq 's'){$value=$texts[[int]$value]}; if($c.t -eq 'inlineStr'){$value=$c.is.InnerText}; $v[$col]=$value}
   if(!$v.B -or !$v.C){continue}
   $dateNumber=0.0; if(![double]::TryParse($v.A,[ref]$dateNumber)){continue}
   [pscustomobject]@{id=('source-'+$row.r);date=([datetime]::FromOADate($dateNumber).ToString('yyyy-MM-dd'));ticket=[string]$v.B;plate=[string]$v.C;item=[string]$v.D;supplier=[string]$v.E;tare=[double]$v.F;net=[double]$v.G;gross=[double]$v.H;row=[int]$row.r;image='';source='Excel gốc';createdAt=[DateTime]::UtcNow.ToString('o')}
  })
  return ,$records
 } finally {$z.Dispose()}
}
function Xml-Escape($s){return [Security.SecurityElement]::Escape([string]$s)}
function Set-BookRecords([string]$source,[string]$target,$records){
 $z=Open-Book $source
 try {
  [xml]$sheet=Read-ZipText $z 'xl/worksheets/sheet1.xml'
  $ns=[Xml.XmlNamespaceManager]::new($sheet.NameTable);$ns.AddNamespace('s',$script:sheetNS)
  [xml]$styleXml=Read-ZipText $z 'xl/styles.xml'
  $originalTemplate=([int]$styleXml.styleSheet.cellXfs.count -gt 62)
  # Only the eight requested columns belong to this application. Other cells are preserved.
  $ownedRows=@{}; foreach($r in (Import-Book $source)){$ownedRows[[int]$r.row]=$true};foreach($r in $records){$ownedRows[[int]$r.row]=$true}
  foreach($row in @($sheet.SelectNodes('//s:sheetData/s:row',$ns))){if($ownedRows.ContainsKey([int]$row.r)){foreach($c in @($row.SelectNodes('s:c',$ns))){if($c.r -match '^[A-H]\d+$'){[void]$row.RemoveChild($c)}}}}
  $data=$sheet.SelectSingleNode('//s:sheetData',$ns)
  foreach($record in $records){
   $rn=[int]$record.row; $row=$data.SelectSingleNode("s:row[@r='$rn']",$ns)
   if(!$row){$row=$sheet.CreateElement('row',$script:sheetNS);$row.SetAttribute('r',[string]$rn);$row.SetAttribute('ht','22');$row.SetAttribute('customHeight','1');$following=$data.SelectNodes('s:row',$ns)|Where-Object {[int]$_.r -gt $rn}|Select-Object -First 1;if($following){[void]$data.InsertBefore($row,$following)}else{[void]$data.AppendChild($row)}}
   $values=@(([datetime]::ParseExact($record.date,'yyyy-MM-dd',[Globalization.CultureInfo]::InvariantCulture)).ToOADate(),$record.ticket,$record.plate,$record.item,$record.supplier,$record.tare,$record.net,$record.gross)
   $styles=if($originalTemplate){@('18','19','20','20','20','57','22','62')}else{@('2','0','0','0','0','4','4','4')}
   for($i=7;$i -ge 0;$i--){
    $cell=$sheet.CreateElement('c',$script:sheetNS);$cell.SetAttribute('r',([char](65+$i)).ToString()+$rn);$cell.SetAttribute('s',$styles[$i])
    if($i -ge 1 -and $i -le 4){$cell.SetAttribute('t','inlineStr');$inline=$sheet.CreateElement('is',$script:sheetNS);$text=$sheet.CreateElement('t',$script:sheetNS);$text.InnerText=[string]$values[$i];[void]$inline.AppendChild($text);[void]$cell.AppendChild($inline)}
    else {$value=$sheet.CreateElement('v',$script:sheetNS);$value.InnerText=([double]$values[$i]).ToString('R',[Globalization.CultureInfo]::InvariantCulture);[void]$cell.AppendChild($value)}
    [void]$row.PrependChild($cell)
   }
  }
  $maxRow=[Math]::Max(3,[int](($records | Measure-Object row -Maximum).Maximum))
  $lastColumn=if($originalTemplate){'W'}else{'H'}
  $dimension=$sheet.worksheet.dimension
  if(!$dimension){$dimension=$sheet.CreateElement('dimension',$script:sheetNS);[void]$sheet.worksheet.PrependChild($dimension)}
  $dimension.SetAttribute('ref',('A1:'+ $lastColumn + $maxRow))
  if($sheet.worksheet.autoFilter){$filterColumn=if($originalTemplate){'U'}else{'H'};$sheet.worksheet.autoFilter.SetAttribute('ref',('A2:'+$filterColumn+$maxRow))}
  [xml]$workbookXml=Read-ZipText $z 'xl/workbook.xml';$calc=$workbookXml.workbook.calcPr
  if(!$calc){$calc=$workbookXml.CreateElement('calcPr',$script:sheetNS);[void]$workbookXml.workbook.AppendChild($calc)}
  $calc.SetAttribute('fullCalcOnLoad','1');$calc.SetAttribute('forceFullCalc','1')
  $file=[IO.File]::Create($target);$out=[IO.Compression.ZipArchive]::new($file,[IO.Compression.ZipArchiveMode]::Create)
  try {foreach($entry in $z.Entries){$e=$out.CreateEntry($entry.FullName);$dest=$e.Open();try {if($entry.FullName -eq 'xl/worksheets/sheet1.xml'){$bytes=[Text.Encoding]::UTF8.GetBytes($sheet.OuterXml);$dest.Write($bytes,0,$bytes.Length)}elseif($entry.FullName -eq 'xl/workbook.xml'){$bytes=[Text.Encoding]::UTF8.GetBytes($workbookXml.OuterXml);$dest.Write($bytes,0,$bytes.Length)}else{$src=$entry.Open();try{$src.CopyTo($dest)}finally{$src.Dispose()}}}finally{$dest.Dispose()}}}finally{$out.Dispose();$file.Dispose()}
 } finally {$z.Dispose()}
}
function New-Report([string]$path,$records){
 $heads=@('Ngày','Số Phiếu','Biển số xe','Tên Hàng','Nhà Cung Cấp','KL Bì','KL Hàng','Khối Lượng TT')
 $sb=[Text.StringBuilder]::new();[void]$sb.Append('<worksheet xmlns="'+$script:sheetNS+'"><sheetViews><sheetView workbookViewId="0"><pane ySplit="2" topLeftCell="A3" state="frozen" activePane="bottomLeft"/></sheetView></sheetViews><cols><col min="1" max="3" width="18" customWidth="1"/><col min="4" max="5" width="32" customWidth="1"/><col min="6" max="8" width="20" customWidth="1"/></cols><sheetData><row r="1" ht="30" customHeight="1"><c r="A1" t="inlineStr" s="3"><is><t>SỔ NHẬP RÁC — Đơn vị: kg</t></is></c></row><row r="2" ht="30" customHeight="1">')
 for($i=0;$i -lt 8;$i++){[void]$sb.Append('<c r="'+[char](65+$i)+'2" t="inlineStr" s="1"><is><t>'+(Xml-Escape $heads[$i])+'</t></is></c>')};[void]$sb.Append('</row>')
 $rn=3
 foreach($r in @($records|Sort-Object date,ticket)){
  $vs=@(([datetime]::ParseExact($r.date,'yyyy-MM-dd',[Globalization.CultureInfo]::InvariantCulture)).ToOADate(),$r.ticket,$r.plate,$r.item,$r.supplier,$r.tare,$r.net,$r.gross)
  [void]$sb.Append('<row r="'+$rn+'" ht="24" customHeight="1">')
  for($i=0;$i -lt 8;$i++){if($i -ge 1 -and $i -le 4){[void]$sb.Append('<c r="'+[char](65+$i)+$rn+'" t="inlineStr"><is><t>'+(Xml-Escape $vs[$i])+'</t></is></c>')}else{$style=if($i -eq 0){'2'}else{'4'};[void]$sb.Append('<c r="'+[char](65+$i)+$rn+'" s="'+$style+'"><v>'+([double]$vs[$i]).ToString('R',[Globalization.CultureInfo]::InvariantCulture)+'</v></c>')}}
  [void]$sb.Append('</row>');$rn++
 }
 [void]$sb.Append('</sheetData><autoFilter ref="A2:H'+[Math]::Max(2,$rn-1)+'"/><mergeCells count="1"><mergeCell ref="A1:H1"/></mergeCells></worksheet>')
 $parts=@{
 '[Content_Types].xml'='<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>'
 '_rels/.rels'='<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
 'xl/workbook.xml'='<workbook xmlns="'+$script:sheetNS+'" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sổ nhập rác" sheetId="1" r:id="rId1"/></sheets></workbook>'
 'xl/_rels/workbook.xml.rels'='<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'
 'xl/styles.xml'='<styleSheet xmlns="'+$script:sheetNS+'"><numFmts count="1"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/></numFmts><fonts count="3"><font><sz val="12"/><name val="Calibri"/></font><font><b/><sz val="12"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="16"/><color rgb="FF124C43"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF126B5B"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0"/><xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
 'xl/worksheets/sheet1.xml'=$sb.ToString()
 }
 $file=[IO.File]::Create($path);$zip=[IO.Compression.ZipArchive]::new($file,[IO.Compression.ZipArchiveMode]::Create)
 try{foreach($name in $parts.Keys){$entry=$zip.CreateEntry($name);$writer=[IO.StreamWriter]::new($entry.Open(),[Text.UTF8Encoding]::new($false));try{$writer.Write($parts[$name])}finally{$writer.Dispose()}}}finally{$zip.Dispose();$file.Dispose()}
}
