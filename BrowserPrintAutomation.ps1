# Render the live dedicated Edge page, then print through the selected Windows driver.
function Read-BrowserPrintSettings([string]$json) {
 $settings=$json|ConvertFrom-Json -ErrorAction Stop
 if($settings.Kind -ne 'BrowserPrint' -or [string]::IsNullOrWhiteSpace($settings.PrinterName) -or $settings.Orientation -notin @('Portrait','Landscape')){throw '「ブラウザ印刷設定」でプリンタと用紙の向きを設定してください。'}
 if($settings.PageUrl){
  $uri=$null
  if(-not [uri]::TryCreate($settings.PageUrl,[UriKind]::Absolute,[ref]$uri) -or $uri.Scheme -notin @('http','https')){throw '印刷するページのURLはhttpまたはhttpsで指定してください。'}
 }
 return $settings
}
function Wait-RpaPrintOperation($operation,[type]$resultType) {
 Add-Type -AssemblyName System.Runtime.WindowsRuntime
 if($resultType){
  $method=[System.WindowsRuntimeSystemExtensions].GetMethods()|Where-Object{$_.Name -eq 'AsTask' -and $_.IsGenericMethodDefinition -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation'+[char]96+'1'}|Select-Object -First 1
  $task=$method.MakeGenericMethod($resultType).Invoke($null,@($operation))
 }else{
  $method=[System.WindowsRuntimeSystemExtensions].GetMethods()|Where-Object{$_.Name -eq 'AsTask' -and -not $_.IsGenericMethod -and $_.GetParameters().Count -eq 1}|Select-Object -First 1
  $task=$method.Invoke($null,@($operation))
 }
 try{
  while(-not $task.IsCompleted){Wait-Rpa 20}
  return $task.GetAwaiter().GetResult()
 }catch{
  try{$operation.Cancel()}catch{}
  while(-not $task.IsCompleted){Start-Sleep -Milliseconds 5}
  throw
 }
}
function Get-BrowserPrintPage($settings) {
 $pages=@(Get-WebPages)
 if($settings.PageUrl){$matches=@($pages|Where-Object{$_.url -ceq $settings.PageUrl})}
 else{
  $matches=@($pages|Where-Object{$_.id -eq $script:WebActivePageId})
  if($matches.Count -eq 0 -and $pages.Count -eq 1){$matches=$pages}
 }
 if($matches.Count -ne 1){throw '印刷する専用Edgeのタブを特定できません。URLを設定するか対象タブだけを開いてください。'}
 return $matches[0]
}
function Invoke-BrowserPrint($step) {
 $settings=Read-BrowserPrintSettings $step.Target
 $printerName=Expand-RpaVariables $settings.PrinterName
 $document=New-Object Drawing.Printing.PrintDocument
 $path=Join-Path ([IO.Path]::GetTempPath()) ('rpa-browser-print-'+[guid]::NewGuid().ToString('N')+'.pdf')
 try{
  $document.PrinterSettings.PrinterName=$printerName
  if(-not $document.PrinterSettings.IsValid){throw '指定したプリンタが見つかりません。Windowsのプリンタ設定を確認してください。'}
  $document.DefaultPageSettings.Landscape=$settings.Orientation -eq 'Landscape'
  $document.DefaultPageSettings.Margins=New-Object Drawing.Printing.Margins(25,25,25,25)
  $document.PrintController=New-Object Drawing.Printing.StandardPrintController
  $document.DocumentName='RPA ブラウザ印刷'
  $page=Get-BrowserPrintPage $settings
  $ready=Invoke-WebExpression $page 'document.readyState'
  if($ready -ne 'complete'){throw 'ページの読み込みが完了していません。印刷前に待機を設定してください。'}
  $paper=$document.DefaultPageSettings.PaperSize
  $result=Invoke-WebProtocol $page 'Page.printToPDF' @{landscape=($settings.Orientation -eq 'Landscape');printBackground=$true;paperWidth=($paper.Width/100.0);paperHeight=($paper.Height/100.0);preferCSSPageSize=$false} -TimeoutMs 60000 -MaxResponseBytes 134217728
  if(-not $result.data){throw 'ブラウザの印刷データを作成できませんでした。'}
  [IO.File]::WriteAllBytes($path,[Convert]::FromBase64String($result.data))
  Add-Type -AssemblyName System.Runtime.WindowsRuntime
  $fileType=[Windows.Storage.StorageFile,Windows.Storage,ContentType=WindowsRuntime]
  $pdfType=[Windows.Data.Pdf.PdfDocument,Windows.Data.Pdf,ContentType=WindowsRuntime]
  $file=Wait-RpaPrintOperation ($fileType::GetFileFromPathAsync($path)) $fileType
  $pdf=Wait-RpaPrintOperation ($pdfType::LoadFromFileAsync($file)) $pdfType
  $state=@{Index=0}
  $handler={
   param($sender,$e)
   Wait-Rpa 0
   $pdfPage=$null;$stream=$null;$managed=$null;$image=$null
   try{
    $pdfPage=$pdf.GetPage([uint32]$state.Index)
    $stream=[Windows.Storage.Streams.InMemoryRandomAccessStream,Windows.Storage.Streams,ContentType=WindowsRuntime]::new()
    $options=[Windows.Data.Pdf.PdfPageRenderOptions,Windows.Data.Pdf,ContentType=WindowsRuntime]::new()
    $options.DestinationWidth=[uint32][Math]::Min(4096,[Math]::Ceiling($pdfPage.Size.Width*200/96))
    $null=Wait-RpaPrintOperation ($pdfPage.RenderToStreamAsync($stream,$options))
    $managed=[System.IO.WindowsRuntimeStreamExtensions]::AsStreamForRead($stream.GetInputStreamAt(0))
    $image=[Drawing.Image]::FromStream($managed)
    $bounds=$e.MarginBounds
    $scale=[Math]::Min($bounds.Width/$image.Width,$bounds.Height/$image.Height)
    $width=$image.Width*$scale;$height=$image.Height*$scale
    $e.Graphics.DrawImage($image,[Drawing.RectangleF]::new(($bounds.X+($bounds.Width-$width)/2),($bounds.Y+($bounds.Height-$height)/2),$width,$height))
    $state.Index++;$e.HasMorePages=$state.Index -lt $pdf.PageCount
   }finally{
    if($image){$image.Dispose()};if($managed){$managed.Dispose()};if($stream){$stream.Dispose()};if($pdfPage){$pdfPage.Dispose()}
   }
  }
  $document.add_PrintPage($handler)
  Wait-Rpa 0
  $document.Print()
  Write-Log ('プリンタ「'+$printerName+'」へブラウザの印刷を依頼しました。')
 }finally{
  $document.Dispose()
  if([IO.File]::Exists($path)){[IO.File]::Delete($path)}
 }
}
