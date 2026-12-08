# Desktop Excel COM operations. Only the instance created here is controlled.
$script:ExcelApp=$null
$script:ExcelBook=$null
$script:ExcelSheetName=$null
$script:ExcelVisible=$true
$script:ExcelScreenUpdatingBeforeBatch=$null
function Start-ExcelWriteBatch {
 if($null -ne $script:ExcelApp -and $null -eq $script:ExcelScreenUpdatingBeforeBatch){
  $script:ExcelScreenUpdatingBeforeBatch=[bool]$script:ExcelApp.ScreenUpdating
  $script:ExcelApp.ScreenUpdating=$false
 }
}
function Stop-ExcelWriteBatch {
 if($null -ne $script:ExcelScreenUpdatingBeforeBatch){
  try{if($null -ne $script:ExcelApp){$script:ExcelApp.ScreenUpdating=$script:ExcelScreenUpdatingBeforeBatch}}
  finally{$script:ExcelScreenUpdatingBeforeBatch=$null}
 }
}
function Release-ExcelObject($object){
 if($null -ne $object -and [Runtime.InteropServices.Marshal]::IsComObject($object)){
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($object)
 }
}
function Assert-ExcelBook {
 if($null -eq $script:ExcelBook){throw '先に「Excelブックを開く」を実行してください。'}
 try{$null=$script:ExcelBook.Name}catch{throw 'Excelブックが閉じられています。「Excelブックを開く」から再実行してください。'}
}
function Activate-RpaExcelBook {
 Assert-ExcelBook
 $windows=$null;$window=$null
 try{
  $script:ExcelApp.Visible=$true
  $windows=$script:ExcelBook.Windows;$window=$windows.Item(1)
  $window.Visible=$true
  if($script:ExcelApp.WindowState -eq -4140){$script:ExcelApp.WindowState=-4143}
  if($window.WindowState -eq -4140){$window.WindowState=-4143}
  $window.Activate()
  $handle=[IntPtr]::new([long]$window.Hwnd)
  $clock=[Diagnostics.Stopwatch]::StartNew()
  do{
   Wait-Rpa 0
   [RpaWindows]::Activate($handle)
   Wait-Rpa 100
   if([RpaWindows]::GetForegroundWindow() -eq $handle){return}
  }while($clock.ElapsedMilliseconds -lt 10000)
  throw 'Excelを前面に表示できません（10秒）。ExcelのダイアログやWindowsの前面化制限を確認してください。'
 }finally{Release-ExcelObject $window;Release-ExcelObject $windows}
}
function Save-ExcelBeforeClose {
 if(-not $script:ExcelBook.Saved){
  if($script:ExcelBook.ReadOnly){throw '未保存のブックは読み取り専用のため自動保存できません。'}
  $script:ExcelBook.Save()
  if(-not $script:ExcelBook.Saved){throw 'Excelの自動保存が完了しませんでした。保存先やExcelのダイアログを確認してください。'}
  Write-Log 'Excelブックを自動保存しました。'
 }
}
function Resolve-ExcelSaveAsPath([string]$value,[datetime]$day,[switch]$ValidateTemplate) {
 $path=Expand-RpaVariables (Expand-RpaDateTokens $value $day) -ValidateTemplate:$ValidateTemplate
 if($path -notmatch '^(?:[A-Za-z]:[\\/]|\\\\[^\\/]+\\[^\\/]+\\)' -or $path -match '[*?]'){throw '保存先はExcelファイル名を含めた絶対パスを指定してください。'}
 $path=[IO.Path]::GetFullPath($path)
 if([IO.Path]::GetExtension($path).ToLowerInvariant() -notin @('.xlsx','.xlsm','.xlsb','.xls')){throw '保存形式はxlsx、xlsm、xlsb、xlsを指定してください。'}
 return $path
}
function Resolve-ExcelPdfName($target,[datetime]$day,[switch]$ValidateTemplate) {
 $template=if([string]::IsNullOrWhiteSpace([string]$target.FileName)){'{日付}.pdf'}else{[string]$target.FileName}
 $name=Expand-RpaVariables (Expand-RpaDateTokens $template $day) -ValidateTemplate:$ValidateTemplate
 if($name.IndexOfAny([IO.Path]::GetInvalidFileNameChars()) -ge 0 -or $name.EndsWith('.') -or $name.EndsWith(' ')){throw 'PDFファイル名に使用できない文字が含まれています。保存先フォルダーは別の欄で指定してください。'}
 if(-not $name.EndsWith('.pdf',[StringComparison]::OrdinalIgnoreCase)){$name+='.pdf'}
 return $name
}
function Resolve-ExcelPdfFolder([string]$path,[datetime]$day) {
 $dynamic=$path -match '\{年月(?:[+-][0-9]{1,5})?\}|\{変数:[^{}]+\}'
 $folder=[IO.Path]::GetFullPath((Expand-RpaVariables (Expand-RpaDateTokens $path $day)))
 if(Test-Path -LiteralPath $folder -PathType Container){return $folder}
 $parent=[IO.Path]::GetDirectoryName($folder)
 if($dynamic -and $parent -and (Test-Path -LiteralPath $parent -PathType Container)){
  [void][IO.Directory]::CreateDirectory($folder)
  return $folder
 }
 throw "PDFの保存先フォルダーが見つかりません: $folder"
}
function Resolve-ExcelCellAddress([string]$address,[datetime]$day) {
 $rowExpression=[regex]::Match($address,'^(\$?[A-Za-z]{1,3}\$?)\{日行([+-][0-9]{1,5})?\}$')
 if($rowExpression.Success){
  $offset=if($rowExpression.Groups[2].Success){[int]$rowExpression.Groups[2].Value}else{0}
  $row=$day.Day+$offset
  if($row -lt 1 -or $row -gt 1048576){throw '日行の計算結果がExcelの行番号の範囲外です。'}
  return $rowExpression.Groups[1].Value+$row.ToString([Globalization.CultureInfo]::InvariantCulture)
 }
 if($address -notmatch '^\$?[A-Za-z]{1,3}\$?(?:[1-9][0-9]{0,6}|\{日(?:[+-][0-9]{1,5})?\})$'){throw 'セル番地は A1、A{日-1}、G{日行+2} のように指定してください。'}
 Expand-RpaDateTokens $address $day
}
function Set-ExcelCellClipboard([string]$value) {
 if($value.Length){[Windows.Forms.Clipboard]::SetText($value)}
 else{[Windows.Forms.Clipboard]::Clear()}
}
function Update-ExcelReadCalculation {
 $state=$script:ExcelApp.CalculationState
 if($script:ExcelApp.Calculation -ne -4105 -or $state -eq 2){$script:ExcelApp.Calculate()}
 while($script:ExcelApp.CalculationState -ne 0){Wait-Rpa 20}
}
function Invoke-ExcelStep($step){
 Wait-Rpa 0
 $day=if($script:ScenarioDateBase){$script:ScenarioDateBase}else{Get-RpaToday}
 switch($step.Action){
  'Excelブックを開く' {
   $path=[IO.Path]::GetFullPath([string]$step.Value)
   if(-not (Test-Path -LiteralPath $path -PathType Leaf)){throw '指定したExcelファイルが見つかりません。'}
   if([IO.Path]::GetExtension($path) -notin @('.xlsx','.xlsm','.xlsb','.xls')){throw 'Excelファイル（xlsx/xlsm/xlsb/xls）を指定してください。'}
   if($script:ExcelBook){
    Assert-ExcelBook
    if($script:ExcelBook.FullName -ieq $path){return}
    Save-ExcelBeforeClose
    $script:ExcelBook.Close($false);Release-ExcelObject $script:ExcelBook;$script:ExcelBook=$null
   }
   $books=$null
   try{
    if(-not $script:ExcelApp){
     $script:ExcelApp=New-Object -ComObject Excel.Application -ErrorAction Stop
     $script:ExcelApp.Visible=$script:ExcelVisible
     $script:ExcelApp.AutomationSecurity=3
    }
    $books=$script:ExcelApp.Workbooks
    $script:ExcelBook=$books.Open($path,0,$false)
    $sheet=$script:ExcelBook.ActiveSheet
    try{$script:ExcelSheetName=[string]$sheet.Name}finally{Release-ExcelObject $sheet}
   }catch{
    if(-not $script:ExcelBook -and $script:ExcelApp){
     try{$script:ExcelApp.Quit()}catch{}
     Release-ExcelObject $script:ExcelApp;$script:ExcelApp=$null
    }
    throw 'Excelファイルを開けませんでした。Excelのインストール、ファイル形式、パスワード保護、使用中の状態を確認してください。'
   }finally{Release-ExcelObject $books}
  }
  'Excelブックをアクティブ化' {Activate-RpaExcelBook}
  {$_ -in @('Excelシート選択','Excelシートをアクティブ化')} {
   Assert-ExcelBook
   $sheets=$null;$sheet=$null
   try{
    $sheetName=Expand-RpaVariables (Expand-RpaDateTokens $step.Value $day)
    $sheets=$script:ExcelBook.Worksheets;$sheet=$sheets.Item($sheetName)
    if($step.Action -eq 'Excelシートをアクティブ化'){Activate-RpaExcelBook}
    $sheet.Activate();$script:ExcelSheetName=[string]$sheet.Name
   }finally{Release-ExcelObject $sheet;Release-ExcelObject $sheets}
  }
  'Excelセル入力' {
   Assert-ExcelBook
   if($script:ExcelBook.ReadOnly){throw '読み取り専用のブックには入力できません。'}
   $target=$step.Target|ConvertFrom-Json -ErrorAction Stop
   $sheetName=if($target.Sheet){Expand-RpaDateTokens $target.Sheet $day}else{$script:ExcelSheetName}
   $sheets=$null;$sheet=$null;$range=$null
   try{
    $sheets=$script:ExcelBook.Worksheets;$sheet=$sheets.Item($sheetName)
    $cellAddress=Resolve-ExcelCellAddress $target.Cell $day
    $range=$sheet.Range($cellAddress)
    $inputText=Expand-RpaVariables $step.Value
    $range.NumberFormat='@'
    $range.Value2=$inputText
    Write-Log "Excelセル入力先: $sheetName!$cellAddress"
   }finally{Release-ExcelObject $range;Release-ExcelObject $sheet;Release-ExcelObject $sheets}
  }
  {$_ -in @('Excelセル選択','Excelセルコピー','Excelセル値を変数に保存','Excelシート印刷','ExcelシートPDF保存')} {
   Assert-ExcelBook
   $target=$step.Target|ConvertFrom-Json -ErrorAction Stop
   $sheetName=if($target.Sheet){Expand-RpaDateTokens $target.Sheet $day}else{$script:ExcelSheetName}
   $sheets=$null;$sheet=$null;$range=$null
   try{
    $sheets=$script:ExcelBook.Worksheets;$sheet=$sheets.Item($sheetName)
    switch($step.Action){
     'Excelセル選択' {
      $range=$sheet.Range((Resolve-ExcelCellAddress $target.Cell $day))
      $sheet.Activate();$range.Select()
      $script:ExcelSheetName=[string]$sheet.Name
     }
     {$_ -in @('Excelセルコピー','Excelセル値を変数に保存')} {
      $cellAddress=Resolve-ExcelCellAddress $target.Cell $day
      $range=$sheet.Range($cellAddress)
      Update-ExcelReadCalculation
      if($step.Action -eq 'Excelセルコピー'){
       Set-ExcelCellClipboard ([string]$range.Value2)
       Write-Log "Excelセルをクリップボードにコピーしました: $sheetName!$cellAddress"
      }else{
       $name=([string]$step.Value).Trim()
       Assert-RpaVariableName $name
       $script:RpaVariables[$name]=[string]$range.Value2
       Write-Log "Excelセルの値を変数「$name」に保存しました: $sheetName!$cellAddress"
      }
     }
     'Excelシート印刷' { $sheet.PrintOut() }
     'ExcelシートPDF保存' {
      $folder=Resolve-ExcelPdfFolder $step.Value $day
      $destination=Join-Path $folder (Resolve-ExcelPdfName $target $day)
      $alerts=$script:ExcelApp.DisplayAlerts
      try{
       $script:ExcelApp.DisplayAlerts=$false
       $sheet.ExportAsFixedFormat(0,$destination,0,$true,$false)
      }finally{$script:ExcelApp.DisplayAlerts=$alerts}
      Write-Log "PDF保存: $destination"
     }
    }
   }finally{Release-ExcelObject $range;Release-ExcelObject $sheet;Release-ExcelObject $sheets}
  }
  'Excelブックを名前を付けて保存' {
   Assert-ExcelBook
   $path=Resolve-ExcelSaveAsPath $step.Value $day
   if(-not [IO.Directory]::Exists([IO.Path]::GetDirectoryName($path))){throw '保存先のフォルダが見つかりません。先にフォルダを作成してください。'}
   if(Test-Path -LiteralPath $path){throw '保存先が既に存在します。別のファイル名を指定してください。'}
   $extension=[IO.Path]::GetExtension($path).ToLowerInvariant()
   if($extension -eq '.xlsx' -and $script:ExcelBook.HasVBProject){throw 'マクロを含むブックはxlsmまたはxlsbなどのマクロ対応形式で保存してください。'}
   $formats=@{'.xlsx'=51;'.xlsm'=52;'.xlsb'=50;'.xls'=56}
   $script:ExcelBook.SaveAs($path,$formats[$extension])
   Write-Log "Excelブックを名前を付けて保存しました: $path"
  }
  'Excelブック保存' {
   Assert-ExcelBook
   if($script:ExcelBook.ReadOnly){throw '読み取り専用のブックは上書き保存できません。'}
   $script:ExcelBook.Save()
  }
  'Excelブックを閉じる' {
   Assert-ExcelBook
   Save-ExcelBeforeClose
   $script:ExcelBook.Close($false)
   Release-ExcelObject $script:ExcelBook;$script:ExcelBook=$null;$script:ExcelSheetName=$null
   # Do not close additional workbooks the user may have opened in this instance.
   $books=$null
   try{
    $books=$script:ExcelApp.Workbooks
    if($books.Count -eq 0){$script:ExcelApp.Quit();Release-ExcelObject $script:ExcelApp;$script:ExcelApp=$null}
   }finally{Release-ExcelObject $books}
  }
 }
}
