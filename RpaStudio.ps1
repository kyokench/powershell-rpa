#requires -Version 5.1
$script:RuntimeSourcePath=$PSCommandPath
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Security
. (Join-Path $PSScriptRoot 'ElementAutomation.ps1')
. (Join-Path $PSScriptRoot 'WebAutomation.ps1')
. (Join-Path $PSScriptRoot 'ExcelAutomation.ps1')
. (Join-Path $PSScriptRoot 'DateAutomation.ps1')
. (Join-Path $PSScriptRoot 'WindowAutomation.ps1')
. (Join-Path $PSScriptRoot 'ImageAutomation.ps1')
. (Join-Path $PSScriptRoot 'MailAutomation.ps1')
. (Join-Path $PSScriptRoot 'FlowAutomation.ps1')
. (Join-Path $PSScriptRoot 'FileAutomation.ps1')
. (Join-Path $PSScriptRoot 'BrowserPrintAutomation.ps1')
Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class RpaNative {
 [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
 [DllImport("user32.dll")] public static extern void mouse_event(uint f, uint x, uint y, uint d, UIntPtr e);
 [DllImport("user32.dll")] public static extern short GetAsyncKeyState(int key);
 [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
 [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
 public static uint ForegroundProcess() { uint process; GetWindowThreadProcessId(GetForegroundWindow(),out process); return process; }
 [StructLayout(LayoutKind.Sequential)] struct Keyboard { public ushort vk, scan; public uint flags, time; public UIntPtr extra; }
 [StructLayout(LayoutKind.Sequential)] struct Mouse { public int x,y; public uint data,flags,time; public UIntPtr extra; }
 [StructLayout(LayoutKind.Explicit)] struct InputData { [FieldOffset(0)] public Keyboard keyboard; [FieldOffset(0)] public Mouse mouse; }
 [StructLayout(LayoutKind.Sequential)] struct Input { public uint type; public InputData data; }
 [DllImport("user32.dll", SetLastError=true)] static extern uint SendInput(uint count, Input[] inputs, int size);
 public static void TypeCharacter(char character) {
  Input[] keys = new Input[2];
  keys[0].type=keys[1].type=1;
  keys[0].data.keyboard.scan=keys[1].data.keyboard.scan=character;
  keys[0].data.keyboard.flags=4; keys[1].data.keyboard.flags=6;
  if(SendInput(2,keys,Marshal.SizeOf(typeof(Input)))!=2) throw new InvalidOperationException("文字を送信できませんでした。対象アプリの権限を確認してください。");
 }
}
'@
[System.Windows.Forms.Application]::EnableVisualStyles()
$script:running = $false
$script:cancel = $false
$script:path = $null
$script:SavedScenarioSnapshot = '[]'
$script:ScenarioRequestedClose = $false
$script:AutoRunScenario = $null
$form = New-Object Windows.Forms.Form
$form.Text = 'PowerShell RPA Studio'
$form.Size = New-Object Drawing.Size(1060,740)
$form.MinimumSize = New-Object Drawing.Size(900,650)
$form.StartPosition = 'CenterScreen'
$form.Font = New-Object Drawing.Font('Yu Gothic UI',10)

$toolbar = New-Object Windows.Forms.FlowLayoutPanel
$toolbar.Dock = 'Top'; $toolbar.Height = 90
$toolbar.AutoSize = $true; $toolbar.AutoSizeMode = 'GrowAndShrink'
$form.Controls.Add($toolbar)
function New-Button($label, $handler) {
 $b = New-Object Windows.Forms.Button
 $b.Text = $label; $b.AutoSize = $true; $b.Height = 34
 $b.Add_Click($handler); $toolbar.Controls.Add($b)
 return $b
}
$bottom = New-Object Windows.Forms.Panel
$bottom.Dock = 'Bottom'; $bottom.Height = 215
$form.Controls.Add($bottom)
$hint = New-Object Windows.Forms.Label
$hint.Text = '操作を追加・編集 → 保存 → 実行。実行開始まで3秒。Esc長押し、または停止ボタンで停止します。'
$hint.Dock = 'Top'; $hint.Height = 30; $bottom.Controls.Add($hint)
$log = New-Object Windows.Forms.TextBox
$log.Multiline = $true; $log.ReadOnly = $true; $log.ScrollBars = 'Vertical'
$log.Dock = 'Bottom'; $log.Height = 180; $bottom.Controls.Add($log)
$grid = New-Object Windows.Forms.DataGridView
$grid.Dock = 'Fill'; $grid.AllowUserToAddRows = $false
$grid.AllowUserToDeleteRows = $false; $grid.RowHeadersVisible = $true
$grid.SelectionMode = 'FullRowSelect'; $grid.MultiSelect = $true
$grid.AutoSizeColumnsMode = 'Fill'
$form.Controls.Add($grid); $grid.BringToFront()
$status = New-Object Windows.Forms.StatusStrip
$positionLabel = New-Object Windows.Forms.ToolStripStatusLabel
$executionLabel = New-Object Windows.Forms.ToolStripStatusLabel
$executionLabel.Text = '待機中'
[void]$status.Items.Add($executionLabel)
[void]$status.Items.Add($positionLabel)
$form.Controls.Add($status)
$positionTimer = New-Object Windows.Forms.Timer
$positionTimer.Interval = 100
$positionTimer.Add_Tick({
 $p = [Windows.Forms.Cursor]::Position
 $positionLabel.Text = "現在のマウス位置  X: $($p.X)   Y: $($p.Y)    |    Ctrl / Shift + 行見出しクリックで複数選択"
})
$positionTimer.Start()
$excelCellActions=@('Excelセル入力','Excelセル選択','Excelセルコピー','Excelセル値を変数に保存')
$excelActions=@('Excelブックを開く','Excelブックをアクティブ化','Excelシート選択','Excelシートをアクティブ化')+$excelCellActions+@('Excelシート印刷','ExcelシートPDF保存','Excelブック保存','Excelブックを名前を付けて保存','Excelブックを閉じる')
$actions = @('待機','マウス移動','左クリック','ダブルクリック','右クリック','文字入力','キー送信','URLを開く','アプリ起動','要素クリック','要素入力','要素フォーカス','ID入力','パスワード入力','Web用URLを開く','ウェブ要素クリック','ウェブ要素入力','日付入力','ウィンドウをアクティブ化','RPA終了','画像クリック','画像ダブルクリック','画像待機') + $excelActions
$actionColumn = New-Object Windows.Forms.DataGridViewComboBoxColumn
$actions += @('メール作成','Outlookをアクティブ化')
$actions += @('日付条件If','曜日条件If','Else','EndIf')
$fileActions=@('フォルダを開く','フォルダ作成','フォルダコピー','フォルダ移動','フォルダ名変更','フォルダ削除','ファイル作成','ファイルコピー','ファイル移動','ファイル名変更','ファイル削除')
$flowActions=@('日付条件If','曜日条件If','画像条件If','メール本文条件If','変数条件If','Else','EndIf')
$actions += @('画像条件If','メール本文条件If','Outlook受信','メール本文コピー')+$fileActions
$actions += @('変数設定','変数条件If','変数計算','繰り返し開始','繰り返し終了','ブラウザ印刷')
$actionColumn.Name = 'Action'; $actionColumn.HeaderText = '操作'
$actionColumn.Items.AddRange([object[]]$actions); $actionColumn.FillWeight = 32
[void]$grid.Columns.Add($actionColumn)
foreach ($col in @(@('Value','値（文字・キー・URL・アプリ）',85),@('X','X',18),@('Y','Y',18),@('Delay','操作後の待機(ms)',30),@('Target','対象要素（JSON）',65))) {
 $c = New-Object Windows.Forms.DataGridViewTextBoxColumn
 $c.Name = $col[0]; $c.HeaderText = $col[1]; $c.FillWeight = $col[2]
 [void]$grid.Columns.Add($c)
}
$stateColumn = New-Object Windows.Forms.DataGridViewTextBoxColumn
$stateColumn.Name='State'; $stateColumn.HeaderText='実行状態'; $stateColumn.ReadOnly=$true
$stateColumn.FillWeight=40
[void]$grid.Columns.Add($stateColumn)
$secretColumn = New-Object Windows.Forms.DataGridViewTextBoxColumn
$secretColumn.Name='ProtectedValue'; $secretColumn.Visible=$false
[void]$grid.Columns.Add($secretColumn)
$dateColumn=New-Object Windows.Forms.DataGridViewTextBoxColumn
$dateColumn.Name='DateOptions';$dateColumn.Visible=$false
[void]$grid.Columns.Add($dateColumn)
$repeatColumn=New-Object Windows.Forms.DataGridViewTextBoxColumn
$repeatColumn.Name='Repeat';$repeatColumn.HeaderText='キー回数';$repeatColumn.FillWeight=22
$repeatColumn.DefaultCellStyle.NullValue='1'
[void]$grid.Columns.Add($repeatColumn)
$repeatColumn.DisplayIndex=2
$memoColumn=New-Object Windows.Forms.DataGridViewTextBoxColumn
$memoColumn.Name='Memo';$memoColumn.HeaderText='備考';$memoColumn.FillWeight=60
[void]$grid.Columns.Add($memoColumn)
$grid.RowHeadersWidth=66
$grid.Add_RowPostPaint({
 param($sender,$e)
 $bounds=[Drawing.Rectangle]::new($e.RowBounds.Left+17,$e.RowBounds.Top,$sender.RowHeadersWidth-20,$e.RowBounds.Height)
 $color=if($sender.Rows[$e.RowIndex].Selected){[Drawing.SystemColors]::HighlightText}else{[Drawing.SystemColors]::ControlText}
 [Windows.Forms.TextRenderer]::DrawText($e.Graphics,[string]($e.RowIndex+1),$sender.Font,$bounds,$color,([Windows.Forms.TextFormatFlags]::Right -bor [Windows.Forms.TextFormatFlags]::VerticalCenter))
})
$grid.Add_CellFormatting({param($sender,$e)
 if($e.RowIndex -ge 0 -and $grid.Columns[$e.ColumnIndex].Name -eq 'Target' -and $grid.Rows[$e.RowIndex].Cells['Action'].Value -in @('画像クリック','画像ダブルクリック','画像待機','画像条件If')){
  try{
   $target=[string]$e.Value|ConvertFrom-Json -ErrorAction Stop
   if($target.Kind -eq 'Image'){$e.Value="画像 $($target.Width)×$($target.Height)px / 横 $([int]$target.OffsetX) / 縦 $([int]$target.OffsetY)";$e.FormattingApplied=$true}
  }catch{}
 }
})
$grid.Add_CellBeginEdit({ param($sender,$e)
 if ($grid.Columns[$e.ColumnIndex].Name -eq 'Value' -and $grid.Rows[$e.RowIndex].Cells['Action'].Value -in @('ID入力','パスワード入力')) {
  $e.Cancel=$true
  Write-Log 'ID・パスワードは「入力情報設定」から登録してください。'
 }
})
$grid.Add_CellValueChanged({ param($sender,$e)
 if($e.RowIndex -ge 0 -and $e.ColumnIndex -eq 0) {
  $row=$grid.Rows[$e.RowIndex]
  if($row.Cells['Action'].Value -in @('ID入力','パスワード入力')) {
   $row.Cells['Value'].Value=if($row.Cells['ProtectedValue'].Value){'[暗号化済み]'}else{'[未設定]'}
  } else { $row.Cells['ProtectedValue'].Value='' }
 }
})
function Protect-InputValue([string]$value) {
 $bytes=[Text.Encoding]::UTF8.GetBytes($value)
 try {
  $encrypted=[Security.Cryptography.ProtectedData]::Protect($bytes,$null,[Security.Cryptography.DataProtectionScope]::CurrentUser)
  'DPAPI:v1:' + [Convert]::ToBase64String($encrypted)
 } finally { [Array]::Clear($bytes,0,$bytes.Length) }
}
function Unprotect-InputValue([string]$value) {
 $bytes=$null
 try {
  if(-not $value.StartsWith('DPAPI:v1:')){throw 'Unsupported format'}
  $bytes=[Security.Cryptography.ProtectedData]::Unprotect([Convert]::FromBase64String($value.Substring(9)),$null,[Security.Cryptography.DataProtectionScope]::CurrentUser)
  [Text.Encoding]::UTF8.GetString($bytes)
 } catch { throw '入力情報を復号できません。同じPC・Windowsユーザーで実行するか、「入力情報設定」で登録し直してください。' }
 finally { if($null -ne $bytes){[Array]::Clear($bytes,0,$bytes.Length)} }
}
function Add-StoredStep($step) {
 $index=$grid.Rows.Add($step.Action,$step.Value,$step.X,$step.Y,$step.Delay,$step.Target)
 $grid.Rows[$index].Cells['ProtectedValue'].Value=[string]$step.ProtectedValue
 $grid.Rows[$index].Cells['DateOptions'].Value=[string]$step.DateOptions
 $grid.Rows[$index].Cells['Memo'].Value=[string]$step.Memo
 $grid.Rows[$index].Cells['Repeat'].Value=if([string]::IsNullOrWhiteSpace([string]$step.Repeat)){'1'}else{[string]$step.Repeat}
 if($step.Action -in @('ID入力','パスワード入力')) { $grid.Rows[$index].Cells['Value'].Value='[暗号化済み]' }
}
function Invoke-ProtectedInput($step) {
 $plain=$null
 try {
  $plain=Unprotect-InputValue $step.ProtectedValue
  if($step.Target -and ($step.Target|ConvertFrom-Json).Kind -eq 'Web'){
   Invoke-WebStep $step -InputMode -inputValue $plain
   return
  }
  $element=$null; $direct=$false
  if($step.Target) {
   $element=Resolve-TargetElement $step.Target
   $pattern=$null
   if($element.TryGetCurrentPattern([Windows.Automation.ValuePattern]::Pattern,[ref]$pattern)) {
    if($pattern.Current.IsReadOnly){throw 'Read only'}
    ([Windows.Automation.ValuePattern]$pattern).SetValue($plain)
    $direct=$true
   } else { $element.SetFocus(); Wait-Rpa 100 }
  }
  if(-not $direct) {
   $foreground=[RpaNative]::GetForegroundWindow()
   if($foreground -eq [IntPtr]::Zero -or [RpaNative]::ForegroundProcess() -eq $PID){throw 'No external input target'}
   if(-not $element){$element=[Windows.Automation.AutomationElement]::FocusedElement}
   foreach($character in $plain.ToCharArray()) {
    Wait-Rpa 0
    if([RpaNative]::GetForegroundWindow() -ne $foreground){throw 'Focus changed'}
    if($element -and -not [Windows.Automation.Automation]::Compare($element,[Windows.Automation.AutomationElement]::FocusedElement)){throw 'Target focus changed'}
    [RpaNative]::TypeCharacter($character)
   }
  }
 } catch {
  if($_.Exception -is [OperationCanceledException] -or $script:cancel){throw [OperationCanceledException]::new('実行を停止しました。')}
  throw 'ID・パスワード入力に失敗しました。登録情報の復号、対象欄の指定、入力対応、対象アプリの権限を確認してください。'
 } finally { $plain=$null }
}
function Set-StepState([int]$rowNumber, [string]$state) {
 $row=$grid.Rows[$rowNumber-1]
 $row.Cells['State'].Value="$state（行 $rowNumber）"
 $color=switch($state) {
  '実行中' { [Drawing.Color]::LightYellow }
  'エラー' { [Drawing.Color]::MistyRose }
  '中断' { [Drawing.Color]::Gainsboro }
  default { [Drawing.Color]::White }
 }
 $row.DefaultCellStyle.BackColor=$color
 $row.DefaultCellStyle.SelectionBackColor=$color
 $row.DefaultCellStyle.SelectionForeColor=[Drawing.Color]::Black
 if($state -in @('実行中','エラー','中断') -and -not $row.Displayed) {
  $grid.FirstDisplayedScrollingRowIndex=$rowNumber-1
 }
 $grid.InvalidateRow($row.Index)
}
function Write-Log($message) { $log.AppendText(('[' + (Get-Date -Format HH:mm:ss) + '] ' + $message + "`r`n")) }
function Get-Steps([switch]$SelectedOnly) {
 [void]$grid.EndEdit()
 foreach ($r in $grid.Rows) {
  if ($SelectedOnly -and -not $r.Selected) { continue }
  $value=if($r.Cells['Action'].Value -in @('ID入力','パスワード入力')){'[暗号化済み]'}else{[string]$r.Cells['Value'].Value}
  $repeat=if([string]::IsNullOrWhiteSpace([string]$r.Cells['Repeat'].Value)){'1'}else{[string]$r.Cells['Repeat'].Value}
  [pscustomobject]@{ RowNumber=$r.Index+1; Action=[string]$r.Cells['Action'].Value; Value=$value; X=[string]$r.Cells['X'].Value; Y=[string]$r.Cells['Y'].Value; Delay=[string]$r.Cells['Delay'].Value; Target=[string]$r.Cells['Target'].Value; ProtectedValue=[string]$r.Cells['ProtectedValue'].Value; DateOptions=[string]$r.Cells['DateOptions'].Value; Repeat=$repeat; Memo=[string]$r.Cells['Memo'].Value }
 }
}
function Check-Steps($steps, [switch]$DecryptSecrets) {
 if ($steps.Count -eq 0) { throw '操作を追加してください。' }
 Assert-ScenarioFlow $steps
 foreach ($s in $steps) {
  if ($s.Action -notin $actions) { throw "未対応の操作: $($s.Action)" }
  if($s.Action -eq 'メール作成'){$null=Read-MailTarget $s.Target}
  if($s.Action -eq '変数設定'){$null=Read-VariableTarget $s.Target}
  if($s.Action -eq '変数計算'){$null=Read-VariableCalculation $s.Target}
  if($s.Action -eq 'ブラウザ印刷'){$null=Read-BrowserPrintSettings $s.Target}
  if($s.Action -in @('メール本文コピー','メール本文条件If')){$null=Read-MailQuery $s.Target}
  if($s.Action -eq 'Outlook受信' -and [string]::IsNullOrWhiteSpace($s.Value)){throw 'Outlook受信の値には受信専用グループ名を入力してください。'}
  if($s.Action -in $fileActions){
   $fileTarget=Read-FileTarget $s.Target
   $null=Resolve-RpaFilePath $s.Value -ValidateTemplate -AllowRoot:($s.Action -eq 'フォルダを開く')
   if($s.Action -in @('フォルダコピー','ファイルコピー','フォルダ移動','ファイル移動')){$null=Resolve-RpaFilePath $fileTarget.Destination -ValidateTemplate}
   if($s.Action -in @('フォルダ名変更','ファイル名変更')){$null=Resolve-RpaNewName $fileTarget.NewName -ValidateTemplate}
  }
  if($s.Action -in @('画像クリック','画像ダブルクリック','画像待機')){
   $imageTarget=Read-ImageTarget $s.Target
   $imageTarget.Bitmap.Dispose()
  }
  if($s.Action -eq 'キー送信'){$null=Get-KeyRepeatCount $s}
  if($s.Action -eq 'ウィンドウをアクティブ化'){
   if([string]::IsNullOrWhiteSpace($s.Value)){throw '「ウィンドウ指定」で対象を選ぶか、値にウィンドウ名を入力してください。'}
   if($s.Target -and ($s.Target|ConvertFrom-Json -ErrorAction Stop).Kind -ne 'Window'){throw '「ウィンドウ指定」で対象を指定し直してください。'}
  }
  $dateTarget=$null;$excelTarget=$null
  if($s.Action -eq '日付入力'){
   $null=Get-DateInputText $s -ValidateTemplate
   if($s.Target){$dateTarget=$s.Target|ConvertFrom-Json -ErrorAction Stop}
  }
  if($s.Action -eq 'Excelブックを開く'){
   $null=Resolve-ExcelSaveAsPath $s.Value (Get-RpaToday) -ValidateTemplate
  }
  if($s.Action -eq 'Excelブックを名前を付けて保存'){$null=Resolve-ExcelSaveAsPath $s.Value (Get-RpaToday) -ValidateTemplate}
  if($s.Action -in @('Excelシート選択','Excelシートをアクティブ化') -and [string]::IsNullOrWhiteSpace($s.Value)){throw 'Excelのシート名を値に入力してください。'}
  if($s.Action -eq 'Excelセル値を変数に保存'){Assert-RpaVariableName $s.Value.Trim()}
  if($s.Action -in $excelCellActions -or ($dateTarget -and $dateTarget.Kind -eq 'Excel')){
   $excelTarget=$s.Target|ConvertFrom-Json -ErrorAction Stop
   if($excelTarget.Kind -ne 'Excel'){throw '「Excel操作設定」でセルを設定してください。'}
   $null=Resolve-ExcelCellAddress $excelTarget.Cell ([datetime]::Today)
  }
  if($s.Action -in @('Excelシート印刷','ExcelシートPDF保存')){
   $sheetTarget=$s.Target|ConvertFrom-Json -ErrorAction Stop
   if($sheetTarget.Kind -ne 'Excel'){throw '「Excel操作設定」で対象シートを設定してください。'}
   if($s.Action -eq 'ExcelシートPDF保存' -and -not [IO.Path]::IsPathRooted([string]$s.Value)){throw 'PDFの保存先フォルダーを指定してください。'}
   if($s.Action -eq 'ExcelシートPDF保存'){$null=Resolve-ExcelPdfName $sheetTarget (Get-RpaToday) -ValidateTemplate}
  }
  if ($s.Action -in @('ID入力','パスワード入力')) {
   if(-not $s.ProtectedValue -or -not $s.ProtectedValue.StartsWith('DPAPI:v1:')) { throw "行 $($s.RowNumber): 「入力情報設定」でID・パスワードを登録してください。" }
   if($DecryptSecrets) {
    $secretCheck=Unprotect-InputValue $s.ProtectedValue
    $secretCheck=$null
   }
  }
  $webTarget=$null
  if($s.Action -in @('ウェブ要素クリック','ウェブ要素入力') -or ($s.Action -in @('ID入力','パスワード入力','日付入力') -and $s.Target -and ($s.Target|ConvertFrom-Json).Kind -eq 'Web')){
   $webTarget=$s.Target|ConvertFrom-Json -ErrorAction Stop
   $pageUri=$null
   if($webTarget.Kind -ne 'Web' -or -not $webTarget.Selector -or -not [uri]::TryCreate($webTarget.PageUrl,[UriKind]::Absolute,[ref]$pageUri) -or $pageUri.Scheme -notin @('http','https')){throw '「ウェブ要素取得」で対象を設定してください。'}
  }
  if ($s.Action -in @('要素クリック','要素入力','要素フォーカス') -or ($s.Action -in @('ID入力','パスワード入力','日付入力') -and $s.Target -and -not $webTarget -and -not $excelTarget)) {
   $target = $s.Target | ConvertFrom-Json -ErrorAction Stop
   if (-not $target.Process -or -not $target.Window -or -not $target.Type -or (-not $target.Id -and -not $target.Name)) { throw '対象要素が未設定です。「要素取得」で取得してください。' }
  }
  $n = 0
  if (-not [int]::TryParse($s.Delay,[ref]$n) -or $n -lt 0 -or $n -gt 3600000) { throw '操作後の待機は0～3600000msの整数で指定してください。' }
  if ($s.Action -in @('マウス移動','左クリック','ダブルクリック','右クリック')) {
   foreach ($v in @($s.X,$s.Y)) { if (-not [int]::TryParse($v,[ref]$n)) { throw '座標は整数で指定してください。' } }
  }
  if ($s.Action -eq '待機' -and (-not [int]::TryParse($s.Value,[ref]$n) -or $n -lt 0 -or $n -gt 3600000)) { throw '待機の値は0～3600000msで指定してください。' }
  if ($s.Action -in @('URLを開く','Web用URLを開く')) {
   $uri = $null
   if (-not [uri]::TryCreate($s.Value,[UriKind]::Absolute,[ref]$uri) -or $uri.Scheme -notin @('http','https')) { throw 'URLはhttp://またはhttps://で指定してください。' }
  }
  if ($s.Action -in @('アプリ起動','キー送信') -and [string]::IsNullOrWhiteSpace($s.Value)) { throw '値を入力してください。' }
 }
}
function Wait-Rpa([int]$ms) {
 $timer = [Diagnostics.Stopwatch]::StartNew()
 do {
  [Windows.Forms.Application]::DoEvents()
  if ($script:cancel -or ([RpaNative]::GetAsyncKeyState(27) -band 0x8000)) { throw [OperationCanceledException]::new('実行を停止しました。') }
  if ($timer.ElapsedMilliseconds -ge $ms) { break }
  Start-Sleep -Milliseconds 20
 } while ($true)
}
function Mouse-Click([uint32]$down,[uint32]$up) {
 [RpaNative]::mouse_event($down,0,0,0,[UIntPtr]::Zero)
 [RpaNative]::mouse_event($up,0,0,0,[UIntPtr]::Zero)
}
function Get-KeyRepeatCount($step) {
 if([string]::IsNullOrWhiteSpace([string]$step.Repeat)){return 1}
 $count=0
 if(-not [int]::TryParse([string]$step.Repeat,[ref]$count) -or $count -lt 1 -or $count -gt 10000){throw 'キー回数は1～10000の整数で指定してください。'}
 return $count
}
function Send-RpaKeys([string]$keys){[Windows.Forms.SendKeys]::SendWait([regex]::Replace($keys,'(?i)\{SPACE\}',' '))}
function Invoke-KeyStep($step) {
 $count=Get-KeyRepeatCount $step
 for($iteration=0;$iteration -lt $count;$iteration++){
  Wait-Rpa 0
  Send-RpaKeys $step.Value
  if($iteration -lt $count-1){Wait-Rpa 50}
 }
}
function Copy-SelectedSteps {
 if($grid.SelectedRows.Count -eq 0){Write-Log 'コピーする行を選択してください。';return}
 $steps=@(Get-Steps -SelectedOnly)
 $insertIndex=1+($grid.SelectedRows|Measure-Object -Property Index -Maximum).Maximum
 for($offset=0;$offset -lt $steps.Count;$offset++){
  $step=$steps[$offset];$index=[int]$insertIndex+$offset
  $grid.Rows.Insert($index,[object[]]@($step.Action,$step.Value,$step.X,$step.Y,$step.Delay,$step.Target))
  $grid.Rows[$index].Cells['ProtectedValue'].Value=$step.ProtectedValue
  $grid.Rows[$index].Cells['DateOptions'].Value=$step.DateOptions
  $grid.Rows[$index].Cells['Repeat'].Value=$step.Repeat
  $grid.Rows[$index].Cells['Memo'].Value=$step.Memo
 }
 $grid.ClearSelection();$grid.CurrentCell=$grid.Rows[[int]$insertIndex].Cells['Action']
 for($offset=0;$offset -lt $steps.Count;$offset++){$grid.Rows[[int]$insertIndex+$offset].Selected=$true}
 Write-Log "$($steps.Count)行を選択範囲の下にコピーしました。"
}
function Export-ScenarioFile($destination, $steps) {
 Check-Steps $steps
 $encoding = [Text.UTF8Encoding]::new($true)
 $scenario = @{Version=1; Steps=@($steps)} | ConvertTo-Json -Depth 8
 $payload = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($scenario))
 if($script:AutoRunScenario){
  # The running temporary script already contains every module. Reuse it so
  # recipients can export again without the original installation directory.
  $source=[IO.File]::ReadAllText($script:RuntimeSourcePath)
 }else{
  $source = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'RpaStudio.ps1'))
  foreach($moduleName in @('ElementAutomation.ps1','WebAutomation.ps1','ExcelAutomation.ps1','DateAutomation.ps1','WindowAutomation.ps1','ImageAutomation.ps1','MailAutomation.ps1','FlowAutomation.ps1','FileAutomation.ps1','BrowserPrintAutomation.ps1')){
   $module=[IO.File]::ReadAllText((Join-Path $PSScriptRoot $moduleName))
   $source=$source.Replace((". (Join-Path `$PSScriptRoot '"+$moduleName+"')"),$module)
  }
 }
 $declaration='(?m)^\$script:AutoRunScenario = (?:\$null|''[A-Za-z0-9+/=]*'')\r?$'
 if([regex]::Matches($source,$declaration).Count -ne 1){throw '実行プログラムの読み込みに失敗しました。最新版のRPA Studioから実行ファイルを作成し直してください。'}
 $source = [regex]::Replace($source,$declaration, [System.Text.RegularExpressions.MatchEvaluator]{ param($match) '$script:AutoRunScenario = ''' + $payload + '''' })
 $bytes = $encoding.GetPreamble() + $encoding.GetBytes($source)
 $encoded = [Convert]::ToBase64String($bytes)
 $lines = New-Object 'System.Collections.Generic.List[string]'
 $lines.Add('Option Explicit')
 $lines.Add('Dim fso, shell, tempPath, node, stream, data, result')
 $lines.Add('Set fso = CreateObject("Scripting.FileSystemObject")')
 $lines.Add('Set shell = CreateObject("WScript.Shell")')
 $lines.Add('tempPath = fso.BuildPath(fso.GetSpecialFolder(2), fso.GetTempName & ".ps1")')
 $lines.Add('data = ""')
 for ($i=0; $i -lt $encoded.Length; $i+=120) {
  $lines.Add('data = data & "' + $encoded.Substring($i,[Math]::Min(120,$encoded.Length-$i)) + '"')
 }
 $lines.Add('Set node = CreateObject("Msxml2.DOMDocument.6.0").createElement("base64")')
 $lines.Add('node.dataType = "bin.base64"')
 $lines.Add('node.text = data')
 $lines.Add('Set stream = CreateObject("ADODB.Stream")')
 $lines.Add('stream.Type = 1')
 $lines.Add('stream.Open')
 $lines.Add('stream.Write node.nodeTypedValue')
 $lines.Add('stream.SaveToFile tempPath, 2')
 $lines.Add('stream.Close')
 $lines.Add('result = shell.Run("powershell.exe -NoProfile -STA -WindowStyle Hidden -ExecutionPolicy Bypass -File " & Chr(34) & tempPath & Chr(34), 0, True)')
 $lines.Add('fso.DeleteFile tempPath, True')
 $lines.Add('If result <> 0 Then MsgBox "Scenario launch failed. Code: " & result, 16, "RPA Studio"')
 [IO.File]::WriteAllLines($destination,$lines.ToArray(),[Text.Encoding]::ASCII)
}
function Get-ScenarioSnapshot($steps) {
 ConvertTo-Json -InputObject @($steps) -Depth 8 -Compress
}
$new = New-Button '新規' {
 if ($grid.Rows.Count -gt 0 -and [Windows.Forms.MessageBox]::Show('未保存の変更を破棄して新規作成しますか？','新規','YesNo') -ne 'Yes') { return }
 $grid.Rows.Clear(); $script:path = $null
 $script:SavedScenarioSnapshot = '[]'
}
$open = New-Button '開く' {
 $d = New-Object Windows.Forms.OpenFileDialog; $d.Filter = 'RPAシナリオ (*.json)|*.json'
 if ($d.ShowDialog() -eq 'OK') {
  try {
   $doc = Get-Content -LiteralPath $d.FileName -Raw -Encoding UTF8 | ConvertFrom-Json
   if ($doc.Version -ne 1) { throw '対応していないシナリオ形式です。' }
   $steps = @($doc.Steps); Check-Steps $steps
   if ($grid.Rows.Count -gt 0 -and [Windows.Forms.MessageBox]::Show('現在の編集内容を置き換えますか？','開く','YesNo') -ne 'Yes') { return }
   $grid.Rows.Clear()
   foreach ($s in $steps) { Add-StoredStep $s }
   $script:SavedScenarioSnapshot = Get-ScenarioSnapshot @(Get-Steps)
   $script:path = $d.FileName; Write-Log "読込: $script:path"
  } catch { [void][Windows.Forms.MessageBox]::Show($_.Exception.Message,'読込エラー') }
 }
 $d.Dispose()
}
$save = New-Button '名前を付けて保存' {
 [void](Save-CurrentScenario -SaveAs)
}
function Save-CurrentScenario([switch]$SaveAs) {
 $d=$null
 try {
  $steps = @(Get-Steps); Check-Steps $steps
  $destination=$script:path
  if ($SaveAs -or -not $destination) {
   $d = New-Object Windows.Forms.SaveFileDialog; $d.Filter = 'RPAシナリオ (*.json)|*.json'; $d.DefaultExt = 'json'
   if ($destination) { $d.FileName = $destination }
   if ($d.ShowDialog($form) -ne 'OK') { return $false }
   $destination=$d.FileName
  }
  @{Version=1; Steps=$steps} | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $destination -Encoding UTF8 -ErrorAction Stop
  $script:path=$destination
  $script:SavedScenarioSnapshot=Get-ScenarioSnapshot $steps
  Write-Log "保存: $script:path"
  return $true
 } catch {
  [void][Windows.Forms.MessageBox]::Show($form,$_.Exception.Message,'保存エラー')
  return $false
 } finally { if($d){$d.Dispose()} }
}
function Confirm-ScenarioClose {
 if ((Get-ScenarioSnapshot @(Get-Steps)) -ceq $script:SavedScenarioSnapshot) { return $true }
 $message=if($script:path){"未保存の変更があります。`r`n次のシナリオに上書き保存しますか？`r`n$script:path"}else{'未保存の変更があります。シナリオを名前を付けて保存しますか？'}
 $answer=[Windows.Forms.MessageBox]::Show($form,$message,'終了前の保存確認','YesNoCancel','Question','Button3')
 switch($answer){
  'Yes' { return (Save-CurrentScenario) }
  'No' { return $true }
  default { return $false }
 }
}
$export = New-Button '実行ファイル保存' {
 $d = New-Object Windows.Forms.SaveFileDialog
 $d.Filter = 'シナリオ実行ファイル (*.vbs)|*.vbs'; $d.DefaultExt='vbs'; $d.FileName='シナリオ実行.vbs'
 try {
  $steps=@(Get-Steps); Check-Steps $steps
  if ($d.ShowDialog() -eq 'OK') {
   Export-ScenarioFile $d.FileName $steps
   $script:SavedScenarioSnapshot=Get-ScenarioSnapshot $steps
   Write-Log "実行ファイル保存: $($d.FileName)（保存時点の全行を実行）"
  }
 } catch { [void][Windows.Forms.MessageBox]::Show($_.Exception.Message,'書き出しエラー') }
 finally { $d.Dispose() }
}
$add = New-Button '操作追加' {
 [void]$grid.EndEdit()
 $insertIndex = $grid.Rows.Count
 if ($grid.SelectedRows.Count) {
  $insertIndex = ($grid.SelectedRows | Measure-Object -Property Index -Minimum).Minimum
 }
 $grid.Rows.Insert([int]$insertIndex, [object[]]@('待機','1000','0','0','300'))
 $grid.ClearSelection()
 $grid.CurrentCell = $grid.Rows[$insertIndex].Cells['Action']
 $grid.Rows[$insertIndex].Selected = $true
}
$addBelow = New-Button '操作追加（下）' {
 [void]$grid.EndEdit()
 $insertIndex = $grid.Rows.Count
 if ($grid.SelectedRows.Count) {
  $insertIndex = 1 + ($grid.SelectedRows | Measure-Object -Property Index -Maximum).Maximum
 }
 $grid.Rows.Insert([int]$insertIndex, [object[]]@('待機','1000','0','0','300'))
 $grid.ClearSelection()
 $grid.CurrentCell = $grid.Rows[$insertIndex].Cells['Action']
 $grid.Rows[$insertIndex].Selected = $true
}
$copyRows=New-Button '行コピー' {Copy-SelectedSteps}
$windowSetup=New-Button 'ウィンドウ指定' {
 if($grid.SelectedRows.Count -ne 1){Write-Log '対象を登録する行を1行選択してください。';return}
 [void]$grid.EndEdit();$row=$grid.SelectedRows[0]
 $windows=@([RpaWindows]::List()|Where-Object{$_.ProcessId -ne $PID}|Sort-Object ProcessName,Title)
 if($windows.Count -eq 0){Write-Log '対象ウィンドウがありません。対象アプリを開いてください。';return}
 $dialog=New-Object Windows.Forms.Form
 $dialog.Text='アクティブ化するウィンドウを選択';$dialog.Size=New-Object Drawing.Size(760,360);$dialog.StartPosition='CenterParent'
 $list=New-Object Windows.Forms.ListBox;$list.Dock='Fill';$list.HorizontalScrollbar=$true
 foreach($window in $windows){[void]$list.Items.Add(($window.ProcessName+' | '+$window.Title))};$list.SelectedIndex=0
 $ok=New-Object Windows.Forms.Button;$ok.Text='指定';$ok.Dock='Bottom';$ok.Height=35;$ok.DialogResult='OK'
 $dialog.Controls.Add($list);$dialog.Controls.Add($ok);$dialog.AcceptButton=$ok
 try{
  if($dialog.ShowDialog($form) -eq 'OK'){
   $window=$windows[$list.SelectedIndex]
   $row.Cells['Action'].Value='ウィンドウをアクティブ化';$row.Cells['Value'].Value=$window.Title
   $row.Cells['Target'].Value=@{Kind='Window';Process=$window.ProcessName;Class=$window.ClassName}|ConvertTo-Json -Compress
   Write-Log "行 $($row.Index+1): 対象ウィンドウを指定しました。"
  }
 }finally{$dialog.Dispose()}
}
$imagePick=New-Button '画像取得' {
 if($grid.SelectedRows.Count -ne 1){Write-Log '画像を登録する行を1行選択してください。';return}
 [void]$grid.EndEdit();$row=$grid.SelectedRows[0]
 $previousState=$form.WindowState
 try{
  $toolbar.Enabled=$false;$form.WindowState='Minimized'
  $script:cancel=$false;Wait-Rpa 500
  $target=Capture-ImageTarget
  if($target){
   $row.Cells['Target'].Value=$target|ConvertTo-Json -Compress
   if($row.Cells['Action'].Value -notin @('画像クリック','画像ダブルクリック','画像待機','画像条件If')){$row.Cells['Action'].Value='画像クリック';$row.Cells['Value'].Value=''}
   Write-Log "見本画像を保存しました（$($target.Width)×$($target.Height)px）。画像条件Ifでは画像の有無を判定します。"
  }
 }catch{Write-Log "画像取得停止: $($_.Exception.Message)"}
 finally{$toolbar.Enabled=$true;$form.WindowState=$previousState}
}
$imageSetup=New-Button '画像設定' {
 if($grid.SelectedRows.Count -ne 1){Write-Log '見本画像を登録した行を1行選択してください。';return}
 [void]$grid.EndEdit();$row=$grid.SelectedRows[0]
 $decoded=$null;$dialog=$null;$preview=$null
 try{
  if($row.Cells['Action'].Value -notin @('画像クリック','画像ダブルクリック','画像待機','画像条件If')){throw '画像操作の行を選択してください。'}
  $json=[string]$row.Cells['Target'].Value
  $decoded=Read-ImageTarget $json;$target=$json|ConvertFrom-Json
  $dialog=New-Object Windows.Forms.Form
  $dialog.Text='画像設定';$dialog.ClientSize=New-Object Drawing.Size(560,385)
  $dialog.StartPosition='CenterParent';$dialog.FormBorderStyle='FixedDialog';$dialog.MaximizeBox=$false;$dialog.MinimizeBox=$false
  $preview=New-Object Windows.Forms.PictureBox;$preview.SetBounds(12,12,536,160);$preview.SizeMode='Zoom'
  $preview.Image=$decoded.Bitmap;$dialog.Controls.Add($preview)
  $hintLabel=New-Object Windows.Forms.Label
  $hintLabel.Text='基準は見本画像の中心です。右・下が＋、左・上が－です。'
  $hintLabel.SetBounds(12,180,536,25);$dialog.Controls.Add($hintLabel)
  $numbers=@{}
  foreach($item in @(@('OffsetX','横のずらし量（px）',210,-30000,30000,$decoded.OffsetX),@('OffsetY','縦のずらし量（px）',250,-30000,30000,$decoded.OffsetY),@('Tolerance','色の許容差（0～100）',290,0,100,$decoded.Tolerance))){
   $label=New-Object Windows.Forms.Label;$label.Text=$item[1];$label.SetBounds(12,$item[2],300,27);$dialog.Controls.Add($label)
   $number=New-Object Windows.Forms.NumericUpDown;$number.Name=$item[0];$number.Minimum=$item[3];$number.Maximum=$item[4];$number.Value=$item[5]
   $number.SetBounds(330,$item[2],218,27);$dialog.Controls.Add($number);$numbers[$item[0]]=$number
  }
  $ok=New-Object Windows.Forms.Button;$ok.Text='設定';$ok.DialogResult='OK';$ok.SetBounds(365,340,85,30)
  $cancel=New-Object Windows.Forms.Button;$cancel.Text='キャンセル';$cancel.DialogResult='Cancel';$cancel.SetBounds(460,340,88,30)
  $dialog.Controls.Add($ok);$dialog.Controls.Add($cancel);$dialog.AcceptButton=$ok;$dialog.CancelButton=$cancel
  if($dialog.ShowDialog($form) -eq 'OK'){
   foreach($name in @('OffsetX','OffsetY','Tolerance')){$target|Add-Member -NotePropertyName $name -NotePropertyValue ([int]$numbers[$name].Value) -Force}
   $row.Cells['Target'].Value=$target|ConvertTo-Json -Depth 8 -Compress
   Write-Log "画像設定: 中心から横 $($target.OffsetX)px / 縦 $($target.OffsetY)px"
  }
 }catch{[void][Windows.Forms.MessageBox]::Show($_.Exception.Message,'画像設定エラー')}
 finally{
  if($preview){$preview.Image=$null};if($dialog){$dialog.Dispose()};if($decoded){$decoded.Bitmap.Dispose()}
 }
}
$weekdaySetup=New-Button '曜日条件設定' {
 if($grid.SelectedRows.Count -ne 1){Write-Log '曜日条件を設定する行を1行選択してください。';return}
 [void]$grid.EndEdit();$row=$grid.SelectedRows[0]
 $dialog=New-Object Windows.Forms.Form
 $dialog.Text='曜日条件If設定';$dialog.ClientSize=New-Object Drawing.Size(430,150);$dialog.StartPosition='CenterParent'
 $label=New-Object Windows.Forms.Label;$label.Text='実行日の曜日（日本時間）を選んでください。';$label.SetBounds(12,12,400,25);$dialog.Controls.Add($label)
 $days=New-Object Windows.Forms.ComboBox;$days.DropDownStyle='DropDownList';$days.SetBounds(12,50,200,28)
 $days.Items.AddRange([object[]]@('日曜日','月曜日','火曜日','水曜日','木曜日','金曜日','土曜日'));$days.SelectedIndex=1;$dialog.Controls.Add($days)
 $operator=New-Object Windows.Forms.ComboBox;$operator.DropDownStyle='DropDownList';$operator.SetBounds(225,50,185,28)
 $operator.Items.AddRange([object[]]@('だったら','ではなかったら'));$operator.SelectedIndex=0;$dialog.Controls.Add($operator)
 if($row.Cells['Action'].Value -eq '曜日条件If'){
  try{$old=Read-WeekdayCondition ([string]$row.Cells['Value'].Value);$days.SelectedIndex=$old.Value;if($old.Operator -eq '!='){$operator.SelectedIndex=1}}catch{}
 }
 $ok=New-Object Windows.Forms.Button;$ok.Text='設定';$ok.SetBounds(220,105,90,30);$ok.DialogResult='OK';$dialog.Controls.Add($ok)
 $cancel=New-Object Windows.Forms.Button;$cancel.Text='キャンセル';$cancel.SetBounds(320,105,90,30);$cancel.DialogResult='Cancel';$dialog.Controls.Add($cancel);$dialog.CancelButton=$cancel;$dialog.AcceptButton=$ok
 try{
  if($dialog.ShowDialog($form) -eq 'OK'){
   $op=if($operator.SelectedIndex -eq 0){'='}else{'!='}
   $row.Cells['Action'].Value='曜日条件If';$row.Cells['Value'].Value='曜日'+$op+[string]$days.SelectedItem;$row.Cells['Target'].Value=''
  }
 }finally{$dialog.Dispose()}
}
$conditionSetup=New-Button '日付条件設定' {
 if($grid.SelectedRows.Count -ne 1){Write-Log 'Ifを設定する行を1行選択してください。';return}
 [void]$grid.EndEdit();$row=$grid.SelectedRows[0]
 $dialog=New-Object Windows.Forms.Form
 $dialog.Text='日付条件If設定';$dialog.ClientSize=New-Object Drawing.Size(430,150);$dialog.StartPosition='CenterParent'
 $label=New-Object Windows.Forms.Label;$label.Text='実行日の条件（例：日=1、日!=1、月=12）';$label.SetBounds(12,12,400,28);$dialog.Controls.Add($label)
 $input=New-Object Windows.Forms.TextBox;$input.Text='日=1';$input.SetBounds(12,48,400,28);$dialog.Controls.Add($input)
 if($row.Cells['Action'].Value -eq '日付条件If'){$input.Text=[string]$row.Cells['Value'].Value}
 $ok=New-Object Windows.Forms.Button;$ok.Text='設定';$ok.SetBounds(220,100,90,30);$dialog.Controls.Add($ok)
 $cancel=New-Object Windows.Forms.Button;$cancel.Text='キャンセル';$cancel.DialogResult='Cancel';$cancel.SetBounds(320,100,92,30);$dialog.Controls.Add($cancel);$dialog.CancelButton=$cancel
 $ok.Add_Click({
  try{$null=Read-DateCondition $input.Text}
  catch{[void][Windows.Forms.MessageBox]::Show($dialog,$_.Exception.Message,'条件エラー');return}
  $row.Cells['Action'].Value='日付条件If';$row.Cells['Value'].Value=$input.Text;$row.Cells['Target'].Value=''
  $dialog.DialogResult='OK'
 })
 try{[void]$dialog.ShowDialog($form)}finally{$dialog.Dispose()}
}
$dateSetup = New-Button '日付入力設定' {
 if($grid.SelectedRows.Count -ne 1){Write-Log '日付入力を設定する行を1行選択してください。';return}
 [void]$grid.EndEdit();$row=$grid.SelectedRows[0]
 $dialog=New-Object Windows.Forms.Form
 $dialog.Text='日付入力設定';$dialog.ClientSize=New-Object Drawing.Size(570,310)
 $dialog.StartPosition='CenterParent';$dialog.FormBorderStyle='FixedDialog';$dialog.MaximizeBox=$false;$dialog.MinimizeBox=$false
 foreach($item in @(@('基準日',15),@('固定の日付／月内の日（該当する基準日の場合）',70),@('基準日から加減算する日数',125),@('書式（選択または直接入力）',180))){
  $label=New-Object Windows.Forms.Label;$label.Text=$item[0];$label.SetBounds(12,$item[1],545,22);$dialog.Controls.Add($label)
 }
 $basisBox=New-Object Windows.Forms.ComboBox;$basisBox.DropDownStyle='DropDownList';$basisBox.SetBounds(12,38,545,26)
 $basisKeys=@('Today','Fixed','MonthStart','MonthDay','MonthEnd')
 $basisBox.Items.AddRange([object[]]@('実行日（日本時間）','固定の日付','月初（1日）','月内の指定日','月末'));$basisBox.SelectedIndex=0;$dialog.Controls.Add($basisBox)
 $fixedPicker=New-Object Windows.Forms.DateTimePicker;$fixedPicker.Format='Custom';$fixedPicker.CustomFormat='yyyy/MM/dd';$fixedPicker.Value=Get-RpaToday
 $fixedPicker.SetBounds(12,93,250,26);$dialog.Controls.Add($fixedPicker)
 $monthDayBox=New-Object Windows.Forms.NumericUpDown
 $monthDayBox.Minimum=1;$monthDayBox.Maximum=31;$monthDayBox.SetBounds(12,93,250,26);$dialog.Controls.Add($monthDayBox)
 $offsetBox=New-Object Windows.Forms.NumericUpDown;$offsetBox.Minimum=-36500;$offsetBox.Maximum=36500;$offsetBox.SetBounds(12,148,250,26);$dialog.Controls.Add($offsetBox)
 $formatBox=New-Object Windows.Forms.ComboBox;$formatBox.DropDownStyle='DropDown';$formatBox.SetBounds(12,203,545,26)
 $formatBox.Items.AddRange([object[]]@('yyyy','yy','MM','M','dd','d','yyyy/MM/dd','yyyy/M/d','yyyy-MM-dd','yyyy.MM.dd','yyyyMMdd','yyyyMM','yyyy年MM月','yyyy/MM','yyyy-MM','yyyy.MM','MM/dd','M/d','MM.dd','M.d','MMdd','yyyy年M月d日','yyyy年MM月dd日','M月d日','MM月dd日','yyyy年','M月','MM月','d日','dd日','yyyy/MM/dd(ddd)'))
 $formatBox.Text='yyyy/MM/dd';$dialog.Controls.Add($formatBox)
 if($row.Cells['Action'].Value -eq '日付入力'){
  $formatBox.Text=[string]$row.Cells['Value'].Value
  try{
   $options=[string]$row.Cells['DateOptions'].Value|ConvertFrom-Json -ErrorAction Stop
   $basisIndex=[array]::IndexOf($basisKeys,$options.Basis)
   if($basisIndex -ge 0){$basisBox.SelectedIndex=$basisIndex}
   if($options.Basis -eq 'MonthDay'){$monthDayBox.Value=[decimal]$options.MonthDay}
   if($options.Basis -eq 'Fixed'){$basisBox.SelectedIndex=1;$fixedPicker.Value=[datetime]::ParseExact([string]$options.FixedDate,'yyyy-MM-dd',[Globalization.CultureInfo]::InvariantCulture)}
   $offsetBox.Value=[decimal]$options.OffsetDays
  }catch{}
 }
 $preview=New-Object Windows.Forms.Label;$preview.SetBounds(12,240,545,30);$dialog.Controls.Add($preview)
 $getDateSettings={
  @{Basis=$basisKeys[$basisBox.SelectedIndex];FixedDate=$fixedPicker.Value.ToString('yyyy-MM-dd',[Globalization.CultureInfo]::InvariantCulture);MonthDay=[int]$monthDayBox.Value;OffsetDays=[int]$offsetBox.Value}|ConvertTo-Json -Compress
 }
 $updatePreview={
  $fixedPicker.Visible=$basisBox.SelectedIndex -eq 1
  $monthDayBox.Visible=$basisBox.SelectedIndex -eq 3
  try{
   $settings=& $getDateSettings
   $sample=Get-DateInputText ([pscustomobject]@{Value=$formatBox.Text;DateOptions=$settings})
   $preview.Text='入力例: '+$sample;$preview.ForeColor=[Drawing.Color]::DarkSlateBlue
  }catch{$preview.Text=$_.Exception.Message;$preview.ForeColor=[Drawing.Color]::Firebrick}
 }
 $basisBox.Add_SelectedIndexChanged($updatePreview);$fixedPicker.Add_ValueChanged($updatePreview)
 $monthDayBox.Add_ValueChanged($updatePreview)
 $offsetBox.Add_ValueChanged($updatePreview);$formatBox.Add_TextChanged($updatePreview)
 & $updatePreview
 $ok=New-Object Windows.Forms.Button;$ok.Text='設定';$ok.SetBounds(375,273,85,28)
 $cancel=New-Object Windows.Forms.Button;$cancel.Text='キャンセル';$cancel.DialogResult='Cancel';$cancel.SetBounds(470,273,87,28)
 $dialog.Controls.Add($ok);$dialog.Controls.Add($cancel);$dialog.AcceptButton=$ok;$dialog.CancelButton=$cancel
 $ok.Add_Click({
  try{
   $settings=& $getDateSettings
   $null=Get-DateInputText ([pscustomobject]@{Value=$formatBox.Text;DateOptions=$settings}) -ValidateTemplate
   $dialog.DialogResult='OK'
  }catch{[void][Windows.Forms.MessageBox]::Show($_.Exception.Message,'日付設定エラー')}
 })
 try{
  if($dialog.ShowDialog($form) -eq 'OK'){
   $settings=& $getDateSettings
   if($row.Cells['Action'].Value -notin @('日付入力','要素入力','ウェブ要素入力','Excelセル入力','ID入力','パスワード入力','要素クリック','ウェブ要素クリック','要素フォーカス')){$row.Cells['Target'].Value=''}
   $row.Cells['Action'].Value='日付入力';$row.Cells['Value'].Value=$formatBox.Text;$row.Cells['DateOptions'].Value=$settings
   Write-Log "行 $($row.Index+1): 日付入力を設定しました。"
  }
 }finally{$dialog.Dispose()}
}
$excelSetup = New-Button 'Excel操作設定' {
 if($grid.SelectedRows.Count -ne 1){Write-Log 'Excel操作を設定する行を1行選択してください。';return}
 [void]$grid.EndEdit();$row=$grid.SelectedRows[0]
 $isDateRow=$row.Cells['Action'].Value -eq '日付入力'
 $dialog=New-Object Windows.Forms.Form
 $dialog.Text='Excel操作設定';$dialog.ClientSize=New-Object Drawing.Size(570,340)
 $dialog.StartPosition='CenterParent';$dialog.FormBorderStyle='FixedDialog';$dialog.MaximizeBox=$false;$dialog.MinimizeBox=$false
 foreach($item in @(@('操作',15),@('値（シート選択：{年月}・{年月-1} 可／PDF：保存先）',70),@('対象シート名（空欄は選択中・前月は {年月-1}）',125),@('セル番地（前日：A{日-1}／行番号加算：G{日行+2}）',180))){
  $label=New-Object Windows.Forms.Label;$label.Text=$item[0];$label.SetBounds(12,$item[1],545,22);$dialog.Controls.Add($label)
  if($item[1] -eq 70){$valueLabel=$label}
 }
 $kind=New-Object Windows.Forms.ComboBox;$kind.DropDownStyle='DropDownList';$kind.SetBounds(12,38,545,26)
 $kind.Items.AddRange([object[]]$excelActions);$kind.SelectedIndex=0
 if($row.Cells['Action'].Value -in $excelActions){$kind.SelectedItem=$row.Cells['Action'].Value}
 if($isDateRow){$kind.SelectedItem='Excelセル入力'}
 $dialog.Controls.Add($kind)
 $valueBox=New-Object Windows.Forms.TextBox;$valueBox.SetBounds(12,93,450,26);$dialog.Controls.Add($valueBox)
 if($row.Cells['Action'].Value -in $excelActions -or $isDateRow){$valueBox.Text=[string]$row.Cells['Value'].Value}
 $browse=New-Object Windows.Forms.Button;$browse.Text='参照';$browse.SetBounds(470,92,87,28);$dialog.Controls.Add($browse)
 $monthFolder=New-Object Windows.Forms.Button
 $monthFolder.Text='年月フォルダーを追加';$monthFolder.SetBounds(12,302,210,28);$dialog.Controls.Add($monthFolder)
 $monthFolder.Add_Click({
  $baseFolder=$valueBox.Text.Trim()
  if($baseFolder -and -not $baseFolder.Contains('{年月}')){$valueBox.Text=$baseFolder.TrimEnd('\','/')+'\{年月}'}
 })
 $sheetBox=New-Object Windows.Forms.TextBox;$sheetBox.SetBounds(12,148,545,26);$dialog.Controls.Add($sheetBox)
 $cellBox=New-Object Windows.Forms.TextBox;$cellBox.Text='A1';$cellBox.SetBounds(12,203,260,26);$dialog.Controls.Add($cellBox)
 $pdfLabel=New-Object Windows.Forms.Label;$pdfLabel.Text='PDFファイル名（例：{日付}_{変数:部署名}.pdf）';$pdfLabel.SetBounds(12,233,545,22);$dialog.Controls.Add($pdfLabel)
 $pdfName=New-Object Windows.Forms.TextBox;$pdfName.Text='{日付}.pdf';$pdfName.SetBounds(12,257,545,26);$dialog.Controls.Add($pdfName)
 try{
  $target=[string]$row.Cells['Target'].Value|ConvertFrom-Json -ErrorAction Stop
  if($target.Kind -eq 'Excel'){$sheetBox.Text=[string]$target.Sheet;$cellBox.Text=[string]$target.Cell;if($target.FileName){$pdfName.Text=[string]$target.FileName}}
 }catch{}
 $browse.Add_Click({
  if($kind.SelectedItem -eq 'Excelブックを名前を付けて保存'){
   $saveDialog=New-Object Windows.Forms.SaveFileDialog
   $saveDialog.Filter='Excelブック (*.xlsx)|*.xlsx|マクロ有効ブック (*.xlsm)|*.xlsm|バイナリブック (*.xlsb)|*.xlsb|Excel 97-2003ブック (*.xls)|*.xls'
   $saveDialog.DefaultExt='xlsx';$saveDialog.AddExtension=$true;$saveDialog.OverwritePrompt=$false
   try{if($saveDialog.ShowDialog($dialog) -eq 'OK'){$valueBox.Text=$saveDialog.FileName}}finally{$saveDialog.Dispose()}
   return
  }
  if($kind.SelectedItem -eq 'ExcelシートPDF保存'){
   $folderDialog=New-Object Windows.Forms.FolderBrowserDialog
   $folderDialog.Description='日付名のPDFを保存するフォルダーを選択'
   try{if($folderDialog.ShowDialog($dialog) -eq 'OK'){$valueBox.Text=$folderDialog.SelectedPath}}finally{$folderDialog.Dispose()}
   return
  }
  $fileDialog=New-Object Windows.Forms.OpenFileDialog;$fileDialog.Filter='Excelブック|*.xlsx;*.xlsm;*.xlsb;*.xls'
  try{if($fileDialog.ShowDialog($dialog) -eq 'OK'){$valueBox.Text=$fileDialog.FileName}}finally{$fileDialog.Dispose()}
 })
 $updateExcelFields={
  $isCell=$kind.SelectedItem -in $excelCellActions
  $valueLabel.Text=switch($kind.SelectedItem){
   'Excelセル値を変数に保存' {'変数名（例：部署名 → {変数:部署名} で使用）'}
   'Excelブックを開く' {'Excelファイルの絶対パス（例：C:\作業\注文_{日付:yyyyMMdd:月-1}.xlsx）'}
   'Excelブックを名前を付けて保存' {'保存先の絶対パス（例：C:\作業\注文_{日付}.xlsx、変数も使用可）'}
   'Excelシートをアクティブ化' {'シート名（{年月}・{年月-1}・{変数:名前}も使用可）'}
   'Excelブックをアクティブ化' {'RPAで開いているブックを前面に表示します（値は不要）'}
   default {'値（シート選択：{年月}・{年月-1} 可／PDF：保存先）'}
  }
  $sheetBox.Enabled=$isCell -or $kind.SelectedItem -in @('Excelシート印刷','ExcelシートPDF保存')
  $cellBox.Enabled=$isCell
  $browse.Enabled=$kind.SelectedItem -in @('Excelブックを開く','ExcelシートPDF保存','Excelブックを名前を付けて保存')
  $isPdf=$kind.SelectedItem -eq 'ExcelシートPDF保存'
  $monthFolder.Visible=$isPdf
  $pdfLabel.Visible=$isPdf;$pdfName.Visible=$isPdf
  $valueBox.Enabled=$kind.SelectedItem -in @('Excelブックを開く','Excelシート選択','Excelシートをアクティブ化','Excelセル入力','ExcelシートPDF保存','Excelセル値を変数に保存','Excelブックを名前を付けて保存')
 }
 $kind.Add_SelectedIndexChanged($updateExcelFields)
 & $updateExcelFields
 $ok=New-Object Windows.Forms.Button;$ok.Text='設定';$ok.SetBounds(375,302,85,28)
 $cancel=New-Object Windows.Forms.Button;$cancel.Text='キャンセル';$cancel.DialogResult='Cancel';$cancel.SetBounds(470,302,87,28)
 $dialog.Controls.Add($ok);$dialog.Controls.Add($cancel);$dialog.AcceptButton=$ok;$dialog.CancelButton=$cancel
 $ok.Add_Click({
  if($kind.SelectedItem -eq 'Excelブックを名前を付けて保存'){
   try{$null=Resolve-ExcelSaveAsPath $valueBox.Text (Get-RpaToday) -ValidateTemplate}
   catch{[void][Windows.Forms.MessageBox]::Show($dialog,$_.Exception.Message,'入力エラー');return}
  }
  if($kind.SelectedItem -in $excelCellActions){
   try{$null=Resolve-ExcelCellAddress $cellBox.Text ([datetime]::Today)}
   catch{[void][Windows.Forms.MessageBox]::Show($dialog,$_.Exception.Message,'入力エラー');return}
  }
  if($kind.SelectedItem -eq 'Excelセル値を変数に保存'){
   try{Assert-RpaVariableName $valueBox.Text.Trim()}
   catch{[void][Windows.Forms.MessageBox]::Show($dialog,$_.Exception.Message,'入力エラー');return}
  }
  if($kind.SelectedItem -in @('Excelブックを開く','Excelシート選択','Excelシートをアクティブ化','ExcelシートPDF保存') -and [string]::IsNullOrWhiteSpace($valueBox.Text)){
   [void][Windows.Forms.MessageBox]::Show('値を入力してください。','入力エラー');return
  }
  if($kind.SelectedItem -eq 'ExcelシートPDF保存'){
   try{$null=Resolve-ExcelPdfName ([pscustomobject]@{FileName=$pdfName.Text}) (Get-RpaToday) -ValidateTemplate}
   catch{[void][Windows.Forms.MessageBox]::Show($dialog,$_.Exception.Message,'入力エラー');return}
  }
  $dialog.DialogResult='OK'
 })
 try{
  if($dialog.ShowDialog($form) -eq 'OK'){
   $row.Cells['Action'].Value=if($isDateRow -and $kind.SelectedItem -eq 'Excelセル入力'){'日付入力'}else{[string]$kind.SelectedItem}
   $row.Cells['Value'].Value=if($valueBox.Enabled){$valueBox.Text}else{''}
   $row.Cells['Target'].Value=if($sheetBox.Enabled){@{Kind='Excel';Sheet=$sheetBox.Text;Cell=$cellBox.Text;FileName=if($kind.SelectedItem -eq 'ExcelシートPDF保存'){$pdfName.Text}else{''}}|ConvertTo-Json -Compress}else{''}
   Write-Log "行 $($row.Index+1): Excel操作を設定しました。"
  }
 }finally{$dialog.Dispose()}
}
function Show-RpaOperationDialog([string]$title,$fields,[scriptblock]$validate) {
 $dialog=New-Object Windows.Forms.Form
 $dialog.Text=$title;$dialog.Width=690;$dialog.StartPosition='CenterParent'
 $dialog.FormBorderStyle='FixedDialog';$dialog.MaximizeBox=$false;$dialog.MinimizeBox=$false
 $controls=@{};$y=12
 foreach($field in $fields){
  $label=New-Object Windows.Forms.Label;$label.Text=$field.Label;$label.SetBounds(12,$y,645,23);$dialog.Controls.Add($label);$y+=24
  if($field.Choices){
   $control=New-Object Windows.Forms.ComboBox;$control.DropDownStyle='DropDownList'
   $control.Items.AddRange([object[]]$field.Choices);$control.SelectedItem=[string]$field.Value
   if($control.SelectedIndex -lt 0){$control.SelectedIndex=0}
  }else{$control=New-Object Windows.Forms.TextBox;$control.Text=[string]$field.Value}
  $height=26
  if($field.Multiline){$height=80;$control.Multiline=$true;$control.ScrollBars='Vertical'}
  $control.Name=$field.Name
  $control.SetBounds(12,$y,645,$height);$dialog.Controls.Add($control);$controls[$field.Name]=$control;$y+=$height+9
 }
 $ok=New-Object Windows.Forms.Button;$ok.Text='設定';$ok.SetBounds(470,$y,85,30)
 $cancel=New-Object Windows.Forms.Button;$cancel.Text='キャンセル';$cancel.SetBounds(565,$y,92,30);$cancel.DialogResult='Cancel'
 $dialog.Controls.Add($ok);$dialog.Controls.Add($cancel);$dialog.AcceptButton=$ok;$dialog.CancelButton=$cancel
 $dialog.ClientSize=New-Object Drawing.Size(674,($y+43))
 $ok.Add_Click({
  $values=@{};foreach($key in $controls.Keys){$values[$key]=$controls[$key].Text}
  try{& $validate $values;$dialog.Tag=$values;$dialog.DialogResult='OK'}
  catch{[void][Windows.Forms.MessageBox]::Show($dialog,$_.Exception.Message,'設定エラー')}
 })
 try{if($dialog.ShowDialog($form) -eq 'OK'){return $dialog.Tag}}finally{$dialog.Dispose()}
}
$loopSetup=New-Button '繰り返し設定' {
 if($grid.SelectedRows.Count -ne 1){Write-Log '繰り返し開始を設定する行を1行選択してください。';return}
 [void]$grid.EndEdit();$row=$grid.SelectedRows[0]
 $old=[pscustomobject]@{VariableName='回数'}
 try{if($row.Cells['Action'].Value -eq '繰り返し開始'){$old=Read-LoopSettings ([pscustomobject]@{Target=$row.Cells['Target'].Value})}}catch{}
 $fields=@(
  [pscustomobject]@{Name='Count';Label='繰り返し回数（0～1000000、{変数:回数指定}も使用可）';Value=if($row.Cells['Action'].Value -eq '繰り返し開始'){$row.Cells['Value'].Value}else{'10'}},
  [pscustomobject]@{Name='VariableName';Label='現在の回数を入れる変数名（1から開始、共通表記は {繰り返し回数}）';Value=$old.VariableName}
 )
 $values=Show-RpaOperationDialog '繰り返し設定' $fields {
  param($v)
  Assert-RpaVariableName $v.VariableName
  if([string]::IsNullOrWhiteSpace($v.Count)){throw '回数を入力してください。'}
  if($v.Count -notmatch '\{'){$null=Get-RpaLoopCount ([pscustomobject]@{Value=$v.Count}) (Get-RpaToday)}
 }
 if($values){
  $row.Cells['Action'].Value='繰り返し開始';$row.Cells['Value'].Value=$values.Count
  $row.Cells['Target'].Value=@{Kind='Loop';VariableName=$values.VariableName}|ConvertTo-Json -Compress
  Write-Log '繰り返す処理の後へ「繰り返し終了」を追加してください。現在の回数は1から始まります。'
 }
}
$calculationSetup=New-Button '変数計算設定' {
 if($grid.SelectedRows.Count -ne 1){Write-Log '計算を設定する行を1行選択してください。';return}
 [void]$grid.EndEdit();$row=$grid.SelectedRows[0]
 $old=[pscustomobject]@{VariableName='a';Left='{変数:a}';Operator='+'}
 try{if($row.Cells['Action'].Value -eq '変数計算'){$old=Read-VariableCalculation $row.Cells['Target'].Value}}catch{}
 $fields=@(
  [pscustomobject]@{Name='VariableName';Label='計算結果を保存する変数名';Value=$old.VariableName},
  [pscustomobject]@{Name='Left';Label='左側の値（例：{変数:a} または 0）';Value=$old.Left},
  [pscustomobject]@{Name='Operator';Label='計算方法（+ 加算、- 減算、* 乗算、/ 除算、% 余り）';Choices=@('+','-','*','/','%');Value=$old.Operator},
  [pscustomobject]@{Name='Value';Label='右側の値（例：{繰り返し回数}、{変数:回数}、1）';Value=if($row.Cells['Action'].Value -eq '変数計算'){$row.Cells['Value'].Value}else{'{繰り返し回数}'}}
 )
 $values=Show-RpaOperationDialog '変数計算設定' $fields {
  param($v)
  $v.Kind='VariableCalculation';$null=Read-VariableCalculation ($v|ConvertTo-Json -Compress)
  if([string]::IsNullOrWhiteSpace($v.Value)){throw '右側の値を入力してください。'}
 }
 if($values){
  $row.Cells['Action'].Value='変数計算';$row.Cells['Value'].Value=$values.Value
  $row.Cells['Target'].Value=@{Kind='VariableCalculation';VariableName=$values.VariableName;Left=$values.Left;Operator=$values.Operator}|ConvertTo-Json -Compress
 }
}
$browserPrintSetup=New-Button 'ブラウザ印刷設定' {
 if($grid.SelectedRows.Count -ne 1){Write-Log '印刷を設定する行を1行選択してください。';return}
 [void]$grid.EndEdit();$row=$grid.SelectedRows[0]
 $printers=@([Drawing.Printing.PrinterSettings]::InstalledPrinters|ForEach-Object{[string]$_})
 $defaultPrinter=New-Object Drawing.Printing.PrinterSettings
 $old=[pscustomobject]@{PrinterName=$defaultPrinter.PrinterName;Orientation='Portrait';PageUrl=''}
 try{if($row.Cells['Action'].Value -eq 'ブラウザ印刷'){$old=Read-BrowserPrintSettings $row.Cells['Target'].Value}}catch{}
 if($old.PrinterName -and $old.PrinterName -notin $printers){$printers+=([string]$old.PrinterName)}
 $fields=@(
  [pscustomobject]@{Name='PageUrl';Label='専用Edgeの対象タブURL（空欄はRPAで最後に操作したタブ）';Value=$old.PageUrl},
  [pscustomobject]@{Name='PrinterName';Label='使用するプリンタ（用紙サイズはプリンタの既定設定）';Choices=$printers;Value=$old.PrinterName},
  [pscustomobject]@{Name='Orientation';Label='用紙の向き';Choices=@('縦','横');Value=if($old.Orientation -eq 'Landscape'){'横'}else{'縦'}}
 )
 $values=Show-RpaOperationDialog 'ブラウザ印刷設定' $fields {
  param($v)
  $v.Kind='BrowserPrint';$v.Orientation=if($v.Orientation -eq '横'){'Landscape'}else{'Portrait'}
  $null=Read-BrowserPrintSettings ($v|ConvertTo-Json -Compress)
 }
 if($values){
  $row.Cells['Action'].Value='ブラウザ印刷';$row.Cells['Value'].Value=''
  $row.Cells['Target'].Value=$values|ConvertTo-Json -Compress
 }
}
$variableSetup=New-Button '変数設定' {
 if($grid.SelectedRows.Count -ne 1){Write-Log '変数を設定する行を1行選択してください。';return}
 [void]$grid.EndEdit();$row=$grid.SelectedRows[0]
 $old=[pscustomobject]@{VariableName='値';Source='Literal'}
 try{if($row.Cells['Action'].Value -eq '変数設定'){$old=Read-VariableTarget $row.Cells['Target'].Value}}catch{}
 $fields=@(
  [pscustomobject]@{Name='VariableName';Label='変数名（例：数量 → {変数:数量} で使用）';Value=$old.VariableName},
  [pscustomobject]@{Name='Source';Label='値の取得元';Choices=@('直接入力','クリップボード');Value=if($old.Source -eq 'Clipboard'){'クリップボード'}else{'直接入力'}},
  [pscustomobject]@{Name='Value';Label='直接入力の値（空欄・{日付}・{変数:別の名前}も使用可。クリップボード選択時は使用しません）';Value=if($row.Cells['Action'].Value -eq '変数設定'){$row.Cells['Value'].Value}else{''};Multiline=$true}
 )
 $values=Show-RpaOperationDialog '変数設定' $fields {
  param($v)
  $v.Kind='Variable';$v.Source=if($v.Source -eq 'クリップボード'){'Clipboard'}else{'Literal'}
  $null=Read-VariableTarget ($v|ConvertTo-Json -Compress)
 }
 if($values){
  $row.Cells['Action'].Value='変数設定';$row.Cells['Value'].Value=$values.Value
  $row.Cells['Target'].Value=@{Kind='Variable';VariableName=$values.VariableName;Source=$values.Source}|ConvertTo-Json -Compress
 }
}
$variableConditionSetup=New-Button '変数条件If設定' {
 if($grid.SelectedRows.Count -ne 1){Write-Log '変数条件を設定する行を1行選択してください。';return}
 [void]$grid.EndEdit();$row=$grid.SelectedRows[0]
 $old=[pscustomobject]@{VariableName='値';ComparisonType='String';Operator='='}
 try{if($row.Cells['Action'].Value -eq '変数条件If'){$old=Read-VariableCondition $row.Cells['Target'].Value}}catch{}
 $operators=@('= 等しい','!= 等しくない','>= 以上','<= 以下','> より大きい','< 未満')
 $operatorLabel=@($operators|Where-Object{($_ -split ' ')[0] -eq $old.Operator})[0]
 $fields=@(
  [pscustomobject]@{Name='VariableName';Label='比較する変数名（先に値を設定してください）';Value=$old.VariableName},
  [pscustomobject]@{Name='ComparisonType';Label='比較方法（文字列は大文字・小文字を区別、数値は整数・小数）';Choices=@('文字列','数値');Value=if($old.ComparisonType -eq 'Number'){'数値'}else{'文字列'}},
  [pscustomobject]@{Name='Operator';Label='条件（以上・以下・より大きい・未満は数値比較）';Choices=$operators;Value=$operatorLabel},
  [pscustomobject]@{Name='Value';Label='比較する値（例：100、完了、{変数:基準値}）';Value=if($row.Cells['Action'].Value -eq '変数条件If'){$row.Cells['Value'].Value}else{''}}
 )
 $values=Show-RpaOperationDialog '変数条件If設定' $fields {
  param($v)
  $v.Kind='VariableCondition';$v.ComparisonType=if($v.ComparisonType -eq '数値'){'Number'}else{'String'}
  $v.Operator=($v.Operator -split ' ')[0]
  $null=Read-VariableCondition ($v|ConvertTo-Json -Compress)
 }
 if($values){
  $row.Cells['Action'].Value='変数条件If';$row.Cells['Value'].Value=$values.Value
  $row.Cells['Target'].Value=@{Kind='VariableCondition';VariableName=$values.VariableName;ComparisonType=$values.ComparisonType;Operator=$values.Operator}|ConvertTo-Json -Compress
  Write-Log '条件に合う処理の後へEndIfを追加してください。条件に合わない場合はElseを使えます。'
 }
}
$imageCondition=New-Button '画像条件If設定' {
 if($grid.SelectedRows.Count -ne 1){Write-Log '画像条件を設定する行を1行選択してください。';return}
 $row=$grid.SelectedRows[0]
 try{
  $image=Read-ImageTarget ([string]$row.Cells['Target'].Value);$image.Bitmap.Dispose()
  $row.Cells['Action'].Value='画像条件If'
  Write-Log '見本画像があればIf内を実行します。処理の後にEndIfを追加してください。'
 }catch{Write-Log '先に「画像取得」で犬ボタンなどの見本画像を取得してください。'}
}
$receiveSetup=New-Button 'Outlook受信設定' {
 if($grid.SelectedRows.Count -ne 1){Write-Log '設定する行を1行選択してください。';return}
 $row=$grid.SelectedRows[0]
 $fields=@([pscustomobject]@{Name='Group';Label='Outlookで作成した受信専用グループ名（送信を無効に設定してください）';Value=if($row.Cells['Action'].Value -eq 'Outlook受信'){$row.Cells['Value'].Value}else{'受信専用'}})
 $values=Show-RpaOperationDialog 'Outlook受信設定（同期開始後の待機は待機行で設定）' $fields {param($v) if([string]::IsNullOrWhiteSpace($v.Group)){throw 'グループ名を入力してください。'}}
 if($values){$row.Cells['Action'].Value='Outlook受信';$row.Cells['Value'].Value=$values.Group;$row.Cells['Target'].Value=''}
}
$mailQuerySetup=New-Button 'メール検索設定' {
 if($grid.SelectedRows.Count -ne 1){Write-Log '設定する行を1行選択してください。';return}
 [void]$grid.EndEdit();$row=$grid.SelectedRows[0]
 $old=[pscustomobject]@{Subject='注文';Match='Contains';Folder='Inbox';DateField='SentOn';OffsetDays='0';VariableName='メール本文';Subfolder=''}
 try{if($row.Cells['Action'].Value -in @('メール本文コピー','メール本文条件If')){$old=Read-MailQuery $row.Cells['Target'].Value}}catch{}
 $fields=@(
  [pscustomobject]@{Name='Action';Label='操作';Choices=@('メール本文コピー','メール本文条件If');Value=[string]$row.Cells['Action'].Value},
  [pscustomobject]@{Name='Subject';Label='件名（{日付}・{変数:名前}も使用可）';Value=$old.Subject},
  [pscustomobject]@{Name='Match';Label='件名の照合 Contains＝部分一致／Exact＝完全一致';Choices=@('Contains','Exact');Value=$old.Match},
  [pscustomobject]@{Name='Folder';Label='検索フォルダ Inbox＝受信トレイ／SentItems＝送信済み（既定アカウント）';Choices=@('Inbox','SentItems');Value=$old.Folder},
  [pscustomobject]@{Name='Subfolder';Label='サブフォルダ（任意、階層は \ で区切る）';Value=$old.Subfolder},
  [pscustomobject]@{Name='DateField';Label='日付条件 SentOn＝送信日／ReceivedTime＝受信日（日本時間）';Choices=@('SentOn','ReceivedTime');Value=$old.DateField},
  [pscustomobject]@{Name='OffsetDays';Label='実行日からの日数 0＝本日、-1＝昨日、1＝明日';Value=$old.OffsetDays},
  [pscustomobject]@{Name='VariableName';Label='本文コピー時の保存変数名（任意、例：メール本文）';Value=$old.VariableName},
  [pscustomobject]@{Name='Needle';Label='本文条件Ifで探す文字（コピー操作では使用しません）';Value=if($row.Cells['Action'].Value -eq 'メール本文条件If'){$row.Cells['Value'].Value}else{''}}
 )
 $values=Show-RpaOperationDialog 'メール検索設定（複数一致は指定日付の最新1通）' $fields {
  param($v)
  $v.Kind='MailQuery';$null=Read-MailQuery ($v|ConvertTo-Json -Compress)
  if($v.Action -eq 'メール本文条件If' -and [string]::IsNullOrEmpty($v.Needle)){throw '本文で探す文字を入力してください。'}
 }
 if($values){
  $row.Cells['Action'].Value=$values.Action;$row.Cells['Value'].Value=$values.Needle
  $row.Cells['Target'].Value=$values|ConvertTo-Json -Compress
 }
}
$fileSetup=New-Button 'ファイル・フォルダ設定' {
 if($grid.SelectedRows.Count -ne 1){Write-Log '設定する行を1行選択してください。';return}
 [void]$grid.EndEdit();$row=$grid.SelectedRows[0];$old=$null
 try{$old=Read-FileTarget $row.Cells['Target'].Value}catch{}
 $fields=@(
  [pscustomobject]@{Name='Action';Label='操作（削除は完全削除、コピー・移動先の既存項目はエラー）';Choices=$fileActions;Value=[string]$row.Cells['Action'].Value},
  [pscustomobject]@{Name='Path';Label='対象の絶対パス（例：\\SERVER\共有フォルダ\新規フォルダ または \\SERVER\共有フォルダ\hello.txt）';Value=if($row.Cells['Action'].Value -in $fileActions){$row.Cells['Value'].Value}else{''}},
  [pscustomobject]@{Name='Destination';Label='コピー・移動先の絶対パス（フォルダ名・ファイル名まで指定）';Value=$old.Destination},
  [pscustomobject]@{Name='NewName';Label='名前変更後の名前（拡張子を含む。例：注文_{日付:yyyyMMdd:月-1}.xlsx）';Value=$old.NewName},
  [pscustomobject]@{Name='Content';Label='ファイル作成時の本文 UTF-8（{日付}・{変数:名前}も使用可）';Value=$old.Content;Multiline=$true}
 )
 $values=Show-RpaOperationDialog 'ファイル・フォルダ設定' $fields {
  param($v)
  $null=Resolve-RpaFilePath $v.Path -ValidateTemplate -AllowRoot:($v.Action -eq 'フォルダを開く')
  if($v.Action -in @('フォルダコピー','ファイルコピー','フォルダ移動','ファイル移動')){$null=Resolve-RpaFilePath $v.Destination -ValidateTemplate}
  if($v.Action -in @('フォルダ名変更','ファイル名変更')){$null=Resolve-RpaNewName $v.NewName -ValidateTemplate}
 }
 if($values){
  $row.Cells['Action'].Value=$values.Action;$row.Cells['Value'].Value=$values.Path
  $row.Cells['Target'].Value=@{Kind='FileSystem';Destination=$values.Destination;NewName=$values.NewName;Content=$values.Content}|ConvertTo-Json -Compress
 }
}
$mailSetup=New-Button 'メール作成設定' {
 if($grid.SelectedRows.Count -ne 1){Write-Log 'メール作成を設定する行を1行選択してください。';return}
 [void]$grid.EndEdit();$row=$grid.SelectedRows[0]
 $dialog=New-Object Windows.Forms.Form
 $dialog.Text='メール作成設定（Outlook）';$dialog.ClientSize=New-Object Drawing.Size(640,545)
 $dialog.StartPosition='CenterParent';$dialog.FormBorderStyle='FixedDialog';$dialog.MaximizeBox=$false
 $fields=@{}
 foreach($spec in @(@('To','宛先（任意・複数はセミコロン区切り）',12,26),@('Subject','件名（例：{変数:部署名}の日報 {日付}）',67,26),@('Body','本文（自由入力・{変数:部署名} なども使用可）',122,145),@('Attachments','添付パス（1行に1ファイル、{年月}・{日付} 可）',296,86))){
  $label=New-Object Windows.Forms.Label;$label.Text=$spec[1];$label.SetBounds(12,$spec[2],610,22);$dialog.Controls.Add($label)
  $box=New-Object Windows.Forms.TextBox;$box.Multiline=$spec[3] -gt 26
  if($box.Multiline){$box.ScrollBars='Vertical';$box.AcceptsReturn=$true}
  $box.SetBounds(12,($spec[2]+23),610,$spec[3]);$dialog.Controls.Add($box);$fields[$spec[0]]=$box
 }
 $activateMail=New-Object Windows.Forms.CheckBox
 $activateMail.Text='作成後にメールを表示してアクティブにする'
 $activateMail.Checked=$true;$activateMail.SetBounds(155,425,465,30);$dialog.Controls.Add($activateMail)
 $deliveryLabel=New-Object Windows.Forms.Label
 $deliveryLabel.Text='実行時の処理';$deliveryLabel.SetBounds(12,465,135,25);$dialog.Controls.Add($deliveryLabel)
 $deliveryBox=New-Object Windows.Forms.ComboBox
 $deliveryBox.Name='DeliveryMode';$deliveryBox.DropDownStyle='DropDownList';$deliveryBox.SetBounds(155,461,465,28)
 $deliveryBox.Items.AddRange([object[]]@('下書き保存','送信（実行時に宛先へ送信）'));$deliveryBox.SelectedIndex=0;$dialog.Controls.Add($deliveryBox)
 $deliveryBox.Add_SelectedIndexChanged({$activateMail.Enabled=$deliveryBox.SelectedIndex -eq 0})
 $fields.Body.Text='{noncoverpage}'
 if($row.Cells['Action'].Value -eq 'メール作成'){
  $fields.Body.Text=[string]$row.Cells['Value'].Value
  try{
   $old=Read-MailTarget ([string]$row.Cells['Target'].Value)
   $fields.To.Text=[string]$old.To;$fields.Subject.Text=[string]$old.Subject
   $fields.Attachments.Lines=[string[]]@($old.Attachments)
   $activateMail.Checked=Get-MailActivation $old
   if((Get-MailDeliveryMode $old) -eq 'Send'){$deliveryBox.SelectedIndex=1}
  }catch{}
 }
 $browse=New-Object Windows.Forms.Button;$browse.Text='添付を選択';$browse.SetBounds(12,425,125,30)
 $browse.Add_Click({
  $picker=New-Object Windows.Forms.OpenFileDialog;$picker.Multiselect=$true
  try{if($picker.ShowDialog($dialog) -eq 'OK'){
   $fields.Attachments.Lines=[string[]]@(@($fields.Attachments.Lines|Where-Object{$_})+@($picker.FileNames))
  }}finally{$picker.Dispose()}
 })
 $ok=New-Object Windows.Forms.Button;$ok.Text='設定';$ok.SetBounds(440,502,85,30)
 $cancel=New-Object Windows.Forms.Button;$cancel.Text='キャンセル';$cancel.SetBounds(535,502,87,30);$cancel.DialogResult='Cancel'
 $dialog.Controls.Add($browse);$dialog.Controls.Add($ok);$dialog.Controls.Add($cancel);$dialog.CancelButton=$cancel
 $ok.Add_Click({
  $json=@{Kind='Mail';To=$fields.To.Text;Subject=$fields.Subject.Text;DeliveryMode=if($deliveryBox.SelectedIndex -eq 1){'Send'}else{'Draft'};ActivateAfterCreate=$activateMail.Checked;Attachments=@($fields.Attachments.Lines|ForEach-Object{$_.Trim()}|Where-Object{$_})}|ConvertTo-Json -Compress
  try{$null=Read-MailTarget $json}catch{[void][Windows.Forms.MessageBox]::Show($dialog,$_.Exception.Message,'入力エラー');return}
  $row.Cells['Action'].Value='メール作成';$row.Cells['Value'].Value=$fields.Body.Text;$row.Cells['Target'].Value=$json
  $dialog.DialogResult='OK'
 })
 try{[void]$dialog.ShowDialog($form)}finally{$dialog.Dispose()}
}
$configureInput = New-Button '入力情報設定' {
 if($grid.SelectedRows.Count -ne 1){Write-Log 'ID入力またはパスワード入力の行を1行選択してください。'; return}
 [void]$grid.EndEdit()
 $row=$grid.SelectedRows[0]
 if($row.Cells['Action'].Value -notin @('ID入力','パスワード入力')){Write-Log '操作を「ID入力」または「パスワード入力」に変更してください。'; return}
 $dialog=New-Object Windows.Forms.Form
 $dialog.Text=[string]$row.Cells['Action'].Value + 'の設定'
 $dialog.ClientSize=New-Object Drawing.Size(460,155)
 $dialog.StartPosition='CenterParent'; $dialog.FormBorderStyle='FixedDialog'; $dialog.MaximizeBox=$false; $dialog.MinimizeBox=$false
 $label=New-Object Windows.Forms.Label
 $label.Text='入力内容を登録します（既存の内容は表示しません）。'
 $label.SetBounds(12,12,435,25); $dialog.Controls.Add($label)
 $secretBox=New-Object Windows.Forms.TextBox
 $secretBox.UseSystemPasswordChar=$true; $secretBox.SetBounds(12,43,435,26)
 $dialog.Controls.Add($secretBox)
 $note=New-Object Windows.Forms.Label
 $note.Text='同じPC・Windowsユーザー用に暗号化して保存します。'
 $note.SetBounds(12,78,435,25); $dialog.Controls.Add($note)
 $ok=New-Object Windows.Forms.Button; $ok.Text='登録'; $ok.DialogResult='OK'; $ok.SetBounds(265,114,85,28)
 $cancel=New-Object Windows.Forms.Button; $cancel.Text='キャンセル'; $cancel.DialogResult='Cancel'; $cancel.SetBounds(360,114,85,28)
 $dialog.Controls.Add($ok); $dialog.Controls.Add($cancel); $dialog.AcceptButton=$ok; $dialog.CancelButton=$cancel
 try {
  if($dialog.ShowDialog($form) -eq 'OK') {
   if($secretBox.Text.Length -eq 0){throw '入力内容が空です。登録し直してください。'}
   $row.Cells['ProtectedValue'].Value=Protect-InputValue $secretBox.Text
   $row.Cells['Value'].Value='[暗号化済み]'
   Write-Log "行 $($row.Index+1): 入力情報を暗号化して登録しました。"
  }
 } catch { [void][Windows.Forms.MessageBox]::Show('入力情報を登録できませんでした。空欄でないこと、Windowsの暗号化機能が利用できることを確認してください。','登録エラー') }
 finally { $secretBox.Clear(); $dialog.Dispose() }
}
$remove = New-Button '削除' {
 foreach ($i in @($grid.SelectedRows | ForEach-Object { $_.Index } | Sort-Object -Descending)) { $grid.Rows.RemoveAt($i) }
}
function Move-Step([int]$offset) {
 if ($grid.SelectedRows.Count -eq 0) { Write-Log '並べ替える行を選択してください。'; return }
 $selected=@($grid.SelectedRows | ForEach-Object {$_.Index} | Sort-Object -Descending:($offset -gt 0))
 $edge=$selected[0]+$offset
 if($edge -lt 0 -or $edge -ge $grid.Rows.Count){return}
 [void]$grid.EndEdit()
 foreach($i in $selected){
  $j=$i+$offset
  $first=$grid.Rows[$i];$second=$grid.Rows[$j]
  $firstValues=@(foreach($cell in $first.Cells){$cell.Value})
  $secondValues=@(foreach($cell in $second.Cells){$cell.Value})
  for($k=0;$k -lt $grid.Columns.Count;$k++){
   $first.Cells[$k].Value=$secondValues[$k];$second.Cells[$k].Value=$firstValues[$k]
  }
  $style=$first.DefaultCellStyle
  $first.DefaultCellStyle=$second.DefaultCellStyle;$second.DefaultCellStyle=$style
 }
 $grid.CurrentCell=$grid.Rows[($selected[0]+$offset)].Cells['Action']
 $grid.ClearSelection()
 foreach($i in $selected){$grid.Rows[($i+$offset)].Selected=$true}
}
$up = New-Button '↑' { Move-Step -1 }
$down = New-Button '↓' { Move-Step 1 }
$capture = New-Button '座標取得(3秒後)' {
 if ($grid.SelectedRows.Count -ne 1) { Write-Log '座標を設定する行を1行選択してください。'; return }
 $script:cancel = $false
 $toolbar.Enabled = $false
 try {
  Write-Log '3秒以内に対象へマウスを移動してください。'; Wait-Rpa 3000
  $p = [Windows.Forms.Cursor]::Position
  if ($grid.SelectedRows.Count) { $r=$grid.SelectedRows[0]; $r.Cells['X'].Value=[string]$p.X; $r.Cells['Y'].Value=[string]$p.Y }
  Write-Log "座標: X=$($p.X), Y=$($p.Y)"
 } catch { Write-Log $_.Exception.Message } finally { $toolbar.Enabled = $true }
}
$pickElement = New-Button '要素取得(3秒後)' {
 if ($grid.SelectedRows.Count -ne 1) { Write-Log '対象を設定する行を1行選択してください。'; return }
 [void]$grid.EndEdit()
 $row = $grid.SelectedRows[0]
 $script:cancel=$false; $toolbar.Enabled=$false; $grid.Enabled=$false
 try {
  Write-Log '3秒以内に対象のボタンや入力欄へマウスを合わせてください。'
  Wait-Rpa 3000
  $p=[Windows.Forms.Cursor]::Position
  $element=[Windows.Automation.AutomationElement]::FromPoint([Windows.Point]::new($p.X,$p.Y))
  $target=Get-ElementTarget $element
  if ($element.Current.ProcessId -eq $PID) { throw 'RPA Studio自身は指定できません。対象アプリへマウスを移動してください。' }
  $row.Cells['Target'].Value=($target | ConvertTo-Json -Compress)
  $pattern=$null
  if ($row.Cells['Action'].Value -notin @('要素クリック','要素入力','要素フォーカス','ID入力','パスワード入力','日付入力')) {
   if ($element.TryGetCurrentPattern([Windows.Automation.ValuePattern]::Pattern,[ref]$pattern)) { $row.Cells['Action'].Value='要素入力'; $row.Cells['Value'].Value='' }
   elseif ($element.TryGetCurrentPattern([Windows.Automation.InvokePattern]::Pattern,[ref]$pattern)) { $row.Cells['Action'].Value='要素クリック'; $row.Cells['Value'].Value='' }
   else { $row.Cells['Action'].Value='要素フォーカス' }
  }
  Write-Log "対象取得: $($target.Name) / $($target.Type) / $($target.Window)"
 } catch { Write-Log "取得失敗: $($_.Exception.Message)" }
 finally { $toolbar.Enabled=$true; $grid.Enabled=$true }
}
$webBrowser = New-Button 'Webブラウザ起動' {
 $script:cancel=$false
 $toolbar.Enabled=$false
 try{
  $url='about:blank'
  if($grid.SelectedRows.Count -eq 1 -and $grid.SelectedRows[0].Cells['Action'].Value -in @('URLを開く','Web用URLを開く')){
   $url=[string]$grid.SelectedRows[0].Cells['Value'].Value
  }
  Start-RpaWebBrowser $url
  Write-Log '専用Edgeを起動しました。対象サイトを開いて「ウェブ要素取得」を押してください。'
 }catch{Write-Log "Webブラウザ起動失敗: $($_.Exception.Message)"}
 finally{$toolbar.Enabled=$true}
}
$webPick = New-Button 'ウェブ要素取得' {
 if($grid.SelectedRows.Count -ne 1){Write-Log '対象を登録する行を1行選択してください。';return}
 [void]$grid.EndEdit();$row=$grid.SelectedRows[0]
 $script:cancel=$false
 try{
  $page=Select-WebPage
  if(-not $page){return}
  $script:running=$true;$grid.Enabled=$false
  foreach($button in $toolbar.Controls){$button.Enabled=$false};$stop.Enabled=$true
  Write-Log '専用Edgeの対象要素をクリックしてください（60秒以内）。Escまたは実行停止で中止できます。'
  $target=Capture-WebTarget $page
  $row.Cells['Target'].Value=$target|ConvertTo-Json -Depth 8 -Compress
  if($row.Cells['Action'].Value -notin @('ID入力','パスワード入力','ウェブ要素入力','日付入力')){$row.Cells['Action'].Value='ウェブ要素クリック';$row.Cells['Value'].Value=''}
  Write-Log "Web要素取得: tag=$($target.Tag) / id=$($target.Id) / class=$($target.Classes -join ' ') / selector=$($target.Selector)"
  Write-Log 'WebシナリオのURL操作には「Web用URLを開く」を使用してください。'
 }catch{Write-Log "Web要素取得停止: $($_.Exception.Message)"}
 finally{
  $script:running=$false;$grid.Enabled=$true
  foreach($button in $toolbar.Controls){$button.Enabled=$true};$stop.Enabled=$false
 }
}
$webClick = New-Button 'ウェブ要素クリック' {
 if($grid.SelectedRows.Count -ne 1){Write-Log 'Web要素を取得済みの行を1行選択してください。';return}
 [void]$grid.EndEdit();$row=$grid.SelectedRows[0]
 try{
  $target=[string]$row.Cells['Target'].Value|ConvertFrom-Json -ErrorAction Stop
  if($target.Kind -ne 'Web' -or -not $target.Selector){throw '「ウェブ要素取得」で対象を取得してください。'}
  $row.Cells['Action'].Value='ウェブ要素クリック';$row.Cells['Value'].Value=''
  Write-Log '選択行を「ウェブ要素クリック」に設定しました。「選択行を実行」でクリックできます。'
 }catch{Write-Log $_.Exception.Message}
}
function Invoke-Scenario([switch]$SelectedOnly) {
 try {
  if ($SelectedOnly -and $grid.SelectedRows.Count -eq 0) { throw '実行する行を選択してください。' }
  $steps = @(Get-Steps -SelectedOnly:$SelectedOnly); Check-Steps $steps -DecryptSecrets
  $useWebBrowser=@($steps | Where-Object {
   $_.Action -in @('Web用URLを開く','ウェブ要素クリック','ウェブ要素入力','ブラウザ印刷') -or
   ($_.Action -in @('ID入力','パスワード入力','日付入力') -and $_.Target -and ($_.Target|ConvertFrom-Json).Kind -eq 'Web')
  }).Count -gt 0
 } catch { [void][Windows.Forms.MessageBox]::Show($_.Exception.Message,'入力エラー'); return }
 $script:running = $true; $script:cancel = $false
 $exitRequested=$false
 $script:ScenarioDateBase=Get-RpaToday
 $script:RpaVariables=@{}
 $flowStack=New-Object 'System.Collections.Generic.List[object]'
 $flowActive=$true
 $loopPairs=Get-RpaLoopPairs $steps
 $script:RpaLoopStack=New-Object 'System.Collections.Generic.List[object]'
 $activeStep=$null
 foreach($row in $grid.Rows) { $row.Cells['State'].Value=''; $row.DefaultCellStyle=New-Object Windows.Forms.DataGridViewCellStyle }
 $executionLabel.Text='開始待ち（3秒）'
 $grid.ReadOnly = $true
 foreach ($b in $toolbar.Controls) { $b.Enabled = $false }; $stop.Enabled = $true
 try {
  Write-Log '3秒後に実行します。操作対象を手前に表示してください。'; Wait-Rpa 3000
  $index = 0
  for($position=0;$position -lt $steps.Count;$position++) {
   $s=$steps[$position]
   Wait-Rpa 0
   $activeStep=$s; $index=$position+1
   $excelWrite=$s.Action -eq 'Excelセル入力' -or ($s.Action -eq '日付入力' -and $s.Target -and ($s.Target|ConvertFrom-Json).Kind -eq 'Excel')
   if($flowActive -and $excelWrite -and [int]$s.Delay -eq 0){Start-ExcelWriteBatch}else{Stop-ExcelWriteBatch}
   if($s.Action -eq '繰り返し開始'){
    $end=$loopPairs[$position]
    if($flowActive){
     $settings=Read-LoopSettings $s
     $count=Get-RpaLoopCount $s $script:ScenarioDateBase
    }else{$count=0}
    if($count -eq 0){
     for($skip=$position;$skip -le $end;$skip++){Set-StepState $steps[$skip].RowNumber 'スキップ'}
     $position=$end
    }else{
     $name=[string]$settings.VariableName
     $script:RpaLoopStack.Add([pscustomobject]@{Start=$position;End=$end;Count=$count;Iteration=1;Name=$name;HadPrevious=$script:RpaVariables.ContainsKey($name);Previous=$script:RpaVariables[$name]})
     $script:RpaVariables[$name]='1'
     Set-StepState $s.RowNumber ('繰り返し 1 / '+$count)
    }
    $activeStep=$null;continue
   }
   if($s.Action -eq '繰り返し終了'){
    $frame=$script:RpaLoopStack[$script:RpaLoopStack.Count-1]
    Set-StepState $s.RowNumber ('繰り返し '+$frame.Iteration+' / '+$frame.Count)
    Wait-Rpa ([int]$s.Delay)
    if($frame.Iteration -lt $frame.Count){
     $frame.Iteration++
     $script:RpaVariables[$frame.Name]=$frame.Iteration.ToString([Globalization.CultureInfo]::InvariantCulture)
     Set-StepState $steps[$frame.Start].RowNumber ('繰り返し '+$frame.Iteration+' / '+$frame.Count)
     $position=$frame.Start
    }else{Complete-RpaLoop}
    $activeStep=$null;continue
   }
   if($s.Action -in $flowActions){
    Set-StepState $s.RowNumber '実行中'
    $flowActive=Invoke-DateFlow $s $flowStack $flowActive $script:ScenarioDateBase
    Set-StepState $s.RowNumber '完了';$activeStep=$null
    continue
   }
   if(-not $flowActive){
    Set-StepState $s.RowNumber 'スキップ'
    Write-Log "行 $($s.RowNumber): 条件によりスキップ"
    $activeStep=$null
    continue
   }
   Set-StepState $s.RowNumber '実行中'
   $executionLabel.Text="実行中: 行 $($s.RowNumber) / $($s.Action)（$index / $($steps.Count)）"
   Write-Log "行 $($s.RowNumber) ($index / $($steps.Count)) : $($s.Action)"
   switch ($s.Action) {
    'メール作成' {Invoke-MailDraft $s}
    '変数設定' {Invoke-VariableSet $s}
    '変数計算' {Invoke-VariableCalculation $s $script:ScenarioDateBase}
    'ブラウザ印刷' {Invoke-BrowserPrint $s}
    'Outlook受信' {Invoke-OutlookReceive $s}
    'メール本文コピー' {Invoke-MailBodyCopy $s}
    {$_ -in $fileActions} {Invoke-FileStep $s}
    'Outlookをアクティブ化' {Invoke-OutlookActivation}
    { $_ -in @('画像クリック','画像ダブルクリック','画像待機') } {Invoke-ImageStep $s}
    'ウィンドウをアクティブ化' {Invoke-WindowActivation $s}
    'RPA終了' { }
    '日付入力' { Invoke-DateInput $s }
    { $_ -in $excelActions } { Invoke-ExcelStep $s }
    'Web用URLを開く' { Start-RpaWebBrowser $s.Value }
    'ウェブ要素クリック' { Invoke-WebStep $s }
    'ウェブ要素入力' { Invoke-WebStep $s -InputMode -inputValue (Expand-RpaVariables $s.Value) }
    { $_ -in @('ID入力','パスワード入力') } { Invoke-ProtectedInput $s }
    '要素入力' { Invoke-ElementStep ([pscustomobject]@{Action=$s.Action;Target=$s.Target;Value=(Expand-RpaVariables $s.Value)}) }
    { $_ -in @('要素クリック','要素フォーカス') } { Invoke-ElementStep $s }
    '待機' { Wait-Rpa ([int]$s.Value) }
    { $_ -in @('マウス移動','左クリック','ダブルクリック','右クリック') } {
     [void][RpaNative]::SetCursorPos([int]$s.X,[int]$s.Y)
     Wait-Rpa 80
     if ($s.Action -eq '左クリック') { Mouse-Click 2 4 }
     if ($s.Action -eq '右クリック') { Mouse-Click 8 16 }
     if ($s.Action -eq 'ダブルクリック') { Mouse-Click 2 4; Wait-Rpa 80; Mouse-Click 2 4 }
    }
    '文字入力' {
     $inputText=Expand-RpaVariables $s.Value
     if ($inputText.Length) {
      [Windows.Forms.Clipboard]::SetText($inputText)
      [Windows.Forms.SendKeys]::SendWait('^v')
     }
    }
    'キー送信' { Invoke-KeyStep $s }
    'URLを開く' {
     if($useWebBrowser){
      Write-Log 'Web操作を含むため、このURLは専用Edgeで開きます。'
      Start-RpaWebBrowser $s.Value
     } else { Start-Process -FilePath $s.Value -ErrorAction Stop }
    }
    'アプリ起動' { Start-Process -FilePath $s.Value -ErrorAction Stop }
   }
   Wait-Rpa ([int]$s.Delay)
   Set-StepState $s.RowNumber '完了'
   $activeStep=$null
   if($s.Action -eq 'RPA終了'){$exitRequested=$true;break}
  }
  $executionLabel.Text="完了（$index 行）"
  Write-Log '実行が完了しました。'
 } catch {
  $cancelled=$script:cancel -or $_.Exception -is [OperationCanceledException]
  $state=if($cancelled){'中断'}else{'エラー'}
  if($null -ne $activeStep) {
   Set-StepState $activeStep.RowNumber $state
   $executionLabel.Text="$state : 行 $($activeStep.RowNumber) / $($activeStep.Action)"
   Write-Log "$state : 行 $($activeStep.RowNumber) / $($activeStep.Action) : $($_.Exception.Message)"
  } else {
   $executionLabel.Text=$state
   Write-Log "$state : $($_.Exception.Message)"
  }
 }
 finally {
  try{Stop-ExcelWriteBatch}catch{Write-Log ('Excelの画面更新設定の復元に失敗しました: '+$_.Exception.Message)}
  $script:running=$false; $grid.Enabled=$true; $grid.ReadOnly=$false
  while($script:RpaLoopStack.Count -gt 0){Complete-RpaLoop}
  $script:RpaLoopStack=$null
  $script:ScenarioDateBase=$null
  $script:RpaVariables=$null
  foreach ($b in $toolbar.Controls) { $b.Enabled=$true }; $stop.Enabled=$false
 }
 if($exitRequested){
  $script:ScenarioRequestedClose=$true
  try{$form.Close()}finally{$script:ScenarioRequestedClose=$false}
 }
}
$run = New-Button '全体実行' { Invoke-Scenario }
$runSelected = New-Button '選択行を実行' { Invoke-Scenario -SelectedOnly }
$stop = New-Button '実行停止' { $script:cancel = $true }; $stop.Enabled = $false
$form.KeyPreview = $true
$form.Add_KeyDown({
 param($sender, $e)
 if ($e.Control -and -not $e.Alt -and -not $e.Shift -and $e.KeyCode -eq [Windows.Forms.Keys]::S) {
  $e.Handled = $true
  $e.SuppressKeyPress = $true
  if ($save.Enabled -and $toolbar.Enabled -and -not $script:running) { [void](Save-CurrentScenario) }
 }
})
$form.Add_FormClosing({ param($sender,$e)
 if ($script:running) { $script:cancel = $true; $e.Cancel = $true; return }
 if (-not $script:ScenarioRequestedClose) { $e.Cancel = -not (Confirm-ScenarioClose) }
})
Write-Log 'キー例: Space={SPACE} / Enter={ENTER} / Tab={TAB} / Ctrl+A=^a / Ctrl+L=^l'
Write-Log '文字入力はクリップボードを書き換えます。URLは既定のブラウザで開きます。'
if ($script:AutoRunScenario) {
 $form.Text='PowerShell RPA シナリオ実行'
 $form.Add_Shown({
  try {
   $doc=[Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($script:AutoRunScenario)) | ConvertFrom-Json
   $steps=@($doc.Steps); Check-Steps $steps
   foreach($s in $steps) { Add-StoredStep $s }
   $script:SavedScenarioSnapshot=Get-ScenarioSnapshot @(Get-Steps)
   Invoke-Scenario
  } catch { Write-Log "起動失敗: $($_.Exception.Message)" }
 })
}
[void]$form.ShowDialog()
$positionTimer.Stop()
$positionTimer.Dispose()
$form.Dispose()
