function Read-MailTarget([string]$json) {
 $target=$json|ConvertFrom-Json -ErrorAction Stop
 if($target.Kind -ne 'Mail'){throw '「メール作成設定」でメールの内容を指定してください。'}
 $mode=Get-MailDeliveryMode $target
 if($mode -eq 'Send' -and [string]::IsNullOrWhiteSpace([string]$target.To)){throw '送信するメールの宛先を入力してください。'}
 foreach($file in $target.Attachments){
  if(-not [IO.Path]::IsPathRooted([string]$file)){throw '添付ファイルには絶対パスを指定してください。'}
 }
 return $target
}
function Get-MailDeliveryMode($settings) {
 if($null -eq $settings.DeliveryMode){return 'Draft'}
 if($settings.DeliveryMode -notin @('Draft','Send')){throw 'メールの処理は下書き保存または送信を選択してください。'}
 return [string]$settings.DeliveryMode
}
function Release-MailObject($object) {
 if($null -ne $object -and [Runtime.InteropServices.Marshal]::IsComObject($object)){
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($object)
 }
}
function Get-MailActivation($settings) {
 if($null -eq $settings.ActivateAfterCreate){return $true}
 if($settings.ActivateAfterCreate -isnot [bool]){throw 'メールのアクティブ化設定はオンまたはオフを指定してください。'}
 return $settings.ActivateAfterCreate
}
function Invoke-MailDraft($step) {
 Wait-Rpa 0
 $settings=Read-MailTarget $step.Target
 $activate=Get-MailActivation $settings
 $mode=Get-MailDeliveryMode $settings
 $day=if($script:ScenarioDateBase){$script:ScenarioDateBase}else{Get-RpaToday}
 $files=@(foreach($file in $settings.Attachments){
  $path=Expand-RpaVariables (Expand-RpaDateTokens $file $day)
  if(-not (Test-Path -LiteralPath $path -PathType Leaf)){throw "添付ファイルが見つかりません: $path"}
  $path
 })
 $subject=Expand-RpaVariables (Expand-RpaDateTokens ([string]$settings.Subject) $day)
 $body=Expand-RpaVariables ([string]$step.Value)
 $app=$null;$item=$null;$attachments=$null;$recipients=$null;$saved=$false;$sendAttempted=$false
 try {
  try{$app=New-Object -ComObject Outlook.Application -ErrorAction Stop}
  catch{throw 'クラシック Outlookを起動できません。インストールとメールプロファイルの設定を確認してください。'}
  $item=$app.CreateItem(0)
  $item.To=[string]$settings.To;$item.Subject=$subject
  $item.BodyFormat=1;$item.Body=$body
  if($mode -eq 'Send'){
   $recipients=$item.Recipients
   if(-not $recipients.ResolveAll()){throw '解決できない宛先があります。メール作成設定の宛先を確認してください。'}
  }
  $item.Save();$saved=$true
  if($files.Count){
   $attachments=$item.Attachments
   foreach($path in $files){$attachment=$attachments.Add($path,1);Release-MailObject $attachment}
   $item.Save()
  }
  if($mode -eq 'Send'){
   Wait-Rpa 0
   $sendAttempted=$true
   $item.Send()
   Write-Log "Outlookに送信を依頼しました（添付 $($files.Count) 件）。"
   return
  }
  Write-Log "Outlookの下書きに保存しました（添付 $($files.Count) 件）。"
  if($activate){
   $item.Display($false)
   $inspector=$null
   try{$inspector=$item.GetInspector;$inspector.Activate()}finally{Release-MailObject $inspector}
  }
 } catch {
  if($sendAttempted){throw "送信処理でエラーが発生しました。再実行前にOutlookの送信トレイ・送信済み・下書きを確認してください: $($_.Exception.Message)"}
  if($saved){throw "下書きの添付または表示処理に失敗しました。Outlookに保存された下書きを確認してください: $($_.Exception.Message)"}
  throw
 } finally {Release-MailObject $recipients;Release-MailObject $attachments;Release-MailObject $item;Release-MailObject $app}
}
function Read-MailQuery([string]$json) {
 $q=$json|ConvertFrom-Json -ErrorAction Stop
 if($q.Kind -ne 'MailQuery' -or $q.Folder -notin @('Inbox','SentItems') -or $q.DateField -notin @('SentOn','ReceivedTime') -or $q.Match -notin @('Contains','Exact') -or [string]::IsNullOrWhiteSpace($q.Subject)){throw '「メール検索設定」で件名・検索フォルダ・日付条件を設定してください。'}
 $offset=0
 if(-not [int]::TryParse([string]$q.OffsetDays,[ref]$offset) -or [Math]::Abs($offset) -gt 36500){throw '検索日の加減算は-36500～36500日の整数で指定してください。'}
 if($q.VariableName){Assert-RpaVariableName $q.VariableName}
 return $q
}
function Test-RpaMailMatch($mail,$query,[datetime]$day) {
 if($mail.Class -ne 43){return $false}
 $date=[TimeZoneInfo]::ConvertTimeBySystemTimeZoneId(([datetime]$mail.($query.DateField)).ToUniversalTime(),'Tokyo Standard Time')
 if($date.Date -ne $day.AddDays([int]$query.OffsetDays).Date){return $false}
 $subject=Expand-RpaVariables (Expand-RpaDateTokens $query.Subject $day)
 if($query.Match -eq 'Exact'){return [string]::Equals([string]$mail.Subject,$subject,[StringComparison]::OrdinalIgnoreCase)}
 return ([string]$mail.Subject).IndexOf($subject,[StringComparison]::OrdinalIgnoreCase) -ge 0
}
function Find-RpaMail($query,[datetime]$day) {
 $subject=Expand-RpaVariables (Expand-RpaDateTokens $query.Subject $day)
 if([string]::IsNullOrWhiteSpace($subject)){throw '検索する件名が空です。'}
 $app=$null;$session=$null;$folder=$null;$items=$null;$allItems=$null;$item=$null
 try{
  $app=New-Object -ComObject Outlook.Application -ErrorAction Stop
  $session=$app.GetNamespace('MAPI')
  $folder=$session.GetDefaultFolder($(if($query.Folder -eq 'SentItems'){5}else{6}))
  foreach($part in @(([string]$query.Subfolder).Split('\')|Where-Object{$_})){
   $folders=$folder.Folders
   try{$next=$folders.Item($part)}finally{Release-MailObject $folders}
   Release-MailObject $folder;$folder=$next
  }
  $zone=[TimeZoneInfo]::FindSystemTimeZoneById('Tokyo Standard Time')
  $date=[datetime]::SpecifyKind($day.Date.AddDays([int]$query.OffsetDays),[DateTimeKind]::Unspecified)
  $start=[TimeZoneInfo]::ConvertTimeToUtc($date,$zone).ToString('g')
  $end=[TimeZoneInfo]::ConvertTimeToUtc($date.AddDays(1),$zone).ToString('g')
  $property=if($query.DateField -eq 'SentOn'){'http://schemas.microsoft.com/mapi/proptag/0x00390040'}else{'http://schemas.microsoft.com/mapi/proptag/0x0E060040'}
  $filter='@SQL="'+$property+'" >= '''+$start+''' AND "'+$property+'" < '''+$end+''''
  $allItems=$folder.Items
  $items=$allItems.Restrict($filter)
  $items.Sort('['+$query.DateField+']',$true)
  for($i=1;$i -le $items.Count;$i++){
   Wait-Rpa 0
   $item=$items.Item($i)
   try{
    if(Test-RpaMailMatch $item $query $day){return [pscustomobject]@{Subject=[string]$item.Subject;Body=[string]$item.Body}}
   }finally{Release-MailObject $item;$item=$null}
  }
  return $null
 }finally{Release-MailObject $item;Release-MailObject $items;Release-MailObject $allItems;Release-MailObject $folder;Release-MailObject $session;Release-MailObject $app}
}
function Invoke-MailBodyCopy($step) {
 $query=Read-MailQuery $step.Target
 if($query.VariableName -and $script:RpaVariables){$script:RpaVariables.Remove([string]$query.VariableName)}
 $mail=Find-RpaMail $query $script:ScenarioDateBase
 if($null -eq $mail){throw '指定した日付・件名のメールが見つかりません。'}
 if($mail.Body.Length){[Windows.Forms.Clipboard]::SetText($mail.Body)}else{[Windows.Forms.Clipboard]::Clear()}
 if($query.VariableName){$script:RpaVariables[[string]$query.VariableName]=$mail.Body}
 Write-Log '該当メールの本文をクリップボードにコピーしました。'
}
function Invoke-OutlookReceive($step) {
 $name=([string]$step.Value).Trim()
 if(-not $name){throw '受信専用の送受信グループ名を値に入力してください。'}
 $app=$null;$session=$null;$groups=$null;$group=$null
 try{
  $app=New-Object -ComObject Outlook.Application -ErrorAction Stop
  $session=$app.GetNamespace('MAPI');$groups=$session.SyncObjects
  $group=$groups.Item($name)
  $group.Start()
  Write-Log '指定グループの同期を開始しました。受信完了まで必要な待機を後続行に設定してください。'
 }finally{Release-MailObject $group;Release-MailObject $groups;Release-MailObject $session;Release-MailObject $app}
}
function Invoke-OutlookActivation {
 Wait-Rpa 0
 $app=$null;$window=$null;$session=$null;$folder=$null
 try{
  $app=New-Object -ComObject Outlook.Application -ErrorAction Stop
  $window=$app.ActiveInspector()
  if(-not $window){$window=$app.ActiveExplorer()}
  if(-not $window){
   $session=$app.GetNamespace('MAPI');$folder=$session.GetDefaultFolder(6)
   $window=$folder.GetExplorer();$window.Display()
  }
  $window.Activate()
  Write-Log 'Outlookのウィンドウをアクティブ化しました。'
 }finally{Release-MailObject $window;Release-MailObject $folder;Release-MailObject $session;Release-MailObject $app}
}
