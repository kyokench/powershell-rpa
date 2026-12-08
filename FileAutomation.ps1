function Read-FileTarget([string]$json) {
 $target=$json|ConvertFrom-Json -ErrorAction Stop
 if($target.Kind -ne 'FileSystem'){throw '「ファイル・フォルダ設定」で操作を設定してください。'}
 return $target
}
function Resolve-RpaFilePath([string]$value,[switch]$ValidateTemplate) {
 $day=if($script:ScenarioDateBase){$script:ScenarioDateBase}else{Get-RpaToday}
 $path=Expand-RpaVariables (Expand-RpaDateTokens $value $day) -ValidateTemplate:$ValidateTemplate
 if($path -notmatch '^(?:[A-Za-z]:[\\/]|\\\\[^\\/]+\\[^\\/]+\\)' -or $path -match '[*?]' -or $path.Substring(2).Contains(':')){throw 'ファイル・フォルダにはドライブまたは共有フォルダから始まる絶対パスを指定してください。ワイルドカードは使用できません。'}
 $full=[IO.Path]::GetFullPath($path).TrimEnd('\','/')
 $root=[IO.Path]::GetPathRoot($full).TrimEnd('\','/')
 if($full -eq $root){throw 'ドライブや共有フォルダのルート自体は操作できません。'}
 return $full
}
function Assert-RpaPlainPath([string]$path) {
 $current=$path
 while($current){
  if([IO.File]::Exists($current) -or [IO.Directory]::Exists($current)){
   if(([IO.File]::GetAttributes($current) -band [IO.FileAttributes]::ReparsePoint) -ne 0){throw 'リンクやジャンクションを含むパスは操作できません。'}
  }
  $current=[IO.Path]::GetDirectoryName($current)
 }
}
function Copy-RpaDirectory([string]$source,[string]$destination) {
 Wait-Rpa 0
 Assert-RpaPlainPath $source
 [void][IO.Directory]::CreateDirectory($destination)
 foreach($file in [IO.Directory]::EnumerateFiles($source)){
  Wait-Rpa 0;Assert-RpaPlainPath $file
  [IO.File]::Copy($file,(Join-Path $destination ([IO.Path]::GetFileName($file))),$false)
 }
 foreach($folder in [IO.Directory]::EnumerateDirectories($source)){
  Copy-RpaDirectory $folder (Join-Path $destination ([IO.Path]::GetFileName($folder)))
 }
}
function Assert-RpaPlainTree([string]$path) {
 Wait-Rpa 0;Assert-RpaPlainPath $path
 foreach($entry in [IO.Directory]::EnumerateFileSystemEntries($path)){
  Assert-RpaPlainPath $entry
  if([IO.Directory]::Exists($entry)){Assert-RpaPlainTree $entry}
 }
}
function Invoke-FileStep($step) {
 $settings=Read-FileTarget $step.Target
 $path=Resolve-RpaFilePath $step.Value
 Assert-RpaPlainPath $path
 switch($step.Action){
  'フォルダ作成' {[void][IO.Directory]::CreateDirectory($path)}
  'ファイル作成' {
   $content=Expand-RpaVariables (Expand-RpaDateTokens ([string]$settings.Content) $script:ScenarioDateBase)
   $staging=Join-Path ([IO.Path]::GetDirectoryName($path)) ('.rpa-file-'+[guid]::NewGuid().ToString('N'))
   try{
    [IO.File]::WriteAllText($staging,$content,[Text.UTF8Encoding]::new($true))
    Wait-Rpa 0
    [IO.File]::Move($staging,$path)
   }finally{if([IO.File]::Exists($staging)){[IO.File]::Delete($staging)}}
  }
  'ファイル削除' {
   if([IO.Directory]::Exists($path)){throw 'ファイル削除にはファイルを指定してください。'}
   [IO.File]::Delete($path)
  }
  'フォルダ削除' {
   if([IO.File]::Exists($path)){throw 'フォルダ削除にはフォルダを指定してください。'}
   if([IO.Directory]::Exists($path)){Assert-RpaPlainTree $path;[IO.Directory]::Delete($path,$true)}
  }
  {$_ -in @('フォルダコピー','ファイルコピー')} {
   $destination=Resolve-RpaFilePath $settings.Destination
   Assert-RpaPlainPath $destination
   if($destination.Equals($path,[StringComparison]::OrdinalIgnoreCase) -or $destination.StartsWith($path+'\',[StringComparison]::OrdinalIgnoreCase)){throw 'コピー先には元のフォルダと異なる場所を指定してください。'}
   if(Test-Path -LiteralPath $destination){throw 'コピー先が既に存在します。別の名前を指定してください。'}
   if($step.Action -eq 'ファイルコピー'){
    $staging=Join-Path ([IO.Path]::GetDirectoryName($destination)) ('.rpa-file-'+[guid]::NewGuid().ToString('N'))
    try{[IO.File]::Copy($path,$staging,$false);Wait-Rpa 0;[IO.File]::Move($staging,$destination)}
    finally{if([IO.File]::Exists($staging)){[IO.File]::Delete($staging)}}
   }else{
    if(-not [IO.Directory]::Exists($path)){throw 'コピー元のフォルダが見つかりません。'}
    $parent=[IO.Path]::GetDirectoryName($destination)
    if(-not [IO.Directory]::Exists($parent)){throw 'コピー先の親フォルダを先に作成してください。'}
    $staging=Join-Path $parent ('.rpa-copy-'+[guid]::NewGuid().ToString('N'))
    try{Copy-RpaDirectory $path $staging;Wait-Rpa 0;[IO.Directory]::Move($staging,$destination)}
    finally{if([IO.Directory]::Exists($staging)){[IO.Directory]::Delete($staging,$true)}}
   }
  }
 }
 Write-Log ($step.Action+' が完了しました。')
}
