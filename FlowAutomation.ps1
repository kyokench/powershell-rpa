function Read-DateCondition([string]$expression) {
 $match=[regex]::Match($expression,'^\s*(日|月|年)\s*(>=|<=|!=|=|>|<)\s*([0-9]{1,4})\s*$')
 if(-not $match.Success){throw '日付条件は「日=1」「日!=1」「月=12」などで指定してください。'}
 $part=$match.Groups[1].Value;$value=[int]$match.Groups[3].Value
 $maximum=switch($part){'日'{31};'月'{12};'年'{9999}}
 if($value -lt 1 -or $value -gt $maximum){throw '日付条件の数値が範囲外です。'}
 [pscustomobject]@{Part=$part;Operator=$match.Groups[2].Value;Value=$value}
}
function Test-DateCondition([string]$expression,[datetime]$day) {
 $condition=Read-DateCondition $expression
 $actual=switch($condition.Part){'日'{$day.Day};'月'{$day.Month};'年'{$day.Year}}
 switch($condition.Operator){
  '=' {return $actual -eq $condition.Value}
  '!=' {return $actual -ne $condition.Value}
  '>' {return $actual -gt $condition.Value}
  '<' {return $actual -lt $condition.Value}
  '>=' {return $actual -ge $condition.Value}
  '<=' {return $actual -le $condition.Value}
 }
}
function Read-WeekdayCondition([string]$expression) {
 $match=[regex]::Match($expression,'^\s*(?:曜日\s*)?(=|!=)?\s*([日月火水木金土])(?:曜日)?\s*$')
 if(-not $match.Success){throw '曜日条件は「曜日=月曜日」「曜日!=月曜日」などで指定してください。'}
 $operator=if($match.Groups[1].Success){$match.Groups[1].Value}else{'='}
 [pscustomobject]@{Operator=$operator;Value='日月火水木金土'.IndexOf($match.Groups[2].Value)}
}
function Test-WeekdayCondition([string]$expression,[datetime]$day) {
 $condition=Read-WeekdayCondition $expression
 $equal=[int]$day.DayOfWeek -eq $condition.Value
 if($condition.Operator -eq '!='){return (-not $equal)}
 return $equal
}
function Read-VariableCondition([string]$json) {
 $condition=$json|ConvertFrom-Json -ErrorAction Stop
 if($condition.Kind -ne 'VariableCondition' -or $condition.ComparisonType -notin @('String','Number') -or $condition.Operator -notin @('=','!=','>=','<=','>','<')){throw '「変数条件If設定」で比較方法を設定してください。'}
 Assert-RpaVariableName ([string]$condition.VariableName)
 if($condition.ComparisonType -eq 'String' -and $condition.Operator -notin @('=','!=')){throw '文字列の比較は「等しい」「等しくない」を選択してください。大小の比較には数値を選択してください。'}
 return $condition
}
function ConvertTo-RpaComparisonNumber([string]$value) {
 $number=[decimal]0
 $style=[Globalization.NumberStyles]::AllowLeadingSign -bor [Globalization.NumberStyles]::AllowDecimalPoint -bor [Globalization.NumberStyles]::AllowLeadingWhite -bor [Globalization.NumberStyles]::AllowTrailingWhite
 if(-not [decimal]::TryParse($value,$style,[Globalization.CultureInfo]::InvariantCulture,[ref]$number)){throw '数値比較の値が数値ではありません。整数または小数（例：100、-5、1.5）を指定してください。'}
 return $number
}
function Test-VariableCondition($step,[datetime]$day) {
 $condition=Read-VariableCondition $step.Target
 $name=[string]$condition.VariableName
 if($null -eq $script:RpaVariables -or -not $script:RpaVariables.ContainsKey($name)){throw "変数「$name」が未設定です。先に変数を設定する操作を実行してください。"}
 $left=[string]$script:RpaVariables[$name]
 $right=Expand-RpaVariables (Expand-RpaDateTokens ([string]$step.Value) $day)
 if($condition.ComparisonType -eq 'Number'){
  $leftNumber=ConvertTo-RpaComparisonNumber $left
  $rightNumber=ConvertTo-RpaComparisonNumber $right
  $comparison=$leftNumber.CompareTo($rightNumber)
 }else{$comparison=[string]::Compare($left,$right,[StringComparison]::Ordinal)}
 switch($condition.Operator){
  '=' {return $comparison -eq 0}
  '!=' {return $comparison -ne 0}
  '>=' {return $comparison -ge 0}
  '<=' {return $comparison -le 0}
  '>' {return $comparison -gt 0}
  '<' {return $comparison -lt 0}
 }
}
function Assert-ScenarioFlow($steps) {
 $stack=New-Object 'System.Collections.Generic.List[object]'
 foreach($step in $steps){
  switch($step.Action){
   '日付条件If' {$null=Read-DateCondition $step.Value;$stack.Add([pscustomobject]@{ElseSeen=$false})}
   '曜日条件If' {$null=Read-WeekdayCondition $step.Value;$stack.Add([pscustomobject]@{ElseSeen=$false})}
   '変数条件If' {$null=Read-VariableCondition $step.Target;$stack.Add([pscustomobject]@{ElseSeen=$false})}
   '画像条件If' {$image=Read-ImageTarget $step.Target;$image.Bitmap.Dispose();$stack.Add([pscustomobject]@{ElseSeen=$false})}
   'メール本文条件If' {$null=Read-MailQuery $step.Target;if([string]::IsNullOrEmpty($step.Value)){throw 'メール本文で探す文字を指定してください。'};$stack.Add([pscustomobject]@{ElseSeen=$false})}
   'Else' {
    if($stack.Count -eq 0 -or $stack[$stack.Count-1].ElseSeen){throw 'Elseの位置が正しくありません。対応するIfを含めてください。'}
    $stack[$stack.Count-1].ElseSeen=$true
   }
   'EndIf' {
    if($stack.Count -eq 0){throw 'EndIfに対応するIfがありません。部分実行ではIf～EndIf全体を選択してください。'}
    $stack.RemoveAt($stack.Count-1)
   }
  }
 }
 if($stack.Count){throw 'Ifに対応するEndIfがありません。部分実行ではIf～EndIf全体を選択してください。'}
}
function Invoke-DateFlow($step,$stack,[bool]$active,[datetime]$day) {
 switch($step.Action){
  {$_ -in @('日付条件If','曜日条件If','画像条件If','メール本文条件If','変数条件If')} {
   $result=$false
   if($active){
    $result=switch($step.Action){
     '曜日条件If' {Test-WeekdayCondition $step.Value $day}
     '日付条件If' {Test-DateCondition $step.Value $day}
     '変数条件If' {Test-VariableCondition $step $day}
     '画像条件If' {Test-RpaImagePresent $step}
     'メール本文条件If' {
      $mail=Find-RpaMail (Read-MailQuery $step.Target) $day
      $needle=Expand-RpaVariables $step.Value
      if([string]::IsNullOrEmpty($needle)){throw 'メール本文で探す文字が空です。'}
      $null -ne $mail -and $mail.Body.IndexOf($needle,[StringComparison]::OrdinalIgnoreCase) -ge 0
     }
    }
   }
   $stack.Add([pscustomobject]@{ParentActive=$active;ConditionResult=$result;ElseSeen=$false})
   Write-Log "$($step.Action) $($step.Value): $result"
   return ($active -and $result)
  }
  'Else' {
   $frame=$stack[$stack.Count-1];$frame.ElseSeen=$true
   return ($frame.ParentActive -and -not $frame.ConditionResult)
  }
  'EndIf' {
   $frame=$stack[$stack.Count-1];$stack.RemoveAt($stack.Count-1)
   return $frame.ParentActive
  }
 }
}
