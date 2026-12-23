param([Parameter(Mandatory=$true)][string]$RequestFile)
$ErrorActionPreference='Stop'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$clock=[Diagnostics.Stopwatch]::StartNew();$timings=@{validationMs=0;folderMs=0;moveMs=0;markReadMs=0;journalMs=0}
$q=Get-Content -LiteralPath $RequestFile -Raw -Encoding UTF8 | ConvertFrom-Json
. (Join-Path $PSScriptRoot 'archive-support.ps1')
. (Join-Path $PSScriptRoot 'undo-archive.ps1')
. (Join-Path $PSScriptRoot 'index-examples.ps1')
function Emit($x){ $x.timings=@{};foreach($k in $timings.Keys){$x.timings[$k]=$timings[$k]};$x.timings.totalMs=$clock.ElapsedMilliseconds;$x | ConvertTo-Json -Depth 12 -Compress | Write-Output }
function InternetId($m){try{return [string]$m.PropertyAccessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x1035001F')}catch{return ''}}
function Mark-Read($m){if($q.markRead -ne $true){return $true};$step=[Diagnostics.Stopwatch]::StartNew();try{if($m.UnRead){$m.UnRead=$false;$m.Save()};return $true}catch{return $false}finally{if($timings){$timings.markReadMs+=$step.ElapsedMilliseconds}}}
function Is-ArchiveItem($m){return ($m.Class -eq 43 -or $m.Class -in @(53,54,55,56,57,181))}
function Archive-Selection($ex){
 $raw=$ex.Selection;$headers=$null;try{$headers=$raw.GetSelection(1)}catch{}
 if(-not $headers -or $headers.Count -eq 0){return ,$raw}
 $items=New-Object System.Collections.ArrayList;$seen=@{}
 for($i=1;$i -le $raw.Count;$i++){$item=$raw.Item($i);$key=[string]$item.Parent.StoreID+':'+[string]$item.EntryID;if(-not $seen.ContainsKey($key)){$seen[$key]=$true;$null=$items.Add($item)}}
 for($i=1;$i -le $headers.Count;$i++){$group=$headers.Item($i).GetItems();for($j=1;$j -le $group.Count;$j++){$item=$group.Item($j);$key=[string]$item.Parent.StoreID+':'+[string]$item.EntryID;if(-not $seen.ContainsKey($key)){$seen[$key]=$true;$null=$items.Add($item)};if($items.Count -gt 100){throw 'Selecione até 100 mensagens.'}}}
 $wrapper=[pscustomobject]@{Count=$items.Count;Values=$items};$wrapper|Add-Member ScriptMethod Item {param($index) return $this.Values[$index-1]};return $wrapper
}
function Sender-Smtp($mail){
 try{$email=[string]$mail.SenderEmailAddress;if($email -like '*@*'){return $email.Trim().ToLowerInvariant()}}catch{}
 try{$email=[string]$mail.PropertyAccessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x5D01001F');if($email -like '*@*'){return $email.Trim().ToLowerInvariant()}}catch{}
 try{$sender=$mail.Sender;if($sender){try{$email=[string]$sender.PropertyAccessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x39FE001F')}catch{};if($email -like '*@*'){return $email.Trim().ToLowerInvariant()};$user=$sender.GetExchangeUser();if($user -and $user.PrimarySmtpAddress){return ([string]$user.PrimarySmtpAddress).ToLowerInvariant()}}}catch{}
 return ''
}
function Check-Mail($m){if(-not (Is-ArchiveItem $m) -or $m.Sent -ne $true){throw 'Selecione um email recebido ou enviado, não um rascunho.'};if((InternetId $m) -ne $q.internetMessageId){throw 'O email mudou. Volte a abrir o botão no email pretendido.'};if($q.subject -and [string]$m.Subject -ne [string]$q.subject){throw 'O assunto do email mudou. Atualize a sugestão.'}}
function Find-Root($ns,$email){
 $found=@(); foreach($a in $ns.Accounts){if($a.SmtpAddress -ieq $email){$inbox=$a.DeliveryStore.GetDefaultFolder(6);foreach($f in $inbox.Folders){if($f.Name -eq 'Liberdade195'){$found+= $f}}}}
 if($found.Count -ne 1){throw 'Não foi encontrada uma única pasta Liberdade195 na Caixa de Entrada desta conta.'}; return $found[0]
}
function Descendant($f,$root){
 for($i=0;$i -lt 30;$i++){if($f.EntryID -eq $root.EntryID -and $f.StoreID -eq $root.StoreID){return $true};try{$f=$f.Parent;if(-not $f.EntryID){return $false}}catch{return $false}};return $false
}
function Walk($f,$path){
 [pscustomobject]@{id=[string]$f.EntryID;storeId=[string]$f.StoreID;path=$path;name=[string]$f.Name}
 foreach($sub in $f.Folders){Walk $sub ($path+'/'+[string]$sub.Name)}
}
function Resolve-Mail {
  $mail=$null
  $ins=$ol.ActiveInspector();if($ins){$candidate=$ins.CurrentItem;if((Is-ArchiveItem $candidate) -and (InternetId $candidate) -eq $q.internetMessageId){$mail=$candidate}}
  if(-not $mail){$ex=$ol.ActiveExplorer();if($ex){$selected=Archive-Selection $ex;for($i=1;$i -le $selected.Count;$i++){$candidate=$selected.Item($i);if((Is-ArchiveItem $candidate) -and (InternetId $candidate) -eq $q.internetMessageId){$mail=$candidate;break}}}}
  if(-not $mail){
   # Office.js EWS IDs are not Outlook COM EntryIDs. Resolve the exact Message-ID.
   $safeId=([string]$q.internetMessageId).Replace("'","''")
   $filter='@SQL="http://schemas.microsoft.com/mapi/proptag/0x1035001F" = '+"'"+$safeId+"'"
   $sources=@($root.Parent,$root)
   foreach($folder in $sources){$table=$folder.GetTable($filter,0);if(-not $table.EndOfTable){$row=$table.GetNextRow();if(-not $table.EndOfTable){throw 'Existem várias cópias deste email. Selecione a cópia pretendida no Outlook clássico e volte a tentar.'};$mail=$ns.GetItemFromID($row.Item('EntryID'),$folder.StoreID);break}}
  }
  if(-not $mail){throw 'Não consegui localizar este email no Outlook clássico. Selecione-o também nessa aplicação e volte a tentar.'}
  Check-Mail $mail
  if($mail.Parent.StoreID -ne $root.StoreID){throw 'O email pertence a outra caixa de correio.'}
  return $mail
}
try{
 $ol=New-Object -ComObject Outlook.Application; $ns=$ol.Session
 $root=Find-Root $ns $q.account
 if($q.action -eq 'index-examples'){Emit (Index-ArchiveExamples);exit}
 if($q.action -eq 'undo'){Emit (Undo-Archive);exit}
 if($q.action -eq 'catalog'){Emit @{folders=@(Walk $root 'Liberdade195')};exit}
 if($q.action -eq 'move-selected'){
  if($q.confirmed -ne $true){throw 'Falta confirmar o movimento.'}
  $current=Resolve-Mail
  $q|Add-Member NoteProperty entryId ([string]$current.EntryID) -Force
  $q|Add-Member NoteProperty storeId ([string]$current.Parent.StoreID) -Force
  $q|Add-Member NoteProperty modified ($current.LastModificationTime.ToUniversalTime().ToString('o')) -Force
  $q.action='move'
 }

 if($q.action -eq 'read-conversation'){
  $ex=$ol.ActiveExplorer();if(-not $ex -or $ex.Selection.Count -lt 1){throw 'Mantenha o email inicial selecionado no Outlook.'}
  $seed=$null;foreach($selected in $ex.Selection){if((InternetId $selected) -eq $q.internetMessageId){$seed=$selected;break}}
  if(-not $seed){throw 'O email inicial deixou de estar selecionado.'};Check-Mail $seed
  foreach($selected in $ex.Selection){if(-not (Is-ArchiveItem $selected) -or [string]$selected.ConversationID -ne [string]$seed.ConversationID){throw 'A seleção inclui emails de outra conversa.'}}
  if($seed.Parent.StoreID -ne $root.StoreID){throw 'Conta incorreta.'}
  $conversation=$seed.GetConversation();if(-not $conversation){throw 'O Outlook não disponibilizou esta conversa.'}
  $table=$conversation.GetTable();$storeColumn='http://schemas.microsoft.com/mapi/proptag/0x0FFB0102';$null=$table.Columns.Add($storeColumn)
  $messages=@();$seen=@{}
  while(-not $table.EndOfTable){
   $row=$table.GetNextRow();$store=$row.BinaryToString($storeColumn)
   if($store -ne $root.StoreID){continue}
   $m=$ns.GetItemFromID($row.Item('EntryID'),$store)
   if(-not (Is-ArchiveItem $m) -or -not $m.Sent){continue}
   $mid=InternetId $m;if(-not $mid -or $seen.ContainsKey($mid)){throw 'A conversa contém cópias sem identificação única. Selecione os emails manualmente.'};$seen[$mid]=$true
   $preview=[string]$m.Body;if($preview.Length -gt 3500){$preview=$preview.Substring(0,3500)}
   $messages+=@{internetMessageId=$mid;subject=[string]$m.Subject;senderEmail=(Sender-Smtp $m);body=$preview;entryId=[string]$m.EntryID;modified=$m.LastModificationTime.ToUniversalTime().ToString('o')}
   if($messages.Count -gt 100){throw 'A conversa tem mais de 100 emails. Selecione um conjunto menor.'}
  }
  if($messages.Count -lt 2){throw 'Não existem outros emails nesta conversa e nesta conta.'}
  $visualSelectionSupported=$true;try{if($ex.CurrentView.ShowConversationByDate){$visualSelectionSupported=$false}}catch{}
  if($q.selectVisible -eq $true -and $visualSelectionSupported){
   foreach($entry in $messages){
    $item=$ns.GetItemFromID($entry.entryId,$root.StoreID)
    try{if($ex.IsItemSelectableInView($item)){$ex.AddToSelection($item)}}catch{
     $visualSelectionSupported=$false
    }
   }
  }
  $selectedIds=@();foreach($selected in $ex.Selection){$selectedIds += [string]$selected.EntryID}
  Emit @{messages=$messages;conversationId=[string]$seed.ConversationID;seedId=[string]$seed.EntryID;seedMid=(InternetId $seed);selectedIds=$selectedIds;visualSelected=$selectedIds.Count;visualSelectionSupported=$visualSelectionSupported}

 }elseif($q.action -eq 'read'){
  $mail=Resolve-Mail
  $attachments=@();foreach($a in $mail.Attachments){$attachments += [string]$a.FileName}
  $body=[string]$mail.Body;if($body.Length -gt 14000){$body=$body.Substring(0,14000)}
  $result=@{entryId=[string]$mail.EntryID;storeId=[string]$mail.Parent.StoreID;internetMessageId=(InternetId $mail);subject=[string]$mail.Subject;senderEmail=(Sender-Smtp $mail);body=$body;attachments=$attachments;modified=$mail.LastModificationTime.ToUniversalTime().ToString('o');source=[string]$mail.Parent.FolderPath}
  if($q.includeFolders -eq $true){$result.folders=@(Walk $root 'Liberdade195')}
  Emit $result
 }elseif($q.action -eq 'move-batch'){
  if($q.confirmed -ne $true){throw 'Falta confirmar o movimento.'}
  $expected=@($q.messages);if($expected.Count -lt 2 -or $expected.Count -gt 100){throw 'Selecione entre 2 e 100 emails.'}
  $wanted=@{};foreach($e in $expected){if(-not $e.internetMessageId -or $wanted.ContainsKey([string]$e.internetMessageId)){throw 'Identificação repetida ou inválida na seleção.'};$wanted[[string]$e.internetMessageId]=$e}
  $ex=$ol.ActiveExplorer();if(-not $ex){throw 'Abra a lista de emails no Outlook clássico.'}
  $selection=Archive-Selection $ex
  if($q.conversation){
   $currentIds=@();for($si=1;$si -le $selection.Count;$si++){$currentIds += [string]$selection.Item($si).EntryID}
   $expectedIds=if($q.conversation.selectedIds){@($q.conversation.selectedIds)}else{@([string]$q.conversation.seedId)}
   if($currentIds.Count -ne $expectedIds.Count -or @(Compare-Object $currentIds $expectedIds).Count -gt 0){throw 'A seleção mudou. Volte a incluir a conversa.'}
   if($q.conversation.seedMid){$seed=$ns.GetItemFromID($q.conversation.seedId,$root.StoreID);if((InternetId $seed) -cne [string]$q.conversation.seedMid -or [string]$seed.ConversationID -ne [string]$q.conversation.conversationId -or $seed.Parent.StoreID -ne $root.StoreID){throw 'O email inicial e a conversa mudaram.'}}
   $selection=New-Object System.Collections.ArrayList
   foreach($e in $expected){
    $item=$ns.GetItemFromID($e.entryId,$root.StoreID)
    if([string]$item.ConversationID -ne [string]$q.conversation.conversationId -or $item.LastModificationTime.ToUniversalTime().ToString('o') -ne [string]$e.modified){throw 'A conversa mudou. Volte a incluir a conversa.'}
    $null=$selection.Add($item)
   }
  }
  if($selection.Count -ne $expected.Count){throw 'A seleção mudou. Atualize a seleção antes de confirmar.'}
  Progress 'validating' 0 $expected.Count
  $snapshot=@();$seen=@{}
  # Capture and validate EVERY item before creating a folder or moving anything.
  # Never enumerate the live Selection collection while moving its items.
  for($i=1;$i -le $selection.Count;$i++){
   $m=if($q.conversation){$selection[$i-1]}else{$selection.Item($i)}
   if(-not (Is-ArchiveItem $m) -or $m.Sent -ne $true){throw 'A seleção contém um rascunho ou um item que não é um email.'}
   if($m.Parent.StoreID -ne $root.StoreID){throw 'Todos os emails têm de pertencer à conta de Liberdade195.'}
   $mid=InternetId $m
   if(-not $wanted.ContainsKey($mid) -or $seen.ContainsKey($mid) -or [string]$m.Subject -cne [string]$wanted[$mid].subject){throw 'A seleção mudou. Atualize a seleção antes de confirmar.'}
   $seen[$mid]=$true
   $snapshot += [pscustomobject]@{mail=$m;id=[string]$m.EntryID;mid=$mid;subject=[string]$m.Subject;modified=$m.LastModificationTime.ToUniversalTime().ToString('o')}
   Progress 'validating' $snapshot.Count $expected.Count
  }
  Progress 'validating' $snapshot.Count $expected.Count
  if($snapshot.Count -ne $expected.Count){throw 'Não foi possível validar todos os emails.'}
  $target=$ns.GetFolderFromID($q.targetId,$root.StoreID)
  if(-not (Descendant $target $root)){throw 'O destino tem de pertencer a Liberdade195.'}
  if($timings){$timings.validationMs=$clock.ElapsedMilliseconds}
  $created=$false
  if($q.newName){
   $name=[string]$q.newName
   if($name.Length -gt 100 -or $name -match '[\\/\x00-\x1f]' -or $name.Trim() -ne $name -or $name -in @('.','..')){throw 'Nome de pasta inválido.'}
   $child=$null;foreach($f in $target.Folders){if($f.Name -ieq $name){$child=$f;break}}
   if(-not $child){$step=[Diagnostics.Stopwatch]::StartNew();$child=$target.Folders.Add($name);$timings.folderMs+=$step.ElapsedMilliseconds;$created=$true};$target=$child
  }
  Journal @{kind='prepared';count=$snapshot.Count}
  Progress 'moving' 0 $snapshot.Count
  $results=@();$movedCount=0;$skippedCount=0;$failedCount=0;$readWarnings=0
  foreach($entry in $snapshot){
   try{
    $m=$entry.mail
    if(-not (Descendant $target $root)){throw 'A pasta de destino mudou.'}
    if($m.EntryID -ne $entry.id -or (InternetId $m) -cne $entry.mid -or $m.Parent.StoreID -ne $root.StoreID -or $m.LastModificationTime.ToUniversalTime().ToString('o') -ne $entry.modified){throw 'O email foi alterado depois da confirmação.'}
    if($m.Parent.EntryID -eq $target.EntryID){if(-not (Mark-Read $m)){$readWarnings++};$skippedCount++;$results += @{subject=$entry.subject;status='alreadyThere'};Progress 'moving' $results.Count $snapshot.Count;continue}
    $before=Capture-Source $m;Journal (@{kind='pending';item=$before});$step=[Diagnostics.Stopwatch]::StartNew();try{$moved=$m.Move($target)}finally{if($timings){$timings.moveMs+=$step.ElapsedMilliseconds}};$movedCount++;if(-not (Mark-Read $moved)){$readWarnings++};$undo=Record-Moved $before $moved;$results += @{subject=$entry.subject;status='moved';undo=$undo}
   }catch{$failedCount++;$results += @{subject=$entry.subject;status='failed';error=$_.Exception.Message}}
   Progress 'moving' $results.Count $snapshot.Count
  }
  Emit @{ok=($failedCount -eq 0);batch=$true;count=$snapshot.Count;readWarnings=$readWarnings;moved=$movedCount;skipped=$skippedCount;failed=$failedCount;results=$results;path=[string]$target.FolderPath;created=$created;targetId=[string]$target.EntryID;storeId=[string]$target.StoreID}
 }elseif($q.action -eq 'move'){
  if($q.confirmed -ne $true){throw 'Falta confirmar o movimento.'}
  $mail=$ns.GetItemFromID($q.entryId,$q.storeId);Check-Mail $mail
  if($mail.Parent.StoreID -ne $root.StoreID){throw 'Caixa de correio incorreta.'}
  if($mail.LastModificationTime.ToUniversalTime().ToString('o') -ne $q.modified){throw 'O email foi alterado. Peça uma nova sugestão antes de mover.'}
  $target=$ns.GetFolderFromID($q.targetId,$root.StoreID)
  if(-not (Descendant $target $root)){throw 'O destino tem de pertencer a Liberdade195.'}
  if($timings){$timings.validationMs=$clock.ElapsedMilliseconds}
  $created=$false
  if($q.newName){
   $name=[string]$q.newName
   if($name.Length -gt 100 -or $name -match '[\\/\x00-\x1f]' -or $name.Trim() -ne $name -or $name -in @('.','..')){throw 'Nome de pasta inválido.'}
   $child=$null;foreach($f in $target.Folders){if($f.Name -ieq $name){$child=$f;break}}
   if(-not $child){$step=[Diagnostics.Stopwatch]::StartNew();$child=$target.Folders.Add($name);$timings.folderMs+=$step.ElapsedMilliseconds;$created=$true};$target=$child
  }
  if($mail.Parent.EntryID -eq $target.EntryID){Emit @{ok=$true;alreadyThere=$true;readWarnings=$(if(Mark-Read $mail){0}else{1});path=[string]$target.FolderPath};exit}
  $before=Capture-Source $mail;Journal @{kind='prepared';count=1};Journal @{kind='pending';item=$before};Progress 'moving' 0 1
  try{$step=[Diagnostics.Stopwatch]::StartNew();try{$moved=$mail.Move($target)}finally{if($timings){$timings.moveMs+=$step.ElapsedMilliseconds}}}catch{if($created){throw ('A pasta foi criada, mas o email não foi movido: '+$_.Exception.Message)};throw}
  $readWarnings=if(Mark-Read $moved){0}else{1};$undo=Record-Moved $before $moved;Progress 'moving' 1 1
  Emit @{ok=$true;undo=$undo;readWarnings=$readWarnings;path=[string]$target.FolderPath;entryId=[string]$moved.EntryID;created=$created;targetId=[string]$target.EntryID;storeId=[string]$target.StoreID}
 }else{throw 'Operação desconhecida.'}
}catch{Emit @{error=$_.Exception.Message};exit 1}


