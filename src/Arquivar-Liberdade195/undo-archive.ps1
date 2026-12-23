function Undo-Archive {
 if($q.confirmed -ne $true){throw 'Confirme a reposição dos emails.'}
 $records=@($q.records);if($records.Count -lt 1 -or $records.Count -gt 100){throw 'Histórico inválido.'}
 $snapshot=@();$seen=@{};Progress 'validating' 0 $records.Count
 foreach($record in $records){
  if($record.storeId -ne $root.StoreID -or $seen.ContainsKey([string]$record.entryId)){throw 'Conta ou identificação incorreta no histórico.'};$seen[[string]$record.entryId]=$true
  $mail=$ns.GetItemFromID($record.entryId,$root.StoreID)
  if(-not (Is-ArchiveItem $mail) -or -not $mail.Sent -or (InternetId $mail) -cne [string]$record.mid -or [string]$mail.Subject -cne [string]$record.subject -or $mail.Parent.EntryID -ne $record.targetId -or $mail.LastModificationTime.ToUniversalTime().ToString('o') -ne $record.modified){throw 'Um email foi alterado ou movido desde o arquivo. Não foi reposto nenhum email.'}
  $source=$ns.GetFolderFromID($record.sourceId,$root.StoreID);if($source.StoreID -ne $root.StoreID){throw 'A pasta original já não está disponível nesta conta.'}
  $snapshot+=@{mail=$mail;source=$source;record=$record}
 }
 if($timings){$timings.validationMs=$clock.ElapsedMilliseconds}
 Progress 'restoring' 0 $snapshot.Count;$results=@();$restored=0;$failed=0;$readWarnings=0
 foreach($entry in $snapshot){
  try{
   $mail=$entry.mail;$record=$entry.record
   if($mail.Parent.EntryID -ne $record.targetId -or (InternetId $mail) -cne $record.mid -or $mail.LastModificationTime.ToUniversalTime().ToString('o') -ne $record.modified){throw 'O email mudou durante a reposição.'}
   Journal @{kind='undo-pending';entryId=$record.entryId}
   $step=[Diagnostics.Stopwatch]::StartNew();try{$back=$mail.Move($entry.source)}finally{if($timings){$timings.moveMs+=$step.ElapsedMilliseconds}};$restored++
   try{if([bool]$back.UnRead -ne [bool]$record.wasUnread){$back.UnRead=[bool]$record.wasUnread;$back.Save()}}catch{$readWarnings++}
   $event=@{kind='undone';entryId=$record.entryId;restoredId=[string]$back.EntryID};try{Journal $event}catch{$event.journalWarning=$true}
   $results+=@{subject=$record.subject;status='restored';undo=$event}
  }catch{$failed++;$results+=@{subject=$entry.record.subject;status='failed';error=$_.Exception.Message}}
  Progress 'restoring' $results.Count $snapshot.Count
 }
 return @{ok=($failed -eq 0);restored=$restored;failed=$failed;readWarnings=$readWarnings;results=$results}
}
