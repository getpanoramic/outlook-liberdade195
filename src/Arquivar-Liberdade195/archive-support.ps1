function Progress($phase,$done,$total){
 if(-not $q.progressFile){return}
 try{$file=[IO.Path]::GetFullPath([string]$q.progressFile);$allowed=[IO.Path]::GetDirectoryName([IO.Path]::GetFullPath($RequestFile)).TrimEnd('\')+'\';if(-not $file.StartsWith($allowed,[StringComparison]::OrdinalIgnoreCase) -or -not $file.EndsWith('.progress.json')){return};$json=@{phase=$phase;done=$done;total=$total}|ConvertTo-Json -Compress;$temporary=$file+'.tmp';[IO.File]::WriteAllText($temporary,$json,(New-Object Text.UTF8Encoding($false)));if([IO.File]::Exists($file)){[IO.File]::Replace($temporary,$file,$null)}else{[IO.File]::Move($temporary,$file)}}catch{}
}
function Journal($event){
 if(-not $q.journalFile){return}
 $file=[IO.Path]::GetFullPath([string]$q.journalFile);$allowed=[IO.Path]::GetDirectoryName([IO.Path]::GetFullPath($RequestFile)).TrimEnd('\')+'\'
 if(-not $file.StartsWith($allowed,[StringComparison]::OrdinalIgnoreCase) -or -not $file.EndsWith('.journal.jsonl')){throw 'Ficheiro de histórico inválido.'}
 $step=[Diagnostics.Stopwatch]::StartNew();[IO.File]::AppendAllText($file,(($event|ConvertTo-Json -Depth 8 -Compress)+[Environment]::NewLine),(New-Object Text.UTF8Encoding($false)));if($timings){$timings.journalMs+=$step.ElapsedMilliseconds}
}
function Capture-Source($mail){return @{sourceId=[string]$mail.Parent.EntryID;sourcePath=[string]$mail.Parent.FolderPath;oldId=[string]$mail.EntryID;mid=(InternetId $mail);subject=[string]$mail.Subject;wasUnread=[bool]$mail.UnRead;storeId=[string]$mail.Parent.StoreID}}
function Record-Moved($before,$moved){$record=@{};foreach($key in $before.Keys){$record[$key]=$before[$key]};try{$record.kind='moved';$record.entryId=[string]$moved.EntryID;$record.targetId=[string]$moved.Parent.EntryID;$record.modified=$moved.LastModificationTime.ToUniversalTime().ToString('o')}catch{$record.kind='untracked';$record.captureWarning=$true};try{Journal $record}catch{$record.journalWarning=$true};return $record}
