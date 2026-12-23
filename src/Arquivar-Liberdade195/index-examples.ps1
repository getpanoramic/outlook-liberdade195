function Index-ArchiveExamples {
 $samples=New-Object System.Collections.ArrayList;$errors=New-Object System.Collections.ArrayList;$folders=@($q.folders);if($folders.Count -gt 1000){throw 'Demasiadas pastas para indexar.'};$max=6000;$perFolder=24;$truncated=$false;$done=0
 foreach($entry in $folders){
  if($samples.Count -ge $max){$truncated=$true;break}
  try{
   $folder=$ns.GetFolderFromID($entry.id,$root.StoreID);if(-not (Descendant $folder $root)){throw 'Pasta fora do arquivo da obra.'}
   $table=$folder.GetTable();$table.Sort('LastModificationTime',$true)
   $smtp='http://schemas.microsoft.com/mapi/proptag/0x5D01001F';$sender='http://schemas.microsoft.com/mapi/proptag/0x0C1F001F';$flags='http://schemas.microsoft.com/mapi/proptag/0x0E070003';$null=$table.Columns.Add($smtp);$null=$table.Columns.Add($sender);$null=$table.Columns.Add($flags)
   $count=0
   while(-not $table.EndOfTable -and $count -lt $perFolder -and $samples.Count -lt $max){
    $row=$table.GetNextRow();$class=[string]$row.Item('MessageClass');if($class -notlike 'IPM.Note*' -and $class -notlike 'IPM.Schedule.Meeting.*'){continue};if(([int]$row.Item($flags) -band 8) -ne 0){continue}
    $address='';try{$address=[string]$row.Item($smtp)}catch{};if($address -notlike '*@*'){try{$address=[string]$row.Item($sender)}catch{}};if($address -notlike '*@*'){$address=''}
    $subject=[string]$row.Item('Subject');if(-not $subject){continue};$null=$samples.Add(@{subject=$subject;senderEmail=$address.ToLowerInvariant();path=[string]$entry.path});$count++
   }
   if(-not $table.EndOfTable){$truncated=$true}
  }catch{$null=$errors.Add([string]$entry.path)}
  $done++;Progress 'indexing' $done $folders.Count
 }
 return @{samples=@($samples.ToArray());folders=$done;requestedFolders=$folders.Count;errors=@($errors.ToArray());truncated=$truncated;perFolder=$perFolder}
}
