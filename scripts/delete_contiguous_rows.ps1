function Remove-ContiguousRows($sheet,$rows){
    $ordered=@($rows | Sort-Object -Descending -Unique)
    if($ordered.Count -eq 0){return}
    $high=[int]$ordered[0];$low=$high
    for($i=1;$i -lt $ordered.Count;$i++){
        $row=[int]$ordered[$i]
        if($row -eq $low-1){$low=$row;continue}
        $sheet.Range(('{0}:{1}' -f $low,$high)).EntireRow.Delete()|Out-Null
        $high=$row;$low=$row
    }
    $sheet.Range(('{0}:{1}' -f $low,$high)).EntireRow.Delete()|Out-Null
}
