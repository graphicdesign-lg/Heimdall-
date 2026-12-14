function Get-HeimdallAudit([string]$LogFolder, [string]$RequestsPath) {
    Require-HeimdallUser -Admin
    $unreadable = 0
    $warnings = @()
    try { $requests = @(Read-HeimdallRequestList $RequestsPath) }
    catch {
        $requests = @()
        $warnings += 'Request history could not be read.'
    }
    $entries = @(
        foreach ($source in @(
            @{File='writes.jsonl'; Category='Stock'; Action='Operation'}
            @{File='accounts.jsonl'; Category='Accounts'; Action='Event'}
        )) {
            $path = Join-Path $LogFolder $source.File
            if (-not [IO.File]::Exists($path)) { continue }
            foreach ($line in [IO.File]::ReadLines($path)) {
                if (-not $line.Trim()) { continue }
                try {
                    $record = ConvertFrom-Json -InputObject $line -ErrorAction Stop
                    $fields = @{}
                    foreach ($prop in $record.PSObject.Properties) { $fields[$prop.Name] = $prop.Value }
                    $action = [string]$fields[$source.Action]
                    $time = [string]$fields['Time']
                    if (-not $action -or $time -notmatch '^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}') { throw 'Invalid audit entry.' }
                    $actor = if ($fields['Actor']) { [string]$fields['Actor'] } else { [string]$fields['User'] }
                    $details = @(
                        if ($fields['Account']) { "Account: $($fields['Account'])" }
                        if ($fields['Role']) { "Role: $($fields['Role'])" }
                        if ($fields['TargetRole']) { "New role: $($fields['TargetRole'])" }
                        if ($fields['Workbook']) { "Workbook: $($fields['Workbook'])" }
                        if ($fields.ContainsKey('Rows')) { "Rows: $($fields['Rows'])" }
                        $fields['Details']
                        if ($fields['Machine']) { "Computer: $($fields['Machine'])" }
                    ) | Where-Object { $_ }
                    [pscustomobject]@{
                        Time=$time; Category=$source.Category; Action=$action; Actor=$actor; Tracker=[string]$fields['Tracker']
                        Details=($details -join [Environment]::NewLine)
                    }
                } catch { $unreadable++ }
            }
        }
        foreach ($row in $requests) {
            $subject = @(
                "Title or item: $($row.Item)"
                "Requested by: $($row.Requester)"
                if ($null -ne $row.Quantity) { "Quantity: $($row.Quantity)" }
                if ($row.Notes) { "Notes: $($row.Notes)" }
                "Request ID: $($row.Id)"
            ) -join [Environment]::NewLine
            [pscustomobject]@{
                Time="$($row.RecordedOn):00 SAST"; Category='Requests'; Action="$($row.Kind) submitted"
                Actor=$row.RecordedBy; Tracker=$row.Tracker; Details=$subject
            }
            if ($row.ResolvedOn) {
                [pscustomobject]@{
                    Time="$($row.ResolvedOn):00 SAST"; Category='Requests'; Action="$($row.Kind) $($row.Status.ToLowerInvariant())"
                    Actor=$row.ResolvedBy; Tracker=$row.Tracker; Details=$subject
                }
            }
        }
    )
    if ($unreadable) { $warnings += "$unreadable unreadable log lines skipped." }
    [pscustomobject]@{ Entries=@($entries | Sort-Object Time -Descending); Warnings=$warnings }
}

function Get-HeimdallAttention([object[]]$Requests, $Snapshot, [string]$Tracker) {
    Require-HeimdallUser -Admin
    foreach ($row in ($Requests | Where-Object Status -EQ 'Open' | Sort-Object RecordedOn)) {
        $summary = if ($row.Kind -eq 'Suggestion') { "$($row.Requester) suggested $($row.Item)" }
            else { "$($row.Requester) requested $($row.Quantity) x $($row.Item)" }
        [pscustomobject]@{
            Type="Review $($row.Kind.ToLowerInvariant())"; Tracker=$row.Tracker; Summary=$summary
            Destination='Requests'; Target=$row.Id; Button='Review submission'
        }
    }
    if ($null -eq $Snapshot) { return }
    foreach ($item in ($Snapshot.Inventory | Where-Object Flag -EQ 'Check' | Sort-Object Item)) {
        [pscustomobject]@{
            Type='Check stock'; Tracker=$Tracker; Summary="$($item.Item): $($item.Status)"
            Destination='Stock'; Target=$item.Item; Button='Open stock item'
        }
    }
    foreach ($item in ($Snapshot.Inventory | Where-Object { $_.Flag -eq 'Reorder' -and -not $_.Ordered } | Sort-Object OnHand,Item)) {
        [pscustomobject]@{
            Type=$(if ($item.OnHand -eq 0) { 'Out of stock' } else { 'Reorder' })
            Tracker=$Tracker; Summary="$($item.Item): $($item.OnHand) $($item.Unit) on hand"
            Destination='Stock'; Target=$item.Item; Button='Open stock item'
        }
    }
    if ($Snapshot.ActivityError -or $Snapshot.UnmatchedUsage -gt 0) {
        $summary = if ($Snapshot.ActivityError) { 'Heimdall could not read the usage history.' }
            else { "$($Snapshot.UnmatchedUsage) usage entries could not be matched to a stock item." }
        [pscustomobject]@{
            Type='Check workbook'; Tracker=$Tracker; Summary=$summary
            Destination='Health'; Target=''; Button='Scan workbook'
        }
    }
}

function Get-HeimdallAttentionActivity([object[]]$Entries, [datetime]$Today) {
    Require-HeimdallUser -Admin
    $since = $Today.Date.AddDays(-6).ToString('yyyy-MM-dd')
    $until = $Today.Date.AddDays(1).ToString('yyyy-MM-dd')
    $Entries | Where-Object {
        $_.Time -ge $since -and $_.Time -lt $until -and
        $_.Action -notin @('Sign in','Sign out','Sign-in failed','Remembered sign-in')
    } | Select-Object -First 8
}
