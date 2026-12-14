function New-HeimdallRequest([string]$Requester, [string]$Tracker, [string]$Item, [string]$Quantity,
    [string]$Notes, [string]$Id = [guid]::NewGuid().ToString('N')) {
    $Requester = $Requester.Trim()
    $Item = $Item.Trim()
    $Notes = $Notes.Trim()
    if ($Requester.Length -lt 1 -or $Requester.Length -gt 80 -or $Requester -match '[\r\n]') { throw 'Enter a name up to 80 characters.' }
    if ($Tracker -cnotin @('Consumables','Stationery')) { throw 'Choose Consumables or Stationery.' }
    if ($Item.Length -lt 1 -or $Item.Length -gt 160 -or $Item -match '[\r\n]') { throw 'Enter an item name up to 160 characters.' }
    if ($Notes.Length -gt 500) { throw 'Keep the notes under 501 characters.' }
    if ($Id -cnotmatch '\A[0-9a-f]{32}\z') { throw 'This file has an invalid request ID.' }
    [pscustomobject]@{
        Id=$Id; Kind='Request'; Requester=$Requester; Tracker=$Tracker; Item=$Item
        Quantity=(Read-Quantity $Quantity $Tracker); Notes=$Notes
    }
}

function Read-HeimdallRequestFile([string]$Path) {
    $file = [IO.FileInfo]::new($Path)
    if ($file.Length -gt 16384) { throw 'This file is too large to be a Heimdall request.' }
    try { $data = [IO.File]::ReadAllText($Path) | ConvertFrom-Json }
    catch { throw 'Choose the JSON file downloaded from the Heimdall stock request form.' }
    if ($null -eq $data -or $data -is [array] -or $null -eq $data.PSObject.Properties['Format'] -or
        $data.Format -cne 'heimdall-stock-request-v1') { throw 'This is not a Heimdall stock request file.' }
    foreach ($field in @('Requester','Tracker','Item','Quantity','Notes','Id')) {
        if ($null -eq $data.PSObject.Properties[$field] -or $data.$field -isnot [string]) {
            throw "The request file is missing a valid $field field."
        }
    }
    New-HeimdallRequest $data.Requester $data.Tracker $data.Item $data.Quantity $data.Notes $data.Id
}

function New-HeimdallSuggestion([string]$Tracker, [string]$Title, [string]$Notes) {
    Require-HeimdallUser
    $Title = $Title.Trim()
    $Notes = $Notes.Trim()
    if ($Tracker -cnotin @('Consumables','Stationery')) { throw 'Choose Consumables or Stationery.' }
    if ($Title.Length -lt 1 -or $Title.Length -gt 160 -or $Title -match '[\r\n]') { throw 'Enter a suggestion title up to 160 characters.' }
    if ($Notes.Length -lt 1 -or $Notes.Length -gt 500) { throw 'Describe your suggestion in up to 500 characters.' }
    [pscustomobject]@{
        Id=[guid]::NewGuid().ToString('N'); Kind='Suggestion'; Requester=$script:HeimdallSession.Name
        Tracker=$Tracker; Item=$Title; Quantity=$null; Notes=$Notes
    }
}

function Read-HeimdallRequestList([string]$Path) {
    Require-HeimdallUser
    if (-not [IO.File]::Exists($Path)) { return }
    $store = [IO.File]::ReadAllText($Path) | ConvertFrom-Json
    if ($store.Version -ne 1 -or $null -eq $store.Requests) { throw 'The Heimdall request list could not be read.' }
    foreach ($row in $store.Requests) {
        if ($null -eq $row.PSObject.Properties['Kind']) { $row | Add-Member -NotePropertyName Kind -NotePropertyValue 'Request' }
        $row
    }
}

function Get-HeimdallRequests([string]$Path) {
    $rows = @(Read-HeimdallRequestList $Path)
    if (Test-HeimdallRequestOnly) { $rows | Where-Object RecordedBy -IEQ $script:HeimdallSession.Name }
    else { $rows }
}

function Save-HeimdallRequestList([string]$Path, [object[]]$Requests) {
    Save-LocalSetting (Split-Path -Parent $Path) (Split-Path -Leaf $Path) (
        @{Version=1; Requests=$Requests} | ConvertTo-Json -Depth 4)
}

function Add-HeimdallRequest([string]$Path, $Request) {
    Require-HeimdallUser
    $requests = @(Read-HeimdallRequestList $Path)
    if (@($requests | Where-Object Id -CEQ $Request.Id).Count) { throw 'This request is already in the list.' }
    $new = $Request | Select-Object Id,Kind,Requester,Tracker,Item,Quantity,Notes
    if ((Test-HeimdallRequestOnly) -or $new.Kind -eq 'Suggestion') { $new.Requester = $script:HeimdallSession.Name }
    $new | Add-Member -NotePropertyMembers @{
        Status='Open'; RecordedBy=$script:HeimdallSession.Name; RecordedOn=(Get-LocalTime).ToString('yyyy-MM-dd HH:mm')
        ResolvedBy=''; ResolvedOn=''
    }
    Save-HeimdallRequestList $Path @($requests + $new)
}

function Set-HeimdallRequestStatus([string]$Path, [string]$Id, [ValidateSet('Fulfilled','Accepted','Declined')][string]$Status) {
    Require-HeimdallStockOperator
    $requests = @(Read-HeimdallRequestList $Path)
    $request = $requests | Where-Object Id -CEQ $Id | Select-Object -First 1
    if ($null -eq $request -or $request.Status -ne 'Open') { throw 'Select an open request.' }
    if ($request.Kind -eq 'Suggestion') {
        Require-HeimdallUser -Admin
        if ($Status -eq 'Fulfilled') { throw 'Accept or decline a suggestion.' }
    } elseif ($Status -eq 'Accepted') { throw 'Fulfil or decline a stock request.' }
    $request.Status = $Status
    $request.ResolvedBy = $script:HeimdallSession.Name
    $request.ResolvedOn = (Get-LocalTime).ToString('yyyy-MM-dd HH:mm')
    Save-HeimdallRequestList $Path $requests
}
