. (Join-Path $PSScriptRoot 'Heimdall.Auth.ps1')
. (Join-Path $PSScriptRoot 'Heimdall.Requests.ps1')
. (Join-Path $PSScriptRoot 'Heimdall.Audit.ps1')

function Enter-HeimdallInstance([string]$Name = 'Local\VonD.Heimdall.Desktop') {
    $mutex = [Threading.Mutex]::new($false, $Name)
    try {
        $acquired = $mutex.WaitOne(0)
    } catch [Threading.AbandonedMutexException] {
        $acquired = $true
    } catch {
        $mutex.Dispose()
        throw
    }
    if ($acquired) { return $mutex }
    $mutex.Dispose()
    return $null
}

function Normalize-Name([string]$Name) {
    return (($Name.Trim() -replace '\s+', ' ').ToLowerInvariant())
}

function Get-WorkbookAliases($Book) {
    $aliases = @{}
    try { $sheet = $Book.Worksheets.Item('Aliases') } catch { return $aliases }
    $end = $sheet.UsedRange.Row + $sheet.UsedRange.Rows.Count - 1
    if ($end -lt 2) { return $aliases }
    $rows = $sheet.Range("A2:B$end").Value2
    for ($row = 1; $row -le $rows.GetLength(0); $row++) {
        $term = Normalize-Name ([string]$rows[$row, 1])
        $target = Normalize-Name ([string]$rows[$row, 2])
        if ($term -and $target) {
            if ($aliases.ContainsKey($term) -and $aliases[$term] -cne $target) {
                throw "The Aliases sheet has more than one target for '$term'."
            }
            $aliases[$term] = $target
        }
    }
    return $aliases
}

function Get-UsageAliasDefaults([object[]]$Inventory, [string]$Tracker) {
    $result = @{}
    if ($Tracker -eq 'Consumables') {
        $milk = @($Inventory | Where-Object { (Normalize-Name $_.Item) -in @('milk 1 litre','milk') })
        if ($milk.Count -eq 1) {
            foreach ($name in @('milk','milks','milk 1 litre')) { $result[$name] = Normalize-Name $milk[0].Item }
        }
        if (@($Inventory | Where-Object { (Normalize-Name $_.Item) -eq 'sugar 2kg' }).Count -eq 1) {
            $result.sugar = 'sugar 2kg'
            $result['sugar 2 kg'] = 'sugar 2kg'
        }
    }
    return $result
}

function Initialize-WorkbookAliases([string]$Path, [string]$Tracker) {
    Require-HeimdallUser -Admin
    Invoke-Workbook $Path $true {
        param($book)
        try { $existing = $book.Worksheets.Item('Aliases') } catch { $existing = $null }
        if ($null -ne $existing) { throw 'The Aliases sheet already exists. Open it in Excel to edit its entries.' }
        $inventory = @(Get-Inventory $book $Tracker)
        $aliases = Get-UsageAliasDefaults $inventory $Tracker
        Save-WorkbookBackup $book $Path
        $active = $book.ActiveSheet
        $sheet = $book.Worksheets.Add([Type]::Missing, $book.Worksheets.Item($book.Worksheets.Count))
        $sheet.Name = 'Aliases'
        $sheet.Range('A1').Value2 = 'Shortcut'
        $sheet.Range('B1').Value2 = 'Stock item'
        $sheet.Range('A1:B1').Font.Bold = $true
        $sheet.Range('A:B').ColumnWidth = 37
        $row = 2
        foreach ($key in ($aliases.Keys | Sort-Object)) {
            $item = $inventory | Where-Object { (Normalize-Name $_.Item) -eq $aliases[$key] } | Select-Object -First 1
            Set-LiteralText $sheet.Cells.Item($row,1) $key
            Set-LiteralText $sheet.Cells.Item($row,2) $item.Item
            $row++
        }
        [void]$active.Activate()
        Save-HeimdallWorkbook $book $Path $Tracker 'Set up aliases' 1
    }
}

function Get-NameDistance([string]$Left, [string]$Right) {
    $previous = [int[]](0..$Right.Length)
    $current = [int[]]::new($Right.Length + 1)
    for ($i = 1; $i -le $Left.Length; $i++) {
        $current[0] = $i
        for ($j = 1; $j -le $Right.Length; $j++) {
            $cost = [int]($Left[$i-1] -cne $Right[$j-1])
            $current[$j] = [math]::Min([math]::Min($current[$j-1]+1,$previous[$j]+1),$previous[$j-1]+$cost)
        }
        $swap = $previous
        $previous = $current
        $current = $swap
    }
    return $previous[$Right.Length]
}

function Convert-Usage([string]$Message, [object[]]$Inventory, [string]$Tracker = 'Consumables', [hashtable]$Aliases = @{}) {
    $entry = [regex]::Match($Message.Trim(), '^(?<person>.+?)\s+took\s+(?<items>.+?)\s*[.!]?$', 'IgnoreCase')
    if (-not $entry.Success) { throw 'Use the format: name took quantity item.' }
    $person = $entry.Groups['person'].Value.Trim()
    $units = @('','one','two','three','four','five','six','seven','eight','nine','ten','eleven','twelve','thirteen','fourteen',
        'fifteen','sixteen','seventeen','eighteen','nineteen')
    $tens = @('','','twenty','thirty','forty','fifty','sixty','seventy','eighty','ninety')
    $numbers = @{ a=1; an=1; 'a dozen'=12; 'one dozen'=12; dozen=12 }
    for ($i=1; $i -lt $units.Count; $i++) { $numbers[$units[$i]] = $i }
    for ($i=2; $i -lt $tens.Count; $i++) {
        $numbers[$tens[$i]] = 10*$i
        for ($j=1; $j -lt 10; $j++) {
            $numbers["$($tens[$i]) $($units[$j])"] = 10*$i+$j
            $numbers["$($tens[$i])-$($units[$j])"] = 10*$i+$j
        }
    }
    $numbers['half'] = 0.5
    $numbers['a half'] = 0.5
    $numberPattern = '[0-9]+(?:[.,][0-9]+)?|[.,][0-9]+|' + (($numbers.Keys | Sort-Object Length -Descending | ForEach-Object { [regex]::Escape($_) }) -join '|')
    # Split only before another quantity so item names can include "and".
    $separator = "(?:\s*(?:(?<![0-9]),|,(?![0-9]))\s*(?:and\s+)?|\s+and\s+)(?=(?:$numberPattern)(?:[x\u00d7]\s*|\s+))"
    $items = [regex]::Split($entry.Groups['items'].Value, $separator, 'IgnoreCase')
    $parsed = [ordered]@{}
    foreach ($item in $items) {
        $line = [regex]::Match($item.Trim(), "^(?<qty>$numberPattern)(?:[x\u00d7]\s*|\s+[x\u00d7]\s+|\s+)(?<item>.+)$", 'IgnoreCase')
        $quantity = 1.0
        $requested = $item.Trim()
        if ($line.Success) {
            $quantityText = $line.Groups['qty'].Value.ToLowerInvariant()
            if ($numbers.ContainsKey($quantityText)) { $quantityText = [string]$numbers[$quantityText] }
            if ($quantityText -match '^\d+,\d+$') { $quantityText = $quantityText.Replace(',', '.') }
            $quantity = Read-Quantity $quantityText $Tracker
            $requested = $line.Groups['item'].Value.Trim()
        }
        $key = Normalize-Name $requested
        $exact = @($Inventory | Where-Object { (Normalize-Name $_.Item) -eq $key })
        if ($exact.Count -eq 0 -and $Aliases.ContainsKey($key)) {
            $target = $Aliases[$key]
            $exact = @($Inventory | Where-Object { (Normalize-Name $_.Item) -eq $target })
            if ($exact.Count -eq 0) { throw "Alias '$requested' points to '$target', which is missing from Stock Overview." }
        }
        if ($exact.Count -eq 0) {
            $exact = @($Inventory | Where-Object { (Normalize-Name $_.Item).StartsWith($key + ' ') })
        }
        if ($exact.Count -eq 0) {
            $nearby = @(foreach ($candidate in $Inventory) {
                $label = Normalize-Name $candidate.Item
                if ($label.Length -gt 100 -or $key.Length -gt 100 -or $key.Length -lt 3) { continue }
                $prefix = $label.Substring(0, [math]::Min($label.Length,$key.Length))
                $distance = [math]::Min((Get-NameDistance $key $label),(Get-NameDistance $key $prefix)+1)
                $firstWord = ($label -split ' ', 2)[0]
                $distance = [math]::Min($distance,(Get-NameDistance $key $firstWord)+1)
                if ($distance -le 2) { [pscustomobject]@{Item=$candidate.Item; Distance=$distance} }
            })
            $suggestions = @($nearby | Sort-Object Distance, Item | Select-Object -First 3 -ExpandProperty Item)
            if ($suggestions.Count) { throw "No match for '$requested'. Did you mean $($suggestions -join ' or ')? Use the exact item name." }
            throw "No item in $Tracker matches '$requested'. Search the stock list for its name."
        }
        if ($exact.Count -gt 1) { throw "'$requested' matches several items. Use an exact name: $($exact.Item -join ', ')." }
        $stock = $exact[0]
        if ([string]::IsNullOrWhiteSpace($stock.Unit)) {
            throw "Set a unit for '$($stock.Item)' in Stock Overview, then preview again."
        }
        if ($parsed.Contains($stock.Item)) {
            $parsed[$stock.Item].Quantity += $quantity
        } else {
            $parsed[$stock.Item] = [pscustomobject]@{
                Person = $person
                Item = $stock.Item
                Quantity = $quantity
                Unit = $stock.Unit
            }
        }
    }
    return $parsed.Values | ForEach-Object { $_ }
}

function Read-Quantity([string]$Text, [string]$Tracker, [switch]$AllowZero) {
    $quantity = 0.0
    $style = [Globalization.NumberStyles]::AllowDecimalPoint -bor [Globalization.NumberStyles]::AllowLeadingSign
    $Text = $Text.Trim()
    if ($Text -match '^[+-]?\d+,\d+$') { $Text = $Text.Replace(',', '.') }
    if (-not [double]::TryParse($Text, $style, [Globalization.CultureInfo]::CurrentCulture, [ref]$quantity) -and
        -not [double]::TryParse($Text, $style, [Globalization.CultureInfo]::InvariantCulture, [ref]$quantity)) {
        if ($AllowZero) { throw 'Enter a shelf count of zero or more.' }
        throw 'Enter a positive quantity.'
    }
    if ($quantity -lt 0 -or ($quantity -eq 0 -and -not $AllowZero) -or
        [double]::IsNaN($quantity) -or [double]::IsInfinity($quantity)) {
        if ($AllowZero) { throw 'Enter a shelf count of zero or more.' }
        throw 'Enter a positive quantity.'
    }
    if ($Tracker -eq 'Stationery' -and $quantity -ne [math]::Floor($quantity)) {
        throw 'Enter a whole-number quantity for stationery.'
    }
    return $quantity
}

function New-Stocktake([string]$Item, [string]$CountText, [string]$Reason, [object[]]$Inventory, [string]$Tracker) {
    $Reason = $Reason.Trim()
    if (-not $Reason) { throw 'Enter a reason for the stocktake.' }
    $stock = @($Inventory | Where-Object { $_.Item -ceq $Item })
    if ($stock.Count -ne 1) { throw 'Choose a unique stock item.' }
    if (-not $stock[0].Unit) { throw 'Set a unit in Stock Overview before counting this item.' }
    if ($stock[0].OnHand -isnot [double]) { throw 'Set up the opening stock and balance formula for this item first.' }
    $counted = Read-Quantity $CountText $Tracker -AllowZero
    [pscustomobject]@{
        Item = $stock[0].Item; RawItem = $stock[0].RawItem; Unit = $stock[0].Unit; Before = $stock[0].OnHand
        Counted = $counted; Adjustment = $counted - $stock[0].OnHand; Reason = $Reason
    }
}

function New-QuickUsage([string]$Person, [string]$QuantityText, [string]$Item, [object[]]$Inventory, [string]$Tracker) {
    $Person = $Person.Trim()
    if (-not $Person) { throw 'Enter who took the item.' }
    if (-not $Item) { throw 'Choose an item in Quick Entry.' }
    $stock = @($Inventory | Where-Object { $_.Item -ceq $Item })
    if ($stock.Count -ne 1) { throw 'Select a unique item from Stock on hand.' }
    if (-not $stock[0].Unit) { throw "Set a unit for '$Item' in Stock Overview, then preview again." }
    [pscustomobject]@{
        Person = $Person; Item = $stock[0].Item; Quantity = Read-Quantity $QuantityText $Tracker; Unit = $stock[0].Unit
    }
}

function Read-PurchaseAmount([string]$Text, [string]$Label) {
    $amount = [decimal]0
    $style = [Globalization.NumberStyles]::AllowDecimalPoint -bor [Globalization.NumberStyles]::AllowLeadingSign
    if ($Text.Trim() -match '^[+-]?\d+,\d+$') { $Text = $Text.Replace(',', '.') }
    if ((-not [decimal]::TryParse($Text.Trim(), $style, [Globalization.CultureInfo]::CurrentCulture, [ref]$amount) -and
        -not [decimal]::TryParse($Text.Trim(), $style, [Globalization.CultureInfo]::InvariantCulture, [ref]$amount)) -or $amount -lt 0) {
        throw "Enter $Label in rand, such as 16.50."
    }
    return $amount
}

function New-Receipt([string]$Item, [string]$QuantityText, [string]$Supplier, [string]$PriceText, [object[]]$Inventory, [string]$Tracker,
    [string]$Invoice = '', [string]$Paid = '', [string]$Buyer = '', [string]$Category = '', [string]$PackSize = '') {
    $Supplier = $Supplier.Trim()
    if (-not $Supplier) { throw 'Enter the supplier.' }
    if (-not $Item) { throw 'Choose an item to receive.' }
    $items = @($Inventory | Where-Object { $_.Item -ceq $Item })
    if ($items.Count -ne 1) { throw 'Choose a unique item from Stock Overview.' }
    if (-not $items[0].Unit) { throw "Set a unit for '$Item' in Stock Overview, then preview again." }
    $purchaseQuantity = Read-Quantity $QuantityText $Tracker
    $multiplier = if ($PackSize.Trim()) { Read-Quantity $PackSize $Tracker } else { 1.0 }
    $quantity = [decimal]$purchaseQuantity * [decimal]$multiplier
    $actualPaid = $Paid.Trim() -ne ''
    if ($actualPaid) {
        $total = Read-PurchaseAmount $Paid 'the total paid'
        if ($total -ne [math]::Round($total, 2)) { throw 'Enter the total paid to two decimal places.' }
        $price = $total / $quantity
    } else {
        $purchasePrice = Read-PurchaseAmount $PriceText 'the unit or pack cost'
        $total = [math]::Round(([decimal]$purchaseQuantity * $purchasePrice), 2, [MidpointRounding]::AwayFromZero)
        $price = $purchasePrice / [decimal]$multiplier
    }
    [pscustomobject]@{
        Item = $items[0].Item; Unit = $items[0].Unit; Quantity = $quantity; Supplier = $Supplier
        Invoice=$Invoice.Trim(); UnitCost=$price; Total=$total; Buyer=$Buyer.Trim(); Category=$Category.Trim(); ActualPaid=$actualPaid
        PackSize=$multiplier; Packs=$purchaseQuantity
    }
}

function New-HeimdallProduct([string]$Name, [string]$Unit, [object[]]$Inventory, [string]$Tracker = 'Consumables', [string]$ReorderText = '') {
    $name = ($Name.Trim() -replace '\s+', ' ')
    $unit = ($Unit.Trim() -replace '\s+', ' ')
    if (-not $name -or $name.Length -gt 160) { throw 'Enter a product name up to 160 characters.' }
    if (-not $unit -or $unit.Length -gt 60) { throw 'Enter a stock unit, for example each, pack, or 1 litre.' }
    $key = Normalize-Name $name
    if (@($Inventory | Where-Object { (Normalize-Name $_.Item) -eq $key }).Count) {
        throw "'$name' is already in this tracker. Choose it from the item list."
    }
    $reorderLevel = if ($ReorderText.Trim()) {
        Require-HeimdallUser -Admin
        try { Read-Quantity $ReorderText $Tracker -AllowZero }
        catch {
            if ($Tracker -eq 'Stationery') { throw 'Enter a whole-number reorder level of zero or more.' }
            throw 'Enter a reorder level of zero or more.'
        }
    }
    [pscustomobject]@{ Item=$name; Unit=$unit; ReorderLevel=$reorderLevel }
}

function Get-PurchaseHistory($Book, [string]$Tracker) {
    $history = @{}
    $suppliers = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $buyers = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $categories = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $entries = [Collections.Generic.List[object]]::new()
    try {
        $stationery = $Tracker -eq 'Stationery'
        $tableName = if ($stationery) { 'StationeryPurchases' } else { 'PurchaseTable' }
        $table = $Book.Worksheets.Item('Purchases').ListObjects.Item($tableName)
        if ($table.ListRows.Count) {
            $values = $table.DataBodyRange.Value2
            $supplierColumn = if ($stationery) { 3 } else { 4 }
            $priceColumn = if ($stationery) { 6 } else { 7 }
            $buyerColumn = if ($stationery) { 8 } else { 9 }
            $totalColumn = $priceColumn + 1
            $dateOffset = if ($Book.Date1904) { 1462 } else { 0 }
            for ($i = 1; $i -le $table.ListRows.Count; $i++) {
                $name = [string]$values[$i, 2]
                $supplier = ([string]$values[$i, $supplierColumn]).Trim()
                $buyer = ([string]$values[$i, $buyerColumn]).Trim()
                $category = ''
                if ($supplier) { [void]$suppliers.Add($supplier) }
                if ($buyer) { [void]$buyers.Add($buyer) }
                if (-not $stationery) {
                    $category = ([string]$values[$i, 3]).Trim()
                    if ($category) { [void]$categories.Add($category) }
                }
                if (-not $name.Trim()) { continue }
                $date = $values[$i, 1]
                $price = $values[$i,$priceColumn]
                $total = $values[$i,$totalColumn]
                $day = $null
                if ($date -is [double]) { try { $day = [datetime]::FromOADate($date+$dateOffset).Date } catch {} }
                $entries.Add([pscustomobject]@{
                    Item=$name; Supplier=$supplier; Category=$category; Date=$day; Price=$price; Total=$total
                })
                if (-not $history.ContainsKey($name) -or ($date -is [double] -and $date -ge $history[$name].Date)) {
                    $history[$name] = @{ Supplier=$supplier; Price=$values[$i, $priceColumn]; Date=$date; Category=$category }
                }
            }
        }
    } catch {}
    return @{ Items=$history; Suppliers=@($suppliers | Sort-Object); Buyers=@($buyers | Sort-Object); Categories=@($categories | Sort-Object); Entries=$entries.ToArray() }
}

function Get-MonthlyReport($Snapshot, [datetime]$Date, [string]$Kind) {
    $first = [datetime]::new($Date.Year,$Date.Month,1)
    $next = $first.AddMonths(1)
    if ($Kind -eq 'Usage by person') {
        $entries = @($Snapshot.Recent | Where-Object { $_.Date -and $_.Date -ge $first -and $_.Date -lt $next -and $_.Quantity -gt 0 })
        foreach ($group in ($entries | Group-Object Person,Item,Unit | Sort-Object Name)) {
            $row = $group.Group[0]
            [pscustomobject]@{ Person=$row.Person; Item=$row.Item; Unit=$row.Unit; Quantity=($group.Group | Measure-Object Quantity -Sum).Sum }
        }
        return
    }
    $purchases = @($Snapshot.PurchaseHistory.Entries | Where-Object { $_.Date -and $_.Date -lt $next })
    if ($Kind -eq 'Price spikes') {
        foreach ($group in ($purchases | Where-Object { $_.Price -is [double] } | Group-Object Item,Supplier)) {
            $prior=$null
            foreach ($row in ($group.Group | Sort-Object Date)) {
                if ($row.Date -ge $first -and $null -ne $prior -and $prior.Price -gt 0 -and $row.Price -gt $prior.Price*1.1) {
                    [pscustomobject]@{ Date=$row.Date.ToString('yyyy-MM-dd'); Supplier=$row.Supplier; Item=$row.Item
                        Previous=$prior.Price; Current=$row.Price; IncreasePercent=[math]::Round(($row.Price/$prior.Price-1)*100,1) }
                }
                $prior=$row
            }
        }
        return
    }
    foreach ($group in ($purchases | Where-Object { $_.Date -ge $first -and $_.Total -is [double] } | Group-Object Supplier,Category | Sort-Object Name)) {
        $row=$group.Group[0]
        [pscustomobject]@{ Supplier=$row.Supplier; Category=$row.Category; Lines=$group.Count; Spend=[math]::Round(($group.Group | Measure-Object Total -Sum).Sum,2) }
    }
}

function Get-OrderSettings($Book) {
    $settings = @{}
    try { $table = $Book.Worksheets.Item('Order Settings').ListObjects.Item('HeimdallOrderSettings') }
    catch { return $settings }
    if ($table.ListRows.Count) {
        $values = $table.DataBodyRange.Value2
        for ($row = 1; $row -le $table.ListRows.Count; $row++) {
            $name = [string]$values[$row, 1]
            if ($name.Trim()) {
                $minimum = if ($table.ListColumns.Count -ge 5 -and $table.ListColumns.Item(5).Name -eq 'Minimum Order') { $values[$row,5] }
                $settings[$name] = @{ Row=$row; Target=$values[$row, 2]; Supplier=[string]$values[$row, 3]; Ordered=($values[$row, 4] -eq 'Yes'); Minimum=$minimum }
            }
        }
    }
    return $settings
}

function Set-OrderedItems([string]$Path, [string]$Tracker, [object[]]$CopiedItems) {
    Require-HeimdallUser -Admin
    if (-not $CopiedItems.Count) { throw 'Copy the order list first.' }
    Invoke-Workbook $Path $true {
        param($book)
        $snapshot = Get-TrackerSnapshot $book $Tracker
        $plans = Get-OrderSettings $book
        foreach ($copied in $CopiedItems) {
            $stock = @($snapshot.Inventory | Where-Object RawItem -CEQ $copied.RawItem)
            if ($stock.Count -ne 1 -or $stock[0].Ordered -or $stock[0].Flag -ne 'Reorder' -or
                $stock[0].ToBuy -ne $copied.ToBuy -or $stock[0].Supplier -cne $copied.Supplier -or
                $stock[0].Unit -cne $copied.Unit -or -not $plans.ContainsKey($copied.RawItem)) {
                throw "The order for $($copied.Item) changed. Refresh and copy the list again."
            }
        }
        $table = $book.Worksheets.Item('Order Settings').ListObjects.Item('HeimdallOrderSettings')
        Save-WorkbookBackup $book $Path
        foreach ($copied in $CopiedItems) {
            $table.ListRows.Item($plans[$copied.RawItem].Row).Range.Cells.Item(1,4).Value2 = 'Yes'
        }
        Save-HeimdallWorkbook $book $Path $Tracker 'Mark ordered' $CopiedItems.Count @($CopiedItems | ForEach-Object { $_.Item })
    }
}

function Save-ReorderSettings([string]$Path, [string]$Tracker, $Original, $Level, $Target, [string]$Supplier, [bool]$Ordered, [string]$Unit, $Minimum = $null) {
    Require-HeimdallUser -Admin
    $changeUnit = $PSBoundParameters.ContainsKey('Unit')
    if ($null -ne $Level -and $null -ne $Target -and $Target -lt $Level) {
        throw 'Order up to must be at least the reorder level.'
    }
    Invoke-Workbook $Path $true {
        param($book)
        $layout = Get-TrackerLayout $Tracker
        $stock = $book.Worksheets.Item('Stock Overview').ListObjects.Item($layout.Stock)
        if ($stock.ListColumns.Item($layout.Reorder).Name -ne $layout.ReorderHeader) { throw 'The reorder level column has changed.' }
        $data = $stock.DataBodyRange.Value2
        $levelCell = $null
        $unitCell = $null
        for ($i = 1; $i -le $stock.ListRows.Count; $i++) {
            if ([string]$data[$i, 1] -ceq $Original.RawItem) {
                $levelCell = $stock.DataBodyRange.Cells.Item($i, $layout.Reorder)
                $unitCell = $stock.DataBodyRange.Cells.Item($i, $layout.Unit)
                break
            }
        }
        if ($null -eq $levelCell -or $levelCell.HasFormula -or [string]$levelCell.Value2 -cne [string]$Original.ReorderLevel) {
            throw 'The item or reorder level changed in Excel. Refresh and try again.'
        }
        if ($changeUnit -and ($unitCell.HasFormula -or ([string]$unitCell.Value2).Trim() -cne $Original.StockUnit)) {
            throw 'The stock unit changed in Excel. Refresh and try again.'
        }
        $settings = Get-OrderSettings $book
        $previous = $settings[$Original.RawItem]
        if ($null -ne $previous -and ([string]$previous.Target -cne [string]$Original.OrderTarget -or
            $previous.Supplier -cne $Original.PreferredSupplier -or $previous.Ordered -ne $Original.Ordered -or
            [string]$previous.Minimum -cne [string]$Original.MinimumOrder)) {
            throw 'Order settings changed in Excel. Refresh and try again.'
        }
        Save-WorkbookBackup $book $Path
        if ($null -eq $Level) { [void]$levelCell.ClearContents() }
        else { $levelCell.Value2 = [double]$Level }
        if ($changeUnit) {
            if ($Unit.Trim()) { Set-LiteralText $unitCell $Unit.Trim() }
            else { [void]$unitCell.ClearContents() }
        }
        $headers = @('Item / Supply','Order Up To','Supplier','Ordered','Minimum Order')
        try { $sheet = $book.Worksheets.Item('Order Settings') } catch { $sheet = $null }
        if ($null -eq $sheet) {
            $active = $book.ActiveSheet
            $sheet = $book.Worksheets.Add([Type]::Missing, $book.Worksheets.Item($book.Worksheets.Count))
            $sheet.Name = 'Order Settings'
            for ($i = 1; $i -le $headers.Count; $i++) { $sheet.Cells.Item(1,$i).Value2 = $headers[$i-1] }
            $table = $sheet.ListObjects.Add(1, $sheet.Range('A1:E2'), [Type]::Missing, 1)
            $table.Name = 'HeimdallOrderSettings'
            $table.TableStyle = 'TableStyleMedium4'
            $sheet.Range('A:A').ColumnWidth = 43
            $sheet.Range('B:E').ColumnWidth = 20
            [void]$active.Activate()
        } else {
            $existing = $sheet.ListObjects.Item('HeimdallOrderSettings')
            if ($existing.ListColumns.Count -eq 4) {
                $oldHeaders = $headers[0..3]
                [void](Get-LogTable $book 'Order Settings' 'HeimdallOrderSettings' $oldHeaders)
                $newColumn = $existing.ListColumns.Add()
                $newColumn.Name = 'Minimum Order'
            }
        }
        $table = Get-LogTable $book 'Order Settings' 'HeimdallOrderSettings' $headers
        $index = if ($null -ne $previous) { $previous.Row } else { Get-NextLogRow $table @() }
        if ($index -le $table.ListRows.Count) { $cells = $table.ListRows.Item($index).Range }
        else { $cells = $table.ListRows.Add().Range }
        Set-LiteralText $cells.Cells.Item(1,1) $Original.RawItem
        if ($null -eq $Target) { [void]$cells.Cells.Item(1,2).ClearContents() }
        else { $cells.Cells.Item(1,2).Value2 = [double]$Target }
        if ($Supplier) { Set-LiteralText $cells.Cells.Item(1,3) $Supplier }
        else { [void]$cells.Cells.Item(1,3).ClearContents() }
        $cells.Cells.Item(1,4).Value2 = $(if ($Ordered) { 'Yes' } else { 'No' })
        if ($null -eq $Minimum) { [void]$cells.Cells.Item(1,5).ClearContents() }
        else { $cells.Cells.Item(1,5).Value2 = [double]$Minimum }
        $book.Application.Calculate()
        Save-HeimdallWorkbook $book $Path $Tracker 'Reorder settings' 1 @(
            "Item: $($Original.Item)"
            "Reorder at: $Level | Target: $Target | Minimum: $Minimum | Supplier: $Supplier | Ordered: $Ordered | Unit: $Unit"
        )
    }
}

function Invoke-UsageNameRepair([string]$Path, [string]$Tracker, [string]$OldName, [string]$NewName, $Preview = $null) {
    Require-HeimdallUser -Admin
    $write = $null -ne $Preview
    Invoke-Workbook $Path $write {
        param($book)
        $inventory = @(Get-Inventory $book $Tracker)
        if (@($inventory | Where-Object { $_.RawItem -ieq $OldName }).Count) { throw 'The old name now matches a stock item.' }
        $items = @($inventory | Where-Object { $_.Item -ceq $NewName })
        if ($items.Count -ne 1 -or -not $items[0].Unit -or $items[0].OnHand -isnot [double]) {
            throw 'Choose an item with a unique name, a unit, and a numeric stock balance.'
        }
        $target = $items[0]
        $entries = @(Get-RecentUsage $book $Tracker ([int]::MaxValue) | Where-Object { $_.Original[1] -ieq $OldName })
        if (-not $entries.Count) { throw 'No unmatched usage rows have that name.' }
        $mismatched = @($entries | Where-Object { (Normalize-Name $_.Unit) -ne (Normalize-Name $target.Unit) })
        if ($mismatched.Count) { throw "Historical units differ from '$($target.Unit)'. Check these rows in Excel first: $($mismatched.SheetRow -join ', ')." }
        $signature = @(foreach ($entry in $entries) {
            [pscustomobject]@{ Row=$entry.SheetRow; Values=$entry.Original }
        }) | ConvertTo-Json -Depth 4 -Compress
        if ($write) {
            if ($Preview.Signature -cne $signature -or $Preview.Before -ne $target.OnHand -or $Preview.TargetRaw -cne $target.RawItem) {
                throw 'Excel changed since the preview. Preview the repair again.'
            }
            Save-WorkbookBackup $book $Path
        }
        $columns = Get-TrackerLayout $Tracker
        $table = Get-UsageTable $book $columns
        foreach ($entry in $entries) {
            $cells = $table.ListRows.Item($entry.Index).Range
            Set-LiteralText $cells.Cells.Item(1,2) $target.RawItem
            if ($write) {
                $notes = [string]$entry.Original[6]
                $stamp = (Get-LocalTime).ToString('yyyy-MM-dd HH:mm')
                $audit = "Corrected $stamp (SAST). Operator: $($script:HeimdallSession.Name). Item name: $($entry.Original[1]) -> $($target.RawItem)."
                if ($notes) { $audit = ($notes,$audit -join [Environment]::NewLine) }
                if ($audit.Length -gt 32767) { throw "Notes are full on Usage Log row $($entry.SheetRow)." }
                Set-LiteralText $cells.Cells.Item(1,7) $audit
            }
        }
        if ($Tracker -eq 'Stationery') { Assert-StationeryCoverage $book (($entries | Measure-Object SheetRow -Maximum).Maximum) }
        $book.Application.Calculate()
        $after = @(Get-Inventory $book $Tracker | Where-Object { $_.RawItem -ceq $target.RawItem })[0].OnHand
        if ($after -isnot [double]) { throw 'Excel did not calculate a numeric balance.' }
        if ($write) {
            if ($after -ne $Preview.After) { throw 'The recalculated balance differs from the preview. Nothing was saved.' }
            Save-HeimdallWorkbook $book $Path $Tracker 'Repair usage names' $entries.Count @("Replaced '$OldName' with '$NewName' in Usage Log.")
        }
        [pscustomobject]@{ Count=$entries.Count; Before=$target.OnHand; After=$after; TargetRaw=$target.RawItem; Signature=$signature; Unit=$target.Unit }
    }
}

function Invoke-ItemRename([string]$Path, [string]$Tracker, [string]$OldName, [string]$NewName, $Preview = $null) {
    Require-HeimdallUser -Admin
    $NewName = $NewName.Trim()
    if (-not $NewName -or $NewName.Length -gt 160) { throw 'Enter a name from 1 to 160 characters.' }
    $commit = $null -ne $Preview
    Invoke-Workbook $Path $commit {
        param($book)
        $layout = Get-TrackerLayout $Tracker
        $inventory = @(Get-Inventory $book $Tracker)
        $selected = @($inventory | Where-Object RawItem -CEQ $OldName)
        if ($selected.Count -ne 1 -or $OldName -ceq $NewName) { throw 'Choose one stock item and a different name.' }
        $others = @($inventory | Where-Object RawItem -CNE $OldName)
        $key = Normalize-Name $NewName
        if (@($others | Where-Object { (Normalize-Name $_.Item) -eq $key }).Count) {
            throw 'Another stock item already uses that name.'
        }
        $purchase = if ($Tracker -eq 'Stationery') { 'StationeryPurchases' } else { 'PurchaseTable' }
        $targets = @(
            @{Sheet='Stock Overview';Table=$layout.Stock;Column=1;Required=$true},
            @{Sheet='Purchases';Table=$purchase;Column=2;Required=$true},
            @{Sheet='Usage Log';Table=$layout.Usage;Column=2;Required=$true},
            @{Sheet='Stocktake Log';Table='HeimdallStocktake';Column=2;Required=$false},
            @{Sheet='Order Settings';Table='HeimdallOrderSettings';Column=1;Required=$false}
        )
        $changes = [Collections.Generic.List[object]]::new()
        foreach ($target in $targets) {
            try { $sheet = $book.Worksheets.Item($target.Sheet) }
            catch { if ($target.Required) { throw }; continue }
            $table = $sheet.ListObjects.Item($target.Table)
            if (-not $table.ListRows.Count) { continue }
            $values = $table.DataBodyRange.Value2
            $first = $table.DataBodyRange.Row
            for ($i=1; $i -le $table.ListRows.Count; $i++) {
                $value = [string]$values[$i,$target.Column]
                if ($value -ieq $OldName) {
                    $cell = $table.DataBodyRange.Cells.Item($i,$target.Column)
                    if ($cell.HasFormula) { throw "An item cell on $($target.Sheet) contains a formula." }
                    $changes.Add(@{Sheet=$target.Sheet;Row=($first+$i-1);Cell=$cell;Old=$value})
                }
            }
        }
        $aliases = $null
        try { $aliases = $book.Worksheets.Item('Aliases') } catch {}
        if ($null -ne $aliases) {
            $end = $aliases.UsedRange.Row + $aliases.UsedRange.Rows.Count - 1
            if ($end -ge 2) {
                $values = $aliases.Range("A2:B$end").Value2
                for ($i=1; $i -le $values.GetLength(0); $i++) {
                    $value = [string]$values[$i,2]
                    if ((Normalize-Name $value) -eq (Normalize-Name $OldName)) {
                        $cell = $aliases.Cells.Item($i+1,2)
                        if ($cell.HasFormula) { throw 'An Aliases target contains a formula.' }
                        $changes.Add(@{Sheet='Aliases';Row=($i+1);Cell=$cell;Old=$value})
                    }
                }
            }
        }
        $signature = (@($changes | ForEach-Object { "$($_.Sheet)|$($_.Row)|$($_.Old)" }) -join [Environment]::NewLine)
        if ($commit -and ($Preview.Signature -cne $signature -or $Preview.Old -cne $OldName -or $Preview.New -cne $NewName -or
            [string]$Preview.OnHand -cne [string]$selected[0].OnHand)) {
            throw 'Workbook entries changed. Preview the rename again.'
        }
        if ($commit) { Save-WorkbookBackup $book $Path }
        foreach ($change in $changes) { Set-LiteralText $change.Cell $NewName }
        $book.Application.Calculate()
        $after = @(Get-Inventory $book $Tracker)
        foreach ($before in $inventory) {
            $name = if ($before.RawItem -ceq $OldName) { $NewName } else { $before.RawItem }
            $current = @($after | Where-Object RawItem -CEQ $name)
            if ($current.Count -ne 1 -or [string]$current[0].OnHand -cne [string]$before.OnHand) {
                throw "Renaming changes the stock balance for '$name'. Resolve unmatched historical entries before renaming."
            }
        }
        if ($commit) { Save-HeimdallWorkbook $book $Path $Tracker 'Rename item' $changes.Count @("Renamed '$OldName' to '$NewName'.") }
        [pscustomobject]@{
            Old=$OldName;New=$NewName;OnHand=$selected[0].OnHand;Signature=$signature;Count=$changes.Count
            Summary=(@($changes | Group-Object { $_.Sheet } | ForEach-Object { "$($_.Name): $($_.Count)" }) -join ', ')
        }
    }
}

function Get-UsageDetails([string]$Location, [string]$Reason) {
    $Location = $Location.Trim()
    $Reason = $Reason.Trim()
    if (-not $Location) { throw 'Choose or type where the item was used.' }
    if (-not $Reason) { throw 'Choose or type why the item was taken.' }
    return @{ Location = $Location; Reason = $Reason }
}

$script:HeimdallExcel = $null
$script:KeepHeimdallExcel = $false

function Get-ExcelProcessId($Excel) {
    try {
        if (-not ('Heimdall.NativeWindows' -as [type])) {
            Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
namespace Heimdall {
    public static class NativeWindows {
        [DllImport("user32.dll")]
        public static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint processId);
    }
}
'@
        }
        $process = [uint32]0
        [void][Heimdall.NativeWindows]::GetWindowThreadProcessId([IntPtr]$Excel.Hwnd, [ref]$process)
        return $process
    } catch { return $null }
}

function Stop-HeimdallExcel {
    if ($null -eq $script:HeimdallExcel) { return }
    try { $script:HeimdallExcel.Quit() } catch {}
    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($script:HeimdallExcel) } catch {}
    $script:HeimdallExcel = $null
}

function Invoke-Workbook([string]$Path, [bool]$Write, [scriptblock]$Work) {
    if ($Write -or (Test-HeimdallRequestOnly)) { Require-HeimdallStockOperator }
    for ($attempt=0; $attempt -lt 2; $attempt++) {
        $phase = @{ Entered=$false }
        try { return (Invoke-WorkbookOnce $Path $Write $Work $phase) }
        catch {
            $disconnected = $false
            for ($errorCause=$_.Exception; $null -ne $errorCause; $errorCause=$errorCause.InnerException) {
                if ($errorCause.HResult -in @(0x80010108,0x800706BA,0x80010007,0x80010012)) { $disconnected = $true }
            }
            if (-not $disconnected) { throw }
            Stop-HeimdallExcel
            if ($Write -and $phase.Entered) { throw 'Excel disconnected during the write. Reopen the workbook and check whether it saved before trying again.' }
            if ($attempt -eq 1) { throw }
        }
    }
}

function Invoke-WorkbookOnce([string]$Path, [bool]$Write, [scriptblock]$Work, $Phase) {
    if ([IO.Path]::GetExtension($Path) -ine '.xlsx' -or -not [IO.File]::Exists($Path)) {
        throw 'Choose an existing .xlsx workbook.'
    }
    $excel = $null
    $books = $null
    $book = $null
    try {
        $excel = $script:HeimdallExcel
        if ($null -eq $excel) {
            $excel = New-Object -ComObject Excel.Application
            if ($script:KeepHeimdallExcel) { $script:HeimdallExcel = $excel }
            $excel.Visible = $false
            $excel.DisplayAlerts = $false
            $excel.EnableEvents = $false
            $excel.AutomationSecurity = 3
            $process = Get-ExcelProcessId $excel
            if ($process) { Write-HeimdallLog 'runtime.jsonl' @{ Event='Excel opened'; ExcelPID=$process } }
        }
        $books = $excel.Workbooks
        $book = $books.Open($Path, 0, (-not $Write))
        if ($Write -and $book.ReadOnly) {
            $book.Close($false)
            [void][Runtime.InteropServices.Marshal]::ReleaseComObject($book)
            $book = $null
            Start-Sleep -Milliseconds 300
            $book = $books.Open($Path, 0, $false)
            if ($book.ReadOnly) { throw 'Excel still has the workbook open read-only. Close any other copy, let OneDrive finish syncing, and retry.' }
        }
        $Phase.Entered = $true
        & $Work $book
    } finally {
        if ($null -ne $book) { try { $book.Close($false) } catch {} }
        foreach ($object in @($book, $books)) {
            if ($null -ne $object) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($object) } catch {} }
        }
        if (-not $script:KeepHeimdallExcel -and $null -ne $excel) {
            try { $excel.Quit() } catch {}
            try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) } catch {}
        }
    }
}

function Get-TrackerLayout([string]$Tracker) {
    if ($Tracker -eq 'Stationery') {
        return @{
            Stock = 'StationeryStock'; Usage = 'StationeryUsage'; Unit = 3; Balance = 8; Status = 10; Reorder = 5
            ReorderHeader = 'Reorder At'
            QuantityInLog = 5; UnitInLog = 4; BalanceHeader = 'On Hand'; StatusHeader = 'Stock Status'
            Headers = @('Date Taken', 'Item / Supply', 'Taken By', 'Unit', 'Quantity', 'Department / Purpose', 'Notes')
        }
    }
    return @{
        Stock = 'StockTable'; Usage = 'UsageTable'; Unit = 2; Balance = 6; Status = 8; Reorder = 7
        ReorderHeader = 'Reorder Level'
        QuantityInLog = 4; UnitInLog = 5; BalanceHeader = 'Stock Remaining'; StatusHeader = 'Status'
        Headers = @('Date Taken', 'Item / Supply', 'Taken By', 'Quantity Taken', 'Unit', 'Department / Purpose', 'Notes')
    }
}

function Get-Inventory($Book, [string]$Tracker = 'Consumables') {
    $columns = Get-TrackerLayout $Tracker
    try { $stock = $Book.Worksheets.Item('Stock Overview').ListObjects.Item($columns.Stock) }
    catch { throw "This workbook does not match the $Tracker choice. Choose its workbook and try again." }
    if ($stock.ListColumns.Item(1).Name -ne 'Item / Supply' -or
        $stock.ListColumns.Item($columns.Unit).Name -ne 'Unit' -or
        $stock.ListColumns.Item($columns.Balance).Name -ne $columns.BalanceHeader -or
        $stock.ListColumns.Item($columns.Status).Name -ne $columns.StatusHeader) {
        throw "The $Tracker stock columns have changed."
    }
    if ($stock.ListRows.Count -lt 1) { throw 'Add an item in Stock Overview first.' }
    $names = $stock.DataBodyRange.Value2
    $usageUnits = @{}
    if ($Tracker -eq 'Consumables') {
        try {
            $usageTable = $Book.Worksheets.Item('Usage Log').ListObjects.Item($columns.Usage)
            if ($usageTable.ListRows.Count) {
                $usage = $usageTable.DataBodyRange.Value2
                for ($i=1; $i -le $usageTable.ListRows.Count; $i++) {
                    $key = [string]$usage[$i,2]
                    $value = $usage[$i,$columns.UnitInLog]
                    if (-not $key.Trim() -or $value -isnot [string] -or $value -notmatch '[a-zA-Z]') { continue }
                    $value = $value.Trim()
                    if (-not $usageUnits.ContainsKey($key)) { $usageUnits[$key] = $value }
                    elseif ($usageUnits[$key] -ine $value) { $usageUnits[$key] = '' }
                }
            }
        } catch {}
    }
    $hasReorder = $stock.ListColumns.Item($columns.Reorder).Name -eq $columns.ReorderHeader
    $inventory = @(
        for ($row = 1; $row -le $stock.ListRows.Count; $row++) {
            $rawItem = [string]$names[$row, 1]
            $item = $rawItem.Trim()
            $unit = ([string]$names[$row, $columns.Unit]).Trim()
            if ($item) {
                $stockUnit = $unit
                if (-not $unit -and $usageUnits.ContainsKey($rawItem)) { $unit = [string]$usageUnits[$rawItem] }
                $status = [string]$names[$row, $columns.Status]
                $flag = switch ($status.Trim().ToUpperInvariant()) {
                    'REORDER' { 'Reorder' }
                    'CHECK USAGE' { 'Check' }
                    'CHECK STOCK' { 'Check' }
                    'SET UP' { 'Set up' }
                    default { '' }
                }
                $reorder = if ($hasReorder) { $names[$row, $columns.Reorder] }
                $displayLevel = if ($null -ne $reorder -and [string]$reorder -ne '') {
                    [string]$reorder
                } elseif ($Tracker -eq 'Consumables' -and $flag -eq 'Reorder') { '0 (default)' } else { '-' }
                [pscustomobject]@{
                    Item = $item; RawItem = $rawItem; Unit = $unit; StockUnit=$stockUnit
                    OnHand = $names[$row, $columns.Balance]; Status = $status; Flag = $flag
                    ReorderLevel = $reorder; ReorderDisplay = $displayLevel
                }
            }
        }
    )
    return $inventory
}

function Get-StationeryCoverageIssues($Book, [int]$LastRow, [switch]$Purchases) {
    $stock = $Book.Worksheets.Item('Stock Overview').ListObjects.Item('StationeryStock')
    if ($stock.ListRows.Count -eq 0 -or $LastRow -lt 8) { return }
    $name = if ($Purchases) { 'Purchases' } else { 'Usage Log' }
    $tableName = if ($Purchases) { 'StationeryPurchases' } else { 'StationeryUsage' }
    $checks = if ($Purchases) {
        @(@{FormulaColumn=6; ValueColumn='F'; Header='Quantity'}, @{FormulaColumn=9; ValueColumn='H'; Header='Total (R)'})
    } else {
        @(@{FormulaColumn=7; ValueColumn='F'; Header='Quantity'})
    }
    $values = $stock.DataBodyRange.Value2
    $formulas = $stock.DataBodyRange.Formula
    $first = $stock.DataBodyRange.Row
    for ($i = 1; $i -le $stock.ListRows.Count; $i++) {
        $itemName = [string]$values[$i, 1]
        if ([string]::IsNullOrWhiteSpace($itemName)) { continue }
        $covered = $true
        foreach ($check in $checks) {
            $formula = [string]$formulas[$i, $check.FormulaColumn]
            if ($formula -match [regex]::Escape("$tableName[Item / Supply]") -and
                $formula -match [regex]::Escape("$tableName[$($check.Header)]")) { continue }
            foreach ($column in @('C', $check.ValueColumn)) {
                $pattern = '(?:''{0}''|{0})!\$?{1}\$?(\d+):\$?{1}\$?(\d+)' -f $name, $column
                $range = [regex]::Match($formula, $pattern, 'IgnoreCase')
                if (-not $range.Success -or [int]$range.Groups[1].Value -gt 8 -or [int]$range.Groups[2].Value -lt $LastRow) {
                    $covered = $false
                    break
                }
            }
            if (-not $covered) { break }
        }
        if (-not $covered) { $first + $i - 1 }
    }
}

function Convert-StationeryStockFormulas([string]$Path) {
    Require-HeimdallUser -Admin
    Invoke-Workbook $Path $true {
        param($book)
        $stock = $book.Worksheets.Item('Stock Overview').ListObjects.Item('StationeryStock')
        $stockRows = $stock.DataBodyRange.Value2
        $formulas = $stock.DataBodyRange.Formula
        $maps = @(
            @{Col=6;Table='StationeryPurchases';Sheet='Purchases';ValueCol='F';Header='Quantity'},
            @{Col=7;Table='StationeryUsage';Sheet='Usage Log';ValueCol='F';Header='Quantity'},
            @{Col=9;Table='StationeryPurchases';Sheet='Purchases';ValueCol='H';Header='Total (R)'}
        )
        $plan = @(
            for ($i=1; $i -le $stock.ListRows.Count; $i++) {
                foreach ($map in $maps) {
                    $old = [string]$formulas[$i,$map.Col]
                    $next = $old
                    foreach ($column in @('C',$map.ValueCol)) {
                        $pattern = '(?:''{0}''|{0})!\$?{1}\$?8:\$?{1}\$?\d+' -f $map.Sheet,$column
                        $reference = if ($column -eq 'C') { 'Item / Supply' } else { $map.Header }
                        $next = [regex]::Replace($next,$pattern,"$($map.Table)[$reference]",'IgnoreCase')
                    }
                    if ($next -cne $old) { [pscustomobject]@{Row=$i;Col=$map.Col;Formula=$next} }
                }
            }
        )
        if (-not $plan.Count) { return 0 }
        Save-WorkbookBackup $book $Path
        foreach ($update in $plan) { $stock.DataBodyRange.Cells.Item($update.Row,$update.Col).Formula = $update.Formula }
        $book.Application.Calculate()
        $after = $stock.DataBodyRange.Value2
        for ($i=1; $i -le $stock.ListRows.Count; $i++) {
            if (-not ([string]$stockRows[$i,1]).Trim()) { continue }
            foreach ($column in 6..10) {
                if ([string]$after[$i,$column] -cne [string]$stockRows[$i,$column]) {
                    throw 'The converted formulas changed existing stock or spend. No changes were saved.'
                }
            }
        }
        $purchases=$book.Worksheets.Item('Purchases').ListObjects.Item('StationeryPurchases')
        $usage=$book.Worksheets.Item('Usage Log').ListObjects.Item('StationeryUsage')
        if (@(Get-StationeryCoverageIssues $book ($purchases.Range.Row + $purchases.ListRows.Count + 1) -Purchases).Count -or
            @(Get-StationeryCoverageIssues $book ($usage.Range.Row + $usage.ListRows.Count + 1)).Count) {
            throw 'Some balance formulas still have a fixed range. No changes were saved.'
        }
        Save-HeimdallWorkbook $book $Path 'Stationery' 'Convert stock formulas' $plan.Count
        return $plan.Count
    }
}

function Assert-StationeryCoverage($Book, [int]$LastUsageRow) {
    $issues = @(Get-StationeryCoverageIssues $Book $LastUsageRow)
    if ($issues.Count) {
        throw "The stationery Used formulas would omit or cannot verify Usage Log row $LastUsageRow. Check Stock Overview rows $($issues -join ', '). No changes were saved."
    }
}

function Get-UsageShortages([object[]]$Rows, [object[]]$Inventory) {
    foreach ($group in ($Rows | Group-Object -Property Item)) {
        $onHand = $Inventory | Where-Object { $_.Item -ceq $group.Name } | Select-Object -First 1
        $quantity = ($group.Group | Measure-Object -Property Quantity -Sum).Sum
        if ($null -ne $onHand -and $onHand.OnHand -is [double] -and $quantity -gt $onHand.OnHand) {
            [pscustomobject]@{ Item = $group.Name; OnHand = $onHand.OnHand; Requested = $quantity }
        }
    }
}

function Set-LiteralText($Cell, [string]$Text) {
    # Preserve a literal entry even when a person typed an Excel formula prefix.
    $Cell.Value2 = "'" + $Text
}

function Write-HeimdallLog([string]$File, [hashtable]$Fields) {
    try {
        $folder = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'VonD Office Stock'
        [void][IO.Directory]::CreateDirectory($folder)
        $Fields.Time = (Get-LocalTime).ToString('yyyy-MM-dd HH:mm:ss') + ' SAST'
        $Fields.User = [Environment]::UserName
        $Fields.Machine = [Environment]::MachineName
        if ($null -ne $script:HeimdallSession -and -not $Fields.ContainsKey('Actor')) {
            $Fields.Actor = $script:HeimdallSession.Name
        }
        [IO.File]::AppendAllText((Join-Path $folder $File), (($Fields | ConvertTo-Json -Compress) + [Environment]::NewLine))
    } catch {}
}

function Save-HeimdallWorkbook($Book, [string]$Path, [string]$Tracker, [string]$Operation, [int]$Rows, [string[]]$Details = @()) {
    Require-HeimdallStockOperator
    $Book.Save()
    Write-HeimdallLog 'writes.jsonl' @{ Workbook=$Path; Tracker=$Tracker; Operation=$Operation; Rows=$Rows
        Actor=$script:HeimdallSession.Name; Role=$script:HeimdallSession.Role; Details=$Details }
}

function Add-HeimdallActorNote([string]$Text, [string]$Label = 'Recorded by') {
    Require-HeimdallUser
    $note = "${Label}: $($script:HeimdallSession.Name)"
    if ($Text) { $note += [Environment]::NewLine + $Text }
    if ($note.Length -gt 32767) { throw 'The text and recorder name are too long for Excel. Shorten the notes or reason and try again.' }
    return $note
}

function Get-UsageTable($Book, $Columns) {
    Get-LogTable $Book 'Usage Log' $Columns.Usage $Columns.Headers
}

function Get-LogTable($Book, [string]$Sheet, [string]$Name, [string[]]$Headers) {
    $table = $Book.Worksheets.Item($Sheet).ListObjects.Item($Name)
    if ($table.ListColumns.Count -ne $Headers.Count) { throw "The $Sheet columns have changed." }
    for ($col = 1; $col -le $Headers.Count; $col++) {
        if ($table.ListColumns.Item($col).Name -cne $Headers[$col - 1]) { throw "The $Sheet columns have changed." }
    }
    return ,$table
}

function Get-NextLogRow($Table, [int[]]$CalculatedColumns) {
    $next = $Table.ListRows.Count + 1
    if ($next -eq 1) { return $next }
    $current = $Table.DataBodyRange.Value2
    while ($next -gt 1) {
        for ($column = 1; $column -le $Table.ListColumns.Count; $column++) {
            $value = $current[($next - 1), $column]
            if ($null -eq $value -or ($column -in $CalculatedColumns -and $value -ceq '')) { continue }
            return $next
        }
        $next--
    }
    return $next
}

function Write-LogDate($Cell, [datetime]$Date, [bool]$Date1904) {
    $serial = $Date.Date.ToOADate()
    if ($Date1904) { $serial -= 1462 }
    $Cell.NumberFormat = 'dd mmm yyyy'
    $Cell.Value2 = [double]$serial
}

function Write-UsageRow($Cells, $Columns, [datetime]$Date, [bool]$Date1904, $Entry, [string]$RawItem) {
    Write-LogDate $Cells.Cells.Item(1, 1) $Date $Date1904
    Set-LiteralText $Cells.Cells.Item(1, 2) $RawItem
    Set-LiteralText $Cells.Cells.Item(1, 3) $Entry.Person
    $Cells.Cells.Item(1, $Columns.QuantityInLog).Value2 = [double]$Entry.Quantity
    $unitCell = $Cells.Cells.Item(1, $Columns.UnitInLog)
    if (-not $unitCell.HasFormula) { Set-LiteralText $unitCell $Entry.Unit }
}

function Save-Usage([string]$Path, [datetime]$Date, [object[]]$Rows, [string]$Tracker, [string]$Location, [string]$Reason, [string[]]$ApprovedShortages = @()) {
    if ($Rows.Count -lt 1) { throw 'Preview at least one item first.' }
    $details = Get-UsageDetails $Location $Reason
    $note = Add-HeimdallActorNote $details.Reason
    Invoke-Workbook $Path $true {
        param($book)
        $columns = Get-TrackerLayout $Tracker
        $inventory = @(Get-Inventory $book $Tracker)
        $stockNames = @{}
        foreach ($row in $Rows) {
            $foundItem = @($inventory | Where-Object { $_.Item -ceq $row.Item -and $_.Unit -ceq $row.Unit })
            if ($foundItem.Count -ne 1) { throw 'Stock Overview changed since the preview. Preview again before saving.' }
            $stockNames[$row.Item] = $foundItem[0].RawItem
        }
        $unexpected = @(Get-UsageShortages $Rows $inventory | Where-Object { $ApprovedShortages -cnotcontains $_.Item })
        if ($unexpected.Count) { throw 'Stock is below the requested quantity. Preview again to review the new balance before saving.' }
        $table = Get-UsageTable $book $columns
        $next = Get-NextLogRow $table @($columns.UnitInLog)
        foreach ($row in $Rows) {
            if ($next -le $table.ListRows.Count) { $cells = $table.ListRows.Item($next).Range }
            else { $cells = $table.ListRows.Add().Range }
            Write-UsageRow $cells $columns $Date $book.Date1904 $row $stockNames[$row.Item]
            Set-LiteralText $cells.Cells.Item(1, 6) $details.Location
            Set-LiteralText $cells.Cells.Item(1, 7) $note
            $next++
        }
        if ($Tracker -eq 'Stationery') { Assert-StationeryCoverage $book $cells.Row }
        $book.Application.Calculate()
        $auditDetails = @(
            "Usage date: $($Date.ToString('yyyy-MM-dd'))"
            "Location: $($details.Location)"
            "Reason: $($details.Reason)"
            $Rows | ForEach-Object { "$($_.Item): $($_.Quantity) $($_.Unit), taken by $($_.Person)" }
        )
        Save-HeimdallWorkbook $book $Path $Tracker 'Log usage' $Rows.Count $auditDetails
    }
}

function Add-HeimdallStockProduct($Book, [string]$Tracker, $Product, $Purchases) {
    $columns = Get-TrackerLayout $Tracker
    $stationery = $Tracker -eq 'Stationery'
    $headers = if ($stationery) {
        @('Item / Supply','Category','Unit','Opening Qty','Reorder At','Purchased','Used','On Hand','Spend (R)','Stock Status','Location / Notes')
    } else {
        @('Item / Supply','Unit','Opening Stock','Total Purchased','Total Used','Stock Remaining','Reorder Level','Status',
            'Total Spent (R)','Usage Adjustment','Stock Adjustment','Reorder Rank')
    }
    $stock = Get-LogTable $Book 'Stock Overview' $columns.Stock $headers
    $usage = Get-UsageTable $Book $columns
    $logs = @($Purchases,$usage)
    $stocktake = Get-StocktakeSheet $Book
    if ($null -ne $stocktake) { $logs += Get-StocktakeTable $Book $stocktake }
    $key = Normalize-Name $Product.Item
    foreach ($log in $logs) {
        if ($log.ListRows.Count -eq 0) { continue }
        foreach ($value in $log.ListColumns.Item(2).DataBodyRange.Value2) {
            if ((Normalize-Name ([string]$value)) -eq $key) {
                throw "'$($Product.Item)' already occurs in this tracker's history. Check the original product name before adding it."
            }
        }
    }

    $formulaColumns = if ($stationery) { @(6,7,8,9,10,11) } else { @(4,5,6,8,9,12) }
    $autoCorrect = $Book.Application.AutoCorrect
    $autoFill = $autoCorrect.AutoFillFormulasInLists
    try {
        $autoCorrect.AutoFillFormulasInLists = $false
        $index = Get-NextLogRow $stock $formulaColumns
        if ($index -gt $stock.ListRows.Count) {
            # Insert an entire row inside the table to move any adjacent summaries together.
            $count = $stock.ListRows.Count
            if ($count -gt 1) {
                [void]$stock.ListRows.Item($count).Range.EntireRow.Insert(-4121)
                if ($stock.ListRows.Count -ne $count + 1) { throw 'Excel could not extend Stock Overview safely.' }
                $index = $count
            } else {
                [void]$stock.ListRows.Add()
            }
        }
        $row = $stock.ListRows.Item($index).Range
        Set-LiteralText $row.Cells.Item(1,1) $Product.Item
        Set-LiteralText $row.Cells.Item(1,$columns.Unit) $Product.Unit
        if ($null -ne $Product.ReorderLevel) {
            $row.Cells.Item(1,$columns.Reorder).Value2 = [double]$Product.ReorderLevel
        }

        if ($stationery) {
            $row.Cells.Item(1,4).Value2 = 0.0
            $formulas = @{
                6='=IF([@[Item / Supply]]="","",SUMPRODUCT(--(StationeryPurchases[Item / Supply]=[@[Item / Supply]]),StationeryPurchases[Quantity]))'
                7='=IF([@[Item / Supply]]="","",SUMPRODUCT(--(StationeryUsage[Item / Supply]=[@[Item / Supply]]),StationeryUsage[Quantity]))'
                8='=IF(OR([@[Item / Supply]]="",COUNT([@[Opening Qty]])=0),"",[@[Opening Qty]]+[@Purchased]-[@Used])'
                9='=IF([@[Item / Supply]]="","",SUMPRODUCT(--(StationeryPurchases[Item / Supply]=[@[Item / Supply]]),StationeryPurchases[Total (R)]))'
                10='=IF([@[Item / Supply]]="","",IF(OR([@Unit]="",COUNT([@[Opening Qty]],[@[Reorder At]])<2),"Set up",IF([@[On Hand]]<0,"Check stock",IF([@[On Hand]]<=[@[Reorder At]],"Reorder","In stock"))))'
            }
            $rank = $row.Cells.Item(1,12)
            if (-not $rank.HasFormula -and $null -eq $rank.Value2 -and $index -gt 1 -and $stock.ListRows.Item($index-1).Range.Cells.Item(1,12).HasFormula) {
                $rank.FormulaR1C1 = $stock.ListRows.Item($index-1).Range.Cells.Item(1,12).FormulaR1C1
            }
        } else {
            $row.Cells.Item(1,3).Value2 = 0.0
            $formulas = @{
                4='=IF([@[Item / Supply]]="","",SUMPRODUCT(--(PurchaseTable[Item / Supply]=[@[Item / Supply]]),PurchaseTable[Quantity Purchased]))'
                5='=IF([@[Item / Supply]]="","",SUMPRODUCT(--(UsageTable[Item / Supply]=[@[Item / Supply]]),UsageTable[Quantity Taken])+N([@[Usage Adjustment]]))'
                6='=IF([@[Item / Supply]]="","",N([@[Opening Stock]])+[@[Total Purchased]]-[@[Total Used]]+N([@[Stock Adjustment]]))'
                8='=IF([@[Item / Supply]]="","",IF([@[Stock Remaining]]<0,"CHECK USAGE",IF([@[Stock Remaining]]<=N([@[Reorder Level]]),"REORDER","OK")))'
                9='=IF([@[Item / Supply]]="","",SUMPRODUCT(--(PurchaseTable[Item / Supply]=[@[Item / Supply]]),PurchaseTable[Total Cost (R)]))'
                12='=IF([@Status]="REORDER",COUNTIF(INDEX(StockTable[Status],1):[@Status],"REORDER"),"")'
            }
        }
        foreach ($column in $formulas.Keys) { $row.Cells.Item(1,$column).Formula2 = $formulas[$column] }
    } finally { $autoCorrect.AutoFillFormulasInLists = $autoFill }
}

function Save-Receipt([string]$Path, [datetime]$Date, [object[]]$Receipts, [string]$Tracker, $NewProduct = $null) {
    if (-not $Receipts.Count) { throw 'Preview at least one purchase.' }
    Invoke-Workbook $Path $true {
        param($book)
        $inventory = @(Get-Inventory $book $Tracker)
        if ($null -ne $NewProduct) {
            $levelProperty = $NewProduct.PSObject.Properties['ReorderLevel']
            $reorderText = if ($null -ne $levelProperty) { [string]$levelProperty.Value } else { '' }
            $product = New-HeimdallProduct $NewProduct.Item $NewProduct.Unit $inventory $Tracker $reorderText
            if ($Receipts.Count -ne 1 -or $Receipts[0].Item -cne $product.Item -or $Receipts[0].Unit -cne $product.Unit) {
                throw 'Preview the new product and its first purchase together.'
            }
        } else { $product = $null }
        $rawNames = @{}
        foreach ($receipt in $Receipts) {
            if ($null -ne $product) { $rawNames[$receipt.Item] = $product.Item; continue }
            $item = @($inventory | Where-Object { $_.Item -ceq $receipt.Item -and $_.Unit -ceq $receipt.Unit })
            if ($item.Count -ne 1) { throw "The item or unit changed for $($receipt.Item). Preview again." }
            $rawNames[$receipt.Item] = $item[0].RawItem
        }
        $orders = Get-OrderSettings $book
        $receivedOrders = @($rawNames.Values | Select-Object -Unique | Where-Object {
            $orders.ContainsKey($_) -and $orders[$_].Ordered
        })
        if ($receivedOrders.Count -or $null -ne $product) { Save-WorkbookBackup $book $Path }
        $layout = if ($Tracker -eq 'Stationery') {
            @{
                Table = 'StationeryPurchases'; Supplier = 3; Unit = 4; Quantity = 5; Price = 6; Total = 7; Buyer=8; Notes = 9
                Headers = @('Date Bought','Item / Supply','Supplier','Unit','Quantity','Unit Cost (R)','Total (R)','Purchased By','Notes')
            }
        } else {
            @{
                Table = 'PurchaseTable'; Supplier = 4; Unit = 6; Quantity = 5; Price = 7; Total = 8; Buyer=9; Notes = 10
                Headers = @('Date Purchased','Item / Supply','Category','Supplier','Quantity Purchased','Unit','Unit Price (R)','Total Cost (R)','Purchased By','Notes')
            }
        }
        $table = Get-LogTable $book 'Purchases' $layout.Table $layout.Headers
        if ($null -ne $product) { Add-HeimdallStockProduct $book $Tracker $product $table }
        $next = Get-NextLogRow $table @($layout.Unit, $layout.Total)
        $checks = @()
        foreach ($Receipt in $Receipts) {
            if ($next -le $table.ListRows.Count) { $cells = $table.ListRows.Item($next).Range }
            else { $cells = $table.ListRows.Add().Range }
            Write-LogDate $cells.Cells.Item(1, 1) $Date $book.Date1904
            Set-LiteralText $cells.Cells.Item(1, 2) $rawNames[$Receipt.Item]
            Set-LiteralText $cells.Cells.Item(1, $layout.Supplier) $Receipt.Supplier
            if ($Receipt.Buyer) { Set-LiteralText $cells.Cells.Item(1, $layout.Buyer) $Receipt.Buyer }
            if ($Tracker -eq 'Consumables' -and $Receipt.Category) { Set-LiteralText $cells.Cells.Item(1, 3) $Receipt.Category }
            $notes = @(if ($Receipt.Invoice) { "Invoice: $($Receipt.Invoice)" }
                       if ($Receipt.ActualPaid) { 'Unit cost calculated from the total paid.' }
                       if ($Receipt.PackSize -ne 1) { "$($Receipt.Packs) packs of $($Receipt.PackSize) stock units." })
            Set-LiteralText $cells.Cells.Item(1, $layout.Notes) (Add-HeimdallActorNote ($notes -join ' | '))
            $unitCell = $cells.Cells.Item(1, $layout.Unit)
            if (-not $unitCell.HasFormula) { Set-LiteralText $unitCell $Receipt.Unit }
            $cells.Cells.Item(1, $layout.Quantity).Value2 = [double]$Receipt.Quantity
            $cells.Cells.Item(1, $layout.Price).Value2 = [double]$Receipt.UnitCost
            $totalCell = $cells.Cells.Item(1, $layout.Total)
            if (-not $totalCell.HasFormula) {
                $quantityOffset = $layout.Quantity - $layout.Total
                $priceOffset = $layout.Price - $layout.Total
                $totalCell.FormulaR1C1 = "=ROUND(RC[$quantityOffset]*RC[$priceOffset],2)"
            }
            $checks += @{ Receipt=$Receipt; UnitCell=$unitCell; TotalCell=$totalCell }
            $lastRow = $cells.Row
            $next++
        }
        if ($Tracker -eq 'Stationery') {
            $coverage = @(Get-StationeryCoverageIssues $book $lastRow -Purchases)
            if ($coverage.Count) { throw "Stock Overview formulas may omit Purchases row $lastRow. No changes were saved." }
        }
        $book.Application.Calculate()
        foreach ($check in $checks) {
            $actual = $check.TotalCell.Value2
            if ([string]$check.UnitCell.Value2 -cne $check.Receipt.Unit -or
                $actual -isnot [double] -or [math]::Abs($actual - [double]$check.Receipt.Total) -gt 0.001) {
                throw "Excel calculated a different unit or total for $($check.Receipt.Item). No changes were saved."
            }
        }
        if ($null -ne $product) {
            $current = Get-Inventory $book $Tracker
            $added = @($current | Where-Object RawItem -CEQ $product.Item)
            if ($added.Count -ne 1 -or $added[0].OnHand -isnot [double] -or
                [math]::Abs($added[0].OnHand - [double]$Receipts[0].Quantity) -gt 0.00000001) {
                throw 'Excel did not show the first purchase in stock. No changes were saved.'
            }
            if ($null -ne $product.ReorderLevel -and -not [object]::Equals($added[0].ReorderLevel,$product.ReorderLevel)) {
                throw 'Excel did not show the previewed reorder level. No changes were saved.'
            }
            foreach ($before in $inventory) {
                $after = @($current | Where-Object RawItem -CEQ $before.RawItem)
                if ($after.Count -ne 1 -or -not [object]::Equals($after[0].OnHand,$before.OnHand)) {
                    throw 'Adding the new product changed existing stock balances. No changes were saved.'
                }
            }
        }
        if ($receivedOrders.Count) {
            $orderTable = $book.Worksheets.Item('Order Settings').ListObjects.Item('HeimdallOrderSettings')
            foreach ($name in $receivedOrders) {
                $orderTable.ListRows.Item($orders[$name].Row).Range.Cells.Item(1,4).Value2 = 'No'
            }
        }
        $auditDetails = @(
            "Receipt date: $($Date.ToString('yyyy-MM-dd'))"
            if ($null -ne $product) { "New stock product: $($product.Item) ($($product.Unit))" }
            if ($null -ne $product -and $null -ne $product.ReorderLevel) { "Reorder at: $($product.ReorderLevel) $($product.Unit)" }
            foreach ($receipt in $Receipts) {
                "$($receipt.Item): $($receipt.Quantity) $($receipt.Unit), supplier $($receipt.Supplier), total R$($receipt.Total)"
                if ($receipt.Invoice) { "Invoice: $($receipt.Invoice)" }
            }
        )
        Save-HeimdallWorkbook $book $Path $Tracker 'Receive' $Receipts.Count $auditDetails
    }
}

function Save-WorkbookBackup($Book, [string]$Path, [switch]$Correction) {
    $folder = Join-Path (Split-Path -Parent $Path) 'Heimdall Backups'
    $folder = Join-Path $folder $(if ($Correction) { 'Corrections' } else { 'Structural' })
    $stamp = (Get-LocalTime).ToString('yyyy-MM-dd_HHmmss_fff')
    $id = [guid]::NewGuid().ToString('N').Substring(0, 8)
    $name = [IO.Path]::GetFileNameWithoutExtension($Path)
    $backup = Join-Path $folder "$name - $stamp-$id.xlsx"
    try {
        [void][IO.Directory]::CreateDirectory($folder)
        $Book.SaveCopyAs($backup)
        if (-not [IO.File]::Exists($backup)) { throw 'Excel did not create the backup file.' }
    } catch {
        throw "Heimdall could not back up the workbook in '$folder'. No changes were saved. $($_.Exception.Message)"
    }
    $pattern = '^' + [regex]::Escape($name) + ' - \d{4}-\d{2}-\d{2}_\d{6}_\d{3}-[a-f0-9]{8}\.xlsx$'
    $backups = @(Get-ChildItem -LiteralPath $folder -File -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -match $pattern -and $_.LinkType -notin @('SymbolicLink','HardLink') } |
        Sort-Object Name -Descending)
    $firstDaily = @{}
    foreach ($file in $backups) {
        $day = $file.Name.Substring($name.Length + 3, 10)
        $firstDaily[$day] = $file.Name
    }
    $retired = @($backups | Select-Object -Skip 14 | Where-Object { $_.Name -notin $firstDaily.Values })
    foreach ($file in $retired) {
        try {
            Add-Type -AssemblyName Microsoft.VisualBasic
            [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($file.FullName, 'OnlyErrorDialogs', 'SendToRecycleBin')
        } catch {
            Write-Warning "An older Heimdall backup could not be recycled: $($file.FullName)"
        }
    }
}

function Get-StocktakeSheet($Book) {
    try { return ,$Book.Worksheets.Item('Stocktake Log') } catch { return $null }
}

function Get-StocktakeTable($Book, $Sheet) {
    $headers = @('Count Date','Item / Supply','Unit','Excel Count','Shelf Count','Adjustment','Reason')
    if ($null -eq $sheet) {
        $active = $Book.ActiveSheet
        $sheet = $Book.Worksheets.Add([Type]::Missing, $Book.Worksheets.Item($Book.Worksheets.Count))
        $sheet.Name = 'Stocktake Log'
        for ($col = 1; $col -le $headers.Count; $col++) { $sheet.Cells.Item(1, $col).Value2 = $headers[$col - 1] }
        $table = $sheet.ListObjects.Add(1, $sheet.Range('A1:G2'), [Type]::Missing, 1)
        $table.Name = 'HeimdallStocktake'
        $table.TableStyle = 'TableStyleMedium4'
        $sheet.Range('A:A').ColumnWidth = 16
        $sheet.Range('B:B').ColumnWidth = 43
        $sheet.Range('C:F').ColumnWidth = 14
        $sheet.Range('G:G').ColumnWidth = 48
        [void]$active.Activate()
    }
    Get-LogTable $Book 'Stocktake Log' 'HeimdallStocktake' $headers
}

function Save-Stocktake([string]$Path, [datetime]$Date, [object[]]$Entries, [string]$Tracker, [scriptblock]$ConfirmSetup) {
    Require-HeimdallUser -Admin
    if (-not $Entries.Count) { throw 'Preview at least one shelf count.' }
    Invoke-Workbook $Path $true {
        param($book)
        $book.Application.Calculate()
        $inventory = @(Get-Inventory $book $Tracker)
        $layout = Get-TrackerLayout $Tracker
        $stock = $book.Worksheets.Item('Stock Overview').ListObjects.Item($layout.Stock)
        $data = $stock.DataBodyRange.Value2
        $originalFormulas = $stock.DataBodyRange.Formula
        $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        $planned = @(
            foreach ($entry in $Entries) {
                if (-not $seen.Add($entry.RawItem)) { throw "Count $($entry.Item) only once in the batch." }
                $item = @($inventory | Where-Object { $_.RawItem -ceq $entry.RawItem -and $_.Unit -ceq $entry.Unit })
                if ($item.Count -ne 1 -or $item[0].OnHand -isnot [double] -or
                    [math]::Abs($item[0].OnHand - $entry.Before) -gt 0.00000001) {
                    throw "Excel changed the item, unit, or balance for $($entry.Item). Preview the batch again."
                }
                $balance = $null
                for ($row = 1; $row -le $stock.ListRows.Count; $row++) {
                    if ([string]$data[$row, 1] -ceq $entry.RawItem) {
                        $balance = $stock.DataBodyRange.Cells.Item($row, $layout.Balance)
                        break
                    }
                }
                if ($null -eq $balance -or -not $balance.HasFormula) { throw "The balance for $($entry.Item) needs an Excel formula." }
                try { $formula = [string]$balance.Formula2 }
                catch { throw 'This desktop Excel installation does not support the formula change Stocktake needs.' }
                if (-not $formula) { throw 'Excel did not return a compatible balance formula.' }
                $newFormula = ''
                if (-not $formula.Contains('HeimdallStocktake[Adjustment]')) {
                    if (-not $formula.StartsWith('=IF(', [StringComparison]::OrdinalIgnoreCase) -or -not $formula.EndsWith(')')) {
                        throw "Heimdall could not safely extend the balance formula for $($entry.Item)."
                    }
                    $itemRef = "$($layout.Stock)[[#This Row],[Item / Supply]]"
                    $term = '+SUMIF(HeimdallStocktake[Item / Supply],"="&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({0},"~","~~"),"*","~*"),"?","~?"),HeimdallStocktake[Adjustment])' -f $itemRef
                    $newFormula = $formula.Substring(0, $formula.Length - 1) + $term + ')'
                }
                [pscustomobject]@{ Entry = $entry; Balance = $balance; Formula = $newFormula }
            }
        )
        $log = Get-StocktakeSheet $book
        if ($null -eq $log -and ($null -eq $ConfirmSetup -or -not (& $ConfirmSetup $Path))) {
            throw 'Stocktake setup was cancelled. No changes were saved.'
        }
        if ($null -eq $log -or @($planned | Where-Object Formula).Count) { Save-WorkbookBackup $book $Path }
        $table = Get-StocktakeTable $book $log
        $next = Get-NextLogRow $table @()
        foreach ($line in $planned) {
            $entry = $line.Entry
            if ($line.Formula) { $line.Balance.Formula2 = $line.Formula }
            if ($next -le $table.ListRows.Count) { $cells = $table.ListRows.Item($next).Range }
            else { $cells = $table.ListRows.Add().Range }
            Write-LogDate $cells.Cells.Item(1, 1) $Date $book.Date1904
            Set-LiteralText $cells.Cells.Item(1, 2) $entry.RawItem
            Set-LiteralText $cells.Cells.Item(1, 3) $entry.Unit
            $cells.Cells.Item(1, 4).Value2 = [double]$entry.Before
            $cells.Cells.Item(1, 5).Value2 = [double]$entry.Counted
            $cells.Cells.Item(1, 6).Value2 = [double]$entry.Adjustment
            Set-LiteralText $cells.Cells.Item(1, 7) (Add-HeimdallActorNote $entry.Reason 'Approved by')
            $next++
        }
        $book.Application.Calculate()
        foreach ($line in $planned) {
            $actual = $line.Balance.Value2
            if ($actual -isnot [double] -or [math]::Abs($actual - $line.Entry.Counted) -gt 0.00000001) {
                throw "Excel did not produce the previewed balance for $($line.Entry.Item). No counts were saved."
            }
        }
        $savedFormulas = $stock.DataBodyRange.Formula
        for ($row=1; $row -le $stock.ListRows.Count; $row++) {
            $name = [string]$data[$row,1]
            if (-not $seen.Contains($name) -and [string]$savedFormulas[$row,$layout.Balance] -cne [string]$originalFormulas[$row,$layout.Balance]) {
                throw 'Excel also changed an uncounted item formula. No counts were saved.'
            }
        }
        $auditDetails = @(
            "Count date: $($Date.ToString('yyyy-MM-dd'))"
            foreach ($entry in $Entries) {
                "$($entry.Item): $($entry.Before) to $($entry.Counted) $($entry.Unit), adjustment $($entry.Adjustment). $($entry.Reason)"
            }
        )
        Save-HeimdallWorkbook $book $Path $Tracker 'Stocktake' $Entries.Count $auditDetails
    }
}

function Get-LocalTime {
    $zone = [TimeZoneInfo]::FindSystemTimeZoneById('South Africa Standard Time')
    return [TimeZoneInfo]::ConvertTimeFromUtc([datetime]::UtcNow, $zone)
}

function Get-RecentUsage($Book, [string]$Tracker, [int]$Limit = 30) {
    $columns = Get-TrackerLayout $Tracker
    $table = Get-UsageTable $Book $columns
    if ($table.ListRows.Count -eq 0) { return }
    $values = $table.DataBodyRange.Value2
    $first = $table.DataBodyRange.Row - 1
    $dateOffset = if ($Book.Date1904) { 1462 } else { 0 }
    $activity = 0
    for ($index = $table.ListRows.Count; $index -ge 1 -and $activity -lt $Limit; $index--) {
        $raw = @(for ($col = 1; $col -le $columns.Headers.Count; $col++) { ,$values[$index, $col] })
        if ([string]::IsNullOrWhiteSpace([string]$raw[1])) { continue }
        $date = $null
        if ($raw[0] -is [double]) {
            try { $date = [datetime]::FromOADate($raw[0] + $dateOffset).Date } catch {}
        }
        $dateLabel = if ($null -ne $date) { $date.ToString('dd MMM yyyy') } else { [string]$raw[0] }
        [pscustomobject]@{
            Index = $index; SheetRow = $first + $index; Original = $raw; Date = $date; DateLabel = $dateLabel
            Item = ([string]$raw[1]).Trim(); Person = [string]$raw[2]; Quantity = $raw[$columns.QuantityInLog - 1]
            Unit = [string]$raw[$columns.UnitInLog - 1]
            RecordedBy = (Get-UsageNoteParts ([string]$raw[6])).Recorder
        }
        $activity++
    }
}

function Get-CorrectionShortage($Stock, $Original, [double]$Quantity) {
    if ($Stock.OnHand -isnot [double]) { return }
    $alreadyCounted = if ($Stock.RawItem -ieq $Original.Original[1] -and $Original.Quantity -is [double]) {
        $Original.Quantity
    } else { 0 }
    $additional = $Quantity - $alreadyCounted
    $projected = $Stock.OnHand - $additional
    if ($additional -gt 0 -and $projected -lt 0) {
        [pscustomobject]@{ Item = $Stock.Item; OnHand = $Stock.OnHand; Projected = $projected }
    }
}

function Get-UsageNoteParts([string]$Notes) {
    $recorder = [regex]::Match($Notes, "\ARecorded by: ($script:HeimdallUsernamePattern)(?:\r?\n|\z)")
    if ($recorder.Success) { $Notes = $Notes.Substring($recorder.Length) }
    $audit = [regex]::Match($Notes, '(?m)^(?:Corrected|Voided) \d{4}-')
    if ($audit.Success) {
        return @{ Reason=$Notes.Substring(0,$audit.Index).Trim(); History=$Notes.Substring($audit.Index); Recorder=$recorder.Groups[1].Value }
    }
    return @{ Reason=$Notes.Trim(); History=''; Recorder=$recorder.Groups[1].Value }
}

function Correct-Usage([string]$Path, [string]$Tracker, $Original, [datetime]$Date, [string]$Person, [string]$Item, [double]$Quantity, [scriptblock]$ApproveShortage,
    [string]$Location, [string]$Reason, [switch]$Void) {
    Require-HeimdallUser -Admin
    $changeLocation = $PSBoundParameters.ContainsKey('Location')
    $changeReason = $PSBoundParameters.ContainsKey('Reason')
    $Person = $Person.Trim()
    if (-not $Person) { throw 'Enter the person who took the item.' }
    if ($Void) {
        if (-not $Reason.Trim()) { throw 'Enter a reason for the void.' }
        $Quantity = 0
    } elseif ($Quantity -le 0 -or [double]::IsNaN($Quantity) -or [double]::IsInfinity($Quantity)) {
        throw 'Enter a positive quantity.'
    }
    Invoke-Workbook $Path $true {
        param($book)
        $columns = Get-TrackerLayout $Tracker
        $stock = @(Get-Inventory $book $Tracker | Where-Object { $_.Item -ceq $Item })
        if ($stock.Count -ne 1) { throw 'Pick an item with a unique name in Stock Overview.' }
        $entry = [pscustomobject]@{ Person = $Person; Quantity = $Quantity; Unit = $stock[0].Unit }
        if (-not $entry.Unit -and $Item -ceq $Original.Item) { $entry.Unit = $Original.Unit }
        if (-not $entry.Unit) { throw 'Set a unit for this item in Stock Overview before changing the entry.' }

        $table = Get-UsageTable $book $columns
        $index = $Original.Index
        if ($index -lt 1 -or $index -gt $table.ListRows.Count) { throw 'This entry moved. Refresh and reselect it before editing.' }
        $cells = $table.ListRows.Item($index).Range
        $values = $cells.Value2
        for ($col = 1; $col -le $columns.Headers.Count; $col++) {
            $currentValue = $values[1, $col]
            if (-not [object]::Equals($currentValue, $Original.Original[$col - 1])) {
                throw 'This entry changed in Excel. Refresh and reselect it before editing.'
            }
        }
        if ($cells.Row -ne $Original.SheetRow) { throw 'This entry moved. Refresh and reselect it before editing.' }
        $beforeNote = Get-UsageNoteParts ([string]$values[1,7])
        $beforeLocation = [string]$values[1,6]
        $nextLocation = if ($changeLocation -and -not $Void) { $Location.Trim() } else { $beforeLocation }
        $nextReason = if ($changeReason -and -not $Void) { $Reason.Trim() } else { $beforeNote.Reason }
        if ($changeReason -and -not $Void -and $nextReason -match '(?im)^(Recorded by:|(?:Corrected|Voided) \d{4}-)') {
            throw 'Enter the reason without a recorder or audit heading.'
        }
        if ($Original.Date -eq $Date.Date -and $Original.Person -ceq $entry.Person -and $Original.Item -ceq $Item -and
            $Original.Quantity -eq $Quantity -and $Original.Unit -ceq $entry.Unit -and
            $beforeLocation -ceq $nextLocation -and $beforeNote.Reason -ceq $nextReason) {
            throw 'Change a field before saving the correction.'
        }
        $shortage = Get-CorrectionShortage $stock[0] $Original $Quantity
        if ($null -ne $shortage -and ($null -eq $ApproveShortage -or -not (& $ApproveShortage $shortage))) {
            throw 'Correction was not saved because it would take stock below zero.'
        }
        $stamp = (Get-LocalTime).ToString('yyyy-MM-dd HH:mm')
        $verb = if ($Void) { 'Voided' } else { 'Corrected' }
        $audit = "$verb $stamp (SAST). Operator: $($script:HeimdallSession.Name) ($([Environment]::UserName)@$([Environment]::MachineName)). Previous: $($Original.DateLabel) | $($Original.Person) | $($Original.Quantity) $($Original.Unit) | $($Original.Original[1]) | $beforeLocation | $($beforeNote.Reason)."
        if ($Void) { $audit += " Void reason: $($Reason.Trim())." }
        $recordedBy = if ($beforeNote.Recorder) { "Recorded by: $($beforeNote.Recorder)" }
        $notes = (@($recordedBy,$nextReason,$beforeNote.History,$audit) | Where-Object { $_ }) -join [Environment]::NewLine
        if ($notes.Length -gt 32767) { throw 'The Notes cell is full. Save the existing notes elsewhere before correcting this entry.' }

        Save-WorkbookBackup $book $Path -Correction
        Write-UsageRow $cells $columns $Date $book.Date1904 $entry $stock[0].RawItem
        if ($changeLocation -and -not $Void) {
            if ($nextLocation) { Set-LiteralText $cells.Cells.Item(1,6) $nextLocation }
            else { [void]$cells.Cells.Item(1,6).ClearContents() }
        }
        Set-LiteralText $cells.Cells.Item(1, 7) $notes
        if ($Tracker -eq 'Stationery') { Assert-StationeryCoverage $book $cells.Row }
        $book.Application.Calculate()
        Save-HeimdallWorkbook $book $Path $Tracker $verb 1 @(
            "Usage Log row $($Original.SheetRow)"
            $audit
            "Updated: $($Date.ToString('yyyy-MM-dd')) | $($entry.Person) | $Quantity $($entry.Unit) | $Item | $nextLocation | $nextReason"
        )
    }
}

function Get-TrackerHealth($Book, [string]$Tracker, [object[]]$Inventory) {
    $layout = Get-TrackerLayout $Tracker
    $names = @{}
    foreach ($item in $Inventory) { $names[$item.RawItem] = $true }
    $checks = [Collections.Generic.List[object]]::new()
    $people = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $thresholds = $Book.Worksheets.Item('Stock Overview').ListObjects.Item($layout.Stock)
    $stock = $thresholds.DataBodyRange.Value2
    $stockFormulas = $thresholds.DataBodyRange.Formula
    $thresholdColumn = if ($Tracker -eq 'Stationery') { 5 } else { 7 }
    $missing = 0
    for ($i = 1; $i -le $thresholds.ListRows.Count; $i++) {
        $itemName = ([string]$stock[$i, 1]).Trim()
        if (-not $itemName) { continue }
        if ($null -eq $stock[$i, $thresholdColumn]) { $missing++ }
        $formula = [string]$stockFormulas[$i, $layout.Balance]
        if ($formula -like '*#REF!*') {
            $checks.Add([pscustomobject]@{
                Area = 'Stock Overview'; Item = $itemName
                Finding = "Broken balance formula: $itemName. If Stocktake Log was removed, check Heimdall Backups."
            })
        }
    }
    if ($missing) {
        $checks.Add([pscustomobject]@{ Area = 'Stock Overview'; Finding = "$missing item(s) have no reorder level." })
    }
    foreach ($item in $Inventory) {
        if (-not $item.StockUnit) {
            $text = if ($item.Unit) { "Missing stock unit: $($item.Item). Recent usage uses $($item.Unit)." } else { "Missing unit: $($item.Item)" }
            $checks.Add([pscustomobject]@{ Area = 'Stock Overview'; Finding = $text; Item = $item.Item })
        }
        if ($item.OnHand -is [double] -and $item.OnHand -lt 0) {
            $checks.Add([pscustomobject]@{ Area = 'Stock Overview'; Finding = "Negative stock: $($item.Item) ($($item.OnHand))"; Item = $item.Item })
        }
    }
    $usage = Get-UsageTable $Book $layout
    $lastUsageRow = 0
    if ($usage.ListRows.Count) {
        $values = $usage.DataBodyRange.Value2
        $first = $usage.DataBodyRange.Row
        for ($i = 1; $i -le $usage.ListRows.Count; $i++) {
            $name = [string]$values[$i, 2]
            if (-not $name.Trim()) { continue }
            $row = $first + $i - 1
            $lastUsageRow = $row
            $person = ([string]$values[$i, 3]).Trim()
            if ($person) { [void]$people.Add($person) }
            if (-not $names.ContainsKey($name)) {
                $checks.Add([pscustomobject]@{ Area = "Usage Log $row"; Finding = "Item doesn't match Stock Overview: $name"; UsageRow = $row })
            }
        }
    }
    if ($Tracker -eq 'Stationery') {
        $coverage = @(Get-StationeryCoverageIssues $Book $lastUsageRow)
        if ($coverage.Count) {
            $checks.Add([pscustomobject]@{ Area = 'Stock Overview'; Finding = "Used formulas may omit Usage Log row ${lastUsageRow}. Review stock rows $($coverage -join ', ')." })
        }
    }
    $purchaseTable = if ($Tracker -eq 'Stationery') { 'StationeryPurchases' } else { 'PurchaseTable' }
    $purchase = $Book.Worksheets.Item('Purchases').ListObjects.Item($purchaseTable)
    if ($purchase.ListRows.Count) {
        $values = $purchase.DataBodyRange.Value2
        $formulas = $purchase.DataBodyRange.Formula
        $first = $purchase.DataBodyRange.Row
        $total = if ($Tracker -eq 'Stationery') { 7 } else { 8 }
        $unit = if ($Tracker -eq 'Stationery') { 4 } else { 6 }
        for ($i = 1; $i -le $purchase.ListRows.Count; $i++) {
            $name = [string]$values[$i, 2]
            if (-not $name.Trim()) { continue }
            $row = $first + $i - 1
            if (-not $names.ContainsKey($name)) {
                $checks.Add([pscustomobject]@{ Area="Purchases $row"; Finding="Item doesn't match Stock Overview: $name" })
            }
            if ($values[$i, $total] -is [double] -and -not ([string]$formulas[$i, $total]).StartsWith('=')) {
                $checks.Add([pscustomobject]@{ Area = "Purchases $row"; Finding = 'The line total is a fixed value.' })
            }
            if ($values[$i, $unit] -is [double]) {
                $checks.Add([pscustomobject]@{ Area = "Purchases $row"; Finding = "Numeric unit: $($values[$i, $unit])" })
            }
        }
    }
    foreach ($source in @(
        @{Sheet='Stocktake Log';Table='HeimdallStocktake';Column=2},
        @{Sheet='Order Settings';Table='HeimdallOrderSettings';Column=1}
    )) {
        try { $sheet = $Book.Worksheets.Item($source.Sheet) } catch { continue }
        try { $table = $sheet.ListObjects.Item($source.Table) }
        catch {
            $checks.Add([pscustomobject]@{ Area=$source.Sheet; Finding="Expected table $($source.Table) is missing." })
            continue
        }
        if (-not $table.ListRows.Count) { continue }
        $data = $table.DataBodyRange.Value2
        $first = $table.DataBodyRange.Row
        for ($i = 1; $i -le $table.ListRows.Count; $i++) {
            $name = [string]$data[$i,$source.Column]
            if ($name.Trim() -and -not $names.ContainsKey($name)) {
                $checks.Add([pscustomobject]@{ Area="$($source.Sheet) $($first+$i-1)"; Finding="Item doesn't match Stock Overview: $name" })
            }
        }
    }
    try {
        $aliases = Get-WorkbookAliases $Book
        $stockKeys = @($Inventory | ForEach-Object { Normalize-Name $_.Item })
        foreach ($alias in $aliases.Keys) {
            if ($aliases[$alias] -notin $stockKeys) {
                $checks.Add([pscustomobject]@{ Area='Aliases'; Finding="Shortcut '$alias' points to missing item '$($aliases[$alias])'." })
            }
        }
    } catch { $checks.Add([pscustomobject]@{ Area='Aliases'; Finding=$_.Exception.Message }) }
    return [pscustomobject]@{ Checks = $checks.ToArray(); People = @($people | Sort-Object) }
}

function Get-LastCounted($Book) {
    $dates = @{}
    try { $table = $Book.Worksheets.Item('Stocktake Log').ListObjects.Item('HeimdallStocktake') }
    catch { return $dates }
    if ($table.ListRows.Count) {
        $rows = $table.DataBodyRange.Value2
        $offset = if ($Book.Date1904) { 1462 } else { 0 }
        for ($i=1; $i -le $table.ListRows.Count; $i++) {
            $name = [string]$rows[$i,2]
            $date = $rows[$i,1]
            if ($name -and $date -is [double] -and (-not $dates.ContainsKey($name) -or $date -gt $dates[$name])) { $dates[$name] = $date }
        }
        foreach ($name in @($dates.Keys)) {
            try { $dates[$name] = [datetime]::FromOADate($dates[$name]+$offset).ToString('dd MMM yy') }
            catch { $dates[$name] = '' }
        }
    }
    return $dates
}

function Get-SharedEntrySettings($Book) {
    $settings = @{}
    try { $table = $Book.Worksheets.Item('Heimdall Settings').ListObjects.Item('HeimdallEntrySettings') }
    catch { return $settings }
    if ($table.ListRows.Count) {
        $rows = $table.DataBodyRange.Value2
        for ($i=1; $i -le $table.ListRows.Count; $i++) {
            $key = [string]$rows[$i,1]
            $value = [string]$rows[$i,2]
            if ($key -and $value) { $settings[$key] = @($settings[$key] | Where-Object { $_ }) + $value }
        }
    }
    return $settings
}

function Save-SharedEntrySettings([string]$Path, [string]$Tracker, [hashtable]$Settings) {
    Require-HeimdallUser -Admin
    Invoke-Workbook $Path $true {
        param($book)
        [void]@(Get-Inventory $book $Tracker)
        Save-WorkbookBackup $book $Path
        $headers = @('Setting','Value')
        try { $sheet = $book.Worksheets.Item('Heimdall Settings') } catch { $sheet = $null }
        if ($null -eq $sheet) {
            $active = $book.ActiveSheet
            $sheet = $book.Worksheets.Add([Type]::Missing,$book.Worksheets.Item($book.Worksheets.Count))
            $sheet.Name = 'Heimdall Settings'
            $sheet.Range('A1').Value2 = $headers[0]
            $sheet.Range('B1').Value2 = $headers[1]
            $table = $sheet.ListObjects.Add(1,$sheet.Range('A1:B2'),[Type]::Missing,1)
            $table.Name = 'HeimdallEntrySettings'
            $sheet.Range('A:B').ColumnWidth = 38
            [void]$active.Activate()
        }
        $table = Get-LogTable $book 'Heimdall Settings' 'HeimdallEntrySettings' $headers
        if ($table.ListRows.Count) { [void]$table.DataBodyRange.ClearContents() }
        $next=1
        foreach ($key in ($Settings.Keys | Sort-Object)) {
            foreach ($value in $Settings[$key]) {
                if ($next -le $table.ListRows.Count) { $row=$table.ListRows.Item($next).Range }
                else { $row=$table.ListRows.Add().Range }
                Set-LiteralText $row.Cells.Item(1,1) $key
                Set-LiteralText $row.Cells.Item(1,2) $value
                $next++
            }
        }
        Save-HeimdallWorkbook $book $Path $Tracker 'Shared entry settings' ($next-1)
    }
}

function Get-TrackerSnapshot($Book, [string]$Tracker, [switch]$ScanHealth) {
    $inventory = @(Get-Inventory $Book $Tracker)
    $activityError = ''
    $healthError = ''
    try { $recent = @(Get-RecentUsage $Book $Tracker ([int]::MaxValue)) }
    catch {
        $recent = @()
        $activityError = $_.Exception.Message
    }
    $health = @{ Checks = @(); People = @($recent | ForEach-Object Person | Where-Object { $_ } | Sort-Object -Unique) }
    if ($ScanHealth) {
        try { $health = Get-TrackerHealth $Book $Tracker $inventory }
        catch { $healthError = $_.Exception.Message }
    }
    $history = Get-PurchaseHistory $Book $Tracker
    $orders = Get-OrderSettings $Book
    $counts = Get-LastCounted $Book
    $stockNames = @{}
    foreach ($item in $inventory) { $stockNames[$item.RawItem] = $true }
    $unmatched = @($recent | Where-Object { -not $stockNames.ContainsKey([string]$_.Original[1]) }).Count
    $dailyUsage = @{}
    $usageCounts = @{}
    $today = (Get-LocalTime).Date
    $start = $today.AddDays(-29)
    foreach ($entry in $recent) {
        if ($null -ne $entry.Date -and $entry.Date -ge $start -and $entry.Date -le $today -and $entry.Quantity -is [double]) {
            $key = [string]$entry.Original[1]
            $dailyUsage[$key] = [double]$dailyUsage[$key] + $entry.Quantity
            if ($entry.Quantity -gt 0) { $usageCounts[$key] = [int]$usageCounts[$key] + 1 }
        }
    }
    foreach ($item in $inventory) {
        $settings = $orders[$item.RawItem]
        $prior = $history.Items[$item.RawItem]
        $target = $null
        $minimum = $null
        $preferred = ''
        $supplier = if ($null -ne $prior) { $prior.Supplier } else { '' }
        $ordered = $false
        if ($null -ne $settings) {
            $target = $settings.Target
            $minimum = $settings.Minimum
            $preferred = $settings.Supplier
            if ($preferred) { $supplier = $preferred }
            $ordered = $settings.Ordered
        }
        $suggested = $null
        if ($target -is [double] -and $item.OnHand -is [double]) {
            $suggested = [math]::Max(0, $target - $item.OnHand)
            if ($suggested -gt 0 -and $minimum -is [double]) { $suggested = [math]::Max($suggested,$minimum) }
        }
        $cover = if ($item.OnHand -is [double] -and $dailyUsage[$item.RawItem] -gt 0) {
            [math]::Round([math]::Max(0, $item.OnHand) * 30 / $dailyUsage[$item.RawItem], 1)
        }
        $item | Add-Member -NotePropertyMembers @{
            OrderTarget=$target; PreferredSupplier=$preferred; Supplier=$supplier; Ordered=$ordered; ToBuy=$suggested
            DaysOfCover=$cover; LastCounted=$counts[$item.RawItem]; MinimumOrder=$minimum
            UsageEntries30Days=$(if (-not $activityError) { [int]$usageCounts[$item.RawItem] })
            OrderStatus=$(if ($ordered) { 'Ordered' } elseif ($null -eq $target) { 'Set target' } else { 'Open' })
        }
    }
    $aliases = @{}
    $aliasError = ''
    try { $aliases = Get-WorkbookAliases $Book } catch { $aliasError = $_.Exception.Message }
    [pscustomobject]@{
        Inventory = $inventory; Recent = $recent; Health = $health
        ActivityError = $activityError; HealthError = $healthError; HealthScanned = [bool]$ScanHealth
        Aliases=$aliases; AliasError=$aliasError; PurchaseHistory=$history; UnmatchedUsage=$unmatched
        EntrySettings=(Get-SharedEntrySettings $Book)
    }
}

function New-PeriodWorkbook([string]$Path, [string]$Destination, [string]$Tracker, [string]$ExpectedHash) {
    Require-HeimdallUser -Admin
    if ([IO.Path]::GetExtension($Destination) -ine '.xlsx' -or [IO.File]::Exists($Destination)) {
        throw 'Choose a new .xlsx filename for the next period.'
    }
    $folder = Split-Path -Parent $Destination
    $draft = Join-Path $folder ("Heimdall rollover $([guid]::NewGuid().ToString('N')).xlsx")
    try {
        [IO.File]::Copy($Path,$draft,$false)
        if ((Get-FileHash -LiteralPath $draft).Hash -ne $ExpectedHash) { throw 'The source changed. Preview the rollover again.' }
        Invoke-Workbook $draft $true {
            param($book)
            $layout=Get-TrackerLayout $Tracker
            $inventory=@(Get-Inventory $book $Tracker)
            $bad=@($inventory | Where-Object { $_.OnHand -isnot [double] -or $_.OnHand -lt 0 })
            if ($bad.Count) { throw "Fix missing or negative balances before rolling over: $($bad.Item -join ', ')." }
            $balances=@{}
            foreach ($item in $inventory) { $balances[$item.RawItem]=$item.OnHand }
            $stock=$book.Worksheets.Item('Stock Overview').ListObjects.Item($layout.Stock)
            $values=$stock.DataBodyRange.Value2
            $opening=if ($Tracker -eq 'Stationery') { 4 } else { 3 }
            $openingHeader=if ($Tracker -eq 'Stationery') { 'Opening Qty' } else { 'Opening Stock' }
            if ($stock.ListColumns.Item($opening).Name -ne $openingHeader) { throw 'Opening quantity column has changed.' }
            if ($Tracker -eq 'Consumables' -and ($stock.ListColumns.Item(10).Name -ne 'Usage Adjustment' -or
                $stock.ListColumns.Item(11).Name -ne 'Stock Adjustment')) { throw 'Legacy adjustment columns have changed.' }
            for ($i=1; $i -le $stock.ListRows.Count; $i++) {
                $item=[string]$values[$i,1]
                if (-not $balances.ContainsKey($item)) { continue }
                $stock.DataBodyRange.Cells.Item($i,$opening).Value2=[double]$balances[$item]
                if ($Tracker -eq 'Consumables') {
                    [void]$stock.DataBodyRange.Cells.Item($i,10).ClearContents()
                    [void]$stock.DataBodyRange.Cells.Item($i,11).ClearContents()
                }
            }
            $purchases=if ($Tracker -eq 'Stationery') {'StationeryPurchases'} else {'PurchaseTable'}
            $tables=@($book.Worksheets.Item('Purchases').ListObjects.Item($purchases))
            $tables += Get-UsageTable $book $layout
            $log=Get-StocktakeSheet $book
            if ($null -ne $log) { $tables += Get-StocktakeTable $book $log }
            foreach ($table in $tables) {
                if (-not $table.ListRows.Count) { continue }
                # Keep the calculated unit and line-total columns, and erase the archived transaction inputs.
                $constants=$null
                try { $constants=$table.DataBodyRange.SpecialCells(2) } catch {}
                if ($null -ne $constants) { [void]$constants.ClearContents() }
            }
            $book.Application.Calculate()
            foreach ($item in @(Get-Inventory $book $Tracker)) {
                if ($item.OnHand -ne $balances[$item.RawItem]) { throw "Closing stock did not carry forward for $($item.Item)." }
            }
            if (@(Get-RecentUsage $book $Tracker 1).Count -or (Get-PurchaseHistory $book $Tracker).Entries.Count -or (Get-LastCounted $book).Count) {
                throw 'The new file still contains transaction rows.'
            }
            $book.Save()
        }
        [IO.File]::Move($draft,$Destination)
        Write-HeimdallLog 'writes.jsonl' @{Workbook=$Destination;Tracker=$Tracker;Operation='New period copy';Rows=0
            Actor=$script:HeimdallSession.Name; Role=$script:HeimdallSession.Role}
    } finally {
        if ([IO.File]::Exists($draft)) { [IO.File]::Delete($draft) }
    }
}

function Get-WorkbookChoice([string]$Folder, [string]$Tracker, [string]$Default) {
    $file = Join-Path $Folder "$Tracker.txt"
    if ([IO.File]::Exists($file)) {
        $stored = [IO.File]::ReadAllText($file).Trim()
        if ($stored -and [IO.Path]::GetExtension($stored) -ieq '.xlsx') { return $stored }
    }
    return $Default
}

function Save-LocalSetting([string]$Folder, [string]$Name, [string]$Value) {
    [void][IO.Directory]::CreateDirectory($Folder)
    $file = Join-Path $Folder $Name
    $temp = Join-Path $Folder ([guid]::NewGuid().ToString() + '.tmp')
    try {
        [IO.File]::WriteAllText($temp, $Value)
        if ([IO.File]::Exists($file)) { [IO.File]::Replace($temp, $file, "$temp.bak") }
        else { [IO.File]::Move($temp, $file) }
    } finally {
        [IO.File]::Delete($temp)
        [IO.File]::Delete("$temp.bak")
    }
}

function Save-WorkbookChoice([string]$Folder, [string]$Tracker, [string]$Path) {
    Save-LocalSetting $Folder "$Tracker.txt" $Path
}

function Get-EntryDefaults([string]$Folder, [string]$Tracker) {
    $file = Join-Path $Folder "$Tracker-usage.json"
    if ([IO.File]::Exists($file)) {
        try { return ([IO.File]::ReadAllText($file) | ConvertFrom-Json) } catch {}
    }
    return @{ Location = 'Office'; Reason = 'General top up' }
}

function Get-EntryLists([string]$Folder, [string]$Tracker) {
    $lists = @{
        Locations=@('Office','Tech office','Meeting room','Reception')
        Reasons=@('General top up','Daily use','Meeting','Event','Replacement')
        CountReasons=@('Routine stocktake','Damaged stock','Missing stock','Counting correction','Found stock')
    }
    if ($Tracker -eq 'Stationery') {
        $lists.Locations += 'Suite 1'
        $lists.Reasons += 'Packing or mailing'
    } else {
        $lists.Locations += 'Kitchen'
        $lists.Reasons += 'Cleaning'
    }
    $path = Join-Path $Folder "$Tracker-lists.json"
    if ([IO.File]::Exists($path)) {
        try {
            $stored = [IO.File]::ReadAllText($path) | ConvertFrom-Json
            foreach ($key in @('Locations','Reasons','CountReasons')) {
                $values = @($stored.$key | Where-Object { $_ -is [string] -and $_.Trim() } | ForEach-Object { $_.Trim() })
                if ($values.Count) { $lists[$key] = $values }
            }
        } catch {}
    }
    return $lists
}

