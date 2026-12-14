[CmdletBinding()]
param([switch]$LibraryOnly)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Get-HeimdallMarkup([string]$Name) {
    [IO.File]::ReadAllText((Join-Path (Join-Path $PSScriptRoot 'Views') $Name))
}

function Set-HeimdallWindowIcon($Target) {
    if (-not [IO.File]::Exists($iconPath)) { return }
    $Target.Icon = [Windows.Media.Imaging.BitmapFrame]::Create([Uri]::new($iconPath,[UriKind]::Absolute))
    if ('Heimdall.Taskbar' -as [type]) {
        $Target.Add_SourceInitialized({
            param($sender,$eventArgs)
            try {
                $handle = [Windows.Interop.WindowInteropHelper]::new($sender).Handle
                [Heimdall.Taskbar]::SetWindow($handle,$taskbarCommand,$iconPath)
            } catch { Write-HeimdallLog 'runtime.jsonl' @{Event='Taskbar icon';Error=$_.Exception.Message} }
        })
    }
}

$instanceMutex = $null
try {
    . (Join-Path $PSScriptRoot 'Heimdall.Core.ps1')
    if ($LibraryOnly) { return }
    $instanceMutex = Enter-HeimdallInstance
    if ($null -eq $instanceMutex) {
        Add-Type -AssemblyName PresentationFramework
        [void][Windows.MessageBox]::Show('Heimdall is already running. Switch to the open window.', 'Heimdall', 'OK', 'Information')
        return
    }
    $hasExcel = $null -ne [Type]::GetTypeFromProgID('Excel.Application')
Add-Type -AssemblyName PresentationFramework
[xml]$layout = (Get-HeimdallMarkup 'heimdall.xaml')
$reader = [Xml.XmlNodeReader]::new($layout)
try { $window = [Windows.Markup.XamlReader]::Load($reader) } finally { $reader.Dispose() }
$iconPath = Join-Path $PSScriptRoot 'Heimdall.ico'
$taskbarCommand = '"{0}" -NoProfile -WindowStyle Hidden -STA -ExecutionPolicy Bypass -File "{1}"' -f (
    Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'), (Join-Path $PSScriptRoot 'Heimdall.ps1')
try {
    if (-not ('Heimdall.Taskbar' -as [type])) { Add-Type -Path (Join-Path $PSScriptRoot 'Heimdall.Taskbar.cs') }
} catch {
    Write-HeimdallLog 'runtime.jsonl' @{Event='Taskbar setup';Error=$_.Exception.Message}
}
Set-HeimdallWindowIcon $window
$controls = @{}
foreach ($name in @('BrandLogo','Tracker','TrackerLabel','TrackerDescription','Browse','WorkbookPath','Message','Example','UsageDate','EntryMode',
        'WorkspaceScroll','WorkspaceLayout','Settings','SignedIn','SwitchAccount','ManageAccounts','OpenAudit','WorkbookName','WorkbookDetails','WorkbookBar',
        'ToggleSidebar','Sidebar','SidebarColumn','SidebarGap','WelcomeBanner','WelcomeText','WelcomeIcon','WelcomeOffset',
        'EntryCard','BrowseCard','ReceiptExtras','NavOverview','NavStock','NavActivity','NavHealth','NavTake','NavReceive','NavStocktake','NavRequests',
        'NavAttention','AttentionTab','OverviewAttention','AttentionList','AttentionStatus','AttentionActivity','AttentionActivityStatus',
        'RefreshAttention','GoToAttention','AttentionAudit',
        'RequestsTab','RequestList','RequestStatus','NewRequest','NewSuggestion','RequestsHeading','RequestsDescription','RequestBrandLogo',
        'GetRequestForm','ImportRequest','FulfilRequest','DeclineRequest',
        'TakeTab','TakeMode','QuickTab','MessageTab','StockTab','QuickItem','QuickPerson','QuickQuantity','Location','Reason','PreviewContext',
        'EntryTitle','ReceiveTab','ReceiveItem','ReceiveNewProduct','NewProductFields','NewProductName','NewProductUnit',
        'NewProductReorderField','NewProductReorder',
        'Supplier','ReceiveQuantity','UnitCost','Invoice','UsageDetails','EntryDateLabel','PurchasePreview',
        'TotalPaid','Buyer','Category','ReceiptCategory','PackSize','PriceHistory','Reports','ExtendStationery',
        'StocktakeTab','StocktakeItem','ShelfCount','CountReason','CountPreview',
        'BatchCount','BatchReceive','EditReorder','CopyOrderList','ReceiveReorder','StockFilter','StockSort',
        'RepeatLast','AddBasket','ClearBasket','BasketStatus',
        'ActivitySearch','CopyUsageReport',
        'CreateAliases','RepairNames','RenameItem',
        'Preview','Rows','Save','Status','StatusPanel','Refresh','Search','Stock','StockStatus','CopyItem',
        'ActivityTab','Activity','ActivityStatus','RefreshActivity','EditEntry','HealthTab','Health','HealthStatus','RefreshHealth',
        'OverviewTab','OverviewTitle','OverviewItemCount','OverviewReorderCount','OverviewHealthCount','OverviewStatus',
        'OverviewActivityLabel','Reorders','OverviewRecent','RefreshOverview','ViewReorder','OverviewStock','OverviewHealth',
        'OverviewActivity','CorrectLatest','ReviewFinding','OverviewCount')) {
    $controls[$name] = $window.FindName($name)
}
$controls.WelcomeIcon.Source = $window.Icon
$controls.BrandLogo.Source = $window.Icon
$controls.RequestBrandLogo.Source = $window.Icon
$welcomeTimer = [Windows.Threading.DispatcherTimer]::new()
$welcomeTimer.Interval = [timespan]::FromMilliseconds(2300)
$welcomeTimer.Add_Tick({ Hide-HeimdallWelcome })
$root = $PSScriptRoot
$workspaceFolder = Split-Path -Parent (Split-Path -Parent $root)
$preferences = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'VonD Office Stock'
$accountsPath = Join-Path $preferences 'accounts.json'
$rememberedUsernamePath = Join-Path $preferences 'last-username.txt'
$requestsPath = Join-Path $preferences 'stock-requests.json'
$requestFormPath = Join-Path (Split-Path -Parent $root) 'Stock Request Form.html'
$desktop = @{ SidebarExpanded=$true; Maximized=$false }
$paths = @{
    Consumables = ''
    Stationery = ''
}
$workbookFolders = @{}
$configured = $null
$workbookConfig = Join-Path $root 'Workbook Paths.json'
if ([IO.File]::Exists($workbookConfig)) {
    try { $configured = [IO.File]::ReadAllText($workbookConfig) | ConvertFrom-Json } catch {}
}
foreach ($kind in @('Consumables', 'Stationery')) {
    $workbookFolders[$kind] = $workspaceFolder
    if ($null -ne $configured -and $null -ne $configured.PSObject.Properties[$kind]) {
        try {
            $candidate = [IO.Path]::GetFullPath((Join-Path $root ([string]$configured.$kind)))
            if ([IO.Path]::GetExtension($candidate) -ieq '.xlsx') {
                $directory = [IO.Path]::GetDirectoryName($candidate)
                if ([IO.Directory]::Exists($directory)) { $workbookFolders[$kind] = $directory }
                if ([IO.File]::Exists($candidate)) { $paths[$kind] = $candidate }
                else {
                    $besideApp = Join-Path $workspaceFolder ([IO.Path]::GetFileName($candidate))
                    if ([IO.File]::Exists($besideApp)) { $paths[$kind] = $besideApp }
                }
            }
        } catch {}
    }
    $local = @(Get-ChildItem -LiteralPath $root -File -Filter "*$kind*.xlsx" | Where-Object { $_.Name -notlike '~$*' })
    if (-not $paths[$kind] -and $local.Count -eq 1) { $paths[$kind] = $local[0].FullName }
    try {
        $saved = Get-WorkbookChoice $preferences $kind $paths[$kind]
        if ([IO.File]::Exists($saved)) { $paths[$kind] = $saved }
    } catch {}
}
$state = @{ Tracker = ''; Rows = $null; Receipt = $null; Stocktake = $null; Date = $null; Inventory = @(); Snapshot=$null; PreviewPath = ''; Details = $null; Shortages = @(); Basket=@(); HealthCache=@{}; SettingsPath=''; StockReadMessage='' }
$controls.UsageDate.SelectedDate = (Get-LocalTime).Date

function Set-HeimdallStatus([string]$Message, [string]$Kind = '') {
    $colors = switch ($Kind) {
        'Saved' { @('#0F2A1F','#6EE7B7') }
        'Error' { @('#2A1512','#FF9B8A') }
        'Warning' { @('#2B2414','#F5C978') }
        default { @('Transparent','#E5E7EB') }
    }
    $controls.StatusPanel.Background = $colors[0]
    $controls.Status.Foreground = $colors[1]
    $controls.Status.Text = $Message
    $controls.StatusPanel.Visibility = if ($Message) { 'Visible' } else { 'Collapsed' }
}

function Clear-Preview {
    $state.Rows = $null
    $state.Receipt = $null
    $state.NewProduct = $null
    $state.Stocktake = $null
    $state.PreviewPath = ''
    $state.Details = $null
    $state.Shortages = @()
    $controls.Rows.ItemsSource = $null
    $controls.PurchasePreview.ItemsSource = $null
    $controls.CountPreview.ItemsSource = $null
    $controls.PreviewContext.Text = if ($controls.StocktakeTab.IsSelected) { 'Stocktake to save' }
        elseif ($controls.ReceiveTab.IsSelected) { 'Purchase to save' } else { 'Entries to save' }
    $controls.Save.IsEnabled = $false
    $controls.Save.IsDefault = $false
    $controls.Preview.IsDefault = $true
    Set-HeimdallStatus ''
}

function Enable-SavePreview {
    $controls.Save.IsEnabled = $true
    $controls.Preview.IsDefault = $false
    $controls.Save.IsDefault = $true
}

function Update-Basket {
    $controls.ClearBasket.IsEnabled = $state.Basket.Count -gt 0
    $controls.BasketStatus.Text = if ($state.Basket.Count) { "$($state.Basket.Count) items queued" } else { '' }
    $controls.BasketStatus.ToolTip = ($state.Basket | ForEach-Object { "$($_.Quantity) x $($_.Item)" }) -join [Environment]::NewLine
    Clear-Preview
}

function Get-ActiveItemPicker {
    if ($controls.StocktakeTab.IsSelected) { return $controls.StocktakeItem }
    if ($controls.ReceiveTab.IsSelected) { return $controls.ReceiveItem }
    return $controls.QuickItem
}

function Show-Stock {
    $query = $controls.Search.Text.Trim()
    $filter = $controls.StockFilter.SelectedIndex
    $property, $order = $controls.StockSort.SelectedItem.Tag -split ':',2
    $items = @($state.Inventory | Where-Object {
        $_.Item.IndexOf($query, [StringComparison]::OrdinalIgnoreCase) -ge 0 -and
        ($filter -eq 0 -or ($filter -eq 1 -and $_.Flag -eq 'Reorder') -or ($filter -eq 2 -and $_.Flag -in @('Check','Set up')))
    } | Sort-Object -Property @{Expression=$property; Descending=($order -eq 'desc')},Item)
    $controls.Stock.ItemsSource = $items
    $picker = Get-ActiveItemPicker
    if ($null -ne $picker.SelectedItem) {
        $controls.Stock.SelectedItem = $items | Where-Object { $_.Item -ceq $picker.SelectedItem.Item } | Select-Object -First 1
    }
    $controls.StockStatus.Text = if ($items.Count -eq 0 -and $state.Inventory.Count -gt 0) {
        'No items match your search and filter.'
    } else { "$($items.Count) of $($state.Inventory.Count) items" }
}

function Read-Tracker([string]$Tracker, [string]$Path, [switch]$ScanHealth) {
    Require-HeimdallStockOperator
    if (-not [IO.File]::Exists($path)) { throw "Choose the $tracker workbook." }
    $window.Cursor = [Windows.Input.Cursors]::Wait
    $controls.OverviewStatus.Text = 'Loading workbook...'
    $controls.StockStatus.Text = 'Loading workbook...'
    [void]$window.Dispatcher.Invoke([Action]{}, [Windows.Threading.DispatcherPriority]::Render)
    try {
        Invoke-Workbook $Path $false {
            param($book)
            Get-TrackerSnapshot $book $Tracker -ScanHealth:$ScanHealth
        }
    } finally {
        $window.Cursor = $null
    }
}

function Show-Tracker($Data) {
    $state.Snapshot = $Data
    $state.StockReadMessage = ''
    if ($state.SettingsPath -cne $paths[$state.Tracker]) {
        Set-EntryLists
        if ($Data.EntrySettings.ContainsKey('DefaultLocation')) { $controls.Location.Text = $Data.EntrySettings.DefaultLocation[0] }
        if ($Data.EntrySettings.ContainsKey('DefaultReason')) { $controls.Reason.Text = $Data.EntrySettings.DefaultReason[0] }
        $state.SettingsPath = $paths[$state.Tracker]
    }
    $state.Inventory = $Data.Inventory
    $choices = @($state.Inventory | Sort-Object -Property Item)
    $quickChoices = @($state.Inventory | Sort-Object -Property @{Expression='UsageEntries30Days'; Descending=$true},Item)
    foreach ($picker in @($controls.QuickItem, $controls.ReceiveItem, $controls.StocktakeItem)) {
        $previousItem = $picker.SelectedItem
        if ($picker -eq $controls.QuickItem) { $picker.ItemsSource = $quickChoices }
        else { $picker.ItemsSource = $choices }
        if ($null -ne $previousItem) {
            $picker.SelectedItem = $choices | Where-Object { $_.Item -ceq $previousItem.Item } | Select-Object -First 1
        }
    }
    $person = $controls.QuickPerson.Text
    $controls.QuickPerson.ItemsSource = $Data.Health.People
    $controls.QuickPerson.Text = $person
    $receiptChoices = @{
        Supplier = $Data.PurchaseHistory.Suppliers; Buyer = $Data.PurchaseHistory.Buyers; Category = $Data.PurchaseHistory.Categories
    }
    foreach ($name in $receiptChoices.Keys) {
        $previous = $controls[$name].Text
        $controls[$name].ItemsSource = $receiptChoices[$name]
        $controls[$name].Text = $previous
    }
    Show-Stock
    Show-Activity
    $path = $paths[$state.Tracker]
    if ($Data.HealthScanned -and -not $Data.HealthError) {
        $state.HealthCache[$path] = @{Checks=$Data.Health.Checks; Time=(Get-LocalTime).ToString('HH:mm')}
    }
    $lastScan = $state.HealthCache[$path]
    $controls.Health.ItemsSource = @(if ($null -ne $lastScan) { $lastScan.Checks })
    $controls.HealthStatus.Text = if (-not $Data.HealthScanned -and $null -ne $lastScan) { "$($lastScan.Checks.Count) findings from the $($lastScan.Time) scan. Scan again for current results." }
        elseif (-not $Data.HealthScanned) { 'Select Scan workbook to check for issues.' }
        elseif ($Data.HealthError) { "Health check unavailable. $($Data.HealthError)" }
        elseif ($Data.Health.Checks.Count) { "$($Data.Health.Checks.Count) findings." } else { 'No issues found in the checks performed.' }
    $reorders = @($Data.Inventory | Where-Object Flag -eq 'Reorder' | Sort-Object OnHand, Item)
    $controls.Reorders.ItemsSource = $reorders
    $controls.OverviewRecent.ItemsSource = @($Data.Recent | Select-Object -First 5)
    $controls.OverviewItemCount.Text = [string]$Data.Inventory.Count
    $controls.OverviewReorderCount.Text = [string]$reorders.Count
    $controls.OverviewHealthCount.Text = if ($Data.ActivityError) { '-' } else { [string]$Data.UnmatchedUsage }
    $controls.OverviewStatus.Text = if ($reorders.Count) { '' } else { 'No items currently flagged for reorder.' }
    if (Test-HeimdallAdmin) { Update-HeimdallAttention }
    $controls.OverviewActivityLabel.Text = if ($Data.ActivityError) { 'Activity unavailable' }
        elseif ($Data.Recent.Count) { 'Recent usage' } else { 'No usage entries yet' }
}

function Show-Activity {
    if ($null -eq $state.Snapshot) { return }
    $query = $controls.ActivitySearch.Text.Trim()
    $rows = @($state.Snapshot.Recent | Where-Object {
        $_.Item.IndexOf($query,[StringComparison]::OrdinalIgnoreCase) -ge 0 -or
        $_.Person.IndexOf($query,[StringComparison]::OrdinalIgnoreCase) -ge 0 -or
        $_.RecordedBy.IndexOf($query,[StringComparison]::OrdinalIgnoreCase) -ge 0
    } | Select-Object -First 250)
    $controls.Activity.ItemsSource = $rows
    $controls.ActivityStatus.Text = if ($state.Snapshot.ActivityError) { "Activity unavailable. $($state.Snapshot.ActivityError)" }
        elseif ($rows.Count) { "$($rows.Count) matching entries, newest first" } else { 'No matching usage entries.' }
}

function Clear-Overview([string]$Status = '') {
    $controls.OverviewTitle.Text = "$($state.Tracker) overview"
    $controls.OverviewItemCount.Text = '-'
    $controls.OverviewReorderCount.Text = '-'
    $controls.OverviewHealthCount.Text = '-'
    $controls.Reorders.ItemsSource = $null
    $controls.OverviewRecent.ItemsSource = $null
    $controls.OverviewStatus.Text = $Status
    $controls.OverviewActivityLabel.Text = 'Recent usage'
}

function Read-PreviewData([switch]$IncludeAliases) {
    Require-HeimdallStockOperator
    if ($null -eq $state.Snapshot) { throw 'Load the selected workbook before previewing.' }
    if ($IncludeAliases -and $state.Snapshot.AliasError) { throw $state.Snapshot.AliasError }
    return $state.Snapshot
}

$refreshWork = @{ Current=$null; Pending=$null; Number=0 }
$refreshTimer = [Windows.Threading.DispatcherTimer]::new()
$refreshTimer.Interval = [TimeSpan]::FromMilliseconds(150)

function Start-WorkbookRefresh($Request) {
    $runspace = [RunspaceFactory]::CreateRunspace()
    $runspace.ApartmentState = 'STA'
    $runspace.ThreadOptions = 'ReuseThread'
    $runspace.Open()
    $job = [PowerShell]::Create()
    $job.Runspace = $runspace
    [void]$job.AddScript({
        param($Core,$Path,$Tracker,$ScanHealth)
        Set-StrictMode -Version Latest
        $ErrorActionPreference = 'Stop'
        . $Core
        Invoke-Workbook $Path $false { param($book) Get-TrackerSnapshot $book $Tracker -ScanHealth:$ScanHealth }
    }).AddArgument((Join-Path $PSScriptRoot 'Heimdall.Core.ps1')).AddArgument($Request.Path).AddArgument($Request.Tracker).AddArgument($Request.ScanHealth)
    try { $handle = $job.BeginInvoke() }
    catch { $job.Dispose(); $runspace.Dispose(); throw }
    $refreshWork.Current = @{ Request=$Request; Job=$job; Runspace=$runspace; Handle=$handle; Started=[datetime]::UtcNow; Warned=$false }
    $refreshTimer.Start()
}

function Show-RefreshProblem([string]$Message) {
    $state.StockReadMessage = $Message
    $controls.OverviewStatus.Text = $Message
    $controls.StockStatus.Text = $Message
    $controls.HealthStatus.Text = $Message
    if ($null -eq $state.Snapshot) { $controls.ActivityStatus.Text = $Message }
    if (Test-HeimdallAdmin) { Update-HeimdallAttention }
}

$refreshTimer.Add_Tick({
    $work = $refreshWork.Current
    if ($null -eq $work) { $refreshTimer.Stop(); return }
    if (-not $work.Handle.IsCompleted) {
        if (-not $work.Warned -and ([datetime]::UtcNow - $work.Started).TotalSeconds -ge 30 -and $work.Request.Number -eq $refreshWork.Number) {
            $work.Warned = $true
            Show-RefreshProblem 'Excel is taking longer than expected. You can still navigate Heimdall.'
        }
        return
    }
    $refreshTimer.Stop()
    $refreshWork.Current = $null
    try {
        $result = $work.Job.EndInvoke($work.Handle)
        if ($work.Job.HadErrors) { throw $work.Job.Streams.Error[0].Exception }
        if ($work.Request.Number -eq $refreshWork.Number -and $work.Request.Path -eq $paths[$state.Tracker]) {
            if ($result.Count -ne 1) { throw 'The workbook returned no stock snapshot.' }
            if (-not $controls.Save.IsEnabled) {
                $message = $controls.Status.Text
                $background = $controls.StatusPanel.Background
                $foreground = $controls.Status.Foreground
                Show-Tracker $result[0]
                if ($message) {
                    $controls.Status.Text = $message
                    $controls.StatusPanel.Background = $background
                    $controls.Status.Foreground = $foreground
                    $controls.StatusPanel.Visibility = 'Visible'
                }
            } else {
                $controls.OverviewStatus.Text = 'Finish or clear the current preview, then refresh to see the new balances.'
            }
        }
    } catch {
        if ($work.Request.Number -eq $refreshWork.Number) { Show-RefreshProblem $_.Exception.Message }
    } finally {
        $work.Job.Dispose()
        $work.Runspace.Dispose()
    }
    if ($null -ne $refreshWork.Pending) {
        $next = $refreshWork.Pending
        $refreshWork.Pending = $null
        try { Start-WorkbookRefresh $next } catch { Show-RefreshProblem $_.Exception.Message }
    }
})

function Refresh-Stock([switch]$ScanHealth) {
    if (Test-HeimdallRequestOnly) { return }
    $refreshWork.Number++
    $tracker = $state.Tracker
    $path = $paths[$tracker]
    if (-not [IO.File]::Exists($path)) {
        $refreshWork.Pending = $null
        Show-RefreshProblem "Choose the $tracker workbook."
        return
    }
    $controls.OverviewStatus.Text = 'Reading workbook...'
    $controls.StockStatus.Text = 'Reading workbook...'
    $request = @{ Number=$refreshWork.Number; Tracker=$tracker; Path=$path; ScanHealth=[bool]$ScanHealth }
    if ($null -ne $refreshWork.Current) { $refreshWork.Pending = $request }
    else { try { Start-WorkbookRefresh $request } catch { Show-RefreshProblem $_.Exception.Message } }
}

function Show-Workbook {
    $refreshWork.Number++
    $refreshWork.Pending=$null
    $path = $paths[$state.Tracker]
    $controls.WorkbookName.Text = if ($path) { [IO.Path]::GetFileName($path) } else { 'No workbook selected' }
    $controls.WorkbookPath.Text = $path
    $controls.WorkbookDetails.ToolTip = if ($path) { $path } else { 'Choose a workbook to get started.' }
    $controls.QuickItem.SelectedIndex = -1
    $controls.QuickItem.ItemsSource = $null
    $controls.ReceiveItem.SelectedIndex = -1
    $controls.ReceiveItem.ItemsSource = $null
    $controls.ReceiveNewProduct.IsChecked = $false
    $controls.NewProductName.Clear()
    $controls.NewProductUnit.Clear()
    $controls.NewProductReorder.Clear()
    $controls.StocktakeItem.SelectedIndex = -1
    $controls.StocktakeItem.ItemsSource = $null
    $controls.Stock.SelectedItem = $null
    $controls.Search.Clear()
    $controls.StockFilter.SelectedIndex = 0
    $state.Basket = @()
    $state.SettingsPath = ''
    Update-Basket
}

function Select-Tracker([bool]$LoadStock) {
    Clear-Preview
    $state.Tracker = [string]$controls.Tracker.SelectedItem.Content
    $state.Inventory = @()
    $state.Snapshot = $null
    $state.StockReadMessage = ''
    Clear-Overview
    $controls.Stock.SelectedItem = $null
    $controls.Stock.ItemsSource = $null
    $controls.Location.Text = ''
    $controls.Reason.Text = ''
    if ($state.Tracker -eq 'Stationery') {
        Set-TrackerPalette '#8A5CFF' '#1E1733' '#3A2C66'
        $controls.TrackerDescription.Text = 'Stationery inventory'
        $controls.Example.Text = 'Example: Alex took 1 small black envelope.'
    } else {
        Set-TrackerPalette '#11B5D8' '#0E2A33' '#17485A'
        $controls.TrackerDescription.Text = 'Kitchen and office consumables'
        $controls.Example.Text = 'Example: Alex took 2 milk and 1 sugar.'
    }
    $controls.Activity.ItemsSource = $null
    $controls.Health.ItemsSource = $null
    $controls.QuickPerson.ItemsSource = $null
    $controls.ReceiptCategory.Visibility = if ($state.Tracker -eq 'Stationery') { 'Collapsed' } else { 'Visible' }
    $controls.ExtendStationery.Visibility = if ($state.Tracker -eq 'Stationery') { 'Visible' } else { 'Collapsed' }
    foreach ($name in @('Supplier','Buyer','Category')) { $controls[$name].Text = '' }
    $controls.UnitCost.Clear()
    $controls.TotalPaid.Clear()
    Set-EntryLists
    $defaults = Get-EntryDefaults $preferences $state.Tracker
    $controls.Location.Text = $defaults.Location
    $controls.Reason.Text = $defaults.Reason
    Show-Workbook
    if (Test-HeimdallAdmin) { Update-HeimdallAttention }
    if ($LoadStock) { Refresh-Stock }
}

function Set-EntryLists {
    $lists = Get-EntryLists $preferences $state.Tracker
    if ($null -ne $state.Snapshot) {
        $shared = $state.Snapshot.EntrySettings
        foreach ($key in @('Locations','Reasons','CountReasons')) {
            if ($shared.ContainsKey($key)) { $lists[$key] = $shared[$key] }
        }
    }
    foreach ($pair in @(@('Location','Locations'),@('Reason','Reasons'),@('CountReason','CountReasons'))) {
        $control = $controls[$pair[0]]
        $prior = $control.Text
        $control.ItemsSource = $lists[$pair[1]]
        $control.Text = $prior
    }
}

function Set-TrackerPalette([string]$Accent, [string]$Soft, [string]$Border) {
    $colors = @{ AccentBrush = $Accent; AccentSoft = $Soft; AccentBorder = $Border }
    foreach ($key in $colors.Keys) {
        $color = [Windows.Media.ColorConverter]::ConvertFromString($colors[$key])
        $window.Resources[$key] = [Windows.Media.SolidColorBrush]::new($color)
    }
}

function Update-HeimdallWorkspaceHeight {
    $minimum = if ($controls.NavReceive.IsChecked -and $controls.ReceiptExtras.IsExpanded) { 840 } else { 720 }
    if ($controls.NavReceive.IsChecked -and $controls.ReceiveNewProduct.IsChecked) { $minimum += 32 }
    if ($controls.WorkbookBar.Visibility -eq 'Visible' -and $controls.WorkbookDetails.IsExpanded) { $minimum += 64 }
    $controls.WorkspaceLayout.MinHeight = $minimum
}

function Set-HeimdallSidebar([bool]$Expanded) {
    $desktop.SidebarExpanded = $Expanded
    $visible = $Expanded -and -not (Test-HeimdallRequestOnly)
    $controls.Sidebar.Visibility = if ($visible) { 'Visible' } else { 'Collapsed' }
    $controls.SidebarColumn.Width = [Windows.GridLength]::new($(if ($visible) { 174 } else { 0 }))
    $controls.SidebarGap.Width = [Windows.GridLength]::new($(if ($visible) { 14 } else { 0 }))
    $controls.ToggleSidebar.ToolTip = if ($Expanded) { 'Hide side menu' } else { 'Show side menu' }
    [Windows.Automation.AutomationProperties]::SetName($controls.ToggleSidebar,$controls.ToggleSidebar.ToolTip)
}

function Restore-HeimdallDesktop {
    $workArea = [Windows.SystemParameters]::WorkArea
    $window.MinWidth = [math]::Min($window.MinWidth,$workArea.Width)
    $window.MinHeight = [math]::Min($window.MinHeight,$workArea.Height)
    $window.Width = [math]::Min($window.Width,$workArea.Width)
    $window.Height = [math]::Min($window.Height,$workArea.Height)
    $file = Join-Path $preferences 'desktop.json'
    if ([IO.File]::Exists($file)) {
        try {
            $saved = [IO.File]::ReadAllText($file) | ConvertFrom-Json
            $width = [double]$saved.Width
            $height = [double]$saved.Height
            if ($width -gt 0 -and $height -gt 0 -and -not [double]::IsInfinity($width) -and -not [double]::IsInfinity($height)) {
                $window.Width = [math]::Max($window.MinWidth,[math]::Min($width,$workArea.Width))
                $window.Height = [math]::Max($window.MinHeight,[math]::Min($height,$workArea.Height))
            }
            if ($saved.Maximized -is [bool]) { $desktop.Maximized = $saved.Maximized }
            if ($saved.SidebarExpanded -is [bool]) { $desktop.SidebarExpanded = $saved.SidebarExpanded }
        } catch {
            Write-HeimdallLog 'runtime.jsonl' @{Event='Restore layout';Error=$_.Exception.Message}
        }
    }
    Set-HeimdallSidebar $desktop.SidebarExpanded
    if ($desktop.Maximized) { $window.WindowState = 'Maximized' }
}

function Save-HeimdallDesktop {
    $size = $window.RestoreBounds
    if ($size.IsEmpty -or $size.Width -le 0 -or $size.Height -le 0) { return }
    $json = @{
        Width=$size.Width; Height=$size.Height
        Maximized=$desktop.Maximized; SidebarExpanded=$desktop.SidebarExpanded
    } | ConvertTo-Json -Compress
    try { Save-LocalSetting $preferences 'desktop.json' $json }
    catch { Write-HeimdallLog 'runtime.jsonl' @{Event='Save layout';Error=$_.Exception.Message} }
}

function Show-HeimdallPage([string]$Page) {
    if ($Page -ne 'Requests' -and (Test-HeimdallRequestOnly)) { Require-HeimdallStockOperator }
    if ($Page -in @('Stocktake','Attention')) { Require-HeimdallUser -Admin }
    $entry = $Page -in @('Take','Receive','Stocktake')
    $controls["Nav$Page"].IsChecked = $true
    $controls["${Page}Tab"].IsSelected = $true
    $controls.EntryCard.Visibility = if ($entry) { 'Visible' } else { 'Collapsed' }
    $controls.BrowseCard.Visibility = if ($entry) { 'Collapsed' } else { 'Visible' }
    if ($Page -eq 'Requests') { Show-HeimdallRequests }
    if ($Page -eq 'Attention') { Update-HeimdallAttention -Recent }
    elseif ($Page -eq 'Overview' -and (Test-HeimdallAdmin)) { Update-HeimdallAttention }
    Update-HeimdallWorkspaceHeight
    $controls.WorkspaceScroll.ScrollToTop()
}

function Show-StockItem([string]$Item) {
    Show-HeimdallPage Stock
    $controls.Search.Clear()
    $controls.StockFilter.SelectedIndex = 0
    $row = $controls.Stock.ItemsSource | Where-Object { $null -ne $_ -and $_.Item -ceq $Item } | Select-Object -First 1
    if ($null -ne $row) {
        $controls.Stock.SelectedItem = $row
        $controls.Stock.ScrollIntoView($row)
    } else { $controls.StockStatus.Text = "Refresh stock to locate $Item." }
}

function Get-FindingActivity($Finding) {
    if ($null -ne $Finding -and $null -ne $Finding.PSObject.Properties['UsageRow'] -and $null -ne $state.Snapshot) {
        $state.Snapshot.Recent | Where-Object { $_.SheetRow -eq $Finding.UsageRow } | Select-Object -First 1
    }
}

function New-HeimdallDialog([string]$Markup) {
    [xml]$document = $Markup
    $reader = [Xml.XmlNodeReader]::new($document)
    try { $dialog = [Windows.Markup.XamlReader]::Load($reader) } finally { $reader.Dispose() }
    if ($window.IsVisible) { $dialog.Owner = $window }
    return $dialog
}

function Show-HeimdallRequests {
    try {
        $rows = @(Get-HeimdallRequests $requestsPath | Sort-Object -Property @{Expression={$_.Status -eq 'Open'}; Descending=$true},
            @{Expression='RecordedOn'; Descending=$true})
        $controls.RequestList.ItemsSource = $rows
        $open = @($rows | Where-Object Status -EQ Open).Count
        $controls.RequestStatus.Text = if ($rows.Count) { "$open open of $($rows.Count) submissions" } else { 'No requests or suggestions yet.' }
    } catch {
        $controls.RequestList.ItemsSource = $null
        $controls.RequestStatus.Text = $_.Exception.Message
    }
}

function Update-HeimdallAttention([switch]$Recent) {
    Require-HeimdallUser -Admin
    $notices = @()
    try { $requests = @(Get-HeimdallRequests $requestsPath) }
    catch {
        $requests = @()
        $notices += 'The requests and suggestions list could not be read.'
    }
    $rows = @(Get-HeimdallAttention $requests $state.Snapshot $state.Tracker)
    if (-not [IO.File]::Exists($paths[$state.Tracker])) {
        $rows += [pscustomobject]@{
            Type='Choose workbook'; Tracker=$state.Tracker; Summary='Select a workbook to check stock.'
            Destination='Workbook'; Target=''; Button='Change workbook'
        }
    } elseif ($state.StockReadMessage) { $notices += $state.StockReadMessage }
    elseif ($null -eq $state.Snapshot) { $notices += 'Stock checks will appear after the workbook loads.' }
    $selected = $controls.AttentionList.SelectedItem
    $controls.AttentionList.ItemsSource = $rows
    if ($null -ne $selected) {
        $controls.AttentionList.SelectedItem = $rows | Where-Object {
            $_.Type -eq $selected.Type -and $_.Tracker -eq $selected.Tracker -and $_.Target -ceq $selected.Target
        } | Select-Object -First 1
    }
    $countLabel = if ($rows.Count) { "$($rows.Count) to review" }
        elseif ($notices.Count) { 'Checks incomplete' } else { 'Nothing to review' }
    $controls.OverviewAttention.Content = "For your attention ($countLabel)"
    $controls.AttentionStatus.Text = (@("$countLabel. Submissions cover both trackers. Stock checks show $($state.Tracker).") + $notices) -join ' '
    if ($Recent) {
        try {
            $audit = Get-HeimdallAudit $preferences $requestsPath
            $controls.AttentionActivity.ItemsSource = @(Get-HeimdallAttentionActivity $audit.Entries (Get-LocalTime).Date)
            $summary = if ($controls.AttentionActivity.Items.Count) { 'Latest changes in the past 7 days.' } else { 'No recorded changes in the past 7 days.' }
            $controls.AttentionActivityStatus.Text = (@($summary) + $audit.Warnings) -join ' '
        } catch {
            $controls.AttentionActivity.ItemsSource = $null
            $controls.AttentionActivityStatus.Text = 'Recent activity could not be loaded. Open the audit log to try again.'
        }
    }
}

function Open-HeimdallAttentionItem {
    Require-HeimdallUser -Admin
    $selected = $controls.AttentionList.SelectedItem
    if ($null -eq $selected) { return }
    switch ($selected.Destination) {
        'Requests' {
            Show-HeimdallPage Requests
            $row = $controls.RequestList.Items | Where-Object Id -CEQ $selected.Target | Select-Object -First 1
            if ($null -ne $row) {
                $controls.RequestList.SelectedItem = $row
                $controls.RequestList.ScrollIntoView($row)
            }
        }
        'Stock' { Show-StockItem $selected.Target }
        'Health' {
            Show-HeimdallPage Health
            Refresh-Stock -ScanHealth
        }
        'Workbook' { $controls.Browse.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent)) }
    }
}

function Open-HeimdallRequestEmail([string]$Path) {
    $subject = [Uri]::EscapeDataString('Office supplies request form')
    $instructions = @(
        'Hi,'
        ''
        'Please download and open the attached Stock Request Form in your browser.'
        'Fill it in, click Download request, then reply with the downloaded .json file attached.'
        ''
        'Thanks'
    ) -join [Environment]::NewLine
    $body = [Uri]::EscapeDataString($instructions)
    [Windows.Clipboard]::SetText($Path)
    Start-Process "https://outlook.office.com/mail/deeplink/compose?subject=$subject&body=$body"
}

function Open-HeimdallRequestShare {
    Require-HeimdallStockOperator
    if (-not [IO.File]::Exists($requestFormPath)) { throw 'The Stock Request Form.html file is missing from the Heimdall folder.' }
    $dialog = New-HeimdallDialog (Get-HeimdallMarkup 'share-request-form.xaml')
    $status = $dialog.FindName('Status')
    $dialog.FindName('EmailForm').Add_Click({
        try {
            Open-HeimdallRequestEmail $requestFormPath
            $dialog.DialogResult = $true
        } catch {
            $status.Text = 'Could not open Outlook web. Try again, or copy the form file to attach it yourself.'
        }
    })
    $dialog.FindName('CopyForm').Add_Click({
        try {
            $files = [Collections.Specialized.StringCollection]::new()
            [void]$files.Add($requestFormPath)
            [Windows.Clipboard]::SetFileDropList($files)
            $status.Text = 'Form file copied. Paste it into an email or chat that supports file attachments.'
        } catch { $status.Text = 'Could not copy the file. Try again or choose Save a copy.' }
    })
    $dialog.FindName('SaveForm').Add_Click({
        $picker = [Microsoft.Win32.SaveFileDialog]::new()
        $picker.Filter = 'Stock request form (*.html)|*.html'
        $picker.FileName = 'Stock Request Form.html'
        if ($picker.ShowDialog($dialog)) {
            try {
                if ($picker.FileName -ine $requestFormPath) { [IO.File]::Copy($requestFormPath,$picker.FileName,$true) }
                $status.Text = 'Form saved. Attach that copy to your message.'
            } catch { $status.Text = $_.Exception.Message }
        }
    })
    if ($dialog.ShowDialog()) {
        $controls.RequestStatus.Text = 'In Outlook, choose Attach > Browse this computer and paste the copied path into File name.'
    }
}

function Open-HeimdallRequestEditor($Imported, [switch]$Suggestion) {
    Require-HeimdallUser
    if ($null -ne $Imported) { Require-HeimdallStockOperator }
    $dialog = New-HeimdallDialog (Get-HeimdallMarkup 'stock-request.xaml')
    $fields = @{}
    foreach ($name in @('Heading','Requester','Tracker','ItemName','ItemLabel','Quantity','QuantityLabel','Notes','NotesLabel','Status','Save')) {
        $fields[$name] = $dialog.FindName($name)
    }
    $id = [guid]::NewGuid().ToString('N')
    $tracker = $state.Tracker
    $fields.Requester.Text = $script:HeimdallSession.Name
    $fields.Requester.IsReadOnly = $Suggestion -or (Test-HeimdallRequestOnly)
    if ($Suggestion) {
        $fields.Heading.Text = 'Make a suggestion'
        $fields.ItemLabel.Content = 'Suggestion _title'
        $fields.NotesLabel.Content = '_Describe your idea'
        $fields.QuantityLabel.Visibility = 'Collapsed'
        $fields.Quantity.Visibility = 'Collapsed'
        $fields.Save.Content = 'Submit suggestion'
    }
    if ($null -ne $Imported) {
        $id = $Imported.Id
        $tracker = $Imported.Tracker
        $fields.Heading.Text = 'Review imported request'
        $fields.Requester.Text = $Imported.Requester
        $fields.ItemName.Text = $Imported.Item
        $fields.Quantity.Text = [string]$Imported.Quantity
        $fields.Notes.Text = $Imported.Notes
    }
    $fields.Tracker.SelectedIndex = if ($tracker -eq 'Stationery') { 1 } else { 0 }
    $dialog.Add_Loaded({
        if ($fields.Requester.IsReadOnly) { [void]$fields.ItemName.Focus() }
        else { [void]$fields.Requester.Focus() }
    })
    $fields.Save.Add_Click({
        try {
            $values = @{
                Requester=$fields.Requester.Text; Tracker=$fields.Tracker.SelectedItem.Content
                Item=$fields.ItemName.Text; Quantity=$fields.Quantity.Text; Notes=$fields.Notes.Text; Id=$id
            }
            $request = if ($Suggestion) { New-HeimdallSuggestion $values.Tracker $values.Item $values.Notes }
                else { New-HeimdallRequest @values }
            Add-HeimdallRequest $requestsPath $request
            $dialog.DialogResult = $true
        } catch { $fields.Status.Text = $_.Exception.Message }
    })
    if ($dialog.ShowDialog()) {
        Show-HeimdallRequests
        if (Test-HeimdallAdmin) { Update-HeimdallAttention }
    }
}

function Close-HeimdallRequest([string]$Status) {
    Require-HeimdallStockOperator
    $selected = $controls.RequestList.SelectedItem
    if ($null -eq $selected) { return }
    if ($selected.Kind -eq 'Suggestion') {
        Require-HeimdallUser -Admin
        if ($Status -eq 'Fulfilled') { $Status = 'Accepted' }
    }
    $prompt = "Mark $($selected.Requester)'s $($selected.Kind.ToLowerInvariant()) for $($selected.Item) as $($Status.ToLowerInvariant())?"
    if ($Status -eq 'Fulfilled') { $prompt += [Environment]::NewLine * 2 + 'Record the issue under Log usage to update stock.' }
    if ([Windows.MessageBox]::Show($window,$prompt,'Stock requests','YesNo','Question','No') -ne 'Yes') { return }
    try {
        Set-HeimdallRequestStatus $requestsPath $selected.Id $Status
        Show-HeimdallRequests
        if (Test-HeimdallAdmin) { Update-HeimdallAttention }
    } catch { $controls.RequestStatus.Text = $_.Exception.Message }
}

function Open-HeimdallSignIn([switch]$SwitchingUser) {
    $firstSetup = -not [IO.File]::Exists($accountsPath)
    $dialog = New-HeimdallDialog (Get-HeimdallMarkup 'heimdall-login.xaml')
    if ($null -eq $dialog.Owner) { Set-HeimdallWindowIcon $dialog }
    else { $dialog.ShowInTaskbar = $false }
    $dialog.FindName('BrandLogo').Source = $window.Icon
    $fields = @{}
    foreach ($name in @('Heading','UserName','Secret','Confirm','FirstSetup','Submit','Status','RememberUsername','WorkspaceChoice',
            'LoginWorkspace','CreateUser','UsernameHint','PasswordHelp')) {
        $fields[$name] = $dialog.FindName($name)
    }
    if ($firstSetup) {
        $fields.Heading.Text = 'Create your admin account'
        $fields.UsernameHint.Visibility = 'Visible'
        $fields.FirstSetup.Visibility = 'Visible'
        $fields.WorkspaceChoice.Visibility = 'Collapsed'
        $fields.Submit.Content = 'Create account'
        $fields.CreateUser.Visibility = 'Collapsed'
    } elseif (-not $SwitchingUser -and [IO.File]::Exists($rememberedUsernamePath)) {
        try {
            $fields.UserName.Text = [IO.File]::ReadAllText($rememberedUsernamePath)
            $fields.RememberUsername.IsChecked = [bool]$fields.UserName.Text
        } catch {}
    }
    $result = @{ Account=$null; Register=$false }
    $fields.CreateUser.Add_Click({
        $result.Register = -not $result.Register
        $fields.Heading.Text = if ($result.Register) { 'Create a user account' } else { 'Sign in' }
        $fields.Submit.Content = if ($result.Register) { 'Create account' } else { 'Sign in' }
        $fields.CreateUser.Content = if ($result.Register) { '_Back to sign in' } else { 'Create _user account' }
        $fields.PasswordHelp.Text = 'Use at least 6 characters. Your User account is for requests and suggestions.'
        $fields.WorkspaceChoice.Visibility = if ($result.Register) { 'Collapsed' } else { 'Visible' }
        $fields.FirstSetup.Visibility = if ($result.Register) { 'Visible' } else { 'Collapsed' }
        $fields.UsernameHint.Visibility = $fields.FirstSetup.Visibility
        $fields.Secret.Clear()
        $fields.Confirm.Clear()
        $fields.Status.Text = ''
        [void]$fields.UserName.Focus()
    })
    $dialog.Add_Loaded({
        if ($fields.UserName.Text) { [void]$fields.Secret.Focus() }
        else { [void]$fields.UserName.Focus() }
    })
    $fields.Submit.Add_Click({
        $dialog.Cursor = [Windows.Input.Cursors]::Wait
        $password = $fields.Secret.SecurePassword
        try {
            if ($firstSetup -or $result.Register) {
                $confirmation = $fields.Confirm.SecurePassword
                try {
                    if (-not (Test-HeimdallPasswordConfirmation $password $confirmation)) { throw 'The passwords do not match.' }
                } finally { $confirmation.Dispose() }
                if ($firstSetup) {
                    $result.Account = Add-HeimdallAccount $accountsPath $fields.UserName.Text Admin $password -FirstAdmin
                } else {
                    $result.Account = Add-HeimdallAccount $accountsPath $fields.UserName.Text User $password -SelfRegister
                    Write-HeimdallLog 'accounts.jsonl' @{ Event='User self-registered'; Actor=$result.Account.Name; Role='User' }
                }
            } else {
                try { $result.Account = Confirm-HeimdallSignIn $accountsPath $fields.UserName.Text $password }
                catch {
                    Write-HeimdallLog 'accounts.jsonl' @{ Event='Sign-in failed'; Actor='Unverified' }
                    throw
                }
            }
            $result.Account | Add-Member -NotePropertyName RequestOnly -NotePropertyValue (
                $result.Account.Role -eq 'User' -or (-not $firstSetup -and $fields.LoginWorkspace.SelectedIndex -eq 1))
            try {
                if ($fields.RememberUsername.IsChecked) {
                    Save-LocalSetting $preferences 'last-username.txt' $result.Account.Name
                } elseif ([IO.File]::Exists($rememberedUsernamePath)) {
                    [IO.File]::Delete($rememberedUsernamePath)
                }
            } catch { Write-HeimdallLog 'runtime.jsonl' @{ Event='Remember username'; Error=$_.Exception.Message } }
            $dialog.DialogResult = $true
        } catch {
            $fields.Status.Text = $_.Exception.Message
        } finally {
            $password.Dispose()
            $fields.Secret.Clear()
            $fields.Confirm.Clear()
            $dialog.Cursor = $null
        }
    })
    if ($dialog.ShowDialog()) {
        Write-HeimdallLog 'accounts.jsonl' @{ Event='Sign in'; Actor=$result.Account.Name; Role=$result.Account.Role; FirstSetup=$firstSetup }
        return $result.Account
    }
}

function Open-HeimdallAccounts {
    Require-HeimdallUser -Admin
    $dialog = New-HeimdallDialog (Get-HeimdallMarkup 'heimdall-accounts.xaml')
    $fields = @{}
    foreach ($name in @('Accounts','ToggleAccount','SelectedRole','ChangeRole','NewName','NewRole','NewPassword','ConfirmPassword','Status','AddAccount','ResetPassword')) {
        $fields[$name] = $dialog.FindName($name)
    }
    $reload = {
        $fields.Accounts.ItemsSource = @(Get-HeimdallAccounts $accountsPath | Sort-Object Name | ForEach-Object {
            [pscustomobject]@{ Name=$_.Name; Role=$_.Role; Enabled=$_.Enabled; Status=$(if ($_.Enabled) {'Active'} else {'Disabled'}) }
        })
    }
    & $reload
    $fields.Accounts.Add_SelectionChanged({
        $selected = $fields.Accounts.SelectedItem
        $fields.ResetPassword.IsEnabled = $null -ne $selected
        $fields.ToggleAccount.IsEnabled = $null -ne $selected -and $selected.Name -ine $script:HeimdallSession.Name
        $fields.SelectedRole.IsEnabled = $fields.ToggleAccount.IsEnabled
        $fields.ChangeRole.IsEnabled = $fields.ToggleAccount.IsEnabled
        $fields.SelectedRole.SelectedIndex = if ($null -ne $selected) { [array]::IndexOf(@('User','Staff','Admin'),$selected.Role) } else { -1 }
        $fields.ToggleAccount.Content = if ($null -eq $selected) { 'Enable or disable selected' }
            elseif ($selected.Enabled) { 'Disable selected' } else { 'Enable selected' }
    })
    $fields.ChangeRole.Add_Click({
        try {
            $selected = $fields.Accounts.SelectedItem
            if ($null -eq $selected -or $null -eq $fields.SelectedRole.SelectedItem) { throw 'Choose an account and its new role.' }
            $role = [string]$fields.SelectedRole.SelectedItem.Content
            if ($selected.Role -eq $role) { return }
            Set-HeimdallAccountRole $accountsPath $selected.Name $role
            Write-HeimdallLog 'accounts.jsonl' @{ Event='Change role'; Account=$selected.Name; TargetRole=$role; Actor=$script:HeimdallSession.Name }
            & $reload
            $fields.Status.Text = "$($selected.Name) is now a $role."
        } catch { $fields.Status.Text = $_.Exception.Message }
    })
    $savePassword = {
        param([bool]$Reset)
        $dialog.Cursor = [Windows.Input.Cursors]::Wait
        $password = $fields.NewPassword.SecurePassword
        $confirmation = $fields.ConfirmPassword.SecurePassword
        try {
            if (-not (Test-HeimdallPasswordConfirmation $password $confirmation)) { throw 'The passwords do not match.' }
            if ($Reset) {
                $selected = $fields.Accounts.SelectedItem
                if ($null -eq $selected) { throw 'Choose an existing account.' }
                $name = $selected.Name
                Reset-HeimdallAccountPassword $accountsPath $name $password
                $message = "Password reset for $name."
            } else {
                $account = Add-HeimdallAccount $accountsPath $fields.NewName.Text $fields.NewRole.SelectedItem.Content $password
                $name = $account.Name
                $message = "Created $($account.Role.ToLowerInvariant()) account $name."
                $fields.NewName.Clear()
                $fields.NewRole.SelectedIndex = 0
            }
            Write-HeimdallLog 'accounts.jsonl' @{ Event=$message; Account=$name; Actor=$script:HeimdallSession.Name }
            & $reload
            $fields.Status.Text = $message
        } catch { $fields.Status.Text = $_.Exception.Message }
        finally {
            $password.Dispose()
            $confirmation.Dispose()
            $fields.NewPassword.Clear()
            $fields.ConfirmPassword.Clear()
            $dialog.Cursor = $null
        }
    }
    $fields.AddAccount.Add_Click({ & $savePassword $false })
    $fields.ResetPassword.Add_Click({ & $savePassword $true })
    $fields.ToggleAccount.Add_Click({
        try {
            $selected = $fields.Accounts.SelectedItem
            if ($null -eq $selected) { throw 'Choose an existing account.' }
            $name = $selected.Name
            $enable = -not $selected.Enabled
            $action = if ($enable) { 'Enable' } else { 'Disable' }
            if ([Windows.MessageBox]::Show($dialog,"${action} account ${name}?",'Heimdall accounts','YesNo','Question','No') -ne 'Yes') { return }
            Set-HeimdallAccountEnabled $accountsPath $name $enable
            Write-HeimdallLog 'accounts.jsonl' @{ Event=$action; Account=$name; Actor=$script:HeimdallSession.Name }
            & $reload
            $fields.Status.Text = if ($enable) { "Enabled $name." } else { "Disabled $name." }
        } catch { $fields.Status.Text = $_.Exception.Message }
    })
    [void]$dialog.ShowDialog()
}

function Update-HeimdallAccess {
    $admin = Test-HeimdallAdmin
    $requestOnly = Test-HeimdallRequestOnly
    if (-not $requestOnly -and -not $hasExcel) { throw 'Stock management requires desktop Microsoft Excel on this PC.' }
    $controls.SignedIn.Text = "$($script:HeimdallSession.Name) ($($script:HeimdallSession.Role))"
    $operatorVisibility = if ($requestOnly) { 'Collapsed' } else { 'Visible' }
    foreach ($name in @('ToggleSidebar','TrackerLabel','Tracker','WorkbookBar','GetRequestForm','ImportRequest','FulfilRequest','DeclineRequest')) {
        $controls[$name].Visibility = $operatorVisibility
    }
    Set-HeimdallSidebar $desktop.SidebarExpanded
    $controls.RequestsHeading.Text = if ($requestOnly) { 'My requests and suggestions' } else { 'Requests and suggestions' }
    $controls.RequestsDescription.Text = if ($requestOnly) { 'Track the status of your submissions here.' }
        else { 'Review submissions for Consumables and Stationery.' }
    foreach ($name in @('NavStocktake','StocktakeTab','BatchCount','OverviewCount','Settings','CreateAliases','RepairNames','ExtendStationery')) {
        $controls[$name].IsEnabled = $admin
        if (-not $admin) {
            $controls[$name].ToolTip = 'Requires an admin account'
            [Windows.Controls.ToolTipService]::SetShowOnDisabled($controls[$name],$true)
        } else { $controls[$name].ClearValue([Windows.FrameworkElement]::ToolTipProperty) }
    }
    $controls.ManageAccounts.Visibility = if ($admin) { 'Visible' } else { 'Collapsed' }
    $controls.OpenAudit.Visibility = $controls.ManageAccounts.Visibility
    $controls.NavAttention.Visibility = $controls.ManageAccounts.Visibility
    $controls.OverviewAttention.Visibility = $controls.ManageAccounts.Visibility
    if (-not $admin) {
        $controls.AttentionList.ItemsSource = $null
        $controls.AttentionActivity.ItemsSource = $null
    }
    $controls.NewProductReorderField.Visibility = $controls.ManageAccounts.Visibility
    $controls.EditEntry.IsEnabled = $admin -and $null -ne $controls.Activity.SelectedItem
    $controls.CorrectLatest.IsEnabled = $admin -and $null -ne $controls.OverviewRecent.SelectedItem
    $controls.EditReorder.IsEnabled = $admin -and $null -ne $controls.Stock.SelectedItem
    $controls.RenameItem.IsEnabled = $controls.EditReorder.IsEnabled
    if (-not $admin -and $controls.StocktakeTab.IsSelected) { $controls.TakeTab.IsSelected = $true }
    if ($requestOnly) {
        Set-TrackerPalette '#11B5D8' '#0E2A33' '#17485A'
        $controls.TrackerDescription.Text = 'Requests and suggestions'
        Show-HeimdallPage Requests
    } else {
        Select-Tracker $false
        $controls.RequestList.ItemsSource = $null
        Show-HeimdallPage Overview
    }
}

function Open-HeimdallAudit {
    Require-HeimdallUser -Admin
    $dialog = New-HeimdallDialog (Get-HeimdallMarkup 'heimdall-audit.xaml')
    $dialog.Icon = $window.Icon
    $workArea = [Windows.SystemParameters]::WorkArea
    $dialog.Width = [math]::Min($dialog.Width,$workArea.Width)
    $dialog.Height = [math]::Min($dialog.Height,$workArea.Height)
    $entries = $dialog.FindName('Entries')
    $search = $dialog.FindName('Search')
    $category = $dialog.FindName('Category')
    $status = $dialog.FindName('Status')
    $view = @{ Entries=@(); Warnings=@() }
    $filter = {
        $query = $search.Text.Trim()
        $categoryName = $category.SelectedItem.Content
        $entries.ItemsSource = @($view.Entries | Where-Object {
            ($category.SelectedIndex -eq 0 -or $_.Category -eq $categoryName) -and
            ((@($_.Time,$_.Action,$_.Actor,$_.Tracker,$_.Details) -join ' ').IndexOf($query,[StringComparison]::OrdinalIgnoreCase) -ge 0)
        })
        $status.Text = (@("$($entries.Items.Count) of $($view.Entries.Count) events") + $view.Warnings) -join ' | '
    }
    $refresh = {
        try {
            $audit = Get-HeimdallAudit $preferences $requestsPath
            $view.Entries = $audit.Entries
            $view.Warnings = $audit.Warnings
            & $filter
        } catch { $status.Text = $_.Exception.Message }
    }
    $search.Add_TextChanged({ & $filter })
    $category.Add_SelectionChanged({ & $filter })
    $dialog.FindName('Refresh').Add_Click({ & $refresh })
    & $refresh
    [void]$dialog.ShowDialog()
}

function Start-HeimdallStockView {
    if (Test-HeimdallRequestOnly) { return }
    if (-not [IO.File]::Exists($paths[$state.Tracker])) {
        Set-HeimdallStatus "The $($state.Tracker) workbook was not found. Use Change workbook to select it." Warning
    } else { Refresh-Stock }
}

function Hide-HeimdallWelcome {
    $welcomeTimer.Stop()
    $controls.WelcomeBanner.Visibility = 'Collapsed'
    $controls.WelcomeBanner.BeginAnimation([Windows.UIElement]::OpacityProperty,$null)
}

function Show-HeimdallWelcome {
    if (-not [Windows.SystemParameters]::ClientAreaAnimation) { return }
    Hide-HeimdallWelcome
    $controls.WelcomeText.Text = "Welcome, $($script:HeimdallSession.Name)"
    $controls.WelcomeBanner.Visibility = 'Visible'
    $fade = [Windows.Media.Animation.DoubleAnimationUsingKeyFrames]::new()
    foreach ($frame in @(@{Time=0;Opacity=0},@{Time=360;Opacity=1},@{Time=1750;Opacity=1},@{Time=2250;Opacity=0})) {
        $time = [Windows.Media.Animation.KeyTime]::FromTimeSpan([timespan]::FromMilliseconds($frame.Time))
        [void]$fade.KeyFrames.Add([Windows.Media.Animation.LinearDoubleKeyFrame]::new($frame.Opacity,$time))
    }
    $slide = [Windows.Media.Animation.DoubleAnimation]::new(38,0,[Windows.Duration]::new([timespan]::FromMilliseconds(440)))
    $slide.EasingFunction = [Windows.Media.Animation.CubicEase]::new()
    $controls.WelcomeOffset.BeginAnimation([Windows.Media.TranslateTransform]::XProperty,$slide)
    $controls.WelcomeBanner.BeginAnimation([Windows.UIElement]::OpacityProperty,$fade)
    $welcomeTimer.Start()
}

function Confirm-StocktakeSetup([string]$Path) {
    $prompt = @('Heimdall will back up the workbook, add a Stocktake Log, and link the counted items to it.', '', $Path, '', 'Set up the log and save?') -join [Environment]::NewLine
    return [Windows.MessageBox]::Show($window, $prompt, 'Set up Stocktake Log', 'YesNo', 'Information', 'No') -eq [Windows.MessageBoxResult]::Yes
}

function Format-OrderList([string]$Tracker, [object[]]$Rows) {
    $times = [char]0x00D7
    $lines = @("$Tracker order list", '')
    foreach ($group in ($Rows | Group-Object Supplier | Sort-Object Name)) {
        $lines += $(if ($group.Name) { $group.Name } else { 'Supplier to confirm' })
        foreach ($item in ($group.Group | Sort-Object Item)) { $lines += "- $($item.Item) | $($item.ToBuy) $times $($item.Unit)" }
        $lines += ''
    }
    return $lines -join [Environment]::NewLine
}

function Export-HeimdallCsv([string]$Name, [object[]]$Rows) {
    $picker = [Microsoft.Win32.SaveFileDialog]::new()
    $picker.Filter = 'CSV file (*.csv)|*.csv'
    $picker.FileName = $Name
    if (-not $picker.ShowDialog($window)) { return $false }
    $safe = foreach ($row in $Rows) {
        $record = [ordered]@{}
        foreach ($property in $row.PSObject.Properties) {
            $value = $property.Value
            if ($value -is [string] -and $value -match '^[\s]*[=+@-]') { $value = "'" + $value }
            $record[$property.Name] = $value
        }
        [pscustomobject]$record
    }
    $safe | Export-Csv -LiteralPath $picker.FileName -NoTypeInformation -Encoding UTF8
    return $true
}

function Open-OrderActions {
    $rows = @($controls.Reorders.ItemsSource | Where-Object { $null -ne $_ -and -not $_.Ordered -and $_.ToBuy -gt 0 })
    if (-not $rows.Count) { throw 'No open items have quantities to buy. Set Order up to in Reorder settings first.' }
    $tracker = $state.Tracker
    $path = $paths[$tracker]
    $order = Format-OrderList $tracker $rows
    $dialog = New-HeimdallDialog (Get-HeimdallMarkup 'order-list.xaml')
    $status = $dialog.FindName('Status')
    $mark = $dialog.FindName('Mark')
    $dialog.FindName('Contents').Text = $order
    $dialog.FindName('Copy').Add_Click({
        try {
            [Windows.Clipboard]::SetText($order)
            $mark.IsEnabled = Test-HeimdallAdmin
            $status.Text = if ($mark.IsEnabled) { 'Copied. Mark the items ordered after you place the order.' }
                else { 'Copied. An admin can mark items as ordered.' }
        } catch { $status.Text = $_.Exception.Message }
    })
    $dialog.FindName('Export').Add_Click({
        try {
            $export = @($rows | Sort-Object Supplier,Item |
                Select-Object Supplier,Item,OnHand,ReorderLevel,OrderTarget,MinimumOrder,ToBuy,Unit)
            if (Export-HeimdallCsv "$tracker order list.csv" $export) { $status.Text = 'Exported the order list.' }
        } catch { $status.Text = $_.Exception.Message }
    })
    $dialog.FindName('Print').Add_Click({
        try {
            $printer = [Windows.Controls.PrintDialog]::new()
            if ($printer.ShowDialog()) {
                $document = [Windows.Documents.FlowDocument]::new()
                $document.PageWidth = $printer.PrintableAreaWidth
                [void]$document.Blocks.Add([Windows.Documents.Paragraph]::new([Windows.Documents.Run]::new($order)))
                $printer.PrintDocument(([Windows.Documents.IDocumentPaginatorSource]$document).DocumentPaginator, "$tracker order list")
            }
        } catch { $status.Text = $_.Exception.Message }
    })
    $mark.Add_Click({
        $question = "Mark all $($rows.Count) copied items as ordered in the selected workbook?"
        if ([Windows.MessageBox]::Show($dialog,$question,'Mark ordered','YesNo','Question','No') -ne 'Yes') { return }
        try { Set-OrderedItems $path $tracker $rows; $dialog.DialogResult = $true }
        catch { $status.Text = $_.Exception.Message }
    })
    if ($dialog.ShowDialog()) { Refresh-Stock; Set-HeimdallStatus "Marked $($rows.Count) items ordered." Saved }
}

function Open-ItemRename($Item) {
    $tracker=$state.Tracker
    $path=$paths[$tracker]
    $dialog = New-HeimdallDialog (Get-HeimdallMarkup 'rename-stock-item.xaml')
    $dialog.FindName('Old').Text = $Item.Item
    $name=$dialog.FindName('Name')
    $name.Text=$Item.RawItem
    $result=$dialog.FindName('Result')
    $save=$dialog.FindName('Save')
    $rename=@{Preview=$null}
    $name.Add_TextChanged({ $save.IsEnabled=$false; $result.Text='' })
    $dialog.FindName('Preview').Add_Click({
        try {
            $save.IsEnabled=$false
            $rename.Preview=Invoke-ItemRename $path $tracker $Item.RawItem $name.Text
            $result.Text="On hand stays $($rename.Preview.OnHand). Linked cells: $($rename.Preview.Summary)."
            $save.IsEnabled=$true
        } catch { $result.Text=$_.Exception.Message }
    })
    $save.Add_Click({
        try {
            $save.IsEnabled=$false
            [void](Invoke-ItemRename $path $tracker $Item.RawItem $name.Text $rename.Preview)
            $dialog.DialogResult=$true
        } catch { $result.Text=$_.Exception.Message }
    })
    if ($dialog.ShowDialog()) { Refresh-Stock; Set-HeimdallStatus "Renamed the item to $($name.Text.Trim())." Saved }
}

function Open-BackupRestore {
    Require-HeimdallUser -Admin
    $path = $paths[$state.Tracker]
    if (-not $path) { throw 'Choose a workbook first.' }
    $folder = Join-Path (Split-Path -Parent $path) 'Heimdall Backups'
    if (-not [IO.Directory]::Exists($folder)) { throw 'This tracker has no backup folder yet.' }
    $bytes = (Get-ChildItem -LiteralPath $folder -Recurse -File -Filter '*.xlsx' | Measure-Object Length -Sum).Sum
    Set-HeimdallStatus ('The backup folder uses {0:0.0} MB.' -f ($bytes / 1MB))
    $from = [Microsoft.Win32.OpenFileDialog]::new()
    $from.InitialDirectory = $folder
    $from.Title = 'Select a backup to restore as a separate workbook'
    $from.Filter = 'Excel workbook (*.xlsx)|*.xlsx'
    if (-not $from.ShowDialog($window)) { return }
    Invoke-Workbook $from.FileName $false { param($book) [void]@(Get-Inventory $book $state.Tracker) }
    $to = [Microsoft.Win32.SaveFileDialog]::new()
    $to.InitialDirectory = Split-Path -Parent $path
    $to.Title = 'Restore to a new workbook'
    $to.FileName = [IO.Path]::GetFileNameWithoutExtension($path) + ' - restored.xlsx'
    $to.Filter = 'Excel workbook (*.xlsx)|*.xlsx'
    if (-not $to.ShowDialog($window)) { return }
    [IO.File]::Copy($from.FileName,$to.FileName,$false)
    Write-HeimdallLog 'writes.jsonl' @{Operation='Restore backup'; Workbook=$to.FileName; Tracker=$state.Tracker
        Details=@("Restored from: $($from.FileName)") }
    Set-HeimdallStatus "Restored a separate workbook at $($to.FileName)." Saved
}

function Open-PeriodRollover {
    Require-HeimdallUser -Admin
    $tracker = $state.Tracker
    $path = $paths[$tracker]
    if (-not [IO.File]::Exists($path)) { throw 'Choose a workbook first.' }
    $hash = (Get-FileHash -LiteralPath $path).Hash
    $data = Read-Tracker $tracker $path
    $bad = @($data.Inventory | Where-Object { $_.OnHand -isnot [double] -or $_.OnHand -lt 0 })
    if ($bad.Count) { throw "Fix missing or negative balances first: $($bad.Item -join ', ')." }
    $summary = @("Carry $($data.Inventory.Count) closing counts to opening stock in a new file.",
                  "The current workbook keeps its $($data.Recent.Count) usage rows, $($data.PurchaseHistory.Entries.Count) purchase rows, and stocktake history.",
                  'The new file starts with empty transaction logs. Continue?') -join [Environment]::NewLine
    if ([Windows.MessageBox]::Show($window,$summary,'Start a new period','YesNo','Question','No') -ne 'Yes') { return }
    $picker = [Microsoft.Win32.SaveFileDialog]::new()
    $picker.Filter = 'Excel workbook (*.xlsx)|*.xlsx'
    $picker.FileName = "$tracker - new period.xlsx"
    if (-not $picker.ShowDialog($window)) { return }
    New-PeriodWorkbook $path $picker.FileName $tracker $hash
    Set-HeimdallStatus "New period file saved at $($picker.FileName). Use Change workbook when ready." Saved
}

function Show-ReportRows($Grid,[object[]]$Rows) {
    $table = [Data.DataTable]::new()
    if ($Rows.Count) {
        foreach ($property in $Rows[0].PSObject.Properties) { [void]$table.Columns.Add($property.Name,[object]) }
        foreach ($entry in $Rows) {
            $row=$table.NewRow()
            foreach ($property in $entry.PSObject.Properties) { if ($null -ne $property.Value) { $row[$property.Name]=$property.Value } }
            [void]$table.Rows.Add($row)
        }
    }
    $Grid.ItemsSource=$table.DefaultView
}

function Open-HeimdallReports {
    if ($null -eq $state.Snapshot) { throw 'Load a workbook first.' }
    $dialog = New-HeimdallDialog (Get-HeimdallMarkup 'heimdall-reports.xaml')
    $data=$state.Snapshot
    $month=$dialog.FindName('Month')
    $kind=$dialog.FindName('Kind')
    $status=$dialog.FindName('Status')
    $report=@{Rows=@()}
    $month.SelectedDate=(Get-LocalTime).Date
    $refresh={
        if ($null -eq $month.SelectedDate) { return }
        $report.Rows=@(Get-MonthlyReport $data $month.SelectedDate $kind.SelectedItem.Content)
        Show-ReportRows $dialog.FindName('Rows') $report.Rows
        $status.Text="$($report.Rows.Count) results for $($month.SelectedDate.ToString('MMMM yyyy'))."
        $dialog.FindName('Export').IsEnabled=$report.Rows.Count -gt 0
    }
    $month.Add_SelectedDateChanged({ & $refresh })
    $kind.Add_SelectionChanged({ & $refresh })
    $dialog.FindName('Export').Add_Click({
        try { if (Export-HeimdallCsv "Heimdall $($month.SelectedDate.ToString('yyyy-MM')).csv" $report.Rows) { $status.Text='CSV exported.' } }
        catch { $status.Text=$_.Exception.Message }
    })
    & $refresh
    [void]$dialog.ShowDialog()
}

function Open-PurchasePrices {
    $item=$controls.ReceiveItem.SelectedItem
    if ($null -eq $item -or $null -eq $state.Snapshot) { throw 'Select an item to see its supplier prices.' }
    $entries=@($state.Snapshot.PurchaseHistory.Entries | Where-Object { $_.Item -ieq $item.RawItem -and $_.Price -is [double] })
    if (-not $entries.Count) { throw 'There are no recorded prices for this item.' }
    $lines=@(foreach ($group in ($entries | Group-Object Supplier | Sort-Object Name)) {
        if ($group.Name) { $group.Name } else { 'Supplier missing' }
        foreach ($row in ($group.Group | Sort-Object Date -Descending | Select-Object -First 10)) {
            $date=if ($row.Date) { $row.Date.ToString('dd MMM yyyy') } else { 'No date' }
            "  $date | R$($row.Price) per stock unit"
        }
        ''
    })
    [void][Windows.MessageBox]::Show($window,($lines -join [Environment]::NewLine),"$($item.Item) price history")
}

function Open-BatchStocktake {
    Require-HeimdallUser -Admin
    $tracker = $state.Tracker
    $path = $paths[$tracker]
    $data = Read-PreviewData
    if (-not $data.Inventory.Count) { throw 'Load a tracker with stock items first.' }
    $dialog = New-HeimdallDialog (Get-HeimdallMarkup 'batch-stocktake.xaml')
    $fields = @{}
    foreach ($name in @('Day','Reason','Counts','Status','Save','Preview')) { $fields[$name] = $dialog.FindName($name) }
    $fields.Day.SelectedDate = $controls.UsageDate.SelectedDate
    $rows = @(foreach ($item in $data.Inventory) {
        [pscustomobject]@{Item=$item.Item; Unit=$item.Unit; OnHand=$item.OnHand; Shelf=''; Reason=''; Delta=$null}
    })
    $fields.Counts.ItemsSource = $rows
    $batch = @{ Entries=@(); Day=$null }
    $fields.Preview.Add_Click({
        if ($fields.Save.IsEnabled) {
            $fields.Counts.IsReadOnly = $false
            $fields.Day.IsEnabled = $true
            $fields.Reason.IsEnabled = $true
            $fields.Counts.ItemsSource = $rows
            $fields.Preview.Content = 'Preview counts'
            $fields.Save.IsEnabled = $false
            $fields.Status.Text = ''
            return
        }
        try {
            [void]$fields.Counts.CommitEdit()
            [void]$fields.Counts.CommitEdit([Windows.Controls.DataGridEditingUnit]::Row,$true)
            if ($null -eq $fields.Day.SelectedDate) { throw 'Choose a count date.' }
            $counted = @($rows | Where-Object { -not [string]::IsNullOrWhiteSpace($_.Shelf) })
            if (-not $counted.Count) { throw 'Enter at least one shelf count.' }
            $batch.Entries = @(foreach ($row in $counted) {
                $reason = if ($row.Reason.Trim()) { $row.Reason } else { $fields.Reason.Text }
                $entry = New-Stocktake $row.Item $row.Shelf $reason $data.Inventory $tracker
                $row.Delta = $entry.Adjustment
                $entry
            })
            $batch.Day = $fields.Day.SelectedDate
            $fields.Counts.IsReadOnly = $true
            $fields.Counts.ItemsSource = $counted
            $fields.Day.IsEnabled = $false
            $fields.Reason.IsEnabled = $false
            $fields.Preview.Content = 'Edit counts'
            $fields.Save.IsEnabled = $true
            $fields.Status.Text = "$($batch.Entries.Count) counts ready for $tracker."
        } catch { $fields.Status.Text = $_.Exception.Message }
    })
    $fields.Save.Add_Click({
        $fields.Save.IsEnabled = $false
        try {
            Save-Stocktake $path $batch.Day $batch.Entries $tracker { param($target) Confirm-StocktakeSetup $target }
            $dialog.DialogResult = $true
        } catch {
            $fields.Status.Text = $_.Exception.Message
            $fields.Save.IsEnabled = $true
        }
    })
    if ($dialog.ShowDialog()) {
        Refresh-Stock
        Show-HeimdallPage Overview
        Set-HeimdallStatus "Saved $($batch.Entries.Count) stocktake counts to $tracker." Saved
    }
}

function Open-BatchReceipts {
    $tracker = $state.Tracker
    $path = $paths[$tracker]
    $data = Read-PreviewData
    if (-not $data.Inventory.Count) { throw 'Load a tracker first.' }
    $dialog = New-HeimdallDialog (Get-HeimdallMarkup 'receive-several-items.xaml')
    $fields = @{}
    foreach ($name in @('Day','Supplier','Buyer','Invoice','Lines','Status','Save','Preview')) { $fields[$name] = $dialog.FindName($name) }
    $fields.Day.SelectedDate = $controls.UsageDate.SelectedDate
    $fields.Supplier.ItemsSource = $data.PurchaseHistory.Suppliers
    $fields.Supplier.Text = $controls.Supplier.Text
    $fields.Buyer.ItemsSource = $data.PurchaseHistory.Buyers
    $fields.Buyer.Text = $controls.Buyer.Text
    $fields.Invoice.Text = $controls.Invoice.Text
    $rows = @(foreach ($item in $data.Inventory) {
        $prior = $data.PurchaseHistory.Items[$item.RawItem]
        $price = if ($null -ne $prior) { [string]$prior.Price } else { '' }
        [pscustomobject]@{ Item=$item.Item; Unit=$item.Unit; Quantity=''; Price=$price; Paid=''; Total=$null }
    })
    $fields.Lines.ItemsSource = $rows
    $batch = @{ Entries=@(); Day=$null }
    $fields.Preview.Add_Click({
        $editing = $fields.Save.IsEnabled
        if ($editing) {
            $fields.Lines.ItemsSource = $rows
            $fields.Save.IsEnabled = $false
            $fields.Preview.Content = 'Preview delivery'
            $fields.Status.Text = ''
        } else {
            try {
                [void]$fields.Lines.CommitEdit()
                [void]$fields.Lines.CommitEdit([Windows.Controls.DataGridEditingUnit]::Row,$true)
                $entered = @($rows | Where-Object { $_.Quantity.Trim() })
                if (-not $entered.Count -or $null -eq $fields.Day.SelectedDate) { throw 'Enter a date and at least one quantity.' }
                $batch.Entries = @(foreach ($row in $entered) {
                    $receipt = New-Receipt $row.Item $row.Quantity $fields.Supplier.Text $row.Price $data.Inventory $tracker -Invoice $fields.Invoice.Text -Paid $row.Paid -Buyer $fields.Buyer.Text -Category $controls.Category.Text
                    $row.Total = $receipt.Total
                    $receipt
                })
                $batch.Day = $fields.Day.SelectedDate
                $total = ($batch.Entries | Measure-Object Total -Sum).Sum
                $fields.Lines.ItemsSource = $entered
                $fields.Save.IsEnabled = $true
                $fields.Preview.Content = 'Edit delivery'
                $fields.Status.Text = ('{0} lines, R{1:0.00} total' -f $batch.Entries.Count,$total)
            } catch { $fields.Status.Text = $_.Exception.Message; return }
        }
        $fields.Lines.IsReadOnly = -not $editing
        foreach ($name in @('Day','Supplier','Buyer','Invoice')) { $fields[$name].IsEnabled = $editing }
    })
    $fields.Save.Add_Click({
        $fields.Save.IsEnabled = $false
        try {
            Save-Receipt $path $batch.Day $batch.Entries $tracker
            $dialog.DialogResult = $true
        } catch {
            $fields.Status.Text = $_.Exception.Message
            $fields.Save.IsEnabled = $true
        }
    })
    if ($dialog.ShowDialog()) {
        Refresh-Stock
        Set-HeimdallStatus "Saved $($batch.Entries.Count) purchase lines to $tracker." Saved
    }
}

function Open-ReorderSettings($Item) {
    Require-HeimdallUser -Admin
    $tracker = $state.Tracker
    $path = $paths[$tracker]
    $dialog = New-HeimdallDialog (Get-HeimdallMarkup 'reorder-settings.xaml')
    $fields = @{}
    foreach ($name in @('Title','Unit','Level','Target','Minimum','Supplier','Ordered','Status','Save')) { $fields[$name] = $dialog.FindName($name) }
    $fields.Title.Text = $Item.Item
    $fields.Unit.ItemsSource = @($state.Inventory | ForEach-Object Unit | Where-Object { $_ } | Sort-Object -Unique)
    $fields.Unit.Text = $Item.StockUnit
    $fields.Level.Text = [string]$Item.ReorderLevel
    $fields.Target.Text = [string]$Item.OrderTarget
    $fields.Minimum.Text = [string]$Item.MinimumOrder
    $fields.Supplier.ItemsSource = $state.Snapshot.PurchaseHistory.Suppliers
    $fields.Supplier.Text = $Item.Supplier
    $fields.Ordered.IsChecked = $Item.Ordered
    $fields.Save.Add_Click({
        $fields.Save.IsEnabled = $false
        try {
            $level = if ($fields.Level.Text.Trim()) { Read-Quantity $fields.Level.Text $tracker -AllowZero }
            $target = if ($fields.Target.Text.Trim()) { Read-Quantity $fields.Target.Text $tracker -AllowZero }
            $minimum = if ($fields.Minimum.Text.Trim()) { Read-Quantity $fields.Minimum.Text $tracker -AllowZero }
            if ($fields.Unit.Text.Trim() -cne $Item.StockUnit) {
                $message = 'Keep the same unit size as your existing stock and transactions. Heimdall will not convert old quantities.'
                if ([Windows.MessageBox]::Show($dialog,$message,'Change stock unit','YesNo','Warning','No') -ne 'Yes') {
                    $fields.Save.IsEnabled = $true
                    return
                }
            }
            Save-ReorderSettings $path $tracker $Item $level $target $fields.Supplier.Text.Trim() $fields.Ordered.IsChecked -Unit $fields.Unit.Text -Minimum $minimum
            $dialog.DialogResult = $true
        } catch {
            $fields.Status.Text = $_.Exception.Message
            $fields.Save.IsEnabled = $true
        }
    })
    if ($dialog.ShowDialog()) {
        Refresh-Stock
        $controls.StockStatus.Text = "Saved reorder settings for $($Item.Item)."
    }
}

function Open-UsageNameRepair {
    if ($null -eq $state.Snapshot) { throw 'Load the workbook first.' }
    $tracker = $state.Tracker
    $path = $paths[$tracker]
    $known = @{}
    foreach ($item in $state.Inventory) { $known[$item.RawItem] = $true }
    $oldNames = @($state.Snapshot.Recent | ForEach-Object { [string]$_.Original[1] } |
        Where-Object { $_ -and -not $known.ContainsKey($_) } | Sort-Object -Unique)
    if (-not $oldNames.Count) { throw 'No unmatched usage names were found.' }
    $dialog = New-HeimdallDialog (Get-HeimdallMarkup 'repair-usage-names.xaml')
    $fields = @{}
    foreach ($name in @('Old','Target','Status','Preview','Save')) { $fields[$name] = $dialog.FindName($name) }
    $fields.Old.ItemsSource = $oldNames
    $fields.Target.ItemsSource = @($state.Inventory | Sort-Object Item)
    $repair = @{ Review=$null }
    foreach ($picker in @($fields.Old,$fields.Target)) {
        $picker.Add_SelectionChanged({ $fields.Save.IsEnabled = $false; $repair.Review = $null; $fields.Status.Text = '' })
    }
    $fields.Preview.Add_Click({
        $fields.Save.IsEnabled = $false
        try {
            if ($null -eq $fields.Old.SelectedItem -or $null -eq $fields.Target.SelectedItem) { throw 'Choose the old name and stock item.' }
            $repair.Review = Invoke-UsageNameRepair $path $tracker $fields.Old.SelectedItem $fields.Target.SelectedItem.Item
            $review = $repair.Review
            $fields.Status.Text = "$($review.Count) rows. On hand: $($review.Before) to $($review.After) $($review.Unit). Existing adjustments remain in Excel."
            $fields.Save.IsEnabled = $true
        } catch { $fields.Status.Text = $_.Exception.Message }
    })
    $fields.Save.Add_Click({
        try {
            if ($repair.Review.After -lt 0) {
                $question = "This repair leaves $($repair.Review.After) on hand. Save anyway?"
                if ([Windows.MessageBox]::Show($dialog,$question,'Negative balance','YesNo','Warning','No') -ne 'Yes') { return }
            }
            [void](Invoke-UsageNameRepair $path $tracker $fields.Old.SelectedItem $fields.Target.SelectedItem.Item $repair.Review)
            $dialog.DialogResult = $true
        } catch { $fields.Status.Text = $_.Exception.Message; $fields.Save.IsEnabled = $false }
    })
    if ($dialog.ShowDialog()) {
        Refresh-Stock -ScanHealth
        $controls.HealthStatus.Text = "Repaired $($repair.Review.Count) usage names and saved a backup."
    }
}

function Open-HeimdallSettings {
    Require-HeimdallUser -Admin
    $tracker = $state.Tracker
    $lists = Get-EntryLists $preferences $tracker
    $defaults = Get-EntryDefaults $preferences $tracker
    if ($null -ne $state.Snapshot) {
        $shared = $state.Snapshot.EntrySettings
        foreach ($key in @('Locations','Reasons','CountReasons')) {
            if ($shared.ContainsKey($key)) { $lists[$key] = $shared[$key] }
        }
    } else { $shared = @{} }
    $dialog = New-HeimdallDialog (Get-HeimdallMarkup 'heimdall-settings.xaml')
    $dialog.FindName('Title').Text = "$tracker settings"
    foreach ($name in $lists.Keys) { $dialog.FindName($name).Text = $lists[$name] -join [Environment]::NewLine }
    $dialog.FindName('DefaultLocation').Text = if ($shared.ContainsKey('DefaultLocation')) { $shared.DefaultLocation[0] } else { $defaults.Location }
    $dialog.FindName('DefaultReason').Text = if ($shared.ContainsKey('DefaultReason')) { $shared.DefaultReason[0] } else { $defaults.Reason }
    $dialog.FindName('Restore').Add_Click({
        try { Open-BackupRestore } catch { $dialog.FindName('Status').Text = $_.Exception.Message }
    })
    $dialog.FindName('Rollover').Add_Click({
        try { Open-PeriodRollover } catch { $dialog.FindName('Status').Text = $_.Exception.Message }
    })
    $dialog.FindName('Apply').Add_Click({
        try {
            $updated = @{}
            foreach ($name in $lists.Keys) {
                $updated[$name] = @($dialog.FindName($name).Text -split '\r?\n' | ForEach-Object { $_.Trim() } |
                    Where-Object { $_ } | Select-Object -Unique)
                if (-not $updated[$name].Count) { throw 'Keep at least one choice in each list.' }
            }
            $updated.DefaultLocation = $dialog.FindName('DefaultLocation').Text.Trim()
            $updated.DefaultReason = $dialog.FindName('DefaultReason').Text.Trim()
            if ($updated.DefaultLocation -notin $updated.Locations -or $updated.DefaultReason -notin $updated.Reasons) {
                throw 'Choose defaults that appear in the corresponding lists.'
            }
            Save-SharedEntrySettings $paths[$tracker] $tracker $updated
            $dialog.DialogResult = $true
        } catch { $dialog.FindName('Status').Text = $_.Exception.Message }
    })
    if ($dialog.ShowDialog()) {
        $state.SettingsPath=''
        Refresh-Stock
        Set-HeimdallStatus "Saved shared choices in the $tracker workbook." Saved
    }
}

function Open-Correction($Entry) {
    Require-HeimdallUser -Admin
    [xml]$form = (Get-HeimdallMarkup 'correct-usage-entry.xaml')
    $xmlReader = [Xml.XmlNodeReader]::new($form)
    try { $dialog = [Windows.Markup.XamlReader]::Load($xmlReader) } finally { $xmlReader.Dispose() }
    $dialog.Owner = $window
    $fields = @{}
    foreach ($name in @('Source', 'Date', 'Person', 'Item', 'Quantity', 'Location', 'Reason', 'Problem', 'Apply','Void')) {
        $fields[$name] = $dialog.FindName($name)
    }
    $tracker = $state.Tracker
    $path = $paths[$tracker]
    $fields.Source.Text = "$tracker | Usage Log row $($Entry.SheetRow)"
    $fields.Date.SelectedDate = $Entry.Date
    $fields.Person.Text = $Entry.Person
    $fields.Quantity.Text = [string]$Entry.Quantity
    $fields.Location.Text = [string]$Entry.Original[5]
    $fields.Reason.Text = (Get-UsageNoteParts ([string]$Entry.Original[6])).Reason
    $fields.Item.ItemsSource = @($state.Inventory | Sort-Object -Property Item)
    $fields.Item.SelectedItem = $fields.Item.ItemsSource | Where-Object { $_.Item -ceq $Entry.Item } | Select-Object -First 1
    $fields.Date.Add_DateValidationError({ $fields.Date.SelectedDate = $null })
    $fields.Apply.Add_Click({
        $fields.Apply.IsEnabled = $false
        $dialog.Cursor = [Windows.Input.Cursors]::Wait
        try {
            if ($null -eq $fields.Date.SelectedDate) { throw 'Choose a valid date.' }
            if ($null -eq $fields.Item.SelectedItem) { throw 'Choose an item from Stock Overview.' }
            $quantity = Read-Quantity $fields.Quantity.Text $tracker
            $confirm = {
                param($shortage)
                $prompt = "$($shortage.Item) would go from $($shortage.OnHand) to $($shortage.Projected) on hand.`n`nSave the correction anyway?"
                $answer = [Windows.MessageBox]::Show($dialog, $prompt, 'Stock would go below zero', 'YesNo', 'Warning', 'No')
                return $answer -eq [Windows.MessageBoxResult]::Yes
            }
            $details = @{Location=$fields.Location.Text;Reason=$fields.Reason.Text}
            Correct-Usage $path $tracker $Entry $fields.Date.SelectedDate $fields.Person.Text $fields.Item.SelectedItem.Item $quantity $confirm @details
            $dialog.DialogResult = $true
        } catch {
            $fields.Problem.Text = $_.Exception.Message
            $fields.Apply.IsEnabled = $true
        } finally {
            $dialog.Cursor = $null
        }
    })
    $fields.Void.Add_Click({
        try {
            if ($null -eq $Entry.Date -or $Entry.Quantity -eq 0) { throw 'This entry needs a valid date and a nonzero quantity before it can be voided.' }
            if ($fields.Reason.Text.Trim() -ceq (Get-UsageNoteParts ([string]$Entry.Original[6])).Reason) { throw 'Enter a new reason for voiding this entry.' }
            $answer = [Windows.MessageBox]::Show($dialog, 'Set this usage quantity to zero and keep the original in Notes?', 'Void usage entry', 'YesNo', 'Warning', 'No')
            if ($answer -ne [Windows.MessageBoxResult]::Yes) { return }
            Correct-Usage $path $tracker $Entry $Entry.Date $Entry.Person $Entry.Item 0 -Void -Reason $fields.Reason.Text
            $dialog.DialogResult = $true
        } catch { $fields.Problem.Text = $_.Exception.Message }
    })
    if ($dialog.ShowDialog()) {
        Clear-Preview
        Refresh-Stock
        Set-HeimdallStatus "Updated the entry in $tracker." Saved
    }
}

$lastTracker = Join-Path $preferences 'last-tracker.txt'
$controls.Tracker.SelectedIndex = if ([IO.File]::Exists($lastTracker) -and [IO.File]::ReadAllText($lastTracker).Trim() -eq 'Stationery') { 1 } else { 0 }
Select-Tracker $false
Show-HeimdallPage Overview
Restore-HeimdallDesktop
$window.Add_StateChanged({
    if ($window.WindowState -ne 'Minimized') { $desktop.Maximized = $window.WindowState -eq 'Maximized' }
})
$window.Add_Closing({ Save-HeimdallDesktop })
$controls.ToggleSidebar.Add_Click({ Set-HeimdallSidebar (-not $desktop.SidebarExpanded) })
foreach ($page in @('Overview','Stock','Activity','Health','Take','Receive','Stocktake','Requests','Attention')) {
    $controls["Nav$page"].Add_Click({
        param($sender,$eventArgs)
        Show-HeimdallPage ([string]$sender.Tag)
    })
}
$controls.OverviewAttention.Add_Click({ Show-HeimdallPage Attention })
$controls.RefreshAttention.Add_Click({
    Update-HeimdallAttention -Recent
    Refresh-Stock
})
$controls.AttentionList.Add_SelectionChanged({
    $selected = $controls.AttentionList.SelectedItem
    $controls.GoToAttention.IsEnabled = $null -ne $selected
    $controls.GoToAttention.Content = if ($null -ne $selected) { $selected.Button } else { 'Open selected item' }
})
$controls.GoToAttention.Add_Click({ Open-HeimdallAttentionItem })
$controls.AttentionAudit.Add_Click({ try { Open-HeimdallAudit } catch { $controls.AttentionActivityStatus.Text = $_.Exception.Message } })
$controls.RequestList.Add_SelectionChanged({
    $selected = $controls.RequestList.SelectedItem
    $suggestion = $null -ne $selected -and $selected.Kind -eq 'Suggestion'
    $open = -not (Test-HeimdallRequestOnly) -and $null -ne $selected -and $selected.Status -eq 'Open' -and
        (-not $suggestion -or (Test-HeimdallAdmin))
    $controls.FulfilRequest.Content = if ($suggestion) { 'Accept suggestion' } else { 'Mark fulfilled' }
    $controls.FulfilRequest.IsEnabled = $open
    $controls.DeclineRequest.IsEnabled = $open
})
$controls.NewRequest.Add_Click({
    try { Open-HeimdallRequestEditor $null } catch { $controls.RequestStatus.Text = $_.Exception.Message }
})
$controls.NewSuggestion.Add_Click({
    try { Open-HeimdallRequestEditor -Suggestion } catch { $controls.RequestStatus.Text = $_.Exception.Message }
})
$controls.ImportRequest.Add_Click({
    if (Test-HeimdallRequestOnly) { return }
    $picker = [Microsoft.Win32.OpenFileDialog]::new()
    $picker.Filter = 'Heimdall request (*.json)|*.json'
    if ($picker.ShowDialog($window)) {
        try { Open-HeimdallRequestEditor (Read-HeimdallRequestFile $picker.FileName) }
        catch { $controls.RequestStatus.Text = $_.Exception.Message }
    }
})
$controls.GetRequestForm.Add_Click({
    try { Open-HeimdallRequestShare } catch { $controls.RequestStatus.Text = $_.Exception.Message }
})
$controls.FulfilRequest.Add_Click({ try { Close-HeimdallRequest Fulfilled } catch { $controls.RequestStatus.Text = $_.Exception.Message } })
$controls.DeclineRequest.Add_Click({ try { Close-HeimdallRequest Declined } catch { $controls.RequestStatus.Text = $_.Exception.Message } })
foreach ($disclosure in @($controls.WorkbookDetails,$controls.ReceiptExtras)) {
    $disclosure.Add_Expanded({ Update-HeimdallWorkspaceHeight })
    $disclosure.Add_Collapsed({ Update-HeimdallWorkspaceHeight })
}
$controls.Tracker.Add_SelectionChanged({
    if (Test-HeimdallRequestOnly) { return }
    Select-Tracker $true
    try { Save-LocalSetting $preferences 'last-tracker.txt' $state.Tracker } catch {}
})
$window.Add_ContentRendered({
    Show-HeimdallWelcome
    Start-HeimdallStockView
})
$controls.RefreshOverview.Add_Click({ Refresh-Stock })
$controls.OverviewCount.Add_Click({
    try {
        Show-HeimdallPage Stocktake
        Open-BatchStocktake
    } catch { Set-HeimdallStatus $_.Exception.Message Error }
})
$controls.OverviewStock.Add_Click({ Show-HeimdallPage Stock })
$controls.OverviewHealth.Add_Click({ Show-HeimdallPage Health; Refresh-Stock -ScanHealth })
$controls.OverviewActivity.Add_Click({ Show-HeimdallPage Activity })
$controls.Reorders.Add_SelectionChanged({
    $available = $null -ne $controls.Reorders.SelectedItem
    $controls.ViewReorder.IsEnabled = $available
    $controls.ReceiveReorder.IsEnabled = $available
})
$controls.ViewReorder.Add_Click({ Show-StockItem $controls.Reorders.SelectedItem.Item })
$controls.ReceiveReorder.Add_Click({
    $item = $controls.Reorders.SelectedItem
    $controls.ReceiveNewProduct.IsChecked = $false
    Show-HeimdallPage Receive
    $controls.ReceiveItem.SelectedItem = $item
    if ($item.Supplier) { $controls.Supplier.Text = $item.Supplier }
})
$controls.CopyOrderList.Add_Click({ try { Open-OrderActions } catch { $controls.OverviewStatus.Text = $_.Exception.Message } })
$controls.OverviewRecent.Add_SelectionChanged({ $controls.CorrectLatest.IsEnabled = (Test-HeimdallAdmin) -and $null -ne $controls.OverviewRecent.SelectedItem })
$controls.CorrectLatest.Add_Click({
    try { Open-Correction $controls.OverviewRecent.SelectedItem }
    catch { $controls.OverviewStatus.Text = $_.Exception.Message }
})
$controls.Refresh.Add_Click({ Refresh-Stock })
$controls.RefreshActivity.Add_Click({ Refresh-Stock })
$controls.RefreshHealth.Add_Click({ Refresh-Stock -ScanHealth })
$controls.ExtendStationery.Add_Click({
    try {
        if ([Windows.MessageBox]::Show($window,'Convert stationery stock formulas to table references and keep a backup?', 'Extend formulas','YesNo','Question','No') -ne 'Yes') { return }
        $number = Convert-StationeryStockFormulas $paths.Stationery
        Refresh-Stock -ScanHealth
        $controls.HealthStatus.Text = if ($number) { "Converted $number formulas with no change to existing quantities or spend." } else { 'No fixed stock ranges needed conversion.' }
    } catch { $controls.HealthStatus.Text = $_.Exception.Message }
})
$controls.RepairNames.Add_Click({ try { Open-UsageNameRepair } catch { $controls.HealthStatus.Text = $_.Exception.Message } })
$controls.CreateAliases.Add_Click({
    try {
        $question = 'Create an editable Aliases sheet in this workbook? Heimdall will back it up first.'
        if ([Windows.MessageBox]::Show($window,$question,'Set up aliases','YesNo','Information','No') -ne 'Yes') { return }
        Initialize-WorkbookAliases $paths[$state.Tracker] $state.Tracker
        Refresh-Stock -ScanHealth
        $controls.HealthStatus.Text = 'Aliases sheet created. Edit the shortcuts in Excel.'
    } catch { $controls.HealthStatus.Text = $_.Exception.Message }
})
$controls.Health.Add_SelectionChanged({
    $finding = $controls.Health.SelectedItem
    $controls.ReviewFinding.IsEnabled = $null -ne $finding -and
        ($null -ne $finding.PSObject.Properties['Item'] -or $null -ne (Get-FindingActivity $finding))
})
$controls.ReviewFinding.Add_Click({
    $finding = $controls.Health.SelectedItem
    if ($null -ne $finding.PSObject.Properties['Item']) { Show-StockItem $finding.Item }
    else {
        $entry = Get-FindingActivity $finding
        if ($null -ne $entry) {
            Show-HeimdallPage Activity
            $controls.ActivitySearch.Text = $entry.Item
            if ($controls.Activity.ItemsSource -notcontains $entry) { $controls.Activity.ItemsSource = @($entry) }
            $controls.Activity.SelectedItem = $entry
            $controls.Activity.ScrollIntoView($entry)
        }
    }
})
$controls.Activity.Add_SelectionChanged({ $controls.EditEntry.IsEnabled = (Test-HeimdallAdmin) -and $null -ne $controls.Activity.SelectedItem })
$controls.ActivitySearch.Add_TextChanged({ Show-Activity })
$controls.CopyUsageReport.Add_Click({
    try {
        if ($null -eq $state.Snapshot) { throw 'Load the workbook first.' }
        $today = (Get-LocalTime).Date
        $start = $today.AddDays(-29)
        $entries = @($state.Snapshot.Recent | Where-Object { $null -ne $_.Date -and $_.Date -ge $start -and $_.Date -le $today })
        if (-not $entries.Count) { throw 'No dated usage entries in the last 30 days.' }
        $tab = [char]9
        $lines = @("Person${tab}Item${tab}Unit${tab}Quantity")
        foreach ($group in ($entries | Group-Object Person, Item, Unit | Sort-Object Name)) {
            $first = $group.Group[0]
            $quantity = ($group.Group | Where-Object { $_.Quantity -is [double] } | Measure-Object Quantity -Sum).Sum
            $lines += "$($first.Person)${tab}$($first.Item)${tab}$($first.Unit)${tab}$quantity"
        }
        [Windows.Clipboard]::SetText($lines -join [Environment]::NewLine)
        $controls.ActivityStatus.Text = '30-day usage report copied.'
    } catch { $controls.ActivityStatus.Text = $_.Exception.Message }
})
$controls.EditEntry.Add_Click({
    try { Open-Correction $controls.Activity.SelectedItem }
    catch { $controls.ActivityStatus.Text = $_.Exception.Message }
})
$controls.Search.Add_TextChanged({ Show-Stock })
$controls.StockFilter.Add_SelectionChanged({ Show-Stock })
$controls.StockSort.Add_SelectionChanged({ Show-Stock })
$controls.BatchCount.Add_Click({ try { Open-BatchStocktake } catch { Set-HeimdallStatus $_.Exception.Message Error } })
$controls.BatchReceive.Add_Click({ try { Open-BatchReceipts } catch { Set-HeimdallStatus $_.Exception.Message Error } })
$controls.Reports.Add_Click({ try { Open-HeimdallReports } catch { Set-HeimdallStatus $_.Exception.Message Error } })
$controls.PriceHistory.Add_Click({ try { Open-PurchasePrices } catch { Set-HeimdallStatus $_.Exception.Message Error } })
$controls.AddBasket.Add_Click({
    try {
        $item = $controls.QuickItem.SelectedItem
        if ($null -eq $item -or -not $item.Unit) { throw 'Choose an item with a stock unit first.' }
        $quantity = Read-Quantity $controls.QuickQuantity.Text $state.Tracker
        $queued = $state.Basket | Where-Object Item -CEQ $item.Item | Select-Object -First 1
        if ($null -ne $queued) { $queued.Quantity += $quantity }
        else { $state.Basket += [pscustomobject]@{Item=$item.Item;Quantity=$quantity} }
        $controls.QuickQuantity.Clear()
        Update-Basket
    } catch { Set-HeimdallStatus $_.Exception.Message Error }
})
$controls.ClearBasket.Add_Click({ $state.Basket = @(); Update-Basket })
$controls.RepeatLast.Add_Click({
    try {
        if ($state.Basket.Count -or $controls.QuickQuantity.Text.Trim()) { throw 'Clear the current items before repeating an entry.' }
        if ($null -eq $state.Snapshot) { throw 'Load a workbook first.' }
        $person = $controls.QuickPerson.Text.Trim()
        $entry = $state.Snapshot.Recent | Where-Object { $_.Quantity -gt 0 -and (-not $person -or $_.Person -ieq $person) } | Select-Object -First 1
        if ($null -eq $entry) { throw 'There is no prior usage to repeat.' }
        $item = $controls.QuickItem.ItemsSource | Where-Object { $_.RawItem -ceq $entry.Original[1] } | Select-Object -First 1
        if ($null -eq $item) { throw 'The last item no longer matches Stock Overview.' }
        $controls.QuickItem.SelectedItem = $item
        $controls.QuickQuantity.Text = [string]$entry.Quantity
        $controls.QuickPerson.Text = $entry.Person
        $location = ([string]$entry.Original[5]).Trim()
        $reason = (Get-UsageNoteParts ([string]$entry.Original[6])).Reason
        if ($location) { $controls.Location.Text = $location }
        if ($reason) { $controls.Reason.Text = $reason }
        $controls.UsageDate.SelectedDate = (Get-LocalTime).Date
        $controls.Preview.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    } catch { Set-HeimdallStatus $_.Exception.Message Error }
})
$controls.EditReorder.Add_Click({ try { Open-ReorderSettings $controls.Stock.SelectedItem } catch { $controls.StockStatus.Text = $_.Exception.Message } })
$controls.RenameItem.Add_Click({ try { Open-ItemRename $controls.Stock.SelectedItem } catch { $controls.StockStatus.Text = $_.Exception.Message } })
$controls.Stock.Add_SelectionChanged({
    $selected = $controls.Stock.SelectedItem
    $controls.CopyItem.IsEnabled = $null -ne $selected
    $controls.EditReorder.IsEnabled = (Test-HeimdallAdmin) -and $null -ne $selected
    $controls.RenameItem.IsEnabled = $controls.EditReorder.IsEnabled
    $picker = Get-ActiveItemPicker
    if ($picker -eq $controls.ReceiveItem -and $controls.ReceiveNewProduct.IsChecked) { return }
    if ($null -ne $selected -and ($null -eq $picker.SelectedItem -or $selected.Item -cne $picker.SelectedItem.Item)) {
        $picker.SelectedItem = $selected
    }
})
foreach ($picker in @($controls.QuickItem, $controls.ReceiveItem, $controls.StocktakeItem)) {
    $picker.Add_SelectionChanged({
        param($sender, $eventArgs)
        $active = Get-ActiveItemPicker
        if ($sender -ne $active) { return }
        if ($sender -eq $controls.ReceiveItem -and $controls.ReceiveNewProduct.IsChecked) { return }
        $item = $active.SelectedItem
        $selected = $controls.Stock.SelectedItem
        if ($null -eq $item) {
            $controls.Stock.SelectedItem = $null
        } elseif ($null -ne $controls.Stock.ItemsSource -and ($null -eq $selected -or $selected.Item -cne $item.Item)) {
            $controls.Stock.SelectedItem = $controls.Stock.ItemsSource | Where-Object { $_.Item -ceq $item.Item } | Select-Object -First 1
        }
        if (-not $controls.TakeTab.IsSelected -or -not $controls.MessageTab.IsSelected) { Clear-Preview }
        if ($sender -eq $controls.ReceiveItem -and $null -ne $item -and $null -ne $state.Snapshot) {
            $last = $state.Snapshot.PurchaseHistory.Items[$item.RawItem]
            if ($null -ne $last) {
                if (-not $controls.Supplier.Text.Trim()) { $controls.Supplier.Text = $last.Supplier }
                if (-not $controls.UnitCost.Text.Trim() -and $null -ne $last.Price) { $controls.UnitCost.Text = [string]$last.Price }
                if (-not $controls.Category.Text.Trim() -and $last.Category) { $controls.Category.Text = $last.Category }
            }
        }
    })
}
$controls.Message.Add_TextChanged({ Clear-Preview })
foreach ($field in @($controls.QuickQuantity, $controls.ReceiveQuantity, $controls.UnitCost, $controls.Invoice, $controls.TotalPaid,
        $controls.ShelfCount, $controls.PackSize, $controls.NewProductName, $controls.NewProductUnit, $controls.NewProductReorder)) {
    $field.Add_TextChanged({ Clear-Preview })
}
$controls.ReceiveNewProduct.Add_Checked({
    if ($null -ne $controls.ReceiveItem.SelectedItem) {
        $controls.ReceiveItem.SelectedItem = $null
        $controls.Supplier.Text = ''
        $controls.UnitCost.Clear()
        $controls.TotalPaid.Clear()
        $controls.Category.Text = ''
    }
    $controls.ReceiveItem.Visibility = 'Collapsed'
    $controls.NewProductFields.Visibility = 'Visible'
    $controls.PriceHistory.IsEnabled = $false
    Clear-Preview
    Update-HeimdallWorkspaceHeight
    [void]$controls.NewProductName.Focus()
})
$controls.ReceiveNewProduct.Add_Unchecked({
    $controls.ReceiveItem.Visibility = 'Visible'
    $controls.NewProductFields.Visibility = 'Collapsed'
    $controls.PriceHistory.IsEnabled = $true
    Clear-Preview
    Update-HeimdallWorkspaceHeight
})
$controls.EntryMode.Add_SelectionChanged({
    param($sender, $eventArgs)
    if ($eventArgs.Source -ne $controls.EntryMode) { return }
    $receive = $controls.ReceiveTab.IsSelected
    $count = $controls.StocktakeTab.IsSelected
    $usageVisibility = if ($receive -or $count) { 'Collapsed' } else { 'Visible' }
    $controls.EntryTitle.Text = if ($count) { 'Stocktake' } elseif ($receive) { 'Receive stock' } else { 'Log usage' }
    $controls.EntryDateLabel.Content = if ($count) { 'Count _date' } elseif ($receive) { 'Purchase _date' } else { '_Date taken' }
    $controls.UsageDetails.Visibility = $usageVisibility
    $controls.PurchasePreview.Visibility = if ($receive) { 'Visible' } else { 'Collapsed' }
    $controls.CountPreview.Visibility = if ($count) { 'Visible' } else { 'Collapsed' }
    $controls.Rows.Visibility = $usageVisibility
    $controls.Preview.Content = if ($count) { 'Preview adjustment' } elseif ($receive) { 'Preview purchase' } else { 'Preview entries' }
    $controls.Save.Content = if ($count) { 'Approve stocktake' } elseif ($receive) { 'Save to Purchases' } else { 'Save to Usage Log' }
    $picker = Get-ActiveItemPicker
    if (($count -or ($receive -and -not $controls.ReceiveNewProduct.IsChecked)) -and
        $null -eq $picker.SelectedItem -and $null -ne $controls.Stock.SelectedItem) {
        $picker.SelectedItem = $controls.Stock.SelectedItem
    }
    Clear-Preview
})
$controls.TakeMode.Add_SelectionChanged({
    param($sender,$eventArgs)
    if ($eventArgs.Source -eq $controls.TakeMode -and $controls.TakeTab.IsSelected) { Clear-Preview }
})
$controls.CopyItem.Add_Click({
    try {
        [Windows.Clipboard]::SetText($controls.Stock.SelectedItem.Item)
        $controls.StockStatus.Text = "Copied $($controls.Stock.SelectedItem.Item)."
    } catch {
        $controls.StockStatus.Text = 'Could not copy the item name. Try again.'
    }
})
$controls.Browse.Add_Click({
    if (Test-HeimdallRequestOnly) { return }
    $picker = [Microsoft.Win32.OpenFileDialog]::new()
    $picker.Filter = 'Excel workbook (*.xlsx)|*.xlsx'
    $currentPath = $paths[$state.Tracker]
    $picker.InitialDirectory = if ([IO.File]::Exists($currentPath)) { Split-Path -Parent $currentPath }
        else { $workbookFolders[$state.Tracker] }
    if ($picker.ShowDialog($window)) {
        try {
            $tracker = $state.Tracker
            $data = Read-Tracker $tracker $picker.FileName
            Clear-Preview
            $paths[$tracker] = $picker.FileName
            Show-Workbook
            Show-Tracker $data
            Save-WorkbookChoice $preferences $tracker $picker.FileName
            Write-HeimdallLog 'writes.jsonl' @{Operation='Change workbook'; Workbook=$picker.FileName; Tracker=$tracker}
            Set-HeimdallStatus "Workbook remembered for $tracker." Saved
        } catch {
            Set-HeimdallStatus $_.Exception.Message Error
        }
    }
})
$controls.Settings.Add_Click({ try { Open-HeimdallSettings } catch { Set-HeimdallStatus $_.Exception.Message Error } })
foreach ($choice in @($controls.QuickPerson, $controls.Location, $controls.Reason, $controls.CountReason, $controls.Supplier, $controls.Buyer, $controls.Category)) {
    $choice.Add_SelectionChanged({ Clear-Preview })
    $choice.AddHandler([Windows.Controls.Primitives.TextBoxBase]::TextChangedEvent,
        [Windows.Controls.TextChangedEventHandler]{ Clear-Preview }, $true)
}
$controls.UsageDate.Add_SelectedDateChanged({ Clear-Preview })
$controls.UsageDate.Add_DateValidationError({ $controls.UsageDate.SelectedDate = $null })
$controls.Preview.Add_Click({
    Clear-Preview
    try {
        if ($null -eq $controls.UsageDate.SelectedDate) { throw 'Choose a date before previewing.' }
        if ($controls.StocktakeTab.IsSelected) {
            Require-HeimdallUser -Admin
            $item = $controls.StocktakeItem.SelectedItem
            if ($null -eq $item) { throw 'Choose an item to count.' }
            $data = Read-PreviewData
            $state.Stocktake = New-Stocktake $item.Item $controls.ShelfCount.Text $controls.CountReason.Text $data.Inventory $state.Tracker
            $state.Date = $controls.UsageDate.SelectedDate
            $state.PreviewPath = $paths[$state.Tracker]
            $controls.CountPreview.ItemsSource = @($state.Stocktake)
            $controls.PreviewContext.Text = "$($state.Stocktake.Unit) | $($state.Stocktake.Reason)"
            Set-HeimdallStatus "$($state.Tracker) | $($state.Date.ToString('dd MMM yyyy'))"
            Enable-SavePreview
            return
        }
        if ($controls.ReceiveTab.IsSelected) {
            $data = Read-PreviewData
            $inventory = $data.Inventory
            if ($controls.ReceiveNewProduct.IsChecked) {
                $item = New-HeimdallProduct $controls.NewProductName.Text $controls.NewProductUnit.Text $inventory $state.Tracker $controls.NewProductReorder.Text
                $inventory = @($item)
                $state.NewProduct = $item
            } else {
                $item = $controls.ReceiveItem.SelectedItem
                if ($null -eq $item) { throw 'Choose an item to receive.' }
            }
            $receiptFields = @{ Invoice=$controls.Invoice.Text; Paid=$controls.TotalPaid.Text; Buyer=$controls.Buyer.Text; Category=$controls.Category.Text; PackSize=$controls.PackSize.Text }
            $state.Receipt = New-Receipt $item.Item $controls.ReceiveQuantity.Text $controls.Supplier.Text $controls.UnitCost.Text $inventory $state.Tracker @receiptFields
            $state.Date = $controls.UsageDate.SelectedDate
            $state.PreviewPath = $paths[$state.Tracker]
            $controls.PurchasePreview.ItemsSource = @($state.Receipt)
            $controls.PreviewContext.Text = "$($state.Receipt.Quantity) $($state.Receipt.Unit) | Purchases"
            if ($state.Receipt.Invoice) { $controls.PreviewContext.Text += " | Invoice: $($state.Receipt.Invoice)" }
            if ($state.Receipt.ActualPaid) { $controls.PreviewContext.Text += ' | Actual total paid' }
            if ($state.Receipt.PackSize -ne 1) { $controls.PreviewContext.Text += " from $($state.Receipt.Packs) packs" }
            if ($null -ne $state.NewProduct) {
                $controls.PreviewContext.Text = "New product in $($state.Tracker) | $($controls.PreviewContext.Text)"
                if ($null -ne $state.NewProduct.ReorderLevel) {
                    $controls.PreviewContext.Text += " | Reorder at: $($state.NewProduct.ReorderLevel) $($state.NewProduct.Unit)"
                }
            }
            $last = if ($null -eq $state.NewProduct -and $null -ne $state.Snapshot) { $state.Snapshot.PurchaseHistory.Items[$item.RawItem] }
            if ($null -ne $last -and $last.Price -is [double] -and $last.Price -gt 0 -and $state.Receipt.UnitCost -gt ($last.Price * 1.1)) {
                Set-HeimdallStatus "Price is over 10% above the last purchase (R$($last.Price))." Warning
            } else { Set-HeimdallStatus "$($state.Tracker) | $($state.Date.ToString('dd MMM yyyy'))" }
            Enable-SavePreview
            return
        }
        $quick = $controls.QuickTab.IsSelected
        $current = $null
        if ($quick) {
            if ($controls.QuickQuantity.Text.Trim()) {
                if ($null -eq $controls.QuickItem.SelectedItem) { throw 'Choose an item in Quick Entry.' }
                $current = [pscustomobject]@{Item=$controls.QuickItem.SelectedItem.Item;Quantity=Read-Quantity $controls.QuickQuantity.Text $state.Tracker}
            } elseif (-not $state.Basket.Count) { throw 'Choose an item and enter its quantity.' }
        } elseif ([string]::IsNullOrWhiteSpace($controls.Message.Text)) {
            throw 'Enter what was taken first.'
        }
        $details = Get-UsageDetails $controls.Location.Text $controls.Reason.Text
        $data = Read-PreviewData -IncludeAliases:(-not $quick)
        $state.Rows = if ($quick) {
            foreach ($group in (@($state.Basket; $current) | Where-Object { $null -ne $_ } | Group-Object Item)) {
                $quantity = ($group.Group | Measure-Object Quantity -Sum).Sum
                New-QuickUsage $controls.QuickPerson.Text ([string]$quantity) $group.Name $data.Inventory $state.Tracker
            }
        } else {
            @(Convert-Usage $controls.Message.Text $data.Inventory $state.Tracker $data.Aliases)
        }
        $state.Rows = @($state.Rows)
        $state.Date = $controls.UsageDate.SelectedDate
        $state.PreviewPath = $paths[$state.Tracker]
        $state.Details = $details
        $state.Shortages = @(Get-UsageShortages $state.Rows $data.Inventory)
        $controls.Rows.ItemsSource = $state.Rows
        $controls.PreviewContext.Text = "Where: $($details.Location)  |  Reason: $($details.Reason)"
        if ($state.Shortages.Count) { Set-HeimdallStatus 'This would take stock below zero.' Warning }
        else { Set-HeimdallStatus "$($state.Tracker) | $($state.Date.ToString('dd MMM yyyy'))" }
        Enable-SavePreview
    } catch {
        Set-HeimdallStatus $_.Exception.Message Error
    }
})
$controls.Save.Add_Click({
    if ($controls.StocktakeTab.IsSelected) {
        $controls.Save.IsEnabled = $false
        $window.Cursor = [Windows.Input.Cursors]::Wait
        try {
            $tracker = $state.Tracker
            if ($null -eq $state.Stocktake -or $state.PreviewPath -ne $paths[$tracker]) { throw 'Preview the stocktake before saving.' }
            Save-Stocktake $state.PreviewPath $state.Date $state.Stocktake $tracker {
                param($path)
                $message = "Heimdall will back up this workbook, add a Stocktake Log sheet, and link this item's balance formula to that sheet.`n`n$path`n`nCreate the log and save this count?"
                $answer = [Windows.MessageBox]::Show($window, $message, 'Set up Stocktake Log', 'YesNo', 'Information', 'No')
                return $answer -eq [Windows.MessageBoxResult]::Yes
            }
        } catch {
            Set-HeimdallStatus $_.Exception.Message Error
            $controls.Save.IsEnabled = (Test-HeimdallAdmin) -and $null -ne $state.Stocktake
            return
        } finally {
            $window.Cursor = $null
        }
        Clear-Preview
        $controls.ShelfCount.Clear()
        Refresh-Stock
        Set-HeimdallStatus "Stocktake saved to $tracker." Saved
        return
    }
    if ($controls.ReceiveTab.IsSelected) {
        $controls.Save.IsEnabled = $false
        $window.Cursor = [Windows.Input.Cursors]::Wait
        try {
            $tracker = $state.Tracker
            if ($null -eq $state.Receipt -or $state.PreviewPath -ne $paths[$tracker]) { throw 'Preview the purchase before saving.' }
            $firstPurchase = $null -ne $state.NewProduct
            Save-Receipt $state.PreviewPath $state.Date $state.Receipt $tracker -NewProduct $state.NewProduct
        } catch {
            Set-HeimdallStatus $_.Exception.Message Error
            $controls.Save.IsEnabled = $null -ne $state.Receipt
            return
        } finally {
            $window.Cursor = $null
        }
        Clear-Preview
        $controls.ReceiveNewProduct.IsChecked = $false
        $controls.NewProductName.Clear()
        $controls.NewProductUnit.Clear()
        $controls.NewProductReorder.Clear()
        $controls.ReceiveQuantity.Clear()
        $controls.UnitCost.Clear()
        $controls.Invoice.Clear()
        $controls.TotalPaid.Clear()
        $controls.PackSize.Clear()
        Refresh-Stock
        if ($firstPurchase) { Set-HeimdallStatus "New product and first purchase saved to $tracker." Saved }
        else { Set-HeimdallStatus "Purchase saved to $tracker." Saved }
        return
    }
    $approved = @()
    if ($state.Shortages.Count) {
        $lines = @($state.Shortages | ForEach-Object { "$($_.Item): $($_.OnHand) on hand, $($_.Requested) requested" })
        $prompt = ($lines -join "`n") + "`n`nSave the usage anyway?"
        $answer = [Windows.MessageBox]::Show($window, $prompt, 'Stock would go below zero', 'YesNo', 'Warning', 'No')
        if ($answer -ne [Windows.MessageBoxResult]::Yes) { return }
        $approved = @($state.Shortages.Item)
    }
    $controls.Save.IsEnabled = $false
    $window.Cursor = [Windows.Input.Cursors]::Wait
    try {
        $count = $state.Rows.Count
        $tracker = $state.Tracker
        if ($state.PreviewPath -ne $paths[$tracker]) { throw 'The workbook changed. Preview this entry again.' }
        $details = Get-UsageDetails $controls.Location.Text $controls.Reason.Text
        if ($details.Location -cne $state.Details.Location -or $details.Reason -cne $state.Details.Reason) {
            throw 'The usage details changed. Preview this entry again.'
        }
        Save-Usage $state.PreviewPath $state.Date $state.Rows $tracker $details.Location $details.Reason $approved
    } catch {
        Set-HeimdallStatus $_.Exception.Message Error
        $controls.Save.IsEnabled = $true
        return
    } finally {
        $window.Cursor = $null
    }
    Clear-Preview
    if ($controls.QuickTab.IsSelected) {
        $controls.QuickQuantity.Clear()
        $state.Basket = @()
        Update-Basket
    } else {
        $controls.Message.Clear()
    }
    $status = "Saved $count to $tracker."
    try { Save-LocalSetting $preferences "$tracker-usage.json" ($details | ConvertTo-Json -Compress) }
    catch { $status = "Saved $count to $tracker. The location and reason could not be remembered." }
    Refresh-Stock
    Set-HeimdallStatus $status Saved
})
$controls.ManageAccounts.Add_Click({ try { Open-HeimdallAccounts } catch { Set-HeimdallStatus $_.Exception.Message Error } })
$controls.OpenAudit.Add_Click({ try { Open-HeimdallAudit } catch { Set-HeimdallStatus $_.Exception.Message Error } })
$controls.SwitchAccount.Add_Click({
    Hide-HeimdallWelcome
    $refreshWork.Number++
    $refreshWork.Pending = $null
    Write-HeimdallLog 'accounts.jsonl' @{ Event='Sign out'; Details=@('Switched user.') }
    $script:HeimdallSession = $null
    $controls.WorkspaceScroll.Visibility = 'Hidden'
    try {
        $script:HeimdallSession = Open-HeimdallSignIn -SwitchingUser
        if ($null -eq $script:HeimdallSession) { $window.Close(); return }
        $state.Basket = @()
        Update-Basket
        foreach ($field in @('Message','QuickQuantity','ReceiveQuantity','UnitCost','Invoice','TotalPaid','PackSize','ShelfCount')) {
            $controls[$field].Clear()
        }
        foreach ($field in @('QuickPerson','Buyer','Supplier','Category','CountReason')) { $controls[$field].Text = '' }
        $controls.UsageDate.SelectedDate = (Get-LocalTime).Date
        Clear-Preview
        Update-HeimdallAccess
        $controls.WorkspaceScroll.Visibility = 'Visible'
        Show-HeimdallWelcome
        Start-HeimdallStockView
    } catch {
        [void][Windows.MessageBox]::Show($window,$_.Exception.Message,'Heimdall sign-in','OK','Error')
        $window.Close()
    }
})
try {
    $oldSignIn = Join-Path $preferences 'remembered-sign-in.dat'
    if ([IO.File]::Exists($oldSignIn)) { [IO.File]::Delete($oldSignIn) }
} catch { Write-HeimdallLog 'runtime.jsonl' @{ Event='Clear legacy sign-in'; Error=$_.Exception.Message } }
$script:HeimdallSession = Open-HeimdallSignIn
if ($null -eq $script:HeimdallSession) { return }
Update-HeimdallAccess
if (Test-HeimdallRequestOnly) { [void]$controls.NewRequest.Focus() }
else { [void]$controls.NavOverview.Focus() }
$script:KeepHeimdallExcel = $true
try { [void]$window.ShowDialog() } finally {
    if ($null -ne $script:HeimdallSession) { Write-HeimdallLog 'accounts.jsonl' @{ Event='Sign out'; Details=@('Closed Heimdall.') } }
    $script:HeimdallSession = $null
    Hide-HeimdallWelcome
    $refreshTimer.Stop()
    if ($null -ne $refreshWork.Current) {
        $work = $refreshWork.Current
        if (-not $work.Handle.IsCompleted) { try { [void]$work.Job.BeginStop($null,$null) } catch {} }
        else { $work.Job.Dispose(); $work.Runspace.Dispose() }
    }
    Stop-HeimdallExcel
}

} catch {
    if ($LibraryOnly) { throw }
    $detail = $_.Exception.Message
    try {
        if (Get-Command Write-HeimdallLog -ErrorAction SilentlyContinue) {
            Write-HeimdallLog 'startup.jsonl' @{ Error=$detail }
        } else {
            $folder = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'VonD Office Stock'
            [void][IO.Directory]::CreateDirectory($folder)
            [IO.File]::AppendAllText((Join-Path $folder 'startup.log'),"$detail" + [Environment]::NewLine)
        }
    } catch {}
    try {
        Add-Type -AssemblyName PresentationFramework
        [void][Windows.MessageBox]::Show($detail,'Heimdall could not start','OK','Error')
    } catch {
        try {
            Add-Type -AssemblyName System.Windows.Forms
            [void][Windows.Forms.MessageBox]::Show($detail,'Heimdall could not start','OK','Error')
        } catch {}
    }
    exit 1
} finally {
    if ($null -ne $instanceMutex) {
        $instanceMutex.ReleaseMutex()
        $instanceMutex.Dispose()
    }
}

