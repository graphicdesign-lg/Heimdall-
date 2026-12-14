$script:HeimdallSession = $null
$script:HeimdallUsernamePattern = '[\p{L}\p{Nd}][\p{L}\p{M}\p{Nd} ._''@+-]{0,39}'

function Get-HeimdallAccounts([string]$Path) {
    if (-not [IO.File]::Exists($Path)) { return }
    try {
        $store = [IO.File]::ReadAllText($Path) | ConvertFrom-Json
        if ($store.Version -ne 1 -or @($store.Accounts).Count -lt 1) { throw 'Invalid accounts file.' }
        $names = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        $activeAdmins = 0
        foreach ($account in $store.Accounts) {
            if ($account.Name -notmatch "\A$script:HeimdallUsernamePattern\z" -or -not $names.Add($account.Name) -or
                $account.Role -cnotin @('Admin','Staff','User') -or $account.Enabled -isnot [bool] -or
                [Convert]::FromBase64String($account.Salt).Length -ne 16 -or
                [Convert]::FromBase64String($account.Hash).Length -ne 32) {
                throw 'Invalid account record.'
            }
            if ($account.Enabled -and $account.Role -eq 'Admin') { $activeAdmins++ }
        }
        if (-not $activeAdmins) { throw 'No active administrator.' }
        $store.Accounts
    } catch {
        throw "Heimdall could not read its accounts file at '$Path'. Restore a valid copy before signing in."
    }
}

function Get-HeimdallPasswordBytes([Security.SecureString]$Password) {
    $address = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($Password)
    $characters = [char[]]::new($Password.Length)
    try {
        if ($characters.Length) {
            [Runtime.InteropServices.Marshal]::Copy($address, $characters, 0, $characters.Length)
        }
        return ,([Text.Encoding]::UTF8.GetBytes($characters))
    } finally {
        [Array]::Clear($characters,0,$characters.Length)
        [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($address)
    }
}

function Test-HeimdallSecret([byte[]]$Left, [byte[]]$Right) {
    if ($Left.Length -ne $Right.Length) { return $false }
    $difference = 0
    for ($i=0; $i -lt $Left.Length; $i++) {
        $difference = $difference -bor ($Left[$i] -bxor $Right[$i])
    }
    return $difference -eq 0
}

function Test-HeimdallPasswordConfirmation([Security.SecureString]$Password, [Security.SecureString]$Confirmation) {
    $left = Get-HeimdallPasswordBytes $Password
    $right = Get-HeimdallPasswordBytes $Confirmation
    try { return (Test-HeimdallSecret $left $right) }
    finally {
        [Array]::Clear($left,0,$left.Length)
        [Array]::Clear($right,0,$right.Length)
    }
}

function Get-HeimdallPasswordHash([Security.SecureString]$Password, [byte[]]$Salt) {
    $bytes = Get-HeimdallPasswordBytes $Password
    try {
        $hash = [Security.Cryptography.Rfc2898DeriveBytes]::new($bytes,$Salt,600000,[Security.Cryptography.HashAlgorithmName]::SHA256)
        try { return ,($hash.GetBytes(32)) } finally { $hash.Dispose() }
    } finally {
        [Array]::Clear($bytes,0,$bytes.Length)
    }
}

function New-HeimdallCredential([string]$Name, [string]$Role, [Security.SecureString]$Password) {
    $Name = $Name.Trim()
    if (-not $Name) { throw 'Enter a username, for example James or James Smith.' }
    if ($Name -notmatch "\A$script:HeimdallUsernamePattern\z") {
        throw 'Start your username with a letter or number. Use up to 40 characters. Spaces, dots, apostrophes, underscores, hyphens, + and @ are allowed.'
    }
    if ($Password.Length -lt 6 -or $Password.Length -gt 128) { throw 'Use a password of 6 to 128 characters.' }
    $salt = [byte[]]::new(16)
    $random = [Security.Cryptography.RandomNumberGenerator]::Create()
    try { $random.GetBytes($salt) } finally { $random.Dispose() }
    $hash = Get-HeimdallPasswordHash $Password $salt
    try {
        [pscustomobject]@{
            Name=$Name; Role=$Role; Enabled=$true
            Salt=[Convert]::ToBase64String($salt); Hash=[Convert]::ToBase64String($hash)
        }
    } finally { [Array]::Clear($hash,0,$hash.Length) }
}

function Confirm-HeimdallSignIn([string]$Path, [string]$Name, [Security.SecureString]$Password) {
    if ($Password.Length -eq 0 -or $Password.Length -gt 128) { throw 'Username or password is incorrect.' }
    $account = Get-HeimdallAccounts $Path | Where-Object Name -IEQ $Name.Trim() | Select-Object -First 1
    $salt = if ($null -ne $account) { [Convert]::FromBase64String($account.Salt) } else { [byte[]]::new(16) }
    $expected = if ($null -ne $account) { [Convert]::FromBase64String($account.Hash) } else { [byte[]]::new(32) }
    $actual = Get-HeimdallPasswordHash $Password ([byte[]]$salt)
    try {
        if (-not (Test-HeimdallSecret $actual $expected) -or $null -eq $account -or -not $account.Enabled) {
            throw 'Username or password is incorrect.'
        }
        [pscustomobject]@{ Name=$account.Name; Role=$account.Role }
    } finally { [Array]::Clear($actual,0,$actual.Length) }
}

function Require-HeimdallUser([switch]$Admin) {
    if ($null -eq $script:HeimdallSession) { throw 'Sign in to Heimdall first.' }
    if ($Admin -and -not (Test-HeimdallAdmin)) { throw 'This action requires an admin account.' }
}

function Test-HeimdallRequestOnly {
    if ($null -eq $script:HeimdallSession) { return $false }
    $workspace = $script:HeimdallSession.PSObject.Properties['RequestOnly']
    return $script:HeimdallSession.Role -eq 'User' -or ($null -ne $workspace -and $workspace.Value)
}

function Require-HeimdallStockOperator {
    Require-HeimdallUser
    if (Test-HeimdallRequestOnly) { throw 'Sign in to Stock management to use this action.' }
}

function Test-HeimdallAdmin {
    return $null -ne $script:HeimdallSession -and $script:HeimdallSession.Role -eq 'Admin' -and -not (Test-HeimdallRequestOnly)
}

function Save-HeimdallAccounts([string]$Path, [object[]]$Accounts) {
    Save-LocalSetting (Split-Path -Parent $Path) (Split-Path -Leaf $Path) (@{ Version=1; Accounts=$Accounts } | ConvertTo-Json -Depth 4)
}

function Add-HeimdallAccount([string]$Path, [string]$Name, [ValidateSet('User','Staff','Admin')][string]$Role,
    [Security.SecureString]$Password, [switch]$FirstAdmin, [switch]$SelfRegister) {
    if ($SelfRegister) {
        if ($FirstAdmin -or $Role -cne 'User' -or -not [IO.File]::Exists($Path)) {
            throw 'Self-registration is for User accounts after admin setup.'
        }
    } elseif ($FirstAdmin) {
        if ($Role -ne 'Admin' -or [IO.File]::Exists($Path)) { throw 'First-time admin setup has already been completed.' }
    } else { Require-HeimdallUser -Admin }
    $accounts = @(Get-HeimdallAccounts $Path)
    if (@($accounts | Where-Object Name -IEQ $Name.Trim()).Count) { throw 'That username is already in use.' }
    $new = New-HeimdallCredential $Name $Role $Password
    if ($FirstAdmin) {
        $folder = Split-Path -Parent $Path
        [void][IO.Directory]::CreateDirectory($folder)
        $temporary = Join-Path $folder ([guid]::NewGuid().ToString('N') + '.tmp')
        try {
            [IO.File]::WriteAllText($temporary,(@{ Version=1; Accounts=@($new) } | ConvertTo-Json -Depth 4))
            [IO.File]::Move($temporary,$Path)
        } finally { if ([IO.File]::Exists($temporary)) { [IO.File]::Delete($temporary) } }
    } else {
        Save-HeimdallAccounts $Path @($accounts + $new)
    }
    [pscustomobject]@{ Name=$new.Name; Role=$new.Role }
}

function Set-HeimdallAccountRole([string]$Path, [string]$Name, [ValidateSet('User','Staff','Admin')][string]$Role) {
    Require-HeimdallUser -Admin
    if ($Name -ieq $script:HeimdallSession.Name) { throw 'You cannot change the role of your signed-in account.' }
    $accounts = @(Get-HeimdallAccounts $Path)
    $account = $accounts | Where-Object Name -IEQ $Name | Select-Object -First 1
    if ($null -eq $account) { throw 'Choose an existing account.' }
    $account.Role = $Role
    Save-HeimdallAccounts $Path $accounts
}

function Reset-HeimdallAccountPassword([string]$Path, [string]$Name, [Security.SecureString]$Password) {
    Require-HeimdallUser -Admin
    $accounts = @(Get-HeimdallAccounts $Path)
    $account = $accounts | Where-Object Name -IEQ $Name | Select-Object -First 1
    if ($null -eq $account) { throw 'Choose an existing account.' }
    $updated = New-HeimdallCredential $account.Name $account.Role $Password
    $account.Salt = $updated.Salt
    $account.Hash = $updated.Hash
    Save-HeimdallAccounts $Path $accounts
}

function Set-HeimdallAccountEnabled([string]$Path, [string]$Name, [bool]$Enabled) {
    Require-HeimdallUser -Admin
    if (-not $Enabled -and $Name -ieq $script:HeimdallSession.Name) { throw 'You cannot disable your signed-in account.' }
    $accounts = @(Get-HeimdallAccounts $Path)
    $account = $accounts | Where-Object Name -IEQ $Name | Select-Object -First 1
    if ($null -eq $account) { throw 'Choose an existing account.' }
    $account.Enabled = $Enabled
    Save-HeimdallAccounts $Path $accounts
}
