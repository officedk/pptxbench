function Assert-InteractiveDesktop {
    if ($script:sessionId -eq 0 -or -not [Environment]::UserInteractive -or [Desktop]::InputDesktop() -ine 'Default') {
        Fail 'session-unavailable' 'The engine requires a logged-in, unlocked interactive desktop.' @{ sessionId = $script:sessionId }
    }
}

function Get-EngineInfo {
    # Both products register PowerPoint.Application. The process bitness selects the right registry view.
    $classKey = [Microsoft.Win32.Registry]::ClassesRoot.OpenSubKey('PowerPoint.Application\CLSID')
    if ($null -eq $classKey) { Fail 'com-registration' 'The presentation COM class is not registered.' }
    try { $classId = [string]$classKey.GetValue('') } finally { $classKey.Dispose() }
    $serverKey = [Microsoft.Win32.Registry]::ClassesRoot.OpenSubKey("CLSID\$classId\LocalServer32")
    if ($null -eq $serverKey) { Fail 'com-registration' 'The presentation COM server executable is not registered.' }
    try { $command = [string]$serverKey.GetValue('') } finally { $serverKey.Dispose() }
    $match = [regex]::Match($command, '^\s*"?(.+?\.exe)"?(?:\s|$)', 'IgnoreCase')
    if (-not $match.Success) { Fail 'com-registration' 'The presentation COM server executable is not registered.' }
    $file = Get-Item -LiteralPath ([Environment]::ExpandEnvironmentVariables($match.Groups[1].Value))
    $expectedName = if ($Engine -eq 'powerpoint') { 'POWERPNT.EXE' } else { 'wpp.exe' }
    if ($file.Name -ine $expectedName) { Fail 'engine-mismatch' 'The COM registration selects a different engine.' }
    $version = $file.VersionInfo
    return @{
        ClassId = [Guid]$classId
        Path = $file.FullName
        ProcessName = [IO.Path]::GetFileNameWithoutExtension($file.Name)
        Version = '{0}.{1}.{2}.{3}' -f $version.FileMajorPart, $version.FileMinorPart, $version.FileBuildPart, $version.FilePrivatePart
    }
}

function Get-Preflight($Requirements) {
    Assert-InteractiveDesktop
    $info = Get-EngineInfo
    $nt = Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
    $osVersion = '{0}.{1}.{2}' -f $nt.CurrentMajorVersionNumber, $nt.CurrentMinorVersionNumber, $nt.CurrentBuildNumber
    if ($osVersion -cne $Requirements.osVersion -or $info.Version -cne $Requirements.version) {
        Fail 'version-mismatch' 'The operating system or engine version differs from the required version.' @{
            actualOsVersion = $osVersion; actualVersion = $info.Version
            expectedOsVersion = $Requirements.osVersion; expectedVersion = $Requirements.version
        }
    }
    $certificate = Get-AuthenticodeSignature -LiteralPath $info.Path
    $signer = if ($null -ne $certificate.SignerCertificate) {
        $certificate.SignerCertificate.GetNameInfo([Security.Cryptography.X509Certificates.X509NameType]::SimpleName, $false)
    }
    $publisher = if ($Engine -eq 'powerpoint') { '^Microsoft Corporation$' } else { 'Kingsoft' }
    if ($certificate.Status -ne 'Valid' -or $signer -notmatch $publisher) {
        Fail 'signature-mismatch' 'The engine executable does not have a valid signature from the expected publisher.' @{
            signature = [string]$certificate.Status; signer = $signer
        }
    }

    $fontStore = Join-Path $env:WINDIR 'Fonts'
    $machineFonts = Get-RegisteredFonts 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts' $fontStore
    # User-level installs do not satisfy a requirement, but reporting them lets
    # the client name the wrong installation scope instead of a missing font.
    $userStore = Join-Path $env:LOCALAPPDATA 'Microsoft\Windows\Fonts'
    $userFonts = Get-RegisteredFonts 'HKCU:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts' $userStore
    $verified = @(Get-VerifiedFonts $Requirements $machineFonts $userFonts)
    return @{
        engine = $Engine; osVersion = $osVersion; version = $info.Version; sessionId = $script:sessionId
        signature = [string]$certificate.Status; signer = $signer; fonts = $verified
    }
}

function Test-FontPathAbsolute([string]$Path) {
    # Font registry values are Windows paths. Drive-absolute and UNC paths are
    # absolute; root-relative values such as "\Fonts\a.ttf" and drive-relative
    # values such as "C:Fonts\a.ttf" are not. Windows PowerShell 5.1 runs on
    # .NET Framework, which has no Path.IsPathFullyQualified. Accept POSIX
    # absolute paths only when this resolver runs on a POSIX host for tests.
    if ($Path -match '^[A-Za-z]:[\\/]') { return $true }
    if ($Path -match '^\\\\[^\\/]+[\\/][^\\/]+') { return $true }
    if ([IO.Path]::DirectorySeparatorChar -eq '/' -and $Path -match '^/') { return $true }
    return $false
}

function Resolve-FontPath([string]$RegisteredPath, [string]$FontStore) {
    if (-not $RegisteredPath) { return $null }
    $path = [Environment]::ExpandEnvironmentVariables($RegisteredPath).Trim()
    # Some installers store the value wrapped in double quotes, optionally
    # with surrounding whitespace.
    if ($path.Length -ge 2 -and $path.StartsWith('"') -and $path.EndsWith('"')) {
        $path = $path.Substring(1, $path.Length - 2).Trim()
    }
    if (-not $path) { return $null }
    if (Test-FontPathAbsolute $path) { return $path }
    # A rooted but not fully qualified value has no volume, so joining it
    # would silently resolve against the daemon's current drive.
    if ([IO.Path]::IsPathRooted($path) -or $path -match '^[\\/]' -or $path -match '^[A-Za-z]:') {
        return $null
    }
    # Only a bare file name may resolve inside the font store. Relative paths
    # with directory separators or parent traversal could escape it.
    if ($path -match '[\\/]' -or $path.Contains('..')) { return $null }
    return [IO.Path]::Combine($FontStore, $path)
}

function Get-FontCandidates($Entries, [string]$FontStore) {
    $fonts = @{}
    foreach ($entry in $Entries) {
        $path = Resolve-FontPath ([string]$entry.Path) $FontStore
        if (-not $path) { continue }
        $name = [IO.Path]::GetFileName($path)
        if (-not $name) { continue }
        if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { continue }
        if ($fonts.ContainsKey($name)) {
            $fonts[$name] = @($fonts[$name]) + $path
        } else {
            $fonts[$name] = @($path)
        }
    }
    return $fonts
}

function Get-RegisteredFonts([string]$KeyPath, [string]$FontStore) {
    $entries = @()
    $key = Get-Item -LiteralPath $KeyPath -ErrorAction SilentlyContinue
    if ($null -eq $key) { return @{} }
    try {
        foreach ($valueName in @($key.GetValueNames())) {
            $entries += @{ Path = [string]$key.GetValue($valueName) }
        }
    } finally { $key.Dispose() }
    return Get-FontCandidates $entries $FontStore
}

function Get-VerifiedFonts($Requirements, $MachineFonts, $UserFonts) {
    $verified = @()
    foreach ($font in $Requirements.fonts) {
        $name = [string]$font.fileName
        $expected = [string]$font.sha256
        if ($name -notmatch '^[^\\/:*?"<>|]+\.(ttf|otf|ttc)$' -or $expected -notmatch '^[0-9a-f]{64}$') {
            Fail 'invalid-font' 'Specify a font file name and its SHA-256 hash.'
        }
        $machinePaths = @()
        if ($MachineFonts.ContainsKey($name)) { $machinePaths = @($MachineFonts[$name]) }
        $machineHash = $null
        $matched = $false
        foreach ($path in $machinePaths) {
            $hash = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant()
            if ($null -eq $machineHash) { $machineHash = $hash }
            if ($hash -ieq $expected) { $machineHash = $hash; $matched = $true; break }
        }
        if ($matched) {
            $verified += @{ fileName = $name; sha256 = $machineHash; scope = 'machine' }
            continue
        }
        if ($machinePaths.Count -gt 0) {
            Fail 'font-mismatch' 'An installed font file hash differs from the required hash.' @{
                fileName = $name; expectedSha256 = $expected; actualSha256 = $machineHash; scope = 'machine'
            }
        }
        # Report user-level installs so the client can reject them with the scope.
        # Report the matching candidate when present; otherwise fall back to the
        # first one.
        $userPaths = @()
        if ($UserFonts.ContainsKey($name)) { $userPaths = @($UserFonts[$name]) }
        if ($userPaths.Count -gt 0) {
            $userHash = $null
            foreach ($path in $userPaths) {
                $hash = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant()
                if ($null -eq $userHash) { $userHash = $hash }
                if ($hash -ieq $expected) { $userHash = $hash; break }
            }
            $verified += @{ fileName = $name; sha256 = $userHash; scope = 'user' }
            continue
        }
        Fail 'font-missing' 'A required font is not installed.' @{ fileName = $name }
    }
    return $verified
}
