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
    $machineFonts = @{}
    $machineKey = Get-Item -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts' -ErrorAction SilentlyContinue
    if ($null -ne $machineKey) {
        try {
            foreach ($valueName in $machineKey.GetValueNames()) {
                $path = [Environment]::ExpandEnvironmentVariables([string]$machineKey.GetValue($valueName))
                if (-not $path) { continue }
                $name = [IO.Path]::GetFileName($path)
                $installed = Join-Path $fontStore $name
                # A machine-wide registration only counts while the file is in the Windows font store.
                if (Test-Path -LiteralPath $installed -PathType Leaf) { $machineFonts[$name] = $installed }
            }
        } finally { $machineKey.Dispose() }
    }
    # User-level installs do not satisfy a requirement, but reporting them lets
    # the client name the wrong installation scope instead of a missing font.
    $userFonts = @{}
    $userKey = Get-Item -LiteralPath 'HKCU:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts' -ErrorAction SilentlyContinue
    if ($null -ne $userKey) {
        try {
            foreach ($valueName in $userKey.GetValueNames()) {
                $path = [Environment]::ExpandEnvironmentVariables([string]$userKey.GetValue($valueName))
                if (-not $path) { continue }
                if (-not [IO.Path]::IsPathRooted($path)) {
                    $path = Join-Path (Join-Path $env:LOCALAPPDATA 'Microsoft\Windows\Fonts') $path
                }
                $name = [IO.Path]::GetFileName($path)
                if (Test-Path -LiteralPath $path -PathType Leaf) { $userFonts[$name] = $path }
            }
        } finally { $userKey.Dispose() }
    }
    $verified = @(foreach ($font in $Requirements.fonts) {
        $name = [string]$font.fileName
        $expected = [string]$font.sha256
        if ($name -notmatch '^[^\\/:*?"<>|]+\.(ttf|otf|ttc)$' -or $expected -notmatch '^[0-9a-f]{64}$') {
            Fail 'invalid-font' 'Specify a font file name and its SHA-256 hash.'
        }
        if ($machineFonts.ContainsKey($name)) {
            $hash = (Get-FileHash -LiteralPath ([string]$machineFonts[$name]) -Algorithm SHA256).Hash.ToLowerInvariant()
            if ($hash -ine $expected) {
                Fail 'font-mismatch' 'An installed font file hash differs from the required hash.' @{
                    fileName = $name; expectedSha256 = $expected; actualSha256 = $hash; scope = 'machine'
                }
            }
            @{ fileName = $name; sha256 = $hash; scope = 'machine' }
        } elseif ($userFonts.ContainsKey($name)) {
            # Report user-level installs so the client can reject them with the scope.
            $hash = (Get-FileHash -LiteralPath ([string]$userFonts[$name]) -Algorithm SHA256).Hash.ToLowerInvariant()
            @{ fileName = $name; sha256 = $hash; scope = 'user' }
        } else {
            Fail 'font-missing' 'A required font is not installed.' @{ fileName = $name }
        }
    })
    return @{
        engine = $Engine; osVersion = $osVersion; version = $info.Version; sessionId = $script:sessionId
        signature = [string]$certificate.Status; signer = $signer; fonts = $verified
    }
}
