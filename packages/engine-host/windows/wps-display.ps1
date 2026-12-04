function Get-WpsProcessIds {
    return @(Get-Process -Name 'wps', 'wpp' -ErrorAction SilentlyContinue |
        Where-Object { $_.SessionId -eq $script:sessionId } | Select-Object -ExpandProperty Id)
}

function Test-WpsDisplay($Session) {
    return $Session.WpsWindow -and [Desktop]::Visible($Session.WpsWindow) -and
        [Desktop]::Title($Session.WpsWindow).Contains([IO.Path]::GetFileNameWithoutExtension($Session.WpsDisplay))
}

function Open-WpsDisplay($Session) {
    # The WPS Shell is separate from WPP COM. Its file copy prevents competing locks on the COM document.
    $info = Get-EngineInfo
    $shell = Join-Path (Split-Path -Parent $info.Path) 'wps.exe'
    $before = @(Get-WpsProcessIds)
    Start-Process -FilePath $shell -ArgumentList '/prometheus', '/wpp', ('"' + $Session.WpsDisplay + '"')
    $stem = [IO.Path]::GetFileNameWithoutExtension($Session.WpsDisplay)
    $clock = [Diagnostics.Stopwatch]::StartNew()
    do {
        $processIds = @(Get-WpsProcessIds)
        foreach ($window in [Desktop]::Windows()) {
            $owner = [Desktop]::ProcessId($window)
            if ($owner -in $processIds -and [Desktop]::ClassName($window) -in @('PP12FrameClass', 'XLMAIN', 'Qt5QWindowIcon') -and
                [Desktop]::Title($window).Contains($stem)) {
                $Session.WpsWindow = $window
                $Session.WpsOwner = $owner
                $Session.WpsOwnsOwner = $owner -notin $before
                $Session.WpsDirty = $false
                return
            }
        }
        Start-Sleep -Milliseconds 150
    } while ($clock.Elapsed.TotalSeconds -lt 20)
    Fail 'window-unavailable' 'WPS did not open the visible presentation copy.'
}

function Close-WpsDisplay($Session) {
    if (Test-WpsDisplay $Session) {
        $window = $Session.WpsWindow
        if (-not [Desktop]::Focus($window)) { Fail 'window-unavailable' 'The WPS presentation window could not become foreground.' }
        # Close the current presentation, allowing any unrelated tabs in a reused shell to remain open.
        Start-Sleep -Milliseconds 150
        [Desktop]::SendKey(0x57, $true)
        $clock = [Diagnostics.Stopwatch]::StartNew()
        do { Start-Sleep -Milliseconds 100 }
        while ((Test-WpsDisplay $Session) -and $clock.Elapsed.TotalSeconds -lt 8)
        if (Test-WpsDisplay $Session) { Fail 'window-unavailable' 'WPS did not close the visible presentation copy.' }
    }
    if ($Session.WpsOwnsOwner) {
        $windows = @([Desktop]::Windows() | Where-Object { [Desktop]::ProcessId($_) -eq $Session.WpsOwner })
        if (-not ($windows | Where-Object {
            [Desktop]::ClassName($_) -in @('PP12FrameClass', 'XLMAIN', 'Qt5QWindowIcon') -and [Desktop]::Title($_) -ne 'WPS Office'
        })) {
            foreach ($window in $windows) {
                if ([Desktop]::Title($window) -eq 'WPS Office') { [Desktop]::CloseWindow($window) }
            }
        }
    }
    $Session.WpsWindow = [IntPtr]::Zero
}

function Save-WpsSlideshowFrames($Session, [IntPtr]$Editor, $Steps, [string]$Folder) {
    if (-not [Desktop]::Focus($Editor)) { Fail 'window-unavailable' 'The WPS presentation window could not become foreground.' }
    # WPS's shell or ribbon can retain focus while the document window is already foreground.
    $bounds = [Drawing.Rectangle]::Intersect([Desktop]::Bounds($Editor), [Windows.Forms.SystemInformation]::VirtualScreen)
    [Desktop]::FocusEditorCanvas($Editor, $bounds)
    Start-Sleep -Milliseconds 300
    [Desktop]::SendKey(0x74, $false)
    $window = [IntPtr]::Zero
    try {
        $window = Find-SlideshowWindow $Session.WpsDisplay $Editor
        $frame = 0
        foreach ($step in $Steps) {
            if (-not [Desktop]::Focus($window)) { Fail 'window-unavailable' 'The WPS slideshow could not become foreground.' }
            switch -CaseSensitive ($step.action) {
                'capture' { }
                'next' { [Desktop]::SendKey(0x27, $false) }
                'previous' { [Desktop]::SendKey(0x25, $false) }
                'goto' {
                    $page = [string](Get-SlideshowPage $Session $step)
                    foreach ($digit in $page.ToCharArray()) { [Desktop]::SendKey([byte]$digit, $false) }
                    [Desktop]::SendKey(0x0D, $false)
                }
                default { Fail 'invalid-slideshow' 'Unknown slideshow step.' }
            }
            Wait-SlideshowStep $step
            $frame++
            Save-WindowFrame $window (Join-Path $Folder "$frame.png")
        }
    } finally {
        if ($window -ne [IntPtr]::Zero -and [Desktop]::Visible($window)) {
            if ([Desktop]::Focus($window)) { [Desktop]::SendKey(0x1B, $false) }
            else { [Desktop]::CloseWindow($window) }
        }
    }
}
