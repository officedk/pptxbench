function Get-ComApplication {
    if ($null -ne $script:app) { return ,$script:app }
    $info = Get-EngineInfo
    $running = @(Get-Process -Name $info.ProcessName -ErrorAction SilentlyContinue |
        Where-Object { $_.SessionId -eq $script:sessionId })
    $script:ownsApp = -not $running.Count
    $script:app = [Desktop]::CreatePresentationApplication($info.ClassId, [Environment]::Is64BitProcess)
    try { $script:app.AutomationSecurity = 3 } catch { }
    try { $script:app.DisplayAlerts = 1 } catch { }
    if ($null -eq $script:app.Presentations) {
        $script:app.Visible = -1
    }
    return ,$script:app
}

function Release-ComApplication {
    if ($null -eq $script:app) { return }
    try {
        if ($script:ownsApp -and $script:app.Presentations.Count -eq 0) { $script:app.Quit() }
    } finally {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($script:app)
        $script:app = $null
        $script:ownsApp = $false
    }
}

function Import-Presentation($Request, [string]$Path, [bool]$Visible, [bool]$ReadOnly) {
    if ($Request.ContentType -ne $script:pptxType) { Fail 'invalid-request' 'The request must contain PPTX bytes.' }
    $destination = [IO.File]::Create($Path)
    try { $Request.InputStream.CopyTo($destination) }
    finally { $destination.Dispose() }
    $application = Get-ComApplication
    # COM applications expect MsoTriState values for these three optional flags.
    $withWindow = if ($Visible) { -1 } else { 0 }
    $readOnlyFlag = if ($ReadOnly) { -1 } else { 0 }
    try {
        $presentation = $application.Presentations.Open($Path, $readOnlyFlag, 0, $withWindow)
        return ,$presentation
    } catch {
        if (-not $script:sessions.Count) { Release-ComApplication }
        throw
    }
}

function Close-Presentation($Presentation) {
    if ($null -eq $Presentation) { return }
    try {
        $Presentation.Saved = -1
        $Presentation.Close()
    } finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Presentation) }
}

function Remove-DesktopSession([string]$Id) {
    $session = $script:sessions[$Id]
    try {
        Close-Presentation $session.Presentation
    } finally {
        $script:sessions.Remove($Id)
        Remove-Item -LiteralPath $session.Folder -Recurse -Force
        if (-not $script:sessions.Count) { Release-ComApplication }
    }
}

function Get-DesktopSession($Parameters) {
    $id = [string]$Parameters.sessionId
    if (-not $script:sessions.ContainsKey($id)) {
        Fail 'session-not-found' 'The desktop session does not exist or has already closed.'
    }
    return $script:sessions[$id]
}

function Get-DocumentWindow($Session) {
    if (-not $Session.Visible) { Fail 'window-unavailable' 'The presentation was opened without a window.' }
    $handles = @(try { $Session.Presentation.Windows.Item(1).HWND } catch { })
    $info = Get-EngineInfo
    $names = @($info.ProcessName)
    if ($Engine -eq 'wps') { $names += 'wps' }
    $processIds = @(Get-Process -Name $names -ErrorAction SilentlyContinue |
        Where-Object { $_.SessionId -eq $script:sessionId } |
        Select-Object -ExpandProperty Id)
    $stem = [IO.Path]::GetFileNameWithoutExtension($Session.Source)
    # WPS can host the visible editor in a top-level WPS Shell window.
    $handles += @([Desktop]::Windows() | Where-Object {
        [Desktop]::ProcessId($_) -in $processIds -and [Desktop]::Title($_).Contains($stem)
    })
    foreach ($handle in $handles) {
        $window = [Desktop]::RootWindow([IntPtr][long]$handle)
        if ($window -ne [IntPtr]::Zero -and [Desktop]::Visible($window) -and [Desktop]::ProcessId($window) -in $processIds) {
            return $window
        }
    }
    Fail 'window-unavailable' 'The presentation did not expose a visible editor window.'
}

function Save-WindowFrame([IntPtr]$Window, [string]$Path) {
    if ($Window -eq [IntPtr]::Zero -or -not [Desktop]::Visible($Window)) {
        Fail 'window-unavailable' 'The presentation window is not visible.'
    }
    [void][Desktop]::Focus($Window)
    $raised = $false
    try {
        if (-not [Desktop]::IsTopmost($Window)) {
            $raised = [Desktop]::SetTopmost($Window, $true)
            if (-not $raised) { Fail 'window-unavailable' 'The presentation window could not be raised for capture.' }
        }
        Start-Sleep -Milliseconds 120
        $bounds = [Drawing.Rectangle]::Intersect([Desktop]::Bounds($Window), [Windows.Forms.SystemInformation]::VirtualScreen)
        if ($bounds.Width -lt 1 -or $bounds.Height -lt 1) { Fail 'window-unavailable' 'The presentation window is outside the desktop.' }
        $bitmap = [Drawing.Bitmap]::new($bounds.Width, $bounds.Height)
        try {
            $graphics = [Drawing.Graphics]::FromImage($bitmap)
            try { $graphics.CopyFromScreen($bounds.Location, [Drawing.Point]::Empty, $bounds.Size) }
            finally { $graphics.Dispose() }
            $bitmap.Save($Path, [Drawing.Imaging.ImageFormat]::Png)
        } finally { $bitmap.Dispose() }
    } finally {
        if ($raised) { [void][Desktop]::SetTopmost($Window, $false) }
    }
}

function Save-EditorFrame($Session, [string]$Path) {
    $window = Get-DocumentWindow $Session
    $hidden = @()
    try {
        if ($Engine -eq 'wps') {
            $owner = [Desktop]::ProcessId($window)
            foreach ($other in [Desktop]::Windows()) {
                if ($other -ne $window -and [Desktop]::ProcessId($other) -eq $owner -and
                    [Desktop]::Title($other) -match '^\s*(WPS( Office)?|WPS Home)\s*$') {
                    [Desktop]::HideWindow($other)
                    $hidden += $other
                }
            }
        }
        Save-WindowFrame $window $Path
    } finally {
        foreach ($other in $hidden) { [Desktop]::RestoreWindow($other) }
    }
}

function Find-SlideshowWindow([int[]]$ProcessIds, [string]$Source, [IntPtr]$Editor) {
    $expectedClass = if ($Engine -eq 'powerpoint') { 'screenClass' } else { 'Qt5QWindowIcon' }
    $stem = [IO.Path]::GetFileNameWithoutExtension($Source)
    $deadline = [Diagnostics.Stopwatch]::StartNew()
    do {
        foreach ($window in [Desktop]::Windows()) {
            if ($window -eq $Editor -or [Desktop]::ProcessId($window) -notin $ProcessIds -or
                [Desktop]::ClassName($window) -cne $expectedClass -or
                [Desktop]::Title($window).IndexOf($stem, [StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
            $bounds = [Desktop]::Bounds($window)
            $monitor = [Windows.Forms.Screen]::FromHandle($window).Bounds
            if ($bounds.Contains($monitor)) { return $window }
        }
        Start-Sleep -Milliseconds 80
    } while ($deadline.Elapsed.TotalSeconds -lt 8)
    Fail 'window-unavailable' 'The engine did not open a full-screen show for this presentation.'
}

function Save-SlideshowFrames($Session, $Steps, [string]$Folder) {
    $editor = Get-DocumentWindow $Session
    $settings = $Session.Presentation.SlideShowSettings
    $oldShowType = $settings.ShowType
    $oldAdvance = $settings.AdvanceMode
    $view = $null
    try {
        $settings.ShowType = 1
        $settings.AdvanceMode = 1
        $show = $settings.Run()
        $view = $show.View
        # SlideShowWindow does not expose an HWND on every COM implementation.
        $window = Find-SlideshowWindow @([Desktop]::ProcessId($editor)) $Session.Source $editor
        $frame = 0
        foreach ($step in $Steps) {
            switch -CaseSensitive ($step.action) {
                'capture' { }
                'next' { $view.Next() }
                'previous' { $view.Previous() }
                'goto' { $view.GotoSlide([int]$step.page, -1) }
                default { Fail 'invalid-slideshow' 'Unknown slideshow step.' }
            }
            $settle = if ($null -eq $step.settleMs) { 300 } else { [int]$step.settleMs }
            if ($settle -lt 0) { Fail 'invalid-slideshow' 'Slideshow settling time must be nonnegative.' }
            Start-Sleep -Milliseconds $settle
            $frame++
            Save-WindowFrame $window (Join-Path $Folder "$frame.png")
        }
    } finally {
        if ($null -ne $view) { try { $view.Exit() } catch { } }
        $settings.ShowType = $oldShowType
        $settings.AdvanceMode = $oldAdvance
    }
}

function Invoke-ComExpression($Session, $Expression) {
    $value = $Session.Presentation
    foreach ($step in $Expression) {
        $operation = @($step.PSObject.Properties.Name | Where-Object { $_ -cin @('get', 'set', 'call') })
        if ($operation.Count -ne 1 -or $null -eq $value -or -not [Runtime.InteropServices.Marshal]::IsComObject($value)) {
            Fail 'invalid-expression' 'Each COM step must select a member on an open presentation object.'
        }
        $member = [string]$step.($operation[0])
        if ($member -notmatch '^[A-Za-z][A-Za-z0-9]*$' -or
            $member -match '^(Application|Parent|VBProject|CommandBars|Run|Quit|Close|Presentations|Open|Save|Export|Print|Import|InsertFromFile|FollowHyperlink|AddOLEObject)') {
            Fail 'invalid-expression' 'The COM member is not available in this expression.'
        }
        # Resolve late-bound COM members without evaluating input as PowerShell source.
        switch ($operation[0]) {
            'get' { $value = $value.$member }
            'set' {
                Assert-Scalar $step.value
                $value.$member = $step.value
                $value = $step.value
            }
            'call' {
                $arguments = @($step.args | Where-Object { $null -ne $_ })
                foreach ($argument in $arguments) { Assert-Scalar $argument }
                $value = $value.$member.Invoke($arguments)
            }
        }
    }
    Assert-Scalar $value
    return @{ value = $value }
}

function Assert-Scalar($Value) {
    if ($null -ne $Value -and $Value -isnot [string] -and $Value -isnot [bool] -and
        $Value -isnot [ValueType]) { Fail 'invalid-expression' 'COM expression parameters and results must be scalar.' }
}
