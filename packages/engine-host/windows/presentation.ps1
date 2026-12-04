function Get-ComApplication {
    if ($null -ne $script:app) { return ,$script:app }
    $info = Get-EngineInfo
    $running = @(Get-Process -Name $info.ProcessName -ErrorAction SilentlyContinue |
        Where-Object { $_.SessionId -eq $script:sessionId })
    if ($Engine -eq 'wps') {
        # WPS may share wpp.exe with PDF viewer and desktop workers. Only consider existing COM servers.
        $running = @($running | Where-Object {
            (Get-CimInstance Win32_Process -Filter "ProcessId=$($_.Id)").CommandLine -match '/Automation|-Embedding'
        })
    }
    $script:ownsApp = -not $running.Count
    $script:app = [Desktop]::CreatePresentationApplication($info.ClassId, [Environment]::Is64BitProcess)
    $script:appSettings = @{}
    foreach ($setting in @{ AutomationSecurity = 3; DisplayAlerts = 1 }.GetEnumerator()) {
        try {
            $script:appSettings[$setting.Key] = $script:app.($setting.Key)
            $script:app.($setting.Key) = $setting.Value
        } catch { }
    }
    if ($null -eq $script:app.Presentations) {
        $script:app.Visible = -1
    }
    return ,$script:app
}

function Release-ComApplication {
    if ($null -eq $script:app) { return }
    try {
        if ($script:ownsApp -and $script:app.Presentations.Count -eq 0) {
            $script:app.Quit()
        } else {
            foreach ($setting in $script:appSettings.GetEnumerator()) {
                try { $script:app.($setting.Key) = $setting.Value } catch { }
            }
        }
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
    $withWindow = if ($Visible -and $Engine -eq 'powerpoint') { -1 } else { 0 }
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
    if ($session.WpsDisplay) { Close-WpsDisplay $session }
    try { Close-Presentation $session.Presentation }
    finally {
        $script:sessions.Remove($Id)
        try { if (-not $script:sessions.Count) { Release-ComApplication } }
        finally { Remove-WorkFolder $session.Folder }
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
    if ($Engine -eq 'wps') {
        if ($Session.WpsDirty -or -not (Test-WpsDisplay $Session)) {
            Close-WpsDisplay $Session
            if (Test-Path -LiteralPath $Session.WpsDisplay) { Remove-Item -LiteralPath $Session.WpsDisplay -Force }
            $Session.Presentation.SaveCopyAs($Session.WpsDisplay, 24)
            Open-WpsDisplay $Session
        }
        return $Session.WpsWindow
    }
    $handles = @(try { $Session.Presentation.Windows.Item(1).HWND } catch { })
    $info = Get-EngineInfo
    $processIds = @(Get-Process -Name $info.ProcessName -ErrorAction SilentlyContinue |
        Where-Object { $_.SessionId -eq $script:sessionId } |
        Select-Object -ExpandProperty Id)
    $stem = [IO.Path]::GetFileNameWithoutExtension($Session.Source)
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

function Find-SlideshowWindow([string]$Source, [IntPtr]$Editor) {
    $expectedClass = if ($Engine -eq 'powerpoint') { 'screenClass' } else { 'Qt5QWindowIcon' }
    $stem = [IO.Path]::GetFileNameWithoutExtension($Source)
    $deadline = [Diagnostics.Stopwatch]::StartNew()
    do {
        $processIds = if ($Engine -eq 'powerpoint') { [Desktop]::ProcessId($Editor) } else { @(Get-WpsProcessIds) }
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
    if ($Engine -eq 'wps') {
        Save-WpsSlideshowFrames $Session $editor $Steps $Folder
        return
    }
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
        $window = Find-SlideshowWindow $Session.Source $editor
        $frame = 0
        foreach ($step in $Steps) {
            switch -CaseSensitive ($step.action) {
                'capture' { }
                'next' { $view.Next() }
                'previous' { $view.Previous() }
                'goto' { $view.GotoSlide((Get-SlideshowPage $Session $step), -1) }
                default { Fail 'invalid-slideshow' 'Unknown slideshow step.' }
            }
            Wait-SlideshowStep $step
            $frame++
            Save-WindowFrame $window (Join-Path $Folder "$frame.png")
        }
    } finally {
        if ($null -ne $view) { try { $view.Exit() } catch { } }
        $settings.ShowType = $oldShowType
        $settings.AdvanceMode = $oldAdvance
    }
}

function Wait-SlideshowStep($Step) {
    $settle = if ($null -eq $Step.settleMs) { 300 } else { [int]$Step.settleMs }
    if ($settle -lt 0) { Fail 'invalid-slideshow' 'Slideshow settling time must be nonnegative.' }
    Start-Sleep -Milliseconds $settle
}

function Get-SlideshowPage($Session, $Step) {
    $page = [int]$Step.page
    if ($page -lt 1 -or $page -gt [int]$Session.Presentation.Slides.Count) {
        Fail 'invalid-slideshow' 'The slideshow step names a page outside the presentation.'
    }
    return $page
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
                $Session.WpsDirty = $true
                Assert-Scalar $step.value
                $value.$member = $step.value
                $value = $step.value
            }
            'call' {
                $Session.WpsDirty = $true
                $arguments = [object[]]$step.args
                if ($null -eq $arguments) { $arguments = @() }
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
