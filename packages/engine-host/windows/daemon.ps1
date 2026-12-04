param(
    [Parameter(Mandatory)][ValidateSet('powerpoint', 'wps')][string]$Engine,
    [Parameter(Mandatory)][ValidateRange(1, 65535)][int]$Port,
    [Parameter(Mandatory)][string]$StopFile
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$script:sessionId = (Get-Process -Id $PID).SessionId
$script:app = $null
$script:ownsApp = $false
$script:sessions = @{}
$script:pptxType = 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
$script:workRoot = Join-Path ([IO.Path]::GetTempPath()) "pptxbench-engine-host-$Engine"

function Fail([string]$Code, [string]$Message, $Details) {
    $errorValue = [InvalidOperationException]::new($Message)
    $errorValue.Data['Code'] = $Code
    if ($null -ne $Details) { $errorValue.Data['Details'] = $Details }
    throw $errorValue
}

. (Join-Path $PSScriptRoot 'preflight.ps1')
. (Join-Path $PSScriptRoot 'presentation.ps1')
. (Join-Path $PSScriptRoot 'wps-display.ps1')

function Send-Json($Response, [int]$Status, $Value) {
    $bytes = [Text.Encoding]::UTF8.GetBytes((ConvertTo-Json -InputObject $Value -Depth 10 -Compress))
    $Response.StatusCode = $Status
    $Response.ContentType = 'application/json'
    $Response.ContentLength64 = $bytes.Length
    $Response.OutputStream.Write($bytes, 0, $bytes.Length)
}

function Send-File($Response, [string]$ContentType, [string]$Path) {
    $file = [IO.File]::OpenRead($Path)
    try {
        $Response.ContentType = $ContentType
        $Response.ContentLength64 = $file.Length
        $file.CopyTo($Response.OutputStream)
    } finally { $file.Dispose() }
}

function Read-Json($Request) {
    if ($Request.ContentType -ne 'application/json') { Fail 'invalid-request' 'The request must contain JSON.' }
    $reader = [IO.StreamReader]::new($Request.InputStream, [Text.Encoding]::UTF8)
    try { return ConvertFrom-Json -InputObject $reader.ReadToEnd() -ErrorAction Stop }
    catch { Fail 'invalid-request' 'The request contains invalid JSON.' }
    finally { $reader.Dispose() }
}

function New-Workspace([string]$Id = [Guid]::NewGuid().ToString('N')) {
    $folder = Join-Path $script:workRoot $Id
    [void][IO.Directory]::CreateDirectory($folder)
    return $folder
}

function Remove-WorkFolder([string]$Folder) {
    $deadline = [Diagnostics.Stopwatch]::StartNew()
    while (Test-Path -LiteralPath $Folder) {
        try {
            Remove-Item -LiteralPath $Folder -Recurse -Force -ErrorAction Stop
            return
        } catch [IO.IOException] {
            # WPS briefly retains the saved copy after SaveCopyAs returns.
            $reason = $_.Exception.HResult -band 0xffff
            if ($reason -notin @(32, 33) -or $deadline.Elapsed.TotalSeconds -ge 5) { throw }
            Start-Sleep -Milliseconds 100
        }
    }
}

function Send-Archive($Response, [string]$Folder, [string]$Destination) {
    [IO.Compression.ZipFile]::CreateFromDirectory($Folder, $Destination, [IO.Compression.CompressionLevel]::NoCompression, $false)
    Send-File $Response 'application/zip' $Destination
}

function Invoke-Export($Request, $Response, [string]$Folder) {
    $width = 0
    $height = 0
    if (-not [int]::TryParse($Request.QueryString['width'], [ref]$width) -or $width -lt 1 -or
        -not [int]::TryParse($Request.QueryString['height'], [ref]$height) -or $height -lt 1) {
        Fail 'invalid-export' 'Specify positive integer PNG dimensions.'
    }
    $withWps = $Engine -eq 'wps'
    $presentation = Import-Presentation $Request (Join-Path $Folder 'input.pptx') $false (-not $withWps)
    try {
        $count = [int]$presentation.Slides.Count
        if ($count -lt 1) { Fail 'invalid-export' 'There are no slides to export.' }
        $requested = $Request.QueryString['pages']
        $pages = @(if ($requested) {
            $seen = @{}
            foreach ($item in $requested.Split(',')) {
                $page = 0
                if (-not [int]::TryParse($item, [ref]$page) -or $page -lt 1 -or $page -gt $count -or $seen.ContainsKey($page)) {
                    Fail 'invalid-export' 'Select distinct one-based pages in the presentation.' @{ page = $item; slideCount = $count }
                }
                $seen[$page] = $true
                $page
            }
        } else { 1..$count })
        if ($withWps) {
            $pdf = Join-Path $Folder 'slides.pdf'
            # Keep the PDF page numbers aligned to PowerPoint slide numbers, including hidden slides.
            for ($page = 1; $page -le $count; $page++) {
                $slide = $presentation.Slides.Item($page)
                if ($slide.SlideShowTransition.Hidden -ne 0) { $slide.SlideShowTransition.Hidden = 0 }
            }
            $presentation.SaveAs($pdf, 32)
            $Response.Headers['X-Pptx-Slide-Count'] = [string]$count
            Send-File $Response 'application/pdf' $pdf
        } else {
            $output = Join-Path $Folder 'slides'
            [void][IO.Directory]::CreateDirectory($output)
            foreach ($page in $pages) {
                $presentation.Slides.Item($page).Export((Join-Path $output "$page.png"), 'PNG', $width, $height)
            }
            Send-Archive $Response $output (Join-Path $Folder 'slides.zip')
        }
    } finally {
        try { Close-Presentation $presentation }
        finally { if (-not $script:sessions.Count) { Release-ComApplication } }
    }
}

function Invoke-Open($Request, $Response) {
    $id = [Guid]::NewGuid().ToString('N')
    $folder = New-Workspace $id
    $source = Join-Path $folder "deck-$id.pptx"
    $visible = $Request.QueryString['visible'] -ne 'false'
    $presentation = $null
    $registered = $false
    $session = @{ Visible = $visible; Folder = $folder; Source = $source }
    try {
        $presentation = Import-Presentation $Request $source $visible $false
        $session.Presentation = $presentation
        if ($Engine -eq 'wps' -and $visible) {
            $session.WpsDisplay = Join-Path $folder "display-$id.pptx"
            Copy-Item -LiteralPath $source -Destination $session.WpsDisplay
            Open-WpsDisplay $session
        }
        Send-Json $Response 200 @{ sessionId = $id; slideCount = [int]$presentation.Slides.Count }
        $script:sessions[$id] = $session
        $registered = $true
    } finally {
        if (-not $registered) {
            try {
                try { if ($session.WpsDisplay) { Close-WpsDisplay $session } }
                finally { Close-Presentation $presentation }
            }
            finally {
                Remove-WorkFolder $folder
                if (-not $script:sessions.Count) { Release-ComApplication }
            }
        }
    }
}

function Invoke-Operation($Request, $Response) {
    Assert-InteractiveDesktop
    $path = $Request.Url.AbsolutePath
    switch -CaseSensitive ($path) {
        '/preflight' {
            Send-Json $Response 200 (Get-Preflight (Read-Json $Request))
            return
        }
        '/open' {
            Invoke-Open $Request $Response
            return
        }
        '/saveAs' {
            $session = Get-DesktopSession (Read-Json $Request)
            # WPS can keep its SaveCopyAs handle until the presentation closes.
            $output = Join-Path $session.Folder ("saved-{0}.pptx" -f [Guid]::NewGuid().ToString('N'))
            $session.Presentation.SaveCopyAs($output, 24)
            Send-File $Response $script:pptxType $output
            return
        }
        '/close' {
            $parameters = Read-Json $Request
            $null = Get-DesktopSession $parameters
            Remove-DesktopSession $parameters.sessionId
            $Response.StatusCode = 204
            return
        }
        '/evalCom' {
            $parameters = Read-Json $Request
            if (-not @($parameters.expression | Where-Object { $_ }).Count) { Fail 'invalid-expression' 'Specify a COM expression.' }
            Send-Json $Response 200 (Invoke-ComExpression (Get-DesktopSession $parameters) $parameters.expression)
            return
        }
    }

    $folder = New-Workspace
    try {
        if ($path -ceq '/exportSlides') {
            Invoke-Export $Request $Response $folder
            return
        }
        $parameters = Read-Json $Request
        $session = Get-DesktopSession $parameters
        switch -CaseSensitive ($path) {
            '/captureWindow' {
                $output = Join-Path $folder 'editor.png'
                Save-EditorFrame $session $output
                Send-File $Response 'image/png' $output
            }
            '/runSlideshow' {
                if (-not @($parameters.steps | Where-Object { $_ }).Count) { Fail 'invalid-slideshow' 'Specify a slideshow step.' }
                $frames = Join-Path $folder 'frames'
                [void][IO.Directory]::CreateDirectory($frames)
                Save-SlideshowFrames $session $parameters.steps $frames
                Send-Archive $Response $frames (Join-Path $folder 'frames.zip')
            }
        }
    } finally { Remove-WorkFolder $folder }
}

function Invoke-Request($Context) {
    $request = $Context.Request
    $response = $Context.Response
    try {
        if ($request.RemoteEndPoint.Address.ToString() -ne '127.0.0.1' -or $request.Headers['Origin']) {
            Fail 'invalid-request' 'The engine daemon accepts local client requests only.'
        }
        if ($request.HttpMethod -ceq 'GET' -and $request.Url.AbsolutePath -ceq '/health') {
            Send-Json $response 200 @{ engine = $Engine; sessionId = $script:sessionId; architecture = if ([Environment]::Is64BitProcess) { 'x64' } else { 'x86' } }
            return
        }
        if ($request.HttpMethod -cne 'POST' -or $request.Headers['X-Pptx-Engine'] -cne $Engine) {
            Fail 'invalid-request' 'Specify this engine in the request header and use POST.'
        }
        if ($request.Url.AbsolutePath -cnotin @('/preflight', '/open', '/close', '/saveAs', '/captureWindow', '/runSlideshow', '/evalCom', '/exportSlides')) {
            Fail 'unknown-operation' 'The engine does not provide that operation.'
        }
        # Foreground windows and fullscreen shows share the same real desktop across the two processes.
        $locked = $false
        try {
            try { $locked = $script:desktopLock.WaitOne([TimeSpan]::FromMinutes(2)) }
            catch [Threading.AbandonedMutexException] { $locked = $true }
            if (-not $locked) { Fail 'desktop-busy' 'The desktop is busy with another engine operation.' }
            Invoke-Operation $request $response
        } finally {
            if ($locked) { $script:desktopLock.ReleaseMutex() }
        }
    } catch {
        $failure = $_.Exception
        while ($failure.InnerException -and -not $failure.Data.Contains('Code')) { $failure = $failure.InnerException }
        $code = $failure.Data['Code']
        $status = if ($code -eq 'session-not-found' -or $code -eq 'unknown-operation') { 404 }
                  elseif ($code) { 422 }
                  else { $code = 'engine-failure'; 500 }
        if ($code -eq 'engine-failure') {
            $diagnostics = "$($request.Url.AbsolutePath): $($failure.Message)`r`n$($_.ScriptStackTrace)"
            [IO.File]::WriteAllText($script:failureLog, $diagnostics)
        }
        $details = if ($failure.Data.Contains('Details')) { $failure.Data['Details'] } else { @{} }
        try { Send-Json $response $status @{ code = $code; message = $failure.Message; details = $details } }
        catch { } # A disconnected client can no longer receive an error response.
    } finally { $response.Close() }
}

$script:failureLog = Join-Path ([IO.Path]::GetTempPath()) "pptxbench-engine-host-$Engine.failure.log"
$startupLog = Join-Path ([IO.Path]::GetTempPath()) "pptxbench-engine-host-$Engine.log"
Remove-Item -LiteralPath $startupLog, $script:failureLog -Force -ErrorAction SilentlyContinue
trap {
    [IO.File]::WriteAllText($startupLog, ($_ | Out-String))
    exit 1
}

$expected64 = $Engine -eq 'powerpoint'
if ([Environment]::Is64BitProcess -ne $expected64 -or $script:sessionId -eq 0) {
    throw 'Use the engine-specific architecture in an interactive desktop session.'
}
Add-Type -AssemblyName System.Drawing, System.Windows.Forms, System.IO.Compression, System.IO.Compression.FileSystem
Add-Type -Path (Join-Path $PSScriptRoot 'Desktop.cs') -ReferencedAssemblies 'System.Drawing.dll'
[Desktop]::Initialize()
$script:desktopLock = [Threading.Mutex]::new($false, 'Local\PptxBenchEngineHostDesktop')
$listener = [Net.HttpListener]::new()
$listener.Prefixes.Add("http://127.0.0.1:$Port/")
try {
    $listener.Start()
    Remove-WorkFolder $script:workRoot
    [void][IO.Directory]::CreateDirectory($script:workRoot)
    $pending = $listener.GetContextAsync()
    while (-not (Test-Path -LiteralPath $StopFile)) {
        if (-not $pending.Wait(250)) { continue }
        Invoke-Request $pending.Result
        $pending = $listener.GetContextAsync()
    }
} finally {
    $listener.Close()
    $script:desktopLock.Dispose()
    foreach ($id in @($script:sessions.Keys)) {
        try { Remove-DesktopSession $id } catch { Write-Warning $_.Exception.Message }
    }
    Remove-WorkFolder $script:workRoot
}
