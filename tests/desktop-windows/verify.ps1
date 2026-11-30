# Run in an interactive Windows PowerShell session. -CheckOnly does not require Office.
[CmdletBinding()]
param([switch]$CheckOnly)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing, System.Windows.Forms
if (-not ('PPTimelineVerification.DesktopProbe' -as [type])) {
    Add-Type -Path (Join-Path $PSScriptRoot 'DesktopProbe.cs') -ReferencedAssemblies 'System.Drawing.dll','System.Windows.Forms.dll'
}
$probe = [PPTimelineVerification.DesktopProbe]
if ($CheckOnly) {
    $probe::TestPixelDriver()
    Write-Output 'PASS: Windows pointer, button and window-pixel driver. Office was not invoked.'
    return
}

$dir = Join-Path $env:TEMP ('PPTimeline-verification-' + [Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($dir)
$results = [ordered]@{ result = 'incomplete'; checks = @(); details = ''; officeVersion = ''; error = '' }
Write-Host "Test evidence: $dir"
$previousDpi = [IntPtr]::Zero
$deck = $null
$helper = $null
$show = $null
$canvas = [IntPtr]::Zero
$bar = [IntPtr]::Zero
$held = $false

function Passed([string]$check) {
    $results.checks += $check
    Write-Host "PASS: $check"
}
function Wait-For([string]$name,[scriptblock]$condition, [int]$seconds = 35) {
    $stop = [DateTime]::UtcNow.AddSeconds($seconds)
    do {
        try {
            $value = & $condition
            if ($value) { return $value }
        } catch {
            # PowerPoint may reject automation briefly while it renders a frame.
            # Only retry the two Office-busy errors. A changed document aborts.
            $errorCode = $_.Exception.GetBaseException().HResult
            if ($errorCode -ne -2147418111 -and $errorCode -ne -2147417846) { throw }
        }
        Start-Sleep -Milliseconds 130
    } while ([DateTime]::UtcNow -lt $stop)
    throw "Timed out waiting for $name. Keep the test slide in front and use Fit to Window."
}
function Guard-Deck {
    if ($ppt.ActivePresentation.FullName -ne $path -or $ppt.ActiveWindow.HWND -ne $editor.ToInt32() -or !$probe::InFront($editor)) {
        throw 'The temporary test slide lost focus. The test has stopped.'
    }
}
function Assert-Base {
    if ([Math]::Abs($shape.Left-96) -gt .01 -or [Math]::Abs($shape.Top-80) -gt .01) {
        throw 'Dragging a numbered state changed the native starting coordinates.'
    }
}
function Assert-Displacement($before,$after,[double]$dx,[double]$dy,[double]$tolerance) {
    if ([Math]::Abs(($after.Left-$before.Left)-$dx) -gt $tolerance -or
        [Math]::Abs(($after.Top-$before.Top)-$dy) -gt $tolerance -or
        [Math]::Abs($after.Width-$before.Width) -gt $tolerance -or
        [Math]::Abs($after.Height-$before.Height) -gt $tolerance) {
        throw "Unexpected painted artwork. Before $before, after $after, expected delta ($dx, $dy) within $tolerance pixels."
    }
}
try {
    $bridgeTest = Join-Path $PSScriptRoot 'windows-native-smoke.ps1'
    if (!(Test-Path -LiteralPath $bridgeTest)) { $bridgeTest = Join-Path (Split-Path -Parent $PSScriptRoot) 'windows-native-smoke.ps1' }
    $exe = Join-Path $env:LOCALAPPDATA 'PPTimeline\PPTimeline.exe'
    if (!(Test-Path -LiteralPath $exe -PathType Leaf)) { throw 'Install PPTimeline from the Windows ZIP before running verification.' }
    if (Get-Process -Name PPTimeline,Cueweave -ErrorAction SilentlyContinue) { throw 'Close the timeline with its X button before starting the test.' }
    $ppt = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
    if ($ppt.SlideShowWindows.Count -ne 0) { throw 'Finish the running slide show before starting the test.' }
    $results.officeVersion = [string]$ppt.Version
    & $bridgeTest
    Passed 'Native click creation, guarded move, original coordinates, preview and save/reopen'
    $previousDpi = $probe::SetPixelCoordinates()
    $path = Join-Path $dir 'Test slide.pptx'
    $deck = $ppt.Presentations.Add(-1)
    $slide = $deck.Slides.Add(1,12)  # blank layout
    $shape = $slide.Shapes.AddShape(1,96,80,72,48)
    $shape.Name = 'PPTimeline magenta test rectangle'
    $shape.Fill.Solid()
    $shape.Fill.ForeColor.RGB = 0xC000E0
    $shape.Line.Visible = 0
    $deck.SaveAs($path,24)
    $editorWindow = $deck.Windows.Item(1)
    $editorWindow.ViewType = 9  # ppViewNormal
    $editorWindow.View.ZoomToFit = -1
    $ppt.Activate()
    $editorWindow.Activate()
    $editor = [IntPtr]([int]$editorWindow.HWND)
    $officePid = $probe::Pid($editor)
    Guard-Deck
    $helper = Start-Process -FilePath $exe -PassThru
    $bar = Wait-For 'the installed timeline palette on the test slide' {
        Guard-Deck
        if ($helper.HasExited) { throw 'The installed timeline companion exited before displaying the palette.' }
        $handle = $probe::Palette($helper.Id,$editor)
        if ($handle -ne [IntPtr]::Zero) { return $handle }
    }
    [void](Wait-For 'the + State button' { Guard-Deck; $probe::Button($bar,$helper.Id,'+ State') })
    $sx = $editorWindow.PointsToScreenPixelsX(132)
    $sy = $editorWindow.PointsToScreenPixelsY(104)
    $ex = $editorWindow.PointsToScreenPixelsX(234)
    $ey = $editorWindow.PointsToScreenPixelsY(165)
    $canvas = Wait-For 'the numbered state canvas above the test rectangle' {
        Guard-Deck
        $handle = $probe::Canvas($helper.Id,$bar,$editor,$sx,$sy)
        if ($handle -ne [IntPtr]::Zero) { return $handle }
    }
    if ($probe::Canvas($helper.Id,$bar,$editor,$ex,$ey) -ne $canvas) { throw 'Drop point is outside the test overlay.' }
    $before = $probe::Capture($canvas,$helper.Id,(Join-Path $dir '01-before.png'))
    if ($slide.TimeLine.MainSequence.Count -ne 1) { throw 'Expected one click marker from + State.' }
    Guard-Deck
    $probe::Pointer($canvas,$helper.Id,$sx,$sy,0x0201)
    $held = $true
    $probe::Pointer($canvas,$helper.Id,$ex,$ey,0x0200)
    $during = $probe::Capture($canvas,$helper.Id,(Join-Path $dir '02-held.png'))
    Assert-Displacement $before $during ($ex-$sx) ($ey-$sy) 3
    Assert-Base
    if ($slide.TimeLine.MainSequence.Count -ne 1) { throw 'PowerPoint recorded a change while the mouse was held.' }
    Passed 'Artwork followed the drag before release with no native write'
    Guard-Deck
    $probe::Pointer($canvas,$helper.Id,$ex,$ey,0x0202)
    $held = $false
    [void](Wait-For 'one native motion effect after release' {
        Guard-Deck
        return $slide.TimeLine.MainSequence.Count -eq 2
    })
    $after = $probe::Capture($canvas,$helper.Id,(Join-Path $dir '03-dropped.png'))
    Assert-Displacement $before $after ($ex-$sx) ($ey-$sy) 3
    Assert-Base
    Passed 'One drag committed at Click 1 with the native starting position intact'
    [void](Wait-For 'the Close timeline button' { Guard-Deck; $probe::Button($bar,$helper.Id,[string][char]0x00D7) })
    [void](Wait-For 'the timeline companion to close' { return $helper.HasExited })
    $deck.Save()
    $replay = Join-Path $dir 'Reopened slide.pptx'
    [IO.File]::Copy($path,$replay)
    $deck.Close()
    $deck = $null
    $path = $replay
    $deck = $ppt.Presentations.Open($path,-1,0,-1)
    $shape = $deck.Slides.Item(1).Shapes.Item('PPTimeline magenta test rectangle')
    Assert-Base
    $settings = $deck.SlideShowSettings
    $settings.ShowType = 2  # ppShowTypeWindow
    $settings.AdvanceMode = 1
    $settings.ShowWithAnimation = -1
    $show = $settings.Run()
    $showHandle = [IntPtr]([int]$show.HWND)
    if ($show.Presentation.FullName -ne $path) { throw 'The slide show does not belong to the disposable test deck.' }
    Start-Sleep -Milliseconds 650
    $showBefore = $probe::Capture($showHandle,$officePid,(Join-Path $dir '04-playback-start.png'))
    $show.View.Next()
    $slideStart = [DateTime]::UtcNow
    [void](Wait-For 'the saved slide show to reach the edited endpoint' {
        if ($show.Presentation.FullName -ne $path) { throw 'Slide show changed.' }
        $end = $probe::Capture($showHandle,$officePid,(Join-Path $dir '05-playback-click-1.png'))
        $expectX = $showBefore.Width * 102.0 / 72.0
        $expectY = $showBefore.Height * 61.0 / 48.0
        # Sample only a settled result. The project's default path lasts half a second.
        if (([DateTime]::UtcNow-$slideStart).TotalSeconds -lt 0.65) { return $false }
        try { Assert-Displacement $showBefore $end $expectX $expectY 5; return $true }
        catch { return $false }
    } 8)
    Passed 'Saved and reopened native Slide Show played from the base to the edited destination'
    $results.result = 'passed'
} catch {
    $results.result = 'failed'
    $results.error = $_.Exception.Message
    throw
} finally {
    if ($held -and $null -ne $helper -and !$helper.HasExited) {
        try { $probe::Pointer($canvas,$helper.Id,$sx,$sy,0x0202) } catch { Write-Warning $_.Exception.Message }
    }
    if ($null -ne $helper -and !$helper.HasExited -and $bar -ne [IntPtr]::Zero) {
        try {
            if ($ppt.ActivePresentation.FullName -eq $path) { [void]$probe::Button($bar,$helper.Id,[string][char]0x00D7); [void]$helper.WaitForExit(4000) }
        } catch { Write-Warning $_.Exception.Message }
    }
    if ($null -ne $show) {
        try { if ($show.Presentation.FullName -eq $path) { $show.View.Exit() } } catch { Write-Warning $_.Exception.Message }
    }
    if ($null -ne $deck) {
        try {
            # Only close the disposable presentation we created and retain it as evidence.
            if ($deck.FullName -eq $path) { if ($deck.ReadOnly -eq 0) { $deck.Save() }; $deck.Close() }
        } catch { Write-Warning $_.Exception.Message }
    }
    if ($previousDpi -ne [IntPtr]::Zero) { $probe::RestoreDpi($previousDpi) }
    $results | ConvertTo-Json -Depth 3 | Set-Content -LiteralPath (Join-Path $dir 'result.json') -Encoding UTF8
    Write-Host "Result: $($results.result). Report and evidence: $dir"
}
