# Run in Windows PowerShell with the desktop add-in loaded and the PPTimeline palette closed.
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
if (Get-Process -Name PPTimeline,Cueweave -ErrorAction SilentlyContinue) {
    throw 'Close the PPTimeline palette before running the bridge test. The test needs its own timeline session.'
}

# This matches the PowerPoint type library signature for _Application.Run.
if (-not ('PPTimelineSmokeRunner' -as [type])) {
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;

[ComImport, Guid("91493442-5A91-11CF-8700-00AA0060263B"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
interface IPPTimelineSmokeApplication {
    [DispId(2022)]
    [return: MarshalAs(UnmanagedType.Struct)]
    object Run([MarshalAs(UnmanagedType.BStr)] string procedure,
        [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType=VarEnum.VT_VARIANT)] ref object[] args);
}
public static class PPTimelineSmokeRunner {
    public static string ExportPdf(object app, object deck, string directory, string destination) {
        var args = new object[] { deck, directory, destination };
        return Convert.ToString(((IPPTimelineSmokeApplication)app).Run(
            "PPTimeline.ppam!TimelinePDF.TLBuildStatePDF", ref args));
    }
    public static int Run(object app, string method, string directory) {
        var args = new object[] { directory };
        return Convert.ToInt32(((IPPTimelineSmokeApplication)app).Run(
            "PPTimeline.ppam!SlideFlowTimelineBridge." + method, ref args));
    }
}
'@
}

$ppt = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
$installed = @($ppt.AddIns | Where-Object { [IO.Path]::GetFileName($_.FullName) -eq 'PPTimeline.ppam' -and $_.Loaded })
if ($installed.Count -ne 1) { throw 'Load PPTimeline.ppam in desktop PowerPoint, then run this test.' }
$folder = Join-Path $env:TEMP ('SlideFlowTimeline-' + [Guid]::NewGuid().ToString('D'))
[void][IO.Directory]::CreateDirectory($folder)
$path = Join-Path $folder 'PPTimeline native test.pptx'
$requestFile = Join-Path $folder 'request.tsv'
$sceneFile = Join-Path $folder 'scene.tsv'
$deck = $null
$watching = $false
$passed = $false

function Invoke-Bridge([string]$method) {
    if ($ppt.ActivePresentation.FullName -ne $path) {
        throw 'The active document changed during the smoke test.'
    }
    $value = [PPTimelineSmokeRunner]::Run($ppt, $method, $folder)
    if ($value -ne 1) {
        $status = Join-Path $folder 'status.txt'
        $detail = if (Test-Path $status) { [IO.File]::ReadAllText($status) } else { 'No status file.' }
        throw "$method returned $value. $detail"
    }
}

function Assert-Pose([int]$state, [string]$id, [double]$x, [double]$y) {
    $prefix = "SHAPE`t$state`t$id`t"
    $row = @([IO.File]::ReadAllLines($sceneFile) | Where-Object { $_.StartsWith($prefix) })
    if ($row.Count -ne 1) { throw "Shape $id missing or repeated in state $state." }
    $fields = $row[0].Split("`t")
    $locale = [Globalization.CultureInfo]::InvariantCulture
    if ([Math]::Abs([double]::Parse($fields[3],$locale) - $x) -gt 0.03 -or
        [Math]::Abs([double]::Parse($fields[4],$locale) - $y) -gt 0.03) {
        throw "Unexpected state $state endpoint. Received $($fields[3]), $($fields[4])."
    }
}

try {
    $deck = $ppt.Presentations.Add(-1)
    $slide = $deck.Slides.Add(1, 12)  # ppLayoutBlank
    # Put a group behind the moving object so a native stacking position can
    # differ from the index in the slide's top-level Shapes collection.
    $tile = $slide.Shapes.AddShape(1, 240, 80, 40, 32)
    $tile.Name = 'Group tile A'
    $tile = $slide.Shapes.AddShape(1, 260, 96, 40, 32)
    $tile.Name = 'Group tile B'
    $group = $slide.Shapes.Range([object[]]@('Group tile A','Group tile B')).Group()
    $shape = $slide.Shapes.AddShape(1, 96, 64, 42, 32)
    $shape.Name = 'PPTimeline test object'
    $id = [string]$shape.Id
    $deck.SaveAs($path, 24)          # ppSaveAsOpenXMLPresentation
    $editor = $deck.Windows.Item(1)
    $editor.Activate()
    $editor.ViewType = 9  # ppViewNormal
    $thumbnails = @($editor.Panes | Where-Object { $_.ViewType -eq 11 })  # ppViewThumbnails
    if ($thumbnails.Count -ne 1) { throw 'Expected a thumbnail pane in Normal view.' }
    $thumbnails[0].Activate()
    if ($editor.ActivePane.ViewType -ne 11) { throw 'Could not focus the thumbnail pane.' }
    Invoke-Bridge TLStateStatus
    Invoke-Bridge TLStatus
    Invoke-Bridge TLLiveSteps
    $watching = $true
    Invoke-Bridge TLLoad
    Assert-Pose 0 $id 96 64
    $rows = @([IO.File]::ReadAllLines($sceneFile) | Where-Object { $_.StartsWith("SHAPE`t0`t") })
    if ($rows.Count -ne 2 -or $group.GroupItems.Count -ne 2) { throw 'Expected the group and moving shape at Start.' }
    foreach ($row in $rows) {
        $fields = $row.Split("`t")
        if ($slide.Shapes.Item([int]$fields[7]).Id -ne [int]$fields[2]) {
            throw 'A timeline object resolved to the wrong top-level shape.'
        }
    }

    $token = ([IO.File]::ReadAllLines($sceneFile)[0]).Split("`t")[1]
    [IO.File]::WriteAllText($requestFile, $token, [Text.Encoding]::ASCII)
    Invoke-Bridge TLAppendBridge
    Invoke-Bridge TLLoad
    Assert-Pose 1 $id 96 64

    $token = ([IO.File]::ReadAllLines($sceneFile)[0]).Split("`t")[1]
    $request = $token, 1, $id, 96, 64, 145, 82, 'path' -join "`t"
    [IO.File]::WriteAllText($requestFile, $request, [Text.Encoding]::ASCII)
    Invoke-Bridge TLCommit
    Invoke-Bridge TLLoad
    Assert-Pose 0 $id 96 64
    Assert-Pose 1 $id 145 82
    if ($shape.Left -ne 96 -or $shape.Top -ne 64) { throw 'Numbered drag changed the native base position.' }
    if ($slide.TimeLine.MainSequence.Count -ne 2) { throw 'Expected one click marker and one motion effect.' }
    $marker = Join-Path $folder 'state-1.png'
    $png = [IO.File]::ReadAllBytes($marker)
    if ($png.Length -lt 24 -or [BitConverter]::ToString($png,0,8) -ne '89-50-4E-47-0D-0A-1A-0A') {
        throw 'Expected native PNG artwork for click 1.'
    }

    Invoke-Bridge TLLiveStop
    $watching = $false
    $workDir = $folder + [IO.Path]::DirectorySeparatorChar
    $pdf = Join-Path $folder 'Motion only.pdf'
    $result = [PPTimelineSmokeRunner]::ExportPdf($ppt, $deck, $workDir, $pdf)
    if ($result -ne "OK`t1`t" -or !(Test-Path -LiteralPath $pdf)) { throw "Motion-only PDF should have one page. Received $result" }
    $cover = $slide.Shapes.AddShape(1, 139, 75, 58, 48)
    $cover.Fill.Solid()
    $cover.Fill.Transparency = 0
    $cover.Line.Visible = 0
    [void]$slide.TimeLine.MainSequence.AddEffect($cover, 1, 0, 1)  # Appear on click
    $pdf = Join-Path $folder 'Covered destination.pdf'
    $result = [PPTimelineSmokeRunner]::ExportPdf($ppt, $deck, $workDir, $pdf)
    if ($result -ne "OK`t2`t" -or !(Test-Path -LiteralPath $pdf)) { throw "Opaque cover should preserve the preceding state. Received $result" }
    $cover.Delete()
    $deck.Save()
    # Reopen the exact saved bytes under a second path while Office releases
    # its original document and file handles.
    $replay = Join-Path $folder 'PPTimeline reopened test.pptx'
    [IO.File]::Copy($path, $replay)
    $deck.Close()
    $deck = $null
    $path = $replay
    $deck = $ppt.Presentations.Open($path, -1, 0, -1)
    $deck.Windows.Item(1).Activate()
    Invoke-Bridge TLLoad
    Assert-Pose 0 $id 96 64
    Assert-Pose 1 $id 145 82
    $reopened = $deck.Slides.Item(1).Shapes.Item('PPTimeline test object')
    if ($reopened.Left -ne 96 -or $reopened.Top -ne 64) { throw 'Saved baseline changed.' }
    $passed = $true
    Write-Output 'PASS: desktop PowerPoint rendered Start and Click 1, saved the new native motion path, preserved the base shape and reopened with the same state endpoints.'
} finally {
    if ($watching) { [void][PPTimelineSmokeRunner]::Run($ppt, 'TLLiveStop', $folder) }
    if ($null -ne $deck) { $deck.Saved = -1; $deck.Close() }
    if ($passed) { Remove-Item -LiteralPath $folder -Recurse -Force }
    else { Write-Warning "Temporary QA evidence is in $folder." }
}
