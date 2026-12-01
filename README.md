# PPTimeline

Edit a PowerPoint slide as it looks **after a presenter click**. Drag a visible object at Click 2 and PPTimeline writes the destination into the slide’s native animation sequence. Return to Start or Click 1 to see the earlier position. The saved deck plays in PowerPoint without the add-in.

**Master** opens the ordinary slide editor. The filmstrip, scrubber and corner counter give you three ways to navigate the same click sequence.

Choose **PPTimeline → Export timeline PDF** to keep the last readable view before content disappears or is covered, plus the final view of each slide. Open the timeline to add states, edit a motion path by dragging, and apply an entrance at the selected click with PowerPoint’s Animations ribbon.

## Get started

| Platform | Edition | Instructions |
| --- | --- | --- |
| Windows desktop PowerPoint | PPTimeline 2.8.0 preview · .NET Framework 4.8+ | [Install and use the Windows edition](docs/windows-guide.md) |
| PowerPoint on Mac | PPTimeline 2.8.0 · Apple silicon and Intel | [Mac guide](docs/mac-guide.md) · [Mac verification](docs/mac-verification.md) |

On Mac, select **After click 1** and paste a new object with **⌘V** to give it an entrance on that click. For a rectangle or text box, choose the tool in PowerPoint and draw on the slide. If the timeline doesn’t recognize that tool, use **gear → Draw with PowerPoint’s Insert Tool** to pass the next gesture to PowerPoint.

Download a packaged build from [GitHub Releases](https://github.com/assafshocher/pptimeline/releases). Try the [Packet delivery example](examples/Packet%20delivery.pptx). Its packet travels from sender to receiver across two clicks.

## Build

Both companions use the same PowerPoint add-in in [src](src). The VBA engine groups native animations into presenter clicks, renders preview images, validates edits against the slide that produced them, and writes changes back to native effects. The Mac companion uses AppKit and Apple Events. The Windows companion uses Windows Forms and PowerPoint COM automation.

For Windows, install Python 3.11+ and the .NET 8 SDK. From the repository root, run the following commands. The Windows project also cross-compiles on macOS and Linux.

```sh
python -m pip install --require-hashes -r requirements.txt
python build.py src build/PPTimeline.ppam
dotnet build windows/PPTimeline.csproj -c Release
python windows/package.py windows/bin/Release/net48 build/PPTimeline.ppam build/PPTimeline-Windows-preview.zip
```

For macOS, follow the [Mac build instructions](BUILD-mac.md). The Mac app retains its existing bundle and ribbon integration identifiers so previous installations and slides can keep using them.

## Tests and editing rules

The repository includes the [timeline behavior specification](docs/timeline-design.md), [Mac host and interaction tests](tests), and a [Windows desktop PowerPoint verification guide](docs/windows-testing.md). The native Windows test runs from **Verification → Verify Windows.cmd** in the extracted Windows release. It requires an interactive Windows session with the add-in installed. It checks the original shape position, edited endpoint, preview artwork and save/reopen behavior on a disposable presentation.
