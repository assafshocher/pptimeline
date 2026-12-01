# Verify PPTimeline on Windows

The Windows build runs the native WinForms canvas and palette on a GitHub-hosted Windows runner and checks the painted position of a test shape while a drag is held. Its Office inventory step reports whether the PowerPoint COM server and executable are available. The Office integration test runs separately on an interactive Windows desktop with PowerPoint and the add-in installed.

## Run the desktop test

The bridge test also exports a slide whose shape moves through empty space and checks that the PDF contains one page. Adding an opaque cover over its destination must produce two pages.

1. Install PPTimeline from the Windows release ZIP. Open a presentation in desktop PowerPoint in Normal view. Close the timeline with **×** and finish any slide show.
2. In the extracted ZIP, open **Verification** and double-click **Verify Windows.cmd**. Keep the disposable test slide in front while the test runs. The launcher uses Windows PowerShell and the machine's existing script and Office security settings.
3. Read the final result. The launcher prints the path to a new folder named **PPTimeline-verification-…** in your temporary directory. Open **result.json** for the Office version, completed checks and any failure. The folder also contains copies of the test presentation and screenshots of its own windows.

The test creates two disposable fixtures. The bridge test checks native VBA rendering, a numbered edit, the original shape coordinates, and save/reopen behavior. The interaction test starts the installed companion, clicks **+ State**, and sends mouse-down, move and release messages to the actual protected canvas. It compares the rectangle's painted location before, during and after the drag, verifies one native motion effect, then saves and reopens the slide. Finally it advances PowerPoint's own windowed Slide Show and measures the playback destination from pixels. Window-specific input keeps the system cursor and clipboard available.

The test needs a visible, unlocked desktop with enough room for the filmstrip. A failure due to focus, missing marker pixels, a blocked add-in or a disabled window is reported separately from a passing run. Leave PowerPoint's **Fit to Window** zoom enabled if the editor starts in a panned or clipped view. Delete the test evidence folder when you have finished with it.

From the repository, run the same verifier in Windows PowerShell:

```powershell
.\tests\desktop-windows\verify.ps1
```

Run just the pointer-and-pixel driver with `-CheckOnly`. This mode creates one temporary WinForms window and can run on Windows without Office.
