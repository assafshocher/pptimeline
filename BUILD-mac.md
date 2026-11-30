# Build PPTimeline on macOS

Install Xcode Command Line Tools and Python 3.11 or later. Open a terminal in this directory and run the following.

```sh
python3 -m venv .venv
.venv/bin/pip install --require-hashes -r requirements.txt
.venv/bin/python build.py src build/SlideFlowTimeline.ppam
bash mac/build.sh build/SlideFlowTimeline.ppam 'build/PPTimeline.app'
```

Open the generated app with PowerPoint running. The app contains the compiled RibbonX/VBA add-in. The Mac build uses AppKit, Apple Events and a local ad-hoc code signature. This source distribution includes the original Swift, AppleScript, VBA and RibbonX sources.

The PowerPoint bridge reads the current slide and produces native state images in a private temporary folder. A move carries the selected state, object ID, expected position and scene version. The VBA code validates those against the active slide before updating native effect paths. Frame previews are rendered on a windowless scratch slide. PowerPoint application events publish native click metadata. A scalar effect count detects additions and removals that produce no selection event. The helper refreshes click timing after a stable count change. Selecting a numbered state arms insertion tracking on the native slide.

## Test the Mac companion

The macOS CI job compiles each driver against the production AppKit and host sources. Run the same suite from the repository root in a macOS graphical session. The tests use local fixtures and AppKit events and can run with PowerPoint closed.

```sh
mkdir -p build/mac-tests
for driver in HostTests DrawingToolTests FullscreenMaster PaletteModes InsertionUI AuthoringUI; do
  xcrun swiftc -swift-version 5 -D TIMELINE_TESTS -framework AppKit \
    mac/TimelineApp.swift mac/TimelineUI.swift "tests/$driver.swift" -o "build/mac-tests/$driver" || exit 1
  "build/mac-tests/$driver" || exit 1
done
```

| Drivers | Coverage |
| --- | --- |
| HostTests, FullscreenMaster | Scene and geometry loading, native state tracking, and attachment to the correct editor window |
| DrawingToolTests | Checked native drawing tools, accessibility menu choices, deferred queries during preview refresh and rejection of stale input |
| PaletteModes, InsertionUI, AuthoringUI | Actions in each palette size, gesture handoff for a drawing tool, state-only dragging and animation commands |

Native ribbon integration and saved slideshow playback require desktop PowerPoint. See the [Mac verification record](docs/mac-verification.md).
