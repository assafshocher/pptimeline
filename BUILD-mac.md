# Build SlideFlow Timeline on macOS

Install Xcode Command Line Tools and Python 3.11 or later. Open a terminal in this directory and run the following.

```sh
python3 -m venv .venv
.venv/bin/pip install --require-hashes -r requirements.txt
.venv/bin/python build.py src build/SlideFlowTimeline.ppam
bash mac/build.sh build/SlideFlowTimeline.ppam 'build/SlideFlow Timeline.app'
```

Open the generated app with PowerPoint running. The app contains the compiled RibbonX/VBA add-in. The Mac build uses AppKit, Apple Events and a local ad-hoc code signature. This source distribution includes the original Swift, AppleScript, VBA and RibbonX sources.

The PowerPoint bridge reads the current slide and produces native state images in a private temporary folder. A move carries the selected state, object ID, expected position and scene version. The VBA code validates those against the active slide before updating native effect paths. Frame previews are rendered on a windowless scratch slide. PowerPoint application events publish native click metadata. A scalar effect count detects additions and removals that produce no selection event. The helper refreshes click timing after a stable count change. Selecting a numbered state arms insertion tracking on the native slide.

To run the host-model tests, compile the production Swift files with the test driver.

```sh
swiftc -D TIMELINE_TESTS -framework AppKit mac/TimelineApp.swift mac/TimelineUI.swift tests/HostTests.swift -o build/host-tests
build/host-tests
```
