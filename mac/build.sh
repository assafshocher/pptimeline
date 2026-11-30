#!/bin/bash
set -euo pipefail
if [ "$#" -ne 2 ]; then
    echo "Usage: build.sh /path/to/SlideFlowTimeline.ppam '/path/to/SlideFlow Timeline.app'" >&2
    exit 2
fi
addon="$1"
destination="$2"
[[ -f "$addon" && "$destination" == *.app ]] || { echo 'Pass the compiled add-in and an .app destination.' >&2; exit 2; }
source_dir="$(cd "$(dirname "$0")" && pwd)"
parent="$(dirname "$destination")"
mkdir -p "$parent"
# File Provider adds Finder metadata to bundles in synced Documents folders while signing.
# Sign in the local temporary directory before moving the finished app into place.
stage="$(mktemp -d "${TMPDIR:-/tmp}/slideflow-build.XXXXXXXX")"
trap 'rm -rf "$stage"' EXIT
bundle="$stage/SlideFlow Timeline.app"
mkdir -p "$bundle/Contents/MacOS" "$bundle/Contents/Resources" "$stage/Timeline.iconset"
cp "$source_dir/Info.plist" "$bundle/Contents/Info.plist"
cp "$addon" "$bundle/Contents/Resources/SlideFlowTimeline.ppam"
# osascript can save state back into a compiled .scpt, invalidating the app signature.
# A text script compiles in memory and leaves the signed resources intact.
cp "$source_dir/EnsureSupport.applescript" "$bundle/Contents/Resources/EnsureSupport.applescript"
xcrun swift "$source_dir/Icon.swift" "$stage/Timeline.iconset"
iconutil -c icns "$stage/Timeline.iconset" -o "$bundle/Contents/Resources/Timeline.icns"
for target in arm64 x86_64; do
    xcrun swiftc -swift-version 5 -O -target "$target-apple-macos12" -framework AppKit \
        "$source_dir/TimelineApp.swift" "$source_dir/TimelineUI.swift" -o "$stage/$target"
done
xcrun lipo -create "$stage/arm64" "$stage/x86_64" -output "$bundle/Contents/MacOS/SlideFlowTimeline"
# Apple's code signer requires a clean resource tree for a new application bundle.
xattr -cr "$bundle"
codesign --force --sign - --options runtime --entitlements "$source_dir/Entitlements.plist" "$bundle"
codesign --verify --strict "$bundle"
if [ -e "$destination" ]; then
    existing_id="$(/usr/libexec/PlistBuddy -c 'Print :CFBundleIdentifier' "$destination/Contents/Info.plist" 2>/dev/null || true)"
    [[ "$existing_id" == 'local.slideflow.timeline' ]] || { echo "The destination contains a different app." >&2; exit 1; }
    mv "$destination" "$stage/old.app"
fi
mv "$bundle" "$destination"
printf 'Built %s\n' "$destination"
