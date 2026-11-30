"""Package a built Windows companion and the validated PowerPoint add-in."""
from argparse import ArgumentParser
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile, ZIP_DEFLATED


def package(binary_dir, addin, output):
    root = Path(__file__).resolve().parents[1]
    files = {
        "PPTimeline.exe": binary_dir / "PPTimeline.exe",
        "PPTimeline.exe.config": binary_dir / "PPTimeline.exe.config",
        "PPTimeline.ppam": addin,
        "Install PPTimeline.cmd": root / "windows/Install PPTimeline.cmd",
        "Uninstall PPTimeline.cmd": root / "windows/Uninstall PPTimeline.cmd",
        "Getting started.md": root / "docs/windows-guide.md",
        "Packet delivery.pptx": root / "examples/Packet delivery.pptx",
        "Verification/Verify Windows.cmd": root / "tests/desktop-windows/Verify Windows.cmd",
        "Verification/verify.ps1": root / "tests/desktop-windows/verify.ps1",
        "Verification/DesktopProbe.cs": root / "tests/desktop-windows/DesktopProbe.cs",
        "Verification/windows-native-smoke.ps1": root / "tests/windows-native-smoke.ps1",
    }
    if files["PPTimeline.exe"].read_bytes()[:2] != b"MZ":
        raise ValueError("Expected a Windows executable.")
    with ZipFile(addin) as office:
        if office.testzip() or "ppt/vbaProject.bin" not in office.namelist():
            raise ValueError("The PowerPoint add-in is incomplete.")
    output.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=output.parent) as temporary:
        stage = Path(temporary) / "windows.zip"
        with ZipFile(stage, "w", ZIP_DEFLATED) as archive:
            for name, source in files.items():
                data = source.read_bytes()
                if name.endswith(".cmd"):
                    data = data.replace(b"\r\n", b"\n").replace(b"\n", b"\r\n")
                archive.writestr("PPTimeline/" + name, data)
        with ZipFile(stage) as archive:
            if archive.testzip() or len(archive.namelist()) != len(files):
                raise ValueError("Archive verification failed.")
        stage.replace(output)


if __name__ == "__main__":
    parser = ArgumentParser(description=__doc__)
    parser.add_argument("binary_dir", type=Path)
    parser.add_argument("addin", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    package(args.binary_dir, args.addin, args.output)
