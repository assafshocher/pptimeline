"""Build a PowerPoint desktop add-in from VBA modules and a RibbonX definition."""
import argparse
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZipInfo, ZIP_DEFLATED

from pyopenvba import PowerPointFile
from pyopenvba.cfb import CFB
from pyopenvba.vba import VBAModuleKind, synthesize_class_header

MAIN = "application/vnd.ms-powerpoint.addin.macroEnabled.main+xml"
VBA = "http://schemas.microsoft.com/office/2006/relationships/vbaProject"
OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
UI_VERSION = {
    "http://schemas.microsoft.com/office/2006/01/customui":
        ("customUI/customUI.xml", "http://schemas.microsoft.com/office/2006/relationships/ui/extensibility"),
    "http://schemas.microsoft.com/office/2009/07/customui":
        ("customUI/customUI14.xml", "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility"),
}

def xml_doc(name, namespace, children):
    root = ET.Element(name, xmlns=namespace)
    for tag, attrs in children:
        ET.SubElement(root, tag, attrs)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)

def relationships(*entries):
    return xml_doc("Relationships", REL, [
        ("Relationship", {"Id": f"rId{i}", "Type": kind, "Target": target})
        for i, (kind, target) in enumerate(entries, 1)
    ])

def source_modules(directory):
    modules = {}
    for file in sorted(p for p in directory.iterdir() if p.suffix in {".bas", ".cls"}):
        code = file.read_text(encoding="utf-8-sig").replace("\n", "\r\n").rstrip("\r\n") + "\r\n"
        attr = re.match(r'^Attribute VB_Name = "([A-Za-z][A-Za-z0-9_]*)"\r\n', code, re.I)
        name = attr[1] if attr else file.stem
        if not attr:
            code = f'Attribute VB_Name = "{name}"\r\n' + code
        if len(name) > 31 or not re.fullmatch(r"[A-Za-z][A-Za-z0-9_]*", name):
            raise ValueError(f"Invalid VBA module name {name!r} in {file}")
        if name.lower() in {key.lower() for key in modules}:
            raise ValueError(f"Duplicate VBA module {name}")
        if file.suffix == ".cls":
            code = synthesize_class_header(name) + code.split("\r\n", 1)[1]
        code.encode("cp1252")
        modules[name] = code
    if not modules:
        raise ValueError("A source directory must contain at least one .bas file.")
    return modules

def make_project(modules, stage):
    # The library's PowerPoint-authored skeleton contains only an empty Module1.
    with PowerPointFile.create_new(stage) as presentation:
        if presentation.vba_modules() != {"Module1": 'Attribute VB_Name = "Module1"\r\n'}:
            raise ValueError("Unexpected template contents.")
        project = presentation.vba_project()
        project.delete_module("Module1")
        for name, code in modules.items():
            kind = VBAModuleKind.other if "Attribute VB_Base =" in code.split("Option Explicit", 1)[0] else VBAModuleKind.standard
            project.add_module(name, code, kind=kind)
        presentation.save(stage, full_rebuild=True)
    with ZipFile(stage) as package:
        project_bytes = package.read("ppt/vbaProject.bin")
    # A newly written project carries no compiled code from any other source.
    cfb = CFB.from_bytes(project_bytes)
    if set(cfb.list_streams_in_storage("VBA")) != {"dir", "_VBA_PROJECT", *modules}:
        raise ValueError("Unexpected VBA streams in the add-in.")
    if any(cfb.get_stream_in_storage("VBA", "_VBA_PROJECT")[5:]):
        raise ValueError("The compiled project cache should be empty.")
    with PowerPointFile(stage) as presentation:
        if presentation.vba_modules() != modules or presentation.validate():
            raise ValueError(f"VBA project validation failed: {presentation.validate()}")
        if any(module.text_offset or module.prefix_bytes for module in presentation.vba_project().modules):
            raise ValueError("An unexpected compiled module was present.")
    return project_bytes

def build(source, destination):
    modules = source_modules(source)
    ribbon = (source / "customUI.xml").read_bytes()
    ui = ET.fromstring(ribbon)
    path, rel = UI_VERSION[ui.tag[1:].split("}")[0]]
    declarations = "\r\n".join(modules.values())
    callbacks = {v for element in ui.iter() for k, v in element.attrib.items()
                 if k.startswith("get") or k in ("onLoad", "onAction", "loadImage")}
    for callback in sorted(callbacks):
        if not re.search(r"^(?:Public\s+)?(?:Sub|Function)\s+" + re.escape(callback) + r"\s*\(",
                         declarations, re.I | re.M):
            raise ValueError(f"Missing public Ribbon callback {callback}")
    content_types = xml_doc("Types", TYPES, [
        ("Default", {"Extension": "bin", "ContentType": "application/vnd.ms-office.vbaProject"}),
        ("Default", {"Extension": "rels", "ContentType": "application/vnd.openxmlformats-package.relationships+xml"}),
        ("Default", {"Extension": "xml", "ContentType": "application/xml"}),
        ("Override", {"PartName": "/ppt/presentation.xml", "ContentType": MAIN}),
    ])
    destination.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=destination.parent) as build_tmp:
        tmp = Path(build_tmp)
        project_bytes = make_project(modules, tmp / "stage.pptm")
        parts = {
            "[Content_Types].xml": content_types,
            "_rels/.rels": relationships((OFFICE, "ppt/presentation.xml"), (rel, path)),
            # PowerPoint's add-in format uses an empty presentation part.
            "ppt/presentation.xml": b"",
            "ppt/_rels/presentation.xml.rels": relationships((VBA, "vbaProject.bin")),
            "ppt/vbaProject.bin": project_bytes,
            path: ribbon,
        }
        built = tmp / destination.name
        with ZipFile(built, "w") as package:
            for part, data in parts.items():
                item = ZipInfo(part, date_time=(1980, 1, 1, 0, 0, 0))
                item.compress_type = ZIP_DEFLATED
                package.writestr(item, data)
        with ZipFile(built) as package:
            if package.testzip():
                raise ValueError("Bad ZIP checksum.")
            if any(package.read(part) != body for part, body in parts.items()):
                raise ValueError("PPAM part verification failed.")
        with PowerPointFile(built) as check:
            if check.vba_modules() != modules or check.validate():
                raise ValueError("PPAM read-back failed.")
        built.replace(destination)
    print(f"Built {destination} ({len(modules)} modules, {len(callbacks)} ribbon callbacks)")

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path, help="Directory containing *.bas and customUI.xml")
    parser.add_argument("output", type=Path, help="Destination .ppam")
    args = parser.parse_args()
    build(args.source, args.output)
