"""Check the saved PowerPoint timing tree independently of the add-in's model."""

from pathlib import Path
import re
import sys
from xml.etree import ElementTree as ET
from zipfile import ZipFile

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
}


def point_matches(actual, expected):
    assert all(abs(a - b) < 0.02 for a, b in zip(actual, expected)), (actual, expected)


def read_fixture(file):
    with ZipFile(file) as archive:
        assert archive.testzip() is None
        size = ET.fromstring(archive.read("ppt/presentation.xml")).find("p:sldSz", NS)
        width, height = (int(size.get(key)) / 12700 for key in ("cx", "cy"))
        for name in archive.namelist():
            if not re.fullmatch(r"ppt/slides/slide\d+\.xml", name):
                continue
            slide = ET.fromstring(archive.read(name))
            shapes = {sp.find("p:nvSpPr/p:cNvPr", NS).get("name"): sp
                      for sp in slide.findall("p:cSld/p:spTree/p:sp", NS)}
            if "QA route" in shapes and "QA entrance" in shapes:
                break
        else:
            raise ValueError("Native probe slide was not found")
    return width, height, slide, shapes


def start_in_click(effect, parent):
    delay = 0
    while effect in parent and effect.get("nodeType") != "mainSeq":
        cond = effect.find("p:stCondLst/p:cond", NS)
        if cond is not None and cond.get("delay", "").isdigit():
            delay += int(cond.get("delay"))
        effect = parent[effect]
    return delay


def sequence_starts(slide, shapes):
    parent = {child: node for node in slide.iter() for child in node}
    originals = {}
    for name in ("QA entrance", "QA delayed entrance", "QA after fast entrance", "QA after delayed entrance"):
        shape_id = shapes[name].find("p:nvSpPr/p:cNvPr", NS).get("id")
        effect = next(node for node in slide.findall(".//p:cTn[@presetClass='entr']", NS)
                      if node.find(".//p:spTgt", NS).get("spid") == shape_id)
        originals[name] = start_in_click(effect, parent)
    return originals


def check_saved_paths(file):
    width, height, slide, shapes = read_fixture(file)
    parent = {child: node for node in slide.iter() for child in node}
    effects = [node for node in slide.findall(".//p:cTn", NS) if node.get("presetClass")]
    click = 0
    by_shape = {}
    for effect in effects:
        if effect.get("nodeType") == "clickEffect":
            click += 1
        target = effect.find(".//p:spTgt", NS)
        if target is not None:
            by_shape.setdefault(target.get("spid"), []).append((click, effect))
    assert click == 3
    for name, expected_base, expected_paths in [
        ("QA entrance", (95, 80), [(1, (204, 138), (204, 138), 1)]),
        ("QA delayed entrance", (20, 60), [(2, (88, 119), (88, 119), 1)]),
        ("QA route", (80, 62), [(1, (162, 125), (162, 125), 10), (3, (162, 125), (242, 164), 500)]),
    ]:
        shape = shapes[name]
        shape_id = shape.find("p:nvSpPr/p:cNvPr", NS).get("id")
        offset = shape.find("p:spPr/a:xfrm/a:off", NS)
        base = tuple(int(offset.get(key)) / 12700 for key in ("x", "y"))
        point_matches(base, expected_base)
        seen = 0
        for click, effect in by_shape[shape_id]:
            motion = effect.find(".//p:animMotion", NS)
            if motion is None:
                continue
            expected_click, start, end, duration = expected_paths[seen]
            seen += 1
            assert click == expected_click and effect.get("nodeType") == "withEffect"
            assert effect.get("fill") == "hold" and motion.get("origin") == "layout"
            assert motion.get("pathEditMode") == "relative"
            timing = motion.find("p:cBhvr/p:cTn", NS)
            assert timing.get("fill") == "hold" and int(timing.get("dur")) == duration
            path = motion.get("path").split()
            assert len(path) == 7 and (path[0], path[3], path[6]) == ("M", "L", "E")
            for coordinate, expected in [(1, start), (4, end)]:
                point_matches((base[0] + float(path[coordinate]) * width,
                               base[1] + float(path[coordinate + 1]) * height), expected)
            if name in ("QA entrance", "QA delayed entrance"):
                entry = by_shape[shape_id][0][1]
                assert entry.get("presetClass") == "entr" and entry.get("nodeType") == "clickEffect"
                assert parent[parent[entry]] is parent[parent[effect]]
                assert start_in_click(effect, parent) <= start_in_click(entry, parent)
                assert effects.index(effect) == effects.index(entry) + 1
                assert effects[effects.index(effect) + 1].get("nodeType") == "afterEffect"
        assert seen == len(expected_paths)
    _, _, baseline, initial_shapes = read_fixture(file.with_name("SlideFlowDragStateBaseline.pptx"))
    old = sequence_starts(baseline, initial_shapes)
    new = sequence_starts(slide, shapes)
    assert old == new, (old, new)
    print("Saved base shapes, native click groups, held path endpoints and durations passed.")
    print("Start times in ms preserved from the baseline:", new)


if __name__ == "__main__":
    check_saved_paths(Path(sys.argv[1]))
