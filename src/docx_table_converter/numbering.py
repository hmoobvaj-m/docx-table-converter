"""Import the approved two-level list into an existing numbering tree."""

from copy import deepcopy
from pathlib import Path

from lxml import etree

from .constants import NS, NUMBERING_PART, w_tag
from .package import DocxPackage


def find_one(parent, name, attr, value):
    matches = [
        node
        for node in parent.findall(w_tag(name))
        if node.get(w_tag(attr)) == str(value)
    ]
    if len(matches) != 1:
        raise ValueError(f"Expected one {name} with {attr}={value}.")
    return matches[0]


def read_value(parent, name):
    node = parent.find(w_tag(name))
    return None if node is None else node.get(w_tag("val"))


def reference_levels(numbering, num_id=1):
    if numbering.tag != w_tag("numbering"):
        raise ValueError("Expected a Word numbering root.")

    instance = find_one(numbering, "num", "numId", num_id)

    if instance.find(w_tag("lvlOverride")) is not None:
        raise ValueError("Reference level overrides are unsupported.")

    abstract_id = read_value(instance, "abstractNumId")

    abstract = find_one(numbering, "abstractNum", "abstractNumId", abstract_id)

    if any(
        abstract.find(w_tag(name)) is not None for name in ("styleLink", "numStyleLink")
    ):
        raise ValueError("Reference style-linked numbering is unsupported.")

    levels = tuple(find_one(abstract, "lvl", "ilvl", i) for i in (0, 1))

    if (
        read_value(levels[0], "numFmt") != "decimal"
        or read_value(levels[0], "start") != "1"
        or read_value(levels[0], "lvlText") != "%1."
        or read_value(levels[1], "numFmt") != "bullet"
        or not read_value(levels[1], "lvlText")
    ):
        raise ValueError("Expected the approved decimal/bullet pattern.")

    for level in levels:
        if level.xpath(
            ".//w:pStyle | .//w:lvlPicBulletId | .//w:rStyle",
            namespaces=NS,
        ):
            raise ValueError("Reference style or picture dependency is unsupported.")

    return tuple(deepcopy(level) for level in levels)


def load_reference_levels(path: str | Path, num_id: int = 1):
    with DocxPackage(path) as package:
        return reference_levels(package.xml(NUMBERING_PART), num_id)


def next_id(root, name, attr, minimum):
    ids = [int(node.get(w_tag(attr))) for node in root.findall(w_tag(name))]

    if len(ids) != len(set(ids)):
        raise ValueError(f"Duplicate destination {attr} values.")

    return max([minimum - 1, *ids]) + 1


def next_nsid(root):
    used = {
        value.upper()
        for value in root.xpath(
            "./w:abstractNum/w:nsid/@w:val",
            namespaces=NS,
        )
    }

    candidate = 1

    while f"{candidate:08X}" in used:
        candidate += 1

    return f"{candidate:08X}"


def insert_before(root, node, names):
    for index, child in enumerate(root):
        if child.tag in {w_tag(name) for name in names}:
            root.insert(index, node)
            return

    root.append(node)


def import_list(numbering, levels) -> int:
    """Import an independent list without altering existing lists."""

    if numbering.tag != w_tag("numbering"):
        raise ValueError("Expected a Word numbering root.")

    if (
        len(levels) not in (1, 2)
        or [
            level.get(w_tag("ilvl"))
            for level in levels
        ] != [
            str(i) for i in range(len(levels))
        ]
    ):
        raise ValueError("Expected sequential list levels.")

    if (
        len(levels) == 1
        and read_value(levels[0], "numFmt") != "bullet"
    ):
        raise ValueError("Expected a standalone bullet list.")

    abstract_id = next_id(
        numbering, "abstractNum", "abstractNumId", 0
    )

    num_id = next_id(
        numbering, "num", "numId", 1
    )

    abstract = etree.Element(w_tag("abstractNum"))
    abstract.set(w_tag("abstractNumId"), str(abstract_id))

    etree.SubElement(
        abstract, w_tag("nsid")
    ).set(w_tag("val"), next_nsid(numbering))

    etree.SubElement(
        abstract, w_tag("multiLevelType")
    ).set(
        w_tag("val"),
        "singleLevel"
        if len(levels) == 1
        else "hybridMultilevel",
    )

    for level in levels:
        abstract.append(deepcopy(level))

    instance = etree.Element(w_tag("num"))
    instance.set(w_tag("numId"), str(num_id))

    etree.SubElement(
        instance, w_tag("abstractNumId")
    ).set(w_tag("val"), str(abstract_id))

    insert_before(
        numbering,
        abstract,
        {"num", "numIdMacAtCleanup"},
    )

    insert_before(
        numbering,
        instance,
        {"numIdMacAtCleanup"},
    )

    return num_id
