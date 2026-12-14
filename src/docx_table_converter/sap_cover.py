"""Conversion planning for SAP training-document cover pages."""

from .constants import w_tag
from .cover_picture import plan_cover_picture
from .sap_layout import (
    cover_content_cells,
    is_plain_cover_spacer,
    style,
    text,
    xp,
)


DROP_PARAGRAPH = -1


def is_removable_spacer(paragraph) -> bool:
    """Recognize strictly empty metadata layout paragraphs."""

    if style(paragraph) != "Text2Cover":
        return False

    # Any content outside paragraph properties must be retained.
    if any(
        child.tag != w_tag("pPr")
        for child in paragraph
    ):
        return False

    props = paragraph.find(w_tag("pPr"))

    if props is None:
        return False

    # Preserve paragraphs with potentially meaningful layout properties.
    allowed = {
        w_tag("pStyle"),
        w_tag("rPr"),
    }

    return all(
        child.tag in allowed
        for child in props
    )


def has_list_content(paragraph) -> bool:
    """Identify visible text or meaningful non-text content."""

    return bool(
        text(paragraph)
        or xp(
            paragraph,
            ".//w:drawing | .//w:pict | .//w:sym",
        )
    )


def plan_cover(table) -> list:
    """Create an ordered conversion plan without modifying the table."""

    rows = table.findall(w_tag("tr"))

    if len(rows) != 1:
        raise ValueError(
            "Expected a single-row SAP cover table."
        )

    cells = rows[0].findall(w_tag("tc"))

    content_cells = cover_content_cells(cells)

    if content_cells is None:
        raise ValueError(
            "Expected three SAP cover columns "
            "or four with a verified spacer."
        )

    picture = plan_cover_picture(table)

    if xp(table, ".//wp:anchor") and picture is None:
        raise ValueError(
            "Unsupported floating cover picture."
        )

    plan = []
    category_started = False

    # First column: metadata categories and values.
    for paragraph in cells[0].findall(w_tag("p")):
        paragraph_style = style(paragraph)

        if picture is not None and paragraph is picture.date:
            if not category_started:
                raise ValueError(
                    "Metadata date precedes its category."
                )

            plan.append((paragraph, 1))

        elif picture is not None and paragraph is picture.paragraph:
            plan.append((paragraph, None))

        elif (
            is_plain_cover_spacer(paragraph)
            and paragraph_style != "Text2Cover"
        ):
            plan.append(
                (paragraph, DROP_PARAGRAPH)
            )

        elif paragraph_style == "Heading2Cover":
            category_started = True

            plan.append((paragraph, 0))

        elif paragraph_style == "Text2Cover":
            if is_removable_spacer(paragraph):
                plan.append(
                    (paragraph, DROP_PARAGRAPH)
                )

            elif has_list_content(paragraph):
                if not category_started:
                    raise ValueError(
                        "Metadata value precedes its category."
                    )

                plan.append((paragraph, 1))

            else:
                # Retain nonvisual or unrecognized markup.
                plan.append((paragraph, None))

        else:
            raise ValueError(
                "Unexpected SAP metadata paragraph style."
            )

    # Remaining columns: preserve headings and ordinary paragraphs.
    for cell in cells[1:]:
        for paragraph in cell.findall(w_tag("p")):
            level = None

            if len(cells) == 4 and cell is cells[2]:
                level = DROP_PARAGRAPH

            plan.append((paragraph, level))

    if not category_started:
        raise ValueError(
            "No metadata categories were found."
        )

    return plan
