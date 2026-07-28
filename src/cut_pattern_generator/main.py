"""Application entry point."""

import argparse
import re
import sys
from dataclasses import dataclass
from pathlib import Path

import pandas as pd
import svgwrite
from rectpack import newPacker

FEET_TO_MM = 304.8
# Standard 4 ft x 8 ft sheet, expressed in millimetres as (width, height).
DEFAULT_SHEET_SIZE = (4 * FEET_TO_MM, 8 * FEET_TO_MM)
DEFAULT_KERF = 3.0

SUPPORTED_FORMATS = ("dxf", "pdf", "svg")
DEFAULT_FORMAT = "dxf"
_PART_FILL_RGB = (0.81, 0.91, 1.0)


def read_excel_sheet(
    filepath: str | Path,
    sheet_name: str | int = 0,
) -> pd.DataFrame:
    """Read a single sheet from an Excel file into a DataFrame.

    Args:
        filepath: Path to the Excel file (``.xlsx`` or ``.xls``).
        sheet_name: Sheet to read, either by name or zero-based index.
            Defaults to the first sheet.

    Returns:
        The sheet contents as a :class:`pandas.DataFrame`.

    Raises:
        FileNotFoundError: If ``filepath`` does not exist.
    """
    path = Path(filepath)
    if not path.is_file():
        raise FileNotFoundError(f"Excel file not found: {path}")

    return pd.read_excel(path, sheet_name=sheet_name)


def draw_rectangle(
    image: svgwrite.Drawing,
    origin: tuple[float, float],
    length: float,
    width: float,
    *,
    name: str | None = None,
    fill: str = "none",
    stroke: str = "black",
    stroke_width: float = 1,
) -> svgwrite.Drawing:
    """Draw a rectangle on a vector (SVG) image.

    Args:
        image: The SVG drawing to add the rectangle to.
        origin: The ``(x, y)`` coordinates of the rectangle's top-left corner.
        length: The vertical extent (height) of the rectangle.
        width: The horizontal extent of the rectangle.
        name: Optional human-readable name attached as an SVG ``<title>``
            element, which renders as a hover tooltip.
        fill: Fill color (any valid SVG color). Defaults to ``"none"``.
        stroke: Outline color. Defaults to ``"black"``.
        stroke_width: Outline thickness. Defaults to ``1``.

    Returns:
        The same ``image``, with the rectangle added (allows chaining).
    """
    rect = image.rect(
        insert=origin,
        size=(width, length),
        fill=fill,
        stroke=stroke,
        stroke_width=stroke_width,
    )
    if name is not None:
        rect.set_desc(title=name)
    image.add(rect)
    return image


_STROKE_PALETTE = (
    "crimson",
    "royalblue",
    "seagreen",
    "darkorange",
    "purple",
    "teal",
)


def draw_rectangles_from_origin(
    sizes: list[tuple[float, float]],
    filename: str = "rectangles.svg",
    *,
    names: list[str] | None = None,
    fill: str = "none",
    stroke_width: float = 2,
) -> svgwrite.Drawing:
    """Create an SVG with rectangles sharing a bottom-left corner at the origin.

    Every rectangle is anchored so its bottom-left corner sits on the origin,
    i.e. the bottom-left of the canvas. The canvas is sized to fit the largest
    rectangle, and strokes cycle through a palette so overlapping outlines stay
    distinguishable.

    Args:
        sizes: A list of ``(width, height)`` tuples, one per rectangle.
        filename: Target filename for the returned drawing.
        names: Optional list of names, one per rectangle, attached as SVG
            ``<title>`` elements. Must match the length of ``sizes`` when given.
        fill: Fill color for every rectangle. Defaults to ``"none"`` so the
            nested outlines remain visible.
        stroke_width: Outline thickness for every rectangle.

    Returns:
        The populated :class:`svgwrite.Drawing`.

    Raises:
        ValueError: If ``sizes`` is empty, or ``names`` is given but its length
            does not match ``sizes``.
    """
    if not sizes:
        raise ValueError("sizes must contain at least one (width, height) tuple")

    if names is not None and len(names) != len(sizes):
        raise ValueError(
            f"names has {len(names)} entries but sizes has {len(sizes)}"
        )

    canvas_width = max(width for width, _ in sizes)
    canvas_height = max(height for _, height in sizes)

    image = svgwrite.Drawing(
        filename,
        size=(canvas_width, canvas_height),
        viewBox=f"0 0 {canvas_width} {canvas_height}",
    )

    for index, (width, height) in enumerate(sizes):
        top_left_y = canvas_height - height
        draw_rectangle(
            image,
            origin=(0, top_left_y),
            length=height,
            width=width,
            name=names[index] if names is not None else None,
            fill=fill,
            stroke=_STROKE_PALETTE[index % len(_STROKE_PALETTE)],
            stroke_width=stroke_width,
        )

    return image


def save_image(image: svgwrite.Drawing, filepath: str | Path) -> Path:
    """Save an SVG image to a specified path.

    Creates any missing parent directories, then writes the drawing to
    ``filepath``. The drawing's own filename is updated to match so that
    subsequent ``image.save()`` calls target the same location.

    Args:
        image: The SVG drawing to save.
        filepath: Destination path for the ``.svg`` file.

    Returns:
        The resolved :class:`~pathlib.Path` the image was written to.
    """
    path = Path(filepath)
    path.parent.mkdir(parents=True, exist_ok=True)

    image.filename = str(path)
    with path.open("w", encoding="utf-8") as stream:
        image.write(stream)

    return path


_NUMBER_PATTERN = re.compile(r"[-+]?\d*\.?\d+")


def _parse_number(value: object) -> float:
    """Parse a number from a value that may carry a unit suffix.

    Handles plain numbers as well as strings like ``"1800 mm"`` or ``"62mm"``
    by extracting the leading numeric portion.

    Args:
        value: The raw cell value.

    Returns:
        The parsed value as a float.

    Raises:
        ValueError: If no number can be extracted from ``value``.
    """
    if isinstance(value, (int, float)):
        return float(value)

    match = _NUMBER_PATTERN.search(str(value))
    if match is None:
        raise ValueError(f"could not parse a number from: {value!r}")
    return float(match.group())


def sizes_from_dataframe(
    frame: pd.DataFrame,
    *,
    width_column: str = "Length",
    height_column: str = "Width",
) -> list[tuple[float, float]]:
    """Extract ``(width, height)`` tuples from a DataFrame.

    Here ``width`` is the horizontal extent and ``height`` the vertical extent.
    For a cut list the sheet's ``Length`` maps to the horizontal extent and
    ``Width`` to the vertical extent. Values may include unit suffixes
    (e.g. ``"1800 mm"``); the numeric portion is extracted automatically.

    Args:
        frame: The source DataFrame.
        width_column: Column feeding the horizontal extent (default ``Length``).
        height_column: Column feeding the vertical extent (default ``Width``).

    Returns:
        A list of ``(width, height)`` float tuples, one per row.

    Raises:
        KeyError: If either column is missing from ``frame``.
    """
    missing = {width_column, height_column} - set(frame.columns)
    if missing:
        raise KeyError(
            f"DataFrame is missing required column(s): {', '.join(sorted(missing))}"
        )

    return [
        (_parse_number(width), _parse_number(height))
        for width, height in zip(frame[width_column], frame[height_column])
    ]


def names_from_dataframe(
    frame: pd.DataFrame,
    *,
    name_column: str = "Name",
) -> list[str]:
    """Extract rectangle names from a DataFrame column.

    Args:
        frame: The source DataFrame.
        name_column: Name of the column holding the names.

    Returns:
        A list of names as strings, one per row.

    Raises:
        KeyError: If ``name_column`` is missing from ``frame``.
    """
    if name_column not in frame.columns:
        raise KeyError(f"DataFrame is missing required column: {name_column}")

    return [str(name) for name in frame[name_column]]


def quantities_from_dataframe(
    frame: pd.DataFrame,
    *,
    quantity_column: str = "Quantity",
) -> list[int]:
    """Extract per-row quantities from a DataFrame column.

    Args:
        frame: The source DataFrame.
        quantity_column: Name of the column holding the quantities.

    Returns:
        A list of quantities as ints, one per row.

    Raises:
        KeyError: If ``quantity_column`` is missing from ``frame``.
        ValueError: If any quantity is negative or not a whole number.
    """
    if quantity_column not in frame.columns:
        raise KeyError(f"DataFrame is missing required column: {quantity_column}")

    quantities: list[int] = []
    for raw in frame[quantity_column]:
        value = _parse_number(raw)
        if not value.is_integer() or value < 0:
            raise ValueError(
                f"quantity must be a non-negative whole number, got: {raw!r}"
            )
        quantities.append(int(value))
    return quantities


@dataclass
class Placement:
    """A single part placed on a sheet.

    Coordinates use a bottom-left origin with y pointing up (matching the
    nesting engine); ``width``/``height`` are the part's dimensions as placed
    (already accounting for any 90 degree rotation).
    """

    name: str
    x: float
    y: float
    width: float
    height: float
    rotated: bool


def _fits_on_sheet(
    width: float,
    height: float,
    sheet_size: tuple[float, float],
    kerf: float,
    rotation: bool,
) -> bool:
    """Return whether a single (kerf-inflated) part fits on one empty sheet."""
    sheet_width, sheet_height = sheet_size
    w = width + kerf
    h = height + kerf
    if w <= sheet_width + 1e-6 and h <= sheet_height + 1e-6:
        return True
    if rotation and h <= sheet_width + 1e-6 and w <= sheet_height + 1e-6:
        return True
    return False


def nest_rectangles(
    sizes: list[tuple[float, float]],
    names: list[str] | None = None,
    *,
    sheet_size: tuple[float, float] = DEFAULT_SHEET_SIZE,
    kerf: float = DEFAULT_KERF,
    rotation: bool = True,
) -> tuple[list[list[Placement]], list[str]]:
    """Nest rectangles into fixed-size sheets using rectpack.

    As many sheets as necessary are opened to fit every part that can fit on a
    sheet at all. Each part is inflated by ``kerf`` before packing so that
    neighbouring parts end up separated by roughly one saw kerf. Only parts that
    are too large for a single sheet (even when rotated) are reported unplaced.

    Args:
        sizes: A list of ``(width, height)`` tuples, one per part.
        names: Optional names parallel to ``sizes``. Defaults to ``rect N``.
        sheet_size: The ``(width, height)`` of a single sheet.
        kerf: Spacing added between parts (and at sheet edges).
        rotation: Whether parts may be rotated 90 degrees to fit.

    Returns:
        A tuple ``(sheets, unplaced)`` where ``sheets`` is a list (one entry per
        sheet used) of :class:`Placement` lists, and ``unplaced`` is a list of
        names that could not be placed because they exceed a single sheet.
    """
    labels = list(names) if names is not None else [f"rect {i}" for i in range(len(sizes))]

    # Parts larger than a whole sheet can never be nested; set them aside so
    # they don't stop the rest from packing.
    unplaced: list[str] = []
    fitting_ids: list[int] = []
    for index, (width, height) in enumerate(sizes):
        if _fits_on_sheet(width, height, sheet_size, kerf, rotation):
            fitting_ids.append(index)
        else:
            unplaced.append(labels[index])

    sheet_width, sheet_height = sheet_size
    sheets: list[list[Placement]] = []

    # Pack with an unlimited supply of sheets. The loop is a safety net: with
    # infinite bins rectpack should place everything in one pass, but if any
    # fitting part is left over we repack it onto further sheets so the
    # multi-sheet guarantee always holds.
    remaining = fitting_ids
    while remaining:
        packer = newPacker(rotation=rotation)
        for index in remaining:
            width, height = sizes[index]
            packer.add_rect(width + kerf, height + kerf, rid=index)
        packer.add_bin(sheet_width, sheet_height, count=float("inf"))
        packer.pack()

        base_sheet = len(sheets)
        placed_ids: set[int] = set()
        for bin_index, x, y, placed_w, placed_h, rid in packer.rect_list():
            sheet_number = base_sheet + bin_index
            while len(sheets) <= sheet_number:
                sheets.append([])

            orig_w, orig_h = sizes[rid]
            part_w = placed_w - kerf
            part_h = placed_h - kerf
            rotated = abs(part_w - orig_w) > 1e-6 and orig_w != orig_h

            sheets[sheet_number].append(
                Placement(
                    name=labels[rid],
                    x=x,
                    y=y,
                    width=part_w,
                    height=part_h,
                    rotated=rotated,
                )
            )
            placed_ids.add(rid)

        leftover = [index for index in remaining if index not in placed_ids]
        # Guard against a pathological no-progress loop.
        if leftover and len(leftover) == len(remaining):
            unplaced.extend(labels[index] for index in leftover)
            break
        remaining = leftover

    return sheets, unplaced


def render_nested_sheets(
    sheets: list[list[Placement]],
    filename: str,
    *,
    sheet_size: tuple[float, float] = DEFAULT_SHEET_SIZE,
    margin: float = 24.0,
    gap: float = 48.0,
    fill: str = "#cfe8ff",
    stroke: str = "black",
    stroke_width: float = 1.5,
    label: bool = True,
) -> svgwrite.Drawing:
    """Render nested sheets into a single SVG, stacked vertically.

    Args:
        sheets: The per-sheet placements from :func:`nest_rectangles`.
        filename: Target filename for the returned drawing.
        sheet_size: The ``(width, height)`` of a single sheet.
        margin: Outer margin around the sheets.
        gap: Vertical space between stacked sheets (room for labels).
        fill: Fill color for placed parts.
        stroke: Outline color for parts and sheet borders.
        stroke_width: Outline thickness.
        label: Whether to draw each part's name centred on it.

    Returns:
        The populated :class:`svgwrite.Drawing`.
    """
    sheet_width, sheet_height = sheet_size
    count = max(len(sheets), 1)
    canvas_width = sheet_width + 2 * margin
    canvas_height = margin + count * (sheet_height + gap)

    image = svgwrite.Drawing(
        filename,
        size=(canvas_width, canvas_height),
        viewBox=f"0 0 {canvas_width} {canvas_height}",
    )

    for sheet_index, placements in enumerate(sheets):
        origin_x = margin
        origin_y = margin + sheet_index * (sheet_height + gap) + (gap - margin)

        image.add(
            image.text(
                f"Sheet {sheet_index + 1} ({len(placements)} parts)",
                insert=(origin_x, origin_y - 8),
                font_size=22,
                font_family="sans-serif",
            )
        )
        image.add(
            image.rect(
                insert=(origin_x, origin_y),
                size=(sheet_width, sheet_height),
                fill="white",
                stroke=stroke,
                stroke_width=stroke_width,
            )
        )

        for part in placements:
            # Convert bottom-left/y-up sheet coords to SVG top-left/y-down.
            svg_x = origin_x + part.x
            svg_y = origin_y + (sheet_height - (part.y + part.height))

            rect = image.rect(
                insert=(svg_x, svg_y),
                size=(part.width, part.height),
                fill=fill,
                stroke=stroke,
                stroke_width=stroke_width,
            )
            rect.set_desc(title=part.name)
            image.add(rect)

            if label:
                font_size = max(8.0, min(part.width, part.height) * 0.3)
                font_size = min(font_size, 40.0)
                image.add(
                    image.text(
                        part.name,
                        insert=(svg_x + part.width / 2, svg_y + part.height / 2),
                        text_anchor="middle",
                        dominant_baseline="central",
                        font_size=font_size,
                        font_family="sans-serif",
                    )
                )

    return image


def _label_font_size(width: float, height: float) -> float:
    """Choose a label font size that fits within the smaller part dimension."""
    return min(max(8.0, min(width, height) * 0.3), 40.0)


def render_nested_sheets_dxf(
    sheets: list[list[Placement]],
    filepath: str | Path,
    *,
    sheet_size: tuple[float, float] = DEFAULT_SHEET_SIZE,
    gap: float = 100.0,
    label: bool = True,
) -> Path:
    """Render nested sheets to a DXF file (parts as closed polylines).

    Sheets are stacked along the Y axis in a single modelspace, each on its own
    outline. Parts and labels are placed on dedicated layers. DXF uses a
    bottom-left origin with Y pointing up, matching :class:`Placement`.

    Args:
        sheets: The per-sheet placements from :func:`nest_rectangles`.
        filepath: Destination ``.dxf`` path.
        sheet_size: The ``(width, height)`` of a single sheet.
        gap: Vertical space between stacked sheets.
        label: Whether to write each part's name at its centre.

    Returns:
        The :class:`~pathlib.Path` written.
    """
    import ezdxf
    from ezdxf.enums import TextEntityAlignment

    sheet_width, sheet_height = sheet_size
    doc = ezdxf.new()
    doc.units = ezdxf.units.MM
    doc.layers.add("SHEET", color=5)
    doc.layers.add("PARTS", color=3)
    doc.layers.add("LABELS", color=7)
    msp = doc.modelspace()

    def _rect(x: float, y: float, w: float, h: float, layer: str) -> None:
        msp.add_lwpolyline(
            [(x, y), (x + w, y), (x + w, y + h), (x, y + h)],
            close=True,
            dxfattribs={"layer": layer},
        )

    for sheet_index, placements in enumerate(sheets):
        origin_y = sheet_index * (sheet_height + gap)
        _rect(0.0, origin_y, sheet_width, sheet_height, "SHEET")

        if label:
            title = msp.add_text(
                f"Sheet {sheet_index + 1} ({len(placements)} parts)",
                height=max(20.0, sheet_height * 0.01),
                dxfattribs={"layer": "LABELS"},
            )
            title.set_placement((0.0, origin_y + sheet_height + 12.0))

        for part in placements:
            px = part.x
            py = origin_y + part.y
            _rect(px, py, part.width, part.height, "PARTS")

            if label:
                text = msp.add_text(
                    part.name,
                    height=_label_font_size(part.width, part.height),
                    dxfattribs={"layer": "LABELS"},
                )
                text.set_placement(
                    (px + part.width / 2, py + part.height / 2),
                    align=TextEntityAlignment.MIDDLE_CENTER,
                )

    path = Path(filepath)
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.saveas(str(path))
    return path


def render_nested_sheets_pdf(
    sheets: list[list[Placement]],
    filepath: str | Path,
    *,
    sheet_size: tuple[float, float] = DEFAULT_SHEET_SIZE,
    label: bool = True,
) -> Path:
    """Render nested sheets to a PDF, one true-scale page per sheet.

    Each page is sized to the sheet (interpreting part units as millimetres).
    ReportLab uses a bottom-left origin with Y pointing up, matching
    :class:`Placement`.

    Args:
        sheets: The per-sheet placements from :func:`nest_rectangles`.
        filepath: Destination ``.pdf`` path.
        sheet_size: The ``(width, height)`` of a single sheet in millimetres.
        label: Whether to write each part's name at its centre.

    Returns:
        The :class:`~pathlib.Path` written.
    """
    from reportlab.lib.units import mm
    from reportlab.pdfgen import canvas

    sheet_width, sheet_height = sheet_size
    path = Path(filepath)
    path.parent.mkdir(parents=True, exist_ok=True)

    pdf = canvas.Canvas(str(path), pagesize=(sheet_width * mm, sheet_height * mm))

    for sheet_index, placements in enumerate(sheets or [[]]):
        pdf.setLineWidth(1)
        pdf.setStrokeColorRGB(0, 0, 0)
        pdf.rect(0, 0, sheet_width * mm, sheet_height * mm, fill=0, stroke=1)

        pdf.setFillColorRGB(0, 0, 0)
        pdf.setFont("Helvetica", 10)
        pdf.drawString(
            3 * mm,
            (sheet_height - 8) * mm,
            f"Sheet {sheet_index + 1} ({len(placements)} parts)",
        )

        for part in placements:
            pdf.setFillColorRGB(*_PART_FILL_RGB)
            pdf.rect(
                part.x * mm,
                part.y * mm,
                part.width * mm,
                part.height * mm,
                fill=1,
                stroke=1,
            )
            if label:
                font_size = _label_font_size(part.width, part.height)
                pdf.setFillColorRGB(0, 0, 0)
                pdf.setFont("Helvetica", font_size * mm)
                pdf.drawCentredString(
                    (part.x + part.width / 2) * mm,
                    (part.y + part.height / 2) * mm - font_size * mm * 0.35,
                    part.name,
                )

        pdf.showPage()

    pdf.save()
    return path


def export_sheets(
    sheets: list[list[Placement]],
    filepath: str | Path,
    output_format: str,
    *,
    sheet_size: tuple[float, float] = DEFAULT_SHEET_SIZE,
    label: bool = True,
) -> Path:
    """Write nested sheets to ``filepath`` in the requested format.

    Args:
        sheets: The per-sheet placements from :func:`nest_rectangles`.
        filepath: Destination path (extension should match ``output_format``).
        output_format: One of :data:`SUPPORTED_FORMATS` (``dxf``/``pdf``/``svg``).
        sheet_size: The ``(width, height)`` of a single sheet.
        label: Whether to draw each part's name.

    Returns:
        The :class:`~pathlib.Path` written.

    Raises:
        ValueError: If ``output_format`` is not supported.
    """
    fmt = output_format.lower()
    if fmt == "svg":
        image = render_nested_sheets(
            sheets, str(filepath), sheet_size=sheet_size, label=label
        )
        return save_image(image, filepath)
    if fmt == "dxf":
        return render_nested_sheets_dxf(
            sheets, filepath, sheet_size=sheet_size, label=label
        )
    if fmt == "pdf":
        return render_nested_sheets_pdf(
            sheets, filepath, sheet_size=sheet_size, label=label
        )
    raise ValueError(
        f"unsupported format {output_format!r}; choose from {', '.join(SUPPORTED_FORMATS)}"
    )


def build_sheets_from_dataframe(
    frame: pd.DataFrame,
    *,
    width_column: str = "Length",
    height_column: str = "Width",
    name_column: str | None = "Name",
    quantity_column: str | None = "Quantity",
    sheet_size: tuple[float, float] = DEFAULT_SHEET_SIZE,
    kerf: float = DEFAULT_KERF,
    rotation: bool = True,
) -> tuple[list[list[Placement]], list[str]]:
    """Nest the rows of a DataFrame into sheets.

    Extracts sizes (and optional names), repeats each row by its quantity, and
    nests the parts into ``sheet_size`` sheets.

    Args:
        frame: The source DataFrame.
        width_column: Name of the width column.
        height_column: Name of the height column.
        name_column: Name column, or ``None`` to skip names.
        quantity_column: Quantity column, or ``None`` to draw one per row.
        sheet_size: The ``(width, height)`` of a single sheet.
        kerf: Spacing added between parts.
        rotation: Whether parts may be rotated 90 degrees to fit.

    Returns:
        A tuple ``(sheets, unplaced)`` from :func:`nest_rectangles`.
    """
    sizes = sizes_from_dataframe(
        frame, width_column=width_column, height_column=height_column
    )
    names = (
        names_from_dataframe(frame, name_column=name_column)
        if name_column is not None
        else None
    )

    if quantity_column is not None:
        quantities = quantities_from_dataframe(
            frame, quantity_column=quantity_column
        )
        sizes = [size for size, qty in zip(sizes, quantities) for _ in range(qty)]
        if names is not None:
            names = [name for name, qty in zip(names, quantities) for _ in range(qty)]

    return nest_rectangles(
        sizes,
        names,
        sheet_size=sheet_size,
        kerf=kerf,
        rotation=rotation,
    )


def _slugify(value: str) -> str:
    """Turn an arbitrary label into a filesystem-safe filename stem."""
    slug = re.sub(r"[^\w.-]+", "_", value.strip())
    return slug.strip("._") or "unnamed"


def run_pipeline(
    input_path: str | Path,
    output_dir: str | Path,
    *,
    sheet_name: str | int = 0,
    material_column: str = "Material",
    width_column: str = "Length",
    height_column: str = "Width",
    name_column: str | None = "Name",
    quantity_column: str | None = "Quantity",
    sheet_size: tuple[float, float] = DEFAULT_SHEET_SIZE,
    kerf: float = DEFAULT_KERF,
    rotation: bool = True,
    output_format: str = DEFAULT_FORMAT,
) -> dict[str, Path]:
    """Run the full pipeline, nesting parts into sheets, one file per material.

    Steps:
        1. Read ``sheet_name`` from the Excel file at ``input_path``.
        2. Split the rows by their ``material_column`` value.
        3. For each material, expand rows by quantity, nest the parts into
           ``sheet_size`` sheets (with ``kerf`` spacing and optional rotation),
           and export the result to ``output_dir`` in ``output_format``.

    Args:
        input_path: Path to the source Excel file.
        output_dir: Directory to write the per-material files into.
        sheet_name: Sheet to read (name or zero-based index).
        material_column: Name of the column to group rows by.
        width_column: Name of the width column in the sheet.
        height_column: Name of the height column in the sheet.
        name_column: Name of the column holding rectangle names. Pass ``None``
            to skip attaching names.
        quantity_column: Name of the column holding per-row quantities; each
            rectangle is drawn that many times. Pass ``None`` to draw one of
            each row.
        sheet_size: The ``(width, height)`` of a single sheet in the same units
            as the part dimensions.
        kerf: Spacing added between nested parts.
        rotation: Whether parts may be rotated 90 degrees to fit.
        output_format: Output format, one of :data:`SUPPORTED_FORMATS`.

    Returns:
        A mapping of material value to the :class:`~pathlib.Path` written.

    Raises:
        KeyError: If ``material_column`` is missing from the sheet.
        ValueError: If ``output_format`` is not supported.
    """
    fmt = output_format.lower()
    if fmt not in SUPPORTED_FORMATS:
        raise ValueError(
            f"unsupported format {output_format!r}; "
            f"choose from {', '.join(SUPPORTED_FORMATS)}"
        )

    frame = read_excel_sheet(input_path, sheet_name=sheet_name)
    if material_column not in frame.columns:
        raise KeyError(f"DataFrame is missing required column: {material_column}")

    output_root = Path(output_dir)
    outputs: dict[str, Path] = {}

    for material, group in frame.groupby(material_column, sort=False):
        material_label = str(material)
        filepath = output_root / f"{_slugify(material_label)}.{fmt}"
        sheets, unplaced = build_sheets_from_dataframe(
            group,
            width_column=width_column,
            height_column=height_column,
            name_column=name_column,
            quantity_column=quantity_column,
            sheet_size=sheet_size,
            kerf=kerf,
            rotation=rotation,
        )
        outputs[material_label] = export_sheets(
            sheets, filepath, fmt, sheet_size=sheet_size
        )

        if unplaced:
            print(
                f"warning: {len(unplaced)} part(s) too large to fit a sheet for "
                f"'{material_label}': {', '.join(unplaced)}",
                file=sys.stderr,
            )

    return outputs


def main() -> None:
    parser = argparse.ArgumentParser(
        description=(
            "Read a cut list from an Excel sheet and nest the parts into "
            "sheets (default 4x8 ft), writing one file per material "
            "as DXF, PDF, or SVG."
        )
    )
    parser.add_argument("input", help="Path to the source Excel file (.xlsx/.xls).")
    parser.add_argument(
        "output",
        help="Destination directory for the per-material output files.",
    )
    parser.add_argument(
        "--format",
        choices=SUPPORTED_FORMATS,
        default=DEFAULT_FORMAT,
        help=f"Output format (default: '{DEFAULT_FORMAT}').",
    )
    parser.add_argument(
        "--sheet",
        default=0,
        help="Sheet name or zero-based index to read (default: first sheet).",
    )
    parser.add_argument(
        "--material-column",
        default="Material",
        help="Name of the column to group rows by (default: 'Material').",
    )
    parser.add_argument(
        "--width-column",
        default="Length",
        help="Column feeding the horizontal extent (default: 'Length').",
    )
    parser.add_argument(
        "--height-column",
        default="Width",
        help="Column feeding the vertical extent (default: 'Width').",
    )
    parser.add_argument(
        "--name-column",
        default="Name",
        help="Name of the column holding rectangle names (default: 'Name').",
    )
    parser.add_argument(
        "--no-names",
        action="store_true",
        help="Skip attaching names even if a name column is present.",
    )
    parser.add_argument(
        "--quantity-column",
        default="Quantity",
        help="Name of the quantity column (default: 'Quantity').",
    )
    parser.add_argument(
        "--no-quantity",
        action="store_true",
        help="Ignore quantities and draw one rectangle per row.",
    )
    parser.add_argument(
        "--sheet-width",
        type=float,
        default=DEFAULT_SHEET_SIZE[0],
        help=(
            "Sheet width in the part units, mm "
            f"(default: {DEFAULT_SHEET_SIZE[0]:.1f} = 4 ft)."
        ),
    )
    parser.add_argument(
        "--sheet-height",
        type=float,
        default=DEFAULT_SHEET_SIZE[1],
        help=(
            "Sheet height in the part units, mm "
            f"(default: {DEFAULT_SHEET_SIZE[1]:.1f} = 8 ft)."
        ),
    )
    parser.add_argument(
        "--kerf",
        type=float,
        default=DEFAULT_KERF,
        help=f"Spacing between nested parts (default: {DEFAULT_KERF}).",
    )
    parser.add_argument(
        "--no-rotation",
        action="store_true",
        help="Disable 90 degree rotation of parts while nesting.",
    )
    args = parser.parse_args()

    # argparse gives us the sheet as a string; use it as an index when numeric.
    sheet: str | int = int(args.sheet) if str(args.sheet).isdigit() else args.sheet

    outputs = run_pipeline(
        args.input,
        args.output,
        sheet_name=sheet,
        material_column=args.material_column,
        width_column=args.width_column,
        height_column=args.height_column,
        name_column=None if args.no_names else args.name_column,
        quantity_column=None if args.no_quantity else args.quantity_column,
        sheet_size=(args.sheet_width, args.sheet_height),
        kerf=args.kerf,
        rotation=not args.no_rotation,
        output_format=args.format,
    )
    print(f"Saved {len(outputs)} {args.format.upper()} file(s):")
    for material, path in outputs.items():
        print(f"  {material}: {path}")


if __name__ == "__main__":
    main()
