"""
Rebuild what a reader sees in a Word table from its positions on the page.

Files converted from PDF keep the look of a table, not its cells: two columns
typed in one cell with tabs, labels stacked in one merged cell, or one cell
cut into several rows. Indents, tab stops, spacing and lines still tell the
pieces apart. Lengths are in twips (1/20 point).
"""

from copy import deepcopy
from io import BytesIO
import re
import unicodedata

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image

# Times New Roman, characters 32 to 126, in 1/1000 of the font size
CHAR_WIDTHS = (
    250, 333, 408, 500, 500, 833, 778, 180, 333, 333, 500, 564, 250, 333, 250,
    278, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 278, 278, 564, 564,
    564, 444, 921, 722, 667, 667, 722, 611, 556, 722, 722, 333, 389, 722, 611,
    889, 722, 722, 556, 722, 667, 556, 611, 722, 722, 944, 722, 722, 611, 333,
    278, 333, 469, 500, 333, 444, 500, 444, 500, 444, 333, 500, 500, 278, 278,
    500, 278, 778, 500, 500, 500, 500, 333, 389, 278, 500, 500, 722, 500, 500,
    444, 480, 200, 480, 541,
)
OTHER_WIDTHS = {"ơ": 529, "ư": 542, "Ư": 776, "đ": 500, "Đ": 722}

CHECKED, UNCHECKED = "☑", "☐"


def char_width(char: str) -> int:
    letter = unicodedata.normalize("NFD", char)

    for name, width in OTHER_WIDTHS.items():
        if letter.startswith(unicodedata.normalize("NFD", name)):
            return width

    index = ord(letter[0]) - 32

    return CHAR_WIDTHS[index] if 0 <= index < len(CHAR_WIDTHS) else 500


def read_number(element, path: str, name: str, default: int = 0) -> int:
    """Read a number such as <w:ind w:left="374"/> below an element."""

    for tag in path.split("/"):
        element = None if element is None else element.find(qn(f"w:{tag}"))

    value = None if element is None else element.get(qn(f"w:{name}"))

    return int(float(value)) if value else default


def read_number_text(element, path: str, name: str) -> str:
    """Read a text value below an element, "" when it is missing."""

    for tag in path.split("/"):
        element = None if element is None else element.find(qn(f"w:{tag}"))

    return "" if element is None else element.get(qn(f"w:{name}"), "")


def get_tab_stops(paragraph):
    return sorted(
        int(float(tab.get(qn("w:pos"))))
        for tab in paragraph.iterfind(f"{qn('w:pPr')}/{qn('w:tabs')}/{qn('w:tab')}")
        if tab.get(qn("w:val")) != "clear"
    )


def is_bold(paragraph) -> bool:
    runs = [
        run
        for run in paragraph.iter(qn("w:r"))
        if "".join(t.text or "" for t in run.iter(qn("w:t"))).strip()
    ]

    return bool(runs) and all(
        run.find(f"{qn('w:rPr')}/{qn('w:b')}") is not None for run in runs
    )


def get_lines(paragraph, cell_width: int, right_column: int = 0):
    """
    Break a paragraph into its printed lines.

    Return (position, text) pairs. A tab that moves into the right column
    also starts a new piece, placed at that column.
    """

    properties = paragraph.find(qn("w:pPr"))
    left = read_number(properties, "ind", "left")
    limit = cell_width - read_number(properties, "ind", "right")
    stops = get_tab_stops(paragraph)
    hanging = read_number(properties, "ind", "hanging")

    # A list can keep its indent elsewhere, its text still starts at a tab
    if hanging > left:
        left = next((stop for stop in stops if stop >= hanging), hanging)

    position = left - hanging
    position += read_number(properties, "ind", "firstLine")

    pieces = [[position, ""]]
    word, word_width, space_width = "", 0, 0
    # Where typed spaces, not a tab, reached the right column
    spaces_end = None

    def add_word():
        nonlocal position, word, word_width, space_width

        # The marker of an item hangs before the text of the right column
        if word == "-" and spaces_end == position:
            position -= 220

        # The left text filled its column, so spaces were typed, not a tab
        if (
            word == " -"
            and pieces[-1][1].endswith(" ")
            and pieces[-1][0] < right_column * 0.9 < position
        ):
            pieces.append([right_column, ""])
            position = right_column
        # The space before a word can hang over the edge, the word cannot
        elif position + word_width > limit and pieces[-1][1].strip():
            pieces.append([left, ""])
            position = left - space_width
            word = word.lstrip()

        pieces[-1][1] += word
        position += word_width
        word, word_width, space_width = "", 0, 0

    def add_tab():
        nonlocal position
        add_word()
        following = [stop for stop in stops if stop > position]
        target = following[0] if following else position

        if pieces[-1][0] < right_column <= target:
            pieces.append([target, ""])
        elif pieces[-1][1]:
            pieces[-1][1] += " "

        position = max(position, target)

    for run in paragraph.iter(qn("w:r")):
        size = read_number(run, "rPr/sz", "val", 22) / 2
        spacing = read_number(run, "rPr/spacing", "val")

        for node in run:
            if node.tag == qn("w:tab"):
                add_tab()
            elif node.tag == qn("w:br"):
                add_word()
                pieces.append([left, ""])
                position = left
            elif node.tag == qn("w:t"):
                # Several spaces typed instead of a tab
                parts = re.split(r" {3,}", node.text or "")

                for index, part in enumerate(parts):
                    if index:
                        end = position + word_width

                        if (
                            pieces[-1][0] < right_column
                            and end > right_column * 0.8
                        ):
                            add_word()
                            position = max(stops[-1:] + [right_column])
                            pieces.append([position, ""])
                            spaces_end = position
                        else:
                            part = f" {part}"

                    for char in part:
                        if char == " ":
                            add_word()

                        word += char
                        width = char_width(char) * size / 50 + spacing
                        word_width += width
                        space_width += width if char == " " else 0

    add_word()

    return [(start, " ".join(text.split())) for start, text in pieces]


def get_cell_width(cell) -> int:
    width = read_number(cell, "tcPr/tcW", "w")

    if read_number_text(cell, "tcPr/tcW", "type") not in ("pct", "auto"):
        return width

    # A share of the table: the grid has the length
    row = cell.getparent()
    grid = [
        int(column.get(qn("w:w"), 0))
        for column in row.getparent().iterfind(
            f"{qn('w:tblGrid')}/{qn('w:gridCol')}"
        )
    ]
    start = read_number(row, "trPr/gridBefore", "val")

    for other in row.iterchildren(qn("w:tc")):
        end = start + read_number(other, "tcPr/gridSpan", "val", 1)

        if other is cell:
            break

        start = end

    return sum(grid[start:end]) or width


def find_right_column(cell) -> int:
    """
    Find where a second column, typed with tabs, starts in a cell.

    Return 0 when the cell has one column.
    """

    width = get_cell_width(cell)

    for paragraph in cell.iterchildren(qn("w:p")):
        stops = [
            stop for stop in get_tab_stops(paragraph) if stop > width * 0.4
        ]

        if not stops:
            continue

        pieces = get_lines(paragraph, width, stops[0])

        if any(
            start >= stops[0] and text.startswith("- ") and before
            for (_, before), (start, text) in zip(pieces, pieces[1:])
        ):
            return stops[0]

    return 0


def find_column_title(doc) -> str:
    """
    Find the name of the right column of two columns typed in one cell.

    A table that goes on over a page has no names, but the same layout has
    them elsewhere. Return "" when the document uses different names.
    """

    titles = set()

    for cell in doc.element.body.iter(qn("w:tc")):
        for paragraph in cell.iterchildren(qn("w:p")):
            if not paragraph.text.strip():
                continue

            left, _, right = paragraph.text.strip().partition("\t")

            if left.isupper() and right.isupper() and find_right_column(cell):
                titles.add(" ".join(right.split()))

            break

    return titles.pop() if len(titles) == 1 else ""


def get_two_column_lines(cell, right_column: int, default_title: str = ""):
    """Write each row of two columns typed in one cell as one line."""

    width = get_cell_width(cell)
    # Titles can be placed slightly before the text of their column
    edge = right_column * 0.95
    items = []
    # The last item with a text in the right column
    product = None

    for paragraph in cell.iterchildren(qn("w:p")):
        columns = ([], [])

        for start, text in get_lines(paragraph, width, edge):
            if text:
                columns[start >= edge].append(text)

        if not any(columns):
            continue

        left, right = map(" ".join, columns)
        bold = is_bold(paragraph) or bool(re.match(r"\d+\.", left))
        starts_left = bool(left) and (
            paragraph.find(f"{qn('w:pPr')}/{qn('w:numPr')}") is not None
            or bool(re.match(r"-|\d+\.", left))
            or (read_number(paragraph, "pPr/ind", "hanging") > 0
                and left[0].isupper())
        )

        # The product of a task above goes on next to a task below: they
        # share one merged cell
        if product and right and not bold and right[0].islower() and (
            starts_left or product is not items[-1]
        ):
            product["right"] += f" {right}"
            product["is_shared"] = True
            right = ""

        if (
            items
            and items[-1]["bold"] == bold
            and not starts_left
            and not (bold and left and (left.isupper() or items[-1]["right"]))
        ):
            item = items[-1]
        else:
            item = {"bold": bold, "left": "", "right": "", "is_shared": False}
            items.append(item)

        item["left"] = f"{item['left']} {left}".strip()

        if right.startswith("- ") and item["right"]:
            right = "; " + right[2:]
            item["right"] = item["right"].rstrip(" ;") + right
        else:
            item["right"] = f"{item['right']} {right}".strip()

        if bold:
            product = None
        elif right:
            product = item

    shared = ""

    for item in items:
        if item["bold"] or item["right"]:
            shared = item["right"] if item["is_shared"] else ""
        else:
            item["right"] = shared

    has_title = any(item["bold"] and item["right"].isupper() for item in items)
    title = f"{default_title}: " if default_title and not has_title else ""
    lines = []

    for item in items:
        left = item["left"]
        right = item["right"].removeprefix("-").strip()

        if item["bold"]:
            if right.isupper() and not title:
                title = f"{right}: "
                lines.append(" | ".join(filter(None, [left, right])))
            else:
                lines.append(" | ".join(filter(
                    None, [left and f"**{left}**", right and f"{title}{right}"]
                )))

            continue

        if left and not re.match(r"-|\d+\.", left):
            left = f"- {left}"

        lines.append(
            " | ".join(filter(None, [left, right and f"{title}{right}"]))
        )

    return lines


def join_wrapped_label(paragraph, cell_width: int) -> str:
    """
    Join a label that goes on in the line below, left of its value.

    "Major or : Finance <wrap> equivalent <tab> Law" becomes
    "Major or equivalent : Finance, Law". Return "" for another paragraph.
    """

    stops = get_tab_stops(paragraph)

    if not stops:
        return ""

    pieces = [
        (start < stops[0], text)
        for start, text in get_lines(paragraph, cell_width, stops[0])
        if text
    ]
    wrapped = [i for i, (is_left, _) in enumerate(pieces) if i and is_left]

    if len(wrapped) != 1 or wrapped[0] == len(pieces) - 1:
        return ""

    index = wrapped[0]
    label, _, value = pieces[0][1].partition(" : ")
    rest = pieces[index][1]
    value = " ".join([value, *(text for _, text in pieces[1:index])])
    below = " ".join(text for _, text in pieces[index + 1:])

    if not value.strip() or " : " not in pieces[0][1] or not rest[0].islower():
        return ""

    # The lines of a list: the comma was lost with the line break
    comma = "," if " ," in value and not below.startswith(",") else ""

    return f"{label} {rest} : {value}{comma} {below}"


def lower_shifted_cells(table_element):
    """
    Move the text of a merged cell to the row it is printed next to.

    Only for a field row over two rows, when blank lines push the text of
    the merged cell below the first row. The table is changed in place.
    """

    rows = table_element.findall(qn("w:tr"))

    for row, below in zip(rows, rows[1:]):
        cells = row.findall(qn("w:tc"))
        cells_below = below.findall(qn("w:tc"))

        if not cells or not cells_below or ":" not in "".join(
            t.text or "" for t in cells[0].iter(qn("w:t"))
        ):
            continue

        cell, other = cells[-1], cells_below[-1]
        merges = [
            c.find(f"{qn('w:tcPr')}/{qn('w:vMerge')}") for c in (cell, other)
        ]
        paragraphs = cell.findall(qn("w:p"))

        if (
            any(merge is None for merge in merges)
            or merges[0].get(qn("w:val")) != "restart"
            or merges[1].get(qn("w:val")) == "restart"
            or paragraphs[0].find(qn("w:r")) is not None
        ):
            continue

        height = 0

        for paragraph in paragraphs:
            height += read_number(paragraph, "pPr/spacing", "before")

            if paragraph.find(qn("w:r")) is not None:
                break

            height += 230

        if height < read_number(row, "trPr/trHeight", "val", 10**6):
            continue

        for paragraph in other.findall(qn("w:p")):
            other.remove(paragraph)

        other.extend(paragraphs)
        cell.append(OxmlElement("w:p"))

        for merge in merges:
            merge.getparent().remove(merge)


def split_tabbed_columns(table_element, is_label):
    """
    Split a column whose header cell holds two names separated by a tab.

    The text of the cells below goes to the column it is printed under.
    Return a changed copy, or the same table when there is no such header.
    """

    rows = table_element.findall(qn("w:tr"))
    header = rows[0].findall(qn("w:tc")) if rows else []

    def get_columns(cell, edge):
        """Return the paragraphs of a cell for the left and right column."""

        width = get_cell_width(cell)
        columns = ([], [])

        for paragraph in cell.findall(qn("w:p")):
            lines = [x for x in get_lines(paragraph, width, edge) if x[1]]
            align = read_number_text(paragraph, "pPr/jc", "val")

            if align == "center" and lines:
                start, text = lines[0]
                size = max(
                    read_number(run, "rPr/sz", "val", 22)
                    for run in paragraph.iter(qn("w:r"))
                )
                right = read_number(paragraph, "pPr/ind", "right")
                used = sum(map(char_width, text)) * size / 100
                start += max(0, (width - right - start - used) / 2)
                lines[0] = (start, text)

            for index in (0, 1):
                text = " ".join(
                    text for start, text in lines if (start >= edge) == index
                )

                if text:
                    piece = OxmlElement("w:p")
                    piece.add_r().text = text
                    columns[index].append(piece)

        return columns

    if len(header) < 3:
        return table_element

    column = 0

    for cell in header:
        span = read_number(cell, "tcPr/gridSpan", "val", 1)
        paragraphs = cell.findall(qn("w:p"))
        stops = get_tab_stops(paragraphs[0])

        if span <= 2 and stops and "\t" in paragraphs[0].text.strip():
            edge = stops[0] * 0.9
            names = [
                " ".join(paragraph.text for paragraph in paragraphs)
                for paragraphs in get_columns(cell, edge)
            ]

            if all(map(is_label, names)):
                break

        column += span
    else:
        return table_element

    table_element = deepcopy(table_element)

    if span == 1:
        grid = table_element.find(qn("w:tblGrid"))
        old = grid.findall(qn("w:gridCol"))[column]
        new = deepcopy(old)
        total = int(old.get(qn("w:w"), 0))
        old.set(qn("w:w"), str(round(stops[0])))
        new.set(qn("w:w"), str(max(1, total - round(stops[0]))))
        old.addnext(new)

    for row in table_element.findall(qn("w:tr")):
        start = read_number(row, "trPr/gridBefore", "val")

        for cell in row.findall(qn("w:tc")):
            width = read_number(cell, "tcPr/gridSpan", "val", 1)

            if start == column and width == span:
                columns = get_columns(cell, edge)

                for paragraph in cell.findall(qn("w:p")):
                    cell.remove(paragraph)

                cell.grid_span = 1
                other = deepcopy(cell)
                cell.addnext(other)

                for part, pieces in zip((cell, other), columns):
                    part.extend(pieces or [OxmlElement("w:p")])
            elif span == 1 and start <= column < start + width:
                cell.grid_span = width + 1

            start += width

    return table_element


def get_stacked_fields(rows):
    """
    Match labels stacked in merged cells with the values next to them.

    rows are the w:tr elements of the merged area. Labels and values that
    are printed at the same height belong together. Return one list of cell
    texts per label of the first column, or None when the area is different.
    """

    top = 0
    columns = {}

    for row in rows:
        start = read_number(row, "trPr/gridBefore", "val")

        for cell in row.iterchildren(qn("w:tc")):
            column, start = start, start + read_number(
                cell, "tcPr/gridSpan", "val", 1
            )
            merge = cell.find(f"{qn('w:tcPr')}/{qn('w:vMerge')}")

            if merge is not None and merge.get(qn("w:val")) != "restart":
                continue

            y = top

            for paragraph in cell.iterchildren(qn("w:p")):
                y += read_number(paragraph, "pPr/spacing", "before")
                size = max(
                    (
                        read_number(run, "rPr/sz", "val", 22)
                        for run in paragraph.iter(qn("w:r"))
                    ),
                    default=20,
                )
                height = size * 11.5
                spacing = paragraph.find(f"{qn('w:pPr')}/{qn('w:spacing')}")
                line = read_number(paragraph, "pPr/spacing", "line", 240)

                if spacing is not None and spacing.get(
                    qn("w:lineRule"), "auto"
                ) == "auto":
                    height *= line / 240
                elif spacing is not None:
                    height = line

                for _, text in get_lines(paragraph, get_cell_width(cell)):
                    if text:
                        columns.setdefault(column, []).append((y, text))

                    y += height

        top += read_number(row, "trPr/trHeight", "val")

    texts = [columns[column] for column in sorted(columns)]
    groups = []

    for index, lines in enumerate(texts):
        if all(text == ":" for _, text in lines):
            continue

        colons = sum(text.endswith(":") or " : " in text for _, text in lines)
        has_colon_cell = index + 1 < len(texts) and len(
            texts[index + 1]
        ) > 1 and all(text == ":" for _, text in texts[index + 1])

        if colons < 2 and not has_colon_cell:
            if not groups:
                return None

            groups[-1][1].extend(lines)
            continue

        labels = []

        for y, text in lines:
            text = re.sub(r"\s*:\s*", " ", text).strip()

            if labels and text[:1].islower():
                labels[-1][1] += f" {text}"
            else:
                labels.append([y, text])

        groups.append((labels, []))

    if not groups:
        return None

    output = [[y, []] for y, _ in groups[0][0]]

    for labels, lines in groups:
        values = [""] * len(labels)

        for y, text in sorted(lines, key=lambda line: line[0]):
            # Half a line of tolerance
            index = max(
                (i for i, (start, _) in enumerate(labels) if start <= y + 115),
                default=0,
            )
            values[index] = f"{values[index]} {text}".strip()

        for (y, label), value in zip(labels, values):
            row = min(output, key=lambda row: abs(row[0] - y))
            row[1].extend([f"{label}:", value])

    return [cells for _, cells in output]


def join_cut_cells(table_element, has_line, is_label, continues_text):
    """
    Merge the pieces of cells cut into several rows, in a copy of the table.

    Pieces have no line between them. This is only safe below a clear row of
    column names, and when the row cannot be a record of its own: its other
    cells go on from the row above, or its text continues the text above.
    """

    table_element = deepcopy(table_element)
    rows = table_element.findall(qn("w:tr"))

    def read(cell):
        return " ".join(
            "".join(t.text or "" for t in cell.iter(qn("w:t"))).split()
        )

    def merge_value(cell):
        merge = cell.find(f"{qn('w:tcPr')}/{qn('w:vMerge')}")

        return None if merge is None else merge.get(qn("w:val"), "continue")

    def set_merge(cell, value):
        properties = cell.get_or_add_tcPr()
        merge = properties.find(qn("w:vMerge"))

        if merge is None:
            merge = properties._add_vMerge()

        merge.set(qn("w:val"), value)

    header = [read(cell) for cell in rows[0].iterchildren(qn("w:tc"))] if rows else []

    if len(header) < 3 or not all(map(is_label, header)):
        return table_element

    above = {}

    for index, row in enumerate(rows):
        column = read_number(row, "trPr/gridBefore", "val")
        cells = []

        for cell in row.iterchildren(qn("w:tc")):
            span = read_number(cell, "tcPr/gridSpan", "val", 1)
            cells.append(((column, span), cell))
            column += span

        new = [
            (key, cell) for key, cell in cells
            if merge_value(cell) != "continue"
        ]
        # (cell printed just above, first piece of that cell)
        below_open = [
            (key, cell) for key, cell in new
            if key in above
            and not has_line(above[key][0], "bottom")
            and not has_line(cell, "top")
        ]
        pieces = []

        # Row 1 follows the column names, so it always starts a record
        if index >= 2:
            filled = [(key, cell) for key, cell in new if read(cell)]
            goes_on = [
                key for key, cell in cells
                if merge_value(cell) == "continue"
                and key in above and read(above[key][1])
            ]
            pairs = [
                (read(above[key][1]), read(cell))
                for key, cell in filled if key in above
            ]

            if len(goes_on) * 2 >= len(cells):
                pieces = below_open
            elif (
                filled
                and len(below_open) == len(new)
                and all(before for before, _ in pairs)
                and any(continues_text(*pair) for pair in pairs)
                and (
                    len(filled) < len(new)
                    or all(continues_text(*pair) for pair in pairs)
                )
            ):
                pieces = below_open

        current = {}
        piece_ids = {id(cell) for _, cell in pieces}

        for key, cell in cells:
            if id(cell) in piece_ids:
                origin = above[key][1]
                text = read(cell)

                if text:
                    paragraph = list(origin.iterchildren(qn("w:p")))[-1]
                    run = OxmlElement("w:r")
                    run.text = f" {text}"
                    paragraph.append(run)

                    for node in list(cell.iterchildren(qn("w:p")))[1:]:
                        cell.remove(node)

                    for run in list(cell.iter(qn("w:r"))):
                        run.getparent().remove(run)

                if merge_value(origin) != "restart":
                    set_merge(origin, "restart")

                set_merge(cell, "continue")
                current[key] = (cell, origin)
            elif merge_value(cell) == "continue" and key in above:
                current[key] = (cell, above[key][1])
            else:
                current[key] = (cell, cell)

        above = current

    return table_element


def format_list_number(number: int, style: str) -> str:
    """Write a list number the way Word prints it."""

    if style in ("lowerLetter", "upperLetter"):
        text = chr(97 + (number - 1) % 26) * ((number - 1) // 26 + 1)
    elif style in ("lowerRoman", "upperRoman"):
        text = ""

        for value, letters in (
            (100, "c"), (90, "xc"), (50, "l"), (40, "xl"), (10, "x"),
            (9, "ix"), (5, "v"), (4, "iv"), (1, "i"),
        ):
            text += letters * (number // value)
            number %= value
    else:
        return str(number)

    return text.upper() if style.startswith("upper") else text


def add_list_numbers(doc):
    """
    Type the automatic list numbers of table paragraphs into their text.

    Word keeps them outside the text. Bullets are only typed in rows with
    one cell, where nothing else shows that a line is an item.
    """

    try:
        numbering = doc.part.numbering_part.element
    except (KeyError, NotImplementedError):
        return

    lists = {
        item.get(qn("w:abstractNumId")): {
            level.get(qn("w:ilvl")): level
            for level in item.findall(qn("w:lvl"))
        }
        for item in numbering.findall(qn("w:abstractNum"))
    }
    sources = {
        num.get(qn("w:numId")): read_number_text(num, "abstractNumId", "val")
        for num in numbering.findall(qn("w:num"))
    }
    restarts = {
        (num.get(qn("w:numId")), item.get(qn("w:ilvl"))): read_number(
            item, "startOverride", "val"
        )
        for num in numbering.findall(qn("w:num"))
        for item in num.findall(qn("w:lvlOverride"))
        if item.find(qn("w:startOverride")) is not None
    }
    counters = {}

    for paragraph in doc.element.body.iter(qn("w:p")):
        number_id = read_number_text(paragraph, "pPr/numPr/numId", "val")
        depth = read_number_text(paragraph, "pPr/numPr/ilvl", "val") or "0"
        source = sources.get(number_id)
        levels = lists.get(source, {})

        if depth not in levels:
            continue

        cell = paragraph.getparent()

        # Word hides, and does not count, what a merged cell covers
        if cell.tag == qn("w:tc") and cell.vMerge == "continue":
            continue

        counts = counters.setdefault(source, {})
        level = levels[depth]
        style = read_number_text(level, "numFmt", "val") or "decimal"

        if (number_id, depth) in restarts:
            counts[int(depth)] = restarts.pop((number_id, depth))
        elif int(depth) in counts:
            counts[int(depth)] += 1
        else:
            counts[int(depth)] = read_number(level, "start", "val", 1)

        for deeper in [key for key in counts if key > int(depth)]:
            del counts[deeper]

        if cell.tag != qn("w:tc"):
            continue

        # A blank form: numbered rows without any text
        if not any(text.text for text in cell.getparent().iter(qn("w:t"))):
            continue

        if style == "bullet":
            row = cell.getparent()
            text = (
                "- "
                if len(row.findall(qn("w:tc"))) == 1
                and paragraph.text.strip()
                and not find_right_column(cell)
                else ""
            )
        elif style == "none":
            text = ""
        else:
            text = re.sub(
                r"%(\d)",
                lambda match: format_list_number(
                    counts.get(
                        int(match[1]) - 1,
                        read_number(
                            levels.get(str(int(match[1]) - 1)), "start", "val", 1
                        ),
                    ),
                    read_number_text(
                        levels.get(str(int(match[1]) - 1)), "numFmt", "val"
                    ),
                ),
                read_number_text(level, "lvlText", "val"),
            ) + " "

        if not text.strip():
            continue

        run = OxmlElement("w:r")
        run.text = text
        first = next(paragraph.iterchildren(qn("w:r")), None)

        if first is None:
            paragraph.append(run)
        else:
            if first.rPr is not None:
                run.insert(0, deepcopy(first.rPr))

            first.addprevious(run)


def mark_check_boxes(doc):
    """Write check boxes drawn as small pictures as ☑ or ☐."""

    states = {}
    blip_tag = "{http://schemas.openxmlformats.org/drawingml/2006/main}blip"

    for inline in list(doc.element.body.iter(qn("wp:inline"))):
        extent = inline.find(qn("wp:extent"))
        sides = int(extent.get("cx")) / 12700, int(extent.get("cy")) / 12700
        blip = next(inline.iter(blip_tag), None)
        drawing = inline.getparent()

        if (
            blip is None
            or not 5 <= min(sides) <= max(sides) <= 16
            or max(sides) > min(sides) * 1.3
        ):
            continue

        name = blip.get(qn("r:embed"))

        if name not in states:
            states[name] = read_check_box(doc.part.related_parts.get(name))

        if states[name]:
            text = OxmlElement("w:t")
            text.text = states[name]
            drawing.addprevious(text)


def read_check_box(part) -> str:
    """Return the state of a check box picture, or "" for another picture."""

    try:
        picture = Image.open(BytesIO(part.blob)).convert("RGBA")
    except (AttributeError, OSError):
        return ""

    page = Image.new("RGBA", picture.size, "white")
    gray = Image.alpha_composite(page, picture).convert("L").resize((20, 20))
    dark = [[gray.getpixel((x, y)) < 128 for x in range(20)] for y in range(20)]
    # A box has a dark frame on its four sides
    sides = (
        [any(row[:4]) for row in dark[5:15]],
        [any(row[-4:]) for row in dark[5:15]],
        [any(row[x] for row in dark[:4]) for x in range(5, 15)],
        [any(row[x] for row in dark[-4:]) for x in range(5, 15)],
    )

    if not all(sum(side) >= 8 for side in sides):
        return ""

    inside = sum(sum(row[6:14]) for row in dark[6:14])

    return CHECKED if inside > 6 else UNCHECKED
