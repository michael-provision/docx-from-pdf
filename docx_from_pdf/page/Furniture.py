'''Detect page headers and footers, the furniture repeated at the edges of pages.

A row of lines at the top (bottom) edge of a page belongs to the header (footer)
when only other furniture lies between it and that edge, and either

* the same row appears at the same place on another page (text compared
  exactly except that page numbers may differ, images by content), which also
  covers a bundle of documents that each carry their own letterhead, or
* it is set apart from the body by a clear gap and its group carries a page
  number such as ``Page 2 of 5``, which marks furniture on a single page.
'''

from copy import deepcopy
import hashlib
import math
import re

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from ..common import constants
from ..common.Collection import Collection
from ..common.docx import reset_paragraph_format, set_paragraph_border, to_hex_color
from ..common.share import RectType
from ..image.ImageBlock import ImageBlock
from ..image.ImageSpan import ImageSpan
from ..layout.Column import Column
from ..shape.Shape import Hyperlink, Stroke


# Explicit keyword form: valid standalone or embedded inside a composite footer line
# such as "ACME Corp | Page 1 of 3".
INLINE_PAGE_NUMBER_PATTERN = re.compile(
    r'\b(?:page|pg\.?)\s+(\d+)(?:\s*(?:of|/)\s*(\d+))?\b',
    re.IGNORECASE)
# Standalone-only forms without a "page" prefix: "1", "1 of 3", "1/3", "- 1 -".
STANDALONE_PAGE_NUMBER_PATTERN = re.compile(
    r'^\s*(\d+)\s*(?:(?:of|/)\s*(\d+))?\s*$'
    r'|^\s*-\s*(\d+)\s*-\s*$',
    re.IGNORECASE)
# Two lines at the same place on different pages differ by less than this (pt).
POSITION_TOLERANCE = 3.0
# Connected border/fill tolerance when grouping table shapes in a furniture band (pt).
SHAPE_CONNECT_TOLERANCE = 1.0
# A page-number group needs at least this much space between it and the body,
# measured in heights of its own tallest row.
SEPARATION_IN_ROW_HEIGHTS = 2.0
# Furniture stays within this fraction of the page height from its edge.
MAX_BAND_RATIO = 0.25
# See ``footer_settle``.
FOOTER_SETTLE_RATIO = 0.01


class PageFurniture:
    '''Header and footer lines, shapes, and floating images found on one page.'''

    def __init__(self, page_number:int=1, total_pages:int=1):
        self.header_lines = Collection()
        self.footer_lines = Collection()
        self.header_shapes = Collection()
        self.footer_shapes = Collection()
        self.header_float_images = []
        self.footer_float_images = []
        self.header_page_number_fields = False
        self.footer_page_number_fields = False
        self.page_number = page_number
        self.total_pages = total_pages

    @property
    def page_number_fields(self):
        return self.header_page_number_fields or self.footer_page_number_fields


def detect_furniture(raw_pages:list):
    '''Find the header and footer of every page.

    Args:
        raw_pages (list): Cleaned-up ``RawPage`` instances in page order.

    Returns:
        list: One ``PageFurniture`` per page.
    '''
    edges = [_edge_rows(raw_page) for raw_page in raw_pages]
    # compared line by line: rows on different pages can group the same lines differently
    page_lines = [[_line_key(line) for row in top + bottom for line in row] for top, bottom in edges]
    shape_groups_by_page = [_shape_groups(raw_page) for raw_page in raw_pages]
    rule_keys_by_page = [
        [_rule_group_key(group) for group in groups if _is_horizontal_rule_group(group)]
        for groups in shape_groups_by_page
    ]

    page_count = len(raw_pages)
    result = []
    for page_index, (raw_page, (top, bottom), shape_groups) in enumerate(
        zip(raw_pages, edges, shape_groups_by_page)
    ):
        furniture = PageFurniture(page_number=page_index+1, total_pages=page_count)
        for row in _furniture_rows(top, page_lines, raw_page, shape_groups, from_top=True, page_index=page_index):
            furniture.header_lines.extend(row)
        for row in _furniture_rows(bottom, page_lines, raw_page, shape_groups, from_top=False, page_index=page_index):
            furniture.footer_lines.extend(row)

        moved_line_ids = {id(line) for line in list(furniture.header_lines) + list(furniture.footer_lines)}
        body_lines = [
            line for line in raw_page.blocks
            if not line.bbox.is_empty and id(line) not in moved_line_ids
        ]
        header_limit, footer_limit = _body_limits(raw_page, body_lines, furniture)

        furniture.header_shapes = _band_shapes(
            raw_page, furniture.header_lines, body_lines, shape_groups,
            rule_keys_by_page, header_limit, from_top=True)
        furniture.footer_shapes = _band_shapes(
            raw_page, furniture.footer_lines, body_lines, shape_groups,
            rule_keys_by_page, footer_limit, from_top=False)
        furniture.header_float_images = _band_float_images(
            raw_page, furniture.header_lines, header_limit, from_top=True)
        furniture.footer_float_images = _band_float_images(
            raw_page, furniture.footer_lines, footer_limit, from_top=False)
        result.append(furniture)

    # page numbers become fields independently per band, and only when consistent with 1..N
    _mark_consistent_page_number_fields(result, 'header')
    _mark_consistent_page_number_fields(result, 'footer')
    return result


def _mark_consistent_page_number_fields(furniture_list:list, band:str):
    page_count = len(furniture_list)
    lines_attr = f'{band}_lines'
    flag_attr = f'{band}_page_number_fields'
    numbered = []
    for index, furniture in enumerate(furniture_list):
        number = _band_page_number(getattr(furniture, lines_attr), index + 1, page_count)
        if number is not None:
            numbered.append((index, number))
    consistent = bool(numbered) and all(
        current == index + 1 and total in (None, page_count)
        for index, (current, total) in numbered
    )
    for index, _ in numbered:
        setattr(furniture_list[index], flag_attr, consistent)


def _edge_rows(raw_page):
    '''Rows of lines within the edge bands, ordered inwards from the top and the bottom edge.'''
    height = raw_page.height
    rows = Collection([line for line in raw_page.blocks if not line.bbox.is_empty]).group_by_rows()
    top = [row for row in rows if row.bbox[3] <= height*MAX_BAND_RATIO]
    bottom = [row for row in rows if row.bbox[1] >= height*(1-MAX_BAND_RATIO)][::-1]
    return top, bottom


def _is_repeated_row(row, page_lines:list):
    if len(page_lines) < 2:
        return False
    keys = [_line_key(line) for line in row]
    return sum(
        all(any(_same_line(key, other) for other in lines) for key in keys)
        for lines in page_lines
    ) >= 2


def _furniture_rows(rows:list, page_lines:list, raw_page, shape_groups:list, from_top:bool, page_index:int):
    '''The outermost run of furniture rows, read inwards from the page edge.'''
    repeated = []
    for row in rows:
        if not _is_repeated_row(row, page_lines):
            break
        repeated.append(row)
    if repeated:
        return _without_body_overlap(repeated, raw_page, shape_groups)
    return _page_number_group(rows, raw_page, shape_groups, from_top, page_index)


def _page_number_group(rows:list, raw_page, shape_groups:list, from_top:bool, page_index:int):
    '''The edge group of rows if it carries a page number and stands clear of the body.'''
    group = []
    for row in rows:
        if group:
            previous = group[-1]
            gap = (row.bbox[1]-previous.bbox[3]) if from_top else (previous.bbox[1]-row.bbox[3])
            if gap > SEPARATION_IN_ROW_HEIGHTS*max(r.bbox.height for r in group):
                break
        group.append(row)
    if not any(_line_has_single_page_number(line.text, page_index + 1) for row in group for line in row):
        return []
    grouped = {id(line) for row in group for line in row}
    body = [line for line in raw_page.blocks if not line.bbox.is_empty and id(line) not in grouped]
    if not body:
        return []
    if from_top:
        separation = min(line.bbox[1] for line in body) - group[-1].bbox[3]
    else:
        separation = group[-1].bbox[1] - max(line.bbox[3] for line in body)
    if separation < SEPARATION_IN_ROW_HEIGHTS*max(row.bbox.height for row in group):
        return []
    return _without_body_overlap(group, raw_page, shape_groups)


def _line_has_single_page_number(text:str, expected_page:int):
    match = _find_page_number(text)
    if match is None:
        return False
    current, _, is_bare, _, _ = match
    return (not is_bare) or (current == expected_page)


def _without_body_overlap(rows:list, raw_page, shape_groups:list):
    '''Drop inner rows until no body line or body-spanning shape shares vertical space with the furniture.'''
    selected = list(rows)
    while selected:
        lines = [line for row in selected for line in row]
        chosen = {id(line) for line in lines}
        body_lines = [line for line in raw_page.blocks if not line.bbox.is_empty and id(line) not in chosen]
        y0 = min(line.bbox[1] for line in lines)
        y1 = max(line.bbox[3] for line in lines)
        overlaps_body_line = any(line.bbox[1] < y1 and line.bbox[3] > y0 for line in body_lines)
        overlaps_body_shape = any(
            group.bbox[1] < y1 and group.bbox[3] > y0
            and any(line.bbox[1] < group.bbox[3] and line.bbox[3] > group.bbox[1] for line in body_lines)
            for group in shape_groups
        )
        if not overlaps_body_line and not overlaps_body_shape:
            return selected
        selected.pop()
    return []


def _body_limits(raw_page, body_lines:list, furniture:PageFurniture):
    '''Innermost y-limits that header and footer shapes/floats may not cross.'''
    if body_lines:
        header_limit = min(line.bbox[1] for line in body_lines) - POSITION_TOLERANCE
        footer_limit = max(line.bbox[3] for line in body_lines) + POSITION_TOLERANCE
        return header_limit, footer_limit
    header_limit = (
        min(line.bbox[1] for line in furniture.footer_lines) - POSITION_TOLERANCE
        if furniture.footer_lines else raw_page.height * MAX_BAND_RATIO
    )
    footer_limit = (
        max(line.bbox[3] for line in furniture.header_lines) + POSITION_TOLERANCE
        if furniture.header_lines else raw_page.height * (1 - MAX_BAND_RATIO)
    )
    return header_limit, footer_limit


def _shape_groups(raw_page):
    '''Group non-hyperlink shapes into connected components, merging enclosed fills.'''
    non_links = [shape for shape in raw_page.shapes if not isinstance(shape, Hyperlink)]
    return _merge_connected_shape_groups(non_links)


def _merge_connected_shape_groups(shapes:list):
    if not shapes:
        return []
    groups = Collection(shapes).group_by_connectivity(
        dx=SHAPE_CONNECT_TOLERANCE, dy=SHAPE_CONNECT_TOLERANCE)
    ordered = sorted(range(len(groups)), key=lambda i: groups[i].bbox.get_area(), reverse=True)
    merged = []
    used = set()
    for i in ordered:
        if i in used:
            continue
        combined = list(groups[i])
        bbox = groups[i].bbox
        used.add(i)
        for j in ordered:
            if j in used:
                continue
            if bbox.contains(groups[j].bbox):
                combined.extend(groups[j])
                used.add(j)
        merged.append(Collection(combined))
    return merged


def _is_horizontal_rule_group(group):
    return bool(group) \
        and all(isinstance(shape, Stroke) and shape.horizontal for shape in group) \
        and any(shape.has_potential_type(RectType.BORDER) for shape in group)


def _rule_group_key(group):
    x0, y0, x1, y1 = group.bbox
    return x0, x1, (y0 + y1) / 2.0


def _is_repeated_rule_group(group, rule_keys_by_page:list):
    if len(rule_keys_by_page) < 2:
        return False
    x0, x1, y = _rule_group_key(group)
    return sum(
        any(
            abs(x0 - ox0) <= POSITION_TOLERANCE
            and abs(x1 - ox1) <= POSITION_TOLERANCE
            and abs(y - oy) <= POSITION_TOLERANCE
            for ox0, ox1, oy in keys
        )
        for keys in rule_keys_by_page
    ) >= 2


def _band_shapes(raw_page, lines, body_lines:list, shape_groups:list,
                 rule_keys_by_page:list, limit:float, from_top:bool):
    '''Shapes belonging to a header or footer: enclosing/intersecting groups, divider rules, hyperlinks.'''
    shapes = Collection()
    if not lines:
        return shapes
    ly0 = min(line.bbox[1] for line in lines)
    ly1 = max(line.bbox[3] for line in lines)
    max_row_height = max(line.bbox.height for line in lines)
    body_edge = (
        (min(line.bbox[1] for line in body_lines) if from_top else max(line.bbox[3] for line in body_lines))
        if body_lines else (math.inf if from_top else -math.inf)
    )

    for group in shape_groups:
        _, gy0, _, gy1 = group.bbox
        if from_top and gy1 > limit:
            continue
        if not from_top and gy0 < limit:
            continue

        # Connected table borders, cell shading, or inline strokes overlapping/enclosing the lines.
        if gy0 <= ly1 + POSITION_TOLERANCE and gy1 >= ly0 - POSITION_TOLERANCE:
            shapes.extend(group)
            continue

        # Standalone horizontal divider rule on the body-facing side of the header or footer.
        if not _is_horizontal_rule_group(group):
            continue
        if from_top:
            if gy0 < ly1 - POSITION_TOLERANCE or gy1 > raw_page.height * MAX_BAND_RATIO:
                continue
            gap_to_furniture = gy0 - ly1
            gap_to_body = body_edge - gy1
        else:
            if gy1 > ly0 + POSITION_TOLERANCE or gy0 < raw_page.height * (1 - MAX_BAND_RATIO):
                continue
            gap_to_furniture = ly0 - gy1
            gap_to_body = gy0 - body_edge

        if gap_to_furniture <= gap_to_body or (
            _is_repeated_rule_group(group, rule_keys_by_page)
            and gap_to_furniture <= max_row_height * SEPARATION_IN_ROW_HEIGHTS
        ):
            shapes.extend(group)

    for shape in raw_page.shapes:
        if isinstance(shape, Hyperlink) and any(line.bbox.intersects(shape.bbox) for line in lines):
            shapes.append(shape)
    return shapes


def _band_float_images(raw_page, lines, limit:float, from_top:bool):
    '''Floating background images strictly inside a header or footer band and clear of the body.'''
    if not lines:
        return []
    ly0 = min(line.bbox[1] for line in lines)
    ly1 = max(line.bbox[3] for line in lines)
    matched = []
    for image in raw_page.blocks.floating_image_blocks:
        _, iy0, _, iy1 = image.bbox
        if from_top and iy1 > limit:
            continue
        if not from_top and iy0 < limit:
            continue
        if iy0 <= ly1 + POSITION_TOLERANCE and iy1 >= ly0 - POSITION_TOLERANCE:
            matched.append(image)
    return matched


def _find_page_number(text:str):
    '''Return ``(current, total, is_bare, current_span, total_span)`` or ``None``.

    Explicit keyword forms (``Page 1 of 3``, ``ACME Corp | Page 2 of 5``) match
    both standalone and inline. Bare numbers (``1``) and keyword-less fractions
    (``1/3``, ``- 1 -``) match only when they occupy the entire string.
    '''
    match = INLINE_PAGE_NUMBER_PATTERN.search(text)
    if match:
        total = int(match.group(2)) if match.group(2) else None
        total_span = match.span(2) if match.group(2) else None
        return int(match.group(1)), total, False, match.span(1), total_span

    match = STANDALONE_PAGE_NUMBER_PATTERN.match(text)
    if not match:
        return None
    if match.group(3):
        return int(match.group(3)), None, False, match.span(3), None
    total = int(match.group(2)) if match.group(2) else None
    total_span = match.span(2) if match.group(2) else None
    return int(match.group(1)), total, total is None, match.span(1), total_span


def _mask_page_number(text:str, current_span:tuple, total_span):
    spans = [current_span] + ([total_span] if total_span else [])
    masked = text
    for start, end in sorted(spans, reverse=True):
        masked = masked[:start] + '#' + masked[end:]
    return masked


def _line_key(line):
    '''Position and content of a line: images by data, text exactly except page numbers.'''
    images = [span for span in line.spans if isinstance(span, ImageSpan)]
    if images:
        digest = hashlib.sha256(b''.join(span.image for span in images)).hexdigest()
        return line.bbox[0], line.bbox[2], line.bbox[1], digest, False
    text = ' '.join(line.text.split()).lower()
    # only a page number may differ between pages; "Exhibit 1" and "Exhibit 2" are body titles
    match = _find_page_number(text)
    if match is not None:
        _, _, _, current_span, total_span = match
        text = _mask_page_number(text, current_span, total_span)
        return line.bbox[0], line.bbox[2], line.bbox[1], text, True
    return line.bbox[0], line.bbox[2], line.bbox[1], text, False


def _same_line(a:tuple, b:tuple):
    x0_a, x1_a, y_a, content_a, numbered_a = a
    x0_b, x1_b, y_b, content_b, numbered_b = b
    if content_a != content_b or abs(y_a - y_b) > POSITION_TOLERANCE:
        return False
    if abs(x0_a - x0_b) <= POSITION_TOLERANCE:
        return True
    # page numbers widen when digit count changes (e.g. Page 9 of 10 -> Page 10 of 10)
    if numbered_a and numbered_b:
        return abs(x1_a - x1_b) <= POSITION_TOLERANCE \
            or abs((x0_a + x1_a) / 2.0 - (x0_b + x1_b) / 2.0) <= POSITION_TOLERANCE
    return False


def _band_page_number(lines, expected_page:int, page_count:int):
    '''The (current, total) page numbers shown in one header or footer band, preferring explicit forms.'''
    matches = []
    for line in lines:
        match = _find_page_number(line.text)
        if match is not None:
            matches.append(match)
    if not matches:
        return None
    explicit = [m for m in matches if not m[2]]
    candidates = explicit or matches
    for current, total, _, _, _ in candidates:
        if current == expected_page and total in (None, page_count):
            return current, total
    return candidates[0][0], candidates[0][1]


class FurnitureContainer:
    '''Let block layouts write into a Word header or footer as into the document body.'''

    def __init__(self, part, width):
        self._part = part
        self._width = width

    def add_paragraph(self, *args, **kwargs):
        return self._part.add_paragraph(*args, **kwargs)

    def add_table(self, rows:int, cols:int):
        return self._part.add_table(rows, cols, self._width)

    @property
    def paragraphs(self):
        return self._part.paragraphs


def insert_page_number_fields(element, page_number:int=None, total_pages:int=None):
    '''Replace page numbers in header/footer text segments with PAGE and NUMPAGES fields.

    Matches across contiguous runs within each tab/break-separated segment, so
    composite lines (``ACME | Page 1 of 3``) and split-styled runs (``Page `` +
    bold ``1`` + `` of `` + bold ``3``) both convert accurately while unrelated
    numbers such as years remain literal text.
    '''
    candidates = []
    for paragraph in list(element.iter(qn('w:p'))):
        for segment in _paragraph_text_segments(paragraph):
            segment_text = ''.join(text for _, text in segment)
            match = _find_page_number(segment_text)
            if match is None or not _match_matches_expected(match, page_number, total_pages):
                continue
            candidates.append((segment, segment_text, match))

    has_explicit = any(not match[2] for _, _, match in candidates)
    for segment, segment_text, (_, _, is_bare, current_span, total_span) in candidates:
        if has_explicit and is_bare:
            continue
        spans = [(current_span, 'PAGE')]
        if total_span is not None:
            spans.append((total_span, 'NUMPAGES'))
        _replace_segment_with_fields(segment, segment_text, spans)


def _paragraph_text_segments(paragraph):
    '''Contiguous runs of plain text in ``paragraph``, split at tabs, breaks, drawings, or fields.'''
    segments = []
    current = []
    for child in list(paragraph):
        if _is_plain_text_run(child):
            current.append((child, child.find(qn('w:t')).text or ''))
        else:
            if current:
                segments.append(current)
                current = []
    if current:
        segments.append(current)
    return segments


def _is_plain_text_run(element):
    if element.tag != qn('w:r'):
        return False
    texts = element.findall(qn('w:t'))
    if len(texts) != 1:
        return False
    rpr_count = 1 if element.find(qn('w:rPr')) is not None else 0
    return len(element) == 1 + rpr_count


def _match_matches_expected(match, page_number, total_pages):
    current, total, _, _, _ = match
    if page_number is not None and current != page_number:
        return False
    if total_pages is not None and total is not None and total != total_pages:
        return False
    return True


def _replace_segment_with_fields(segment, segment_text:str, spans:list):
    run_ranges = []
    offset = 0
    for run, text in segment:
        end = offset + len(text)
        run_ranges.append((run, offset, end))
        offset = end

    pieces = []
    position = 0
    for (start, end), instruction in sorted(spans):
        if start > position:
            pieces.append((position, start, None))
        pieces.append((start, end, instruction))
        position = end
    if position < len(segment_text):
        pieces.append((position, len(segment_text), None))

    anchor = segment[0][0]
    for start, end, instruction in pieces:
        if instruction is None:
            for run, r_start, r_end in run_ranges:
                slice_start = max(start, r_start)
                slice_end = min(end, r_end)
                if slice_start >= slice_end:
                    continue
                anchor.addprevious(_clone_run_with_text(run, segment_text[slice_start:slice_end]))
        else:
            source_run = next(run for run, r_start, r_end in run_ranges if r_end > start and r_start < end)
            field = OxmlElement('w:fldSimple')
            field.set(qn('w:instr'), f' {instruction} ')
            field.append(_clone_run_with_text(source_run, segment_text[start:end]))
            anchor.addprevious(field)

    for run, _ in segment:
        run.getparent().remove(run)


def _clone_run_with_text(run, value:str):
    piece = deepcopy(run)
    for child in piece.findall(qn('w:t')):
        piece.remove(child)
    piece.append(_text_element(value))
    return piece


def _text_element(value:str):
    element = OxmlElement('w:t')
    element.set(qn('xml:space'), 'preserve')
    element.text = value
    return element


def footer_settle(page_height:float, footer_bottom:float):
    '''How far below its source position the footer is placed, in pt.

    Rendered text rarely matches the PDF's metrics exactly, so a body that ends
    right above the footer can drift into it and push the page's end onto a
    blank page. Lowering the footer by about one percent of the page, and at
    most half its distance from the page edge, absorbs that drift.
    '''
    return min(page_height*FOOTER_SETTLE_RATIO, max(page_height-footer_bottom, 0)/2)


def remove_trailing_spacers(break_paragraph):
    '''Remove empty spacer paragraphs right before a page's section break.

    Layout adds one after a table that ends a section or page; at a page end
    the section-break paragraph already separates the table from what follows,
    and each spacer would need room the full page may not have.
    '''
    previous = break_paragraph.getprevious()
    while previous is not None and previous.tag == qn('w:p') \
        and previous.find(qn('w:r')) is None and previous.find(f"{qn('w:pPr')}/{qn('w:sectPr')}") is None:
        previous.getparent().remove(previous)
        previous = break_paragraph.getprevious()


class FurnitureLayout:
    '''A page header or footer: stacked visual rows (merged when bridged by a table),
    optional divider rule, and optional floating background images.

    Unboxed rows are laid out separately because furniture rows rarely flow into
    each other: a right-aligned page number above a left-aligned date would
    otherwise merge into one paragraph and lose both positions. Rows enclosed by
    connected table borders or shading stay in one column so multi-row header or
    footer tables keep their table structure.
    '''

    def __init__(self, rows:list=None, top_rule:dict=None, bottom_rule:dict=None, float_images:list=None):
        self.rows = rows or []
        self.top_rule = top_rule
        self.bottom_rule = bottom_rule
        self.float_images = float_images or []

    @classmethod
    def from_elements(cls, lines, shapes, from_top:bool=True, float_images:list=None):
        '''Group furniture lines into columns, keeping multi-row tables together and extracting divider rules.'''
        ly0 = min(line.bbox[1] for line in lines)
        ly1 = max(line.bbox[3] for line in lines)

        hyperlinks = [shape for shape in shapes if isinstance(shape, Hyperlink)]
        non_links = [shape for shape in shapes if not isinstance(shape, Hyperlink)]
        shape_groups = _merge_connected_shape_groups(non_links)

        top_rule = None
        bottom_rule = None
        content_groups = []
        for group in shape_groups:
            _, gy0, _, gy1 = group.bbox
            if _is_horizontal_rule_group(group):
                if from_top and gy0 >= ly1 - POSITION_TOLERANCE and gy0 > ly1 - 0.5:
                    if bottom_rule is None or gy1 > bottom_rule['y']:
                        bottom_rule = _rule_dict(group)
                    continue
                if not from_top and gy1 <= ly0 + POSITION_TOLERANCE and gy1 < ly0 + 0.5:
                    if top_rule is None or gy0 < top_rule['y']:
                        top_rule = _rule_dict(group)
                    continue
            content_groups.append(group)

        visual_rows = Collection(lines).group_by_rows()
        merged_row_groups = _merge_bridged_rows(visual_rows, content_groups)

        columns, top = [], None
        for row_lines, attached_groups in merged_row_groups:
            x0, y0, x1, y1 = row_lines.bbox
            attached_shapes = [shape for group in attached_groups for shape in group]
            for shape in attached_shapes:
                sx0, sy0, sx1, sy1 = shape.bbox
                x0, y0, x1, y1 = min(x0, sx0), min(y0, sy0), max(x1, sx1), max(y1, sy1)
            row_links = [link for link in hyperlinks if any(line.bbox.intersects(link.bbox) for line in row_lines)]
            col_top = y0 if top is None else min(top, y0)
            column = Column().update_bbox((x0, col_top, x1, y1))
            column.add_elements(row_lines)
            column.add_elements(attached_shapes + row_links)
            columns.append(column)
            top = y1

        return cls(columns, top_rule=top_rule, bottom_rule=bottom_rule, float_images=list(float_images or []))

    @property
    def bbox(self):
        x0 = min(row.bbox[0] for row in self.rows)
        y0 = self.rows[0].bbox[1]
        x1 = max(row.bbox[2] for row in self.rows)
        y1 = self.rows[-1].bbox[3]
        if self.top_rule is not None:
            y0 = min(y0, self.top_rule['y'] - self.top_rule['width'] / 2.0)
        if self.bottom_rule is not None:
            y1 = max(y1, self.bottom_rule['y'] + self.bottom_rule['width'] / 2.0)
        return (x0, y0, x1, y1)

    @property
    def clear_bbox(self):
        '''Bounds including floating background images so body margins clear them.'''
        x0, y0, x1, y1 = self.bbox
        for image in self.float_images:
            ix0, iy0, ix1, iy1 = image.bbox
            x0, y0, x1, y1 = min(x0, ix0), min(y0, iy0), max(x1, ix1), max(y1, iy1)
        return (x0, y0, x1, y1)

    def set_horizontal_bounds(self, x0:float, x1:float):
        '''Align every row to the page margins, as Word aligns header paragraphs.'''
        for row in self.rows:
            _, y0, _, y1 = row.bbox
            row.update_bbox((x0, y0, x1, y1))

    def parse(self, **settings):
        for row in self.rows:
            row.parse(**settings)

    def make_docx(self, container):
        x0 = min(row.bbox[0] for row in self.rows)
        x1 = max(row.bbox[2] for row in self.rows)
        if self.top_rule is not None:
            gap = self.rows[0].bbox[1] - self.top_rule['y']
            _emit_divider_rule(container, self.top_rule, x0, x1, gap, edge='top')
        for row in self.rows:
            row.make_docx(container)
        if self.bottom_rule is not None:
            gap = self.bottom_rule['y'] - self.rows[-1].bbox[3]
            _emit_divider_rule(container, self.bottom_rule, x0, x1, gap, edge='bottom', reuse_trailing=True)

    def store(self):
        return {
            'rows': [row.store() for row in self.rows],
            'top_rule': self.top_rule,
            'bottom_rule': self.bottom_rule,
            'floats': [image.store() for image in self.float_images],
        }

    @classmethod
    def restore(cls, data:dict):
        floats = []
        for raw in data.get('floats', []):
            image = ImageBlock(raw)
            image.set_float_image_block()
            floats.append(image)
        return cls(
            [Column().restore(row) for row in data.get('rows', [])],
            top_rule=data.get('top_rule'),
            bottom_rule=data.get('bottom_rule'),
            float_images=floats,
        )


def _rule_dict(group):
    x0, y0, x1, y1 = group.bbox
    stroke = group[0]
    width = max(getattr(stroke, 'width', 0.0), y1 - y0)
    return {
        'x0': float(x0),
        'x1': float(x1),
        'y': float((y0 + y1) / 2.0),
        'width': float(width),
        'color': int(stroke.color),
    }


def _emit_divider_rule(container, rule:dict, x0:float, x1:float, gap:float, edge:str, reuse_trailing:bool=False):
    sz = min(max(round(8 * rule['width']), 2), 96)
    border = {'val': 'single', 'sz': sz, 'space': 0, 'color': to_hex_color(rule['color'])}
    paragraph = None
    if reuse_trailing and container.paragraphs:
        last = container.paragraphs[-1]
        if last._p.find(qn('w:r')) is None and last._p.find(f"{qn('w:pPr')}/{qn('w:pBdr')}") is None:
            paragraph = last
    if paragraph is None:
        paragraph = container.add_paragraph()
    pf = reset_paragraph_format(paragraph, line_spacing=Pt(max(gap, constants.MIN_LINE_SPACING)))
    pf.left_indent = Pt(max(rule['x0'] - x0, 0.0))
    pf.right_indent = Pt(max(x1 - rule['x1'], 0.0))
    set_paragraph_border(paragraph, **{edge: border})


def _union_find_root(parent:list, index:int):
    while parent[index] != index:
        parent[index] = parent[parent[index]]
        index = parent[index]
    return index


def _merge_bridged_rows(visual_rows:list, shape_groups:list):
    '''Merge visual rows that share a connected shape component (such as a multi-row table).'''
    if not visual_rows:
        return []
    count = len(visual_rows)
    parent = list(range(count))

    group_row_indices = []
    for group in shape_groups:
        _, gy0, _, gy1 = group.bbox
        overlapping = [
            idx for idx, row in enumerate(visual_rows)
            if gy0 <= row.bbox[3] + POSITION_TOLERANCE and gy1 >= row.bbox[1] - POSITION_TOLERANCE
        ]
        group_row_indices.append((group, overlapping))
        for idx in overlapping[1:]:
            parent[_union_find_root(parent, idx)] = _union_find_root(parent, overlapping[0])

    # Merge any row index sitting vertically between two merged rows (e.g. an empty or inner row).
    spans_by_root = {}
    for idx in range(count):
        root = _union_find_root(parent, idx)
        lo, hi = spans_by_root.get(root, (idx, idx))
        spans_by_root[root] = (min(lo, idx), max(hi, idx))
    for lo, hi in spans_by_root.values():
        for idx in range(lo + 1, hi + 1):
            parent[_union_find_root(parent, idx)] = _union_find_root(parent, lo)

    clusters = {}
    for idx, row in enumerate(visual_rows):
        root = _union_find_root(parent, idx)
        clusters.setdefault(root, []).append(row)

    result = []
    for root in sorted(clusters, key=lambda r: min(row.bbox[1] for row in clusters[r])):
        row_lines = Collection([line for row in clusters[root] for line in row])
        attached = [
            group for group, overlapping in group_row_indices
            if overlapping and _union_find_root(parent, overlapping[0]) == root
        ]
        result.append((row_lines, attached))
    return result
