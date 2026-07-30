from dataclasses import asdict, dataclass, field
from typing import Any, Dict, Optional

from openpyxl.utils import get_column_letter

from services.text_match_service import normalize_text
from services.workbook_snapshot import WorkbookSnapshot
from utils.excel_parser import format_cell_value


@dataclass
class CellBlock:
    sheet_name: str
    start_row: int
    start_col: int
    end_row: int
    end_col: int
    text: str
    normalized_text: str
    range_ref: str
    is_merged: bool
    has_border: bool
    is_empty: bool

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


@dataclass
class RegionCandidate:
    region_type: str
    sheet_name: str
    min_row: int
    max_row: int
    min_col: int
    max_col: int
    confidence: float
    reason: str
    metadata: Dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


@dataclass
class SheetLayout:
    sheet_name: str
    max_row: int
    max_column: int
    merged_ranges: list[str]
    blocks: list[CellBlock]
    regions: list[RegionCandidate]

    def to_dict(self) -> Dict[str, Any]:
        return {
            "sheetName": self.sheet_name,
            "maxRow": self.max_row,
            "maxColumn": self.max_column,
            "mergedRanges": self.merged_ranges,
            "blocks": [block.to_dict() for block in self.blocks],
            "regions": [region.to_dict() for region in self.regions],
        }


@dataclass
class LayoutIndex:
    sheets: list[SheetLayout]

    def to_dict(self) -> Dict[str, Any]:
        blocks_count = sum(len(sheet.blocks) for sheet in self.sheets)
        regions_count = sum(len(sheet.regions) for sheet in self.sheets)
        return {
            "stats": {
                "sheets": len(self.sheets),
                "blocks": blocks_count,
                "regions": regions_count,
            },
            "sheets": [sheet.to_dict() for sheet in self.sheets],
        }


def region_priority(region_type: str) -> int:
    priorities = {
        "long_text_region": 4,
        "matrix_region": 3,
        "key_value_region": 2,
        "border_region": 1,
    }
    return priorities.get(region_type, 0)


def find_sheet_layout(layout_index: LayoutIndex, sheet_name: str) -> Optional[SheetLayout]:
    for sheet_layout in layout_index.sheets:
        if sheet_layout.sheet_name == sheet_name:
            return sheet_layout
    return None


def find_block_by_range(
    layout_index: LayoutIndex,
    sheet_name: Optional[str],
    range_ref_value: Optional[str],
) -> Optional[CellBlock]:
    if not range_ref_value:
        return None
    for sheet_layout in layout_index.sheets:
        if sheet_name and sheet_layout.sheet_name != sheet_name:
            continue
        for block in sheet_layout.blocks:
            if block.range_ref == range_ref_value:
                return block
    return None


def sheet_row_blocks(sheet_layout: SheetLayout, row_idx: int) -> list[CellBlock]:
    return sorted(
        [block for block in sheet_layout.blocks if block.start_row <= row_idx <= block.end_row],
        key=lambda block: (block.start_col, block.end_col),
    )


def region_for_block(layout_index: LayoutIndex, block: CellBlock) -> Optional[RegionCandidate]:
    best: Optional[RegionCandidate] = None
    best_rank: tuple[int, float] = (-1, 0.0)
    for sheet_layout in layout_index.sheets:
        if sheet_layout.sheet_name != block.sheet_name:
            continue
        for region in sheet_layout.regions:
            if (
                region.min_row <= block.start_row <= region.max_row
                and region.min_col <= block.start_col <= region.max_col
            ):
                rank = (region_priority(region.region_type), region.confidence)
                if best is None or rank > best_rank:
                    best = region
                    best_rank = rank
    return best


def ranges_overlap(left_start: int, left_end: int, right_start: int, right_end: int) -> bool:
    return left_start <= right_end and right_start <= left_end


def cell_has_border(cell) -> bool:
    border = cell.border
    return any(getattr(side, "style", None) for side in (border.left, border.right, border.top, border.bottom))


def range_has_border(sheet, min_row: int, min_col: int, max_row: int, max_col: int) -> bool:
    for row_idx in range(min_row, max_row + 1):
        for col_idx in range(min_col, max_col + 1):
            if cell_has_border(sheet.cell(row_idx, col_idx)):
                return True
    return False


def range_ref(min_row: int, min_col: int, max_row: int, max_col: int) -> str:
    start = f"{get_column_letter(min_col)}{min_row}"
    end = f"{get_column_letter(max_col)}{max_row}"
    return start if start == end else f"{start}:{end}"


def _merged_lookup(sheet) -> tuple[dict[tuple[int, int], Any], set[tuple[int, int]]]:
    starts: dict[tuple[int, int], Any] = {}
    covered: set[tuple[int, int]] = set()
    for merged_range in sheet.merged_cells.ranges:
        starts[(merged_range.min_row, merged_range.min_col)] = merged_range
        for row_idx in range(merged_range.min_row, merged_range.max_row + 1):
            for col_idx in range(merged_range.min_col, merged_range.max_col + 1):
                if (row_idx, col_idx) != (merged_range.min_row, merged_range.min_col):
                    covered.add((row_idx, col_idx))
    return starts, covered


def _sheet_blocks(sheet) -> list[CellBlock]:
    merged_starts, merged_covered = _merged_lookup(sheet)
    blocks: list[CellBlock] = []
    for row_idx in range(1, sheet.max_row + 1):
        for col_idx in range(1, sheet.max_column + 1):
            if (row_idx, col_idx) in merged_covered:
                continue
            merged_range = merged_starts.get((row_idx, col_idx))
            if merged_range:
                min_row = merged_range.min_row
                min_col = merged_range.min_col
                max_row = merged_range.max_row
                max_col = merged_range.max_col
            else:
                min_row = max_row = row_idx
                min_col = max_col = col_idx

            text = format_cell_value(sheet.cell(row_idx, col_idx).value)
            has_border = range_has_border(sheet, min_row, min_col, max_row, max_col)
            if text == "" and not has_border and merged_range is None:
                continue
            blocks.append(CellBlock(
                sheet_name=sheet.title,
                start_row=min_row,
                start_col=min_col,
                end_row=max_row,
                end_col=max_col,
                text=text,
                normalized_text=normalize_text(text),
                range_ref=range_ref(min_row, min_col, max_row, max_col),
                is_merged=merged_range is not None,
                has_border=has_border,
                is_empty=text == "",
            ))
    return blocks


def _row_blocks(blocks: list[CellBlock], row_idx: int) -> list[CellBlock]:
    return sorted(
        [block for block in blocks if block.start_row <= row_idx <= block.end_row],
        key=lambda block: (block.start_col, block.end_col),
    )


def _non_empty_row_blocks(blocks: list[CellBlock], row_idx: int) -> list[CellBlock]:
    return [block for block in _row_blocks(blocks, row_idx) if not block.is_empty]


def _bordered_columns(blocks: list[CellBlock], row_idx: int) -> set[int]:
    columns: set[int] = set()
    for block in blocks:
        if not block.has_border or not (block.start_row <= row_idx <= block.end_row):
            continue
        columns.update(range(block.start_col, block.end_col + 1))
    return columns


def _detect_border_regions(sheet, blocks: list[CellBlock]) -> list[RegionCandidate]:
    candidates: list[RegionCandidate] = []
    active_start: Optional[int] = None
    active_cols: set[int] = set()
    previous_row = 0

    def close_region(end_row: int) -> None:
        nonlocal active_start, active_cols
        if active_start is None or not active_cols:
            active_start = None
            active_cols = set()
            return
        height = end_row - active_start + 1
        if height >= 2:
            candidates.append(RegionCandidate(
                region_type="border_region",
                sheet_name=sheet.title,
                min_row=active_start,
                max_row=end_row,
                min_col=min(active_cols),
                max_col=max(active_cols),
                confidence=min(0.95, 0.55 + height * 0.03),
                reason="连续行存在较高边框覆盖",
            ))
        active_start = None
        active_cols = set()

    for row_idx in range(1, sheet.max_row + 1):
        columns = _bordered_columns(blocks, row_idx)
        row_is_structured = len(columns) >= max(3, int(sheet.max_column * 0.35))
        if row_is_structured:
            if active_start is None:
                active_start = row_idx
                active_cols = set(columns)
            elif previous_row == row_idx - 1:
                active_cols.update(columns)
            else:
                close_region(previous_row)
                active_start = row_idx
                active_cols = set(columns)
            previous_row = row_idx
        else:
            close_region(previous_row)
            previous_row = row_idx
    close_region(previous_row)
    return candidates



def _detect_key_value_regions(sheet, blocks: list[CellBlock]) -> list[RegionCandidate]:
    rows: list[dict[str, Any]] = []
    for row_idx in range(1, sheet.max_row + 1):
        row = _row_blocks(blocks, row_idx)
        hits = []
        for index, block in enumerate(row):
            if block.is_empty or not block.normalized_text:
                continue
            if block.end_row - block.start_row >= 2:
                continue
            right_candidates = [
                candidate for candidate in row[index + 1:]
                if candidate.start_col > block.end_col
            ]
            if right_candidates and right_candidates[0].is_empty and right_candidates[0].has_border:
                hits.append({"label": block.range_ref, "slot": right_candidates[0].range_ref, "text": block.text})
        if len(hits) >= 2:
            rows.append({"row": row_idx, "hits": hits})

    if not rows:
        return []
    return [RegionCandidate(
        region_type="key_value_region",
        sheet_name=sheet.title,
        min_row=min(item["row"] for item in rows),
        max_row=max(item["row"] for item in rows),
        min_col=1,
        max_col=sheet.max_column,
        confidence=0.82,
        reason="发现标签右侧存在有边框空值槽",
        metadata={"rows": rows[:20]},
    )]


def _is_key_value_row(blocks: list[CellBlock], row_idx: int) -> bool:
    row = _row_blocks(blocks, row_idx)
    hits = 0
    for index, block in enumerate(row):
        if block.is_empty or not block.normalized_text or block.end_row - block.start_row >= 2:
            continue
        right_candidates = [
            candidate for candidate in row[index + 1:]
            if candidate.start_col > block.end_col
        ]
        if right_candidates and right_candidates[0].is_empty and right_candidates[0].has_border:
            hits += 1
    return hits >= 2


def _is_header_label_text(value: str) -> bool:
    text = str(value or "").strip()
    normalized = normalize_text(text)
    if not normalized:
        return False
    if len(normalized) > 14:
        return False
    if any(mark in text for mark in (":", "?", "~", "-", "?")):
        return False
    if normalized.endswith("d") and normalized[:-1].isdigit():
        return False
    if normalized.replace(".", "", 1).isdigit():
        return False
    return True


def _is_data_like_text(value: str) -> bool:
    text = str(value or "").strip()
    normalized = normalize_text(text)
    if not normalized:
        return False
    if normalized.endswith("d") and normalized[:-1].isdigit():
        return True
    if any(mark in text for mark in ("~", "-", "?")):
        return True
    if normalized.replace(".", "", 1).isdigit():
        return True
    return False


def _detect_matrix_regions(sheet, blocks: list[CellBlock]) -> list[RegionCandidate]:
    candidates: list[RegionCandidate] = []
    for row_idx in range(1, sheet.max_row):
        header_blocks = _non_empty_row_blocks(blocks, row_idx)
        if len(header_blocks) < 3:
            continue
        if _is_key_value_row(blocks, row_idx):
            continue
        if sum(1 for block in header_blocks if _is_data_like_text(block.text)) >= 2:
            continue
        header_label_blocks = [
            block for block in header_blocks
            if _is_header_label_text(block.text)
        ]
        if len(header_label_blocks) < 3:
            continue
        next_non_empty_counts = [
            len(_non_empty_row_blocks(blocks, data_row))
            for data_row in range(row_idx + 1, min(sheet.max_row, row_idx + 5) + 1)
        ]
        if sum(count >= 2 for count in next_non_empty_counts) < 2:
            continue
        next_data_counts = [
            sum(1 for block in _non_empty_row_blocks(blocks, data_row) if _is_data_like_text(block.text))
            for data_row in range(row_idx + 1, min(sheet.max_row, row_idx + 5) + 1)
        ]
        if sum(count >= 2 for count in next_data_counts) < 1:
            continue
        bordered_cols = _bordered_columns(blocks, row_idx)
        if bordered_cols and len(bordered_cols) < 3:
            continue
        max_row = row_idx
        for scan_row in range(row_idx + 1, sheet.max_row + 1):
            row_blocks = _row_blocks(blocks, scan_row)
            if not row_blocks:
                break
            row_text = " ".join(block.text for block in row_blocks if not block.is_empty)
            if scan_row > row_idx and any(word in row_text for word in ("说明", "备注", "现场", "日期")):
                break
            if any(block.has_border for block in row_blocks):
                max_row = scan_row
                continue
            if len(_non_empty_row_blocks(blocks, scan_row)) >= 2:
                max_row = scan_row
                continue
            break
        min_col = min(block.start_col for block in header_blocks)
        max_col = max(block.end_col for block in _row_blocks(blocks, row_idx) or header_blocks)
        candidates.append(RegionCandidate(
            region_type="matrix_region",
            sheet_name=sheet.title,
            min_row=row_idx,
            max_row=max_row,
            min_col=min_col,
            max_col=max_col,
            confidence=0.88 if bordered_cols else 0.76,
            reason="发现表头行和连续数据行",
            metadata={
                "headerRow": row_idx,
                "headerBlocks": [
                    {"range": block.range_ref, "text": block.text}
                    for block in header_label_blocks[:20]
                ],
            },
        ))
    return candidates


def _detect_long_text_regions(sheet, blocks: list[CellBlock]) -> list[RegionCandidate]:
    candidates: list[RegionCandidate] = []
    label_words = ("说明", "备注", "处理意见", "结论")
    for block in blocks:
        if block.is_empty or not any(word in block.text for word in label_words):
            continue
        below = [
            candidate for candidate in blocks
            if candidate.start_row > block.end_row
            and candidate.start_row <= block.end_row + 2
            and candidate.start_col <= block.end_col
            and candidate.end_col >= block.start_col
            and not candidate.is_empty
        ]
        if not below:
            continue
        value_block = max(below, key=lambda item: len(item.text))
        candidates.append(RegionCandidate(
            region_type="long_text_region",
            sheet_name=sheet.title,
            min_row=block.start_row,
            max_row=value_block.end_row,
            min_col=min(block.start_col, value_block.start_col),
            max_col=max(block.end_col, value_block.end_col),
            confidence=0.9,
            reason="说明/备注标签下方存在长文本",
            metadata={
                "label": {"range": block.range_ref, "text": block.text},
                "value": {"range": value_block.range_ref, "text": value_block.text[:200]},
            },
        ))
    return candidates


def _dedupe_regions(regions: list[RegionCandidate]) -> list[RegionCandidate]:
    result: list[RegionCandidate] = []
    seen: set[tuple[Any, ...]] = set()
    for region in sorted(regions, key=lambda item: (item.min_row, item.min_col, item.region_type, -item.confidence)):
        key = (region.region_type, region.sheet_name, region.min_row, region.max_row, region.min_col, region.max_col)
        if key in seen:
            continue
        seen.add(key)
        result.append(region)
    return result


def analyze_workbook_layout(workbook_snapshot: WorkbookSnapshot) -> LayoutIndex:
    sheets: list[SheetLayout] = []
    for sheet in workbook_snapshot.workbook.worksheets:
        blocks = _sheet_blocks(sheet)
        regions = _dedupe_regions(
            _detect_border_regions(sheet, blocks)
            + _detect_key_value_regions(sheet, blocks)
            + _detect_matrix_regions(sheet, blocks)
            + _detect_long_text_regions(sheet, blocks)
        )
        sheets.append(SheetLayout(
            sheet_name=sheet.title,
            max_row=sheet.max_row,
            max_column=sheet.max_column,
            merged_ranges=[str(item) for item in sheet.merged_cells.ranges],
            blocks=blocks,
            regions=regions,
        ))
    return LayoutIndex(sheets=sheets)
