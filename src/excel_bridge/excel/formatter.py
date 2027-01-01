"""Constrained Excel range formatting helper."""

from excel_bridge.core.workbook_session import WorkbookSession
from excel_bridge.excel.adapter import classify_excel_exception
from excel_bridge.excel.serializer import parse_range_address
from excel_bridge.models.range import RangeFormatting


class ExcelFormatter:
    """Applies validated RangeFormatting rules to an xlwings range."""

    def __init__(self, session: WorkbookSession) -> None:
        self.session = session

    def apply(
        self,
        *,
        sheet: str,
        address: str,
        formatting: RangeFormatting,
    ) -> str:
        """Apply constrained formatting fields to a worksheet range."""
        bounds = parse_range_address(address, self.session.max_range_cells)
        ws = self.session.get_sheet(sheet)

        try:
            rng = ws.range(bounds.normalized_address)

            if formatting.bold is not None:
                rng.font.bold = formatting.bold

            if formatting.italic is not None:
                rng.font.italic = formatting.italic

            if formatting.font_name is not None:
                rng.font.name = formatting.font_name

            if formatting.font_size is not None:
                rng.font.size = formatting.font_size

            if formatting.font_color is not None:
                rng.font.color = formatting.font_color

            if formatting.fill_color is not None:
                rng.color = formatting.fill_color

            if formatting.number_format is not None:
                rng.number_format = formatting.number_format

            if formatting.horizontal_alignment is not None:
                rng.horizontal_alignment = formatting.horizontal_alignment.value

            if formatting.vertical_alignment is not None:
                rng.vertical_alignment = formatting.vertical_alignment.value

            if formatting.wrap_text is not None:
                rng.wrap_text = formatting.wrap_text

            return bounds.normalized_address
        except Exception as exc:
            raise classify_excel_exception(exc) from exc
