from backend.session.box import BoxCommands
from backend.session.config import ConfigCommands
from backend.session.core import SessionCore
from backend.session.pdf import PdfCommands
from backend.session.po_color import PoColorCommands
from backend.session.quantity import QuantityCommands
from backend.session.sizes import SizeCommands
from backend.session.workbook import WorkbookCommands


class ExcelSession(
    WorkbookCommands,
    SizeCommands,
    QuantityCommands,
    PoColorCommands,
    BoxCommands,
    PdfCommands,
    ConfigCommands,
    SessionCore,
):
    pass
