def _install_openpyxl_compat():

    # openpyxl 3.1 removed Worksheet.formula_attributes
    try:
        from openpyxl.worksheet.worksheet import Worksheet
        if not hasattr(Worksheet, 'formula_attributes'):  # pragma: no branch
            def _formula_attributes(self):
                """Compatibility shim for openpyxl 3.1+ which removed Worksheet.formula_attributes"""
                return {}
            Worksheet.formula_attributes = property(_formula_attributes)
    except Exception:  # pragma: no cover
        pass


_install_openpyxl_compat()

# Imports are intentionally after compatibility patching, so pycel users get
# openpyxl shims installed as soon as the package is imported.
from .excelcompiler import ExcelCompiler  # noqa: E402
from .excelutil import AddressCell, AddressRange, PyCelException  # noqa: E402
from .version import __version__  # noqa: E402
