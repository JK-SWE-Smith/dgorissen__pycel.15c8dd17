def _install_openpyxl_compat():
    """Install openpyxl compatibility shims."""
    try:
        import openpyxl
    except ImportError:
        return
    
    # Apply compatibility patches for openpyxl
    # This is where version-specific compatibility would be applied


_install_openpyxl_compat()

# Imports are intentionally after compatibility patching, so pycel users get
# openpyxl shims installed as soon as the package is imported.
from .excelcompiler import ExcelCompiler  # noqa: E402
from .excelutil import AddressCell, AddressRange, PyCelException  # noqa: E402
from .version import __version__  # noqa: E402
