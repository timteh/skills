## 2024-05-23 - pdf2image Optimization
**Learning:** `pdf2image.convert_from_path` with `size` parameter is significantly faster (5x) than converting at full resolution and resizing with PIL, as it leverages `pdftoppm`'s native scaling and avoids large memory allocations.
**Action:** Always check if library wrappers expose native scaling/filtering options before implementing them in Python.

## 2024-05-24 - openpyxl read_only optimization
**Learning:** `openpyxl.load_workbook(..., read_only=True)` is significantly faster (1.75x) for parsing large files but requires explicit `wb.close()` (preferably in `try...finally`) as it keeps file handles open and `Workbook` objects may not support context managers in all versions.
**Action:** Use `read_only=True` for read-heavy Excel tasks and always ensure `close()` is called.

## 2026-01-31 - Direct XML Parsing for XLSX Scanning
**Learning:** For read-only tasks like counting formulas or finding errors in large Excel files, direct XML parsing with `zipfile` and `xml.etree.ElementTree` is ~3x faster than `openpyxl` (even in `read_only` mode) and avoids memory overhead of object models. It also allows accessing both formula strings and cached values simultaneously, which `openpyxl`'s `data_only` mode makes mutually exclusive.
**Action:** Prefer direct XML parsing for lightweight scanning or metric extraction from Office files.
