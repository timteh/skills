#!/usr/bin/env python3
"""
Excel Formula Recalculation Script
Recalculates all formulas in an Excel file using LibreOffice
"""

import json
import sys
import subprocess
import os
import platform
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path


def setup_libreoffice_macro():
    """Setup LibreOffice macro for recalculation if not already configured"""
    if platform.system() == 'Darwin':
        macro_dir = os.path.expanduser('~/Library/Application Support/LibreOffice/4/user/basic/Standard')
    else:
        macro_dir = os.path.expanduser('~/.config/libreoffice/4/user/basic/Standard')
    
    macro_file = os.path.join(macro_dir, 'Module1.xba')
    
    if os.path.exists(macro_file):
        with open(macro_file, 'r') as f:
            if 'RecalculateAndSave' in f.read():
                return True
    
    if not os.path.exists(macro_dir):
        subprocess.run(['soffice', '--headless', '--terminate_after_init'], 
                      capture_output=True, timeout=10)
        os.makedirs(macro_dir, exist_ok=True)
    
    macro_content = '''<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE script:module PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "module.dtd">
<script:module xmlns:script="http://openoffice.org/2000/script" script:name="Module1" script:language="StarBasic">
    Sub RecalculateAndSave()
      ThisComponent.calculateAll()
      ThisComponent.store()
      ThisComponent.close(True)
    End Sub
</script:module>'''
    
    try:
        with open(macro_file, 'w') as f:
            f.write(macro_content)
        return True
    except Exception:
        return False


def scan_xlsx(filename):
    """
    Scans the XLSX file for formulas and errors using direct XML parsing.
    Returns (formula_count, error_details_map, total_errors)
    """
    excel_errors = {'#VALUE!', '#DIV/0!', '#REF!', '#NAME?', '#NULL!', '#NUM!', '#N/A'}
    error_details = {err: [] for err in excel_errors}
    total_errors = 0
    formula_count = 0

    # Map of index -> Error String (only for shared strings that contain errors)
    shared_error_strings = {}

    try:
        with zipfile.ZipFile(filename, 'r') as z:
            # 1. Parse Shared Strings (if exists)
            if 'xl/sharedStrings.xml' in z.namelist():
                with z.open('xl/sharedStrings.xml') as f:
                    idx = 0
                    context = ET.iterparse(f, events=('end',))
                    for event, elem in context:
                        if elem.tag.endswith('si'): # Shared String Item
                            # Extract text
                            text_content = ""
                            # Simple case: <t>
                            t_tag = None
                            for child in elem:
                                if child.tag.endswith('}t') or child.tag == 't':
                                    t_tag = child
                                    break

                            if t_tag is not None and t_tag.text:
                                text_content = t_tag.text
                            else:
                                # Complex case: <r> (rich text runs)
                                parts = []
                                for r in elem: # iterate children
                                    if r.tag.endswith('}r') or r.tag == 'r':
                                        for rt in r:
                                            if (rt.tag.endswith('}t') or rt.tag == 't') and rt.text:
                                                parts.append(rt.text)
                                text_content = "".join(parts)

                            # Check if it matches an error
                            for err in excel_errors:
                                if err in text_content:
                                    shared_error_strings[str(idx)] = text_content
                                    break

                            idx += 1
                            elem.clear()

            # 2. Parse Workbook relationships to find sheet paths
            sheet_paths = {} # rId -> path
            workbook_rels = 'xl/_rels/workbook.xml.rels'
            if workbook_rels in z.namelist():
                with z.open(workbook_rels) as f:
                    tree = ET.parse(f)
                    root = tree.getroot()
                    # Namespace map is tricky as it might change, but usually standardized.
                    # We can iterate and check attributes regardless of NS prefix if we are careful,
                    # or use specific NS.
                    ns_rel = 'http://schemas.openxmlformats.org/package/2006/relationships'
                    for rel in root.findall(f'{{{ns_rel}}}Relationship'):
                        if rel.get('Type').endswith('/worksheet'):
                            rid = rel.get('Id')
                            target = rel.get('Target')
                            # Target can be relative to xl/
                            if target.startswith('/'):
                                sheet_paths[rid] = target.lstrip('/')
                            else:
                                sheet_paths[rid] = 'xl/' + target

            # 3. Parse Workbook to map Sheet Name -> rId -> Path
            sheet_map = {} # Name -> Path
            workbook_xml = 'xl/workbook.xml'
            if workbook_xml in z.namelist():
                with z.open(workbook_xml) as f:
                    tree = ET.parse(f)
                    root = tree.getroot()
                    ns_main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
                    ns_r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

                    sheets = root.find(f'{{{ns_main}}}sheets')
                    if sheets is not None:
                        for sheet in sheets.findall(f'{{{ns_main}}}sheet'):
                            name = sheet.get('name')
                            # The id attribute is in the relationships namespace
                            rid = sheet.get(f'{{{ns_r}}}id')
                            if rid in sheet_paths:
                                sheet_map[name] = sheet_paths[rid]

            # 4. Scan Sheets
            for name, path in sheet_map.items():
                if path not in z.namelist():
                    continue

                with z.open(path) as f:
                    context = ET.iterparse(f, events=('end',))
                    for event, elem in context:
                        if elem.tag.endswith('}c') or elem.tag == 'c': # Cell
                            cell_r = elem.get('r') # Coordinate e.g. A1
                            cell_t = elem.get('t') # Type

                            # Check Formula
                            for child in elem:
                                if child.tag.endswith('}f') or child.tag == 'f':
                                    formula_count += 1
                                    break

                            # Check Error
                            err_found = None

                            # Case A: t="e"
                            if cell_t == 'e':
                                v_tag = None
                                for child in elem:
                                    if child.tag.endswith('}v') or child.tag == 'v':
                                        v_tag = child
                                        break
                                if v_tag is not None and v_tag.text in excel_errors:
                                    err_found = v_tag.text

                            # Case B: t="s" (Shared String)
                            elif cell_t == 's':
                                v_tag = None
                                for child in elem:
                                    if child.tag.endswith('}v') or child.tag == 'v':
                                        v_tag = child
                                        break
                                if v_tag is not None and v_tag.text in shared_error_strings:
                                    val = shared_error_strings[v_tag.text]
                                    for err in excel_errors:
                                        if err in val:
                                            err_found = err
                                            break

                            # Case C: Inline string (t="inlineStr")
                            elif cell_t == 'inlineStr':
                                is_tag = None
                                for child in elem:
                                    if child.tag.endswith('}is') or child.tag == 'is':
                                        is_tag = child
                                        break
                                if is_tag is not None:
                                    t_tag = None
                                    for child in is_tag:
                                        if child.tag.endswith('}t') or child.tag == 't':
                                            t_tag = child
                                            break
                                    if t_tag is not None and t_tag.text:
                                         for err in excel_errors:
                                            if err in t_tag.text:
                                                err_found = err
                                                break

                            if err_found:
                                location = f"{name}!{cell_r}"
                                error_details[err_found].append(location)
                                total_errors += 1

                            elem.clear()

    except Exception as e:
        raise e

    return formula_count, error_details, total_errors


def recalc(filename, timeout=30):
    """
    Recalculate formulas in Excel file and report any errors
    
    Args:
        filename: Path to Excel file
        timeout: Maximum time to wait for recalculation (seconds)
    
    Returns:
        dict with error locations and counts
    """
    if not Path(filename).exists():
        return {'error': f'File {filename} does not exist'}
    
    abs_path = str(Path(filename).absolute())
    
    if not setup_libreoffice_macro():
        return {'error': 'Failed to setup LibreOffice macro'}
    
    cmd = [
        'soffice', '--headless', '--norestore',
        'vnd.sun.star.script:Standard.Module1.RecalculateAndSave?language=Basic&location=application',
        abs_path
    ]
    
    # Handle timeout command differences between Linux and macOS
    if platform.system() != 'Windows':
        timeout_cmd = 'timeout' if platform.system() == 'Linux' else None
        if platform.system() == 'Darwin':
            # Check if gtimeout is available on macOS
            try:
                subprocess.run(['gtimeout', '--version'], capture_output=True, timeout=1, check=False)
                timeout_cmd = 'gtimeout'
            except (FileNotFoundError, subprocess.TimeoutExpired):
                pass
        
        if timeout_cmd:
            cmd = [timeout_cmd, str(timeout)] + cmd
    
    result = subprocess.run(cmd, capture_output=True, text=True)
    
    if result.returncode != 0 and result.returncode != 124:  # 124 is timeout exit code
        error_msg = result.stderr or 'Unknown error during recalculation'
        if 'Module1' in error_msg or 'RecalculateAndSave' not in error_msg:
            return {'error': 'LibreOffice macro not configured properly'}
        else:
            return {'error': error_msg}
    
    # Check for Excel errors in the recalculated file
    try:
        formula_count, error_details, total_errors = scan_xlsx(filename)
        
        # Build result summary
        result = {
            'status': 'success' if total_errors == 0 else 'errors_found',
            'total_errors': total_errors,
            'error_summary': {}
        }
        
        # Add non-empty error categories
        for err_type, locations in error_details.items():
            if locations:
                result['error_summary'][err_type] = {
                    'count': len(locations),
                    'locations': locations[:20]  # Show up to 20 locations
                }
        
        result['total_formulas'] = formula_count
        
        return result
        
    except Exception as e:
        return {'error': str(e)}


def main():
    if len(sys.argv) < 2:
        print("Usage: python recalc.py <excel_file> [timeout_seconds]")
        print("\nRecalculates all formulas in an Excel file using LibreOffice")
        print("\nReturns JSON with error details:")
        print("  - status: 'success' or 'errors_found'")
        print("  - total_errors: Total number of Excel errors found")
        print("  - total_formulas: Number of formulas in the file")
        print("  - error_summary: Breakdown by error type with locations")
        print("    - #VALUE!, #DIV/0!, #REF!, #NAME?, #NULL!, #NUM!, #N/A")
        sys.exit(1)
    
    filename = sys.argv[1]
    timeout = int(sys.argv[2]) if len(sys.argv) > 2 else 30
    
    result = recalc(filename, timeout)
    print(json.dumps(result, indent=2))


if __name__ == '__main__':
    main()
