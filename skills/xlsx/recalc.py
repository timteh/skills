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


def fast_scan_xlsx(filename):
    """
    Scans an XLSX file for formulas and errors using direct XML parsing.
    Faster than openpyxl as it avoids building the full object model.

    Returns:
        tuple: (total_errors, error_details, formula_count)
    """
    excel_errors = ['#VALUE!', '#DIV/0!', '#REF!', '#NAME?', '#NULL!', '#NUM!', '#N/A']
    error_details = {err: [] for err in excel_errors}
    total_errors = 0
    formula_count = 0

    try:
        with zipfile.ZipFile(filename) as z:
            # 1. Parse shared strings to find error strings
            # Map shared string index -> error string (if it contains one)
            shared_strings_errors = {}
            if 'xl/sharedStrings.xml' in z.namelist():
                with z.open('xl/sharedStrings.xml') as f:
                    string_index = 0
                    for event, elem in ET.iterparse(f):
                        if elem.tag.endswith('}si'):
                            text_content = "".join(elem.itertext())
                            for err in excel_errors:
                                if err in text_content:
                                    shared_strings_errors[string_index] = err
                                    break
                            string_index += 1
                            elem.clear()

            # 2. Map Sheet Names to Filenames
            # Parse xl/_rels/workbook.xml.rels to get rId -> Target
            rels = {}
            if 'xl/_rels/workbook.xml.rels' in z.namelist():
                with z.open('xl/_rels/workbook.xml.rels') as f:
                    tree = ET.parse(f)
                    root = tree.getroot()
                    for child in root:
                        rid = child.get('Id')
                        target = child.get('Target')
                        if rid and target:
                            rels[rid] = target

            # Parse xl/workbook.xml to get sheet name -> rId
            sheet_files = {} # name -> filename
            if 'xl/workbook.xml' in z.namelist():
                with z.open('xl/workbook.xml') as f:
                    tree = ET.parse(f)
                    root = tree.getroot()
                    sheets_node = None
                    for child in root:
                        if child.tag.endswith('}sheets'):
                            sheets_node = child
                            break

                    if sheets_node:
                        for sheet in sheets_node:
                            name = sheet.get('name')
                            rid = None
                            for k, v in sheet.attrib.items():
                                if k.endswith('id'):
                                    rid = v
                                    break

                            if name and rid and rid in rels:
                                target = rels[rid]
                                if target.startswith('/'):
                                    target = target[1:]
                                else:
                                    target = 'xl/' + target
                                sheet_files[name] = target

            # Fallback if mapping failed
            if not sheet_files:
                for n in z.namelist():
                    if n.startswith('xl/worksheets/sheet') and n.endswith('.xml'):
                        # Best guess name
                        name = Path(n).stem.capitalize()
                        sheet_files[name] = n

            # 3. Iterate Sheets
            for sheet_name, sheet_file in sheet_files.items():
                if sheet_file not in z.namelist():
                    continue

                with z.open(sheet_file) as f:
                    for event, elem in ET.iterparse(f):
                        if event == 'end' and elem.tag.endswith('}c'):
                            # Check for Formula
                            has_formula = False
                            for child in elem:
                                if child.tag.endswith('}f'):
                                    has_formula = True
                                    break

                            if has_formula:
                                formula_count += 1

                            # Check for Error
                            cell_type = elem.get('t')
                            is_error = False
                            detected_err = None

                            # Helper to get children
                            v_node = None
                            is_node = None
                            for child in elem:
                                if child.tag.endswith('}v'):
                                    v_node = child
                                elif child.tag.endswith('}is'):
                                    is_node = child

                            if cell_type == 'e':
                                # Explicit error type. Value is the error string.
                                if v_node is not None and v_node.text:
                                    detected_err = v_node.text
                                    is_error = True

                            elif cell_type == 's':
                                # Shared string
                                if v_node is not None and v_node.text:
                                    try:
                                        idx = int(v_node.text)
                                        if idx in shared_strings_errors:
                                            is_error = True
                                            detected_err = shared_strings_errors[idx]
                                    except ValueError:
                                        pass

                            elif cell_type == 'inlineStr':
                                # Inline string
                                if is_node is not None:
                                    text_content = "".join(is_node.itertext())
                                    for err in excel_errors:
                                        if err in text_content:
                                            is_error = True
                                            detected_err = err
                                            break

                            elif cell_type == 'str':
                                # Formula string result
                                if v_node is not None and v_node.text:
                                    for err in excel_errors:
                                        if err in v_node.text:
                                            is_error = True
                                            detected_err = err
                                            break

                            if is_error:
                                total_errors += 1
                                loc = elem.get('r')
                                if loc:
                                    full_loc = f"{sheet_name}!{loc}"
                                    if detected_err and detected_err in error_details:
                                        error_details[detected_err].append(full_loc)
                                    else:
                                        # Fallback logic if we know it's an error but don't have the string
                                        # (shouldn't happen with above logic, but safe to ignore or dump in first category)
                                        pass

                            elem.clear()

    except Exception:
        # In case of malformed XML or other issues, return what we have or re-raise?
        # The caller expects a clean result or handles exception.
        raise

    return total_errors, error_details, formula_count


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
        # Scan using fast XML parsing
        total_errors, error_details, formula_count = fast_scan_xlsx(filename)
        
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
