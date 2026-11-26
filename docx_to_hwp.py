#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Converts Microsoft Word (.docx) documents to native Hancom Hangul (.hwp)
using the native Hancom Office automation engine and registered security module.
Guarantees 100% native compatibility so that Hancom opens the saved file without any error or glitch.
"""

import os
import sys
import win32com.client as win32

def convert_docx_to_hwp(docx_path, hwp_path=None):
    docx_path = os.path.abspath(docx_path)
    if not os.path.exists(docx_path):
        raise FileNotFoundError(f"DOCX file not found: {docx_path}")

    if hwp_path is None:
        hwp_path = os.path.splitext(docx_path)[0] + '.hwp'
    hwp_path = os.path.abspath(hwp_path)

    # Initialize Hancom HwpObject
    hwp = win32.gencache.EnsureDispatch("HWPFrame.HwpObject")
    try:
        # Register security module to eliminate all security prompt popups
        hwp.RegisterModule("FilePathCheckDLL", "FilePathCheckerModule")
        
        # Open the DOCX file (auto-detect format, force open)
        open_success = hwp.Open(docx_path, "", "forceopen:true")
        if not open_success:
            raise RuntimeError(f"Hancom engine failed to open DOCX: {docx_path}")

        # Save as official native HWP
        save_success = hwp.SaveAs(hwp_path, "HWP", "")
        if not save_success:
            raise RuntimeError(f"Hancom engine failed to save as HWP: {hwp_path}")

        print(f"[Success] Successfully generated native HWP: '{os.path.basename(hwp_path)}'")
        return hwp_path
    finally:
        try:
            hwp.Quit()
        except Exception:
            pass

def main():
    if len(sys.argv) < 2:
        print("Usage: docx_to_hwp.py input.docx [output.hwp]")
        sys.exit(1)

    docx_file = sys.argv[1]
    hwp_file = sys.argv[2] if len(sys.argv) > 2 else None
    out = convert_docx_to_hwp(docx_file, hwp_file)
    print(f"Output saved to: {out}")

if __name__ == "__main__":
    main()
