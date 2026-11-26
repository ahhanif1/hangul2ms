#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Hangul (.hwp 5.x) to Microsoft Word (.docx) Converter & Extension Engine.
Parses OLE compound HWP files, extracts styles, paragraphs, tables, images,
and synthesizes native Word OpenXML (.docx) documents.
"""

import sys
import os
import struct
import zlib
import olefile
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
import tempfile
import subprocess

# HWP 5.0 Tag IDs (HWPTAG_BEGIN = 0x10 = 16)
TAG_DOCUMENT_PROPERTIES = 16
TAG_ID_MAPPINGS = 17
TAG_BIN_DATA = 18
TAG_FACE_NAME = 19
TAG_BORDER_FILL = 20
TAG_CHAR_SHAPE = 21
TAG_PARA_SHAPE = 22
TAG_STYLE = 23

TAG_PARA_HEADER = 66
TAG_PARA_TEXT = 67
TAG_PARA_CHAR_SHAPE = 68
TAG_PARA_LINE_SEG = 69
TAG_PARA_RANGE_TAG = 70
TAG_CTRL_HEADER = 71
TAG_LIST_HEADER = 72
TAG_PAGE_DEF = 73
TAG_FOOTNOTE_SHAPE = 74
TAG_PAGE_BORDER_FILL = 75
TAG_SHAPE_COMPONENT = 76
TAG_TABLE = 77
TAG_SHAPE_LINE = 78
TAG_SHAPE_RECT = 79
TAG_SHAPE_ELLIPSE = 80
TAG_SHAPE_ARC = 81
TAG_SHAPE_POLYGON = 82
TAG_SHAPE_CURVE = 83
TAG_SHAPE_OLE = 84
TAG_SHAPE_PICTURE = 85
TAG_SHAPE_CONTAINER = 86

class RecordNode:
    """Represents a tagged record node in HWP stream hierarchy."""
    def __init__(self, tid, lvl, sz, data):
        self.tid = tid
        self.lvl = lvl
        self.sz = sz
        self.data = data
        self.children = []

class HwpDocInfo:
    """Stores styles, fonts, and shapes extracted from DocInfo stream."""
    def __init__(self):
        self.fonts = []          # List of font name strings
        self.char_shapes = []    # List of (font_id, size_pt, bold, italic, color_hex)
        self.para_shapes = []    # List of (alignment_enum, left_margin, right_margin, indent)
        self.bin_data = {}       # id -> filename in BinData

def parse_records(raw_data):
    """Parses raw decompressed stream into a list of (tid, lvl, sz, data)."""
    pos = 0
    records = []
    data_len = len(raw_data)
    while pos + 4 <= data_len:
        hdr = struct.unpack('<I', raw_data[pos:pos+4])[0]
        tid = hdr & 0x3FF
        lvl = (hdr >> 10) & 0x3FF
        sz = (hdr >> 20) & 0xFFF
        pos += 4
        if sz == 0xFFF:
            if pos + 4 <= data_len:
                sz = struct.unpack('<I', raw_data[pos:pos+4])[0]
                pos += 4
            else:
                break
        if pos + sz > data_len:
            data = raw_data[pos:]
            records.append((tid, lvl, len(data), data))
            break
        data = raw_data[pos:pos+sz]
        records.append((tid, lvl, sz, data))
        pos += sz
    return records

def build_tree(records):
    """Builds hierarchical tree from flat record list based on record level."""
    root = RecordNode(-1, -1, 0, b'')
    stack = [root]
    for tid, lvl, sz, data in records:
        node = RecordNode(tid, lvl, sz, data)
        while stack and stack[-1].lvl >= lvl:
            stack.pop()
        stack[-1].children.append(node)
        stack.append(node)
    return root

def parse_doc_info(ole, is_compressed):
    """Extracts font names, character shapes, and paragraph shapes from DocInfo."""
    info = HwpDocInfo()
    if not ole.exists('DocInfo'):
        return info

    raw = ole.openstream('DocInfo').read()
    if is_compressed:
        try:
            raw = zlib.decompress(raw, -15)
        except Exception:
            return info

    records = parse_records(raw)
    for tid, lvl, sz, data in records:
        if tid == TAG_FACE_NAME:
            if len(data) >= 3:
                name_len = struct.unpack('<H', data[1:3])[0]
                name = data[3:3+name_len*2].decode('utf-16le', errors='ignore')
                info.fonts.append(name)
        elif tid == TAG_CHAR_SHAPE:
            # 7 font IDs (14 bytes)
            font_id = struct.unpack('<H', data[:2])[0] if len(data) >= 2 else 0
            base_size = 10.0
            bold = False
            italic = False
            color = '000000'
            if len(data) >= 46:
                base_size = max(5.0, struct.unpack('<i', data[42:46])[0] / 100.0)
            if len(data) >= 50:
                prop = struct.unpack('<I', data[46:50])[0]
                bold = bool(prop & 1)
                italic = bool(prop & 2)
            if len(data) >= 58:
                c_val = struct.unpack('<I', data[54:58])[0] & 0xFFFFFF
                # BGR to RGB
                r = c_val & 0xFF
                g = (c_val >> 8) & 0xFF
                b = (c_val >> 16) & 0xFF
                color = f'{r:02x}{g:02x}{b:02x}'
            info.char_shapes.append((font_id, base_size, bold, italic, color))
        elif tid == TAG_PARA_SHAPE:
            align = WD_ALIGN_PARAGRAPH.LEFT
            if len(data) >= 4:
                prop1 = struct.unpack('<I', data[:4])[0]
                a_code = (prop1 >> 2) & 0x7
                if a_code == 0:
                    align = WD_ALIGN_PARAGRAPH.JUSTIFY
                elif a_code == 1:
                    align = WD_ALIGN_PARAGRAPH.LEFT
                elif a_code == 2:
                    align = WD_ALIGN_PARAGRAPH.RIGHT
                elif a_code == 3:
                    align = WD_ALIGN_PARAGRAPH.CENTER
                elif a_code == 4:
                    align = WD_ALIGN_PARAGRAPH.DISTRIBUTE
            info.para_shapes.append(align)

    # BinData streams
    for item in ole.listdir():
        if len(item) == 2 and item[0] == 'BinData':
            info.bin_data[item[1]] = item[1]

    return info

def parse_para_text_chars(data):
    """
    Parses UTF-16LE text in HWPTAG_PARA_TEXT,
    skipping 16-byte extended controls and returning (char_position, text_run).
    """
    i = 0
    chars = []
    # Extended control codes with 16-byte total structure
    EXT_CODES = {1, 2, 3, 11, 12, 13, 14, 15, 16, 17, 18, 21, 22, 23}
    data_len = len(data)
    
    while i < data_len:
        if i + 2 > data_len:
            break
        code = struct.unpack('<H', data[i:i+2])[0]
        if code in EXT_CODES:
            i += 16
        elif code == 9: # Tab
            chars.append('\t')
            i += 2
        elif code == 10: # Line feed
            chars.append('\n')
            i += 2
        elif code in (30, 31): # Non-breaking space
            chars.append(' ')
            i += 2
        elif code < 32:
            i += 2
        else:
            if not (0xD800 <= code <= 0xDFFF):
                chars.append(chr(code))
            i += 2
    return ''.join(chars)

def set_cell_border(cell, **kwargs):
    """
    Sets cell borders in docx table cell.
    kwargs: top, bottom, left, right with values like {"sz": 4, "val": "single", "color": "D3D3D3"}
    """
    tcPr = cell._element.get_or_add_tcPr()
    tcBorders = parse_xml(r'''
        <w:tcBorders {} >
            <w:top w:val="{top_val}" w:sz="{top_sz}" w:space="0" w:color="{top_color}"/>
            <w:left w:val="{left_val}" w:sz="{left_sz}" w:space="0" w:color="{left_color}"/>
            <w:bottom w:val="{bottom_val}" w:sz="{bottom_sz}" w:space="0" w:color="{bottom_color}"/>
            <w:right w:val="{right_val}" w:sz="{right_sz}" w:space="0" w:color="{right_color}"/>
        </w:tcBorders>
    '''.format(
        nsdecls('w'),
        top_val=kwargs.get('top_val', 'single'),
        top_sz=kwargs.get('top_sz', '4'),
        top_color=kwargs.get('top_color', 'B0B0B0'),
        left_val=kwargs.get('left_val', 'single'),
        left_sz=kwargs.get('left_sz', '4'),
        left_color=kwargs.get('left_color', 'B0B0B0'),
        bottom_val=kwargs.get('bottom_val', 'single'),
        bottom_sz=kwargs.get('bottom_sz', '4'),
        bottom_color=kwargs.get('bottom_color', 'B0B0B0'),
        right_val=kwargs.get('right_val', 'single'),
        right_sz=kwargs.get('right_sz', '4'),
        right_color=kwargs.get('right_color', 'B0B0B0')
    ))
    tcPr.append(tcBorders)

def set_cell_shading(cell, color_hex):
    """Sets cell background shading color in docx table cell."""
    tcPr = cell._element.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    tcPr.append(shd)

def render_paragraph(doc_or_cell, para_node, doc_info):
    """Renders a single HWP paragraph node into a python-docx container."""
    # Find text and char shapes
    text_data = None
    char_shapes_runs = []
    controls = []
    para_shape_id = 0

    if len(para_node.data) >= 12:
        para_shape_id = struct.unpack('<H', para_node.data[8:10])[0]

    for child in para_node.children:
        if child.tid == TAG_PARA_TEXT:
            text_data = child.data
        elif child.tid == TAG_PARA_CHAR_SHAPE:
            # list of (char_pos, shape_id)
            pos = 0
            while pos + 8 <= len(child.data):
                char_pos, shape_id = struct.unpack('<II', child.data[pos:pos+8])
                char_shapes_runs.append((char_pos, shape_id))
                pos += 8
        elif child.tid == TAG_CTRL_HEADER:
            controls.append(child)

    text = parse_para_text_chars(text_data) if text_data else ''

    # Add paragraph if there is text or if no controls
    p = None
    if text.strip() or not controls:
        p = doc_or_cell.add_paragraph()
        # Set alignment
        if para_shape_id < len(doc_info.para_shapes):
            p.alignment = doc_info.para_shapes[para_shape_id]
        else:
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT

        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing = 1.15

        if text:
            # Format runs
            # If we have char_shapes, pick default or first
            font_name = 'Malgun Gothic'
            font_size = 10.0
            bold = False
            italic = False
            color = '000000'

            if char_shapes_runs:
                shape_id = char_shapes_runs[0][1]
                if shape_id < len(doc_info.char_shapes):
                    fid, fsz, fbold, fital, fcol = doc_info.char_shapes[shape_id]
                    font_size = fsz
                    bold = fbold
                    italic = fital
                    color = fcol
                    if fid < len(doc_info.fonts):
                        font_name = doc_info.fonts[fid]

            run = p.add_run(text)
            run.font.name = font_name
            run.font.size = Pt(font_size)
            run.bold = bold
            run.italic = italic
            if color and color != '000000':
                try:
                    r = int(color[0:2], 16)
                    g = int(color[2:4], 16)
                    b = int(color[4:6], 16)
                    run.font.color.rgb = RGBColor(r, g, b)
                except Exception:
                    pass

    # Process controls (Tables, Pictures)
    for ctrl in controls:
        if len(ctrl.data) >= 4:
            ctrl_id = ctrl.data[:4][::-1]
            if ctrl_id == b'tbl ':
                render_table(doc_or_cell, ctrl, doc_info)

def render_table(doc_or_container, tbl_ctrl, doc_info):
    """Renders a HWP table control node into a Word table."""
    # Find HWPTAG_TABLE properties
    num_rows = 0
    num_cols = 0
    for child in tbl_ctrl.children:
        if child.tid == TAG_TABLE:
            if len(child.data) >= 8:
                num_rows, num_cols = struct.unpack('<HH', child.data[4:8])
            break

    if num_rows <= 0 or num_cols <= 0:
        return

    # python-docx add_table
    try:
        table = doc_or_container.add_table(rows=num_rows, cols=num_cols)
    except Exception:
        return

    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True

    # Parse cells
    # Each cell is a sequence starting with TAG_LIST_HEADER (72)
    # followed by its child paragraphs
    cells_data = []
    current_cell_hdr = None
    current_paras = []

    for child in tbl_ctrl.children:
        if child.tid == TAG_LIST_HEADER:
            if current_cell_hdr is not None:
                cells_data.append((current_cell_hdr, current_paras))
            current_cell_hdr = child
            current_paras = []
        elif child.tid == TAG_PARA_HEADER:
            current_paras.append(child)

    if current_cell_hdr is not None:
        cells_data.append((current_cell_hdr, current_paras))

    for cell_hdr, paras in cells_data:
        if len(cell_hdr.data) < 16:
            continue
        col_addr, row_addr, col_span, row_span = struct.unpack('<HHHH', cell_hdr.data[8:16])
        if row_addr >= num_rows or col_addr >= num_cols:
            continue

        # Cell merging
        try:
            target_cell = table.cell(row_addr, col_addr)
            if col_span > 1 or row_span > 1:
                end_row = min(num_rows - 1, row_addr + row_span - 1)
                end_col = min(num_cols - 1, col_addr + col_span - 1)
                other_cell = table.cell(end_row, end_col)
                target_cell = target_cell.merge(other_cell)
        except Exception:
            target_cell = table.cell(row_addr, col_addr)

        # Style borders and vertical align
        target_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_border(target_cell, top_sz='4', bottom_sz='4', left_sz='4', right_sz='4',
                        top_color='B0B0B0', bottom_color='B0B0B0', left_color='B0B0B0', right_color='B0B0B0')

        # Clean existing empty paragraph in cell
        if target_cell.paragraphs and not target_cell.paragraphs[0].text:
            p_to_use = target_cell.paragraphs[0]
        else:
            p_to_use = None

        first = True
        for p_node in paras:
            if first and p_to_use is not None:
                # render into existing p
                text_data = None
                para_shape_id = 0
                if len(p_node.data) >= 12:
                    para_shape_id = struct.unpack('<H', p_node.data[8:10])[0]
                for sc in p_node.children:
                    if sc.tid == TAG_PARA_TEXT:
                        text_data = sc.data
                txt = parse_para_text_chars(text_data) if text_data else ''
                p_to_use.paragraph_format.space_before = Pt(1)
                p_to_use.paragraph_format.space_after = Pt(1)
                p_to_use.paragraph_format.line_spacing = 1.15
                if para_shape_id < len(doc_info.para_shapes):
                    p_to_use.alignment = doc_info.para_shapes[para_shape_id]
                if txt:
                    r = p_to_use.add_run(txt)
                    r.font.name = 'Malgun Gothic'
                    r.font.size = Pt(9.5)
                # render subcontrols
                for sc in p_node.children:
                    if sc.tid == TAG_CTRL_HEADER and len(sc.data) >= 4 and sc.data[:4][::-1] == b'tbl ':
                        render_table(target_cell, sc, doc_info)
                first = False
            else:
                render_paragraph(target_cell, p_node, doc_info)

    # Add spacing after table
    doc_or_container.add_paragraph().paragraph_format.space_after = Pt(4)

def convert_hwp_to_docx(hwp_path, docx_path=None):
    """
    Main conversion entry point. Converts an input .hwp file to .docx.
    Returns the absolute path to the generated .docx file.
    """
    hwp_path = os.path.abspath(hwp_path)
    if not os.path.exists(hwp_path):
        raise FileNotFoundError(f"File not found: {hwp_path}")

    if docx_path is None:
        docx_path = os.path.splitext(hwp_path)[0] + '.docx'
    docx_path = os.path.abspath(docx_path)

    ole = olefile.OleFileIO(hwp_path)
    header = ole.openstream('FileHeader').read()
    signature = header[:32].decode('ascii', errors='ignore')
    if 'HWP Document File' not in signature:
        raise ValueError(f"Not a valid HWP 5.0 file: {hwp_path}")

    is_compressed = (header[36] & 1) != 0
    doc_info = parse_doc_info(ole, is_compressed)

    doc = Document()

    # Set standard Korean page margins (20mm ~ 0.79 inch)
    for section in doc.sections:
        section.top_margin = Inches(0.75)
        section.bottom_margin = Inches(0.75)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)

    # Find BodyText sections
    section_streams = sorted([s for s in ole.listdir() if s[0] == 'BodyText'], key=lambda x: x[1])

    for s_entry in section_streams:
        raw = ole.openstream(s_entry).read()
        if is_compressed:
            try:
                raw = zlib.decompress(raw, -15)
            except Exception as e:
                print(f"[Warning] Failed to decompress {s_entry}: {e}")
                continue

        records = parse_records(raw)
        root = build_tree(records)

        for child in root.children:
            if child.tid == TAG_PARA_HEADER:
                render_paragraph(doc, child, doc_info)

    doc.save(docx_path)
    print(f"[Success] Converted: '{os.path.basename(hwp_path)}' -> '{os.path.basename(docx_path)}'")
    return docx_path

def main():
    import argparse
    parser = argparse.ArgumentParser(description="Hangul (.hwp) to Word (.docx) Converter")
    parser.add_argument("input", nargs="?", help="HWP file or directory to convert")
    parser.add_argument("output", nargs="?", help="Output DOCX file path")
    parser.add_argument("--batch", action="store_true", help="Batch convert all .hwp in folder")
    parser.add_argument("--open-in-word", action="store_true", help="Launch Microsoft Word after conversion")

    args = parser.parse_args()

    if not args.input:
        # Default to current directory
        target = os.getcwd()
    else:
        target = args.input

    if os.path.isdir(target) or args.batch:
        folder = target if os.path.isdir(target) else os.path.dirname(target)
        hwp_files = [f for f in os.listdir(folder) if f.lower().endswith('.hwp')]
        print(f"Found {len(hwp_files)} HWP files in {folder}")
        for f in hwp_files:
            in_file = os.path.join(folder, f)
            out_file = os.path.splitext(in_file)[0] + '.docx'
            try:
                convert_hwp_to_docx(in_file, out_file)
            except Exception as e:
                print(f"[Error] Failed to convert {f}: {e}")
    else:
        out_docx = convert_hwp_to_docx(target, args.output)
        if args.open_in_word:
            # Launch Word with WINWORD.EXE
            winword = r"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE"
            if os.path.exists(winword):
                subprocess.Popen([winword, out_docx])
            else:
                os.startfile(out_docx)

if __name__ == "__main__":
    main()
