
import os
import io
import json
import re
from docx import Document
from docx.shared import Pt, Inches, RGBColor, Cm, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

UPLOAD_FOLDER = '/tmp'
def detect_section_orientation(section):
    """
    Detect whether an individual section is 'portrait' or 'landscape'.
    Uses effective dimensions (page_width vs page_height) as primary ground truth,
    and inspects OOXML w:pgSz (w:w, w:h, w:orient) and python-docx section.orientation
    as secondary/fallback indicators.
    """
    from docx.enum.section import WD_ORIENTATION
    width = getattr(section, 'page_width', None)
    height = getattr(section, 'page_height', None)
    xml_orient = None
    xml_w = None
    xml_h = None
    try:
        sectPr = getattr(section, '_sectPr', None)
        if sectPr is not None:
            pgSz = sectPr.find(qn('w:pgSz'))
            if pgSz is not None:
                xml_orient = (pgSz.get(qn('w:orient')) or '').lower()
                w_str = pgSz.get(qn('w:w'))
                h_str = pgSz.get(qn('w:h'))
                if w_str and w_str.isdigit():
                    xml_w = int(w_str)
                if h_str and h_str.isdigit():
                    xml_h = int(h_str)
    except Exception:
        pass
    if width is not None and height is not None and (width > 0) and (height > 0):
        if width > height:
            return 'landscape'
        elif height > width:
            return 'portrait'
    if xml_w is not None and xml_h is not None and (xml_w > 0) and (xml_h > 0):
        if xml_w > xml_h:
            return 'landscape'
        elif xml_h > xml_w:
            return 'portrait'
    if xml_orient == 'landscape':
        return 'landscape'
    elif xml_orient == 'portrait':
        return 'portrait'
    try:
        if section.orientation == WD_ORIENTATION.LANDSCAPE:
            return 'landscape'
        elif section.orientation == WD_ORIENTATION.PORTRAIT:
            return 'portrait'
    except Exception:
        pass
    return 'portrait'

def detect_document_orientation(doc_or_path):
    """
    Analyzes all sections of a document and returns a summary dict:
    {
        'summary': 'portrait' | 'landscape' | 'mixed',
        'portrait_count': int,
        'landscape_count': int,
        'total_sections': int,
        'sections': list of 'portrait'/'landscape'
    }
    """
    if isinstance(doc_or_path, str):
        doc = Document(doc_or_path)
    else:
        doc = doc_or_path
    sections_info = []
    p_count = 0
    l_count = 0
    for section in doc.sections:
        orient = detect_section_orientation(section)
        sections_info.append(orient)
        if orient == 'landscape':
            l_count += 1
        else:
            p_count += 1
    total = len(sections_info)
    if l_count == 0:
        summary = 'portrait'
    elif p_count == 0:
        summary = 'landscape'
    else:
        summary = 'mixed'
    return {'summary': summary, 'portrait_count': p_count, 'landscape_count': l_count, 'total_sections': total, 'sections': sections_info}

def hex_to_rgb(hex_code):
    hex_code = hex_code.lstrip('#')
    return tuple((int(hex_code[i:i + 2], 16) for i in (0, 2, 4)))

def set_cell_border(cell, **kwargs):
    """Set borders on a table cell. Pass top/bottom/left/right as dicts with val, sz, color."""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for edge in ('top', 'left', 'bottom', 'right'):
        if edge in kwargs:
            element = OxmlElement('w:{}'.format(edge))
            for attr_name, attr_val in kwargs[edge].items():
                element.set(qn('w:{}'.format(attr_name)), attr_val)
            tcBorders.append(element)
    tcPr.append(tcBorders)

def border_style_to_val(style):
    mapping = {'single': 'single', 'thick': 'thick', 'dashed': 'dashed', 'none': 'nil'}
    return mapping.get(style, 'single')

def get_image_natural_dimensions(image_path):
    """Return (width_px, height_px) of image file using PIL. Return (None, None) if unavailable."""
    if not image_path or not os.path.exists(image_path):
        return (None, None)
    try:
        from PIL import Image as _PIL_Image
        with _PIL_Image.open(image_path) as img:
            return img.size
    except Exception:
        return (None, None)

def trim_header_image(image_bytes):
    """
    Trims empty white/transparent space from bottom of header image.
    Conserves logos, text, and institutional geometric elements (including light gray).
    Maintains full original width and visual aspect ratio.
    Returns (trimmed_bytes, (orig_w, trimmed_h), (orig_w, orig_h)).
    """
    try:
        from PIL import Image as _PIL_Image
        import io as _io
        im = _PIL_Image.open(_io.BytesIO(image_bytes)).convert('RGBA')
        w, h = im.size
        last_content_y = 0
        for y in range(h - 1, -1, -1):
            has_content = False
            for x in range(w):
                r, g, b, a = im.getpixel((x, y))
                if a > 15 and (r < 252 or g < 252 or b < 252):
                    has_content = True
                    break
            if has_content:
                last_content_y = y
                break
        cut_y = min(h, last_content_y + 1 + 4)
        cropped = im.crop((0, 0, w, cut_y))
        out = _io.BytesIO()
        cropped.save(out, format='PNG')
        return (out.getvalue(), (w, cut_y), (w, h))
    except Exception:
        return (image_bytes, (1000, 200), (1000, 200))

def trim_footer_image(image_bytes):
    """
    Trims empty white/transparent space from top of footer image.
    Preserves the entire institutional colored stripe at the bottom.
    Maintains full original width and visual aspect ratio.
    Returns (trimmed_bytes, (orig_w, trimmed_h), (orig_w, orig_h)).
    """
    try:
        from PIL import Image as _PIL_Image
        import io as _io
        im = _PIL_Image.open(_io.BytesIO(image_bytes)).convert('RGBA')
        w, h = im.size
        first_content_y = h - 1
        for y in range(h):
            has_content = False
            for x in range(w):
                r, g, b, a = im.getpixel((x, y))
                if a > 15 and (r < 252 or g < 252 or b < 252):
                    has_content = True
                    break
            if has_content:
                first_content_y = y
                break
        start_y = max(0, first_content_y - 4)
        cropped = im.crop((0, start_y, w, h))
        out = _io.BytesIO()
        cropped.save(out, format='PNG')
        return (out.getvalue(), (w, h - start_y), (w, h))
    except Exception:
        return (image_bytes, (1000, 50), (1000, 50))

def get_image_visual_dimensions(image_path, role='header'):
    """Return (width_px, effective_visual_height_px) after trimming unused white space."""
    if not image_path or not os.path.exists(image_path):
        return (None, None)
    try:
        with open(image_path, 'rb') as f:
            raw_bytes = f.read()
        ext = os.path.splitext(image_path)[1].lower()
        if ext in ('.png', '.jpg', '.jpeg', '.gif', '.bmp'):
            if role == 'footer':
                _, (w, h), _ = trim_footer_image(raw_bytes)
            else:
                _, (w, h), _ = trim_header_image(raw_bytes)
            return (w, h)
        else:
            return get_image_natural_dimensions(image_path)
    except Exception:
        return get_image_natural_dimensions(image_path)
ASSETS_META_FILE = 'assets_meta.json'

def _get_assets_meta_path():
    upload_folder = app.config.get('UPLOAD_FOLDER', UPLOAD_FOLDER)
    return os.path.join(upload_folder, ASSETS_META_FILE)

def load_assets_metadata():
    """Load assets_meta.json dictionary or return empty dict."""
    p = _get_assets_meta_path()
    if os.path.exists(p):
        try:
            with open(p, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            pass
    return {}

def save_assets_metadata(meta):
    """Save assets_meta.json to disk."""
    p = _get_assets_meta_path()
    try:
        with open(p, 'w', encoding='utf-8') as f:
            json.dump(meta, f, indent=2, ensure_ascii=False)
    except Exception as e:
        print(f'[ASSET META SAVE ERROR] {e}')

def compute_image_metadata(filepath, original_name=None, slot_key=''):
    """Calculate original dimensions, trimmed dimensions, SHA-256 hash, and physical dimensions."""
    if not filepath or not os.path.exists(filepath):
        return None
    try:
        import hashlib
        with open(filepath, 'rb') as f:
            raw_bytes = f.read()
        sha = hashlib.sha256(raw_bytes).hexdigest()
        ext = os.path.splitext(filepath)[1].lower()
        role = 'header' if 'header' in slot_key else 'footer' if 'footer' in slot_key else 'cover' if 'cover' in slot_key else 'backpage'
        orig_w, orig_h = (0, 0)
        trimmed_w, trimmed_h = (0, 0)
        if ext in ('.png', '.jpg', '.jpeg', '.gif', '.bmp'):
            from PIL import Image as _PIL_Image
            import io as _io
            with _PIL_Image.open(_io.BytesIO(raw_bytes)) as im:
                orig_w, orig_h = im.size
            if role == 'header':
                _, (trimmed_w, trimmed_h), _ = trim_header_image(raw_bytes)
            elif role == 'footer':
                _, (trimmed_w, trimmed_h), _ = trim_footer_image(raw_bytes)
            else:
                trimmed_w, trimmed_h = (orig_w, orig_h)
        else:
            orig_w, orig_h = get_image_natural_dimensions(filepath)
            trimmed_w, trimmed_h = (orig_w, orig_h)
        mtime = int(os.path.getmtime(filepath))
        fname = os.path.basename(filepath)
        orig_display_name = original_name or fname
        paper_widths = {'letter_portrait': 21.59, 'letter_landscape': 27.94, 'a4_portrait': 21.0, 'a4_landscape': 29.7}
        phys = {}
        for p_k, pw_cm in paper_widths.items():
            if orig_w and orig_w > 0:
                h_cm = round(pw_cm * orig_h / orig_w, 2)
                th_cm = round(pw_cm * trimmed_h / orig_w, 2)
                phys[p_k] = {'width_cm': pw_cm, 'height_cm': h_cm, 'trimmed_height_cm': th_cm}
        return {'slot': slot_key, 'filename': fname, 'original_name': orig_display_name, 'width': orig_w, 'height': orig_h, 'trimmed_width': trimmed_w, 'trimmed_height': trimmed_h, 'sha256': sha, 'version': sha[:8], 'timestamp': mtime, 'physical': phys}
    except Exception as e:
        print(f'[METADATA CALC ERROR] {filepath}: {e}')
        return None

def get_current_assets_metadata():
    """Return complete metadata dictionary for all active slots."""
    upload_folder = app.config.get('UPLOAD_FOLDER', UPLOAD_FOLDER)
    meta = load_assets_metadata()
    slots = {'cover': 'custom_cover', 'header': 'custom_header', 'footer': 'custom_footer', 'backpage': 'custom_backpage', 'cover_landscape': 'custom_cover_landscape', 'header_landscape': 'custom_header_landscape', 'footer_landscape': 'custom_footer_landscape', 'backpage_landscape': 'custom_backpage_landscape'}
    exts = ['.png', '.jpg', '.jpeg', '.gif', '.webp', '.emf', '.wmf']
    changed = False
    for slot, base in slots.items():
        found_path = None
        for ext in exts:
            p = os.path.join(upload_folder, base + ext)
            if os.path.exists(p):
                found_path = p
                break
        if found_path:
            mtime = int(os.path.getmtime(found_path))
            if slot not in meta or meta[slot].get('timestamp') != mtime or meta[slot].get('filename') != os.path.basename(found_path):
                orig_name = meta.get(slot, {}).get('original_name')
                slot_m = compute_image_metadata(found_path, original_name=orig_name, slot_key=slot)
                if slot_m:
                    meta[slot] = slot_m
                    changed = True
        elif slot in meta:
            del meta[slot]
            changed = True
    if changed:
        save_assets_metadata(meta)
    return meta

def update_slot_metadata(slot_key, original_name, filepath):
    meta = load_assets_metadata()
    slot_m = compute_image_metadata(filepath, original_name=original_name, slot_key=slot_key)
    if slot_m:
        meta[slot_key] = slot_m
        save_assets_metadata(meta)
    return slot_m

def delete_slot_metadata(slot_key):
    meta = load_assets_metadata()
    if slot_key in meta:
        del meta[slot_key]
        save_assets_metadata(meta)

def embed_header_image(doc, target_orientations=None):
    """Embed header image (PNG/JPG/EMF/WMF) into every section's header matching section orientation."""
    upload_folder = app.config['UPLOAD_FOLDER']
    header_paths = {'portrait': None, 'landscape': None}
    header_exts = {'portrait': None, 'landscape': None}
    for ext in ('.png', '.jpg', '.jpeg', '.emf', '.wmf', '.gif', '.bmp'):
        cand_p = os.path.join(upload_folder, 'custom_header{}'.format(ext))
        if not header_paths['portrait'] and os.path.exists(cand_p):
            header_paths['portrait'] = cand_p
            header_exts['portrait'] = ext.lower()
        cand_l = os.path.join(upload_folder, 'custom_header_landscape{}'.format(ext))
        if not header_paths['landscape'] and os.path.exists(cand_l):
            header_paths['landscape'] = cand_l
            header_exts['landscape'] = ext.lower()
    try:
        num_body = len(target_orientations) if target_orientations else len(doc.sections)
        for i, section in enumerate(doc.sections):
            if target_orientations and i >= num_body:
                section.header.is_linked_to_previous = False
                continue
            section.header.is_linked_to_previous = False
            section.header_distance = Cm(0)
            header = section.header
            if target_orientations and i < len(target_orientations):
                orient = target_orientations[i]
            else:
                orient = detect_section_orientation(section)
            header_path = header_paths.get(orient)
            header_ext = header_exts.get(orient)
            for para in header.paragraphs:
                p = para._p
                for child in list(p):
                    p.remove(child)
            if not header_path:
                continue
            if header.paragraphs:
                para = header.paragraphs[0]
            else:
                para = header.add_paragraph()
            pf = para.paragraph_format
            pf.left_indent = Cm(0)
            pf.right_indent = Cm(0)
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            page_width = section.page_width or (Inches(11) if orient == 'landscape' else Inches(8.5))
            is_vector = header_ext in ('.emf', '.wmf')
            if not is_vector:
                _embed_raster_behind_text(para, header_path, header_ext, width_emu=page_width)
            else:
                _embed_vector_image(para, header_path, header_ext, width_emu=page_width)
    except Exception as e:
        print('Header embedding error: {}'.format(e))

def clean_footers(doc):
    """Remove all content from footers in all sections (prepare for clean insertion)."""
    for section in doc.sections:
        section.footer.is_linked_to_previous = False
        footer = section.footer
        for para in list(footer.paragraphs):
            p = para._p
            if p.getparent() is not None:
                p.getparent().remove(p)

def embed_footer_image(doc, target_orientations=None):
    """Embed footer image (PNG/JPG/EMF/WMF) into every section's footer matching section orientation."""
    upload_folder = app.config['UPLOAD_FOLDER']
    footer_paths = {'portrait': None, 'landscape': None}
    footer_exts = {'portrait': None, 'landscape': None}
    for ext in ('.png', '.jpg', '.jpeg', '.emf', '.wmf', '.gif', '.bmp'):
        cand_p = os.path.join(upload_folder, 'custom_footer{}'.format(ext))
        if not footer_paths['portrait'] and os.path.exists(cand_p):
            footer_paths['portrait'] = cand_p
            footer_exts['portrait'] = ext.lower()
        cand_l = os.path.join(upload_folder, 'custom_footer_landscape{}'.format(ext))
        if not footer_paths['landscape'] and os.path.exists(cand_l):
            footer_paths['landscape'] = cand_l
            footer_exts['landscape'] = ext.lower()
    try:
        num_body = len(target_orientations) if target_orientations else len(doc.sections)
        for i, section in enumerate(doc.sections):
            if target_orientations and i >= num_body:
                section.footer.is_linked_to_previous = False
                continue
            section.footer.is_linked_to_previous = False
            footer = section.footer
            if target_orientations and i < len(target_orientations):
                orient = target_orientations[i]
            else:
                orient = detect_section_orientation(section)
            footer_path = footer_paths.get(orient)
            footer_ext = footer_exts.get(orient)
            if not footer_path:
                continue
            page_width = section.page_width or (Inches(11) if orient == 'landscape' else Inches(8.5))
            page_height = section.page_height or (Inches(8.5) if orient == 'landscape' else Inches(11))
            para = footer.add_paragraph()
            pf = para.paragraph_format
            pf.left_indent = Cm(0)
            pf.right_indent = Cm(0)
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            pf.line_spacing = Pt(1)
            is_vector = footer_ext in ('.emf', '.wmf')
            if not is_vector:
                _embed_raster_footer_behind_text(para, footer_path, footer_ext, width_emu=page_width, page_height_emu=page_height)
            else:
                _embed_vector_footer(para, footer_path, footer_ext, width_emu=page_width, page_height_emu=page_height)
    except Exception as e:
        print('Footer embedding error: {}'.format(e))

def _embed_raster_footer_behind_text(para, image_path, ext, width_emu=None, page_height_emu=None):
    """Embed PNG/JPG as a behind-text anchor image pinned to the page bottom."""
    from docx.opc.part import Part
    from docx.opc.packuri import PackURI
    import lxml.etree as etree
    import uuid as _uuid
    content_type_map = {'.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.gif': 'image/gif', '.bmp': 'image/bmp'}
    content_type = content_type_map.get(ext.lower(), 'image/png')
    with open(image_path, 'rb') as f:
        image_bytes = f.read()
    trimmed_bytes, (img_w, img_h), (orig_w, orig_h) = trim_footer_image(image_bytes)
    image_bytes = trimmed_bytes
    if width_emu is None:
        width_emu = int(7.5 * 914400)
    height_emu = int(width_emu * img_h / img_w)
    if page_height_emu is None:
        page_height_emu = int(11 * 914400)
    pos_y = int(page_height_emu) - int(height_emu)
    footer_part = para.part
    uid = _uuid.uuid4().hex[:8]
    part_name = PackURI('/word/media/ftr_{}{}'.format(uid, ext))
    image_part = Part(part_name, content_type, image_bytes)
    rId = footer_part.relate_to(image_part, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image')
    img_id = abs(hash(uid)) % 65000 + 200
    anchor_xml = '<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="2" behindDoc="1" locked="0" layoutInCell="0" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>{pos_y}</wp:posOffset></wp:positionV><wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="{img_id}" name="FtrImg{img_id}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="{img_id}" name="FtrImg{img_id}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="{rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing>'.format(cx=int(width_emu), cy=int(height_emu), pos_y=pos_y, rId=rId, img_id=img_id)
    drawing_element = etree.fromstring(anchor_xml)
    p = para._p
    r_elem = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    sz = OxmlElement('w:sz')
    sz.set(qn('w:val'), '2')
    rPr.append(sz)
    r_elem.append(rPr)
    r_elem.append(drawing_element)
    p.append(r_elem)

def _embed_vector_footer(para, image_path, ext, width_emu=None, page_height_emu=None):
    """Embed WMF/EMF as behind-text VML in footer, anchored to page bottom."""
    from docx.opc.part import Part
    from docx.opc.packuri import PackURI
    import lxml.etree as etree
    import uuid as _uuid
    content_type_map = {'.emf': 'image/x-emf', '.wmf': 'image/x-wmf'}
    content_type = content_type_map.get(ext, 'image/x-wmf')
    with open(image_path, 'rb') as f:
        image_bytes = f.read()
    footer_part = para.part
    part_name = PackURI('/word/media/ftr_{}{}'.format(_uuid.uuid4().hex[:8], ext))
    image_part = Part(part_name, content_type, image_bytes)
    rId = footer_part.relate_to(image_part, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image')
    if width_emu is None:
        width_emu = int(7.5 * 914400)
    if page_height_emu is None:
        page_height_emu = int(11 * 914400)
    w_pt = int(width_emu / 12700)
    h_pt = int(1.0 * 914400 / 12700)
    mt_pt = int((page_height_emu - int(1.0 * 914400)) / 12700)
    pict_xml = '<w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><v:shape style="position:absolute;margin-left:0pt;margin-top:{mt}pt;width:{w}pt;height:{h}pt;z-index:-251658240;mso-position-horizontal-relative:page;mso-position-vertical-relative:page" filled="f" stroked="f"><v:imagedata r:id="{rId}" o:title="footer"/></v:shape></w:pict>'.format(w=w_pt, h=h_pt, mt=mt_pt, rId=rId)
    pict_element = etree.fromstring(pict_xml)
    p = para._p
    r_elem = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    sz = OxmlElement('w:sz')
    sz.set(qn('w:val'), '2')
    rPr.append(sz)
    r_elem.append(rPr)
    r_elem.append(pict_element)
    p.append(r_elem)

def _embed_raster_behind_text(para, image_path, ext, width_emu=None):
    """Embed PNG/JPG as a behind-text floating anchor image (behindDoc=1) in a header paragraph."""
    from docx.opc.part import Part
    from docx.opc.packuri import PackURI
    import lxml.etree as etree
    import uuid as _uuid
    content_type_map = {'.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.gif': 'image/gif', '.bmp': 'image/bmp'}
    content_type = content_type_map.get(ext.lower(), 'image/png')
    with open(image_path, 'rb') as f:
        image_bytes = f.read()
    trimmed_bytes, (img_w, img_h), (orig_w, orig_h) = trim_header_image(image_bytes)
    image_bytes = trimmed_bytes
    if width_emu is None:
        width_emu = int(7.5 * 914400)
    height_emu = int(width_emu * img_h / img_w)
    header_part = para.part
    uid = _uuid.uuid4().hex[:8]
    part_name = PackURI('/word/media/hdr_{}{}'.format(uid, ext))
    image_part = Part(part_name, content_type, image_bytes)
    rId = header_part.relate_to(image_part, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image')
    img_id = abs(hash(uid)) % 65000 + 100
    anchor_xml = '<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="2" behindDoc="1" locked="0" layoutInCell="0" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="{img_id}" name="HdrImg{img_id}"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="{img_id}" name="HdrImg{img_id}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="{rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing>'.format(cx=int(width_emu), cy=int(height_emu), rId=rId, img_id=img_id)
    drawing_element = etree.fromstring(anchor_xml)
    p = para._p
    r_elem = OxmlElement('w:r')
    r_elem.append(drawing_element)
    p.append(r_elem)

def _embed_vector_image(para, image_path, ext, width_emu=None):
    """Embed WMF/EMF as a behind-text floating VML image (position:absolute, z-index behind)."""
    from docx.opc.part import Part
    from docx.opc.packuri import PackURI
    import lxml.etree as etree
    import uuid as _uuid
    content_type_map = {'.emf': 'image/x-emf', '.wmf': 'image/x-wmf'}
    content_type = content_type_map.get(ext, 'image/x-wmf')
    with open(image_path, 'rb') as f:
        image_bytes = f.read()
    header_part = para.part
    part_name = PackURI('/word/media/hdr_{}{}'.format(_uuid.uuid4().hex[:8], ext))
    image_part = Part(part_name, content_type, image_bytes)
    rId = header_part.relate_to(image_part, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image')
    if width_emu is None:
        width_emu = int(7.5 * 914400)
    w_pt = int(width_emu / 12700)
    h_pt = int(1.0 * 914400 / 12700)
    pict_xml = '<w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><v:shape style="position:absolute;margin-left:0pt;margin-top:0pt;width:{w}pt;height:{h}pt;z-index:-251658240;mso-position-horizontal-relative:margin;mso-position-vertical-relative:margin" filled="f" stroked="f"><v:imagedata r:id="{rId}" o:title="header"/></v:shape></w:pict>'.format(w=w_pt, h=h_pt, rId=rId)
    pict_element = etree.fromstring(pict_xml)
    p = para._p
    r_elem = OxmlElement('w:r')
    r_elem.append(pict_element)
    p.append(r_elem)

def insert_toc_page(doc, config):
    """
    Insert a Table of Contents page after the cover page.
    Uses Word's TOC field code — headings must have Heading 1/2 styles assigned.
    The updateFields setting ensures Word auto-populates the TOC on open.
    """
    toc_cfg = config.get('toc', {})
    if not toc_cfg.get('enabled', False):
        return
    try:
        toc_title = str(toc_cfg.get('title', 'ÍNDICE') or 'ÍNDICE')
        toc_depth = int(toc_cfg.get('depth', 2) or 2)
        toc_title_size = int(toc_cfg.get('title_size', 18) or 18)
        toc_title_color = str(toc_cfg.get('title_color', '#000000') or '#000000')
        toc_title_bold = bool(toc_cfg.get('title_bold', True))
        toc_title_italic = bool(toc_cfg.get('title_italic', False))
    except (ValueError, TypeError):
        toc_title = 'ÍNDICE'
        toc_depth = 2
        toc_title_size = 18
        toc_title_color = '#000000'
        toc_title_bold = True
        toc_title_italic = False
    body = doc.element.body
    font_name = config.get('font_name', 'Calibri')
    cover_break_p = None
    for p_elem in body.findall(qn('w:p')):
        for br in p_elem.findall('.//' + qn('w:br')):
            if br.get(qn('w:type')) == 'page':
                cover_break_p = p_elem
                break
        if cover_break_p is not None:
            break
    if cover_break_p is None:
        print('TOC: No cover page break found, skipping')
        return
    toc_elements = []
    p_title = OxmlElement('w:p')
    title_pPr = OxmlElement('w:pPr')
    title_jc = OxmlElement('w:jc')
    title_jc.set(qn('w:val'), 'center')
    title_pPr.append(title_jc)
    title_sp = OxmlElement('w:spacing')
    title_sp.set(qn('w:after'), '480')
    title_pPr.append(title_sp)
    p_title.append(title_pPr)
    title_r = OxmlElement('w:r')
    title_rPr = OxmlElement('w:rPr')
    if toc_title_bold:
        title_rPr.append(OxmlElement('w:b'))
    if toc_title_italic:
        title_rPr.append(OxmlElement('w:i'))
    _sz = OxmlElement('w:sz')
    _sz.set(qn('w:val'), str(toc_title_size * 2))
    title_rPr.append(_sz)
    _szCs = OxmlElement('w:szCs')
    _szCs.set(qn('w:val'), str(toc_title_size * 2))
    title_rPr.append(_szCs)
    _rFonts = OxmlElement('w:rFonts')
    _rFonts.set(qn('w:ascii'), font_name)
    _rFonts.set(qn('w:hAnsi'), font_name)
    title_rPr.append(_rFonts)
    try:
        rgb = hex_to_rgb(toc_title_color)
        col = OxmlElement('w:color')
        col.set(qn('w:val'), '{:02X}{:02X}{:02X}'.format(*rgb))
        title_rPr.append(col)
    except Exception:
        pass
    title_r.append(title_rPr)
    title_t = OxmlElement('w:t')
    title_t.text = toc_title
    title_r.append(title_t)
    p_title.append(title_r)
    toc_elements.append(p_title)
    p_toc = OxmlElement('w:p')
    r1 = OxmlElement('w:r')
    fc1 = OxmlElement('w:fldChar')
    fc1.set(qn('w:fldCharType'), 'begin')
    r1.append(fc1)
    p_toc.append(r1)
    r2 = OxmlElement('w:r')
    instr = OxmlElement('w:instrText')
    instr.set(qn('xml:space'), 'preserve')
    instr.text = ' TOC \\o "1-{}" \\h \\z \\u '.format(toc_depth)
    r2.append(instr)
    p_toc.append(r2)
    r3 = OxmlElement('w:r')
    fc3 = OxmlElement('w:fldChar')
    fc3.set(qn('w:fldCharType'), 'separate')
    r3.append(fc3)
    p_toc.append(r3)
    r4 = OxmlElement('w:r')
    r4_rPr = OxmlElement('w:rPr')
    r4_rFonts = OxmlElement('w:rFonts')
    r4_rFonts.set(qn('w:ascii'), font_name)
    r4_rFonts.set(qn('w:hAnsi'), font_name)
    r4_rPr.append(r4_rFonts)
    r4.append(r4_rPr)
    t4 = OxmlElement('w:t')
    t4.text = 'Abra en Word para ver el índice completo'
    r4.append(t4)
    p_toc.append(r4)
    r5 = OxmlElement('w:r')
    fc5 = OxmlElement('w:fldChar')
    fc5.set(qn('w:fldCharType'), 'end')
    r5.append(fc5)
    p_toc.append(r5)
    toc_elements.append(p_toc)
    p_pb2 = OxmlElement('w:p')
    pb2_r = OxmlElement('w:r')
    pb2_br = OxmlElement('w:br')
    pb2_br.set(qn('w:type'), 'page')
    pb2_r.append(pb2_br)
    p_pb2.append(pb2_r)
    toc_elements.append(p_pb2)
    insert_point = cover_break_p
    for elem in toc_elements:
        insert_point.addnext(elem)
        insert_point = elem
    try:
        settings = doc.settings.element
        uf = settings.find(qn('w:updateFields'))
        if uf is None:
            uf = OxmlElement('w:updateFields')
            settings.append(uf)
        uf.set(qn('w:val'), 'true')
    except Exception:
        pass
    print('TOC: Inserted field code (depth={}, title="{}")'.format(toc_depth, toc_title))

def insert_cover_page(doc, pw=None, ph=None, config=None, orientation='portrait'):
    """
    Insert a cover page at the start of the document matching the specified orientation.
    - Detect Title from first non-empty paragraph.
    - Insert uploaded cover image (if any) corresponding to the orientation.
    - Use different first page header/footer (no header/footer on cover).
    """
    from docx.enum.section import WD_ORIENTATION
    if config is None:
        config = {}
    is_landscape = orientation == 'landscape'
    if is_landscape:
        cover_cfg = config.get('cover_landscape') or config.get('cover', {})
    else:
        cover_cfg = config.get('cover', {})
    if pw is not None and ph is not None:
        dim_min, dim_max = (min(pw, ph), max(pw, ph))
        target_pw = dim_max if is_landscape else dim_min
        target_ph = dim_min if is_landscape else dim_max
    else:
        target_pw = int(11 * 914400) if is_landscape else int(8.5 * 914400)
        target_ph = int(8.5 * 914400) if is_landscape else int(11 * 914400)
    title_text = 'TÍTULO DEL DOCUMENTO'
    for p in doc.paragraphs:
        if p.text.strip():
            title_text = p.text.strip()
            break
    upload_folder = app.config['UPLOAD_FOLDER']
    cover_path = None
    target_base = 'custom_cover_landscape' if is_landscape else 'custom_cover'
    for ext in ['.png', '.jpg', '.jpeg']:
        cand = os.path.join(upload_folder, target_base + ext)
        if os.path.exists(cand):
            cover_path = cand
            break
    if doc.sections:
        section = doc.sections[0]
        section.orientation = WD_ORIENTATION.LANDSCAPE if is_landscape else WD_ORIENTATION.PORTRAIT
        section.page_width = target_pw
        section.page_height = target_ph
        section.different_first_page_header_footer = True
        pgSz = section._sectPr.find(qn('w:pgSz'))
        if pgSz is not None:
            if is_landscape:
                pgSz.set(qn('w:orient'), 'landscape')
            elif qn('w:orient') in pgSz.attrib:
                del pgSz.attrib[qn('w:orient')]
        tm = int(section.top_margin) if section.top_margin else int(Cm(2.5))
        lm = int(section.left_margin) if section.left_margin else int(Cm(2.5))
        rm = int(section.right_margin) if section.right_margin else int(Cm(2.5))
    else:
        tm = int(Cm(2.5))
        lm = int(Cm(2.5))
        rm = int(Cm(2.5))
    def_pos_y = 50 if is_landscape else 55
    pos_y_pct = float(cover_cfg.get('pos_y', def_pos_y)) / 100.0
    title_target_y = target_ph * pos_y_pct
    title_space = max(0, int(title_target_y - tm))
    cover_font = cover_cfg.get('font', 'Calibri')
    cover_size = int(cover_cfg.get('size', 36))
    cover_color_hex = cover_cfg.get('color', '#000000')
    cover_align_str = cover_cfg.get('align', 'center')
    cover_bold = cover_cfg.get('bold', True)
    cover_italic = cover_cfg.get('italic', False)
    align_map = {'center': WD_ALIGN_PARAGRAPH.CENTER, 'left': WD_ALIGN_PARAGRAPH.LEFT, 'right': WD_ALIGN_PARAGRAPH.RIGHT}
    cover_align = align_map.get(cover_align_str, WD_ALIGN_PARAGRAPH.CENTER)
    try:
        cover_rgb = hex_to_rgb(cover_color_hex)
    except Exception:
        cover_rgb = (0, 0, 0)
    if not doc.paragraphs:
        doc.add_paragraph()
    p_first = doc.paragraphs[0]
    p_break = p_first.insert_paragraph_before()
    p_break.add_run().add_break(WD_BREAK.PAGE)
    p_title = p_break.insert_paragraph_before()
    p_title.alignment = cover_align
    p_title.paragraph_format.line_spacing = 1.0
    p_title.paragraph_format.space_after = Pt(0)
    r = p_title.add_run(title_text.upper())
    r.font.name = cover_font
    def_width = 85 if is_landscape else 80
    cover_width_pct = float(cover_cfg.get('width', def_width)) / 100.0
    title_width_emu = int(target_pw * cover_width_pct)
    max_lines = 3
    min_font = 16
    actual_size = cover_size

    def _estimate_lines(text, font_pt, width_emu):
        char_width_emu = font_pt * 12700 * 0.75
        chars_per_line = max(1, int(width_emu / char_width_emu))
        words = text.split()
        lines = 1
        current_len = 0
        for word in words:
            word_len = len(word)
            if current_len == 0:
                current_len = word_len
            elif current_len + 1 + word_len <= chars_per_line:
                current_len += 1 + word_len
            else:
                lines += 1
                current_len = word_len
        return lines
    est_lines = _estimate_lines(title_text.upper(), actual_size, title_width_emu)
    while est_lines > max_lines and actual_size > min_font:
        actual_size -= 1
        est_lines = _estimate_lines(title_text, actual_size, title_width_emu)
    r.font.size = Pt(actual_size)
    r.bold = cover_bold
    r.italic = cover_italic
    r.font.color.rgb = RGBColor(*cover_rgb)
    p_title.paragraph_format.space_before = Emu(int(title_space))
    cover_pos_x_pct = float(cover_cfg.get('pos_x', 50)) / 100.0
    title_left_edge = int(target_pw * cover_pos_x_pct - title_width_emu / 2)
    title_right_edge = int(target_pw - title_left_edge - title_width_emu)
    p_title.paragraph_format.left_indent = Emu(int(title_left_edge - lm))
    p_title.paragraph_format.right_indent = Emu(int(title_right_edge - rm))
    if cover_path:
        ext = os.path.splitext(cover_path)[1].lower()
        if ext in ['.png', '.jpg', '.jpeg']:
            _embed_raster_cover_full(p_title, cover_path, ext, width_emu=target_pw, height_emu=target_ph)

def insert_back_page(doc, pw=None, ph=None, orientation='portrait'):
    """
    Append a final page with only a full-page background image matching the orientation.
    Uses a dedicated new section with zero margins so it has no header, footer, or page numbers.
    """
    from docx.enum.section import WD_SECTION, WD_ORIENTATION
    upload_folder = app.config['UPLOAD_FOLDER']
    is_landscape = orientation == 'landscape'
    target_base = 'custom_backpage_landscape' if is_landscape else 'custom_backpage'
    back_path = None
    for ext in ['.png', '.jpg', '.jpeg']:
        cand = os.path.join(upload_folder, target_base + ext)
        if os.path.exists(cand):
            back_path = cand
            break
    if not back_path:
        return
    if pw is not None and ph is not None:
        dim_min, dim_max = (min(pw, ph), max(pw, ph))
        target_pw = dim_max if is_landscape else dim_min
        target_ph = dim_min if is_landscape else dim_max
    else:
        target_pw = int(11 * 914400) if is_landscape else int(8.5 * 914400)
        target_ph = int(8.5 * 914400) if is_landscape else int(11 * 914400)
    back_section = doc.add_section(WD_SECTION.NEW_PAGE)
    back_section.orientation = WD_ORIENTATION.LANDSCAPE if is_landscape else WD_ORIENTATION.PORTRAIT
    back_section.page_width = target_pw
    back_section.page_height = target_ph
    back_section.different_first_page_header_footer = True
    back_section.top_margin = Cm(0)
    back_section.bottom_margin = Cm(0)
    back_section.left_margin = Cm(0)
    back_section.right_margin = Cm(0)
    back_section.header_distance = Cm(0)
    back_section.footer_distance = Cm(0)
    pgSz = back_section._sectPr.find(qn('w:pgSz'))
    if pgSz is not None:
        if is_landscape:
            pgSz.set(qn('w:orient'), 'landscape')
        elif qn('w:orient') in pgSz.attrib:
            del pgSz.attrib[qn('w:orient')]
    for hdr in [back_section.header, back_section.first_page_header]:
        hdr.is_linked_to_previous = False
        for p in hdr.paragraphs:
            for run in p.runs:
                run.text = ''
    for ftr in [back_section.footer, back_section.first_page_footer]:
        ftr.is_linked_to_previous = False
        for p in ftr.paragraphs:
            for run in p.runs:
                run.text = ''
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_after = Pt(0)
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.line_spacing = Pt(1)
    ext = os.path.splitext(back_path)[1].lower()
    if ext in ['.png', '.jpg', '.jpeg']:
        _embed_raster_cover_full(p_img, back_path, ext, width_emu=target_pw, height_emu=target_ph)

def _embed_raster_cover_full(para, image_path, ext, width_emu, height_emu):
    """Embed PNG/JPG as a behind-text anchor image stretched or proportionally fitted to full page size."""
    from docx.opc.part import Part
    from docx.opc.packuri import PackURI
    import lxml.etree as etree
    import uuid as _uuid
    from PIL import Image as _PIL_Image
    import io as _io
    content_type_map = {'.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.gif': 'image/gif', '.bmp': 'image/bmp'}
    content_type = content_type_map.get(ext.lower(), 'image/png')
    with open(image_path, 'rb') as f:
        image_bytes = f.read()
    target_pw = int(width_emu)
    target_ph = int(height_emu)
    try:
        img = _PIL_Image.open(_io.BytesIO(image_bytes))
        img_w, img_h = img.size
        ar_img = float(img_w) / float(img_h) if img_h > 0 else 1.0
        ar_page = float(target_pw) / float(target_ph) if target_ph > 0 else 1.0
        if abs(ar_page - ar_img) / ar_page < 0.02:
            cx = target_pw
            cy = target_ph
            pos_x = 0
            pos_y = 0
        else:
            if ar_img > ar_page:
                cx = target_pw
                cy = int(target_pw / ar_img)
                pos_x = 0
                pos_y = int((target_ph - cy) / 2)
            else:
                cy = target_ph
                cx = int(target_ph * ar_img)
                pos_x = int((target_pw - cx) / 2)
                pos_y = 0
            print(f'[COVER/BACKPAGE] Proportional adjustment: img={img_w}x{img_h} (ar={ar_img:.3f}) vs page_ar={ar_page:.3f} -> cx={cx}, cy={cy}, pos=({pos_x},{pos_y})')
    except Exception as e:
        cx = target_pw
        cy = target_ph
        pos_x = 0
        pos_y = 0
    footer_part = para.part
    uid = _uuid.uuid4().hex[:8]
    part_name = PackURI('/word/media/cover_{}{}'.format(uid, ext))
    image_part = Part(part_name, content_type, image_bytes)
    rId = footer_part.relate_to(image_part, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image')
    img_id = abs(hash(uid)) % 65000 + 300
    anchor_xml = '<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="2" behindDoc="1" locked="0" layoutInCell="0" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>{pos_x}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>{pos_y}</wp:posOffset></wp:positionV><wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="{img_id}" name="CoverImg{img_id}"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="{img_id}" name="CoverImg{img_id}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="{rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="{pos_x}" y="{pos_y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing>'.format(cx=int(cx), cy=int(cy), pos_x=int(pos_x), pos_y=int(pos_y), rId=rId, img_id=img_id)
    drawing_element = etree.fromstring(anchor_xml)
    p = para._p
    r_elem = OxmlElement('w:r')
    r_elem.append(drawing_element)
    p.append(r_elem)

def _add_fld_char(run_elem, fld_char_type):
    """Add a w:fldChar element to a run element."""
    fld_char = OxmlElement('w:fldChar')
    fld_char.set(qn('w:fldCharType'), fld_char_type)
    run_elem.append(fld_char)

def _add_instr_text(run_elem, text):
    """Add a w:instrText element to a run element."""
    instr_text = OxmlElement('w:instrText')
    instr_text.set(qn('xml:space'), 'preserve')
    instr_text.text = text
    run_elem.append(instr_text)

def insert_page_numbers(doc, style='arabic', position='center', fmt='page_only', font_name='Calibri', font_size=11, toc_enabled=False):
    """
    Insert page numbers into the footer of body sections only.
    GLOBAL RULE: numbering starts at 1, excluding cover, TOC, and backpage.
    """
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    align_map = {'left': WD_ALIGN_PARAGRAPH.LEFT, 'center': WD_ALIGN_PARAGRAPH.CENTER, 'right': WD_ALIGN_PARAGRAPH.RIGHT}
    para_align = align_map.get(position, WD_ALIGN_PARAGRAPH.CENTER)

    def make_run():
        r = OxmlElement('w:r')
        rPr = OxmlElement('w:rPr')
        rFonts = OxmlElement('w:rFonts')
        rFonts.set(qn('w:ascii'), font_name)
        rFonts.set(qn('w:hAnsi'), font_name)
        rFonts.set(qn('w:cs'), font_name)
        rPr.append(rFonts)
        sz = OxmlElement('w:sz')
        sz.set(qn('w:val'), str(int(font_size) * 2))
        rPr.append(sz)
        szCs = OxmlElement('w:szCs')
        szCs.set(qn('w:val'), str(int(font_size) * 2))
        rPr.append(szCs)
        r.append(rPr)
        return r

    def add_page_field(para):
        """Add the page number field to a paragraph based on chosen format."""
        if fmt == 'page_only':
            r = make_run()
            _add_fld_char(r, 'begin')
            para._p.append(r)
            r2 = make_run()
            _add_instr_text(r2, ' PAGE ')
            para._p.append(r2)
            r3 = make_run()
            _add_fld_char(r3, 'end')
            para._p.append(r3)
        elif fmt == 'page_of_total':
            r = make_run()
            _add_fld_char(r, 'begin')
            para._p.append(r)
            r2 = make_run()
            _add_instr_text(r2, ' PAGE ')
            para._p.append(r2)
            r3 = make_run()
            _add_fld_char(r3, 'end')
            para._p.append(r3)
            rSep = make_run()
            tSep = OxmlElement('w:t')
            tSep.text = ' de '
            tSep.set(qn('xml:space'), 'preserve')
            rSep.append(tSep)
            para._p.append(rSep)
            r4 = make_run()
            _add_fld_char(r4, 'begin')
            para._p.append(r4)
            r5 = make_run()
            _add_instr_text(r5, ' NUMPAGES ')
            para._p.append(r5)
            r6 = make_run()
            _add_fld_char(r6, 'end')
            para._p.append(r6)
        elif fmt == 'dash':
            rPre = make_run()
            tPre = OxmlElement('w:t')
            tPre.text = '- '
            tPre.set(qn('xml:space'), 'preserve')
            rPre.append(tPre)
            para._p.append(rPre)
            r = make_run()
            _add_fld_char(r, 'begin')
            para._p.append(r)
            r2 = make_run()
            _add_instr_text(r2, ' PAGE ')
            para._p.append(r2)
            r3 = make_run()
            _add_fld_char(r3, 'end')
            para._p.append(r3)
            rPost = make_run()
            tPost = OxmlElement('w:t')
            tPost.text = ' -'
            tPost.set(qn('xml:space'), 'preserve')
            rPost.append(tPost)
            para._p.append(rPost)
    body = doc.element.body
    for p_elem in body.findall(qn('w:p')):
        pPr = p_elem.find(qn('w:pPr'))
        if pPr is None:
            continue
        p_sectPr = pPr.find(qn('w:sectPr'))
        if p_sectPr is None:
            continue
        pgNumType = p_sectPr.find(qn('w:pgNumType'))
        if pgNumType is not None:
            if qn('w:start') in pgNumType.attrib:
                del pgNumType.attrib[qn('w:start')]
    num_sections = len(doc.sections)
    if num_sections == 0:
        return
    last_idx = num_sections - 1
    is_backpage = doc.sections[last_idx].different_first_page_header_footer if last_idx > 0 else False
    first_body_done = False
    for i, section in enumerate(doc.sections):
        if i == last_idx and is_backpage:
            section.footer.is_linked_to_previous = False
            continue
        if i == 0:
            if toc_enabled:
                continue
            else:
                sectPr = section._sectPr
                pgNumType = sectPr.find(qn('w:pgNumType'))
                if pgNumType is None:
                    pgNumType = OxmlElement('w:pgNumType')
                    sectPr.append(pgNumType)
                pgNumType.set(qn('w:start'), '0')
                footer = section.footer
                para = footer.add_paragraph()
                para.alignment = para_align
                add_page_field(para)
                first_body_done = True
                continue
        if i == 1 and toc_enabled:
            section.footer.is_linked_to_previous = False
            continue
        section.footer.is_linked_to_previous = False
        sectPr = section._sectPr
        if not first_body_done:
            pgNumType = sectPr.find(qn('w:pgNumType'))
            if pgNumType is None:
                pgNumType = OxmlElement('w:pgNumType')
                sectPr.append(pgNumType)
            pgNumType.set(qn('w:start'), '1')
            first_body_done = True
        else:
            pgNumType = sectPr.find(qn('w:pgNumType'))
            if pgNumType is not None:
                if qn('w:start') in pgNumType.attrib:
                    del pgNumType.attrib[qn('w:start')]
        footer = section.footer
        para = footer.add_paragraph()
        para.alignment = para_align
        add_page_field(para)

def _parse_emf_table(emf_bytes):
    """Parse EMF binary records to extract table data directly from vector drawing commands.
    Returns a dict {'rows': [...], 'bold_map': set()} or None if no table found.
    bold_map contains (row_idx, col_idx) tuples for cells that should be bold."""
    import struct as _struct
    EMR_EOF = 14
    EMR_MOVETOEX = 27
    EMR_SELECTOBJECT = 37
    EMR_LINETO = 54
    EMR_CREATEFONTINDIRECTW = 82
    EMR_EXTTEXTOUTW = 84
    if len(emf_bytes) < 88:
        return None
    rec_type = _struct.unpack_from('<I', emf_bytes, 0)[0]
    if rec_type != 1:
        return None
    sig = _struct.unpack_from('<I', emf_bytes, 40)[0]
    if sig != 1179469088:
        return None
    texts = []
    h_segments = []
    v_segments = []
    last_move = None
    font_objects = {}
    current_bold = False
    offset = 0
    while offset < len(emf_bytes) - 8:
        rt = _struct.unpack_from('<I', emf_bytes, offset)[0]
        rs = _struct.unpack_from('<I', emf_bytes, offset + 4)[0]
        if rs < 8:
            break
        if rt == EMR_CREATEFONTINDIRECTW and rs >= 32:
            ih_object = _struct.unpack_from('<I', emf_bytes, offset + 8)[0]
            lf_weight = _struct.unpack_from('<i', emf_bytes, offset + 28)[0]
            font_objects[ih_object] = lf_weight >= 700
        elif rt == EMR_SELECTOBJECT and rs >= 12:
            ih_object = _struct.unpack_from('<I', emf_bytes, offset + 8)[0]
            if ih_object in font_objects:
                current_bold = font_objects[ih_object]
        elif rt == EMR_EXTTEXTOUTW and rs > 76:
            ref_x = _struct.unpack_from('<i', emf_bytes, offset + 36)[0]
            ref_y = _struct.unpack_from('<i', emf_bytes, offset + 40)[0]
            nchars = _struct.unpack_from('<I', emf_bytes, offset + 44)[0]
            off_string = _struct.unpack_from('<I', emf_bytes, offset + 48)[0]
            if nchars > 0 and off_string > 0:
                abs_off = offset + off_string
                if abs_off + nchars * 2 <= len(emf_bytes):
                    text = emf_bytes[abs_off:abs_off + nchars * 2].decode('utf-16-le', errors='replace')
                    if text.strip():
                        texts.append((ref_x, ref_y, text.strip(), current_bold))
        elif rt == EMR_MOVETOEX and rs >= 16:
            x = _struct.unpack_from('<i', emf_bytes, offset + 8)[0]
            y = _struct.unpack_from('<i', emf_bytes, offset + 12)[0]
            last_move = (x, y)
        elif rt == EMR_LINETO and rs >= 16 and last_move:
            x = _struct.unpack_from('<i', emf_bytes, offset + 8)[0]
            y = _struct.unpack_from('<i', emf_bytes, offset + 12)[0]
            x1, y1 = last_move
            if y1 == y:
                h_segments.append((y, min(x1, x), max(x1, x)))
            elif x1 == x:
                v_segments.append((x, min(y1, y), max(y1, y)))
            last_move = (x, y)
        offset += rs
        if rt == EMR_EOF:
            break
    if not texts:
        return None
    unique_h = sorted(set((seg[0] for seg in h_segments)))
    unique_v = sorted(set((seg[0] for seg in v_segments)))
    if len(unique_h) < 2 or len(unique_v) < 2:
        y_vals = sorted(set((t[1] for t in texts)))
        if len(y_vals) < 2:
            return None
        x_vals = sorted(set((t[0] for t in texts)))
        if len(x_vals) < 2:
            return None
    y_vals = sorted(set((t[1] for t in texts)))
    if len(unique_v) >= 2:
        col_boundaries = unique_v
    else:
        all_x = sorted(set((t[0] for t in texts)))
        col_boundaries = [all_x[0] - 1] + all_x + [all_x[-1] + 1]
    num_cols = max(1, len(col_boundaries) - 1)
    rows_data = []
    bold_map = set()
    for row_idx, y in enumerate(y_vals):
        row_texts = [(t[0], t[2], t[3]) for t in texts if t[1] == y]
        row_texts.sort(key=lambda t: t[0])
        cells = [''] * num_cols
        for tx, txt, is_bold in row_texts:
            col_idx = num_cols - 1
            for ci in range(len(col_boundaries) - 1):
                if tx < col_boundaries[ci + 1]:
                    col_idx = ci
                    break
            if cells[col_idx]:
                cells[col_idx] += ' ' + txt
            else:
                cells[col_idx] = txt
            if is_bold:
                bold_map.add((row_idx, col_idx))
        rows_data.append(cells)
    if not rows_data or all((all((c == '' for c in row)) for row in rows_data)):
        return None
    tol = 3
    merge_map = {}
    if len(unique_h) >= 2 and len(unique_v) >= 2:
        for row_idx, y_text in enumerate(y_vals):
            y_above = None
            y_below = None
            for hy in unique_h:
                if hy <= y_text + tol:
                    y_above = hy
                elif y_below is None:
                    y_below = hy
            if y_above is None or y_below is None:
                continue
            for col_j in range(num_cols - 1):
                x_border = col_boundaries[col_j + 1]
                has_border = any((abs(sx - x_border) <= tol and sy1 <= y_above + tol and (sy2 >= y_below - tol) for sx, sy1, sy2 in v_segments))
                if not has_border:
                    start = col_j
                    while start > 0 and (row_idx, start) not in merge_map and (start - 1 >= 0):
                        if (row_idx, start - 1) in merge_map:
                            start = start - 1
                            break
                        start -= 1
                        break
                    if (row_idx, start) in merge_map:
                        merge_map[row_idx, start] += 1
                    else:
                        merge_map[row_idx, col_j] = 2
    for (ri, ci), span in merge_map.items():
        for k in range(ci + 1, min(ci + span, num_cols)):
            if rows_data[ri][k]:
                rows_data[ri][ci] = (rows_data[ri][ci] + ' ' + rows_data[ri][k]).strip()
                rows_data[ri][k] = ''
    print('EMF: Parsed {} rows x {} cols, {} merges from vector data'.format(len(rows_data), num_cols, len(merge_map)))
    return {'rows': rows_data, 'bold_map': bold_map, 'merge_map': merge_map, 'col_boundaries': col_boundaries}

def _fix_hyphenated_words(doc):
    """Rejoin words split by line-break hyphens (e.g. 'cons- trucción' → 'construcción').
    Common in PDF-to-DOCX conversions where syllable breaks become literal text.
    Handles multiple patterns across runs and within single runs."""
    import re as _re_hyph
    _LETTER = '[a-záéíóúñüàèìòùâêîôûäëïöü]'
    _SPLIT_RE = _re_hyph.compile('(' + _LETTER + '+)-\\s+(' + _LETTER + '+)', _re_hyph.IGNORECASE)
    fixed = 0
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            new_text, count = _SPLIT_RE.subn('\\1\\2', run.text)
            if count:
                run.text = new_text
                fixed += count
        runs = list(paragraph.runs)
        if len(runs) < 2:
            continue
        i = 0
        while i < len(runs) - 1:
            r_text = runs[i].text
            next_text = runs[i + 1].text if i + 1 < len(runs) else ''
            m = _re_hyph.search('(' + _LETTER + '+)-\\s*$', r_text, _re_hyph.IGNORECASE)
            if m and next_text and next_text[0].islower():
                runs[i].text = r_text[:m.start()] + m.group(1) + next_text
                paragraph._p.remove(runs[i + 1]._r)
                runs.pop(i + 1)
                fixed += 1
                continue
            if r_text.strip() == '-' and i > 0 and next_text:
                prev_text = runs[i - 1].text
                if prev_text and prev_text[-1].isalpha() and next_text and next_text[0].islower():
                    runs[i - 1].text = prev_text + next_text
                    paragraph._p.remove(runs[i]._r)
                    paragraph._p.remove(runs[i + 1]._r)
                    runs.pop(i + 1)
                    runs.pop(i)
                    fixed += 1
                    continue
            m2 = _re_hyph.match('^-\\s*(' + _LETTER + '+)', next_text, _re_hyph.IGNORECASE)
            if m2 and r_text and r_text[-1].isalpha():
                remainder = next_text[m2.end():]
                runs[i].text = r_text + m2.group(1)
                if remainder.strip():
                    runs[i + 1].text = remainder
                else:
                    paragraph._p.remove(runs[i + 1]._r)
                    runs.pop(i + 1)
                fixed += 1
                continue
            i += 1
    if fixed:
        print('DEHYPHEN: Fixed {} split words'.format(fixed))
PAPER_SIZES = {'letter': (Inches(8.5), Inches(11)), 'a4': (Cm(21), Cm(29.7)), 'legal': (Inches(8.5), Inches(14))}

def apply_styles(doc, config, paper_size='letter', orientation_mode=None):
    pw_base, ph_base = PAPER_SIZES.get(paper_size, PAPER_SIZES['letter'])
    dim_short = min(pw_base, ph_base)
    dim_long = max(pw_base, ph_base)
    original_orientations = [detect_section_orientation(sec) for sec in doc.sections]
    if not original_orientations:
        original_orientations = ['portrait']
    if orientation_mode is None:
        orientation_mode = config.get('_orientation_mode', 'auto')
    if orientation_mode == 'portrait':
        target_orientations = ['portrait'] * len(original_orientations)
    elif orientation_mode == 'landscape':
        target_orientations = ['landscape'] * len(original_orientations)
    else:
        target_orientations = original_orientations[:]
    cover_orientation = target_orientations[0]
    backpage_orientation = target_orientations[-1]
    _fix_hyphenated_words(doc)
    body = doc.element.body
    p_sec_idx = 0
    for p_elem in body.findall(qn('w:p')):
        pPr = p_elem.find(qn('w:pPr'))
        if pPr is None:
            continue
        p_sectPr = pPr.find(qn('w:sectPr'))
        if p_sectPr is None:
            continue
        curr_orient = target_orientations[p_sec_idx] if p_sec_idx < len(target_orientations) else 'portrait'
        next_orient = target_orientations[p_sec_idx + 1] if p_sec_idx + 1 < len(target_orientations) else curr_orient
        p_sec_idx += 1
        type_el = p_sectPr.find(qn('w:type'))
        if curr_orient != next_orient:
            if type_el is None:
                type_el = OxmlElement('w:type')
                p_sectPr.append(type_el)
            type_el.set(qn('w:val'), 'nextPage')
    for section in doc.sections:
        if section.different_first_page_header_footer:
            section.different_first_page_header_footer = False
        header = section.header
        if header.is_linked_to_previous:
            continue
        has_text = any((p.text.strip() for p in header.paragraphs))
        old_imgs = header._element.findall('.//' + qn('w:drawing')) + header._element.findall('.//' + qn('w:pict'))
        if has_text or old_imgs:
            for para in header.paragraphs:
                p = para._p
                for child in list(p):
                    p.remove(child)
        try:
            fph = section.first_page_header
            for para in fph.paragraphs:
                p = para._p
                for child in list(p):
                    p.remove(child)
        except Exception:
            pass
    try:
        settings = doc.settings.element
        even_odd = settings.find(qn('w:evenAndOddHeaders'))
        if even_odd is not None:
            settings.remove(even_odd)
        compat = settings.find(qn('w:compat'))
        if compat is None:
            compat = OxmlElement('w:compat')
            settings.append(compat)
        for cs in compat.findall(qn('w:compatSetting')):
            if cs.get(qn('w:name')) == 'compatibilityMode':
                compat.remove(cs)
        cs = OxmlElement('w:compatSetting')
        cs.set(qn('w:name'), 'compatibilityMode')
        cs.set(qn('w:uri'), 'http://schemas.microsoft.com/office/word')
        cs.set(qn('w:val'), '15')
        compat.append(cs)
    except Exception:
        pass
    protect_hf = config.get('protect_header_footer')
    if protect_hf is None and isinstance(config.get('margins'), dict):
        protect_hf = config.get('margins', {}).get('protect_header_footer')
    if protect_hf is None:
        protect_hf = True
    if isinstance(protect_hf, str):
        protect_hf = protect_hf.lower() not in ('false', '0', 'no')
    upload_folder = app.config['UPLOAD_FOLDER']

    def _get_asset_dim(base_name, role='header'):
        for ext in ('.png', '.jpg', '.jpeg', '.gif', '.bmp'):
            cand = os.path.join(upload_folder, base_name + ext)
            if os.path.exists(cand):
                dims = get_image_visual_dimensions(cand, role=role)
                if dims:
                    return dims
        return None
    header_dims_p = _get_asset_dim('custom_header', role='header')
    header_dims_l = _get_asset_dim('custom_header_landscape', role='header')
    footer_dims_p = _get_asset_dim('custom_footer', role='footer')
    footer_dims_l = _get_asset_dim('custom_footer_landscape', role='footer')

    def _to_float(v, default=None):
        if v is None:
            return default
        if isinstance(v, (int, float)):
            return float(v)
        if isinstance(v, str):
            v_clean = v.strip().replace(',', '.')
            if not v_clean or v_clean.lower() == 'auto':
                return default
            try:
                return float(v_clean)
            except ValueError:
                return default
        return default
    safe_cfg = config.get('safe_margins', {})
    header_gap_p = _to_float(safe_cfg.get('header_gap_portrait', config.get('header_gap_portrait', config.get('header_gap'))), 0.3)
    footer_gap_p = _to_float(safe_cfg.get('footer_gap_portrait', config.get('footer_gap_portrait', config.get('footer_gap'))), 0.4)
    header_gap_l = _to_float(safe_cfg.get('header_gap_landscape', config.get('header_gap_landscape', config.get('header_gap'))), 0.3)
    footer_gap_l = _to_float(safe_cfg.get('footer_gap_landscape', config.get('footer_gap_landscape', config.get('footer_gap'))), 0.4)
    safe_top_p = _to_float(safe_cfg.get('safe_top_portrait', safe_cfg.get('top_portrait', config.get('safe_top_portrait', config.get('safe_top')))), None)
    safe_bot_p = _to_float(safe_cfg.get('safe_bottom_portrait', safe_cfg.get('bottom_portrait', config.get('safe_bottom_portrait', config.get('safe_bottom')))), None)
    safe_top_l = _to_float(safe_cfg.get('safe_top_landscape', safe_cfg.get('top_landscape', config.get('safe_top_landscape'))), None)
    safe_bot_l = _to_float(safe_cfg.get('safe_bottom_landscape', safe_cfg.get('bottom_landscape', config.get('safe_bottom_landscape'))), None)
    p_pw = min(dim_short, dim_long)
    p_ph = max(dim_short, dim_long)
    p_pw_cm = p_pw / 360000.0
    p_ph_cm = p_ph / 360000.0
    margins_p = config.get('margins', {})
    p_top_req = _to_float(margins_p.get('top'), 3.7)
    p_bot_req = _to_float(margins_p.get('bottom'), 3.0)
    p_left_cfg = _to_float(margins_p.get('left'), 3.0)
    p_right_cfg = _to_float(margins_p.get('right'), 3.0)
    h_h_cm = p_pw * header_dims_p[1] / header_dims_p[0] / 360000.0 if header_dims_p else 0.0
    p_f_h_cm = p_pw * footer_dims_p[1] / footer_dims_p[0] / 360000.0 if footer_dims_p else 0.0
    if footer_dims_p:
        p_f_h_emu = int(p_pw * footer_dims_p[1] / footer_dims_p[0])
        gap_emu_p = int(max(0.0, footer_gap_p) * 360000)
        p_footer_dist_emu = p_f_h_emu + gap_emu_p
    else:
        p_footer_dist_emu = int(1.27 * 360000)
    p_ftr_dist_cm = round(p_footer_dist_emu / 360000.0, 2)
    p_top_cfg = p_top_req
    p_bot_cfg = p_bot_req
    if protect_hf:
        if safe_top_p is not None:
            min_top = round(safe_top_p + header_gap_p, 2)
            if h_h_cm > 0 and safe_top_p < round(h_h_cm, 2):
                print(f'[MARGIN WARNING] Portrait custom safe area ({safe_top_p:.2f}cm) is less than visual header height ({h_h_cm:.2f}cm) - text may overlap header decoration')
            p_top_cfg = max(p_top_req, min_top)
            if p_top_cfg > p_top_req:
                print(f'[MARGIN PROTECTION] Portrait top margin adjusted from {p_top_req:.2f}cm to {p_top_cfg:.2f}cm (safe area: {safe_top_p:.2f}cm + gap: {header_gap_p:.2f}cm)')
        elif header_dims_p:
            min_top = round(h_h_cm + header_gap_p, 2)
            p_top_cfg = max(p_top_req, min_top)
            if p_top_cfg > p_top_req:
                print(f'[MARGIN PROTECTION] Portrait top margin adjusted from {p_top_req:.2f}cm to {p_top_cfg:.2f}cm (header height: {h_h_cm:.2f}cm + gap: {header_gap_p:.2f}cm)')
        if safe_bot_p is not None:
            min_bot = round(safe_bot_p + footer_gap_p, 2)
            p_bot_cfg = max(p_bot_req, min_bot)
            if p_bot_cfg > p_bot_req:
                print(f'[MARGIN PROTECTION] Portrait bottom margin adjusted from {p_bot_req:.2f}cm to {p_bot_cfg:.2f}cm (safe area: {safe_bot_p:.2f}cm + gap: {footer_gap_p:.2f}cm)')
        elif footer_dims_p:
            min_bot = round(p_ftr_dist_cm + 0.5, 2)
            p_bot_cfg = max(p_bot_req, min_bot)
            if p_bot_cfg > p_bot_req:
                print(f'[MARGIN PROTECTION] Portrait bottom margin adjusted from {p_bot_req:.2f}cm to {p_bot_cfg:.2f}cm (footer distance: {p_ftr_dist_cm:.2f}cm)')
    l_pw = max(dim_short, dim_long)
    l_ph = min(dim_short, dim_long)
    l_pw_cm = l_pw / 360000.0
    l_ph_cm = l_ph / 360000.0
    margins_l = config.get('margins_landscape') or config.get('margins', {})
    l_top_req = _to_float(margins_l.get('top'), 3.0)
    l_bot_req = _to_float(margins_l.get('bottom'), 3.0)
    l_left_cfg = _to_float(margins_l.get('left'), 3.0)
    l_right_cfg = _to_float(margins_l.get('right'), 3.0)
    h_h_cm_l = l_pw * header_dims_l[1] / header_dims_l[0] / 360000.0 if header_dims_l else 0.0
    l_f_h_cm = l_pw * footer_dims_l[1] / footer_dims_l[0] / 360000.0 if footer_dims_l else 0.0
    if footer_dims_l:
        l_f_h_emu = int(l_pw * footer_dims_l[1] / footer_dims_l[0])
        gap_emu_l = int(max(0.0, footer_gap_l) * 360000)
        l_footer_dist_emu = l_f_h_emu + gap_emu_l
    else:
        l_footer_dist_emu = int(1.27 * 360000)
    l_ftr_dist_cm = round(l_footer_dist_emu / 360000.0, 2)
    l_top_cfg = l_top_req
    l_bot_cfg = l_bot_req
    if protect_hf:
        if safe_top_l is not None:
            min_top_l = round(safe_top_l + header_gap_l, 2)
            if h_h_cm_l > 0 and safe_top_l < round(h_h_cm_l, 2):
                print(f'[MARGIN WARNING] Landscape custom safe area ({safe_top_l:.2f}cm) is less than visual header height ({h_h_cm_l:.2f}cm) - text may overlap header decoration')
            l_top_cfg = max(l_top_req, min_top_l)
            if l_top_cfg > l_top_req:
                print(f'[MARGIN PROTECTION] Landscape top margin adjusted from {l_top_req:.2f}cm to {l_top_cfg:.2f}cm (safe area: {safe_top_l:.2f}cm + gap: {header_gap_l:.2f}cm)')
        elif header_dims_l:
            min_top_l = round(h_h_cm_l + header_gap_l, 2)
            l_top_cfg = max(l_top_req, min_top_l)
            if l_top_cfg > l_top_req:
                print(f'[MARGIN PROTECTION] Landscape top margin adjusted from {l_top_req:.2f}cm to {min_top_l}cm (header height: {h_h_cm_l:.2f}cm + gap: {header_gap_l:.2f}cm)')
        if safe_bot_l is not None:
            min_bot_l = round(safe_bot_l + footer_gap_l, 2)
            l_bot_cfg = max(l_bot_req, min_bot_l)
            if l_bot_cfg > l_bot_req:
                print(f'[MARGIN PROTECTION] Landscape bottom margin adjusted from {l_bot_req:.2f}cm to {min_bot_l}cm (safe area: {safe_bot_l:.2f}cm + gap: {footer_gap_l:.2f}cm)')
        elif footer_dims_l:
            min_bot_l = round(l_ftr_dist_cm + 0.5, 2)
            l_bot_cfg = max(l_bot_req, min_bot_l)
            if l_bot_cfg > l_bot_req:
                print(f'[MARGIN PROTECTION] Landscape bottom margin adjusted from {l_bot_req:.2f}cm to {min_bot_l}cm (footer distance: {l_ftr_dist_cm:.2f}cm)')
    assets_meta = get_current_assets_metadata()
    hdr_meta_p = assets_meta.get('header', {})
    ftr_meta_p = assets_meta.get('footer', {})
    hdr_meta_l = assets_meta.get('header_landscape', {})
    ftr_meta_l = assets_meta.get('footer_landscape', {})
    used_orients = set(target_orientations)
    print('\n' + '=' * 75)
    print('  [DEBUG ENGINE] DOC-TEMPLATER — RECURSOS Y CONFIGURACIÓN ACTIVA')
    print('=' * 75)
    if 'portrait' in used_orients or not used_orients:
        print(f'ORIENTATION: PORTRAIT (Páginas verticales)')
        print(f"  • Encabezado: {hdr_meta_p.get('filename', 'custom_header')} (Original: {hdr_meta_p.get('original_name', 'custom_header')}, Hash: {hdr_meta_p.get('version', 'N/A')})")
        print(f"    - Dimensiones originales: {hdr_meta_p.get('width', header_dims_p[0] if header_dims_p else 'N/A')}x{hdr_meta_p.get('height', 'N/A')} px | Recorte visual: {(header_dims_p[0] if header_dims_p else 'N/A')}x{(header_dims_p[1] if header_dims_p else 'N/A')} px")
        print(f'    - Altura física en Word: {h_h_cm:.2f} cm (Ancho página: {p_pw_cm:.2f} cm)')
        print(f"  • Pie de página: {ftr_meta_p.get('filename', 'custom_footer')} (Original: {ftr_meta_p.get('original_name', 'custom_footer')}, Hash: {ftr_meta_p.get('version', 'N/A')})")
        print(f"    - Dimensiones originales: {ftr_meta_p.get('width', footer_dims_p[0] if footer_dims_p else 'N/A')}x{ftr_meta_p.get('height', 'N/A')} px | Recorte visual: {(footer_dims_p[0] if footer_dims_p else 'N/A')}x{(footer_dims_p[1] if footer_dims_p else 'N/A')} px")
        print(f'    - Altura física en Word: {p_f_h_cm:.2f} cm | Footer distance: {p_ftr_dist_cm:.2f} cm')
        print(f'  • Márgenes solicitados: Top={p_top_req:.2f}cm, Bottom={p_bot_req:.2f}cm, Left={p_left_cfg:.2f}cm, Right={p_right_cfg:.2f}cm')
        print(f"  • Área segura config: Top={(safe_top_p if safe_top_p is not None else 'Auto')}, Bottom={(safe_bot_p if safe_bot_p is not None else 'Auto')} | Gaps: Header={header_gap_p:.2f}cm, Footer={footer_gap_p:.2f}cm")
        print(f'  • Protección automática: {protect_hf}')
        print(f'  • Márgenes efectivos aplicados: Top={p_top_cfg:.2f}cm, Bottom={p_bot_cfg:.2f}cm, Left={p_left_cfg:.2f}cm, Right={p_right_cfg:.2f}cm')
        print('-' * 75)
    if 'landscape' in used_orients:
        print(f'ORIENTATION: LANDSCAPE (Páginas horizontales)')
        print(f"  • Encabezado: {hdr_meta_l.get('filename', 'custom_header_landscape')} (Original: {hdr_meta_l.get('original_name', 'custom_header_landscape')}, Hash: {hdr_meta_l.get('version', 'N/A')})")
        print(f"    - Dimensiones originales: {hdr_meta_l.get('width', header_dims_l[0] if header_dims_l else 'N/A')}x{hdr_meta_l.get('height', 'N/A')} px | Recorte visual: {(header_dims_l[0] if header_dims_l else 'N/A')}x{(header_dims_l[1] if header_dims_l else 'N/A')} px")
        print(f'    - Altura física en Word: {h_h_cm_l:.2f} cm (Ancho página: {l_pw_cm:.2f} cm)')
        print(f"  • Pie de página: {ftr_meta_l.get('filename', 'custom_footer_landscape')} (Original: {ftr_meta_l.get('original_name', 'custom_footer_landscape')}, Hash: {ftr_meta_l.get('version', 'N/A')})")
        print(f"    - Dimensiones originales: {ftr_meta_l.get('width', footer_dims_l[0] if footer_dims_l else 'N/A')}x{ftr_meta_l.get('height', 'N/A')} px | Recorte visual: {(footer_dims_l[0] if footer_dims_l else 'N/A')}x{(footer_dims_l[1] if footer_dims_l else 'N/A')} px")
        print(f'    - Altura física en Word: {l_f_h_cm:.2f} cm | Footer distance: {l_ftr_dist_cm:.2f} cm')
        print(f'  • Márgenes solicitados: Top={l_top_req:.2f}cm, Bottom={l_bot_req:.2f}cm, Left={l_left_cfg:.2f}cm, Right={l_right_cfg:.2f}cm')
        print(f"  • Área segura config: Top={(safe_top_l if safe_top_l is not None else 'Auto')}, Bottom={(safe_bot_l if safe_bot_l is not None else 'Auto')} | Gaps: Header={header_gap_l:.2f}cm, Footer={footer_gap_l:.2f}cm")
        print(f'  • Protección automática: {protect_hf}')
        print(f'  • Márgenes efectivos aplicados: Top={l_top_cfg:.2f}cm, Bottom={l_bot_cfg:.2f}cm, Left={l_left_cfg:.2f}cm, Right={l_right_cfg:.2f}cm')
        print('=' * 75 + '\n')
    from docx.enum.section import WD_ORIENTATION
    for i, section in enumerate(doc.sections):
        sec_orient = target_orientations[i] if i < len(target_orientations) else 'portrait'
        if sec_orient == 'landscape':
            section.orientation = WD_ORIENTATION.LANDSCAPE
            section.page_width = l_pw
            section.page_height = l_ph
            section.top_margin = Cm(l_top_cfg)
            section.bottom_margin = Cm(l_bot_cfg)
            section.left_margin = Cm(l_left_cfg)
            section.right_margin = Cm(l_right_cfg)
            section.footer_distance = Emu(l_footer_dist_emu)
            pgSz = section._sectPr.find(qn('w:pgSz'))
            if pgSz is not None:
                pgSz.set(qn('w:orient'), 'landscape')
        else:
            section.orientation = WD_ORIENTATION.PORTRAIT
            section.page_width = p_pw
            section.page_height = p_ph
            section.top_margin = Cm(p_top_cfg)
            section.bottom_margin = Cm(p_bot_cfg)
            section.left_margin = Cm(p_left_cfg)
            section.right_margin = Cm(p_right_cfg)
            section.footer_distance = Emu(p_footer_dist_emu)
            pgSz = section._sectPr.find(qn('w:pgSz'))
            if pgSz is not None and qn('w:orient') in pgSz.attrib:
                del pgSz.attrib[qn('w:orient')]
    insert_cover_page(doc, pw=dim_short, ph=dim_long, config=config, orientation=cover_orientation)
    insert_back_page(doc, pw=dim_short, ph=dim_long, orientation=backpage_orientation)
    insert_toc_page(doc, config)
    table_cfg = config.get('tables', {})
    if table_cfg.get('ocr_tables', False):
        try:
            pass
        except Exception as e:
            print('OCR table extraction failed: {}'.format(str(e)))
    clean_footers(doc)
    embed_header_image(doc, target_orientations=target_orientations)
    pn_cfg = config.get('page_numbers', {})
    font_name = config.get('font_name', 'Calibri')
    font_size = int(config.get('font_size', 11))
    toc_enabled = config.get('toc', {}).get('enabled', False)
    if pn_cfg.get('enabled', True):
        insert_page_numbers(doc, style=pn_cfg.get('style', 'arabic'), position=pn_cfg.get('position', 'center'), fmt=pn_cfg.get('format', 'page_only'), font_name=font_name, font_size=font_size, toc_enabled=toc_enabled)
    embed_footer_image(doc, target_orientations=target_orientations)
    font_name = config.get('font_name', 'Arial')
    font_size = int(config.get('font_size', 11))
    line_spacing_val = float(config.get('line_spacing', 1.15))
    text_align_str = config.get('text_align', 'left')
    align_map = {'left': WD_ALIGN_PARAGRAPH.LEFT, 'justify': WD_ALIGN_PARAGRAPH.JUSTIFY, 'center': WD_ALIGN_PARAGRAPH.CENTER, 'right': WD_ALIGN_PARAGRAPH.RIGHT, 'distribute': WD_ALIGN_PARAGRAPH.DISTRIBUTE}
    text_align = align_map.get(text_align_str, WD_ALIGN_PARAGRAPH.LEFT)
    try:
        normal_style = doc.styles['Normal']
        normal_style.font.name = font_name
        normal_style.font.size = Pt(font_size)
        rPr = normal_style.element.get_or_add_rPr()
        lang = rPr.find(qn('w:lang'))
        if lang is None:
            lang = OxmlElement('w:lang')
            rPr.append(lang)
        lang.set(qn('w:val'), 'es-BO')
        lang.set(qn('w:eastAsia'), 'es-BO')
        lang.set(qn('w:bidi'), 'es-BO')
    except Exception:
        pass
    link_color_hex = config.get('link_color', '#0563C1')
    try:
        link_rgb = hex_to_rgb(link_color_hex)
    except Exception:
        link_rgb = (5, 99, 193)

    def _apply_body_paragraph(paragraph):
        """Apply body font/size/align to a non-heading paragraph."""
        is_heading = paragraph.style.name.startswith('Heading')
        has_drawing = bool(paragraph._p.findall(qn('w:r') + '/' + qn('w:drawing')))
        if not has_drawing:
            has_drawing = bool(paragraph._p.findall('.//' + qn('w:drawing')))
        has_text = any((r.text.strip() for r in paragraph.runs)) or bool(paragraph.text.strip())
        if not has_drawing and (not has_text):
            pPr = paragraph._p.get_or_add_pPr()
            spacing = pPr.find(qn('w:spacing'))
            if spacing is None:
                spacing = OxmlElement('w:spacing')
                pPr.append(spacing)
            spacing.set(qn('w:line'), '120')
            spacing.set(qn('w:lineRule'), 'auto')
            spacing.set(qn('w:before'), '0')
            spacing.set(qn('w:after'), '0')
            return
        if has_drawing and (not has_text):
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif not is_heading:
            for run in paragraph.runs:
                run.font.name = font_name
                run.font.size = Pt(font_size)
            paragraph.alignment = text_align
        pPr = paragraph._p.get_or_add_pPr()
        spacing = pPr.find(qn('w:spacing'))
        if spacing is None:
            spacing = OxmlElement('w:spacing')
            pPr.append(spacing)
        spacing.set(qn('w:line'), str(int(line_spacing_val * 240)))
        spacing.set(qn('w:lineRule'), 'auto')
        p_rPr = pPr.find(qn('w:rPr'))
        if p_rPr is None:
            p_rPr = OxmlElement('w:rPr')
            pPr.insert(0, p_rPr)
        p_rFonts = p_rPr.find(qn('w:rFonts'))
        if p_rFonts is None:
            p_rFonts = OxmlElement('w:rFonts')
            p_rPr.append(p_rFonts)
        p_rFonts.set(qn('w:ascii'), font_name)
        p_rFonts.set(qn('w:hAnsi'), font_name)
        p_rFonts.set(qn('w:cs'), font_name)
        p_sz = p_rPr.find(qn('w:sz'))
        if p_sz is None:
            p_sz = OxmlElement('w:sz')
            p_rPr.append(p_sz)
        p_sz.set(qn('w:val'), str(font_size * 2))
        p_szCs = p_rPr.find(qn('w:szCs'))
        if p_szCs is None:
            p_szCs = OxmlElement('w:szCs')
            p_rPr.append(p_szCs)
        p_szCs.set(qn('w:val'), str(font_size * 2))
        wc = pPr.find(qn('w:widowControl'))
        if wc is None:
            wc = OxmlElement('w:widowControl')
            pPr.append(wc)
        wc.set(qn('w:val'), '1')
    past_cover_body = False
    for paragraph in doc.paragraphs:
        if not past_cover_body:
            for run in paragraph.runs:
                for br in run._r.findall(qn('w:br')):
                    if br.get(qn('w:type')) == 'page':
                        past_cover_body = True
            continue
        _apply_body_paragraph(paragraph)
    SYMBOL_FONTS = {'symbol', 'wingdings', 'wingdings 2', 'wingdings 3', 'webdings', 'courier new'}
    try:
        numbering_part = doc.part.numbering_part
        if numbering_part is not None:
            numbering_elm = numbering_part._element
            for lvl in numbering_elm.findall('.//' + qn('w:lvl')):
                rPr = lvl.find(qn('w:rPr'))
                if rPr is not None:
                    existing_fonts = rPr.find(qn('w:rFonts'))
                    if existing_fonts is not None:
                        cur_font = (existing_fonts.get(qn('w:ascii')) or '').lower()
                        if cur_font in SYMBOL_FONTS:
                            continue
                numFmt = lvl.find(qn('w:numFmt'))
                if numFmt is not None and numFmt.get(qn('w:val')) == 'bullet':
                    continue
                if rPr is None:
                    rPr = OxmlElement('w:rPr')
                    lvl.append(rPr)
                rFonts = rPr.find(qn('w:rFonts'))
                if rFonts is None:
                    rFonts = OxmlElement('w:rFonts')
                    rPr.append(rFonts)
                rFonts.set(qn('w:ascii'), font_name)
                rFonts.set(qn('w:hAnsi'), font_name)
                rFonts.set(qn('w:cs'), font_name)
    except Exception:
        pass
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    _apply_body_paragraph(para)
                    pPr = para._p.get_or_add_pPr()
                    spacing = pPr.find(qn('w:spacing'))
                    if spacing is None:
                        spacing = OxmlElement('w:spacing')
                        pPr.append(spacing)
                    spacing.set(qn('w:before'), '0')
                    spacing.set(qn('w:after'), '0')
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            parent = run._r.getparent()
            if parent is not None and parent.tag.endswith('}hyperlink'):
                run.font.color.rgb = RGBColor(*link_rgb)
                run.font.underline = True
    headings_cfg = config.get('headings', {})
    heading_style_map = {'Heading 1': 'h1', 'Heading 2': 'h2', 'Heading 3': 'h3'}
    import copy as _copy
    from docx.enum.style import WD_STYLE_TYPE
    _heading_outline = {'Heading 1': '0', 'Heading 2': '1', 'Heading 3': '2'}
    _heading_styles_available = {}
    for heading_name, outline_lvl in _heading_outline.items():
        try:
            h_style = doc.styles[heading_name]
            _heading_styles_available[heading_name] = True
        except KeyError:
            _heading_styles_available[heading_name] = False
            continue
        pPr = h_style.element.find(qn('w:pPr'))
        if pPr is None:
            pPr = OxmlElement('w:pPr')
            h_style.element.append(pPr)
        for numPr in pPr.findall(qn('w:numPr')):
            pPr.remove(numPr)
        outlineLvl = pPr.find(qn('w:outlineLvl'))
        if outlineLvl is None:
            outlineLvl = OxmlElement('w:outlineLvl')
            pPr.append(outlineLvl)
        outlineLvl.set(qn('w:val'), outline_lvl)
    import re as _re

    def _is_all_bold(paragraph):
        """Returns True if paragraph has runs and all visible runs are bold."""
        runs = [r for r in paragraph.runs if r.text.strip()]
        return bool(runs) and all((r.font.bold for r in runs))

    def _detect_heading_level(paragraph, is_first=False):
        """
        Returns (level, is_numbered).
        level: 'h1', 'h2', 'h3', or None
        is_numbered: True → numbered pattern or existing Heading style (appears in TOC)
                     False → bold-short-text fallback or doc title (styling only, NOT in TOC)
        """
        if is_first:
            return ('h1', False)
        sname = paragraph.style.name
        if sname == 'Heading 1':
            return ('h1', True)
        if sname == 'Heading 2':
            return ('h2', True)
        if sname == 'Heading 3':
            return ('h3', True)
        if sname.startswith('Heading'):
            return ('h2', True)
        text = paragraph.text.strip()
        if not text or not _is_all_bold(paragraph):
            return (None, False)
        if _re.match('^\\d+\\.\\d+\\.\\d+[\\.)\\s]', text):
            return ('h3', True)
        if _re.match('^\\d+\\.\\d+[\\.)\\s]', text):
            return ('h2', True)
        if _re.match('^\\d+[\\.\\)]\\s+\\S', text):
            return ('h1', True)
        if len(text) < 120 and (not text.startswith('-')) and (not text.startswith('*')):
            return ('h2', False)
        return (None, False)

    def _apply_heading_cfg(paragraph, h_cfg, override_align=None):
        """Apply title/heading config dict to all runs of a paragraph."""
        for run in paragraph.runs:
            font_override = h_cfg.get('font', '')
            run.font.name = font_override if font_override else font_name
            size_val = h_cfg.get('size', '')
            if size_val and str(size_val).strip():
                try:
                    run.font.size = Pt(int(str(size_val).strip()))
                except (ValueError, TypeError):
                    pass
            color_val = h_cfg.get('color', '')
            if color_val and str(color_val).strip():
                try:
                    rgb = hex_to_rgb(str(color_val).strip())
                    run.font.color.rgb = RGBColor(*rgb)
                    rPr = run._r.get_or_add_rPr()
                    color_elem = rPr.find(qn('w:color'))
                    if color_elem is not None:
                        for attr in ['w:themeColor', 'w:themeShade', 'w:themeTint']:
                            key = qn(attr)
                            if key in color_elem.attrib:
                                del color_elem.attrib[key]
                except Exception:
                    pass
            bold_val = h_cfg.get('bold')
            if bold_val is not None:
                run.font.bold = bool(bold_val)
            italic_val = h_cfg.get('italic')
            if italic_val is not None:
                run.font.italic = bool(italic_val)
        if override_align:
            align_map_local = {'left': WD_ALIGN_PARAGRAPH.LEFT, 'center': WD_ALIGN_PARAGRAPH.CENTER, 'right': WD_ALIGN_PARAGRAPH.RIGHT, 'justify': WD_ALIGN_PARAGRAPH.JUSTIFY}
            paragraph.alignment = align_map_local.get(override_align, WD_ALIGN_PARAGRAPH.LEFT)
        paragraph.paragraph_format.keep_with_next = True
        paragraph.paragraph_format.page_break_before = False
        paragraph.paragraph_format.space_before = Pt(0)
        paragraph.paragraph_format.space_after = Pt(0)
        color_val = h_cfg.get('color', '')
        if color_val and str(color_val).strip():
            try:
                rgb = hex_to_rgb(str(color_val).strip())
                pPr = paragraph._p.get_or_add_pPr()
                rPr = pPr.find(qn('w:rPr'))
                if rPr is None:
                    rPr = OxmlElement('w:rPr')
                    pPr.insert(0, rPr)
                color_elem = rPr.find(qn('w:color'))
                if color_elem is None:
                    color_elem = OxmlElement('w:color')
                    rPr.append(color_elem)
                color_elem.set(qn('w:val'), '{:02X}{:02X}{:02X}'.format(*rgb))
            except Exception:
                pass
    for style_name, key in heading_style_map.items():
        h_cfg = headings_cfg.get(key, {})
        if not h_cfg:
            continue
        try:
            h_style = doc.styles[style_name]
            h_font = h_style.font
            h_font.name = font_name
            size_val = h_cfg.get('size', '')
            if size_val and str(size_val).strip():
                h_font.size = Pt(int(str(size_val).strip()))
            color_val = h_cfg.get('color', '')
            if color_val and str(color_val).strip():
                rgb = hex_to_rgb(str(color_val).strip())
                h_font.color.rgb = RGBColor(*rgb)
            bold_val = h_cfg.get('bold')
            if bold_val is not None:
                h_font.bold = bool(bold_val)
        except Exception:
            pass
    first_found = False
    past_cover = False
    past_toc = False
    toc_enabled = config.get('toc', {}).get('enabled', False)
    for paragraph in doc.paragraphs:
        if not past_cover:
            has_page_break = False
            for run in paragraph.runs:
                for br in run._r.findall(qn('w:br')):
                    if br.get(qn('w:type')) == 'page':
                        has_page_break = True
            if has_page_break:
                past_cover = True
            continue
        if toc_enabled and (not past_toc):
            has_fld = bool(paragraph._p.findall('.//' + qn('w:fldChar')))
            is_toc_title = paragraph.text.strip() == config.get('toc', {}).get('title', 'ÍNDICE')
            if has_fld or is_toc_title:
                continue
            text = paragraph.text.strip()
            if not text:
                has_pb = bool(paragraph._p.findall('.//' + qn('w:br')))
                if has_pb:
                    continue
            else:
                past_toc = True
        is_first = False
        if not first_found and paragraph.text.strip():
            is_first = True
            first_found = True
        current_sname = paragraph.style.name if paragraph.style else ''
        is_already_heading = current_sname.startswith('Heading') or current_sname.startswith('Título') or current_sname.startswith('Titulo')
        level, is_numbered = _detect_heading_level(paragraph, is_first=is_first)
        if not level and is_already_heading:
            level = 'h1' if '1' in current_sname else 'h2' if '2' in current_sname else 'h3' if '3' in current_sname else 'h2'
            is_numbered = True
        if not level:
            continue
        paragraph.paragraph_format.keep_with_next = True
        paragraph.paragraph_format.page_break_before = False
        if is_first:
            dt_cfg = headings_cfg.get('doc_title', {})
            if dt_cfg:
                _apply_heading_cfg(paragraph, dt_cfg, override_align=dt_cfg.get('align', ''))
        else:
            if is_numbered:
                style_name = {'h1': 'Heading 1', 'h2': 'Heading 2', 'h3': 'Heading 3'}.get(level, 'Heading 2')
                if is_already_heading:
                    pPr = paragraph._p.get_or_add_pPr()
                    outlineLvl = pPr.find(qn('w:outlineLvl'))
                    if outlineLvl is None:
                        outlineLvl = OxmlElement('w:outlineLvl')
                        pPr.append(outlineLvl)
                    outlineLvl.set(qn('w:val'), {'h1': '0', 'h2': '1', 'h3': '2'}.get(level, '1'))
                elif _heading_styles_available.get(style_name, False):
                    try:
                        pPr = paragraph._p.find(qn('w:pPr'))
                        saved_numPr = None
                        if pPr is not None:
                            numPr_el = pPr.find(qn('w:numPr'))
                            if numPr_el is not None:
                                saved_numPr = _copy.deepcopy(numPr_el)
                        paragraph.style = doc.styles[style_name]
                        if saved_numPr is not None:
                            pPr = paragraph._p.get_or_add_pPr()
                            for np in pPr.findall(qn('w:numPr')):
                                pPr.remove(np)
                            pPr.append(saved_numPr)
                    except KeyError:
                        pass
                else:
                    pPr = paragraph._p.get_or_add_pPr()
                    outlineLvl = pPr.find(qn('w:outlineLvl'))
                    if outlineLvl is None:
                        outlineLvl = OxmlElement('w:outlineLvl')
                        pPr.append(outlineLvl)
                    outlineLvl.set(qn('w:val'), {'h1': '0', 'h2': '1', 'h3': '2'}.get(level, '1'))
            if headings_cfg.get(level):
                _apply_heading_cfg(paragraph, headings_cfg[level])
            else:
                paragraph.paragraph_format.keep_with_next = True
                paragraph.paragraph_format.page_break_before = False
    body_elements = list(doc.element.body)
    for idx, el in enumerate(body_elements):
        tag = el.tag.split('}')[-1]
        if tag == 'p':
            pPr = el.find(qn('w:pPr'))
            if pPr is not None and pPr.find(qn('w:keepWithNext')) is not None:
                for next_idx in range(idx + 1, min(len(body_elements), idx + 6)):
                    next_el = body_elements[next_idx]
                    next_tag = next_el.tag.split('}')[-1]
                    if next_tag == 'tbl':
                        break
                    elif next_tag == 'p':
                        next_text = ''.join(next_el.itertext()).strip()
                        if not next_text:
                            n_pPr = next_el.get_or_add_pPr()
                            if n_pPr.find(qn('w:keepWithNext')) is None:
                                n_pPr.append(OxmlElement('w:keepWithNext'))
                        else:
                            break
                    else:
                        break
    tables_cfg = config.get('tables', {})
    if tables_cfg and doc.tables:
        header_bg = tables_cfg.get('header_bg', '#4E2A84')
        header_text_color = tables_cfg.get('header_text', '#FFFFFF')
        border_v = border_style_to_val(tables_cfg.get('border_v', 'single'))
        border_h = border_style_to_val(tables_cfg.get('border_h', 'single'))
        border_v_color_hex = tables_cfg.get('border_v_color', '#000000').lstrip('#')
        border_h_color_hex = tables_cfg.get('border_h_color', '#000000').lstrip('#')
        border_outline_color_hex = tables_cfg.get('border_outline_color', '#000000').lstrip('#')
        border_outline_sz = str(tables_cfg.get('border_outline_sz', 4))
        zebra = tables_cfg.get('zebra', True)
        zebra_color_hex = tables_cfg.get('zebra_color', '#f1f5f9').lstrip('#').upper()
        align_numbers = tables_cfg.get('align_numbers', True)
        header_bg_rgb = hex_to_rgb(header_bg)
        header_text_rgb = hex_to_rgb(header_text_color)
        sec_idx = 0
        element_section_map = {}
        for child in doc.element.body:
            element_section_map[id(child)] = sec_idx
            tag = child.tag.split('}')[-1]
            has_sectPr = False
            if tag == 'p':
                pPr = child.find(qn('w:pPr'))
                if pPr is not None and pPr.find(qn('w:sectPr')) is not None:
                    has_sectPr = True
            elif tag == 'sectPr':
                has_sectPr = True
            if has_sectPr and sec_idx < len(doc.sections) - 1:
                sec_idx += 1
        for table in doc.tables:
            sec_i = element_section_map.get(id(table._tbl), 0)
            sec = doc.sections[min(sec_i, len(doc.sections) - 1)]
            useful_width_emu = sec.page_width - sec.left_margin - sec.right_margin
            useful_width_dxa = max(100, int(useful_width_emu / 635))
            table.autofit = True
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            tblPr = table._tbl.tblPr
            tblW = tblPr.find(qn('w:tblW'))
            if tblW is None:
                tblW = OxmlElement('w:tblW')
                tblPr.insert(0, tblW)
            tblW.set(qn('w:w'), str(useful_width_dxa))
            tblW.set(qn('w:type'), 'dxa')
            tblCellMar = tblPr.find(qn('w:tblCellMar'))
            if tblCellMar is None:
                tblCellMar = OxmlElement('w:tblCellMar')
                tblPr.append(tblCellMar)
            for m_side, m_val in [('top', '120'), ('bottom', '120'), ('left', '160'), ('right', '160')]:
                node = tblCellMar.find(qn(f'w:{m_side}'))
                if node is None:
                    node = OxmlElement(f'w:{m_side}')
                    tblCellMar.append(node)
                node.set(qn('w:w'), m_val)
                node.set(qn('w:type'), 'dxa')
            tblGrid = table._tbl.find(qn('w:tblGrid'))
            total_grid_w = 0
            if tblGrid is not None:
                gridCols = tblGrid.findall(qn('w:gridCol'))
                if gridCols:
                    total_grid_w = sum((int(gc.get(qn('w:w') or '0')) for gc in gridCols if (gc.get(qn('w:w')) or '').isdigit()))
                    if total_grid_w > 0:
                        for gc in gridCols:
                            old_w = int(gc.get(qn('w:w') or '0')) if (gc.get(qn('w:w')) or '').isdigit() else 0
                            new_w = max(1, int(old_w * useful_width_dxa / total_grid_w))
                            gc.set(qn('w:w'), str(new_w))
                    else:
                        col_w = useful_width_dxa // len(gridCols)
                        for gc in gridCols:
                            gc.set(qn('w:w'), str(col_w))
            row0 = table.rows[0]
            r0_trPr = row0._tr.get_or_add_trPr()
            has_explicit_th = r0_trPr.find(qn('w:tblHeader')) is not None
            r0_bolds = []
            r0_shds = []
            for c in row0.cells:
                tcPr = c._tc.get_or_add_tcPr()
                shd = tcPr.find(qn('w:shd'))
                if shd is not None:
                    r0_shds.append((shd.get(qn('w:fill')) or '').upper())
                runs = [r for p in c.paragraphs for r in p.runs if r.text.strip()]
                if runs:
                    r0_bolds.append(all((bool(r.bold) for r in runs)))
            is_all_bold = len(r0_bolds) > 0 and all(r0_bolds)
            has_header_shd = any((s in ('16365D', '4E2A84') or (s and s not in ('FFFFFF', 'F3F6F8', 'F1F5F9', 'AUTO')) for s in r0_shds))
            has_zebra_shd = any((s in ('F3F6F8', 'F1F5F9') for s in r0_shds))
            if has_explicit_th:
                table_has_header = True
            elif not is_all_bold and has_zebra_shd:
                table_has_header = False
            elif is_all_bold or has_header_shd:
                table_has_header = True
            else:
                table_has_header = True
            data_row_count = 0
            for row_idx, row in enumerate(table.rows):
                is_header = row_idx == 0 and table_has_header
                if not is_header:
                    is_zebra_row = zebra and data_row_count % 2 == 1
                    data_row_count += 1
                else:
                    is_zebra_row = False
                tr = row._tr
                trPr = tr.get_or_add_trPr()
                tblHeader = trPr.find(qn('w:tblHeader'))
                if is_header:
                    if tblHeader is None:
                        tblHeader = OxmlElement('w:tblHeader')
                        trPr.append(tblHeader)
                elif tblHeader is not None:
                    trPr.remove(tblHeader)
                cantSplit = trPr.find(qn('w:cantSplit'))
                if cantSplit is None:
                    cantSplit = OxmlElement('w:cantSplit')
                    trPr.append(cantSplit)
                num_rows = len(table.rows)
                for cell_idx, cell in enumerate(row.cells):
                    num_cols = len(row.cells)
                    tc = cell._tc
                    tcPr = tc.get_or_add_tcPr()
                    vAlign = tcPr.find(qn('w:vAlign'))
                    if vAlign is None:
                        vAlign = OxmlElement('w:vAlign')
                        tcPr.append(vAlign)
                    vAlign.set(qn('w:val'), 'center')
                    existing_noWrap = tcPr.find(qn('w:noWrap'))
                    if existing_noWrap is not None:
                        tcPr.remove(existing_noWrap)
                    for old_shd in tcPr.findall(qn('w:shd')):
                        tcPr.remove(old_shd)
                    if is_header or is_zebra_row:
                        shd = OxmlElement('w:shd')
                        shd.set(qn('w:val'), 'clear')
                        shd.set(qn('w:color'), 'auto')
                        if is_header:
                            fill_color = '{:02X}{:02X}{:02X}'.format(*header_bg_rgb)
                        else:
                            fill_color = zebra_color_hex
                        shd.set(qn('w:fill'), fill_color)
                        tcPr.append(shd)
                    for para in cell.paragraphs:
                        pPr = para._p.find(qn('w:pPr'))
                        if pPr is not None:
                            for shd_elem in pPr.findall(qn('w:shd')):
                                pPr.remove(shd_elem)
                        for run in para.runs:
                            run.font.name = font_name
                            run.font.size = Pt(font_size)
                            run.font.highlight_color = None
                            rPr = run._r.find(qn('w:rPr'))
                            if rPr is not None:
                                for shd_elem in rPr.findall(qn('w:shd')):
                                    rPr.remove(shd_elem)
                            if is_header:
                                run.font.bold = True
                                run.font.color.rgb = RGBColor(*header_text_rgb)
                        para.paragraph_format.space_before = Pt(0)
                        para.paragraph_format.space_after = Pt(0)
                        para.paragraph_format.line_spacing = 1.0
                        if is_header:
                            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        else:
                            text_stripped = cell.text.strip().replace(',', '.').replace('%', '').replace(' ', '')
                            is_num = False
                            if align_numbers and text_stripped:
                                try:
                                    float(text_stripped)
                                    is_num = True
                                except ValueError:
                                    pass
                            if is_num:
                                para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                                _noWrap = tcPr.find(qn('w:noWrap'))
                                if _noWrap is None:
                                    _noWrap = OxmlElement('w:noWrap')
                                    tcPr.append(_noWrap)
                            else:
                                para.alignment = WD_ALIGN_PARAGRAPH.LEFT
                        if is_header:
                            para.paragraph_format.keep_with_next = True
                        else:
                            para.paragraph_format.keep_with_next = False
                    is_first_row = row_idx == 0
                    is_last_row = row_idx == num_rows - 1
                    is_first_col = cell_idx == 0
                    is_last_col = cell_idx == num_cols - 1
                    border_kwargs = {}
                    if is_first_row:
                        border_kwargs['top'] = {'val': 'single', 'sz': border_outline_sz, 'color': border_outline_color_hex}
                    elif border_h != 'nil':
                        border_kwargs['top'] = {'val': border_h, 'sz': '4', 'color': border_h_color_hex}
                    if is_last_row:
                        border_kwargs['bottom'] = {'val': 'single', 'sz': border_outline_sz, 'color': border_outline_color_hex}
                    elif border_h != 'nil':
                        border_kwargs['bottom'] = {'val': border_h, 'sz': '4', 'color': border_h_color_hex}
                    if is_first_col:
                        border_kwargs['left'] = {'val': 'single', 'sz': border_outline_sz, 'color': border_outline_color_hex}
                    elif border_v != 'nil':
                        border_kwargs['left'] = {'val': border_v, 'sz': '4', 'color': border_v_color_hex}
                    if is_last_col:
                        border_kwargs['right'] = {'val': 'single', 'sz': border_outline_sz, 'color': border_outline_color_hex}
                    elif border_v != 'nil':
                        border_kwargs['right'] = {'val': border_v, 'sz': '4', 'color': border_v_color_hex}
                    if border_kwargs:
                        set_cell_border(cell, **border_kwargs)
    sec_idx = 0
    elem_sec_map = {}
    for child in doc.element.body:
        elem_sec_map[id(child)] = sec_idx
        tag = child.tag.split('}')[-1]
        has_sectPr = False
        if tag == 'p':
            pPr = child.find(qn('w:pPr'))
            if pPr is not None and pPr.find(qn('w:sectPr')) is not None:
                has_sectPr = True
        elif tag == 'sectPr':
            has_sectPr = True
        if has_sectPr and sec_idx < len(doc.sections) - 1:
            sec_idx += 1
    for paragraph in doc.paragraphs:
        sec_i = elem_sec_map.get(id(paragraph._p), 0)
        sec = doc.sections[min(sec_i, len(doc.sections) - 1)]
        useful_width_emu = sec.page_width - sec.left_margin - sec.right_margin
        for inline in paragraph._p.findall('.//' + qn('wp:inline')):
            extent = inline.find(qn('wp:extent'))
            if extent is None:
                continue
            try:
                cx = int(extent.get('cx', '0'))
                cy = int(extent.get('cy', '0'))
                if cx > useful_width_emu and useful_width_emu > 0:
                    scale = useful_width_emu / cx
                    new_cx = int(useful_width_emu)
                    new_cy = max(1, int(cy * scale))
                    extent.set('cx', str(new_cx))
                    extent.set('cy', str(new_cy))
                    xfrm_ext = inline.find('.//' + qn('a:xfrm') + '/' + qn('a:ext'))
                    if xfrm_ext is not None:
                        xfrm_ext.set('cx', str(new_cx))
                        xfrm_ext.set('cy', str(new_cy))
            except Exception:
                pass