import sys
import os
import json
import subprocess
import tkinter as tk
from tkinter import filedialog, messagebox
import tkinter.ttk as ttk
import io
import time
import re
import shutil
import logging
import threading
import queue
import tempfile
import ctypes

# DPI awareness for sharp rendering on HiDPI/125%/150% Windows displays
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(1)
except Exception:
    pass

try:
    from tkinterdnd2 import TkinterDnD, DND_FILES
except ImportError:
    raise ImportError("tkinterdnd2 is required. Run: pip install tkinterdnd2")

# ===== Lazy dependency install (run.bat handles this; kept as fallback) =====
def _install(pkg):
    subprocess.check_call([sys.executable, '-m', 'pip', 'install', pkg, '--quiet', '--no-cache-dir'])

def _try_import(module, pkg=None):
    try:
        return __import__(module)
    except ImportError:
        _install(pkg or module)
        return __import__(module)

_try_import("barcode", "python-barcode")
_try_import("PIL", "Pillow")
_try_import("win32com", "pywin32")
_try_import("pdfplumber")
_try_import("openpyxl")

import barcode
from barcode.writer import ImageWriter
from PIL import Image, ImageTk, ImageDraw
import win32com.client
import pdfplumber
import openpyxl
from concurrent.futures import ThreadPoolExecutor

SCRIPT_DIR  = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(SCRIPT_DIR, "config.json")
LOG_DIR     = os.path.join(SCRIPT_DIR, "logs")
os.makedirs(LOG_DIR, exist_ok=True)

logging.basicConfig(
    filename=os.path.join(LOG_DIR, "app.log"),
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
    encoding="utf-8" if sys.version_info >= (3, 9) else None
)
logger = logging.getLogger("zamzam")

PDF_PATTERNS = [
    re.compile(r'^([A-Za-z0-9.\-_/]+)\s+(.+?)\s+([\d,.\-]+)\s+([\d,.\-]+)\s+([\d,.\-]+)$'),
    re.compile(r'^([A-Za-z0-9.\-_/]+)\s+(.+?)\s+([\d,.\-]+)\s+([\d,.\-]+)$'),
    re.compile(r'^(\d{5,})\s+(.+?)\s+([\d,.\-]+)\s+([\d,.\-]+)$'),
]

DESIGNS = {
    "MALL PETIT": {
        "updater": os.path.join(SCRIPT_DIR, "updater_generic.jsx"),
        "montage": os.path.join(SCRIPT_DIR, "montage_generic.jsx"),
        "ticket":  os.path.join(SCRIPT_DIR, "Ticket Mall petite.ai"),
        "info":    "Dynamic: A5 (1-6), A4 (7-15), A3 (16+)",
        "key":     "mall"
    },
    "MALL MOYEN": {
        "updater": os.path.join(SCRIPT_DIR, "updater_generic.jsx"),
        "montage": os.path.join(SCRIPT_DIR, "montage_generic.jsx"),
        "ticket":  os.path.join(SCRIPT_DIR, "Ticket Mall moyen.ai"),
        "info":    "16 cards / page (4×4) A3",
        "key":     "moyen"
    },
    "HOME 3x3": {
        "updater": os.path.join(SCRIPT_DIR, "updater_generic.jsx"),
        "montage": os.path.join(SCRIPT_DIR, "montage_generic.jsx"),
        "ticket":  os.path.join(SCRIPT_DIR, "Ticket home.ai"),
        "info":    "9 cards / page (3×3) A3",
        "key":     "home"
    },
    "MALL A5": {
        "updater": os.path.join(SCRIPT_DIR, "updater_generic.jsx"),
        "montage": os.path.join(SCRIPT_DIR, "montage_generic.jsx"),
        "ticket":  os.path.join(SCRIPT_DIR, "Ticket Mall a5.ai"),
        "info":    "2 cards / page (2×1) A3",
        "key":     "a5"
    },
    "TAPIS MALL": {
        "updater": os.path.join(SCRIPT_DIR, "updater_generic.jsx"),
        "montage": os.path.join(SCRIPT_DIR, "montage_generic.jsx"),
        "ticket":  os.path.join(SCRIPT_DIR, "Ettiquette tapis mall.ai"),
        "info":    "8 cards / page (4×2) A3",
        "key":     "tapis"
    },
    "HOME TAPIS": {
        "updater": os.path.join(SCRIPT_DIR, "updater_generic.jsx"),
        "montage": os.path.join(SCRIPT_DIR, "montage_generic.jsx"),
        "ticket":  os.path.join(SCRIPT_DIR, "HOME TAPIS TICKET.ai"),
        "info":    "8 cards / page (4×2) A3",
        "key":     "home_tapis"
    }
}

DESIGN_LABELS = {
    "MALL PETIT":  "Mall — Small (dynamic A5/A4/A3)",
    "MALL MOYEN":  "Mall — Medium 16/page",
    "HOME 3x3":    "Home — 3×3 grid (9/page)",
    "MALL A5":     "Mall — A5 pair (2/page)",
    "TAPIS MALL":  "Mall Carpet — 4×2 (8/page)",
    "HOME TAPIS":  "Home Carpet — 4×2 (8/page)",
}

# ===========================================================
# Parsing helpers
# ===========================================================
def _extract_ref_from_name(name):
    # Match codes like ALK-2045, ALK2045 anywhere in the name (prioritise end)
    m = re.search(r'\b([A-Z]{2,6}-\d{3,10}(?:[A-Z0-9]*)?)\s*$', name)
    if m: return m.group(1), name[:m.start()].strip()
    m = re.search(r'\b([A-Z]{2,6}\d{4,10})\s*$', name)
    if m: return m.group(1), name[:m.start()].strip()
    m = re.search(r'\b(\d{5,15})\s*$', name)
    if m: return m.group(1), name[:m.start()].strip()
    m = re.match(r'^([A-Z]{2,6}\.\d{4,10})\s+(.+)', name)
    if m: return m.group(1), m.group(2).strip()
    m = re.match(r'^(\d{5,15})\s+(.+)', name)
    if m: return m.group(1), m.group(2).strip()
    # Match codes embedded in the middle, e.g. "HUMIDIFICATEUR ALK-2045 80L ALASKA"
    m = re.search(r'\b([A-Z]{2,6}-\d{3,10})\b', name)
    if m: return m.group(1), (name[:m.start()] + name[m.end():]).strip()
    return None, name

def _looks_like_price(val):
    s = str(val).strip()
    if not s: return False
    if re.match(r'^\d{1,3}(?:[ .]\d{3})*[.,]\d{2}$', s): return True
    m = re.match(r'^(\d{3,})[.,]\d{2}$', s.replace(' ', ''))
    return bool(m)

def _looks_like_qty(val):
    s = str(val).strip()
    if not s: return False
    try:
        num = float(s.replace(' ', '').replace(',', '.'))
        return num == int(num) and 0 < num <= 9999
    except Exception:
        return False

def _normalize_price(val):
    try:
        s = str(val).strip()
        if not s: return '0'
        # French format: "2 499,00" — collapse thousands-space first
        s = re.sub(r'\b(\d{1,3})\s(\d{3})\b', r'\1\2', s)
        s = s.replace(' ', '')
        if ',' in s and '.' in s:
            s = s.replace('.', '').replace(',', '.') if s.rfind(',') > s.rfind('.') else s.replace(',', '')
        else:
            s = s.replace(',', '.')
        return str(int(float(s)))
    except Exception:
        return str(val).strip()

def _normalize_qty(val):
    try:
        raw = str(val).strip()
        if not raw: return 1
        num = float(raw.replace(' ', '').replace(',', '.'))
        result = int(num)
        if result > 999:
            logger.warning(f"Qty {result} capped at 1")
            return 1
        return max(1, result)
    except Exception:
        return 1

def _map_columns(headers):
    mapping = {}
    for i, h in enumerate(headers):
        hl = h.lower().strip()
        if hl in ('ref','reference','réf','référence','code','article','رمز','product_ref_1','product ref'):
            mapping['ref'] = i
        elif hl in ('name','nom','désignation','designation','désignation','produit désigné','product','produit','اسم','product_name_1','product name'):
            mapping['name'] = i
        elif hl in ('price','prix','p.u','pu','p.u.','unit price','سعر','product_price_1','product price'):
            mapping['price'] = i
    for i, h in enumerate(headers):
        hl = h.lower().strip()
        if hl in ('qty','quantité','quantite','quantity','qté','qte','qt','عدد','الكمية'):
            mapping['qty'] = i
    return mapping

def _detect_columns(sample_rows):
    if len(sample_rows) < 2 or max(len(r) for r in sample_rows) < 4:
        return None
    c2p = sum(1 for r in sample_rows if len(r) > 2 and _looks_like_price(r[2]))
    c2q = sum(1 for r in sample_rows if len(r) > 2 and _looks_like_qty(r[2]))
    c3p = sum(1 for r in sample_rows if len(r) > 3 and _looks_like_price(r[3]))
    c3q = sum(1 for r in sample_rows if len(r) > 3 and _looks_like_qty(r[3]))
    if c3p > c2p and c2q > c3q:
        return {'ref': 0, 'name': 1, 'price': 3, 'qty': 2}
    return None

def _parse_table_row(row, col_map):
    sorted_cols = sorted([(idx, key) for key, idx in col_map.items() if idx is not None])
    if not sorted_cols:
        return None
        
    vals = {}
    for i, (idx, key) in enumerate(sorted_cols):
        next_idx = sorted_cols[i+1][0] if i+1 < len(sorted_cols) else len(row)
        val = ''
        for cell in row[idx:next_idx]:
            if cell is not None:
                s = str(cell).strip()
                if s:
                    val = s
                    break
        vals[key] = val
        
    ref = vals.get('ref', '')
    name = vals.get('name', '')
    price_raw = vals.get('price', '0')
    qty_raw = vals.get('qty', '1')
    
    if not ref and not name:
        return None
    if ref.lower() in ('ref','reference','code','article','رمز','الكود'):
        return None
    if name.lower() in ('name','nom','product','produit','اسم','المنتج','désignation','designation'):
        return None
    if not ref and name:
        er, cn = _extract_ref_from_name(name)
        if er:
            ref = er
            name = cn
        else:
            # No extractable ref — use a sanitised version of the full name as ref
            # so the row isn't discarded by the ref-required filter downstream
            ref = re.sub(r'[^A-Za-z0-9\-]', '_', name)[:30]
            
    return {
        'ref': ref,
        'name': name,
        'price': _normalize_price(price_raw),
        'qty': _normalize_qty(qty_raw)
    }

def _rows_to_products(rows, col_map):
    products = []
    for row in rows:
        ref  = str(row[col_map['ref']]).strip()   if col_map.get('ref')   is not None and col_map['ref']   < len(row) else ''
        name = str(row[col_map['name']]).strip()  if col_map.get('name')  is not None and col_map['name']  < len(row) else ''
        pr   = str(row[col_map['price']]).strip() if col_map.get('price') is not None and col_map['price'] < len(row) else '0'
        qr   = str(row[col_map['qty']]).strip()   if col_map.get('qty')   is not None and col_map['qty']   < len(row) else '1'
        if not ref and not name: continue
        if not ref and name:
            er, cn = _extract_ref_from_name(name)
            if er: ref = er; name = cn
            else: ref = re.sub(r'[^A-Za-z0-9\-]', '_', name)[:30]
        products.append({'ref': ref, 'name': name, 'price': _normalize_price(pr), 'qty': _normalize_qty(qr)})
    return products

# ===========================================================
# PDF -> Products
# ===========================================================
def pdf_to_products(pdf_path):
    best = []
    best_score = 0
    
    def get_products_score(products):
        if not products: return 0
        score = 0
        for p in products:
            ref = p.get('ref', '')
            name = p.get('name', '')
            price = p.get('price', '0')
            if ref and name and price and price != '0' and '%' not in price:
                score += 1
        return score

    # 1. Try table extraction
    try:
        products_table = []
        with pdfplumber.open(pdf_path) as pdf:
            col_map = None; fallback_buf = []
            for page in pdf.pages:
                table = page.extract_table()
                if table:
                    for row in table:
                        if not row or len(row) < 2: continue
                        sr = [str(c or '').strip() for c in row]
                        joined = ' '.join(sr).lower()
                        if any(kw in joined for kw in ('total','subtotal','page','grand total','summary')): continue
                        if col_map is None:
                            temp = _map_columns(sr)
                            if 'ref' in temp or 'name' in temp:
                                col_map = temp; continue
                            if any(kw in joined for kw in ('ref','reference','name','nom','prix','price','qty')):
                                col_map = {'ref':0,'name':1,'price':2,'qty':3}; continue
                        if col_map is None:
                            col_map = {'ref':0,'name':1,'price':2,'qty':3}
                            fallback_buf.append(sr); continue
                        if fallback_buf:
                            det = _detect_columns(fallback_buf)
                            if det: col_map = det
                            for br in fallback_buf:
                                p = _parse_table_row(br, col_map)
                                if p: products_table.append(p)
                            fallback_buf = []
                        p = _parse_table_row(sr, col_map)
                        if p: products_table.append(p)
            if fallback_buf:
                det = _detect_columns(fallback_buf)
                if det: col_map = det
                for br in fallback_buf:
                    p = _parse_table_row(br, col_map or {'ref':0,'name':1,'price':2,'qty':3})
                    if p: products_table.append(p)
        valid = [p for p in products_table if p['ref'] and p['name'] and len(p['ref']) >= 3 and (re.search(r'\d', p['ref']) or len(p['ref']) >= 6)]
        score = get_products_score(valid)
        if score > best_score or (score == best_score and len(valid) > len(best)):
            best = valid
            best_score = score
    except Exception as e:
        logger.warning(f"extract_table failed for {pdf_path}: {e}")

    # 2. Try regex extraction
    for pat_idx, pattern in enumerate(PDF_PATTERNS):
        try:
            products_re = []
            with pdfplumber.open(pdf_path) as pdf:
                for page in pdf.pages:
                    text = page.extract_text()
                    if not text: continue
                    for line in text.split('\n'):
                        ls = line.strip()
                        if not ls: continue
                        if any(kw in ls.lower() for kw in ('total','subtotal','page','grand total')): continue
                        
                        # Remove discount percentage if present, e.g., " 10% " or " 10,0% "
                        ls = re.sub(r'\s+\d+(?:[.,]\d+)?%\s+', ' ', ls)
                        
                        # Collapse thousands-space in ALL price-like values on the line
                        # e.g., "2 499,00" -> "2499,00"  (French format: space as thousands sep)
                        ls = re.sub(r'\b(\d{1,3})\s(\d{3}[.,]\d{2})\b', r'\1\2', ls)
                        
                        # Remove thousands separator space from the last column (total amount)
                        # e.g., "275,00 1 375,00" -> "275,00 1375,00"
                        ls = re.sub(r'\b(\d+[.,]\d{2})\s+(\d{1,3})\s+(\d{3}[.,]\d{2})$', r'\1 \2\3', ls)
                        m = pattern.match(ls)
                        if m:
                            g = m.groups()
                            ref = g[0].strip(); name = g[1].strip()
                            g2 = g[2] if len(g) > 2 else '0'
                            g3 = g[3] if len(g) > 3 else '0'
                            if _looks_like_price(g2) and not _looks_like_price(g3): price, qty = g2, g3
                            elif _looks_like_price(g3) and not _looks_like_price(g2): price, qty = g3, g2
                            elif _looks_like_qty(g2) and not _looks_like_qty(g3): qty, price = g2, g3
                            else:
                                try:
                                    v2 = float(g2.replace(' ','').replace(',','.'))
                                    v3 = float(g3.replace(' ','').replace(',','.'))
                                    price, qty = (g2, g3) if v2 > v3 else (g3, g2)
                                except Exception:
                                    qty, price = g2, g3
                            if ref.lower() in ('ref','reference','code','article'): continue
                            if not ref and name:
                                er, cn = _extract_ref_from_name(name)
                                if er: ref = er; name = cn
                            if not ref or len(ref) < 3 or not re.search(r'\d', ref): continue
                            products_re.append({'ref': ref, 'name': name, 'price': _normalize_price(price), 'qty': _normalize_qty(qty)})
            valid_re = [p for p in products_re if p['ref'] and p['name']]
            score_re = get_products_score(valid_re)
            if score_re > best_score or (score_re == best_score and len(valid_re) > len(best)):
                best = valid_re
                best_score = score_re
                logger.info(f"regex[{pat_idx}] best for {pdf_path} ({len(valid_re)} products, score {score_re})")
        except Exception as e:
            logger.warning(f"regex[{pat_idx}] failed for {pdf_path}: {e}")
    return best

# ===========================================================
# CSV -> Products
# ===========================================================
def csv_to_products(csv_path):
    raw = None
    for enc in ['utf-8-sig','utf-8','latin-1','cp1252','cp1256']:
        try:
            with open(csv_path, 'r', encoding=enc) as f: raw = f.read()
            break
        except Exception:
            continue
    if raw is None:
        with open(csv_path, 'rb') as f: raw = f.read().decode('latin-1')
    lines = [l for l in raw.replace('\r\n','\n').replace('\r','\n').split('\n') if l.strip()]
    if len(lines) < 2: return []
    delim = ';' if ';' in lines[0] else ','
    headers = [h.strip() for h in lines[0].split(delim)]
    col_map = _map_columns(headers)
    if 'ref' not in col_map and 'name' not in col_map: return []
    rows = [[p.strip() for p in line.split(delim)] for line in lines[1:] if any(line.split(delim))]
    return _rows_to_products(rows, col_map)

# ===========================================================
# Excel -> Products
# ===========================================================
def excel_to_products(xlsx_path):
    try:
        wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
        ws = wb.active
        if ws is None: wb.close(); return []
        rows_iter = ws.iter_rows(values_only=True)
        headers = None; col_map = {}; data_rows = []
        for row in rows_iter:
            if headers is None:
                headers = [str(c) if c is not None else '' for c in row]
                col_map = _map_columns(headers)
                if 'ref' not in col_map and 'name' not in col_map: wb.close(); return []
            else:
                data_rows.append([str(c) if c is not None else '' for c in row])
        wb.close()
        return _rows_to_products(data_rows, col_map)
    except Exception as e:
        logger.warning(f"excel_to_products failed: {e}")
        return []

def get_file_type(fp):
    ext = os.path.splitext(fp)[1].lower()
    return {'.pdf':'pdf','.csv':'csv','.xlsx':'excel','.xls':'excel'}.get(ext, ext.lstrip('.')) or None

# ===========================================================
# Products -> CSV  (FIX: consistent barcode index starting at 0001)
# ===========================================================
def products_to_csv(products, csv_path):
    lines = ["PRODUCT_NAME_1;PRODUCT_REF_1;PRODUCT_PRICE_INT;PRODUCT_IMAGE_1;Qty\n"]
    skipped = 0
    for i, p in enumerate(products):
        if not p['ref'] or not p['name']:
            skipped += 1
            logger.warning(f"Skipping product {i}: ref='{p['ref']}' name='{p['name']}'")
            continue
        # FIX: index starts at 0001 and matches generate_barcodes()
        img_name = f"barcode_{(i+1):04d}"
        safe_name = p['name'].replace(';','-').replace('\n',' ').replace('\r',' ')
        safe_ref  = p['ref'].replace(';','-').replace('\n',' ').replace('\r',' ')
        lines.append(f"{safe_name};{safe_ref};{p['price']};{img_name};{p['qty']}\n")
    if skipped:
        logger.warning(f"products_to_csv: skipped {skipped}/{len(products)}")
    with open(csv_path, 'w', encoding='utf-8-sig', newline='') as f:
        f.writelines(lines)
    return len(products) - skipped

def validate_products(products):
    errors = []; refs_seen = {}
    for i, p in enumerate(products):
        row = i + 2
        if not p['ref']:   errors.append(f"Row {row}: REF empty")
        if not p['name']:  errors.append(f"Row {row}: Name empty")
        if not p['price'] or p['price'] == '0': errors.append(f"Row {row} ({p['ref']}): Price zero")
        if p['ref'] in refs_seen: errors.append(f"Row {row}: Duplicate REF {p['ref']}")
        else: refs_seen[p['ref']] = row
    return errors

# ===========================================================
# Barcodes  (FIX: parallel generation + skip existing + index from 0001)
# ===========================================================
def read_csv(csv_path):
    for enc in ['utf-8-sig','utf-8','latin-1','cp1252']:
        try:
            with open(csv_path, 'r', encoding=enc) as f: return f.readlines()
        except Exception:
            continue
    with open(csv_path, 'rb') as f: return f.read().decode('latin-1').splitlines(keepends=True)

def _gen_one_barcode(args):
    ref, img_name, output_folder = args
    out_path = os.path.join(output_folder, img_name + '.png')
    # FIX: Skip if already exists (saves time on retry)
    if os.path.exists(out_path):
        return True, None
    try:
        code = barcode.get('code128', ref, writer=ImageWriter())
        buf  = io.BytesIO()
        code.write(buf, options={'module_height':15,'quiet_zone':1,
                                  'background':'white','foreground':'black',
                                  'write_text':False,'font_size':0,'text_distance':1})
        buf.seek(0)
        img = Image.open(buf)
        w, h = img.size
        img = img.crop((0, 0, w, int(h * 0.78)))
        img = img.resize((136, 100), Image.LANCZOS)
        img.save(out_path)
        return True, None
    except Exception as e:
        logger.error(f"Barcode failed REF={ref}: {e}")
        return False, ref

def generate_barcodes(csv_path, output_folder):
    lines = read_csv(csv_path)
    tasks = []
    for i, line in enumerate(lines[1:]):
        line = line.strip()
        if not line: continue
        parts = line.split(';')
        if len(parts) < 2: continue
        ref      = parts[1].strip()
        # FIX: index starts at 0001 to match products_to_csv
        img_name = parts[3].strip() if len(parts) > 3 else f'barcode_{i+1:04d}'
        img_name = img_name.replace('.png','').replace('.jpg','')
        if not ref: continue
        tasks.append((ref, img_name, output_folder))

    count = 0; failed = []
    # FIX: Parallel generation — up to 6 workers
    with ThreadPoolExecutor(max_workers=6) as executor:
        for ok, ref in executor.map(_gen_one_barcode, tasks):
            if ok: count += 1
            elif ref: failed.append(ref)

    if failed:
        logger.warning(f"Barcode failures: {', '.join(failed[:10])}")
    return count, failed

# ===========================================================
# Illustrator COM
# ===========================================================
def get_illustrator():
    try:
        return win32com.client.GetActiveObject("Illustrator.Application")
    except Exception:
        try:
            ai = win32com.client.Dispatch("Illustrator.Application")
            time.sleep(3)
            return ai
        except Exception as e:
            logger.error(f"Cannot launch Illustrator: {e}")
            raise

def run_updater_jsx(jsx_path, ticket_path, log_fn):
    try:
        ai = get_illustrator()
        ai.Open(ticket_path.replace("/", "\\"))
        time.sleep(2)
        ai.DoJavaScriptFile(jsx_path)
        return True
    except Exception as e:
        log_fn(f"Updater error: {e}")
        logger.error(f"run_updater_jsx failed: {e}")
        return False

def run_montage_jsx(jsx_path, log_fn, template_path=None):
    try:
        ai = get_illustrator()
        # Open the montage template if provided so AI has an active doc context.
        # Fall back to template_mall.ai if the specific size variant doesn't exist —
        # the JSX will resize the artboard to the correct dimensions from config.json.
        if template_path:
            if not os.path.exists(template_path):
                fallback = os.path.join(SCRIPT_DIR, "template_mall.ai")
                if os.path.exists(fallback):
                    logger.info(f"Montage template not found ({template_path}), using template_mall.ai fallback")
                    template_path = fallback
            if os.path.exists(template_path):
                try:
                    ai.Open(template_path.replace("/", "\\"))
                    time.sleep(2)
                except Exception as oe:
                    logger.warning(f"Pre-open template for montage failed: {oe}")
        ai.DoJavaScriptFile(jsx_path)
        return True
    except Exception as e:
        log_fn(f"Montage error: {e}")
        logger.error(f"run_montage_jsx failed: {e}")
        return False

def close_all_illustrator_docs():
    try:
        ai = win32com.client.GetActiveObject("Illustrator.Application")
        for i in range(ai.Documents.Count - 1, -1, -1):
            try: ai.Documents[i].Close(2)
            except Exception as e: logger.warning(f"Close doc {i}: {e}")
    except Exception:
        pass

# ===========================================================
# Config
# ===========================================================
def save_config(config):
    fd, tmp = tempfile.mkstemp(dir=os.path.dirname(CONFIG_PATH), suffix=".tmp")
    try:
        with os.fdopen(fd, 'w', encoding='utf-8') as f:
            json.dump(config, f, ensure_ascii=False, indent=2)
        os.replace(tmp, CONFIG_PATH)
    except Exception as e:
        logger.error(f"save_config failed: {e}")
        try: os.unlink(tmp)
        except Exception: pass

def load_config():
    try:
        with open(CONFIG_PATH, 'r', encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return {}

def validate_template(ticket_path):
    if not os.path.exists(ticket_path):
        return False, "Template file not found"
    if os.path.getsize(ticket_path) == 0:
        return False, "Template file is empty"
    try:
        # FIX: Read only header + chunked search — never loads full file into RAM
        with open(ticket_path, 'rb') as f:
            header = f.read(1024)
        is_pdf = b'%PDF' in header; is_ps = b'%!PS' in header
        if not (is_pdf or is_ps or b'Adobe' in header):
            return False, "Not a valid Adobe Illustrator file"
        # Chunked search for placeholder strings
        required = [b'PRODUCT_NAME_1', b'PRODUCT_REF_1', b'PRODUCT_PRICE_INT', b'PRODUCT_IMAGE_1']
        found = set()
        chunk_size = 65536; overlap = 64
        prev = b''
        with open(ticket_path, 'rb') as f:
            while True:
                chunk = f.read(chunk_size)
                if not chunk: break
                search = prev + chunk
                for r in required:
                    if r in search: found.add(r)
                prev = chunk[-overlap:]
                if len(found) == len(required): break
        missing = [r.decode() for r in required if r not in found]
        if missing:
            if is_pdf: return True, "OK (compressed)"
            return False, f"Missing: {', '.join(missing)}"
        return True, "OK"
    except Exception as e:
        return False, str(e)

# ===========================================================
# UI — App
# ===========================================================
class App:
    THEME = {
        "BG":      "#0b101e",
        "CARD":    "#151b2b",
        "CARD2":   "#1c2336",
        "BORDER":  "#2a3249",
        "GOLD":    "#00c9a7",
        "GOLD_DK": "#00a388",
        "FG":      "#ffffff",
        "FG2":     "#a0aabf",
        "FG3":     "#6a738c",
        "GREEN":   "#00E5A0",
        "RED":     "#FF4557",
        "AMBER":   "#f5c800",
    }

    def __init__(self, root):
        self.root = root
        self.root.title("Zamzam Mall — Label Generator v6")
        self.root.geometry("740x900")
        self.root.configure(bg=self.THEME["BG"])
        self.root.minsize(640, 700)
        # FIX: allow vertical resize so window is not clipped on small/HiDPI screens
        self.root.resizable(True, True)

        self.pdf_files       = []
        self.selected_design = tk.StringVar(value="MALL PETIT")
        self.selected_paper  = tk.StringVar(value="Auto")
        self.config          = load_config()
        self.is_running      = False
        self.status_queue    = queue.Queue()
        self.worker_thread   = None
        self._cancel_event   = threading.Event()  # FIX: cancel support

        if self.config.get("csv_path") and not os.path.exists(os.path.dirname(self.config["csv_path"]) or "."):
            self.config["csv_path"] = ""
        if self.config.get("images_folder") and not os.path.exists(self.config["images_folder"]):
            self.config["images_folder"] = ""

        self._load_fonts()
        self.build_ui()
        self._select_design("MALL PETIT")
        self._validate_all_templates()
        self._start_queue_poller()
        # FIX: drag-drop registered only ONCE here
        self._setup_drag_drop()

    def _load_fonts(self):
        try:
            import tkinter.font as tkFont
            fams = tkFont.families()
            pref = next((f for f in ("Segoe UI","Helvetica Neue","Arial") if f in fams), "Arial")
            self.font_title  = tkFont.Font(family=pref, size=15, weight="bold")
            self.font_sub    = tkFont.Font(family=pref, size=7)
            self.font_btn    = tkFont.Font(family=pref, size=9, weight="bold")
            self.font_btn_lg = tkFont.Font(family=pref, size=12, weight="bold")
            self.font_mono   = tkFont.Font(family="Consolas", size=9)
            self.font_label  = tkFont.Font(family=pref, size=10)
        except Exception:
            self.font_title  = ("Segoe UI", 15, "bold")
            self.font_sub    = ("Segoe UI", 7)
            self.font_btn    = ("Segoe UI", 9, "bold")
            self.font_btn_lg = ("Segoe UI", 12, "bold")
            self.font_mono   = ("Consolas", 9)
            self.font_label  = ("Segoe UI", 10)

    def _make_layout_thumbnail(self, name, accent_rgb, cols, rows):
        size = 36; img = Image.new("RGB", (size, size), (28, 35, 54))
        draw = ImageDraw.Draw(img)
        m = 4
        cw = max(2, (size - m*2 - (cols-1)) // cols)
        ch = max(2, (size - m*2 - (rows-1)) // rows)
        for r in range(rows):
            for c in range(cols):
                x0 = m + c*(cw+1); y0 = m + r*(ch+1)
                draw.rectangle([x0, y0, x0+cw-1, y0+ch-1], fill=accent_rgb, outline=(11,16,30))
        return ImageTk.PhotoImage(img)

    def build_ui(self):
        T = self.THEME
        BG=T["BG"]; CARD=T["CARD"]; CARD2=T["CARD2"]; GOLD=T["GOLD"]
        GOLD_DK=T["GOLD_DK"]; FG=T["FG"]; FG2=T["FG2"]; FG3=T["FG3"]

        self.root.configure(bg=BG)

        # HEADER
        hdr = tk.Frame(self.root, bg=GOLD, height=84)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        tk.Label(hdr, text="Label Generator", font=self.font_title, bg=GOLD, fg="#FFFFFF").pack(side="left", padx=(18,0))
        tk.Label(hdr, text="v6.0", font=self.font_mono, bg=GOLD_DK, fg="#FFFFFF", padx=8, pady=3).pack(side="right", padx=12)
        sw = tk.Frame(hdr, bg=GOLD, cursor="hand2"); sw.pack(side="right", padx=(0,14))
        self.settings_btn = tk.Label(sw, text="⚙", font=("Segoe UI",20), bg=GOLD, fg="#FFFFFF", cursor="hand2")
        self.settings_btn.pack(padx=6, pady=8)
        tk.Label(sw, text="Settings", font=self.font_sub, bg=GOLD, fg="#e8fff9").pack()
        for w in (sw, self.settings_btn):
            w.bind("<Button-1>", lambda e: self._open_settings())
            w.bind("<Enter>",    lambda e: self.settings_btn.config(fg="#0b101e"))
            w.bind("<Leave>",    lambda e: self.settings_btn.config(fg="#FFFFFF"))
        cf = tk.Frame(hdr, bg=GOLD); cf.place(relx=0.5, rely=0.5, anchor="center")
        try:
            lp = os.path.join(SCRIPT_DIR, "logo.png")
            if os.path.exists(lp):
                img = Image.open(lp).resize((154,81), Image.LANCZOS)
                self._logo_img = ImageTk.PhotoImage(img)
                tk.Label(cf, image=self._logo_img, bg=GOLD).pack()
            else:
                raise FileNotFoundError
        except Exception:
            tk.Label(cf, text="ZAMZAM", font=self.font_title, bg=GOLD, fg="white").pack()

        # Scrollable main area
        outer = tk.Frame(self.root, bg=BG); outer.pack(fill="both", expand=True)
        canvas = tk.Canvas(outer, bg=BG, highlightthickness=0)
        vsb = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y"); canvas.pack(side="left", fill="both", expand=True)
        main = tk.Frame(canvas, bg=BG)
        canvas_win = canvas.create_window((0,0), window=main, anchor="nw")
        def _on_configure(e):
            canvas.configure(scrollregion=canvas.bbox("all"))
        def _on_canvas_resize(e):
            canvas.itemconfig(canvas_win, width=e.width)
        main.bind("<Configure>", _on_configure)
        canvas.bind("<Configure>", _on_canvas_resize)
        canvas.bind_all("<MouseWheel>", lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))

        pad = dict(padx=16, pady=3)

        # ——— SECTION 1: FILES ———
        sec1 = tk.Frame(main, bg=CARD); sec1.pack(fill="x", **pad)
        tk.Frame(sec1, bg=GOLD, height=2).pack(fill="x")
        inner1 = tk.Frame(sec1, bg=CARD, padx=14, pady=10); inner1.pack(fill="x")
        self._section_label(inner1, CARD, GOLD, FG3, "01", "INPUT FILES")
        lf = tk.Frame(inner1, bg=CARD2, bd=1, relief="flat", height=100)
        self._files_frame = lf; lf.pack(fill="x", pady=(6,4)); lf.pack_propagate(False)
        self.empty_lbl = tk.Label(lf, text="Drag & drop files here (PDF, CSV, Excel) — or click + ADD",
                                   bg=CARD2, fg=FG3, font=self.font_label, anchor="center", justify="center")
        self.empty_lbl.pack(fill="both", expand=True)
        # FIX: Listbox with scrollbar
        lf2 = tk.Frame(lf, bg=CARD2); lf2.pack_forget()
        self._lf2 = lf2
        sb = ttk.Scrollbar(lf2, orient="vertical"); sb.pack(side="right", fill="y")
        self.pdf_listbox = tk.Listbox(lf2, bg=CARD2, fg=FG2, selectbackground="#2a3249",
                                       activestyle="none", bd=0, highlightthickness=0,
                                       font=self.font_mono, height=5, yscrollcommand=sb.set)
        self.pdf_listbox.pack(side="left", fill="both", expand=True, padx=(8,0), pady=4)
        sb.config(command=self.pdf_listbox.yview)
        fb = tk.Frame(inner1, bg=CARD); fb.pack(fill="x", pady=(2,0))
        self.count_label = tk.Label(fb, text="0 files", font=self.font_label, bg=CARD, fg=FG3)
        self.count_label.pack(side="left", padx=(0,8))
        self.add_btn_frame, _ = self._icon_btn(fb, "+ ADD", CARD2, FG2, self.add_files, return_widgets=True)
        self._icon_btn(fb, "− REMOVE", CARD2, FG2, self.remove_selected, padx=4)
        self._icon_btn(fb, "CLEAR ALL", CARD2, FG2, self.clear_files, padx=4)

        # ——— SECTION 2: DESIGN ———
        sec2 = tk.Frame(main, bg=CARD); sec2.pack(fill="x", **pad)
        tk.Frame(sec2, bg=GOLD, height=2).pack(fill="x")
        inner2 = tk.Frame(sec2, bg=CARD, padx=14, pady=10); inner2.pack(fill="x")
        self._section_label(inner2, CARD, GOLD, FG3, "02", "DESIGN TEMPLATE")
        self._thumbnails = {}
        thumb_layouts = {
            "MALL PETIT": ((255,107,107), 3,2), "MALL MOYEN": ((78,205,196), 4,4),
            "HOME 3x3":   ((69,183,209), 3,3),  "MALL A5":    ((150,206,180), 2,1),
            "TAPIS MALL": ((255,234,167), 4,2),  "HOME TAPIS": ((221,160,221), 4,2),
        }
        for name, (rgb, c, r) in thumb_layouts.items():
            self._thumbnails[name] = self._make_layout_thumbnail(name, rgb, c, r)
        style = ttk.Style(); style.theme_use("clam")
        style.configure("Z.Treeview", background=CARD2, fieldbackground=CARD2,
                         foreground=FG2, rowheight=30, font=self.font_label)
        style.configure("Z.Treeview.Heading", background=CARD, foreground=GOLD,
                         font=self.font_btn, relief="flat")
        style.map("Z.Treeview", background=[("selected","#2a3249")], foreground=[("selected",GOLD)])
        tf = tk.Frame(inner2, bg=CARD2); tf.pack(fill="x", pady=(6,4))
        self.design_tree = ttk.Treeview(tf, style="Z.Treeview", columns=("info",),
                                         show="tree headings", height=len(DESIGNS), selectmode="browse")
        self.design_tree.heading("#0", text="Template", anchor="w")
        self.design_tree.heading("info", text="Layout", anchor="w")
        self.design_tree.column("#0", width=270, minwidth=190)
        self.design_tree.column("info", width=370, minwidth=150)
        for name, info in DESIGNS.items():
            ok = os.path.exists(info["ticket"]); tag = "ok" if ok else "missing"
            self.design_tree.insert("", "end", iid=name, text=f"  {DESIGN_LABELS.get(name,name)}",
                                     image=self._thumbnails.get(name), values=(info["info"],), tags=(tag,))
        self.design_tree.tag_configure("ok",      foreground=FG2)
        self.design_tree.tag_configure("missing", foreground="#ef4444")
        self.design_tree.pack(fill="x", padx=2, pady=2)
        self.design_tree.bind("<<TreeviewSelect>>", self._on_tree_select)
        self.ticket_info = tk.Label(inner2, text="", font=self.font_mono, bg=CARD, fg=FG3, anchor="w")
        self.ticket_info.pack(fill="x", pady=(4,0))

        # ——— SECTION 3: PAPER ———
        sec3 = tk.Frame(main, bg=CARD); sec3.pack(fill="x", **pad)
        tk.Frame(sec3, bg=GOLD, height=2).pack(fill="x")
        inner3 = tk.Frame(sec3, bg=CARD, padx=14, pady=10); inner3.pack(fill="x")
        self._section_label(inner3, CARD, GOLD, FG3, "03", "PAPER SIZE")
        pr = tk.Frame(inner3, bg=CARD); pr.pack(fill="x", pady=(6,0))
        self.paper_buttons = {}
        for opt in ["Auto","A5","A4","A3"]:
            rb = tk.Radiobutton(pr, text=opt, variable=self.selected_paper, value=opt,
                                bg=CARD2, fg=FG2, selectcolor=CARD2, activebackground=CARD,
                                activeforeground=GOLD, font=self.font_btn, indicatoron=0,
                                relief="flat", padx=16, pady=7, cursor="hand2", bd=0,
                                command=self._refresh_paper_buttons)
            rb.pack(side="left", padx=3)
            self.paper_buttons[opt] = rb
        self.selected_paper.trace_add("write", lambda *_: self._refresh_paper_buttons())

        # ——— SECTION 4: LOG  (FIX: scrollable text widget keeps full history) ———
        sec4 = tk.Frame(main, bg=CARD); sec4.pack(fill="x", **pad)
        tk.Frame(sec4, bg=GOLD, height=2).pack(fill="x")
        inner4 = tk.Frame(sec4, bg=CARD, padx=14, pady=10); inner4.pack(fill="x")
        lh = tk.Frame(inner4, bg=CARD); lh.pack(fill="x")
        self._section_label(lh, CARD, GOLD, FG3, "04", "STATUS LOG", side="inline")
        self._clear_log_btn = tk.Label(lh, text="clear", font=self.font_sub,
                                        bg=CARD, fg=FG3, cursor="hand2")
        self._clear_log_btn.pack(side="right")
        self._clear_log_btn.bind("<Button-1>", lambda e: self._clear_log())
        log_frame = tk.Frame(inner4, bg=CARD2); log_frame.pack(fill="x", pady=(6,0))
        log_sb = ttk.Scrollbar(log_frame, orient="vertical")
        log_sb.pack(side="right", fill="y")
        self.log_text = tk.Text(log_frame, bg=CARD2, fg=T["GREEN"], font=self.font_mono,
                                 height=7, wrap="word", bd=0, highlightthickness=0,
                                 state="disabled", yscrollcommand=log_sb.set)
        self.log_text.pack(fill="x", padx=0)
        log_sb.config(command=self.log_text.yview)
        self.log_text.tag_configure("green",  foreground=T["GREEN"])
        self.log_text.tag_configure("red",    foreground=T["RED"])
        self.log_text.tag_configure("amber",  foreground=T["AMBER"])
        self.log_text.tag_configure("white",  foreground=FG)
        self.log_text.tag_configure("gray",   foreground=FG3)
        # FIX: Real determinate progress bar
        pf = tk.Frame(inner4, bg=CARD); pf.pack(fill="x", pady=(8,0))
        ph = tk.Frame(pf, bg=CARD); ph.pack(fill="x")
        self.progress_var = tk.StringVar(value="")
        tk.Label(ph, textvariable=self.progress_var, font=self.font_mono, bg=CARD, fg=FG3, anchor="w").pack(side="left")
        self.progress_pct = tk.StringVar(value="")
        tk.Label(ph, textvariable=self.progress_pct, font=self.font_btn, bg=CARD, fg=GOLD, anchor="e").pack(side="right")
        style.configure("Z.Horizontal.TProgressbar", troughcolor=CARD2, background=GOLD, thickness=12, borderwidth=0)
        self.progress_bar = ttk.Progressbar(pf, style="Z.Horizontal.TProgressbar",
                                             orient="horizontal", mode="determinate", maximum=100)
        self.progress_bar.pack(fill="x", pady=(4,0))
        self.progress_bar["value"] = 0

        # ——— BUTTONS ———
        btn_row = tk.Frame(main, bg=BG); btn_row.pack(fill="x", padx=16, pady=(10,20))
        self.preview_wrap = tk.Frame(btn_row, bg=CARD2, cursor="hand2")
        self.preview_wrap.pack(side="left", fill="x", expand=True, padx=(0,6))
        self.preview_lbl = tk.Label(self.preview_wrap, text="PREVIEW", font=self.font_btn_lg, bg=CARD2, fg=FG, pady=16)
        self.preview_lbl.pack(fill="x")
        self.preview_wrap.bind("<Button-1>", lambda e: self.preview_files())
        self.preview_lbl.bind("<Button-1>", lambda e: self.preview_files())
        self.preview_wrap.bind("<Enter>", lambda e: [self.preview_wrap.config(bg="#313757"), self.preview_lbl.config(bg="#313757")])
        self.preview_wrap.bind("<Leave>", lambda e: [self.preview_wrap.config(bg=CARD2), self.preview_lbl.config(bg=CARD2)])

        self.run_btn = tk.Frame(btn_row, bg=GOLD, cursor="hand2")
        self.run_btn.pack(side="left", fill="x", expand=True, padx=(0,6))
        self.run_lbl = tk.Label(self.run_btn, text="▶  RUN AUTOMATION", font=self.font_btn_lg, bg=GOLD, fg=BG, pady=16)
        self.run_lbl.pack(fill="x")
        self.run_btn.bind("<Button-1>",  lambda e: self.run_all())
        self.run_lbl.bind("<Button-1>",  lambda e: self.run_all())
        self.run_btn.bind("<Enter>", lambda e: [self.run_btn.config(bg=GOLD_DK), self.run_lbl.config(bg=GOLD_DK)])
        self.run_btn.bind("<Leave>", lambda e: [self.run_btn.config(bg=GOLD), self.run_lbl.config(bg=GOLD)])

        # FIX: Cancel button (hidden until job starts)
        self.cancel_btn = tk.Frame(btn_row, bg=T["RED"], cursor="hand2")
        self.cancel_lbl = tk.Label(self.cancel_btn, text="✖  CANCEL", font=self.font_btn_lg, bg=T["RED"], fg=FG, pady=16)
        self.cancel_lbl.pack(fill="x")
        self.cancel_btn.bind("<Button-1>",  lambda e: self._cancel_job())
        self.cancel_lbl.bind("<Button-1>",  lambda e: self._cancel_job())

        self.print_btn = tk.Frame(btn_row, bg=CARD2, cursor="hand2")
        self.print_btn.pack(side="right", fill="x", expand=True)
        self.print_lbl = tk.Label(self.print_btn, text="PRINT FINAL", font=self.font_btn_lg, bg=CARD2, fg=FG, pady=16)
        self.print_lbl.pack(fill="x")
        self.print_btn.bind("<Button-1>",  lambda e: self.print_montage())
        self.print_lbl.bind("<Button-1>",  lambda e: self.print_montage())
        self.print_btn.bind("<Enter>", lambda e: [self.print_btn.config(bg="#313757"), self.print_lbl.config(bg="#313757")])
        self.print_btn.bind("<Leave>", lambda e: [self.print_btn.config(bg=CARD2), self.print_lbl.config(bg=CARD2)])

        # Keyboard shortcuts
        self.root.bind("<Control-o>", lambda e: self.add_files())
        self.root.bind("<F5>",        lambda e: self.preview_files())
        self.root.bind("<F9>",        lambda e: self.run_all())
        self.root.bind("<Control-p>", lambda e: self.print_montage())

        self._refresh_paper_buttons()

    def _section_label(self, parent, bg, gold, fg3, num, text, side="top"):
        row = tk.Frame(parent, bg=bg) if side == "top" else parent
        if side == "top": row.pack(fill="x", pady=(0,4))
        tk.Label(row, text=num, font=("Consolas",7), bg=gold, fg=bg, padx=5, pady=1).pack(side="left", padx=(0,6))
        tk.Label(row, text=text, font=("Segoe UI",8,"bold"), bg=bg, fg=gold).pack(side="left")

    def _icon_btn(self, parent, text, bg, fg, cmd, side="left", padx=0, return_widgets=False):
        f = tk.Frame(parent, bg=bg, cursor="hand2"); f.pack(side=side, padx=padx)
        lbl = tk.Label(f, text=text, font=("Segoe UI",9,"bold"), bg=bg, fg=fg, padx=14, pady=7)
        lbl.pack()
        f.bind("<Button-1>",   lambda e: cmd()); lbl.bind("<Button-1>", lambda e: cmd())
        f.bind("<Enter>",      lambda e, _f=f, _l=lbl: [_f.config(bg="#313757"), _l.config(bg="#313757")])
        f.bind("<Leave>",      lambda e, _f=f, _l=lbl, _bg=bg: [_f.config(bg=_bg), _l.config(bg=_bg)])
        if return_widgets: return f, lbl

    def _refresh_paper_buttons(self):
        if not hasattr(self, "paper_buttons"): return
        sel = self.selected_paper.get()
        for opt, btn in self.paper_buttons.items():
            if opt == sel: btn.config(bg=self.THEME["GOLD"], fg=self.THEME["BG"])
            else:          btn.config(bg=self.THEME["CARD2"], fg=self.THEME["FG2"])

    def _on_tree_select(self, event):
        sel = self.design_tree.selection()
        if sel: self.selected_design.set(sel[0]); self.on_design_change()

    def _select_design(self, name):
        self.selected_design.set(name)
        if hasattr(self, 'design_tree'):
            self.design_tree.selection_set(name); self.design_tree.focus(name)
        self.on_design_change()

    def log(self, msg, color="#22c55e"):
        """FIX: Appends to scrollable Text widget, never overwrites. Thread-safe via queue."""
        tag = "green"
        if color in ("#f00","#FF4557","#ef4444"): tag = "red"
        elif color in ("#f5c800","#AMBER"): tag = "amber"
        elif color == "#ffffff": tag = "white"
        elif color in ("#6a738c",): tag = "gray"
        self.log_text.config(state="normal")
        self.log_text.insert("end", msg + "\n", tag)
        self.log_text.see("end")
        self.log_text.config(state="disabled")

    def _clear_log(self):
        self.log_text.config(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.config(state="disabled")

    def on_design_change(self):
        design = self.selected_design.get(); info = DESIGNS[design]
        tname = os.path.basename(info["ticket"]); texists = os.path.exists(info["ticket"])
        self.ticket_info.config(text=f"  Template: {tname}  {'✓ OK' if texists else '✗ NOT FOUND'}",
                                 fg="#22c55e" if texists else "#ef4444")
        pm = {"MALL PETIT":"Auto","MALL MOYEN":"A3","HOME 3x3":"A3","MALL A5":"A3","TAPIS MALL":"A3","HOME TAPIS":"A3"}
        self.selected_paper.set(pm.get(design, "Auto"))
        self._refresh_paper_buttons()

    def _update_file_count(self):
        count = len(self.pdf_files)
        if count == 0:
            self.count_label.config(text="0 files", fg=self.THEME["FG3"])
        elif count == 1:
            self.count_label.config(text=f"1 file: {os.path.basename(self.pdf_files[0])}", fg=self.THEME["GOLD"])
        else:
            names = ", ".join(os.path.basename(f) for f in self.pdf_files[:3])
            extra = f" +{count-3} more" if count > 3 else ""
            self.count_label.config(text=f"{count} files: {names}{extra}", fg=self.THEME["GOLD"])
        if hasattr(self, "add_btn_frame"):
            col = self.THEME["GOLD"] if count > 0 else self.THEME["CARD2"]
            fg  = self.THEME["BG"]   if count > 0 else self.THEME["FG2"]
            self.add_btn_frame.config(bg=col)
            for ch in self.add_btn_frame.winfo_children(): ch.config(bg=col, fg=fg)
        # Show/hide empty label vs listbox
        if count == 0:
            self.empty_lbl.pack(fill="both", expand=True)
            self._lf2.pack_forget()
        else:
            self.empty_lbl.pack_forget()
            self._lf2.pack(fill="both", expand=True)

    def add_files(self):
        files = filedialog.askopenfilenames(filetypes=[
            ("All Supported","*.pdf *.csv *.xlsx *.xls"),
            ("PDF","*.pdf"),("CSV","*.csv"),("Excel","*.xlsx *.xls")])
        for f in files:
            if f not in self.pdf_files:
                self.pdf_files.append(f)
                self.pdf_listbox.insert(tk.END, os.path.basename(f))
        self._update_file_count()

    def remove_selected(self):
        for i in reversed(self.pdf_listbox.curselection()):
            self.pdf_files.pop(i); self.pdf_listbox.delete(i)
        self._update_file_count()

    def clear_files(self):
        self.pdf_files.clear(); self.pdf_listbox.delete(0, tk.END)
        self._update_file_count()

    def _setup_drag_drop(self):
        try:
            self.root.drop_target_register(DND_FILES)
            self.root.dnd_bind('<<Drop>>', self._handle_drop)
        except Exception as e:
            logger.warning(f"Drag-drop setup failed: {e}")

    def _handle_drop(self, event):
        try:
            files = self.root.splitlist(event.data)
            for f in files:
                if os.path.splitext(f)[1].lower() in ('.pdf','.csv','.xlsx','.xls'):
                    if f not in self.pdf_files:
                        self.pdf_files.append(f)
                        self.pdf_listbox.insert(tk.END, os.path.basename(f))
            self._update_file_count()
        except Exception as e:
            logger.warning(f"Drop failed: {e}")

    def get_design(self):
        return DESIGNS[self.selected_design.get()]

    def _validate_all_templates(self):
        for name, info in DESIGNS.items():
            ok, msg = validate_template(info["ticket"])
            if not ok: logger.warning(f"Template {name}: {msg}")

    def _start_queue_poller(self):
        def poll():
            try:
                while True:
                    msg = self.status_queue.get_nowait()
                    kind = msg[0]
                    if kind == 'log':
                        self.log(msg[1], msg[2] if len(msg) > 2 else "#22c55e")
                    elif kind == 'progress':
                        self.progress_var.set(msg[1])
                    elif kind == 'progress_bar':
                        # FIX: stay in determinate mode always
                        self.progress_bar.config(mode="determinate")
                        self.progress_bar["value"] = msg[1]
                        self.progress_pct.set(f"{int(msg[1])}%")
                    elif kind == 'error':
                        self.log(f"❌ {msg[1]}", "#FF4557")
                        logger.error(msg[1])
                    elif kind == 'done':
                        self._on_job_done(msg[1])
                        return
            except queue.Empty:
                pass
            self.root.after(100, poll)
        self.root.after(100, poll)

    def _on_job_done(self, result_msg):
        self.is_running = False
        self.progress_bar["value"] = 100
        self.progress_pct.set("100%")
        self.progress_var.set("Complete")
        # Restore RUN button, hide CANCEL
        self.run_lbl.config(text="▶  RUN AUTOMATION")
        self.run_btn.pack(side="left", fill="x", expand=True, padx=(0,6))
        self.cancel_btn.pack_forget()
        # Re-bind run/preview
        self.run_btn.bind("<Button-1>",  lambda e: self.run_all())
        self.run_lbl.bind("<Button-1>",  lambda e: self.run_all())
        self.preview_wrap.bind("<Button-1>", lambda e: self.preview_files())
        self.preview_lbl.bind("<Button-1>", lambda e: self.preview_files())
        self.preview_lbl.config(fg="#ffffff")
        self._start_queue_poller()  # restart poller for next job
        if result_msg:
            self.root.after(50, lambda m=result_msg: messagebox.showinfo("Result", m))

    def _cancel_job(self):
        if self.is_running:
            self._cancel_event.set()
            self.log("⚠ Cancel requested — stopping after current step...", "#f5c800")

    def run_all(self):
        if not self.pdf_files:
            messagebox.showerror("Error", "Please add at least one file (PDF / CSV / Excel)!")
            return
        if self.is_running: return
        design = self.get_design()
        if not os.path.exists(design["ticket"]):
            messagebox.showerror("Error", f"Ticket template not found:\n{design['ticket']}")
            return
        self.is_running = True
        self._cancel_event.clear()
        self.run_lbl.config(text="  RUNNING...")
        # Show cancel button, hide run button temporarily
        self.run_btn.pack_forget()
        self.cancel_btn.pack(side="left", fill="x", expand=True, padx=(0,6))
        # FIX: progress stays in determinate mode
        self.progress_bar.config(mode="determinate")
        self.progress_bar["value"] = 0
        self.progress_pct.set("0%")
        self.progress_var.set("Starting...")
        self.worker_thread = threading.Thread(
            target=self._worker,
            args=(list(self.pdf_files), design, len(self.pdf_files),
                  self.selected_design.get(), self.selected_paper.get()),
            daemon=True
        )
        self.worker_thread.start()

    def preview_files(self):
        if not self.pdf_files: messagebox.showerror("Error", "Please add at least one file!"); return
        if self.is_running: return
        self.is_running = True
        self.preview_lbl.config(text="LOADING...")
        self.root.config(cursor="watch")
        def worker():
            results = []
            for fpath in self.pdf_files:
                try:
                    name = os.path.splitext(os.path.basename(fpath))[0]
                    ft   = get_file_type(fpath)
                    if ft == 'pdf':    products = pdf_to_products(fpath)
                    elif ft == 'csv':  products = csv_to_products(fpath)
                    elif ft == 'excel':products = excel_to_products(fpath)
                    else: results.append(f"{name}: Unsupported"); continue
                    if not products: results.append(f"{name}: No products found"); continue
                    errs    = validate_products(products)
                    total_q = sum(p['qty'] for p in products)
                    status  = f"{name}: {len(products)} products, {total_q} cards"
                    if errs: status += f" | ⚠ {len(errs)} warnings"
                    results.append(status)
                except Exception as e:
                    results.append(f"{name}: Error — {e}")
            def finish():
                self.is_running = False
                self.preview_lbl.config(text="PREVIEW")
                self.root.config(cursor="")
                # FIX: show inline in log instead of blocking messagebox
                self.log("─── Preview ───", "#6a738c")
                for r in results: self.log(r, "#a0aabf")
            self.root.after(0, finish)
        threading.Thread(target=worker, daemon=True).start()

    def print_montage(self):
        if not self.pdf_files: messagebox.showerror("Error", "No files loaded!"); return
        design = self.get_design(); key = design.get("key","mall")
        pdf_name = f"montage_{key}_final.pdf"
        found = False
        for fpath in self.pdf_files:
            name = os.path.splitext(os.path.basename(fpath))[0]
            wd   = os.path.join(os.path.dirname(fpath), name)
            for candidate in [os.path.join(wd,"ai file",pdf_name), os.path.join(wd,pdf_name)]:
                if os.path.exists(candidate):
                    try: os.startfile(candidate, "print"); time.sleep(1); found = True
                    except Exception as e: self.log(f"Print error: {e}", "#f00"); logger.error(f"Print: {e}")
                    break
        if not found: messagebox.showerror("Error", "No montage PDF found! Run automation first.")
        else: self.log("🖨 Printing...", "#00E5A0")

    def _open_settings(self):
        win = tk.Toplevel(self.root)
        win.title("Settings"); win.geometry("560x400")
        win.configure(bg=self.THEME["BG"]); win.resizable(False, False)
        win.transient(self.root); win.grab_set()
        T = self.THEME; BG=T["BG"]; CARD=T["CARD"]; CARD2=T["CARD2"]; GOLD=T["GOLD"]; FG=T["FG"]; FG2=T["FG2"]
        m = tk.Frame(win, bg=BG, padx=20, pady=20); m.pack(fill="both", expand=True)
        tk.Label(m, text="Settings", font=self.font_title, bg=BG, fg=GOLD).pack(anchor="w", pady=(0,16))

        def field(label_text, key):
            tk.Label(m, text=label_text, font=self.font_label, bg=BG, fg=FG2).pack(anchor="w")
            row = tk.Frame(m, bg=BG); row.pack(fill="x", pady=(4,10))
            ent = tk.Entry(row, bg=CARD2, fg=FG, font=self.font_mono, bd=0, relief="flat")
            ent.insert(0, self.config.get(key, "")); ent.pack(side="left", fill="x", expand=True, padx=(0,6))
            def browse(e=ent, k=key):
                if k == "csv_path":
                    p = filedialog.askopenfilename(filetypes=[("CSV","*.csv"),("All","*.*")])
                else:
                    p = filedialog.askdirectory()
                if p: e.delete(0,tk.END); e.insert(0,p)
            tk.Button(row, text="Browse", bg=CARD2, fg=FG2, font=self.font_sub,
                       bd=0, padx=10, pady=4, cursor="hand2", command=browse).pack(side="right")
            return ent

        # FIX: Separate fields for images_folder and csv_path
        e_img = field("Default Images / Work Folder:", "images_folder")
        e_csv = field("Default CSV Path:", "csv_path")
        e_tmpl = field("Template Source Folder:", "template_folder")

        status_lbl = tk.Label(m, text="", font=self.font_label, bg=BG, fg="#22c55e")
        status_lbl.pack(anchor="w")
        br = tk.Frame(m, bg=BG); br.pack(fill="x", pady=(12,0))
        def save():
            self.config["images_folder"]  = e_img.get().strip()
            self.config["csv_path"]       = e_csv.get().strip()
            self.config["template_folder"]= e_tmpl.get().strip()
            save_config(self.config)
            status_lbl.config(text="✓ Settings saved")
            self.root.after(700, win.destroy)
        tk.Button(br, text="Save", bg=GOLD, fg=BG, font=self.font_btn, bd=0, padx=24, pady=8,
                   cursor="hand2", command=save).pack(side="left", padx=(0,8))
        tk.Button(br, text="Cancel", bg=CARD2, fg=FG2, font=self.font_label, bd=0, padx=24, pady=8,
                   cursor="hand2", command=win.destroy).pack(side="left")

    # ===========================================================
    # Worker thread
    # ===========================================================
    def _worker(self, files, design, total, design_name, paper_size):
        success = 0; failed = []
        try:
            for i, fpath in enumerate(files, 1):
                if self._cancel_event.is_set():
                    self.status_queue.put(('log', "⚠ Job cancelled by user.", "#f5c800"))
                    break
                self.status_queue.put(('log', f"📄 [{i}/{total}] {os.path.basename(fpath)}", "#f5c800"))
                ok = self._process_one_file(fpath, design, i, total, design_name, paper_size)
                if ok: success += 1
                else:  failed.append(os.path.basename(fpath))
            close_all_illustrator_docs()
        except Exception as e:
            logger.error(f"Worker crashed: {e}", exc_info=True)
            failed.append(f"CRASH: {e}")
        if failed:
            self.status_queue.put(('done', f"Done: {success}/{total}\nFailed:\n" + "\n".join(failed)))
        else:
            self.status_queue.put(('done', f"✅ All completed! {success} file(s) processed."))

    def _process_one_file(self, file_path, design, index, total, design_name, paper_size):
        name        = os.path.splitext(os.path.basename(file_path))[0]
        work_folder = os.path.join(os.path.dirname(file_path), name)
        csv_path    = os.path.join(work_folder, name + ".csv")
        os.makedirs(work_folder, exist_ok=True)
        prefix = f"[{index}/{total}] {name}"
        self.status_queue.put(('progress', f"  {prefix}"))
        self.status_queue.put(('progress_bar', 0))

        # 1. Parse
        ft = get_file_type(file_path)
        if ft == 'pdf':
            self.status_queue.put(('log', f"① {prefix} — Parsing PDF...", "#22c55e"))
            products = pdf_to_products(file_path)
        elif ft == 'csv':
            self.status_queue.put(('log', f"① {prefix} — Reading CSV...", "#22c55e"))
            products = csv_to_products(file_path)
        elif ft == 'excel':
            self.status_queue.put(('log', f"① {prefix} — Reading Excel...", "#22c55e"))
            products = excel_to_products(file_path)
        else:
            self.status_queue.put(('error', f"{prefix} — Unsupported file type"))
            return False
        if not products:
            self.status_queue.put(('log', f"❌ {prefix} — No products found!", "#FF4557"))
            return False
        errors   = validate_products(products)
        critical = [e for e in errors if "REF empty" in e or "duplicate" in e or "Duplicate" in e]
        if critical:
            self.status_queue.put(('log', f"⚠ {prefix} — {len(critical)} issues: {critical[0]}", "#f5c800"))
        products_to_csv(products, csv_path)
        self.status_queue.put(('log', f"① {prefix} — {len(products)} products ✓", "#22c55e"))
        self.status_queue.put(('progress_bar', 10))

        # FIX: expected = unique products (not total_qty) — updater writes one .ai per ref
        expected_ai = len(products)
        total_qty   = sum(p['qty'] for p in products)

        # Layout params
        unique_count = len(products)
        cols = rows = None; cap_cols = cap_rows = None
        template_name = "template_mall.ai"; page_w = 420; page_h = 297; dup = False

        if design_name == "MALL PETIT":
            tp = paper_size
            if paper_size == "Auto":
                tp = "A5" if unique_count <= 6 else ("A4" if unique_count <= 15 else "A3")
            if tp == "A5":   cols,rows,template_name,page_w,page_h = 2,3,"montage_A5.ai",210,148
            elif tp == "A4": cols,rows,template_name,page_w,page_h = 3,5,"montage_A4.ai",297,210
            else:            cols,rows,template_name,page_w,page_h = 5,7,"template_mall.ai",420,297
        elif design_name == "MALL MOYEN":
            tp = paper_size if paper_size != "Auto" else "A3"
            cap_cols,cap_rows = 4,4
            template_name,page_w,page_h = (("montage_A5.ai",210,148) if tp=="A5" else
                                            ("montage_A4.ai",297,210) if tp=="A4" else ("template_mall.ai",420,297))
        elif design_name == "HOME 3x3":
            tp = paper_size if paper_size != "Auto" else "A3"
            cap_cols,cap_rows = 3,3
            template_name,page_w,page_h = (("montage_A5.ai",210,148) if tp=="A5" else
                                            ("montage_A4.ai",297,210) if tp=="A4" else ("template_mall.ai",420,297))
        elif design_name == "MALL A5":
            dup = True; tp = paper_size if paper_size != "Auto" else "A3"
            if tp=="A5":   cols,rows,template_name,page_w,page_h = 1,1,"montage_A5.ai",210,148
            elif tp=="A4": cols,rows,template_name,page_w,page_h = 1,2,"montage_A4.ai",297,210
            else:          cols,rows,template_name,page_w,page_h = 2,1,"template_mall.ai",420,297
        elif design_name in ("TAPIS MALL","HOME TAPIS"):
            tp = paper_size if paper_size != "Auto" else "A3"
            cap_cols,cap_rows = 4,2
            template_name,page_w,page_h = (("montage_A5.ai",210,148) if tp=="A5" else
                                            ("montage_A4.ai",297,210) if tp=="A4" else ("template_mall.ai",420,297))

        cfg = {
            "csv_path":          os.path.normpath(csv_path),
            "images_folder":     os.path.normpath(work_folder),
            "ticket_path":       os.path.normpath(design["ticket"]),
            "design":            design_name,
            "paper_size":        paper_size,
            "total_qty":         total_qty,
            "cols":              cols,
            "rows":              rows,
            "template_name":     template_name,
            "page_w_mm":         page_w,
            "page_h_mm":         page_h,
            "duplicate_on_page": dup,
            "cap_cols":          cap_cols,
            "cap_rows":          cap_rows,
            "design_key":        design.get("key","mall")
        }
        save_config(cfg)
        self.status_queue.put(('progress_bar', 15))

        # 2. Barcodes
        self.status_queue.put(('log', f"② {prefix} — Generating barcodes...", "#22c55e"))
        bc_count, failed_bc = generate_barcodes(csv_path, work_folder)
        self.status_queue.put(('log', f"② {prefix} — {bc_count} barcodes ✓", "#22c55e"))
        if failed_bc:
            self.status_queue.put(('log', f"⚠ Barcode failures: {', '.join(failed_bc[:5])}", "#f5c800"))
        self.status_queue.put(('progress_bar', 25))

        # 3. Updater JSX
        self.status_queue.put(('log', f"③ {prefix} — Updater running...", "#22c55e"))
        if not run_updater_jsx(design["updater"], design["ticket"],
                                lambda m: self.status_queue.put(('log', m, "#FF4557"))):
            self.status_queue.put(('error', f"{prefix} — Illustrator updater failed!"))
            return False

        # Wait for .ai files (FIX: expected = unique product count)
        waited = 0; last_count = 0; stall = 0; max_wait = 900
        interval = 1  # adaptive: starts fast, backs off
        while waited < max_wait:
            if self._cancel_event.is_set(): return False
            try:
                ai_files = [f for f in os.listdir(work_folder)
                             if f.endswith('.ai') and not f.lower().startswith('montage')
                             and f.lower() != os.path.basename(design["ticket"]).lower()]
                cnt = len(ai_files)
            except Exception as e:
                logger.warning(f"listdir error: {e}"); cnt = last_count
            prog = 25 + min(40, int(cnt / max(expected_ai,1) * 40))
            self.status_queue.put(('progress_bar', prog))
            self.status_queue.put(('log', f"③ {prefix} — {cnt}/{expected_ai} cards...", "#22c55e"))
            if cnt >= expected_ai: break
            # Only count stall once files have started appearing
            if cnt > 0:
                if cnt == last_count:
                    stall += interval
                    if stall >= 120:
                        self.status_queue.put(('log', f"③ {prefix} — stall timeout, continuing with {cnt} cards", "#f5c800"))
                        break
                else:
                    stall = 0
            last_count = cnt
            time.sleep(interval)
            waited += interval
            # Back off after 10 checks
            if waited >= 10 and interval < 3: interval = 3

        # Close open docs before montage
        close_all_illustrator_docs()
        time.sleep(1)

        ticket_basename_lc = os.path.basename(design["ticket"]).lower()
        ai_before = [f for f in os.listdir(work_folder)
                      if f.lower().endswith('.ai')
                      and not f.lower().startswith('montage')
                      and f.lower() != ticket_basename_lc]
        if not ai_before:
            self.status_queue.put(('log', f"❌ {prefix} — No AI files after updater!", "#FF4557"))
            return False
        self.status_queue.put(('log', f"③ {prefix} — {len(ai_before)} AI files ✓", "#22c55e"))
        self.status_queue.put(('progress_bar', 65))

        # 4. Montage JSX
        self.status_queue.put(('log', f"④ {prefix} — Montage running...", "#22c55e"))
        design_key   = design.get("key","mall")
        montage_ai   = os.path.join(work_folder, f"montage_{design_key}_final.ai")
        montage_pdf  = os.path.join(work_folder, f"montage_{design_key}_final.pdf")
        for mf in (montage_ai, montage_pdf):
            if os.path.exists(mf):
                try: os.remove(mf)
                except Exception: pass

        if not run_montage_jsx(design["montage"],
                                lambda m: self.status_queue.put(('log', m, "#FF4557")),
                                template_path=os.path.join(SCRIPT_DIR, template_name)):
            self.status_queue.put(('error', f"{prefix} — Montage JSX failed!"))
            return False

        # Wait for PDF (check BOTH .ai and .pdf)
        waited = 0; last_sz = -1; stable = 0
        while waited < 300:
            if self._cancel_event.is_set(): return False
            if os.path.exists(montage_pdf):
                sz = os.path.getsize(montage_pdf)
                if sz > 0 and sz == last_sz:
                    stable += 1
                    if stable >= 3: break   # 3 consecutive identical reads = done
                else:
                    stable = 0             # size changed — reset stability counter
                last_sz = sz
            prog = 65 + min(30, int(waited / 300 * 30))
            self.status_queue.put(('progress_bar', prog))
            self.status_queue.put(('log', f"④ {prefix} — Montage...", "#22c55e"))
            time.sleep(3); waited += 3

        # 5. Organise files
        self.status_queue.put(('log', f"⑤ {prefix} — Organising...", "#22c55e"))
        cb_dir  = os.path.join(work_folder, "codebare")
        ai_dir  = os.path.join(work_folder, "ai file")
        os.makedirs(cb_dir, exist_ok=True); os.makedirs(ai_dir, exist_ok=True)
        ticket_basename = os.path.basename(design["ticket"]).lower()
        for fname in os.listdir(work_folder):
            fp = os.path.join(work_folder, fname)
            if not os.path.isfile(fp): continue
            try:
                # Only move barcode PNGs (barcode_XXXX.png), not other images
                if fname.lower().endswith('.png') and fname.lower().startswith('barcode_'):
                    shutil.move(fp, os.path.join(cb_dir, fname))
                elif fname.lower().endswith('.ai') or fname.lower().endswith('.pdf'):
                    # Don't move the original ticket template
                    if fname.lower() == ticket_basename: continue
                    dest = os.path.join(ai_dir, fname)
                    if os.path.exists(dest): os.remove(dest)
                    shutil.move(fp, dest)
            except Exception as e:
                self.status_queue.put(('log', f"⚠ Move failed {fname}: {e}", "#f5c800"))
                logger.warning(f"Move failed {fname}: {e}")

        self.status_queue.put(('log', f"✅ {prefix} — Done!", "#00E5A0"))
        self.status_queue.put(('progress', f"✅ {prefix} — Done!"))
        self.status_queue.put(('progress_bar', 100))
        return True


def main():
    root = TkinterDnD.Tk()
    App(root)
    root.mainloop()

if __name__ == '__main__':
    main()
