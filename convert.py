import os
import sys
import shutil
import comtypes.client
import pythoncom
import tkinter as tk
from tkinter import filedialog, messagebox, ttk, scrolledtext
from pathlib import Path
import threading
import queue
import time
import fitz # PyMuPDF
import io
from PIL import Image

# IronPDF Removed (User Request)
# We will use Ghostscript (gswin64c) which is available on system.
import subprocess


# Attempt to import tkinterdnd2
import re
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except ImportError:
    messagebox.showerror("Error", "tkinterdnd2 module not found. Please run 'pip install tkinterdnd2'")
    sys.exit(1)

# --- Configuration & Theme ---
THEME = {
    "bg": "#2E3440",        # Dark Grey
    "fg": "#ECEFF4",        # White-ish
    "accent": "#5E81AC",    # Blue
    "success": "#A3BE8C",   # Green
    "warning": "#BF616A",   # Red
    "panel": "#3B4252",     # Lighter Grey
    "highlight": "#4C566A", # Highlight Grey
    "font_main": ("Segoe UI", 10),
    "font_header": ("Segoe UI", 12, "bold"),
    "font_code": ("Consolas", 9),
}

# --- Conversion Logic (Worker) ---

def _get_app(app_type):
    """Initialize Office application based on type."""
    try:
        if app_type == 'word':
            app = comtypes.client.CreateObject('Word.Application')
            app.Visible = False
            return app
        elif app_type == 'ppt':
            app = comtypes.client.CreateObject('PowerPoint.Application')
            try: app.Visible = 0 
            except: pass
            return app
        elif app_type == 'excel':
            app = comtypes.client.CreateObject('Excel.Application')
            app.Visible = False
            app.DisplayAlerts = False
            return app
    except Exception:
        return None

def _convert_word(app, src, dest):
    doc = None
    try:
        wdExportFormatPDF = 17
        doc = app.Documents.Open(str(src))
        
        # CONSTANTS
        wdReplaceAll = 2
        wdColorWhite = 16777215
        wdColorBlack = 0
        wdNoHighlight = 0
        wdPink = 5

        # 1. Clear all existing highlights
        doc.Content.HighlightColorIndex = wdNoHighlight

        # 2. Identify White Text and mark it (using Pink Highlight temp)
        rng = doc.Content
        find_obj = rng.Find
        find_obj.ClearFormatting()
        find_obj.Replacement.ClearFormatting()
        
        find_obj.Font.Color = wdColorWhite
        find_obj.Replacement.HighlightColorIndex = wdPink
        find_obj.Replacement.Text = "^&"
        
        # Execute Replace All (Replac=2, Format=True)
        # Using simple positional or named args if supported. 
        # Find.Execute(FindText, MatchCase, MatchWholeWord, MatchWildcards, MatchSoundsLike, MatchAllWordForms, Forward, Wrap, Format, ReplaceWith, Replace)
        # We leave most as default/False, but set Format=True, Replace=wdReplaceAll
        find_obj.Execute(Replace=wdReplaceAll, Format=True)

        # 3. Turn ALL text black
        doc.Content.Font.Color = wdColorBlack

        # 4. Restore White Text (Find Pink Highlight -> Set White & No Highlight)
        find_obj.ClearFormatting()
        find_obj.Replacement.ClearFormatting()
        
        find_obj.HighlightColorIndex = wdPink
        find_obj.Replacement.Font.Color = wdColorWhite
        find_obj.Replacement.HighlightColorIndex = wdNoHighlight
        find_obj.Replacement.Text = "^&"
        
        find_obj.Execute(Replace=wdReplaceAll, Format=True)

        doc.ExportAsFixedFormat(
            OutputFileName=str(dest),
            ExportFormat=wdExportFormatPDF,
            OpenAfterExport=False,
            OptimizeFor=0,
            CreateBookmarks=1,
            DocStructureTags=True
        )
        return True, ""
    except Exception as e:
        return False, str(e)
    finally:
        if doc:
            try: doc.Close(SaveChanges=False)
            except: pass

def _convert_ppt(app, src, dest):
    presentation = None
    try:
        ppSaveAsPDF = 32
        presentation = app.Presentations.Open(str(src), 1, 0, 0)
        presentation.SaveAs(str(dest), ppSaveAsPDF)
        return True, ""
    except Exception as e:
        return False, str(e)
    finally:
        if presentation:
            try: presentation.Close()
            except: pass

def _process_pdf_colors(doc):
    """
    1. Remove Highlight/StrikeOut Annotations.
    2. Convert non-white text to Black.
    """
    try:
        # 1. Annotations
        for page in doc:
            to_delete = []
            for annot in page.annots():
                # Remove Highlights, Underlines, StrikeOuts, Squares, Circles (often used for highlighting)
                if annot.type in [8, 9, 10, 11, 4, 5, 6]: 
                    to_delete.append(annot)
            for a in to_delete:
                page.delete_annot(a)
                
        # 2. Text Color (Stream Editing)
        # We assume RGB (rg, RG) or CMYK (k, K) or Gray (g, G)
        # Strategy: Find all color ops. If not White, set to Black.
        # White RGB: 1 1 1, CMYK: 0 0 0 0, Gray: 1
        
        def color_replacer_rgb(match):
            # args: r, g, b
            try:
                r = float(match.group(1))
                g = float(match.group(2))
                b = float(match.group(3))
                # Check directly if it's close to white
                if r > 0.95 and g > 0.95 and b > 0.95:
                    return match.group(0) # Keep White
                else:
                    return b"0 0 0 rg" # Force Black (non-stroking)
            except:
                return match.group(0)
                
        def color_replacer_RG(match):
            try:
                r = float(match.group(1))
                g = float(match.group(2))
                b = float(match.group(3))
                if r > 0.95 and g > 0.95 and b > 0.95:
                   return match.group(0)
                else:
                   return b"0 0 0 RG" 
            except:
                return match.group(0)

        for page in doc:
             # Sanitize content streams first
             page.clean_contents()
             xref = page.get_contents()[0]
             stream = doc.extract_stream(xref)
             
             # Regex for "num num num rg" (Non-stroking RGB) -> Text Color usually
             # Pattern: value space value space value space rg
             pat_rg = re.compile(br"(\d+\.?\d*)\s+(\d+\.?\d*)\s+(\d+\.?\d*)\s+rg")
             stream = pat_rg.sub(color_replacer_rgb, stream)
             
             # Pattern for RG (Stroking)
             pat_RG = re.compile(br"(\d+\.?\d*)\s+(\d+\.?\d*)\s+(\d+\.?\d*)\s+RG")
             stream = pat_RG.sub(color_replacer_RG, stream)
             
             # Update
             doc.update_stream(xref, stream)
             
    except Exception as e:
        print(f"Color Process Error: {e}")
        pass

def _image_has_mask(doc, xref):
    try:
        keys = doc.xref_get_keys(xref)
        return "SMask" in keys or "Mask" in keys
    except:
        return False

def _is_photo_or_complex(pil_img):
    """
    Heuristic to check if image is likely a photo or complex graphic 
    that should NOT be thresholded.
    """
    try:
        # 1. Resize for speed
        thumb = pil_img.resize((64, 64), resample=Image.BILINEAR)
        
        # 2. Check Saturation (if RGB)
        if thumb.mode == 'RGB':
            hsv = thumb.convert('HSV')
            s_band = hsv.getchannel(1)
            # Count pixels with significant saturation (> 30/255)
            # A black/white doc with a small red stamp has FEW high-sat pixels.
            # A photo has MANY.
            hist = s_band.histogram()
            # Sum pixels where saturation > 40
            high_sat_pixels = sum(hist[40:])
            total_pixels = 64 * 64
            
            # If > 15% of image is saturated, it's likely a photo/chart
            if high_sat_pixels > (0.15 * total_pixels):
                return True
                
        # 3. Check Histogram Spread (for Grayscale photos)
        # Docs usually have peaks at Black and White. Photos are spread.
        # This is harder to heuristic perfectly, but low saturation check is the main guard.
        
        return False
    except:
        return True # Safe fallback

def _enhance_scan_image(pil_img):
    """
    Apply 'Smart Thresholding'.
    - Clean Noise: Push light grays (>220) to White (255)
    - Sharpen Text: Push dark grays (<60) to Black (0)
    - Preserve Colors: Works per-channel. 
      Red Stamp (255, 0, 0) -> R>220(White? No, R=255 stays 255), G<60(Black), B<60(Black).
      Result: 255, 0, 0 (Red). 
      It preserves pure colors while treating mix-colors (gray) as targets.
    """
    if _is_photo_or_complex(pil_img):
        return pil_img

    # Per-Channel LUT
    # 0..60 -> 0
    # 220..255 -> 255
    # Linear in between
    def clean_lut(x):
        if x < 60: return 0
        if x > 210: return 255
        return x # Leave mid-tones (potential colors) alone or maybe Apply Gamma?
        
    # We can be more aggressive with Black point if we want sharper text
    # But let's stick to cleaning background primarily.
    
    if pil_img.mode == 'L':
        return pil_img.point(clean_lut)
    elif pil_img.mode == 'RGB':
        # Apply to each channel
        return pil_img.point(clean_lut)
        
    return pil_img


def _compress_image_stream(doc, xref, target_dpi=150, quality=50, enhance=False):
    try:
        # 1. Check Mask Status
        has_mask = _image_has_mask(doc, xref)
        
        # 2. Extract
        img_info = doc.extract_image(xref)
        if not img_info:
            return False
            
        width = img_info["width"]
        height = img_info["height"]
        ext = img_info["ext"]
        img_bytes = img_info["image"]
        colorspace = img_info["colorspace"]
        
        # 3. Determine if we can Process
        # We only handle standard RGB/Gray images.
        if colorspace not in [1, 3]: # 1=Gray, 3=RGB
            return False
            
        # 4. Load into PIL
        try:
            pil_img = Image.open(io.BytesIO(img_bytes))
        except:
            return False
            
        # 5. Handle Transparency / Mode
        if pil_img.mode in ("P", "LA"):
             pil_img = pil_img.convert("RGBA")
             
        if pil_img.mode == "RGBA":
            pil_img = pil_img.convert("RGB")
        elif pil_img.mode != "RGB" and pil_img.mode != "L":
            pil_img = pil_img.convert("RGB")

        # --- ENHANCEMENT STEP ---
        # Only if enabled AND (it's a scan)
        processed_img = pil_img
        if enhance:
            processed_img = _enhance_scan_image(pil_img)

        # 6. Resize Logic (DPI Calculation)
        # Max dimension ~ inches * dpi
        # Assume A4 roughly 12 inches max dim for safety
        max_dim = int(12 * target_dpi) 
        
        should_resize = False
        if (processed_img.width > max_dim or processed_img.height > max_dim):
            should_resize = True
            
        # CRITICAL: Do NOT resize if Mask is present (avoids alignment bugs)
        if has_mask:
            should_resize = False 
            
        if should_resize:
             processed_img.thumbnail((max_dim, max_dim), Image.LANCZOS)
             
        # 7. Compress
        out_buf = io.BytesIO()
        processed_img.save(out_buf, format="JPEG", quality=quality, optimize=True)
        new_bytes = out_buf.getvalue()
        
        # 8. Update Stream if Smaller OR if Enhanced
        if len(new_bytes) < len(img_bytes) or enhance:
            try:
                # Update Stream
                doc.update_stream(xref, new_bytes, compress=False)
                
                # Update Dictionary
                doc.xref_set_key(xref, "Filter", "/DCTDecode")
                
                # CRITICAL Fix for "Lost Images": Clear DecodeParms which might belong to FlateDecode
                doc.xref_set_key(xref, "DecodeParms", "null")
                
                if processed_img.mode == "L":
                    doc.xref_set_key(xref, "ColorSpace", "/DeviceGray")
                else:
                    doc.xref_set_key(xref, "ColorSpace", "/DeviceRGB")
                    
                doc.xref_set_key(xref, "BitsPerComponent", "8")
                
                # IMPORTANT: If we Resized, we must update Width/Height
                if should_resize:
                     doc.xref_set_key(xref, "Width", str(processed_img.width))
                     doc.xref_set_key(xref, "Height", str(processed_img.height))
                     
                return True
            except:
                pass
                
        return False
    except Exception as e:
        # print(f"Compress Error: {e}")
        return False



def _compress_ghostscript(input_path, output_path, settings):
    """
    Compress using Ghostscript.
    settings: {
        'mode': 'screen'/'ebook'/'printer'/'prepress'/'custom',
        'dpi': int (only for custom),
        'grayscale': bool
    }
    """
    try:
        # Detect GS
        gs_exe = "gswin64c"
        
        args = [
            gs_exe,
            "-sDEVICE=pdfwrite",
            "-dCompatibilityLevel=1.4",
            "-dNOPAUSE",
            "-dQUIET",
            "-dBATCH",
            f"-sOutputFile={output_path}"
        ]
        
        # Color Conversion
        if settings.get('grayscale', False):
            args.extend([
                "-sColorConversionStrategy=Gray",
                "-dProcessColorModel=/DeviceGray"
            ])
            
        # Compression Mode / DPI
        mode = settings.get('mode', 'ebook')
        
        if mode == 'custom':
            dpi = settings.get('dpi', 150)
            args.append("-dPDFSETTINGS=/default") # Base
            # Add downsampling args
            args.extend([
                "-dDownsampleColorImages=true",
                "-dColorImageDownsampleType=/Bicubic",
                f"-dColorImageResolution={dpi}",
                "-dGrayImageDownsampleType=/Bicubic",
                "-dGrayImageDownsampleType=/Bicubic", # correction: redundant but harmless
                f"-dGrayImageResolution={dpi}",
                "-dMonoImageDownsampleType=/Bicubic",
                f"-dMonoImageResolution={dpi}"
            ])
        else:
             # Presets
             # /screen (72 dpi)
             # /ebook (150 dpi) - Default
             # /printer (300 dpi)
             # /prepress (300 dpi, color preserve)
             args.append(f"-dPDFSETTINGS=/{mode}")
             
        args.append(str(input_path))
        
        # Run
        # CREATE_NO_WINDOW = 0x08000000
        subprocess.run(args, check=True, creationflags=0x08000000)
        
        return True
    except Exception as e:
        print(f"GS Error: {e}")
        return False

def get_ordinal_suffix(n):
    if 11 <= (n % 100) <= 13:
        suffix = 'th'
    else:
        suffix = {1: 'st', 2: 'nd', 3: 'rd'}.get(n % 10, 'th')
    return f"_{n}{suffix}"

def get_unique_dest(dest_path):
    """
    If dest_path exists, append _2nd, _3rd, etc.
    """
    if not dest_path.exists():
        return dest_path
        
    # Start checking from 2
    counter = 2
    while True:
        suffix = get_ordinal_suffix(counter) # _2nd, _3rd...
        new_name = dest_path.stem + suffix + dest_path.suffix
        new_path = dest_path.parent / new_name
        if not new_path.exists():
            return new_path
        counter += 1

def _apply_compression(file_path, tier, linear=False, settings=None):
    """
    Apply compression.
    Tier 0: No Compression (Just Linearize if requested).
    Tier 1: Flatten/Compress with target_quality.
    """
    try:
        # Get original size
        orig_size = os.path.getsize(file_path)
        
        # Use a temporary file
        temp_path = str(file_path) + ".tmp.pdf"
        
        doc = fitz.open(file_path)
        
        # 0. ALWAYS Process Colors (User Request)
        _process_pdf_colors(doc)
        
        save_garbage = 3
        save_clean = False
        
        if tier == 1:
            # Tier 1 (>= 3MB): Use Ghostscript
            # If settings not provided, use default
            if not settings:
                settings = {'mode': 'ebook', 'grayscale': False, 'enhance': False, 'dpi': 150}
            
            # --- 1. PyMuPDF Image Compression / Enhancement ---
            # If customized DPI is set, calculate fitz dpi.
            # GS 'screen'=72, 'ebook'=150, 'printer'=300, 'prepress'=300
            target_dpi = 150
            mode = settings.get('mode', 'ebook')
            if mode == 'custom':
               target_dpi = settings.get('dpi', 150)
            elif mode == 'screen':
               target_dpi = 72
            elif mode == 'printer' or mode == 'prepress':
               target_dpi = 300
               
            should_enhance = settings.get('enhance', False)
            
            # Process all images
            for page in doc:
                for img in page.get_images():
                    xref = img[0]
                    # Attempt compress/enhance. 
                    _compress_image_stream(doc, xref, target_dpi=target_dpi, quality=50, enhance=should_enhance)

        else:
            # Tier 0: No compression
            save_garbage = 1

        # 2. Save Intermediate (for Colors or as Final if Tier 0)
        # We always save here to commit Color changes.
        save_args = {
            "garbage": save_garbage,
            "deflate": True,
            "clean": save_clean,
        }
            
        try:
            doc.save(temp_path, **save_args)
        except Exception as e:
            if "Linearisation" in str(e) or "code=4" in str(e):
                doc.save(temp_path, garbage=save_garbage, deflate=True)
            else:
                raise e
        
        doc.close()
        
        # 3. GHOSTSCRIPT COMPRESSION (If Tier 1)
        if tier == 1:
             settings = settings or {'mode': 'ebook', 'grayscale': False}
             temp_gs = temp_path + ".gs.pdf"
             if _compress_ghostscript(temp_path, temp_gs, settings):
                 # Success
                 os.replace(temp_gs, temp_path)
             else:
                 # GS Failed, stick with PyMuPDF output (which has colors processed at least)
                 pass
             
        # 4. Linearize if requested (PyMuPDF again to be safe? GS breaks linear often)
        if linear:
             # Re-open with PyMuPDF to Linearize
             doc_final = fitz.open(temp_path)
             temp_linear = temp_path + ".lin.pdf"
             doc_final.save(temp_linear, linear=True)
             doc_final.close()
             os.replace(temp_linear, temp_path)

             
        stats = {}
        
        # Check result
        if os.path.exists(temp_path):
            new_size = os.path.getsize(temp_path)
            
            # For Color Processing: We MUST replace the file even if size increases (rare, but possible if de-optimizing)
            # We assume user prioritized correctness over size for the color part.
            # But "check_and_compress" logic usually only swapping if smaller?
            # Actually, if Tier > 0, we want compression.
            # If Tier == 0, we just want Color/Linear.
            
            # Logic:
            # If Tier > 0: Prefer smaller OR if we processed colors.
            # Since we ALWAYS process colors now, we should Always Replace?
            # Yes, otherwise color changes aren't saved.
            
            os.replace(temp_path, file_path)
            
            orig_mb = orig_size / (1024*1024)
            new_mb = new_size / (1024*1024)
            reduction = 0
            if orig_size > 0:
                reduction = ((orig_size - new_size) / orig_size) * 100
                
            stats = {
                'orig': float(f"{orig_mb:.2f}"),
                'new': float(f"{new_mb:.2f}"),
                'percent': float(f"{reduction:.2f}")
            }
            
        return True, stats, ""
    except Exception as e:
        if os.path.exists(str(file_path) + ".tmp.pdf"):
            try: os.remove(str(file_path) + ".tmp.pdf")
            except: pass
        return False, None, str(e)

def _format_size(size_bytes):
    return f"{size_bytes / (1024 * 1024):.2f} MB"

def post_process_pdf(file_path, compress, linear, settings=None):
    """
    Returns (success, final_size_bytes, flags_msg)
    """
    try:
        # Initial Check
        if not os.path.exists(file_path):
            return False, 0, "(File not found)"
            
        size_bytes = os.path.getsize(file_path)
        size_mb = size_bytes / (1024 * 1024)
        
        # Determine Tier
        # Tier 0: < 3 MB (No Compress)
        # Tier 1: >= 3 MB (Compress)
        tier = 0
        if compress and size_mb >= 3.0:
            tier = 1
        
        # Decide if we need to process
        needs_process = (tier > 0) or linear
        
        flags_msg = ""
        
        if needs_process:
             ok, stats, err = _apply_compression(file_path, tier, linear, settings=settings)
             if not ok:
                 return False, size_bytes, f"(Process Failed: {err})"
             
             # Re-read size after processing
             final_size_bytes = os.path.getsize(file_path)
             
             parts = []
             if compress and tier > 0 and stats:
                 parts.append(f"(Compressed {stats['percent']}%)")
             
             if linear:
                 parts.append("(FastView)")
                 
             flags_msg = " ".join(parts)
             
             return True, final_size_bytes, flags_msg
             
        else:
             # No processing
             return True, size_bytes, ""
             
    except Exception as e:
        return False, 0, f"(Error: {e})"

def check_and_compress(file_path, enabled):
    # Backward compatibility stub if needed, but we removed it. 
    # The new function is post_process_pdf.
    pass


def worker_thread(app_type, task_queue, result_queue, input_root, output_root, compress_enabled, linear_enabled, settings, stop_event):
    """
    Worker thread that consumes files from task_queue.
    Initializes COM app once per thread.
    """
    pythoncom.CoInitialize()
    app = _get_app(app_type)
    
    if not app:
        # If app init fails, we drain the queue and report errors for all
        while True:
            try:
                task = task_queue.get_nowait()
                src_path = task['src']
                result_queue.put(('error', src_path, f"Failed to initialize {app_type}"))
                task_queue.task_done()
            except queue.Empty:
                break
        pythoncom.CoUninitialize()
        return

    try:
        while not stop_event.is_set():
            try:
                # Use short timeout to check stop_event frequently
                task = task_queue.get(timeout=0.5) 
            except queue.Empty:
                # If queue empty, we just loop back to check stop_event
                # But we need to know if we are done?
                # The queue is populated before starting threads.
                # If queue is empty, we are done.
                break

            # Double check stop after get
            if stop_event.is_set():
                task_queue.task_done() # Mark as done to avoid join blocks? No, item taken.
                break

            src_path = Path(task['src'])
            
            # Determine destination
            dest_file = None
            try:
                if input_root and output_root:
                    # Folder Mode
                    try:
                        rel = src_path.relative_to(Path(input_root))
                    except ValueError:
                        rel = Path(src_path.name)
                    dest_file = Path(output_root) / rel.with_suffix('.pdf')
                    dest_file.parent.mkdir(parents=True, exist_ok=True)
                else:
                    # File List Mode
                    # Use unique destination if enabled/needed (e.g. if file allows duplicates or collisions)
                    # But here we are converting doc to pdf. 
                    # If mydoc.doc -> mydoc.pdf exists, we should rename?
                    # User asked: "convert files... if already exists then _2nd, _3rd..."
                    base_dest = src_path.with_suffix('.pdf')
                    dest_file = get_unique_dest(base_dest)
                
                # Convert
                if app_type == 'word':
                    ok, msg = _convert_word(app, src_path, dest_file)
                elif app_type == 'excel':
                    ok, msg = _convert_excel(app, src_path, dest_file)
                else:
                    ok, msg = _convert_ppt(app, src_path, dest_file)
                
                if ok:
                    # Get size of converted file BEFORE post-process
                    msg_parts = []
                    
                    if os.path.exists(dest_file):
                        initial_size = os.path.getsize(dest_file)
                        msg_parts.append(f"[Convert]")
                        msg_parts.append(f"[Size: {_format_size(initial_size)}]")
                        
                        # Post Process
                        pp_ok, final_size, pp_msg = post_process_pdf(dest_file, compress_enabled, linear_enabled, settings)
                        
                        if initial_size != final_size:
                            msg_parts.append(f"[Final: {_format_size(final_size)}]")
                            
                        if pp_msg:
                            msg_parts.append(pp_msg)
                            
                        result_queue.put(('success', src_path.name, " ".join(msg_parts)))
                    else:
                        result_queue.put(('error', src_path.name, "File missing after conversion"))
                else:
                    result_queue.put(('error', src_path.name, msg))
            except Exception as e:
                result_queue.put(('error', src_path.name, str(e)))
            
            task_queue.task_done()

    finally:
        try: app.Quit()
        except: pass
        pythoncom.CoUninitialize()

def copy_worker_thread(task_queue, result_queue, input_root, output_root, compress_enabled, linear_enabled, settings, stop_event):
    """
    Simple worker for copying files (PDFs) without conversion.
    """
    while not stop_event.is_set():
        try:
            task = task_queue.get(timeout=0.5)
        except queue.Empty:
            break
            
        src_path = Path(task['src'])
        try:
            dest_file = None
            if input_root and output_root:
                # Folder Mode: replicate structure
                try:
                    rel = src_path.relative_to(Path(input_root))
                except ValueError:
                    rel = Path(src_path.name)
                dest_file = Path(output_root) / rel
                dest_file.parent.mkdir(parents=True, exist_ok=True)
            else:
                # File List Mode
                # If Drag Drop PDF, we might just be processing it in place OR making a copy?
                # "Drag file into... convert into same folder".
                # If it's a PDF, we copy? Wait, if src is PDF, and dest is same folder, we can't copy to itself.
                # So we PROBABLY want to create a copy or just process in place?
                # User said: "Drag file ... convert to pdf ... in same folder".
                # If input is PDF, output is PDF.
                # If we process in place, we overwrite.
                # But User said: "if exists... _2nd, _3rd".
                # So we should copy to new name.
                if src_path.parent == src_path.parent: # Same folder
                     base_dest = src_path
                     dest_file = get_unique_dest(base_dest)
                     # If get_unique_dest returns same path (doesn't exist? impossible if src exists),
                     # But src exists. So get_unique_dest will return _2nd.
                     pass
                else:
                     dest_file = src_path

            # Perform Copy
            op_success = False
            msg_parts = []
            
            try:
                # If src != dest, copy first
                did_copy = False
                if src_path.resolve() != dest_file.resolve():
                    shutil.copy2(src_path, dest_file)
                    did_copy = True
                    op_success = True
                    msg_parts.append("[Copied]")
                else:
                    op_success = True
                    msg_parts.append("[Already PDF]")
                
                if op_success and os.path.exists(dest_file):
                    initial_size = os.path.getsize(dest_file)
                    msg_parts.append(f"[Size: {_format_size(initial_size)}]")
                    
                    pp_ok, final_size, pp_msg = post_process_pdf(dest_file, compress_enabled, linear_enabled, settings)
                    
                    if initial_size != final_size:
                        msg_parts.append(f"[Final: {_format_size(final_size)}]")
                    
                    if pp_msg:
                        msg_parts.append(pp_msg)
                         
                result_queue.put(('success', src_path.name, " ".join(msg_parts)))
            except Exception as e:
                result_queue.put(('error', src_path.name, str(e)))
                
        except Exception as e:
            result_queue.put(('error', src_path.name, str(e)))
        
        task_queue.task_done()


# --- UI Application ---

class ModernConverterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("DocxToPDF Converter Pro")
        self.root.geometry("900x700")
        self.root.configure(bg=THEME['bg'])
        try:
            self.root.state('zoomed')
        except:
            pass
        
        # Data
        self.files_in_list = []
        self.msg_queue = queue.Queue()
        self.input_dir = tk.StringVar()
        self.output_dir = tk.StringVar()
        self.compress_enabled = tk.BooleanVar(value=True)
        self.linear_enabled = tk.BooleanVar(value=False)
        self.compress_settings = {'mode': 'ebook', 'dpi': 150, 'grayscale': False, 'enhance': False}
        self.compress_desc = tk.StringVar(value="Mode: Ebook")
        
        self.is_converting = False
        self.stop_event = threading.Event()
        
        self._configure_styles()
        self._build_layout()
        self.root.after(100, self._process_ui_queue)

    def _configure_styles(self):
        style = ttk.Style()
        style.theme_use('default')
        
        # Configure Colors
        style.configure(".", 
            background=THEME['bg'], 
            foreground=THEME['fg'], 
            font=THEME['font_main'],
            borderwidth=0
        )
        
        # TNotebook
        style.configure("TNotebook", background=THEME['bg'], borderwidth=0)
        style.configure("TNotebook.Tab", 
            background=THEME['panel'], 
            foreground=THEME['fg'], 
            padding=([15, 5]),
            font=THEME['font_main']
        )
        style.map("TNotebook.Tab", 
            background=[("selected", THEME['accent'])],
            foreground=[("selected", "#ffffff")]
        )
        
        # Buttons
        style.configure("TButton", 
            background=THEME['accent'], 
            foreground="#ffffff", 
            padding=10, 
            font=("Segoe UI", 10, "bold"),
            borderwidth=0
        )
        style.map("TButton",
            background=[('active', '#4C709C'), ('disabled', THEME['highlight'])]
        )
        
        style.configure("Action.TButton", background=THEME['success'])
        style.map("Action.TButton", background=[('active', '#8FA87A')])
        
        style.configure("Clear.TButton", background=THEME['warning'])
        
        # Frames
        style.configure("Card.TFrame", background=THEME['panel'], relief="flat")
        
        # Progress
        style.configure("Horizontal.TProgressbar", 
            troughcolor=THEME['panel'], 
            background=THEME['success'],
            thickness=20,
            borderwidth=0
        )

    def _build_layout(self):
        # 1. Compact Header
        header = tk.Frame(self.root, bg=THEME['panel'])
        header.pack(fill=tk.X)
        tk.Label(header, 
            text="Universal Document Converter", 
            bg=THEME['panel'], 
            fg="white", 
            font=('Segoe UI', 12, 'bold') # Reduced font size
        ).pack(side=tk.LEFT, padx=10, pady=5) # Reduced padding
        
        # Checkboxes
        chk_frame = tk.Frame(header, bg=THEME['panel'])
        chk_frame.pack(side=tk.RIGHT, padx=10)
        
        tk.Checkbutton(chk_frame, 
            text="Compress (Optimize)", 
            variable=self.compress_enabled,
            bg=THEME['panel'], fg="white", selectcolor=THEME['panel'],
            activebackground=THEME['panel'], activeforeground="white",
            font=('Segoe UI', 10)
        ).pack(side=tk.LEFT, padx=5)



        # Advanced Settings Button
        self.btn_advanced = ttk.Button(chk_frame, text="Advanced Settings", command=self._show_advanced_settings)
        self.btn_advanced.pack(side=tk.LEFT, padx=10)
        
        # Description Label
        tk.Label(chk_frame, textvariable=self.compress_desc, bg=THEME['panel'], fg="#A3BE8C", font=('Segoe UI', 8)).pack(side=tk.LEFT)
        
        # Toggle based on Compress Check
        def toggle_advanced(*args):
             state = 'normal' if self.compress_enabled.get() else 'disabled'
             self.btn_advanced.config(state=state)
             
        self.compress_enabled.trace('w', toggle_advanced)

        tk.Checkbutton(chk_frame, 
            text="Fast Web View", 
            variable=self.linear_enabled,
            bg=THEME['panel'], fg="white", selectcolor=THEME['panel'],
            activebackground=THEME['panel'], activeforeground="white",
            font=('Segoe UI', 10)
        ).pack(side=tk.LEFT, padx=5)

        # 2. Main Split Container (PanedWindow)
        # Using tk.PanedWindow for better sash visibility/behavior on some systems, 
        # or ttk.PanedWindow. user asked for "active pull" (drag).
        self.paned_window = tk.PanedWindow(self.root, orient=tk.HORIZONTAL, bg=THEME['bg'], sashwidth=12, sashrelief=tk.RAISED, showhandle=True, handlepad=10)
        self.paned_window.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        # --- Left Pane: Inputs ---
        left_frame = tk.Frame(self.paned_window, bg=THEME['bg'])
        self.paned_window.add(left_frame, minsize=400, stretch="always")

        # Notebook
        self.notebook = ttk.Notebook(left_frame)
        self.notebook.pack(fill=tk.BOTH, expand=True)

        # Tab 1: Drag & Drop Files
        self.tab_files = ttk.Frame(self.notebook, style="Card.TFrame", padding=10) # Reduced padding
        self.notebook.add(self.tab_files, text="  Drag & Drop Files  ")

        # Tab 2: Batch Folder
        self.tab_folder = ttk.Frame(self.notebook, style="Card.TFrame", padding=10) # Reduced padding
        self.notebook.add(self.tab_folder, text="  Batch Folder  ")
        
        self._init_files_tab(self.tab_files)
        self._init_folder_tab(self.tab_folder)

        # --- Right Pane: Log & Progress ---
        right_frame = tk.Frame(self.paned_window, bg=THEME['bg'], padx=5, pady=5)
        self.paned_window.add(right_frame, minsize=250, stretch="always")

        # Log Section Title
        tk.Label(right_frame, text="Activity Log & Progress", bg=THEME['bg'], fg=THEME['fg'], font=THEME['font_header']).pack(anchor="w", pady=(0, 5))

        # Log Area (Expanded height now that it's on the side)
        self.log_text = scrolledtext.ScrolledText(right_frame, 
            bg=THEME['panel'], 
            fg=THEME['fg'], 
            font=THEME['font_code'],
            insertbackground="white",
            relief="flat",
            state='disabled'
        )
        self.log_text.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        # Status Label
        self.status_lbl = tk.Label(right_frame, text="Ready", bg=THEME['bg'], fg=THEME['fg'], anchor="w")
        self.status_lbl.pack(fill=tk.X, pady=(0, 2))

        # Progress Bar
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(right_frame, variable=self.progress_var, maximum=100)
        self.progress_bar.pack(fill=tk.X)

    def _init_files_tab(self, parent):
        # Top Controls
        top_frame = tk.Frame(parent, bg=THEME['panel'])
        top_frame.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Button(top_frame, text="+ Add Files", command=self._add_files_dialog).pack(side=tk.LEFT, padx=(0,10))
        ttk.Button(top_frame, text="Clear List", style="Clear.TButton", command=self._clear_files).pack(side=tk.LEFT)
        
        # Listbox with DND
        list_frame = tk.Frame(parent, bg="#2E3440", bd=2, relief="groove")
        list_frame.pack(fill=tk.BOTH, expand=True, pady=5)
        
        self.lb_files = tk.Listbox(list_frame, 
            bg="#2E3440", 
            fg="white", 
            selectbackground=THEME['accent'],
            font=THEME['font_main'],
            borderwidth=0,
            highlightthickness=0
        )
        self.lb_files.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        sb = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.lb_files.yview)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.lb_files.config(yscrollcommand=sb.set)
        
        # DND Bindings
        self.lb_files.drop_target_register(DND_FILES)
        self.lb_files.dnd_bind('<<Drop>>', self._on_drop)
        
        # Action Button
        self.btn_action_files = ttk.Button(parent, text="CONVERT/COPY ALL FILES", style="Action.TButton", command=lambda: self.start_process("files"))
        self.btn_action_files.pack(fill=tk.X, pady=10)

    def _init_folder_tab(self, parent):
        grid_frame = tk.Frame(parent, bg=THEME['panel'])
        grid_frame.pack(fill=tk.X, pady=5) # Reduced pady
        
        # Input
        tk.Label(grid_frame, text="Input Folder:", bg=THEME['panel'], fg=THEME['fg']).grid(row=0, column=0, sticky="w", pady=2)
        tk.Entry(grid_frame, textvariable=self.input_dir, font=THEME['font_main'], bg="white", fg="black").grid(row=0, column=1, sticky="ew", padx=5)
        ttk.Button(grid_frame, text="...", width=3, command=lambda: self._browse_dir(self.input_dir)).grid(row=0, column=2) # Compact button
        
        # Output
        tk.Label(grid_frame, text="Output Folder:", bg=THEME['panel'], fg=THEME['fg']).grid(row=1, column=0, sticky="w", pady=2)
        tk.Entry(grid_frame, textvariable=self.output_dir, font=THEME['font_main'], bg="white", fg="black").grid(row=1, column=1, sticky="ew", padx=5)
        ttk.Button(grid_frame, text="...", width=3, command=lambda: self._browse_dir(self.output_dir)).grid(row=1, column=2)
        
        grid_frame.columnconfigure(1, weight=1)
        
        # Info
        tk.Label(parent, 
            text="ℹ All .doc, .docx, .ppt, .pptx files will be converted.\nℹ All .pdf files will be copied to the output folder.",
            bg=THEME['panel'], fg="#88C0D0", wraplength=400, justify="left", font=("Segoe UI", 9)
        ).pack(pady=10)
        
        self.btn_action_folder = ttk.Button(parent, text="START BATCH PROCESS", style="Action.TButton", command=lambda: self.start_process("folder"))
        self.btn_action_folder.pack(fill=tk.X, pady=5)

    # --- Actions ---
    def _browse_dir(self, var):
        d = filedialog.askdirectory()
        if d: var.set(d)

    def _add_files_dialog(self):
        files = filedialog.askopenfilenames(filetypes=[("All Supported", "*.doc *.docx *.ppt *.pptx *.xls *.xlsx *.pdf"), ("Documents", "*.doc *.docx"), ("Excel", "*.xls *.xlsx"), ("PowerPoint", "*.ppt *.pptx"), ("PDF", "*.pdf")])
        for f in files: self._add_file(f)

    def _on_drop(self, event):
        if event.data:
            files = self.root.tk.splitlist(event.data)
            for f in files: self._add_file(f)

    def _add_file(self, path):
        p = str(Path(path))
        if p not in self.files_in_list:
            if Path(p).suffix.lower() in ['.doc', '.docx', '.ppt', '.pptx', '.xls', '.xlsx', '.pdf']:
                self.files_in_list.append(p)
                self.lb_files.insert(tk.END, p)

    def _clear_files(self):
        self.files_in_list.clear()
        self.lb_files.delete(0, tk.END)

    def log(self, text, color="white"):
        self.msg_queue.put(('log', text))

    # --- Advanced Settings Popup ---
    def _show_advanced_settings(self):
        top = tk.Toplevel(self.root)
        top.title("Advanced Compression Settings")
        top.geometry("400x420")
        top.configure(bg=THEME['bg'])
        
        # Helper to style
        def style_lbl(parent, text):
            return tk.Label(parent, text=text, bg=THEME['bg'], fg="white", font=('Segoe UI', 10))
            
        # Variables
        var_mode = tk.StringVar(value=self.compress_settings.get('mode', 'ebook'))
        var_dpi = tk.IntVar(value=self.compress_settings.get('dpi', 150))
        var_gray = tk.BooleanVar(value=self.compress_settings.get('grayscale', False))
        var_enhance = tk.BooleanVar(value=self.compress_settings.get('enhance', False))
        
        # 1. Mode Selection
        p1 = tk.Frame(top, bg=THEME['bg'], pady=10)
        p1.pack(fill=tk.X, padx=20)
        
        style_lbl(p1, "Compression Preset:").pack(anchor="w")
        
        modes = [
            ("Screen (72 DPI) - Smallest Size", "screen"),
            ("Ebook (150 DPI) - Balanced", "ebook"),
            ("Printer (300 DPI) - High Quality", "printer"),
            ("Prepress (300 DPI) - Max Quality", "prepress"),
            ("Custom DPI", "custom")
        ]
        
        for text, val in modes:
            tk.Radiobutton(p1, text=text, variable=var_mode, value=val, 
                bg=THEME['bg'], fg="white", selectcolor=THEME['panel'],
                activebackground=THEME['bg'], activeforeground="white",
                font=('Segoe UI', 9)
            ).pack(anchor="w", padx=10)
            
        # 2. Custom DPI
        p2 = tk.Frame(top, bg=THEME['bg'], pady=10)
        p2.pack(fill=tk.X, padx=20)
        
        style_lbl(p2, "Custom DPI (If Custom selected):").pack(anchor="w")
        
        dpi_scale = tk.Scale(p2, from_=50, to=600, orient=tk.HORIZONTAL, variable=var_dpi, 
            bg=THEME['bg'], fg="white", length=300, highlightthickness=0)
        dpi_scale.pack(fill=tk.X, padx=10)
        
        # 3. Grayscale
        p3 = tk.Frame(top, bg=THEME['bg'], pady=10)
        p3.pack(fill=tk.X, padx=20)
        
        tk.Checkbutton(p3, text="Convert to Grayscale (B&W)", variable=var_gray,
             bg=THEME['bg'], fg="white", selectcolor=THEME['panel'],
             activebackground=THEME['bg'], activeforeground="white"
        ).pack(anchor="w")

        # 4. Enhance Scans
        p4 = tk.Frame(top, bg=THEME['bg'], pady=10)
        p4.pack(fill=tk.X, padx=20)
        
        tk.Checkbutton(p4, text="Enhance Scans (High Contrast Text)", variable=var_enhance,
             bg=THEME['bg'], fg="white", selectcolor=THEME['panel'],
             activebackground=THEME['bg'], activeforeground="white"
        ).pack(anchor="w")
        tk.Label(p4, text="Makes text sharper (Black on White). Ideal for scanned docs.", bg=THEME['bg'], fg="#88C0D0", font=('Segoe UI', 8)).pack(anchor="w", padx=20)
        
        # SAVE
        def save():
            self.compress_settings['mode'] = var_mode.get()
            self.compress_settings['dpi'] = var_dpi.get()
            self.compress_settings['grayscale'] = var_gray.get()
            self.compress_settings['enhance'] = var_enhance.get()
            
            # Update desc
            desc = f"Mode: {var_mode.get().title()}"
            if var_mode.get() == "custom":
                desc += f" ({var_dpi.get()} DPI)"
            if var_gray.get():
                desc += ", B&W"
            if var_enhance.get():
                desc += ", Enhanced"
            self.compress_desc.set(desc)
            
            top.destroy()
            
        ttk.Button(top, text="Save Settings", command=save).pack(pady=20)


    def _process_ui_queue(self):
        try:
            while True:
                msg = self.msg_queue.get_nowait()
                msg_type = msg[0]
                
                if msg_type == 'log':
                    self.log_text.config(state='normal')
                    self.log_text.insert(tk.END, f">> {msg[1]}\n")
                    self.log_text.see(tk.END)
                    self.log_text.config(state='disabled')
                
                elif msg_type == 'progress':
                    # val, total, text
                    curr, total, status_text = msg[1], msg[2], msg[3]
                    percent = (curr / total) * 100 if total > 0 else 0
                    self.progress_var.set(percent)
                    self.status_lbl.config(text=f"{status_text} ({int(percent)}%)")
                
                elif msg_type == 'done':
                    self.is_converting = False
                    self.status_lbl.config(text="Processing Complete!")
                    self._update_buttons(False) # Reset buttons
                    
                    if msg[2] > 0:
                        messagebox.showwarning("Complete", f"Done with errors.\nSuccess: {msg[1]}\nErrors: {msg[2]}")
                    else:
                        messagebox.showinfo("Complete", f"All tasks completed successfully.\nSuccess: {msg[1]}")
                        
                    # Re-enable UI
                    self.root.config(cursor="")
                    
        except queue.Empty:
            pass
        finally:
            self.root.after(100, self._process_ui_queue)

    def _update_buttons(self, converting):
        if converting:
            # We already handled 'converting' state text in start_process, 
            # but for completeness or if called externally:
            self.btn_action_files.config(text="STOP PROCESS", style="Clear.TButton")
            self.btn_action_folder.config(text="STOP PROCESS", style="Clear.TButton")
        else:
             self.btn_action_files.config(text="CONVERT/COPY ALL FILES", style="Action.TButton", state='normal')
             self.btn_action_folder.config(text="START BATCH PROCESS", style="Action.TButton", state='normal')

    def stop_process(self):
        if self.is_converting:
             self.stop_event.set()
             self.log("Stopping... please wait for workers to finish.")
             self.btn_action_files.config(state='disabled')
             self.btn_action_folder.config(state='disabled')

    def start_process(self, mode):
        if self.is_converting: 
            self.stop_process()
            return
        
        self.stop_event.clear()
        
        # Harvest files
        tasks_word = queue.Queue()
        tasks_ppt = queue.Queue()
        tasks_excel = queue.Queue()
        tasks_copy = queue.Queue()
        
        in_root, out_root = None, None
        
        files_found = 0
        
        if mode == "folder":
            in_root = self.input_dir.get()
            out_root = self.output_dir.get()
            if not in_root or not out_root:
                messagebox.showerror("Error", "Please select input and output folders.")
                return
                
            for r, d, f in os.walk(in_root):
                for file in f:
                    fp = Path(r) / file
                    ext = fp.suffix.lower()
                    if ext in ['.doc', '.docx']:
                        tasks_word.put({'src': str(fp)})
                        files_found += 1
                    elif ext in ['.ppt', '.pptx']:
                        tasks_ppt.put({'src': str(fp)})
                        files_found += 1
                    elif ext in ['.xls', '.xlsx']:
                        tasks_excel.put({'src': str(fp)})
                        files_found += 1
                    elif ext == '.pdf':
                        tasks_copy.put({'src': str(fp)})
                        files_found += 1
                        
        elif mode == "files":
            if not self.files_in_list:
                messagebox.showerror("Error", "No files selected.")
                return
            
            for fp in self.files_in_list:
                ext = Path(fp).suffix.lower()
                if ext in ['.doc', '.docx']:
                    tasks_word.put({'src': fp})
                    files_found += 1
                elif ext in ['.ppt', '.pptx']:
                    tasks_ppt.put({'src': fp})
                    files_found += 1
                elif ext in ['.xls', '.xlsx']:
                    tasks_excel.put({'src': fp})
                    files_found += 1
                elif ext == '.pdf':
                    tasks_copy.put({'src': fp})
                    files_found += 1

        if files_found == 0:
            messagebox.showinfo("Info", "No valid files found to convert/copy.")
            return
            
        self.is_converting = True
        self.root.config(cursor="watch")
        self.btn_action_files.config(text="STOP PROCESS", style="Clear.TButton")
        self.btn_action_folder.config(text="STOP PROCESS", style="Clear.TButton")
        
        self.log(f"Starting processing of {files_found} files...")
        
        
        # Start Thread
        t = threading.Thread(target=self._driver_thread, args=(tasks_word, tasks_ppt, tasks_excel, tasks_copy, files_found, in_root, out_root, self.compress_enabled.get(), self.linear_enabled.get(), self.compress_settings.copy()))
        t.start()
        
    def _driver_thread(self, q_word, q_ppt, q_excel, q_copy, total_files, in_root, out_root, compress_enabled, linear_enabled, settings):
        """
        Manages the worker threads and aggregates results
        """
        result_q = queue.Queue()
        
        threads = []
        
        # Word Workers
        if not q_word.empty():
            count = 2 if q_word.qsize() > 5 else 1
            for _ in range(count):
                t = threading.Thread(target=worker_thread, args=('word', q_word, result_q, in_root, out_root, compress_enabled, linear_enabled, settings, self.stop_event))
                t.start()
                threads.append(t)

        # PPT Workers
        if not q_ppt.empty():
            count = 2 if q_ppt.qsize() > 5 else 1
            for _ in range(count):
                t = threading.Thread(target=worker_thread, args=('ppt', q_ppt, result_q, in_root, out_root, compress_enabled, linear_enabled, settings, self.stop_event))
                t.start()
                threads.append(t)
                
        # Excel Workers
        if not q_excel.empty():
            count = 2 if q_excel.qsize() > 5 else 1
            for _ in range(count):
                t = threading.Thread(target=worker_thread, args=('excel', q_excel, result_q, in_root, out_root, compress_enabled, linear_enabled, settings, self.stop_event))
                t.start()
                threads.append(t)
        
        # Copy Worker (PDF)
        if not q_copy.empty():
            t = threading.Thread(target=copy_worker_thread, args=(q_copy, result_q, in_root, out_root, compress_enabled, linear_enabled, settings, self.stop_event))
            t.start()
            threads.append(t)
        
        processed = 0
        success_count = 0
        error_count = 0
        
        # Monitor
        while processed < total_files and not self.stop_event.is_set():
            try:
                # Wait for result
                res = result_q.get(timeout=0.1)
                processed += 1
                
                type_ = res[0]
                name = res[1]
                msg = res[2]
                
                if type_ == 'success':
                    success_count += 1
                    # msg is now the full formatted string
                    final_log = f"{name} {msg}" 
                    self.msg_queue.put(('log', final_log))
                else:
                    error_count += 1
                    self.msg_queue.put(('log', f"✘ {name}: {msg}"))
                    
                self.msg_queue.put(('progress', processed, total_files, f"Processing {name}..."))
                
            except queue.Empty:
                any_alive = any(t.is_alive() for t in threads)
                if not any_alive and result_q.empty():
                    self.msg_queue.put(('log', "Unknown error: All workers stopped prematurely."))
                    break
                time.sleep(0.1)

        # Wait for threads to clean up
        for t in threads: t.join()
        
        # Clean up in UI thread via queue
        pass 
        
        self.msg_queue.put(('done', success_count, error_count))

if __name__ == "__main__":
    root = TkinterDnD.Tk()
    app = ModernConverterApp(root)
    root.mainloop()
