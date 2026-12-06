import os
import base64
from pptx import Presentation
import re
import argparse
import io

try:
    from deep_translator import GoogleTranslator
    GOOGLE_TRANSLATE_AVAILABLE = True
except ImportError:
    GOOGLE_TRANSLATE_AVAILABLE = False

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

try:
    from groq import Groq
    GROQ_API_KEY = os.environ.get("GROQ_API_KEY", "").strip()
    groq_client = Groq(api_key=GROQ_API_KEY) if GROQ_API_KEY else None
except Exception:
    groq_client = None

try:
    import easyocr
    import numpy as np
    from PIL import Image
    EASYOCR_AVAILABLE = True
except ImportError:
    EASYOCR_AVAILABLE = False

reader = None

from pptx.util import Pt, Inches
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from lxml import etree

def is_translatable(text):
    return bool(re.search(r'[^\W_]', text))

def translate_text(text):
    """Translate Thai to English. Uses Google Translate (free), falls back to Groq."""
    # Primary: Google Translate (free, no rate limit)
    if GOOGLE_TRANSLATE_AVAILABLE:
        try:
            translated = GoogleTranslator(source='th', target='en').translate(text)
            if translated:
                return translated.strip()
        except Exception as e:
            print(f"Google Translate error: {e}", flush=True)
    
    # Fallback: Groq API
    if groq_client:
        try:
            completion = groq_client.chat.completions.create(
                model="llama-3.3-70b-versatile",
                messages=[
                    {"role": "system", "content": "You are a professional translator. Translate the given Thai text to English. Return ONLY the English translation, without any explanations, quotes, or conversational text. If it is already in English, return it as is."},
                    {"role": "user", "content": text}
                ],
                temperature=0.3,
                max_tokens=1024,
            )
            return completion.choices[0].message.content.strip()
        except Exception as e:
            print(f"Groq fallback error: {e}", flush=True)
    
    return None

def process_image(shape, slide):
    """OCR text from image, erase Thai text, and add editable textboxes at correct positions."""
    global reader
    if not EASYOCR_AVAILABLE:
        print("EasyOCR is not installed. Skipping image OCR.", flush=True)
        return
        
    try:
        if reader is None:
            print("Initializing EasyOCR (this may take a moment)...", flush=True)
            reader = easyocr.Reader(['th', 'en'], gpu=False)
    except Exception as e:
        print(f"Failed to initialize EasyOCR: {e}", flush=True)
        return

    try:
        from PIL import ImageDraw

        image_bytes = shape.image.blob
        content_type = shape.image.content_type
        image = Image.open(io.BytesIO(image_bytes))
        if image.mode != 'RGB':
            image = image.convert('RGB')
        image_np = np.array(image)
        img_pixel_w = image.width
        img_pixel_h = image.height
        
        results = reader.readtext(image_np)
        
        if not results:
            return
        
        draw = ImageDraw.Draw(image)
        image_modified = False
        # Collect translated regions for textbox placement
        text_regions = []

        for (bbox, text, confidence) in results:
            if not is_translatable(text):
                continue
            
            translated = translate_text(text)
            if not translated:
                continue
            
            # bbox = [[x1,y1],[x2,y2],[x3,y3],[x4,y4]]
            x_coords = [int(p[0]) for p in bbox]
            y_coords = [int(p[1]) for p in bbox]
            x_min, x_max = min(x_coords), max(x_coords)
            y_min, y_max = min(y_coords), max(y_coords)
            
            # Sample background color from edges around the text box
            bg_samples = []
            for x in range(max(0, x_min - 3), min(img_pixel_w, x_min + 3)):
                if y_min - 3 >= 0:
                    bg_samples.append(image_np[y_min - 3, x])
                if y_max + 3 < img_pixel_h:
                    bg_samples.append(image_np[min(img_pixel_h - 1, y_max + 3), x])
            for y in range(max(0, y_min), min(img_pixel_h, y_max)):
                if x_min - 3 >= 0:
                    bg_samples.append(image_np[y, x_min - 3])
                if x_max + 3 < img_pixel_w:
                    bg_samples.append(image_np[y, min(img_pixel_w - 1, x_max + 3)])
            
            if bg_samples:
                bg_color = tuple(int(c) for c in np.median(bg_samples, axis=0))
            else:
                bg_color = (255, 255, 255)
            
            # Erase Thai text from the image (paint over with background color)
            draw.rectangle([x_min - 1, y_min - 1, x_max + 1, y_max + 1], fill=bg_color)
            image_modified = True

            # Determine text color based on background brightness
            bg_brightness = sum(bg_color[:3]) / 3
            text_color_dark = bg_brightness > 128

            # Store region info for textbox placement
            text_regions.append({
                'translated': translated,
                'x_min': x_min, 'y_min': y_min,
                'x_max': x_max, 'y_max': y_max,
                'box_height_px': y_max - y_min,
                'text_color_dark': text_color_dark,
            })
        
        if not image_modified:
            return

        # --- Step 1: Save cleaned image (Thai text erased) back to PPTX ---
        img_buffer = io.BytesIO()
        if 'png' in content_type.lower():
            image.save(img_buffer, format='PNG')
        else:
            image.save(img_buffer, format='JPEG', quality=95)
        
        blip = shape._element.blipFill.blip
        embed_rId = blip.get(qn('r:embed'))
        image_part = slide.part.related_part(embed_rId)
        image_part._blob = img_buffer.getvalue()

        # --- Step 2: Add editable textboxes at correct positions on the slide ---
        # Convert pixel coordinates to slide EMU coordinates
        shape_left = shape.left
        shape_top = shape.top
        shape_width = shape.width
        shape_height = shape.height

        for region in text_regions:
            # Map pixel position to EMU position on the slide
            tx_left = shape_left + int(region['x_min'] / img_pixel_w * shape_width)
            tx_top = shape_top + int(region['y_min'] / img_pixel_h * shape_height)
            tx_width = int((region['x_max'] - region['x_min']) / img_pixel_w * shape_width)
            tx_height = int((region['y_max'] - region['y_min']) / img_pixel_h * shape_height)

            # Estimate font size: convert pixel height to points (~0.75 ratio)
            font_size_pt = max(6, int(region['box_height_px'] * 0.55 * shape_height / img_pixel_h / 12700))

            txBox = slide.shapes.add_textbox(tx_left, tx_top, tx_width, tx_height)
            tf = txBox.text_frame
            tf.word_wrap = True
            tf.auto_size = None
            # No fill — transparent so image background shows through
            txBox.fill.background()

            p = tf.paragraphs[0]
            p.text = region['translated']
            p.font.size = Pt(font_size_pt) if font_size_pt > 0 else Pt(10)
            p.font.color.rgb = RGBColor(0, 0, 0) if region['text_color_dark'] else RGBColor(255, 255, 255)

        try:
            print(f"  [IMG] Erased Thai text + added {len(text_regions)} editable textbox(es)", flush=True)
        except Exception:
            pass
            
    except Exception as e:
        print(f"Error processing image: {e}", flush=True)

def process_text_frame(text_frame):
    """Translate text directly inside the original text frame, preserving formatting."""
    for paragraph in text_frame.paragraphs:
        # Collect all text from runs in this paragraph
        full_para_text = "".join(run.text for run in paragraph.runs)
        if full_para_text.strip() and is_translatable(full_para_text):
            try:
                translated_text = translate_text(full_para_text)
                if translated_text:
                    # Put all translated text into the first run, clear the rest
                    # This preserves the formatting of the first run
                    if paragraph.runs:
                        paragraph.runs[0].text = translated_text
                        for run in paragraph.runs[1:]:
                            run.text = ""
            except Exception as e:
                print(f"Error translating: {full_para_text[:50]}... - {e}", flush=True)

def process_shape(shape, slide):
    # --- Text shapes: replace text in-place ---
    if shape.has_text_frame:
        process_text_frame(shape.text_frame)

    # --- Tables: replace text in each cell ---
    if shape.has_table:
        for row in shape.table.rows:
            for cell in row.cells:
                if cell.text_frame:
                    process_text_frame(cell.text_frame)

    # --- Group shapes: recurse ---
    if hasattr(shape, 'shapes'):
        for sub_shape in shape.shapes:
            process_shape(sub_shape, slide)

    # --- Images: OCR + overlay (images need overlay since we can't edit the image itself) ---
    if shape.shape_type == 13:  # MSO_SHAPE_TYPE.PICTURE
        process_image(shape, slide)

def translate_presentation(file_path, output_path, start_slide=None, end_slide=None):
    print(f"Loading presentation: {file_path}", flush=True)
    prs = Presentation(file_path)
    total_slides = len(prs.slides)
    print(f"Total slides: {total_slides}", flush=True)

    start_idx = 0 if start_slide is None else max(0, start_slide - 1)
    end_idx = total_slides if end_slide is None else min(total_slides, end_slide)

    if start_idx >= end_idx:
        print("Invalid slide range.", flush=True)
        return

    # --- Translate selected slides ---
    for i in range(start_idx, end_idx):
        slide = prs.slides[i]
        print(f"Translating slide {i+1}/{total_slides}", flush=True)
        shapes_to_process = list(slide.shapes)
        for shape in shapes_to_process:
            process_shape(shape, slide)

    kept = end_idx - start_idx
    print(f"Translated {kept} slide(s) (slide {start_idx+1} to {end_idx}). Output keeps all {total_slides} slides.", flush=True)
    print(f"Saving presentation to: {output_path}", flush=True)
    prs.save(output_path)
    print("Done!", flush=True)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description="Translate Thai PowerPoint (.pptx) files to English while preserving layout.")
    parser.add_argument('-i', '--input', default='input.pptx', help='Input PPTX file path')
    parser.add_argument('-o', '--output', default='output_EN.pptx', help='Output PPTX file path')
    parser.add_argument('-s', '--start', type=int, help='Start slide number (1-based)')
    parser.add_argument('-e', '--end', type=int, help='End slide number (1-based)')
    parser.add_argument('--all', action='store_true', help='Translate all slides')
    
    args = parser.parse_args()
    
    input_file = args.input
    output_file = args.output
    
    start_slide = args.start
    end_slide = args.end
    
    if not args.all and (start_slide is None or end_slide is None):
        print("Choose translation mode:")
        print("1. Translate all slides")
        print("2. Translate specific slides")
        choice = input("Enter your choice (1 or 2): ").strip()
        
        if choice == '2':
            try:
                start_slide = int(input("Enter start slide number: ").strip())
                end_slide = int(input("Enter end slide number: ").strip())
            except ValueError:
                print("Invalid input. Please enter numbers.")
                exit(1)
        else:
            start_slide = None
            end_slide = None

    translate_presentation(input_file, output_file, start_slide, end_slide)
