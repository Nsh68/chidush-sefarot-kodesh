import os
import cv2
import numpy as np
from PIL import Image
import anthropic
from dotenv import load_dotenv
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from pdf2image import convert_from_path

# ==========================================
# טעינת הגדרות ומפתחות בצורה מאובטחת
# ==========================================
# הקוד טוען את מפתח ה-API מתוך קובץ .env חיצוני חסוי באותה התיקייה
load_dotenv()

ANTHROPIC_API_KEY = os.getenv("ANTHROPIC_API_KEY")

if not ANTHROPIC_API_KEY:
    raise ValueError("שגיאה: מפתח ה-API לא נמצא. ודאי שיצרת קובץ .env המכיל: ANTHROPIC_API_KEY=your_key")

os.environ["ANTHROPIC_API_KEY"] = ANTHROPIC_API_KEY

# נתיב לקובץ ה-PDF המקורי
PDF_PATH = "sample_text.pdf" 

# ==========================================
# פונקציות עזר לעיצוב Word ב-RTL מלא
# ==========================================
def set_paragraph_rtl(paragraph):
    """מגדירה את הפסקה כ-RTL ומיישרת לימין"""
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_pr = paragraph._p.get_or_add_pPr()
    bidi = OxmlElement('w:bidi')
    bidi.set(qn('w:val'), '1')
    p_pr.append(bidi)

def add_rtl_run(paragraph, text, font_name="David", font_size=13):
    """מוסיפה טקסט לפסקה עם הגדרות שפה ופונט מתאימים לעברית"""
    run = paragraph.add_run(text)
    run.font.name = font_name
    run.font.size = Pt(font_size)
    
    r_pr = run._r.get_or_add_rPr()
    
    r_fonts = OxmlElement('w:rFonts')
    r_fonts.set(qn('w:cs'), font_name)
    r_fonts.set(qn('w:ascii'), font_name)
    r_fonts.set(qn('w:hAnsi'), font_name)
    r_pr.append(r_fonts)
    
    lang = OxmlElement('w:lang')
    lang.set(qn('w:val'), 'he-IL')
    lang.set(qn('w:bidi'), 'he-IL')
    r_pr.append(lang)
    
    rtl = OxmlElement('w:rtl')
    r_pr.append(rtl)
    return run

# ==========================================
# שלב 1: פירוק ה-PDF לפסקאות (תמונות קטנות)
# ==========================================
def segment_pdf_to_paragraphs(pdf_path):
    print("ממיר דפי PDF לתמונות...")
    pages = convert_from_path(pdf_path, dpi=200)
    
    paragraph_images = []
    
    for page_num, page in enumerate(pages):
        print(f"מנתח עמוד {page_num + 1} מתוך {len(pages)}...")
        open_cv_image = np.array(page)
        open_cv_image = open_cv_image[:, :, ::-1].copy()
        
        gray = cv2.cvtColor(open_cv_image, cv2.COLOR_BGR2GRAY)
        _, thresh = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)
        
        kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (50, 10))
        dilated = cv2.dilate(thresh, kernel, iterations=2)
        
        contours, _ = cv2.findContours(dilated, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        
        boundingBoxes = [cv2.boundingRect(c) for c in contours]
        boundingBoxes = [b for b in boundingBoxes if b[3] > 20 and b[2] > 40]
        boundingBoxes = sorted(boundingBoxes, key=lambda b: b[1])
        
        for idx, (x, y, w, h) in enumerate(boundingBoxes):
            pad = 10
            y1 = max(0, y - pad)
            y2 = min(open_cv_image.shape[0], y + h + pad)
            x1 = max(0, x - pad)
            x2 = min(open_cv_image.shape[1], x + w + pad)
            
            crop_img = open_cv_image[y1:y2, x1:x2]
            crop_pil = Image.fromarray(cv2.cvtColor(crop_img, cv2.COLOR_BGR2RGB))
            paragraph_images.append(crop_pil)
            
    print(f"סך הכל זוהו וחולקו {len(paragraph_images)} פסקאות בכל המסמך.")
    return paragraph_images

# ==========================================
# שלב 2 + 3: חילוץ באמצעות Claude ואימות כפול
# ==========================================
def extract_and_verify_text(client, image_path):
    with open(image_path, "rb") as image_file:
        image_data = image_file.read()
    
    import base64
    base64_image = base64.b64encode(image_data).decode("utf-8")
    
    print("  - מבצע חילוץ טקסט ראשוני...")
    prompt_extract = (
        "אתה מומחה מנוסה בפענוח וחילוץ טקסטים יהודיים עתיקים וקלאסיים מתמונות סרוקות. "
        "לפניך תמונה של פסקה אחת מתוך טקסט יהודי רציף. "
        "חלץ את הטקסט המופיע בתמונה בצורה המדויקת ביותר ונאמנה למקור ב-100%. "
        "הקפד על הדברים הבאים:\n"
        "1. אל תשנה, אל תתקן ואל תשלים מילים לפי ההקשר או הזיכרון שלך. מה שכתוב הוא מה שיוצא.\n"
        "2. שמור על סימני הפיסוק המקוריים, כולל גרשיים, קיצורים וראשי תיבות בדיוק כפי שהם מופיעים.\n"
        "3. אל תוסיף שום מילות פתיחה או הסברים משלך. החזר אך ורק את הטקסט שנמצא בתמונה."
    )
    
    message = client.messages.create(
        model="claude-3-5-sonnet-20261022",
        max_tokens=2000,
        messages=[
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": prompt_extract},
                    {"type": "image", "source": {"type": "base64", "media_type": "image/jpeg", "data": base64_image}}
                ]
            }
        ]
    )
    initial_text = message.content[0].text.strip()
    
    print("  - מבצע השוואה ובקרת איכות (אימות כפול)...")
    prompt_verify = (
        f"לפניך תמונת הפסקה המקורית, וטקסט שחולץ ממנה בשלב הקודם.\n\n"
        f"הטקסט שחולץ:\n\"\"\"\n{initial_text}\n\"\"\"\n\n"
        f"משימתך היא להשוות באופן קפדני בין התמונה המקורית לבין הטקסט שחולץ. "
        f"חפש שגיאות זיהוי אותיות, השמטות של סימני פיסוק או ראשי תיבות, או עיוותי מילים. "
        f"אם מצאת אי-התאמות, תקן אותן כך שהטקסט יהיה נאמן באופן מוחלט לתמונה. "
        f"אם הטקסט שחולץ כבר מושלם ונאמן ב-100%, החזר אותו כפי שהוא.\n"
        f"הנחיה החלטית: אל תכתוב שום הסבר, אל תפרט מה שינית ואל תוסיף הערות. החזר אך ורק את הטקסט הסופי והמתוקן."
    )
    
    verification_message = client.messages.create(
        model="claude-3-5-sonnet-20261022",
        max_tokens=2000,
        messages=[
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": prompt_verify},
                    {"type": "image", "source": {"type": "base64", "media_type": "image/jpeg", "data": base64_image}}
                ]
            }
        ]
    )
    final_text = verification_message.content[0].text.strip()
    return final_text

# ==========================================
# שלב 4: הרצה מרכזית ובניית קובץ ה-Word
# ==========================================
def main():
    if not os.path.exists(PDF_PATH):
        print(f"שגיאה: קובץ ה-PDF בנתיב {PDF_PATH} לא נמצא.")
        return
        
    client = anthropic.Anthropic()
    pil_images = segment_pdf_to_paragraphs(PDF_PATH)
    
    if not pil_images:
        print("לא נמצאו פסקאות לעיבוד.")
        return
        
    extracted_paragraphs = []
    os.makedirs("temp_paragraphs", exist_ok=True)
    
    for idx, img in enumerate(pil_images):
        print(f"מעבד פסקה {idx + 1} מתוך {len(pil_images)}...")
        temp_img_path = f"temp_paragraphs/p_{idx}.jpg"
        img.save(temp_img_path, "JPEG")
        
        try:
            verified_text = extract_and_verify_text(client, temp_img_path)
            extracted_paragraphs.append(verified_text)
            print(f"  -> פסקה {idx + 1} חולצה ואומתה בהצלחה.")
        except Exception as e:
            print(f"שגיאה בעיבוד פסקה {idx + 1}: {e}")
            extracted_paragraphs.append(f"[שגיאה בחילוץ פסקה מספר {idx + 1}]")
            
        if os.path.exists(temp_img_path):
            os.remove(temp_img_path)
            
    try:
        os.rmdir("temp_paragraphs")
    except:
        pass

    title = os.path.splitext(os.path.basename(PDF_PATH))[0]
    output_filename = f"{title}.docx"
    
    print(f"מייצר קובץ וורד: {output_filename}...")
    doc = Document()
    
    section = doc.sections[0]
    sect_pr = section._sectPr
    bidi_local = OxmlElement('w:bidi')
    bidi_local.set(qn('w:val'), '1')
    sect_pr.append(bidi_local)
    
    title_p = doc.add_paragraph()
    set_paragraph_rtl(title_p)
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_rtl_run(title_p, title, font_name="FrankRuehl", font_size=20).bold = True
    
    doc.add_paragraph()
    
    for text_block in extracted_paragraphs:
        if text_block.strip():
            p = doc.add_paragraph()
            set_paragraph_rtl(p)
            add_rtl_run(p, text_block, font_name="David", font_size=13)
            
    doc.save(output_filename)
    print("התהליך הסתיים בהצלחה! הקובץ מוכן.")

if __name__ == "__main__":
    main()
