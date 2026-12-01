from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import shutil

ROOT = Path("site")
OUT = ROOT / "assets" / "downloads"
TMP = Path("/tmp/book-contact-pages")
OUT.mkdir(parents=True, exist_ok=True)
TMP.mkdir(parents=True, exist_ok=True)

EDITIONS = {
    "ar": {
        "source": "مدرسة العشق الأبدي الروحي - Copie_compressed.docx",
        "title": "معلومات التواصل مع المؤلف",
        "phone": "Téléphone :",
        "whatsapp": "WhatsApp :",
        "bio": "للتواصل مع المؤلف ومتابعة أعماله الأدبية:",
    },
    "es": {
        "source": "مدرسة العشق الأبدي الروحي - espagnole_compressed -  (2).docx",
        "title": "Contacto del autor",
        "phone": "Teléfono:",
        "whatsapp": "WhatsApp:",
        "bio": "Para contactar con el autor y seguir sus obras literarias:",
    },
    "fr": {
        "source": "مدرسة العشق الأبدي الروحي - compressed francais (3)_compressed.docx",
        "title": "Coordonnées de l’auteur",
        "phone": "Téléphone :",
        "whatsapp": "WhatsApp :",
        "bio": "Pour contacter l’auteur et suivre ses travaux littéraires :",
    },
    "en": {
        "source": "مدرسة العشق الأبدي الروحي - compressed anglais- Copie_compressed.docx",
        "title": "Author Contact Details",
        "phone": "Telephone:",
        "whatsapp": "WhatsApp:",
        "bio": "Contact the author and follow his literary work:",
    },
}

CONTACTS = [
    ("Facebook", "https://www.facebook.com/fakhreddine.hammadi.lamia"),
    ("Instagram", "https://www.instagram.com/hammadifakhreddine87"),
    ("TikTok", "https://www.tiktok.com/@fakhreddine.hamma8"),
    ("YouTube", "https://www.youtube.com/@fakhreddinelamia"),
]
PHONE = "+213 793 215 913"
WHATSAPP = "+213 555 884 811"

def set_paragraph_direction(paragraph, rtl=False):
    pPr = paragraph._p.get_or_add_pPr()
    bidi = OxmlElement("w:bidi")
    bidi.set(qn("w:val"), "1" if rtl else "0")
    pPr.append(bidi)

def set_run_direction(run, rtl=False):
    rPr = run._r.get_or_add_rPr()
    tag = OxmlElement("w:rtl")
    tag.set(qn("w:val"), "1" if rtl else "0")
    rPr.append(tag)

def style_doc(doc, rtl=False):
    section = doc.sections[0]
    section.top_margin = Inches(0.75)
    section.bottom_margin = Inches(0.75)
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)
    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(12)
    normal.font.color.rgb = RGBColor(38, 54, 77)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")

def add_contact_page(doc, lang, new_page=True):
    info = EDITIONS[lang]
    if new_page:
        doc.add_page_break()
    rtl = lang == "ar"

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_direction(p, rtl)
    r = p.add_run(info["title"])
    r.bold = True
    r.font.name = "Arial"
    r.font.size = Pt(23)
    r.font.color.rgb = RGBColor(20, 39, 68)
    set_run_direction(r, rtl)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_direction(p, rtl)
    r = p.add_run("Fakhreddine Hammadi")
    r.bold = True
    r.font.size = Pt(16)
    r.font.color.rgb = RGBColor(154, 121, 56)

    p = doc.add_paragraph(info["bio"])
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_direction(p, rtl)

    for label, value in ((info["phone"], PHONE), (info["whatsapp"], WHATSAPP)):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_paragraph_direction(p, rtl)
        r = p.add_run(label + " ")
        r.bold = True
        r.font.color.rgb = RGBColor(138, 106, 46)
        set_run_direction(r, rtl)
        v = p.add_run(value)
        v.bold = True
        v.font.size = Pt(14)
        set_run_direction(v, False)

    for label, url in CONTACTS:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_paragraph_direction(p, rtl)
        r = p.add_run(label + ": " + url)
        r.font.size = Pt(11)
        r.font.color.rgb = RGBColor(32, 62, 102)
        set_run_direction(r, False)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_direction(p, rtl)
    r = p.add_run("✦ العشق إلهام، والوفاء رسالة ✦")
    r.italic = True
    r.font.size = Pt(13)
    r.font.color.rgb = RGBColor(154, 121, 56)

for lang, info in EDITIONS.items():
    source = ROOT / info["source"]
    if not source.is_file():
        raise SystemExit(f"Missing source Word file: {source}")
    published = OUT / f"book-{lang}.docx"
    shutil.copy2(source, published)
    doc = Document(published)
    style_doc(doc, rtl=(lang == "ar"))
    add_contact_page(doc, lang)
    doc.save(published)

    contact_doc = Document()
    style_doc(contact_doc, rtl=(lang == "ar"))
    add_contact_page(contact_doc, lang, new_page=False)
    contact_doc.save(TMP / f"contact-{lang}.docx")
    print(f"Prepared Word edition and contact page: {lang}")
