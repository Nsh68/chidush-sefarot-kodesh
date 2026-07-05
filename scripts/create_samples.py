"""יוצר קבצי דוגמה לבדיקת המערכת."""
import csv
from pathlib import Path

from docx import Document
from openpyxl import Workbook
ROOT = Path(__file__).resolve().parent.parent
SAMPLES = ROOT / "samples"
SAMPLES.mkdir(exist_ok=True)

PLAIN_QUOTE = (
    "אף גם זאת בהיותם בארץ אויביהם לא מאסתים ולא געלתים "
    "לכלתם להפר בריתי אשר אנכי יהוה אלהיהם. "
    "וזכרתי להם ברית ראשונים אשר הוצאתי אותם מארץ מצרים "
    "לעיני הגוים להיות להם לאלהים אני יהוה"
)

VOCALIZED_QUOTE = (
    "וְאַף גַּם זֹאת בִּהְיוֹתָם בְּאֶרֶץ אֹיְבֵיהֶם לֹא מְאַסְתִּים "
    "וְלֹא גְעַלְתִּים לְכַלֹּתָם לְהָפֵר בְּרִיתִי אִתָּם כִּי אֲנִי יְהוָה אֱלֹהֵיהֶם. "
    "וְזָכַרְתִּי לָהֶם בְּרִית רִאשֹׁנִים אֲשֶׁר הוֹצֵאתִי אֹתָם מֵאֶרֶץ "
    "מִצְרַיִם לְעֵינֵי הַגּוֹיִם לִהְיוֹת לָהֶם לֵאלֹהִים אֲנִי יְהוָה"
)

doc = Document()
doc.add_paragraph(
    "בפרשת בחוקותי מופיעים פסוקים רבים על ברית ה' עם עמו ישראל. "
    "להלן אחד מהפסוקים המרכזיים:"
)
doc.add_paragraph(PLAIN_QUOTE)
doc.add_paragraph(
    "הפסוק מדגיש את נאמנותו של הקב\"ה לבריתו גם כאשר בני ישראל בגלות."
)
doc.save(str(SAMPLES / "דוגמה.docx"))

wb = Workbook()
ws = wb.active
ws.title = "ציטוטים"
ws.append(["טקסט_במסמך", "טקסט_מנוקד", "מקור", "סטטוס"])
ws.append([PLAIN_QUOTE, VOCALIZED_QUOTE, 'ויקרא כ"ו 44-45', "ממתין"])
wb.save(str(SAMPLES / "דוגמה.xlsx"))

with open(SAMPLES / "דוגמה.csv", "w", encoding="utf-8-sig", newline="") as f:
    writer = csv.writer(f)
    writer.writerow(["טקסט_במסמך", "טקסט_מנוקד", "מקור", "סטטוס"])
    writer.writerow([PLAIN_QUOTE, VOCALIZED_QUOTE, 'ויקרא כ"ו 44-45', "ממתין"])

print("Samples created OK")