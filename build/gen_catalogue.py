# -*- coding: utf-8 -*-
"""Build the HIT catalogue package for Computational Geometry and GIS.

The script clones HIT DOCX templates from build/templates and replaces only
the document body/table contents needed for this course.
"""

from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt


ROOT = Path(__file__).resolve().parents[1]
REF = ROOT / "build" / "templates"
OUT = ROOT / "hit-catalogue"
OUT.mkdir(exist_ok=True)

TITLE_EN = "Computational Geometry and Geographic Information Systems"
TITLE_HE = "גיאומטריה חישובית ומערכות מידע גיאוגרפי"

PREREQ_EN = "Prerequisites: Data Structures, Algorithms, Discrete Mathematics"
PREREQ_HE = "דרישות קדם: מבני נתונים, אלגוריתמים, מתמטיקה דיסקרטית"

BIB = [
    "Longley, Paul A., Michael F. Goodchild, David J. Maguire, and David W. Rhind. Geographic Information Systems and Science. 4th ed. Wiley, 2015.",
    "Chang, Kang-tsung. Introduction to Geographic Information Systems. 9th ed. McGraw-Hill, 2019.",
    "Bolstad, Paul. GIS Fundamentals: A First Text on Geographic Information Systems. 7th ed. XanEdu, 2022.",
    "Burrough, Peter A., Rachael A. McDonnell, and Christopher D. Lloyd. Principles of Geographical Information Systems. 3rd ed. Oxford University Press, 2015.",
    "de Berg, Mark, Otfried Cheong, Marc van Kreveld, and Mark Overmars. Computational Geometry: Algorithms and Applications. 3rd ed. Springer, 2008.",
    "O'Rourke, Joseph. Computational Geometry in C. 2nd ed. Cambridge University Press, 1998.",
]

WEEKS_EN = [
    ("1", "GIS as a system; map layers; vector, raster, thematic and image data as geometric representations."),
    ("2", "Map scale, geodesy, datums, projections, coordinate systems, and robust geometric predicates."),
    ("3", "Vector topology: point-in-polygon, segment intersection, containment, crossing, and layer validation."),
    ("4", "Spatial extent analysis: bounding boxes, convex hulls, geographic envelopes, and point-cloud summaries."),
    ("5", "Student Project Presentation 1, Proposal; digital terrain models, TIN surfaces, and triangulation."),
    ("6", "Proximity GIS: nearest facilities, service areas, Voronoi diagrams, Delaunay triangulation, and interpolation."),
    ("7", "Map overlay: polygon clipping, layer intersection, planar subdivisions, and thematic layer combination."),
    ("8", "Student Project Presentation 2, Interim; geodatabases, spatial queries, quadtrees, k-d trees, and R-trees."),
    ("9", "Spatial query workloads: nearest-neighbor search, range queries, spatial joins, GPS, LiDAR, and imagery-derived features."),
    ("10", "Spatial networks: road graphs, shortest paths, routing costs, service areas, and network constraints."),
    ("11", "Cartography and map communication: symbology, labeling, simplification, approximation, and scale-dependent detail."),
    ("12", "Web maps and spatial products: orthophotos, mosaics, image pyramids, tiled maps, and spatial APIs."),
    ("13", "Student Project Presentation 3, Final; course synthesis and oral defense."),
]

WEEKS_HE = [
    ("1", "GIS כמערכת מידע מרחבית; שכבות מפה; נתוני וקטור, רסטר, מידע תמטי ותמונות כייצוגים גיאומטריים."),
    ("2", "קנה מידה, גאודזיה, דאטומים, היטלים, מערכות קואורדינטות ופרדיקטים גיאומטריים יציבים."),
    ("3", "טופולוגיית וקטור: בדיקת נקודה בפוליגון, חיתוך קטעים, הכלה, חציה ואימות שכבות."),
    ("4", "ניתוח תחום מרחבי: תיבות חסימה, מעטפת קמורה, מעטפות גיאוגרפיות וסיכום ענני נקודות."),
    ("5", "מצגת פרויקט סטודנטים 1, הצעה; מודלי גובה, משטחי TIN וטריאנגולציה."),
    ("6", "GIS של קרבה: מתקנים קרובים, אזורי שירות, דיאגרמות וורונוי, טריאנגולציית דלוני ואינטרפולציה."),
    ("7", "חפיפת מפות: חיתוך פוליגונים, חיתוך שכבות, חלוקות מישוריות ושילוב שכבות תמטיות."),
    ("8", "מצגת פרויקט סטודנטים 2, ביניים; מסדי נתונים מרחביים, שאילתות מרחביות, quadtrees, k-d trees ו-R-trees."),
    ("9", "עומסי שאילתות מרחביות: שכן קרוב, שאילתות טווח, spatial joins, GPS, LiDAR ותוצרים מתמונות."),
    ("10", "רשתות מרחביות: גרפי כבישים, מסלולים קצרים, עלויות ניתוב, אזורי שירות ואילוצי רשת."),
    ("11", "קרטוגרפיה ותקשורת מפה: סימבולוגיה, תוויות, פישוט, קירוב ופרטים תלויי קנה מידה."),
    ("12", "מפות רשת ותוצרים מרחביים: אורתופוטו, פסיפסים, פירמידות תמונה, אריחי מפה וממשקי API מרחביים."),
    ("13", "מצגת פרויקט סטודנטים 3, סיום; סינתזת הקורס והגנה בעל פה."),
]


def clear_body(doc):
    body = doc.element.body
    for child in list(body):
        if child.tag == qn("w:sectPr"):
            continue
        body.remove(child)


def set_rtl(paragraph):
    ppr = paragraph._p.get_or_add_pPr()
    if ppr.find(qn("w:bidi")) is None:
        bidi = OxmlElement("w:bidi")
        jc = ppr.find(qn("w:jc"))
        if jc is not None:
            jc.addprevious(bidi)
        else:
            ppr.insert(0, bidi)
    for run in paragraph.runs:
        rpr = run._r.get_or_add_rPr()
        if rpr.find(qn("w:rtl")) is None:
            rpr.append(OxmlElement("w:rtl"))


def para(doc, text, style=None, rtl=False, align=None, bold=False, size=None):
    p = doc.add_paragraph(style=style) if style else doc.add_paragraph()
    r = p.add_run(text)
    r.bold = bold
    if size:
        r.font.size = Pt(size)
    if align is not None:
        p.alignment = align
    if rtl:
        set_rtl(p)
    return p


def heading(doc, text, rtl=False):
    return para(
        doc,
        text,
        style="Heading 1",
        rtl=rtl,
        align=WD_ALIGN_PARAGRAPH.JUSTIFY if rtl else WD_ALIGN_PARAGRAPH.LEFT,
    )


def weekly_table(doc, header, rows, rtl=False):
    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    if rtl:
        tbl_pr = table._tbl.tblPr
        if tbl_pr.find(qn("w:bidiVisual")) is None:
            bidi = OxmlElement("w:bidiVisual")
            tbl_pr.insert(0, bidi)
    for idx, text in enumerate(header):
        cell = table.rows[0].cells[idx]
        cell.text = ""
        p = cell.paragraphs[0]
        p.add_run(text).bold = True
        if rtl:
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            set_rtl(p)
    for week, subject in rows:
        cells = table.add_row().cells
        cells[0].text = week
        cells[1].text = subject
        if rtl:
            for cell in cells:
                for p in cell.paragraphs:
                    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                    set_rtl(p)
    return table


def build_syllabus_en():
    doc = Document(REF / "syllabus_en.docx")
    clear_body(doc)
    left = WD_ALIGN_PARAGRAPH.LEFT
    para(doc, TITLE_EN, bold=True, size=15, align=left)
    para(doc, "Lecture: 2 hours, practice: 2 hours", align=left)
    para(doc, "4 hours, 4 credits", align=left)
    para(doc, PREREQ_EN, align=left)

    heading(doc, "Course Objectives")
    para(doc, "The course teaches Geographic Information Systems as complete spatial-information systems and connects them to the computational geometry primitives that make spatial analysis possible. Students learn how spatial data is captured, stored, managed, queried, analyzed, visualized, and communicated, and how GIS layers are represented as points, polylines, polygons, rasters, surfaces, and spatial networks.", align=left)
    para(doc, "The course bridges GIS practice with computer-science foundations: coordinate systems, robust geometric predicates, point-in-polygon tests, segment intersection, convex hulls, triangulation, Voronoi diagrams, map overlay, spatial indexing, range queries, nearest-neighbor search, routing, simplification, and tiled web maps.", align=left)

    heading(doc, "Course content")
    para(doc, "The course begins with GIS as a system: maps, layers, vector and raster data, coordinate reference systems, geodesy, projections, thematic information, imagery, terrain and geodatabases. It then introduces computational geometry primitives for vector GIS: orientation tests, containment, intersection, topology validation, convex hulls, triangulations and planar subdivisions. The second half applies these tools to GIS algorithms and systems: map overlay, spatial joins, spatial indexing with quadtrees, k-d trees and R-trees, nearest-neighbor and range queries, spatial networks and shortest paths, cartographic simplification, image pyramids, tiled web maps, remote-sensing products and scalable spatial APIs.", align=left)

    heading(doc, "Student duties and grade components")
    para(doc, "The course is project-based with no written exams. Teams develop one running GIS project during the semester. Each project must include a GIS question, spatial data or map layers, explicit geometric representation choices, at least one computational geometry primitive or spatial data structure, and a final map, query workflow, prototype or analysis artifact. The final grade is the running project, graded at three Student Project Presentations: Proposal (20%, week 5), Interim (30%, week 8), and Final with a short oral defense (50%, week 13).", align=left)

    heading(doc, "Course of lessons")
    para(doc, "Each week combines a conceptual lecture with a practice session. The lecture develops GIS concepts and the computational geometry primitives underneath them. The practice session applies the concepts through GIS tools, spatial data structures, spatial queries, maps, notebooks, or project work. Teaching methods: lectures with slides, worked examples, live demonstrations, and student project presentations. Use of technology: QGIS, PostGIS, GeoPandas, Shapely, CGAL or equivalent geometry tools, and optional AI assistants for exploration and review. Guest lecturers: none.", align=left)
    para(doc, "The order of the lessons may change if required:", align=left)
    weekly_table(doc, ("Week", "Subject"), WEEKS_EN, rtl=False)

    heading(doc, "Textbooks")
    for item in BIB:
        para(doc, item, align=left)

    doc.save(OUT / "syllabus_en.docx")


def build_syllabus_he():
    doc = Document(REF / "syllabus_he.docx")
    clear_body(doc)
    right = WD_ALIGN_PARAGRAPH.JUSTIFY
    para(doc, TITLE_HE, rtl=True, align=right, bold=True, size=14)
    para(doc, TITLE_EN, align=WD_ALIGN_PARAGRAPH.LEFT)
    para(doc, "אופן הוראה: שיעור ותרגול.", rtl=True, align=right)
    para(doc, "שעות שבועיות: הרצאה 2 שעות + תרגול 2 שעות, סה\"כ שעות - 4", rtl=True, align=right)
    para(doc, "נקודות זכות: 4", rtl=True, align=right)
    para(doc, PREREQ_HE, rtl=True, align=right)

    heading(doc, "מטרות הקורס", rtl=True)
    para(doc, "הקורס מלמד מערכות מידע גיאוגרפי כמערכות מידע מרחביות שלמות, ומחבר אותן אל הפרימיטיבים של גיאומטריה חישובית שמאפשרים ניתוח מרחבי. הסטודנטים ילמדו כיצד מידע מרחבי נאסף, נשמר, מנוהל, נשאל, מנותח, מומחש ומועבר, וכיצד שכבות GIS מיוצגות כנקודות, קווים, פוליגונים, רסטרים, משטחים ורשתות מרחביות.", rtl=True, align=right)
    para(doc, "הקורס מחבר בין פרקטיקת GIS לבין יסודות מדעי המחשב: מערכות קואורדינטות, פרדיקטים גיאומטריים יציבים, בדיקת נקודה בפוליגון, חיתוך קטעים, מעטפות קמורות, טריאנגולציה, דיאגרמות וורונוי, חפיפת מפות, אינדוקס מרחבי, שאילתות טווח, שכן קרוב, ניתוב, פישוט ומפות רשת באריחים.", rtl=True, align=right)

    heading(doc, "תוכן הקורס", rtl=True)
    para(doc, "הקורס נפתח ב-GIS כמערכת: מפות, שכבות, נתוני וקטור ורסטר, מערכות ייחוס מרחביות, גאודזיה, היטלים, מידע תמטי, דימות, שטח ומסדי נתונים מרחביים. לאחר מכן מוצגים פרימיטיבים של גיאומטריה חישובית עבור GIS וקטורי: בדיקות אוריינטציה, הכלה, חיתוך, אימות טופולוגי, מעטפות קמורות, טריאנגולציות וחלוקות מישוריות. בחלק השני מיושמים הכלים באלגוריתמים ובמערכות GIS: חפיפת מפות, spatial joins, אינדוקס מרחבי עם quadtrees, k-d trees ו-R-trees, שאילתות שכן קרוב וטווח, רשתות מרחביות ומסלולים קצרים, פישוט קרטוגרפי, פירמידות תמונה, מפות אריחים, תוצרי חישה מרחוק וממשקי API מרחביים.", rtl=True, align=right)

    heading(doc, "חובות התלמידים ומרכיבי הציון", rtl=True)
    para(doc, "הקורס מבוסס פרויקט, ללא מבחן כתוב. צוותים מפתחים פרויקט GIS אחד לאורך הסמסטר. כל פרויקט צריך לכלול שאלת GIS, נתונים מרחביים או שכבות מפה, בחירות ייצוג גיאומטריות מפורשות, לפחות פרימיטיב אחד של גיאומטריה חישובית או מבנה נתונים מרחבי, ותוצר סופי כגון מפה, תהליך שאילתה, אב-טיפוס או ניתוח. הציון הסופי הוא הפרויקט הרץ, המוערך בשלוש מצגות פרויקט סטודנטים: הצעה (20%, שבוע 5), ביניים (30%, שבוע 8), וסיום עם הגנה קצרה בעל פה (50%, שבוע 13).", rtl=True, align=right)

    heading(doc, "מהלך השיעורים", rtl=True)
    para(doc, "כל שבוע משלב הרצאה מושגית עם שיעור תרגול. ההרצאה מפתחת מושגי GIS ואת הפרימיטיבים של גיאומטריה חישובית שמתחתיהם. התרגול מיישם את המושגים באמצעות כלי GIS, מבני נתונים מרחביים, שאילתות מרחביות, מפות, מחברות קוד או עבודת פרויקט. שיטות הוראה: הרצאות עם מצגות, דוגמאות פתורות, הדגמות חיות ומצגות פרויקט סטודנטים. שימוש בטכנולוגיה: QGIS, PostGIS, GeoPandas, Shapely, CGAL או כלים גיאומטריים שקולים, ועוזרי AI אופציונליים לחקירה ובקרה. מרצים אורחים: אין.", rtl=True, align=right)
    para(doc, "סדר השיעורים עשוי להשתנות לפי הצורך:", rtl=True, align=right)
    weekly_table(doc, ("שבוע", "נושאים"), WEEKS_HE, rtl=True)

    heading(doc, "ביבליוגרפיה", rtl=True)
    for item in BIB:
        para(doc, item, align=WD_ALIGN_PARAGRAPH.LEFT)

    doc.save(OUT / "syllabus_he.docx")


def build_rationale():
    doc = Document(REF / "rationale.docx")
    clear_body(doc)
    right = WD_ALIGN_PARAGRAPH.JUSTIFY
    para(doc, "מסמך רציונל לקורס", rtl=True, align=right, bold=True, size=14)
    para(doc, TITLE_HE, rtl=True, align=right, bold=True)
    para(doc, TITLE_EN, align=WD_ALIGN_PARAGRAPH.LEFT, bold=True)
    para(doc, "מערכות מידע גיאוגרפי הן תחום יישומי מרכזי במדעי המחשב, אך הן נשענות על יסודות אלגוריתמיים וגיאומטריים עמוקים: ייצוג של שכבות מפה, מערכות קואורדינטות, בדיקות הכלה וחיתוך, חפיפת מפות, טריאנגולציה, אינדוקס מרחבי, שאילתות מרחביות וניתוב ברשתות. הקורס מציב את GIS כהקשר היישומי ואת הגיאומטריה החישובית כמסגרת המושגית והאלגוריתמית שמסבירה כיצד מערכות אלו פועלות.", rtl=True, align=right)
    para(doc, "הרציונל האקדמי הוא לחזק את הקשר בין קורסי יסוד באלגוריתמים ומבני נתונים לבין מערכות מידע מרחביות אמיתיות. במקום קורס GIS תיאורי בלבד, הקורס מלמד את הסטודנטים לראות מפות, שכבות, רשתות, שטחים ותצלומים כייצוגים חישוביים שניתן לשאול, לנתח, לאנדקס ולהמחיש באופן שיטתי.", rtl=True, align=right)
    para(doc, "הקורס מבוסס פרויקט ומסתיים בשלוש מצגות, כך שהסטודנטים נדרשים להדגים הבנה מערכתית של GIS לצד הסבר אלגוריתמי ברור של הפרימיטיב או מבנה הנתונים שבו השתמשו. בכך הוא מתאים כקורס בחירה במדעי המחשב המחבר בין יסודות תאורטיים, עבודה מעשית בכלי GIS, ופרויקט יישומי ברמת מערכת.", rtl=True, align=right)
    doc.save(OUT / "rationale.docx")


def build_catalogue_summary():
    doc = Document(REF / "catalogue_summary.docx")
    clear_body(doc)
    right = WD_ALIGN_PARAGRAPH.JUSTIFY
    left = WD_ALIGN_PARAGRAPH.LEFT
    para(doc, "תקצירים לידיעון", rtl=True, align=right, bold=True, size=14)
    para(doc, TITLE_HE, rtl=True, align=right, bold=True)
    para(doc, TITLE_EN, align=left)
    para(doc, "אופן הוראה: שיעור ותרגול", rtl=True, align=right)
    para(doc, "שעות שבועיות: הרצאה 2 שעות + תרגול 2 שעות, סה\"כ שעות - 4", rtl=True, align=right)
    para(doc, "נקודות זכות: 4", rtl=True, align=right)
    para(doc, PREREQ_HE, rtl=True, align=right)
    para(doc, "קורס בחירה המשלב ידע במערכות מידע גיאוגרפי עם פרימיטיבים של גיאומטריה חישובית. הקורס מציג GIS כמערכת שלמה לאיסוף, אחסון, ניהול, שאילתה, ניתוח, המחשה ותקשורת של מידע מרחבי, ומחבר זאת לייצוגים ואלגוריתמים כגון נקודות, קווים, פוליגונים, רסטרים, מערכות קואורדינטות, חיתוך קטעים, בדיקת נקודה בפוליגון, טריאנגולציה, דיאגרמות וורונוי, חפיפת מפות, אינדוקס מרחבי, שאילתות שכן קרוב וניתוב.", rtl=True, align=right)
    para(doc, "הקורס מבוסס פרויקט GIS מתמשך. הסטודנטים מציגים הצעה בשבוע 5, מצגת ביניים בשבוע 8, ומצגת סיום והגנה קצרה בשבוע 13.", rtl=True, align=right)

    para(doc, TITLE_EN, align=left, bold=True)
    para(doc, "Lecture and practice", align=left)
    para(doc, "4 hours, 4 credits", align=left)
    para(doc, PREREQ_EN, align=left)
    para(doc, "An elective course combining Geographic Information Systems knowledge with computational geometry primitives. GIS is taught as a complete system for capturing, storing, managing, querying, analyzing, visualizing and communicating spatial information, connected to representations and algorithms such as points, polylines, polygons, rasters, coordinate systems, segment intersection, point-in-polygon tests, triangulation, Voronoi diagrams, map overlay, spatial indexing, nearest-neighbor queries and routing.", align=left)
    para(doc, "The course is based on a running GIS project. Students present a proposal in week 5, an interim presentation in week 8, and a final presentation with a short oral defense in week 13.", align=left)
    doc.save(OUT / "catalogue_summary.docx")


def build_questionnaire():
    doc = Document(REF / "committee_questionnaire.docx")
    table = doc.tables[0]
    rows = [
        ("1", "שם הקורס בעברית : גיאומטריה חישובית ומערכות מידע גיאוגרפי\nרציונל: הקורס משלב GIS כמערכת מידע מרחבית שלמה עם הפרימיטיבים והאלגוריתמים של גיאומטריה חישובית. הוא מחזק את הקשר בין אלגוריתמים, מבני נתונים ויישומים מרחביים אמיתיים: מפות, שכבות, קואורדינטות, שאילתות, חפיפת מפות, אינדוקס מרחבי וניתוב."),
        ("2", "קורס חובה או קורס בחירה (הקף בעיגול) במסלול התמחות: קורס בחירה במדעי המחשב"),
        ("3", "נא לענות לגבי קורס חובה: לא רלוונטי"),
        ("4", "תחולה: מהשנה הפדגוגית ג של שנת תשפ\"ז____"),
        ("5", "האם וכיצד ישפיע הקורס על הרכב הנ\"ז של תכנית הלימודים? קורס בחירה, 4 נ\"ז."),
        ("6", "קורסים דומים בפקולטה? (פרט) אין קורס זהה המשלב GIS עם גיאומטריה חישובית ומבני נתונים מרחביים."),
        ("7", "קורסים דומים במכון (פרט) אין קורס זהה במכון."),
        ("8", "הערות נוספות: הקורס מבוסס פרויקט מתמשך עם מצגות בשבועות 5, 8 ו-13."),
    ]
    for idx, (left, right_text) in enumerate(rows):
        if idx >= len(table.rows):
            break
        table.rows[idx].cells[0].text = left
        table.rows[idx].cells[1].text = right_text
        for p in table.rows[idx].cells[0].paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for p in table.rows[idx].cells[1].paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            set_rtl(p)
    doc.save(OUT / "committee_questionnaire.docx")


if __name__ == "__main__":
    build_syllabus_en()
    build_syllabus_he()
    build_rationale()
    build_catalogue_summary()
    build_questionnaire()
    print(f"wrote catalogue package to {OUT}")
