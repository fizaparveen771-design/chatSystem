import os
import re
import json
import requests

from dotenv import load_dotenv
from anthropic import Anthropic

# PDF
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
    PageBreak,
)

# Word
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

# Excel
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

from prompt import SYSTEM_PROMPT


# ============================================================
# CONFIGURATION
# ============================================================

load_dotenv()

ANTHROPIC_API_KEY = os.getenv("ANTHROPIC_API_KEY")
SERP_API_KEY = os.getenv("SERP_API_KEY")

if not ANTHROPIC_API_KEY:
    raise ValueError("ANTHROPIC_API_KEY is missing from .env")

if not SERP_API_KEY:
    raise ValueError("SERP_API_KEY is missing from .env")


client = Anthropic(api_key=ANTHROPIC_API_KEY)

OUTPUT_FOLDER = "output"

os.makedirs(OUTPUT_FOLDER, exist_ok=True)


# ============================================================
# DETECT OUTPUT TYPE
# ============================================================

def detect_output_type(user_request):

    request = user_request.lower()

    if "pdf" in request:
        return "pdf"

    if (
        "excel" in request
        or "xlsx" in request
        or "spreadsheet" in request
    ):
        return "excel"

    if (
        "word" in request
        or "docx" in request
        or "word document" in request
    ):
        return "docx"

    return "answer"


# ============================================================
# CLEAN SEARCH QUERY
# ============================================================

def create_search_query(user_request):

    query = user_request

    remove_words = [
        "create a pdf",
        "create pdf",
        "generate a pdf",
        "generate pdf",
        "make a pdf",
        "make pdf",
        "create a word document",
        "create word document",
        "generate a word document",
        "create an excel file",
        "create excel file",
        "generate an excel file",
        "create spreadsheet",
        "generate spreadsheet",
    ]

    for phrase in remove_words:
        query = re.sub(
            phrase,
            "",
            query,
            flags=re.IGNORECASE
        )

    query = query.strip()

    if not query:
        return user_request

    return query


# ============================================================
# WEB SEARCH
# ============================================================

def search_web(query):

    url = "https://serpapi.com/search"

    params = {
        "engine": "google",
        "q": query,
        "api_key": SERP_API_KEY,
        "num": 6,
    }

    response = requests.get(
        url,
        params=params,
        timeout=20
    )

    response.raise_for_status()

    data = response.json()

    results = []

    for item in data.get("organic_results", [])[:6]:

        results.append({
            "title": item.get("title", ""),
            "snippet": item.get("snippet", ""),
            "link": item.get("link", ""),
        })

    return results


# ============================================================
# FORMAT SEARCH RESULTS FOR CLAUDE
# ============================================================

def format_search_results(results):

    if not results:
        return "No web search results were available."

    formatted = []

    for number, result in enumerate(results, start=1):

        formatted.append(
            f"""
SOURCE {number}

Title:
{result["title"]}

Information:
{result["snippet"]}

URL:
{result["link"]}
"""
        )

    return "\n----------------------\n".join(formatted)


# ============================================================
# ASK CLAUDE
# ============================================================

def ask_claude(user_request, web_results, output_type):

    prompt = f"""
USER REQUEST:

{user_request}


REQUESTED OUTPUT TYPE:

{output_type}


WEB SEARCH RESULTS:

{web_results}


Follow the system instructions carefully.

Return valid JSON only.

Make the content professional, organized and useful.
"""

    response = client.messages.create(
        model="claude-sonnet-5-6",
        max_tokens=5000,
        system=SYSTEM_PROMPT,
        messages=[
            {
                "role": "user",
                "content": prompt,
            }
        ],
    )

    text = ""

    for block in response.content:

        if block.type == "text":
            text += block.text

    return text.strip()


# ============================================================
# PARSE CLAUDE JSON
# ============================================================

def parse_json(text):

    # Remove code fences if Claude accidentally adds them
    text = text.strip()

    if text.startswith("```json"):
        text = text[7:]

    elif text.startswith("```"):
        text = text[3:]

    if text.endswith("```"):
        text = text[:-3]

    text = text.strip()

    try:
        return json.loads(text)

    except json.JSONDecodeError as error:

        print("\n❌ Claude returned invalid JSON.")
        print("\nRaw Claude response:\n")
        print(text)

        raise error


# ============================================================
# SAFE FILE NAME
# ============================================================

def create_filename(title, extension):

    title = title or "AI Research Report"

    filename = re.sub(
        r"[^a-zA-Z0-9\s_-]",
        "",
        title
    )

    filename = filename.strip()

    filename = re.sub(
        r"\s+",
        "_",
        filename
    )

    filename = filename[:70]

    if not filename:
        filename = "AI_Research_Report"

    return os.path.join(
        OUTPUT_FOLDER,
        f"{filename}.{extension}"
    )


# ============================================================
# PDF HELPERS
# ============================================================

def escape_pdf_text(text):

    if text is None:
        return ""

    text = str(text)

    return (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )


def add_page_number(canvas, document):

    canvas.saveState()

    page_number = canvas.getPageNumber()

    text = f"Page {page_number}"

    canvas.setFont(
        "Helvetica",
        9
    )

    canvas.drawRightString(
        A4[0] - 20 * mm,
        12 * mm,
        text
    )

    canvas.restoreState()


# ============================================================
# CREATE PROFESSIONAL PDF
# ============================================================

def create_pdf(data, filename):

    document = SimpleDocTemplate(
        filename,
        pagesize=A4,
        rightMargin=20 * mm,
        leftMargin=20 * mm,
        topMargin=20 * mm,
        bottomMargin=20 * mm,
        title=data.get(
            "title",
            "AI Research Report"
        ),
    )

    styles = getSampleStyleSheet()

    title_style = ParagraphStyle(
        "ProfessionalTitle",
        parent=styles["Title"],
        fontName="Helvetica-Bold",
        fontSize=22,
        leading=27,
        alignment=TA_CENTER,
        spaceAfter=12,
    )

    subtitle_style = ParagraphStyle(
        "Subtitle",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=11,
        leading=16,
        alignment=TA_CENTER,
        textColor=colors.HexColor("#555555"),
        spaceAfter=20,
    )

    heading_style = ParagraphStyle(
        "SectionHeading",
        parent=styles["Heading2"],
        fontName="Helvetica-Bold",
        fontSize=15,
        leading=19,
        spaceBefore=14,
        spaceAfter=8,
        textColor=colors.HexColor("#1F2937"),
    )

    body_style = ParagraphStyle(
        "ProfessionalBody",
        parent=styles["BodyText"],
        fontName="Helvetica",
        fontSize=10.5,
        leading=16,
        spaceAfter=9,
    )

    bullet_style = ParagraphStyle(
        "ProfessionalBullet",
        parent=body_style,
        leftIndent=14,
        firstLineIndent=-8,
        spaceAfter=5,
    )

    source_style = ParagraphStyle(
        "Source",
        parent=body_style,
        fontSize=9,
        leading=13,
        textColor=colors.HexColor("#444444"),
    )

    story = []

    # --------------------------------------------------------
    # TITLE
    # --------------------------------------------------------

    title = data.get(
        "title",
        "AI Research Report"
    )

    story.append(
        Paragraph(
            escape_pdf_text(title),
            title_style
        )
    )

    subtitle = data.get("subtitle")

    if subtitle:

        story.append(
            Paragraph(
                escape_pdf_text(subtitle),
                subtitle_style
            )
        )

    story.append(
        Spacer(1, 8)
    )


    # --------------------------------------------------------
    # SECTIONS
    # --------------------------------------------------------

    for section in data.get("sections", []):

        heading = section.get("heading", "")

        if heading:

            story.append(
                Paragraph(
                    escape_pdf_text(heading),
                    heading_style
                )
            )


        for paragraph in section.get(
            "paragraphs",
            []
        ):

            if paragraph:

                story.append(
                    Paragraph(
                        escape_pdf_text(paragraph),
                        body_style
                    )
                )


        for bullet in section.get(
            "bullets",
            []
        ):

            if bullet:

                story.append(
                    Paragraph(
                        "• " + escape_pdf_text(bullet),
                        bullet_style
                    )
                )


    # --------------------------------------------------------
    # TABLE
    # --------------------------------------------------------

    table_data = data.get(
        "table",
        {}
    )

    headers = table_data.get(
        "headers",
        []
    )

    rows = table_data.get(
        "rows",
        []
    )

    if headers and rows:

        story.append(
            Paragraph(
                "Key Information",
                heading_style
            )
        )

        pdf_table_data = []

        header_row = []

        for header in headers:

            header_row.append(
                Paragraph(
                    f"<b>{escape_pdf_text(header)}</b>",
                    body_style
                )
            )

        pdf_table_data.append(
            header_row
        )


        for row in rows:

            formatted_row = []

            for value in row:

                formatted_row.append(
                    Paragraph(
                        escape_pdf_text(value),
                        body_style
                    )
                )

            pdf_table_data.append(
                formatted_row
            )


        available_width = (
            A4[0]
            - document.leftMargin
            - document.rightMargin
        )

        column_width = (
            available_width
            / len(headers)
        )

        table = Table(
            pdf_table_data,
            colWidths=[
                column_width
            ] * len(headers),
            repeatRows=1,
        )

        table.setStyle(
            TableStyle([
                (
                    "BACKGROUND",
                    (0, 0),
                    (-1, 0),
                    colors.HexColor("#E5E7EB")
                ),
                (
                    "TEXTCOLOR",
                    (0, 0),
                    (-1, 0),
                    colors.HexColor("#111827")
                ),
                (
                    "FONTNAME",
                    (0, 0),
                    (-1, 0),
                    "Helvetica-Bold"
                ),
                (
                    "VALIGN",
                    (0, 0),
                    (-1, -1),
                    "TOP"
                ),
                (
                    "GRID",
                    (0, 0),
                    (-1, -1),
                    0.5,
                    colors.HexColor("#D1D5DB")
                ),
                (
                    "LEFTPADDING",
                    (0, 0),
                    (-1, -1),
                    7
                ),
                (
                    "RIGHTPADDING",
                    (0, 0),
                    (-1, -1),
                    7
                ),
                (
                    "TOPPADDING",
                    (0, 0),
                    (-1, -1),
                    6
                ),
                (
                    "BOTTOMPADDING",
                    (0, 0),
                    (-1, -1),
                    6
                ),
            ])
        )

        story.append(
            Spacer(1, 5)
        )

        story.append(table)


    # --------------------------------------------------------
    # CONCLUSION
    # --------------------------------------------------------

    conclusion = data.get(
        "conclusion",
        ""
    )

    if conclusion:

        story.append(
            Paragraph(
                "Conclusion",
                heading_style
            )
        )

        story.append(
            Paragraph(
                escape_pdf_text(conclusion),
                body_style
            )
        )


    # --------------------------------------------------------
    # SOURCES
    # --------------------------------------------------------

    sources = data.get(
        "sources",
        []
    )

    if sources:

        story.append(
            Paragraph(
                "Sources",
                heading_style
            )
        )

        for number, source in enumerate(
            sources,
            start=1
        ):

            name = escape_pdf_text(
                source.get(
                    "name",
                    f"Source {number}"
                )
            )

            url = escape_pdf_text(
                source.get(
                    "url",
                    ""
                )
            )

            source_text = (
                f"<b>{number}. {name}</b><br/>{url}"
            )

            story.append(
                Paragraph(
                    source_text,
                    source_style
                )
            )

            story.append(
                Spacer(1, 5)
            )


    document.build(
        story,
        onFirstPage=add_page_number,
        onLaterPages=add_page_number,
    )


# ============================================================
# CREATE PROFESSIONAL WORD DOCUMENT
# ============================================================

def create_docx(data, filename):

    document = Document()

    section = document.sections[0]

    section.top_margin = Inches(0.8)
    section.bottom_margin = Inches(0.8)
    section.left_margin = Inches(0.9)
    section.right_margin = Inches(0.9)


    # --------------------------------------------------------
    # DEFAULT FONT
    # --------------------------------------------------------

    normal_style = document.styles["Normal"]

    normal_style.font.name = "Arial"
    normal_style.font.size = Pt(10.5)


    # --------------------------------------------------------
    # TITLE
    # --------------------------------------------------------

    title = document.add_paragraph()

    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    title_run = title.add_run(
        data.get(
            "title",
            "AI Research Report"
        )
    )

    title_run.bold = True
    title_run.font.size = Pt(22)


    subtitle_text = data.get("subtitle")

    if subtitle_text:

        subtitle = document.add_paragraph()

        subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER

        run = subtitle.add_run(
            subtitle_text
        )

        run.italic = True
        run.font.size = Pt(11)


    # --------------------------------------------------------
    # SECTIONS
    # --------------------------------------------------------

    for section_data in data.get(
        "sections",
        []
    ):

        heading = section_data.get(
            "heading",
            ""
        )

        if heading:

            document.add_heading(
                heading,
                level=1
            )


        for paragraph_text in section_data.get(
            "paragraphs",
            []
        ):

            paragraph = document.add_paragraph(
                paragraph_text
            )

            paragraph.paragraph_format.space_after = Pt(8)


        for bullet in section_data.get(
            "bullets",
            []
        ):

            document.add_paragraph(
                bullet,
                style="List Bullet"
            )


    # --------------------------------------------------------
    # TABLE
    # --------------------------------------------------------

    table_data = data.get(
        "table",
        {}
    )

    headers = table_data.get(
        "headers",
        []
    )

    rows = table_data.get(
        "rows",
        []
    )

    if headers and rows:

        document.add_heading(
            "Key Information",
            level=1
        )

        table = document.add_table(
            rows=1,
            cols=len(headers)
        )

        table.style = "Table Grid"

        header_cells = table.rows[0].cells

        for index, header in enumerate(headers):

            header_cells[index].text = str(header)

            for run in header_cells[index].paragraphs[0].runs:
                run.bold = True


        for row_data in rows:

            cells = table.add_row().cells

            for index in range(len(headers)):

                value = ""

                if index < len(row_data):
                    value = row_data[index]

                cells[index].text = str(value)


    # --------------------------------------------------------
    # CONCLUSION
    # --------------------------------------------------------

    conclusion = data.get(
        "conclusion"
    )

    if conclusion:

        document.add_heading(
            "Conclusion",
            level=1
        )

        document.add_paragraph(
            conclusion
        )


    # --------------------------------------------------------
    # SOURCES
    # --------------------------------------------------------

    sources = data.get(
        "sources",
        []
    )

    if sources:

        document.add_heading(
            "Sources",
            level=1
        )

        for number, source in enumerate(
            sources,
            start=1
        ):

            name = source.get(
                "name",
                f"Source {number}"
            )

            url = source.get(
                "url",
                ""
            )

            paragraph = document.add_paragraph()

            run = paragraph.add_run(
                f"{number}. {name}"
            )

            run.bold = True

            if url:

                paragraph.add_run(
                    f"\n{url}"
                )


    document.save(filename)


# ============================================================
# CREATE PROFESSIONAL EXCEL
# ============================================================

def create_excel(data, filename):

    workbook = Workbook()

    sheet = workbook.active

    sheet_name = data.get(
        "sheet_name",
        "Research"
    )

    # Excel limits sheet names to 31 characters
    sheet.title = sheet_name[:31]


    headers = data.get(
        "headers",
        []
    )

    rows = data.get(
        "rows",
        []
    )


    # --------------------------------------------------------
    # TITLE
    # --------------------------------------------------------

    title = data.get(
        "title",
        "AI Research"
    )

    total_columns = max(
        len(headers),
        1
    )

    sheet.merge_cells(
        start_row=1,
        start_column=1,
        end_row=1,
        end_column=total_columns
    )

    title_cell = sheet.cell(
        row=1,
        column=1
    )

    title_cell.value = title

    title_cell.font = Font(
        bold=True,
        size=16
    )

    title_cell.alignment = Alignment(
        horizontal="center",
        vertical="center"
    )

    sheet.row_dimensions[1].height = 28


    # --------------------------------------------------------
    # HEADERS
    # --------------------------------------------------------

    header_row = 3

    for column_number, header in enumerate(
        headers,
        start=1
    ):

        cell = sheet.cell(
            row=header_row,
            column=column_number
        )

        cell.value = header

        cell.font = Font(
            bold=True
        )

        cell.fill = PatternFill(
            fill_type="solid",
            fgColor="D9EAF7"
        )

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True
        )


    # --------------------------------------------------------
    # DATA
    # --------------------------------------------------------

    for row_number, row_data in enumerate(
        rows,
        start=header_row + 1
    ):

        for column_number in range(
            1,
            len(headers) + 1
        ):

            value = ""

            if column_number - 1 < len(row_data):
                value = row_data[column_number - 1]

            cell = sheet.cell(
                row=row_number,
                column=column_number
            )

            cell.value = value

            cell.alignment = Alignment(
                vertical="top",
                wrap_text=True
            )


    # --------------------------------------------------------
    # COLUMN WIDTHS
    # --------------------------------------------------------

    for column_number in range(
        1,
        len(headers) + 1
    ):

        max_length = 0

        column_letter = get_column_letter(
            column_number
        )

        for cell in sheet[column_letter]:

            if cell.value is not None:

                value_length = len(
                    str(cell.value)
                )

                max_length = max(
                    max_length,
                    value_length
                )

        sheet.column_dimensions[
            column_letter
        ].width = min(
            max(max_length + 3, 15),
            45
        )


    # --------------------------------------------------------
    # FREEZE HEADER
    # --------------------------------------------------------

    sheet.freeze_panes = "A4"


    # --------------------------------------------------------
    # FILTER
    # --------------------------------------------------------

    if headers:

        last_column = get_column_letter(
            len(headers)
        )

        last_row = max(
            sheet.max_row,
            header_row
        )

        sheet.auto_filter.ref = (
            f"A{header_row}:"
            f"{last_column}{last_row}"
        )


    # --------------------------------------------------------
    # NOTES
    # --------------------------------------------------------

    notes = data.get(
        "notes",
        ""
    )

    if notes:

        notes_row = sheet.max_row + 2

        sheet.cell(
            row=notes_row,
            column=1,
            value="Notes"
        ).font = Font(
            bold=True
        )

        sheet.cell(
            row=notes_row + 1,
            column=1,
            value=notes
        )


    # --------------------------------------------------------
    # SOURCES SHEET
    # --------------------------------------------------------

    sources = data.get(
        "sources",
        []
    )

    if sources:

        source_sheet = workbook.create_sheet(
            "Sources"
        )

        source_sheet.append([
            "No.",
            "Source",
            "URL"
        ])

        for cell in source_sheet[1]:

            cell.font = Font(
                bold=True
            )

            cell.fill = PatternFill(
                fill_type="solid",
                fgColor="D9EAF7"
            )


        for number, source in enumerate(
            sources,
            start=1
        ):

            source_sheet.append([
                number,
                source.get("name", ""),
                source.get("url", ""),
            ])


        source_sheet.column_dimensions[
            "A"
        ].width = 8

        source_sheet.column_dimensions[
            "B"
        ].width = 40

        source_sheet.column_dimensions[
            "C"
        ].width = 70


        for row in source_sheet.iter_rows():

            for cell in row:

                cell.alignment = Alignment(
                    vertical="top",
                    wrap_text=True
                )


    workbook.save(filename)


# ============================================================
# DISPLAY NORMAL ANSWER
# ============================================================

def display_answer(data):

    title = data.get(
        "title",
        ""
    )

    answer = data.get(
        "answer",
        ""
    )

    key_points = data.get(
        "key_points",
        []
    )

    sources = data.get(
        "sources",
        []
    )


    if title:

        print("\n" + title)
        print("=" * len(title))


    if answer:

        print("\n" + answer)


    if key_points:

        print("\nKey Points:")

        for point in key_points:
            print(f"• {point}")


    if sources:

        print("\nSources:")

        for number, source in enumerate(
            sources,
            start=1
        ):

            print(
                f"{number}. "
                f"{source.get('name', '')}"
            )

            print(
                f"   {source.get('url', '')}"
            )


# ============================================================
# MAIN PROGRAM
# ============================================================

def main():

    print("\n" + "=" * 55)
    print("       AI RESEARCH & DOCUMENT ASSISTANT")
    print("=" * 55)

    print("""
You can ask things like:

Create a professional PDF about Buxar, Bihar

Create a Word document about FastAPI

Create an Excel comparison of Claude, Gemini and GPT

Research the latest developments in Agentic AI

Explain RAG in simple language

Type 'exit' to stop.
""")


    while True:

        user_request = input(
            "\nYou: "
        ).strip()


        if user_request.lower() == "exit":

            print("\nGoodbye 👋")
            break


        if not user_request:
            continue


        try:

            # ------------------------------------------------
            # 1. Detect output type
            # ------------------------------------------------

            output_type = detect_output_type(
                user_request
            )

            print(
                f"\n📌 Request type: {output_type}"
            )


            # ------------------------------------------------
            # 2. Search internet
            # ------------------------------------------------

            search_query = create_search_query(
                user_request
            )

            print(
                f"🔎 Searching: {search_query}"
            )

            search_results = search_web(
                search_query
            )


            if search_results:

                print(
                    f"✅ Found "
                    f"{len(search_results)} "
                    f"web results."
                )

            else:

                print(
                    "⚠️ No web results found."
                )


            web_text = format_search_results(
                search_results
            )


            # ------------------------------------------------
            # 3. Claude generates structured JSON
            # ------------------------------------------------

            print(
                "🧠 Claude is researching "
                "and organizing the content..."
            )

            raw_response = ask_claude(
                user_request,
                web_text,
                output_type
            )


            # ------------------------------------------------
            # 4. Parse JSON
            # ------------------------------------------------

            data = parse_json(
                raw_response
            )


            # ------------------------------------------------
            # 5. Create requested output
            # ------------------------------------------------

            if output_type == "pdf":

                filename = create_filename(
                    data.get(
                        "title",
                        "AI Research Report"
                    ),
                    "pdf"
                )

                print(
                    "📄 Creating professional PDF..."
                )

                create_pdf(
                    data,
                    filename
                )

                print(
                    f"\n✅ PDF created successfully!"
                )

                print(
                    f"📁 {filename}"
                )


            elif output_type == "docx":

                filename = create_filename(
                    data.get(
                        "title",
                        "AI Research Report"
                    ),
                    "docx"
                )

                print(
                    "📝 Creating professional "
                    "Word document..."
                )

                create_docx(
                    data,
                    filename
                )

                print(
                    "\n✅ Word document "
                    "created successfully!"
                )

                print(
                    f"📁 {filename}"
                )


            elif output_type == "excel":

                filename = create_filename(
                    data.get(
                        "title",
                        "AI Research"
                    ),
                    "xlsx"
                )

                print(
                    "📊 Creating professional "
                    "Excel spreadsheet..."
                )

                create_excel(
                    data,
                    filename
                )

                print(
                    "\n✅ Excel spreadsheet "
                    "created successfully!"
                )

                print(
                    f"📁 {filename}"
                )


            else:

                display_answer(
                    data
                )


        except requests.RequestException as error:

            print(
                "\n❌ Web search failed:"
            )

            print(error)


        except json.JSONDecodeError:

            print(
                "\n❌ Could not understand "
                "Claude's structured response."
            )

            print(
                "Try the request again."
            )


        except Exception as error:

            print(
                "\n❌ Something went wrong:"
            )

            print(error)


# ============================================================
# START
# ============================================================

if __name__ == "__main__":
    main()