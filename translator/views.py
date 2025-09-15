from django.shortcuts import render
from django.http import JsonResponse, HttpResponse
from googletrans import Translator
from docx import Document
from docx.shared import Pt
from bs4 import BeautifulSoup
import io

translator = Translator()

def index(request):
    return render(request, "translator/index.html")

def translate_text(request):
    if request.method == "POST":
        content = request.POST.get("content", "")
        soup = BeautifulSoup(content, "html.parser")  # rich text (HTML)
        plain_text = soup.get_text()

        translated = translator.translate(plain_text, src="en", dest="hi").text
        
        # Reinsert translated text but keep formatting structure
        # (basic approach: replace text nodes with Hindi translation)
        for tag in soup.find_all(text=True):
            if tag.strip():
                tag.replace_with(translator.translate(tag, src="en", dest="hi").text)

        return JsonResponse({"translated_html": str(soup)})

def download_docx(request):
    if request.method == "POST":
        translated_html = request.POST.get("translated_content", "")
        soup = BeautifulSoup(translated_html, "html.parser")

        document = Document()

        def add_html_element(parent, element):
            if element.name == "p":
                p = document.add_paragraph()
                for child in element.children:
                    if child.name is None:  # plain text
                        p.add_run(child)
                    elif child.name == "b":
                        run = p.add_run(child.get_text())
                        run.bold = True
                    elif child.name == "i":
                        run = p.add_run(child.get_text())
                        run.italic = True
                    elif child.name == "u":
                        run = p.add_run(child.get_text())
                        run.underline = True
                    elif child.name == "span":
                        run = p.add_run(child.get_text())
                        # could map CSS styles here (e.g. color, size)
            elif element.name in ["h1", "h2", "h3"]:
                level = int(element.name[1])
                document.add_heading(element.get_text(), level=level)
            elif element.name == "ul":
                for li in element.find_all("li", recursive=False):
                    p = document.add_paragraph(li.get_text(), style="List Bullet")
            elif element.name == "ol":
                for li in element.find_all("li", recursive=False):
                    p = document.add_paragraph(li.get_text(), style="List Number")
            elif element.name == "table":
                rows = element.find_all("tr")
                if rows:
                    table = document.add_table(rows=len(rows), cols=len(rows[0].find_all(["td", "th"])))
                    for i, row in enumerate(rows):
                        cells = row.find_all(["td", "th"])
                        for j, cell in enumerate(cells):
                            table.cell(i, j).text = cell.get_text()

        for tag in soup.find_all(["p", "h1", "h2", "h3", "ul", "ol", "table"], recursive=False):
            add_html_element(document, tag)

        buffer = io.BytesIO()
        document.save(buffer)
        buffer.seek(0)

        response = HttpResponse(
            buffer.getvalue(),
            content_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
        response["Content-Disposition"] = 'attachment; filename="translated.docx"'
        return response

