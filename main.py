from __future__ import annotations

import argparse
import html
import re
import sys  # Added to resolve bundled file asset paths
from dataclasses import dataclass
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

try:
    from gooey import Gooey, GooeyParser

    HAS_GOOEY = True
except ImportError:
    # Fallback to CLI mode when Gooey/wxPython is unavailable.
    HAS_GOOEY = False

    def Gooey(*_args, **_kwargs):
        def decorator(func):
            return func

        return decorator

    GooeyParser = argparse.ArgumentParser


def _prompt_paths_with_zenity() -> tuple[str, str] | None:
    """GUI fallback using zenity (GTK dialogs, available on most Linux desktops)."""
    import shutil
    import subprocess

    if not shutil.which("zenity"):
        return None

    result = subprocess.run(
        [
            "zenity",
            "--file-selection",
            "--title=Sélectionner le fichier Word",
            "--file-filter=Word documents | *.docx",
            "--file-filter=All files | *",
        ],
        capture_output=True,
        text=True,
    )
    input_path = result.stdout.strip()
    if not input_path:
        return None

    result = subprocess.run(
        [
            "zenity",
            "--file-selection",
            "--save",
            "--confirm-overwrite",
            "--title=Enregistrer le fichier HTML",
            "--filename=newsletter_output.html",
            "--file-filter=HTML files | *.html",
            "--file-filter=All files | *",
        ],
        capture_output=True,
        text=True,
    )
    output_path = result.stdout.strip()
    if not output_path:
        return None

    # Ensure .html extension
    if not output_path.endswith(".html"):
        output_path += ".html"

    return input_path, output_path


DATE_AND_TITLE_RE = re.compile(r"^\s*[\-\*\u2022]?\s*(\d{2}/\d{2})\s+(.+)$")

SECTION_BLOCK_TEMPLATE = """<tr><td style=\"background-color:transparent;padding-top:40px;padding-bottom:40px;padding-right:200px;padding-left:200px;border:0;border-radius:0\" valign=\"top\" class=\"mceDividerBlockContainer\" id=\"b7545\"><table align=\"center\" border=\"0\" cellpadding=\"0\" cellspacing=\"0\" width=\"100%\" style=\"background-color:transparent;width:100%\" role=\"presentation\" class=\"mceDividerContainer\" data-block-id=\"7545\"><tbody><tr><td style=\"min-width:100%;border-top-width:1px;border-top-style:solid;border-top-color:#000000;line-height:0;font-size:0\" valign=\"top\" class=\"mceDividerBlock\"></td></tr></tbody></table></td></tr>
<tr><td style=\"padding-top:0;padding-bottom:0;padding-right:0;padding-left:0\" valign=\"top\" class=\"mceGutterContainer\" id=\"gutterContainerId-7543\"><table border=\"0\" cellpadding=\"0\" cellspacing=\"0\" width=\"100%\" style=\"border-collapse:separate\" role=\"presentation\"><tbody><tr><td style=\"padding-top:0;padding-bottom:0;padding-right:0;padding-left:0;border:0;border-radius:0\" valign=\"top\" id=\"b7543\"><table width=\"100%\" style=\"border:0;background-color:transparent;border-radius:0;border-collapse:separate\"><tbody><tr><td style=\"padding-left:50px;padding-right:24px;padding-top:0;padding-bottom:20px\" class=\"mceTextBlockContainer\"><div data-block-id=\"7543\" class=\"mceText\" id=\"d7543\" style=\"width:100%\"><h1 style=\"text-align: center;\" class=\"last-child\"><span style=\"color:#ffffff;\"><span style=\"background-color: #ff4015\">rubrique</span></span></h1></div></td></tr></tbody></table></td></tr></tbody></table></td></tr>"""


@dataclass
class LinkInfo:
    text: str
    url: str


@dataclass
class Article:
    rubrique: str
    date: str
    title: str
    journal: str
    url: str
    summary: str


def normalize_ws(value: str) -> str:
    return " ".join(value.split())


def strip_separators(value: str) -> str:
    return re.sub(r"^[\s,;:|\-\u00a0]+", "", value).strip()


def clean_title(value: str, date: str) -> str:
    text = normalize_ws(value)
    text = re.sub(rf"^{re.escape(date)}\s*", "", text).strip()
    text = re.sub(r",\s*,+", ",", text)
    text = re.sub(r"\s+,", ",", text)
    text = re.sub(r",\s*$", "", text)
    return text.strip()


def normalize_rubrique_display(text: str) -> str:
    cleaned = normalize_ws(text).strip(" ,;:|-\u00a0")
    if not cleaned:
        return ""
    return cleaned[:1].upper() + cleaned[1:]


def detect_rubrique_line(text: str) -> str | None:
    cleaned = normalize_ws(text)
    if not cleaned.endswith(":"):
        return None

    label = normalize_rubrique_display(cleaned[:-1])
    if not label:
        return None
    if len(label) > 70:
        return None
    return label


def remove_rubrique_prefix(value: str, rubrique: str) -> str:
    text = normalize_ws(value)
    if not rubrique:
        return text
    pattern = rf"^\s*{re.escape(rubrique)}\s*[,;:|\-\u00a0]*"
    return strip_separators(re.sub(pattern, "", text, flags=re.IGNORECASE))


def normalize_journal_name(value: str) -> str:
    text = normalize_ws(value).strip(" ,;:|-\u00a0")
    if not text:
        return ""

    def cap_piece(piece: str) -> str:
        return piece[:1].upper() + piece[1:] if piece else piece

    return " ".join(
        "-".join(cap_piece(p) for p in word.split("-")) for word in text.split(" ")
    )


def extract_hyperlinks(paragraph) -> list[LinkInfo]:
    links: list[LinkInfo] = []
    rels = paragraph.part.rels

    for child in paragraph._p:
        if child.tag != qn("w:hyperlink"):
            continue

        rel_id = child.get(qn("r:id"))
        if not rel_id or rel_id not in rels:
            continue

        text_parts = [
            node.text
            for node in child.findall(".//w:t", paragraph._p.nsmap)
            if node.text
        ]
        link_text = normalize_ws("".join(text_parts))
        url = rels[rel_id].target_ref
        links.append(LinkInfo(text=link_text, url=url))

    return links


def extract_bold_text(paragraph) -> str:
    bold_segments = [run.text for run in paragraph.runs if run.bold and run.text]
    return normalize_ws("".join(bold_segments))


def parse_articles(input_path: Path) -> list[Article]:
    document = Document(input_path)
    paragraphs = [p for p in document.paragraphs if normalize_ws(p.text)]
    articles: list[Article] = []
    current_rubrique = "Restauration collective"

    for paragraph in paragraphs:
        text = normalize_ws(paragraph.text)

        rubrique_line = detect_rubrique_line(text)
        if rubrique_line:
            current_rubrique = rubrique_line
            continue

        match = DATE_AND_TITLE_RE.match(text)
        if not match:
            continue

        date = match.group(1)
        title = extract_bold_text(paragraph)
        if title:
            title = clean_title(title, date)
        if not title:
            title = clean_title(match.group(2).split(",", 1)[0], date)

        links = extract_hyperlinks(paragraph)
        url = links[0].url if links else ""
        journal = normalize_journal_name(links[0].text) if links else ""

        rest = re.sub(rf"^\s*{re.escape(date)}\s*", "", text).strip()
        if title:
            rest = re.sub(
                rf"^\s*{re.escape(title)}\s*[,;:|\-\u00a0]*",
                "",
                rest,
                count=1,
                flags=re.IGNORECASE,
            )

        rubrique = current_rubrique
        rest = remove_rubrique_prefix(rest, rubrique)
        if journal:
            rest = re.sub(
                rf"^\s*{re.escape(journal)}\s*[,;:|\-\u00a0]*",
                "",
                rest,
                count=1,
                flags=re.IGNORECASE,
            )

        summary = strip_separators(rest)
        title = clean_title(remove_rubrique_prefix(title, rubrique), date)

        articles.append(
            Article(
                rubrique=rubrique,
                date=date,
                title=title,
                journal=journal,
                url=url,
                summary=summary,
            )
        )

    return articles


def _extract_enclosing_tr(template_html: str, marker: str) -> str:
    marker_pos = template_html.find(marker)
    if marker_pos == -1:
        raise SystemExit(f"Marker not found in template: {marker}")

    row_start = template_html.rfind("<tr", 0, marker_pos)
    if row_start == -1:
        raise SystemExit(f"Could not locate enclosing <tr> for marker: {marker}")

    token_re = re.compile(r"<tr\b[^>]*>|</tr>", flags=re.IGNORECASE)
    depth = 0
    for token in token_re.finditer(template_html, row_start):
        token_text = token.group(0).lower()
        if token_text.startswith("<tr"):
            depth += 1
        else:
            depth -= 1
            if depth == 0:
                return template_html[row_start : token.end()]

    raise SystemExit(f"Could not close enclosing <tr> for marker: {marker}")


def collect_template_parts(template_html: str) -> tuple[str, str]:
    rubrique_row = _extract_enclosing_tr(template_html, 'id="gutterContainerId-7543"')

    try:
        divider_row = _extract_enclosing_tr(template_html, 'id="b7545"')
        section_template = f"{divider_row}\n{rubrique_row}"
    except SystemExit:
        section_template = rubrique_row

    try:
        article_template = _extract_enclosing_tr(
            template_html, 'id="gutterContainerId-8095"'
        )
    except SystemExit:
        article_template = _extract_enclosing_tr(
            template_html, 'id="gutterContainerId-8102"'
        )

    return section_template, article_template


def inject_section_content(section_template: str, rubrique: str) -> str:
    return section_template.replace("rubrique", html.escape(rubrique), 1)


def inject_article_content(article_template: str, article: Article) -> str:
    row = article_template
    row = row.replace("link_article", html.escape(article.url, quote=True), 1)
    row = row.replace(">title<", f">{html.escape(article.title)}<", 1)
    row = row.replace(">text<", f">{html.escape(article.summary)}<", 1)
    row = row.replace(">journal<", f">{html.escape(article.journal)}<", 1)
    row = row.replace("date_article", html.escape(article.date), 1)
    row = row.replace("11/05", html.escape(article.date), 1)
    row = row.replace("05/05", html.escape(article.date), 1)
    return row


def render_grouped_rows(
    articles: list[Article],
    section_template: str,
    article_template: str,
) -> str:
    rendered_parts: list[str] = []
    last_rubrique = ""

    for article in articles:
        if article.rubrique != last_rubrique:
            rendered_parts.append(
                inject_section_content(section_template, article.rubrique)
            )
            last_rubrique = article.rubrique
        rendered_parts.append(inject_article_content(article_template, article))

    return "\n".join(rendered_parts)


def inject_rows_into_full_template(
    template_html: str,
    rows_html: str,
    start_marker: str,
    end_marker: str,
) -> str:
    body_start_pos = template_html.find('<table id="root"')
    if body_start_pos == -1:
        body_start_pos = 0

    start_marker_pos = template_html.find(start_marker, body_start_pos)
    if start_marker_pos == -1:
        raise SystemExit(f"Start marker not found in template: {start_marker}")

    start_row_pos = template_html.rfind("<tr", 0, start_marker_pos)
    if start_row_pos == -1:
        raise SystemExit("Could not locate row start before start marker.")

    divider_pos = template_html.rfind('id="b7545"', 0, start_row_pos)
    if divider_pos != -1:
        divider_row_pos = template_html.rfind("<tr", 0, divider_pos)
        divider_row_close = template_html.find("</tr>", divider_pos)
        if (
            divider_row_pos != -1
            and divider_row_close != -1
            and divider_row_close < start_row_pos
        ):
            start_row_pos = divider_row_pos

    end_marker_pos = template_html.find(end_marker, start_marker_pos)
    if end_marker_pos == -1:
        raise SystemExit(f"End marker not found in template: {end_marker}")

    end_tag_start = template_html.rfind("<", 0, end_marker_pos)
    if end_tag_start == -1 or end_tag_start <= start_row_pos:
        raise SystemExit("Could not locate opening tag for end marker.")

    return template_html[:start_row_pos] + rows_html + template_html[end_tag_start:]


# Helper function to reliably get file assets when packed as a macOS app
def resource_path(relative_path: str) -> Path:
    if hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS) / relative_path
    return Path(__file__).parent / relative_path


@Gooey(program_name="Docx to HTML Converter", default_size=(600, 450))
def main() -> None:
    if not HAS_GOOEY and len(sys.argv) == 1:
        selected = _prompt_paths_with_zenity()
        if not selected:
            return
        # Simulate CLI args so argparse path remains unchanged.
        sys.argv.extend([selected[0], selected[1]])

    parser = GooeyParser(description="Convert your Word documents to HTML instantly.")

    # Input file widget
    input_kwargs = {
        "help": "Select the .docx file you want to convert",
    }
    if GooeyParser is not argparse.ArgumentParser:
        input_kwargs["widget"] = "FileChooser"
    parser.add_argument("input", **input_kwargs)

    # Cleaned up Output Destination file widget (Solves where the file goes!)
    output_kwargs = {
        "help": "Where would you like to save the finished HTML file?",
        "default": str(Path.home() / "Desktop" / "newsletter_output.html"),
    }
    if GooeyParser is not argparse.ArgumentParser:
        output_kwargs["widget"] = "FileSaver"
    parser.add_argument("output", **output_kwargs)

    args = parser.parse_args()

    input_path = Path(args.input)
    if not input_path.exists():
        raise SystemExit(f"Input file does not exist: {input_path}")

    articles = parse_articles(input_path)
    if not articles:
        raise SystemExit("No article rows were detected. Check your document format.")

    # Safely locate template.html using our compiler-friendly absolute path resolver
    full_template_path = resource_path("template.html")
    if not full_template_path.exists():
        raise SystemExit(
            f"Full template file does not exist at expected location: {full_template_path}"
        )

    full_template_html = full_template_path.read_text(encoding="utf-8")

    section_template, article_template = collect_template_parts(full_template_html)

    rendered = render_grouped_rows(articles, section_template, article_template)

    # Restored hardcoded fallback strings to ensure core injection matches your specific template markers
    start_marker = 'id="gutterContainerId-7543"'
    end_marker = 'id="canspamBarWrapper"'

    full_mail = inject_rows_into_full_template(
        template_html=full_template_html,
        rows_html=rendered,
        start_marker=start_marker,
        end_marker=end_marker,
    )

    # Save directly to the path provided via the window application input
    full_output_path = Path(args.output)
    full_output_path.write_text(full_mail, encoding="utf-8")
    print(f"🎉 Success! Generated full mail HTML in:\n{full_output_path}")


if __name__ == "__main__":
    main()
