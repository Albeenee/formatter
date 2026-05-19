DOCX -> Mailchimp HTML formatter

This project converts a Word document of article bullets into Mailchimp-ready HTML rows,
using the exact nested row structure extracted from your Mailchimp template.

Expected Word format per article:
1. First paragraph: `dd/mm` followed by the article title (title usually in bold).
2. Second paragraph: hyperlink (journal/source name) followed by the summary text.

Run all rows from DOCX:

```bash
/home/albanevigier/Documents/formatting/.venv/bin/python main.py --input src.docx --output mailchimp_rows.html
```

Run one real row only (first article from DOCX):

```bash
/home/albanevigier/Documents/formatting/.venv/bin/python main.py --input src.docx --single-row --output first_row_from_src_exact.html
```

Generate one dummy row only (exact template markup, dummy text/link/date):

```bash
/home/albanevigier/Documents/formatting/.venv/bin/python main.py --dummy-one-row --output mailchimp_dummy_template.html
```

Print HTML directly in terminal (quick copy/paste):

```bash
/home/albanevigier/Documents/formatting/.venv/bin/python main.py --input src.docx --single-row --stdout
```

Output:
- `mailchimp_rows.html`: table fragment ready to paste into a Mailchimp HTML block.

Easy Linux clipboard copy (optional):

```bash
cat mailchimp_rows.html | xclip -selection clipboard
```

Then paste into Mailchimp's HTML/code block editor.
