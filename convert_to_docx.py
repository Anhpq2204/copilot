import re
from bs4 import BeautifulSoup
from docx import Document

# =========================
# CONFIG
# =========================
input_md = "sample.md"
output_docx = "output.docx"

# =========================
# READ FILE
# =========================
with open(input_md, "r", encoding="utf-8") as f:
    content = f.read()

# =========================
# REMOVE IMAGES
# =========================
content = re.sub(r'!\[.*?\]\(.*?\)', '', content)
content = re.sub(r'<img[^>]*>', '', content)

# =========================
# PROCESS DETAILS
# =========================
def convert_details(text):
    def repl(match):
        title = match.group(1).strip()
        body = match.group(2).strip()
        return f"\n▶ {title}\n{body}\n"

    text = re.sub(
        r'<summary>(.*?)</summary>\s*(.*?)\s*</details>',
        repl,
        text,
        flags=re.DOTALL
    )

    text = re.sub(r'</?details>', '', text)
    return text

content = convert_details(content)

# =========================
# PROCESS TEXT_IMAGE BLOCKS
# =========================
def parse_text_image(text):
    lines = text.split("\n")

    result = []
    current = None

    for line in lines:
        line = line.strip()
        if not line:
            continue

        if line == "text_image":
            if current:
                result.append(("text_image", current))
            current = []
        else:
            if current is not None:
                current.append(line)
            else:
                result.append(("text", line))

    if current:
        result.append(("text_image", current))

    return result

# =========================
# SPLIT TABLE BUT KEEP ORDER
# =========================
doc = Document()

parts = re.split(r'(<table.*?>.*?</table>)', content, flags=re.DOTALL)

for part in parts:

    # =========================
    # CASE TABLE
    # =========================
    if part.strip().startswith("<table"):

        soup = BeautifulSoup(part, "html.parser")
        table = soup.find("table")

        rows = table.find_all("tr")
        if not rows:
            continue

        max_cols = max(len(r.find_all("td")) for r in rows)

        word_table = doc.add_table(rows=len(rows), cols=max_cols)
        word_table.style = "Table Grid"

        for i, row in enumerate(rows):
            cols = row.find_all("td")

            j = 0
            for col in cols:
                text = col.get_text(strip=True)

                colspan = col.get("colspan")

                if colspan:
                    colspan = int(colspan)

                    word_table.cell(i, j).text = text

                    for k in range(1, colspan):
                        if j + k < max_cols:
                            word_table.cell(i, j).merge(
                                word_table.cell(i, j + k)
                            )

                    j += colspan
                else:
                    word_table.cell(i, j).text = text
                    j += 1

        doc.add_paragraph("")

    # =========================
    # CASE TEXT
    # =========================
    else:
        blocks = parse_text_image(part)

        for btype, data in blocks:

            # =========================
            # TEXT_IMAGE GROUP
            # =========================
            if btype == "text_image":

                doc.add_heading("text_image", level=2)

                for item in data:
                    doc.add_paragraph("• " + item)

                doc.add_paragraph("")

            # =========================
            # NORMAL TEXT LINE
            # =========================
            else:
                line = data.strip()

                if not line:
                    continue

                if line.startswith("# "):
                    doc.add_heading(line[2:], level=1)

                elif line.startswith("## "):
                    doc.add_heading(line[3:], level=2)

                elif line.startswith("### "):
                    doc.add_heading(line[4:], level=3)

                elif line.startswith("▶ "):
                    doc.add_heading(line[2:], level=2)

                elif line.startswith("---"):
                    continue

                else:
                    doc.add_paragraph(line)

# =========================
# SAVE DOCX
# =========================
doc.save(output_docx)

print("✔ DONE:", output_docx)