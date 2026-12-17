from docx import Document
from docx.oxml.ns import qn
from pathlib import Path

def parse_docx(file_path):

    doc = Document(file_path)

    slides_data = []
    current_slide = None

    image_folder = Path("images")
    image_folder.mkdir(exist_ok=True)

    image_count = 0

    for para in doc.paragraphs:

        text = para.text.strip()

        if text.startswith("Slide "):

            current_slide = {
                "slide": text,
                "title": "",
                "content": [],
                "images": []
            }

            slides_data.append(current_slide)
            continue

        if current_slide is None:
            continue

        if text:

            if not current_slide["title"]:
                current_slide["title"] = text

            else:
                current_slide["content"].append(text)

        images = para._p.xpath(".//a:blip")

        for image in images:

            image_id = image.get(qn("r:embed"))

            if image_id:

                image_part = doc.part.related_parts[image_id]

                image_count += 1

                extension = image_part.partname.ext

                filename = f"image_{image_count}.{extension}"

                image_path = image_folder / filename

                with open(image_path, "wb") as f:
                    f.write(image_part.blob)

                current_slide["images"].append(
                    str(image_path)
                )

    return slides_data
