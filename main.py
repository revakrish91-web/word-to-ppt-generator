from parser import parse_docx
from ppt_builder import create_ppt

slides_data = parse_docx("input/sample.docx")

create_ppt(slides_data, "output.pptx")

print("DOCX converted to PPT successfully!")
