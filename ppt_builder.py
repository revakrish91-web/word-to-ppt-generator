from pptx import Presentation

def create_ppt(slides_data, output_file):

    ppt = Presentation()

    for slide_data in slides_data:

        print(slide_data["title"])
        print(slide_data["content"])

        slide_layout = ppt.slide_layouts[1]

        slide = ppt.slides.add_slide(slide_layout)

        slide.shapes.title.text = slide_data["title"]
        
        
        content_box = slide.placeholders[1]

        text_frame = content_box.text_frame

        text_frame.clear()

        for item in slide_data["content"]:

            p = text_frame.add_paragraph()

            p.text = item

            p.level = 0
        if slide_data["images"]:
 
            slide.shapes.add_picture(
                slide_data["images"][0],
                400,
                100
            )
 

    ppt.save(output_file)
