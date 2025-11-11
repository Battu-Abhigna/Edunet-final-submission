from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

# File path
output_path = "Final_Project_Presentation_before_Industry_Experts.pptx"

# Create presentation
prs = Presentation()

# Helper to add a title slide
def add_title_slide(title, subtitle):
    slide_layout = prs.slide_layouts[0]  # Title slide layout
    slide = prs.slides.add_slide(slide_layout)
    title_tf = slide.shapes.title
    subtitle_tf = slide.placeholders[1]
    title_tf.text = title
    subtitle_tf.text = subtitle

# Helper to add a content slide with bullet points
def add_content_slide(title, bullets):
    slide_layout = prs.slide_layouts[1]  # Title and Content
    slide = prs.slides.add_slide(slide_layout)
    slide.shapes.title.text = title
    body = slide.shapes.placeholders[1].text_frame
    body.clear()
    for i, b in enumerate(bullets):
        if i == 0:
            p = body.paragraphs[0]
            p.text = b
        else:
            p = body.add_paragraph()
            p.text = b
        p.level = 0

# Title slide (placeholders you can edit)
project_title = "Final Project Presentation"
subtitle = "Before Industry Experts\\n(Project Title: <Your Project Title>)\\nTeam: <Your Names> | Mentor: <Mentor Name>"
add_title_slide(project_title, subtitle)

# Slide: Technologies Used
add_content_slide("Technologies Used", [
    "• Python, JavaScript",
    "• Flask / Django, React (as applicable)",
    "• MySQL / SQLite / MongoDB",
    "• Git, GitHub, VS Code",
    "• (If cybersecurity) Wireshark, Nmap, Burp Suite"
])

# Slide: Mentor Suggestion Incorporated
add_content_slide("Mentor Suggestion Incorporated", [
    "Incorporated mentor feedback to improve design and functionality.",
    "Implemented additional validation and testing as suggested.",
    "Refined UI for better usability and clarity.",
    "Updated documentation and added detailed README."
])

# Slide: Results and Conclusion
add_content_slide("Results and Conclusion", [
    "Results:",
    "- System successfully developed and tested against objectives.",
    "- Demonstrated expected performance, accuracy, and stability.",
    "Conclusion:",
    "- Project meets primary goals and offers a practical solution.",
    "- Future work: scale features, integrate advanced analytics or automation."
])

# Slide: Improvisations Done By Me
add_content_slide("Improvisations Done By Me", [
    "Improved performance by optimizing core algorithms.",
    "Enhanced user interface for intuitive navigation.",
    "Added extra features based on mentor and stakeholder feedback.",
    "Performed additional testing and fixed edge-case bugs."
])

# Slide: Thank You / Contact
add_content_slide("Thank You", [
    "Thank you for your time and feedback.",
    "Contact: <Your Email> | GitHub: <Your Repo URL>"
])

# Save presentation
prs.save(output_path)
print("Saved PPTX to", output_path)
