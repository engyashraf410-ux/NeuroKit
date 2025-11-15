from pptx import Presentation
from pptx.util import Inches
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

prs = Presentation()

# Slide 1: Title Slide
slide = prs.slides.add_slide(prs.slide_layouts[0])
title = slide.shapes.title
title.text = "3D ECG Promo"
subtitle = slide.placeholders[1]
subtitle.text = "Revolutionizing Cardiac Analysis with NeuroKit"

# Slide 2: Introduction to ECG
slide = prs.slides.add_slide(prs.slide_layouts[1])
title = slide.shapes.title
title.text = "What is ECG?"
content = slide.placeholders[1]
content.text = "Electrocardiogram (ECG) is a test that measures the electrical activity of the heart. Traditional ECG provides a 2D view of voltage over time, showing the heart's rhythm and detecting abnormalities."

# Slide 3: 3D ECG Concept
slide = prs.slides.add_slide(prs.slide_layouts[1])
title = slide.shapes.title
title.text = "Introducing 3D ECG"
content = slide.placeholders[1]
content.text = "3D ECG enhances traditional ECG by adding a spatial dimension. It visualizes the heart's electrical propagation in three-dimensional space, offering deeper insights into cardiac function, complex arrhythmias, and spatial patterns of heart activity."
# Add visual element: a cube to represent 3D
left = Inches(5)
top = Inches(3)
width = Inches(2)
height = Inches(2)
shape = slide.shapes.add_shape(MSO_SHAPE.CUBE, left, top, width, height)
shape.fill.solid()
shape.fill.fore_color.rgb = RGBColor(255, 0, 0)

# Slide 4: Benefits
slide = prs.slides.add_slide(prs.slide_layouts[1])
title = slide.shapes.title
title.text = "Benefits of 3D ECG"
content = slide.placeholders[1]
content.text = "- Enhanced diagnostic accuracy for heart conditions\n- Better visualization of complex cardiac events\n- Improved research and analysis capabilities\n- Advanced patient monitoring and early detection"

# Slide 5: Visual Elements and Demo
slide = prs.slides.add_slide(prs.slide_layouts[1])
title = slide.shapes.title
title.text = "Visualizing 3D ECG"
content = slide.placeholders[1]
content.text = "See the heart's electrical activity in 3D! This innovative approach allows for interactive exploration of ECG data, making it easier to understand and analyze."
# Add another visual: a line to represent ECG wave
left = Inches(2)
top = Inches(4)
width = Inches(4)
height = Inches(0.1)
shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
shape.fill.solid()
shape.fill.fore_color.rgb = RGBColor(0, 255, 0)

# Slide 6: Promo Text
slide = prs.slides.add_slide(prs.slide_layouts[1])
title = slide.shapes.title
title.text = "Get Started with 3D ECG"
content = slide.placeholders[1]
content.text = "Revolutionize your cardiac analysis with NeuroKit's 3D ECG! Experience cutting-edge technology for better heart health insights. Contact us today for a free demo or to integrate 3D ECG into your practice."

# Slide 7: Conclusion
slide = prs.slides.add_slide(prs.slide_layouts[0])
title = slide.shapes.title
title.text = "Thank You"
subtitle = slide.placeholders[1]
subtitle.text = "NeuroKit - Advancing Neuroscience and Cardiac Research"

prs.save('3d_ecg_promo.pptx')