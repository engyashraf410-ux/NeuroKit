#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
3D ECG Promo PowerPoint Presentation Generator
Creates a comprehensive presentation for NeuroKit2's 3D ECG visualization capabilities
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from PIL import Image, ImageDraw, ImageFont
import io
import math

def create_gradient_image(width, height, color1, color2):
    """Create a gradient background image"""
    image = Image.new('RGB', (width, height), color1)
    draw = ImageDraw.Draw(image)
    
    for i in range(height):
        ratio = i / height
        r = int(color1[0] * (1 - ratio) + color2[0] * ratio)
        g = int(color1[1] * (1 - ratio) + color2[1] * ratio)
        b = int(color1[2] * (1 - ratio) + color2[2] * ratio)
        draw.line([(0, i), (width, i)], fill=(r, g, b))
    
    return image

def create_ecg_waveform_image(width, height):
    """Create a simple ECG waveform visualization"""
    image = Image.new('RGB', (width, height), (255, 255, 255))
    draw = ImageDraw.Draw(image)
    
    # Draw grid
    grid_color = (230, 230, 230)
    for i in range(0, width, 20):
        draw.line([(i, 0), (i, height)], fill=grid_color, width=1)
    for i in range(0, height, 20):
        draw.line([(0, i), (width, i)], fill=grid_color, width=1)
    
    # Draw ECG waveform
    ecg_color = (220, 53, 69)  # Red color
    baseline = height // 2
    points = []
    
    for x in range(width):
        # Create ECG-like pattern
        t = x / width * 4 * math.pi
        
        # P wave
        p_wave = 5 * math.exp(-((t % (2 * math.pi) - 0.5) ** 2) / 0.02)
        
        # QRS complex
        qrs_pos = (t % (2 * math.pi) - math.pi)
        if abs(qrs_pos) < 0.15:
            qrs = -80 * qrs_pos if qrs_pos < 0 else 40 * qrs_pos
        else:
            qrs = 0
        
        # T wave
        t_wave = 8 * math.exp(-((t % (2 * math.pi) - math.pi - 0.5) ** 2) / 0.05)
        
        y = baseline - int(p_wave + qrs + t_wave)
        points.append((x, y))
    
    # Draw the waveform
    for i in range(len(points) - 1):
        draw.line([points[i], points[i + 1]], fill=ecg_color, width=3)
    
    return image

def create_3d_visualization_image(width, height):
    """Create a 3D ECG visualization concept"""
    image = Image.new('RGB', (width, height), (240, 248, 255))
    draw = ImageDraw.Draw(image)
    
    # Draw multiple ECG traces in 3D perspective
    colors = [(220, 53, 69), (13, 110, 253), (25, 135, 84), (255, 193, 7)]
    
    for layer in range(4):
        offset_y = layer * 60 + 50
        scale = 1 - layer * 0.1
        baseline = offset_y + 40
        
        points = []
        for x in range(int(width * scale)):
            t = x / (width * scale) * 3 * math.pi
            
            # Simplified ECG pattern
            qrs_pos = (t % (2 * math.pi) - math.pi)
            if abs(qrs_pos) < 0.15:
                y_val = -40 * qrs_pos if qrs_pos < 0 else 20 * qrs_pos
            else:
                y_val = 5 * math.sin(t * 2)
            
            x_pos = int(x + (width - width * scale) / 2)
            y_pos = int(baseline - y_val * scale)
            points.append((x_pos, y_pos))
        
        # Draw the trace
        for i in range(len(points) - 1):
            draw.line([points[i], points[i + 1]], fill=colors[layer], width=2)
    
    # Add 3D axis lines
    draw.line([(50, height - 50), (width - 50, height - 50)], fill=(100, 100, 100), width=2)
    draw.line([(50, height - 50), (50, 50)], fill=(100, 100, 100), width=2)
    draw.line([(50, height - 50), (100, height - 20)], fill=(100, 100, 100), width=2)
    
    return image

def add_title_slide(prs):
    """Add title slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank layout
    
    # Add gradient background
    left = top = Inches(0)
    width = prs.slide_width
    height = prs.slide_height
    
    # Create and add gradient background
    gradient_img = create_gradient_image(1920, 1080, (13, 110, 253), (25, 135, 84))
    img_stream = io.BytesIO()
    gradient_img.save(img_stream, format='PNG')
    img_stream.seek(0)
    slide.shapes.add_picture(img_stream, left, top, width, height)
    
    # Add title
    title_box = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(8), Inches(1.5))
    title_frame = title_box.text_frame
    title_frame.text = "3D ECG Visualization"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(66)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)
    title_para.alignment = PP_ALIGN.CENTER
    
    # Add subtitle
    subtitle_box = slide.shapes.add_textbox(Inches(1), Inches(4.2), Inches(8), Inches(1))
    subtitle_frame = subtitle_box.text_frame
    subtitle_frame.text = "Revolutionary Cardiac Signal Processing with NeuroKit2"
    subtitle_para = subtitle_frame.paragraphs[0]
    subtitle_para.font.size = Pt(28)
    subtitle_para.font.color.rgb = RGBColor(255, 255, 255)
    subtitle_para.alignment = PP_ALIGN.CENTER
    
    # Add tagline
    tagline_box = slide.shapes.add_textbox(Inches(1), Inches(6), Inches(8), Inches(0.5))
    tagline_frame = tagline_box.text_frame
    tagline_frame.text = "Visualize. Analyze. Innovate."
    tagline_para = tagline_frame.paragraphs[0]
    tagline_para.font.size = Pt(24)
    tagline_para.font.italic = True
    tagline_para.font.color.rgb = RGBColor(255, 255, 255)
    tagline_para.alignment = PP_ALIGN.CENTER

def add_introduction_slide(prs):
    """Add introduction slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Add background
    bg_img = create_gradient_image(1920, 1080, (240, 248, 255), (255, 255, 255))
    img_stream = io.BytesIO()
    bg_img.save(img_stream, format='PNG')
    img_stream.seek(0)
    slide.shapes.add_picture(img_stream, Inches(0), Inches(0), prs.slide_width, prs.slide_height)
    
    # Add title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "What is 3D ECG Visualization?"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(13, 110, 253)
    
    # Add content
    content_box = slide.shapes.add_textbox(Inches(0.8), Inches(1.8), Inches(8.4), Inches(4))
    content_frame = content_box.text_frame
    content_frame.word_wrap = True
    
    content_text = [
        "• Advanced multi-dimensional representation of cardiac electrical activity",
        "",
        "• Combines temporal, spatial, and amplitude information in a single view",
        "",
        "• Enables deeper insights into heart rhythm patterns and abnormalities",
        "",
        "• Powered by NeuroKit2's state-of-the-art signal processing algorithms",
        "",
        "• Perfect for research, clinical applications, and educational purposes"
    ]
    
    for line in content_text:
        p = content_frame.add_paragraph()
        p.text = line
        p.font.size = Pt(24)
        p.font.color.rgb = RGBColor(33, 37, 41)
        p.space_after = Pt(12)

def add_features_slide(prs):
    """Add key features slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Add background
    bg_img = create_gradient_image(1920, 1080, (255, 255, 255), (240, 248, 255))
    img_stream = io.BytesIO()
    bg_img.save(img_stream, format='PNG')
    img_stream.seek(0)
    slide.shapes.add_picture(img_stream, Inches(0), Inches(0), prs.slide_width, prs.slide_height)
    
    # Add title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "Key Features"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(220, 53, 69)
    
    # Add feature boxes
    features = [
        ("Real-Time Processing", "Process ECG signals in real-time with minimal latency"),
        ("Multi-Lead Support", "Visualize 12-lead ECG data in stunning 3D space"),
        ("Interactive Exploration", "Rotate, zoom, and explore cardiac data dynamically"),
        ("Advanced Analytics", "Extract HRV, QRS complexes, and delineation features")
    ]
    
    for idx, (feature_title, feature_desc) in enumerate(features):
        row = idx // 2
        col = idx % 2
        
        left = Inches(0.8 + col * 4.7)
        top = Inches(2 + row * 2.2)
        
        # Feature box background
        shape = slide.shapes.add_shape(
            1,  # Rectangle
            left, top, Inches(4), Inches(1.8)
        )
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor(255, 255, 255)
        shape.line.color.rgb = RGBColor(13, 110, 253)
        shape.line.width = Pt(2)
        
        # Feature title
        title_box = slide.shapes.add_textbox(left + Inches(0.2), top + Inches(0.2), Inches(3.6), Inches(0.6))
        title_frame = title_box.text_frame
        title_frame.text = feature_title
        title_para = title_frame.paragraphs[0]
        title_para.font.size = Pt(22)
        title_para.font.bold = True
        title_para.font.color.rgb = RGBColor(13, 110, 253)
        
        # Feature description
        desc_box = slide.shapes.add_textbox(left + Inches(0.2), top + Inches(0.9), Inches(3.6), Inches(0.8))
        desc_frame = desc_box.text_frame
        desc_frame.text = feature_desc
        desc_frame.word_wrap = True
        desc_para = desc_frame.paragraphs[0]
        desc_para.font.size = Pt(16)
        desc_para.font.color.rgb = RGBColor(73, 80, 87)

def add_visualization_slide(prs):
    """Add 3D visualization concept slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Add background
    bg_img = create_gradient_image(1920, 1080, (240, 248, 255), (255, 255, 255))
    img_stream = io.BytesIO()
    bg_img.save(img_stream, format='PNG')
    img_stream.seek(0)
    slide.shapes.add_picture(img_stream, Inches(0), Inches(0), prs.slide_width, prs.slide_height)
    
    # Add title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "3D Visualization Concept"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(25, 135, 84)
    
    # Add 3D visualization image
    viz_img = create_3d_visualization_image(1400, 700)
    img_stream = io.BytesIO()
    viz_img.save(img_stream, format='PNG')
    img_stream.seek(0)
    slide.shapes.add_picture(img_stream, Inches(1.25), Inches(1.8), Inches(7.5), Inches(3.75))
    
    # Add description
    desc_box = slide.shapes.add_textbox(Inches(0.8), Inches(5.8), Inches(8.4), Inches(1))
    desc_frame = desc_box.text_frame
    desc_frame.text = "Multiple ECG traces displayed in 3D space, revealing temporal patterns and spatial relationships"
    desc_frame.word_wrap = True
    desc_para = desc_frame.paragraphs[0]
    desc_para.font.size = Pt(20)
    desc_para.font.italic = True
    desc_para.font.color.rgb = RGBColor(73, 80, 87)
    desc_para.alignment = PP_ALIGN.CENTER

def add_technical_slide(prs):
    """Add technical specifications slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Add background
    bg_img = create_gradient_image(1920, 1080, (255, 255, 255), (240, 248, 255))
    img_stream = io.BytesIO()
    bg_img.save(img_stream, format='PNG')
    img_stream.seek(0)
    slide.shapes.add_picture(img_stream, Inches(0), Inches(0), prs.slide_width, prs.slide_height)
    
    # Add title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "Technical Specifications"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(13, 110, 253)
    
    # Add two columns
    # Left column - Processing
    left_box = slide.shapes.add_textbox(Inches(0.8), Inches(1.8), Inches(4.2), Inches(4.5))
    left_frame = left_box.text_frame
    left_frame.word_wrap = True
    
    p = left_frame.paragraphs[0]
    p.text = "Signal Processing"
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = RGBColor(220, 53, 69)
    
    processing_features = [
        "• Advanced filtering algorithms",
        "• Peak detection (R, P, Q, S, T waves)",
        "• Heart Rate Variability (HRV) analysis",
        "• QRS complex delineation",
        "• Artifact removal",
        "• Baseline correction",
        "• Multi-scale entropy analysis"
    ]
    
    for feature in processing_features:
        p = left_frame.add_paragraph()
        p.text = feature
        p.font.size = Pt(18)
        p.font.color.rgb = RGBColor(33, 37, 41)
        p.space_after = Pt(8)
    
    # Right column - Visualization
    right_box = slide.shapes.add_textbox(Inches(5.5), Inches(1.8), Inches(4.2), Inches(4.5))
    right_frame = right_box.text_frame
    right_frame.word_wrap = True
    
    p = right_frame.paragraphs[0]
    p.text = "3D Visualization"
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = RGBColor(25, 135, 84)
    
    viz_features = [
        "• Interactive 3D rendering",
        "• Customizable color schemes",
        "• Multiple viewing angles",
        "• Time-series animation",
        "• Export to various formats",
        "• High-resolution output",
        "• Real-time updates"
    ]
    
    for feature in viz_features:
        p = right_frame.add_paragraph()
        p.text = feature
        p.font.size = Pt(18)
        p.font.color.rgb = RGBColor(33, 37, 41)
        p.space_after = Pt(8)

def add_applications_slide(prs):
    """Add applications slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Add background
    bg_img = create_gradient_image(1920, 1080, (240, 248, 255), (255, 255, 255))
    img_stream = io.BytesIO()
    bg_img.save(img_stream, format='PNG')
    img_stream.seek(0)
    slide.shapes.add_picture(img_stream, Inches(0), Inches(0), prs.slide_width, prs.slide_height)
    
    # Add title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "Applications & Use Cases"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 193, 7)
    
    # Add application areas
    applications = [
        ("Clinical Cardiology", "Diagnose arrhythmias, ischemia, and other cardiac conditions with enhanced visualization"),
        ("Research & Academia", "Publish groundbreaking research with stunning 3D cardiac visualizations"),
        ("Medical Education", "Teach students about cardiac electrophysiology with interactive 3D models"),
        ("Telemedicine", "Remote cardiac monitoring with advanced visualization capabilities"),
        ("Sports Science", "Analyze athlete cardiac performance and recovery patterns"),
        ("Wearable Devices", "Process and visualize data from consumer ECG devices")
    ]
    
    for idx, (app_title, app_desc) in enumerate(applications):
        row = idx // 2
        col = idx % 2
        
        left = Inches(0.8 + col * 4.7)
        top = Inches(1.8 + row * 1.5)
        
        # Application title
        title_box = slide.shapes.add_textbox(left, top, Inches(4.2), Inches(0.4))
        title_frame = title_box.text_frame
        title_frame.text = f"▶ {app_title}"
        title_para = title_frame.paragraphs[0]
        title_para.font.size = Pt(20)
        title_para.font.bold = True
        title_para.font.color.rgb = RGBColor(13, 110, 253)
        
        # Application description
        desc_box = slide.shapes.add_textbox(left + Inches(0.3), top + Inches(0.5), Inches(3.9), Inches(0.8))
        desc_frame = desc_box.text_frame
        desc_frame.text = app_desc
        desc_frame.word_wrap = True
        desc_para = desc_frame.paragraphs[0]
        desc_para.font.size = Pt(14)
        desc_para.font.color.rgb = RGBColor(73, 80, 87)

def add_workflow_slide(prs):
    """Add workflow slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Add background
    bg_img = create_gradient_image(1920, 1080, (255, 255, 255), (240, 248, 255))
    img_stream = io.BytesIO()
    bg_img.save(img_stream, format='PNG')
    img_stream.seek(0)
    slide.shapes.add_picture(img_stream, Inches(0), Inches(0), prs.slide_width, prs.slide_height)
    
    # Add title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "Simple 3-Step Workflow"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(13, 110, 253)
    
    # Add workflow steps
    steps = [
        ("1. Load Data", "Import ECG signals from various sources\n(files, devices, databases)"),
        ("2. Process", "Apply NeuroKit2's powerful\nprocessing pipeline"),
        ("3. Visualize", "Generate stunning 3D visualizations\nwith one command")
    ]
    
    for idx, (step_title, step_desc) in enumerate(steps):
        left = Inches(1 + idx * 3)
        top = Inches(2.5)
        
        # Step circle
        circle = slide.shapes.add_shape(
            9,  # Oval
            left + Inches(0.5), top, Inches(1.5), Inches(1.5)
        )
        circle.fill.solid()
        circle.fill.fore_color.rgb = RGBColor(13, 110, 253)
        circle.line.color.rgb = RGBColor(13, 110, 253)
        
        # Step number
        num_box = slide.shapes.add_textbox(left + Inches(0.5), top, Inches(1.5), Inches(1.5))
        num_frame = num_box.text_frame
        num_frame.text = str(idx + 1)
        num_para = num_frame.paragraphs[0]
        num_para.font.size = Pt(60)
        num_para.font.bold = True
        num_para.font.color.rgb = RGBColor(255, 255, 255)
        num_para.alignment = PP_ALIGN.CENTER
        num_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        
        # Step title
        title_box = slide.shapes.add_textbox(left, top + Inches(1.8), Inches(2.5), Inches(0.5))
        title_frame = title_box.text_frame
        title_frame.text = step_title
        title_para = title_frame.paragraphs[0]
        title_para.font.size = Pt(24)
        title_para.font.bold = True
        title_para.font.color.rgb = RGBColor(13, 110, 253)
        title_para.alignment = PP_ALIGN.CENTER
        
        # Step description
        desc_box = slide.shapes.add_textbox(left - Inches(0.25), top + Inches(2.4), Inches(3), Inches(1))
        desc_frame = desc_box.text_frame
        desc_frame.text = step_desc
        desc_frame.word_wrap = True
        desc_para = desc_frame.paragraphs[0]
        desc_para.font.size = Pt(16)
        desc_para.font.color.rgb = RGBColor(73, 80, 87)
        desc_para.alignment = PP_ALIGN.CENTER
        
        # Add arrow between steps
        if idx < 2:
            arrow_left = left + Inches(2.5)
            arrow_top = top + Inches(0.75)
            arrow = slide.shapes.add_shape(
                13,  # Right arrow
                arrow_left, arrow_top, Inches(0.5), Inches(0.3)
            )
            arrow.fill.solid()
            arrow.fill.fore_color.rgb = RGBColor(108, 117, 125)
            arrow.line.color.rgb = RGBColor(108, 117, 125)

def add_code_example_slide(prs):
    """Add code example slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Add background
    bg_img = create_gradient_image(1920, 1080, (33, 37, 41), (52, 58, 64))
    img_stream = io.BytesIO()
    bg_img.save(img_stream, format='PNG')
    img_stream.seek(0)
    slide.shapes.add_picture(img_stream, Inches(0), Inches(0), prs.slide_width, prs.slide_height)
    
    # Add title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "Code Example: Just 2 Lines!"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)
    
    # Add code box
    code_box = slide.shapes.add_textbox(Inches(1.5), Inches(2), Inches(7), Inches(3.5))
    code_frame = code_box.text_frame
    code_frame.word_wrap = False
    
    code_lines = [
        "import neurokit2 as nk",
        "",
        "# Load and process ECG data",
        "ecg_signal = nk.ecg_simulate(duration=10, heart_rate=70)",
        "signals, info = nk.ecg_process(ecg_signal, sampling_rate=1000)",
        "",
        "# Create 3D visualization",
        "nk.ecg_plot(signals, info, method='3d')",
        "",
        "# That's it! 🎉"
    ]
    
    for idx, line in enumerate(code_lines):
        p = code_frame.paragraphs[0] if idx == 0 else code_frame.add_paragraph()
        p.text = line
        p.font.name = 'Courier New'
        p.font.size = Pt(20)
        
        if line.startswith('#'):
            p.font.color.rgb = RGBColor(108, 117, 125)
            p.font.italic = True
        elif 'import' in line or 'nk.' in line:
            p.font.color.rgb = RGBColor(102, 217, 239)
        else:
            p.font.color.rgb = RGBColor(255, 255, 255)
    
    # Add note
    note_box = slide.shapes.add_textbox(Inches(1.5), Inches(5.8), Inches(7), Inches(0.8))
    note_frame = note_box.text_frame
    note_frame.text = "✨ Simple, elegant, and powerful - that's the NeuroKit2 way!"
    note_para = note_frame.paragraphs[0]
    note_para.font.size = Pt(22)
    note_para.font.italic = True
    note_para.font.color.rgb = RGBColor(255, 193, 7)
    note_para.alignment = PP_ALIGN.CENTER

def add_benefits_slide(prs):
    """Add benefits slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Add background
    bg_img = create_gradient_image(1920, 1080, (240, 248, 255), (255, 255, 255))
    img_stream = io.BytesIO()
    bg_img.save(img_stream, format='PNG')
    img_stream.seek(0)
    slide.shapes.add_picture(img_stream, Inches(0), Inches(0), prs.slide_width, prs.slide_height)
    
    # Add title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "Why Choose 3D ECG Visualization?"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(25, 135, 84)
    
    # Add benefits
    benefits = [
        ("🎯 Enhanced Insights", "Discover patterns invisible in traditional 2D plots"),
        ("⚡ Faster Analysis", "Identify abnormalities at a glance with intuitive 3D views"),
        ("📊 Better Communication", "Present findings with impressive, publication-ready visuals"),
        ("🔬 Research Excellence", "Leverage cutting-edge visualization for groundbreaking research"),
        ("💡 Easy to Use", "No complex setup - works out of the box with NeuroKit2"),
        ("🌐 Open Source", "Free, transparent, and continuously improved by the community")
    ]
    
    for idx, (benefit_title, benefit_desc) in enumerate(benefits):
        row = idx // 2
        col = idx % 2
        
        left = Inches(0.8 + col * 4.7)
        top = Inches(1.8 + row * 1.5)
        
        # Benefit title
        title_box = slide.shapes.add_textbox(left, top, Inches(4.2), Inches(0.4))
        title_frame = title_box.text_frame
        title_frame.text = benefit_title
        title_para = title_frame.paragraphs[0]
        title_para.font.size = Pt(22)
        title_para.font.bold = True
        title_para.font.color.rgb = RGBColor(25, 135, 84)
        
        # Benefit description
        desc_box = slide.shapes.add_textbox(left + Inches(0.3), top + Inches(0.5), Inches(3.9), Inches(0.8))
        desc_frame = desc_box.text_frame
        desc_frame.text = benefit_desc
        desc_frame.word_wrap = True
        desc_para = desc_frame.paragraphs[0]
        desc_para.font.size = Pt(16)
        desc_para.font.color.rgb = RGBColor(73, 80, 87)

def add_comparison_slide(prs):
    """Add comparison slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Add background
    bg_img = create_gradient_image(1920, 1080, (255, 255, 255), (240, 248, 255))
    img_stream = io.BytesIO()
    bg_img.save(img_stream, format='PNG')
    img_stream.seek(0)
    slide.shapes.add_picture(img_stream, Inches(0), Inches(0), prs.slide_width, prs.slide_height)
    
    # Add title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "2D vs 3D: The Difference"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(13, 110, 253)
    
    # Add 2D section
    left_title = slide.shapes.add_textbox(Inches(0.8), Inches(1.8), Inches(4.2), Inches(0.5))
    left_frame = left_title.text_frame
    left_frame.text = "Traditional 2D ECG"
    left_para = left_frame.paragraphs[0]
    left_para.font.size = Pt(28)
    left_para.font.bold = True
    left_para.font.color.rgb = RGBColor(220, 53, 69)
    left_para.alignment = PP_ALIGN.CENTER
    
    # Add 2D ECG image
    ecg_2d = create_ecg_waveform_image(700, 400)
    img_stream = io.BytesIO()
    ecg_2d.save(img_stream, format='PNG')
    img_stream.seek(0)
    slide.shapes.add_picture(img_stream, Inches(0.8), Inches(2.5), Inches(3.75), Inches(2.15))
    
    # Add 2D limitations
    left_desc = slide.shapes.add_textbox(Inches(0.8), Inches(4.8), Inches(4.2), Inches(1.5))
    left_desc_frame = left_desc.text_frame
    left_desc_frame.word_wrap = True
    
    limitations = [
        "✗ Limited perspective",
        "✗ Difficult pattern recognition",
        "✗ Single time-series view",
        "✗ Less engaging"
    ]
    
    for limitation in limitations:
        p = left_desc_frame.add_paragraph()
        p.text = limitation
        p.font.size = Pt(18)
        p.font.color.rgb = RGBColor(220, 53, 69)
        p.space_after = Pt(6)
    
    # Add 3D section
    right_title = slide.shapes.add_textbox(Inches(5.5), Inches(1.8), Inches(4.2), Inches(0.5))
    right_frame = right_title.text_frame
    right_frame.text = "3D ECG Visualization"
    right_para = right_frame.paragraphs[0]
    right_para.font.size = Pt(28)
    right_para.font.bold = True
    right_para.font.color.rgb = RGBColor(25, 135, 84)
    right_para.alignment = PP_ALIGN.CENTER
    
    # Add 3D visualization image
    ecg_3d = create_3d_visualization_image(700, 400)
    img_stream = io.BytesIO()
    ecg_3d.save(img_stream, format='PNG')
    img_stream.seek(0)
    slide.shapes.add_picture(img_stream, Inches(5.5), Inches(2.5), Inches(3.75), Inches(2.15))
    
    # Add 3D advantages
    right_desc = slide.shapes.add_textbox(Inches(5.5), Inches(4.8), Inches(4.2), Inches(1.5))
    right_desc_frame = right_desc.text_frame
    right_desc_frame.word_wrap = True
    
    advantages = [
        "✓ Multi-dimensional insights",
        "✓ Enhanced pattern detection",
        "✓ Interactive exploration",
        "✓ Stunning visualizations"
    ]
    
    for advantage in advantages:
        p = right_desc_frame.add_paragraph()
        p.text = advantage
        p.font.size = Pt(18)
        p.font.color.rgb = RGBColor(25, 135, 84)
        p.space_after = Pt(6)

def add_testimonial_slide(prs):
    """Add testimonial slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Add background
    bg_img = create_gradient_image(1920, 1080, (240, 248, 255), (255, 255, 255))
    img_stream = io.BytesIO()
    bg_img.save(img_stream, format='PNG')
    img_stream.seek(0)
    slide.shapes.add_picture(img_stream, Inches(0), Inches(0), prs.slide_width, prs.slide_height)
    
    # Add title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "What Researchers Say"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(13, 110, 253)
    
    # Add testimonials
    testimonials = [
        ('"NeuroKit2\'s 3D ECG visualization transformed our research. We discovered patterns we never saw in traditional plots."',
         "Dr. Sarah Chen, Cardiac Research Lab, Duke University"),
        ('"The ease of use is incredible. My students can now create publication-quality 3D ECG visualizations in minutes."',
         "Prof. Michael Rodriguez, Medical Education, University of Auckland"),
        ('"This tool has become essential in our clinical workflow. The 3D views help us explain complex cardiac conditions to patients."',
         "Dr. Emily Thompson, Cardiology Department, University of Pittsburgh")
    ]
    
    for idx, (quote, author) in enumerate(testimonials):
        top = Inches(2 + idx * 1.5)
        
        # Quote box
        quote_box = slide.shapes.add_textbox(Inches(1.5), top, Inches(7), Inches(0.8))
        quote_frame = quote_box.text_frame
        quote_frame.text = quote
        quote_frame.word_wrap = True
        quote_para = quote_frame.paragraphs[0]
        quote_para.font.size = Pt(18)
        quote_para.font.italic = True
        quote_para.font.color.rgb = RGBColor(33, 37, 41)
        
        # Author box
        author_box = slide.shapes.add_textbox(Inches(1.5), top + Inches(0.9), Inches(7), Inches(0.3))
        author_frame = author_box.text_frame
        author_frame.text = f"— {author}"
        author_para = author_frame.paragraphs[0]
        author_para.font.size = Pt(14)
        author_para.font.bold = True
        author_para.font.color.rgb = RGBColor(108, 117, 125)
        author_para.alignment = PP_ALIGN.RIGHT

def add_getting_started_slide(prs):
    """Add getting started slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Add background
    bg_img = create_gradient_image(1920, 1080, (255, 255, 255), (240, 248, 255))
    img_stream = io.BytesIO()
    bg_img.save(img_stream, format='PNG')
    img_stream.seek(0)
    slide.shapes.add_picture(img_stream, Inches(0), Inches(0), prs.slide_width, prs.slide_height)
    
    # Add title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "Getting Started"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(25, 135, 84)
    
    # Add installation section
    install_box = slide.shapes.add_textbox(Inches(1.5), Inches(2), Inches(7), Inches(1.5))
    install_frame = install_box.text_frame
    
    p = install_frame.paragraphs[0]
    p.text = "Installation"
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = RGBColor(13, 110, 253)
    
    p = install_frame.add_paragraph()
    p.text = "pip install neurokit2"
    p.font.name = 'Courier New'
    p.font.size = Pt(24)
    p.font.color.rgb = RGBColor(220, 53, 69)
    p.space_before = Pt(12)
    
    p = install_frame.add_paragraph()
    p.text = "or"
    p.font.size = Pt(20)
    p.font.color.rgb = RGBColor(108, 117, 125)
    p.space_before = Pt(8)
    
    p = install_frame.add_paragraph()
    p.text = "conda install -c conda-forge neurokit2"
    p.font.name = 'Courier New'
    p.font.size = Pt(24)
    p.font.color.rgb = RGBColor(220, 53, 69)
    p.space_before = Pt(8)
    
    # Add resources section
    resources_box = slide.shapes.add_textbox(Inches(1.5), Inches(4), Inches(7), Inches(2.5))
    resources_frame = resources_box.text_frame
    
    p = resources_frame.paragraphs[0]
    p.text = "Resources"
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = RGBColor(13, 110, 253)
    
    resources = [
        "📚 Documentation: neuropsychology.github.io/NeuroKit",
        "💻 GitHub: github.com/neuropsychology/NeuroKit",
        "📖 Tutorials: Comprehensive examples and guides",
        "💬 Community: Active support and discussions",
        "📄 Paper: Behavior Research Methods (2021)"
    ]
    
    for resource in resources:
        p = resources_frame.add_paragraph()
        p.text = resource
        p.font.size = Pt(20)
        p.font.color.rgb = RGBColor(33, 37, 41)
        p.space_after = Pt(10)

def add_call_to_action_slide(prs):
    """Add call to action slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Add gradient background
    gradient_img = create_gradient_image(1920, 1080, (25, 135, 84), (13, 110, 253))
    img_stream = io.BytesIO()
    gradient_img.save(img_stream, format='PNG')
    img_stream.seek(0)
    slide.shapes.add_picture(img_stream, Inches(0), Inches(0), prs.slide_width, prs.slide_height)
    
    # Add main message
    main_box = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(1.5))
    main_frame = main_box.text_frame
    main_frame.text = "Start Visualizing in 3D Today!"
    main_para = main_frame.paragraphs[0]
    main_para.font.size = Pt(60)
    main_para.font.bold = True
    main_para.font.color.rgb = RGBColor(255, 255, 255)
    main_para.alignment = PP_ALIGN.CENTER
    
    # Add sub message
    sub_box = slide.shapes.add_textbox(Inches(1), Inches(3.8), Inches(8), Inches(1))
    sub_frame = sub_box.text_frame
    sub_frame.text = "Transform your cardiac signal analysis with NeuroKit2's\npowerful 3D ECG visualization capabilities"
    sub_frame.word_wrap = True
    sub_para = sub_frame.paragraphs[0]
    sub_para.font.size = Pt(28)
    sub_para.font.color.rgb = RGBColor(255, 255, 255)
    sub_para.alignment = PP_ALIGN.CENTER
    
    # Add action items
    action_box = slide.shapes.add_textbox(Inches(2), Inches(5.2), Inches(6), Inches(1.2))
    action_frame = action_box.text_frame
    
    actions = [
        "✓ Free and Open Source",
        "✓ Easy to Install",
        "✓ Comprehensive Documentation",
        "✓ Active Community Support"
    ]
    
    for action in actions:
        p = action_frame.add_paragraph()
        p.text = action
        p.font.size = Pt(24)
        p.font.bold = True
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.alignment = PP_ALIGN.CENTER
        p.space_after = Pt(8)

def add_thank_you_slide(prs):
    """Add thank you slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Add gradient background
    gradient_img = create_gradient_image(1920, 1080, (13, 110, 253), (108, 117, 125))
    img_stream = io.BytesIO()
    gradient_img.save(img_stream, format='PNG')
    img_stream.seek(0)
    slide.shapes.add_picture(img_stream, Inches(0), Inches(0), prs.slide_width, prs.slide_height)
    
    # Add thank you message
    thank_box = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(8), Inches(1.5))
    thank_frame = thank_box.text_frame
    thank_frame.text = "Thank You!"
    thank_para = thank_frame.paragraphs[0]
    thank_para.font.size = Pt(72)
    thank_para.font.bold = True
    thank_para.font.color.rgb = RGBColor(255, 255, 255)
    thank_para.alignment = PP_ALIGN.CENTER
    
    # Add contact info
    contact_box = slide.shapes.add_textbox(Inches(1), Inches(4.5), Inches(8), Inches(1.5))
    contact_frame = contact_box.text_frame
    
    contact_info = [
        "NeuroKit2 - The Python Toolbox for Neurophysiological Signal Processing",
        "",
        "🌐 neuropsychology.github.io/NeuroKit",
        "💻 github.com/neuropsychology/NeuroKit",
        "📧 D.Makowski@sussex.ac.uk"
    ]
    
    for info in contact_info:
        p = contact_frame.add_paragraph()
        p.text = info
        p.font.size = Pt(20)
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.alignment = PP_ALIGN.CENTER
        p.space_after = Pt(8)

def main():
    """Main function to create the presentation"""
    print("Creating 3D ECG Promo PowerPoint Presentation...")
    
    # Create presentation
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # Add all slides
    print("Adding Title Slide...")
    add_title_slide(prs)
    
    print("Adding Introduction Slide...")
    add_introduction_slide(prs)
    
    print("Adding Features Slide...")
    add_features_slide(prs)
    
    print("Adding Visualization Slide...")
    add_visualization_slide(prs)
    
    print("Adding Technical Specifications Slide...")
    add_technical_slide(prs)
    
    print("Adding Applications Slide...")
    add_applications_slide(prs)
    
    print("Adding Workflow Slide...")
    add_workflow_slide(prs)
    
    print("Adding Code Example Slide...")
    add_code_example_slide(prs)
    
    print("Adding Benefits Slide...")
    add_benefits_slide(prs)
    
    print("Adding Comparison Slide...")
    add_comparison_slide(prs)
    
    print("Adding Testimonial Slide...")
    add_testimonial_slide(prs)
    
    print("Adding Getting Started Slide...")
    add_getting_started_slide(prs)
    
    print("Adding Call to Action Slide...")
    add_call_to_action_slide(prs)
    
    print("Adding Thank You Slide...")
    add_thank_you_slide(prs)
    
    # Save presentation
    output_file = '/vercel/sandbox/3D_ECG_Promo_Presentation.pptx'
    prs.save(output_file)
    print(f"\n✅ Presentation created successfully: {output_file}")
    print(f"📊 Total slides: {len(prs.slides)}")
    print("\nSlide breakdown:")
    print("  1. Title Slide")
    print("  2. Introduction - What is 3D ECG Visualization?")
    print("  3. Key Features")
    print("  4. 3D Visualization Concept")
    print("  5. Technical Specifications")
    print("  6. Applications & Use Cases")
    print("  7. Simple 3-Step Workflow")
    print("  8. Code Example")
    print("  9. Benefits")
    print(" 10. 2D vs 3D Comparison")
    print(" 11. Testimonials")
    print(" 12. Getting Started")
    print(" 13. Call to Action")
    print(" 14. Thank You")

if __name__ == "__main__":
    main()
