#!/usr/bin/env python3
"""
Create a 3D PowerPoint Presentation about Marketing
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

def add_title_slide(prs):
    """Add title slide with 3D effect"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank layout
    
    # Add gradient background
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(0, 51, 102)
    
    # Title with 3D effect
    title_box = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(1.5))
    title_frame = title_box.text_frame
    title_frame.text = "MARKETING"
    title_para = title_frame.paragraphs[0]
    title_para.alignment = PP_ALIGN.CENTER
    title_para.font.size = Pt(72)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)
    
    # Subtitle
    subtitle_box = slide.shapes.add_textbox(Inches(1), Inches(4), Inches(8), Inches(1))
    subtitle_frame = subtitle_box.text_frame
    subtitle_frame.text = "The Art and Science of Creating Value"
    subtitle_para = subtitle_frame.paragraphs[0]
    subtitle_para.alignment = PP_ALIGN.CENTER
    subtitle_para.font.size = Pt(28)
    subtitle_para.font.color.rgb = RGBColor(255, 204, 0)

def add_definition_slide(prs):
    """What is Marketing?"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Background
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(240, 248, 255)
    
    # Title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "What is Marketing?"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(0, 51, 102)
    
    # Content box with 3D effect
    content_box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(1), Inches(1.8), Inches(8), Inches(4)
    )
    content_box.fill.solid()
    content_box.fill.fore_color.rgb = RGBColor(255, 255, 255)
    content_box.line.color.rgb = RGBColor(0, 102, 204)
    content_box.line.width = Pt(3)
    content_box.shadow.inherit = False
    
    text_frame = content_box.text_frame
    text_frame.word_wrap = True
    text_frame.margin_left = Inches(0.3)
    text_frame.margin_right = Inches(0.3)
    text_frame.margin_top = Inches(0.3)
    
    # Definition
    p = text_frame.paragraphs[0]
    p.text = "Marketing is the process of:"
    p.font.size = Pt(24)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0, 51, 102)
    p.space_after = Pt(20)
    
    points = [
        "• Creating, communicating, and delivering value to customers",
        "• Understanding customer needs and wants",
        "• Building strong customer relationships",
        "• Managing customer relationships for mutual benefit",
        "• Promoting products, services, or ideas",
        "• Driving business growth and profitability"
    ]
    
    for point in points:
        p = text_frame.add_paragraph()
        p.text = point
        p.font.size = Pt(18)
        p.font.color.rgb = RGBColor(51, 51, 51)
        p.space_after = Pt(12)
        p.level = 0

def add_4ps_slide(prs):
    """The 4 Ps of Marketing"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Background
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(245, 245, 245)
    
    # Title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "The 4 Ps of Marketing Mix"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(0, 51, 102)
    
    # Create 4 boxes for each P
    colors = [
        RGBColor(255, 99, 71),   # Product - Red
        RGBColor(50, 205, 50),   # Price - Green
        RGBColor(30, 144, 255),  # Place - Blue
        RGBColor(255, 165, 0)    # Promotion - Orange
    ]
    
    ps = [
        ("PRODUCT", ["What you sell", "Features & benefits", "Quality & design", "Brand & packaging"]),
        ("PRICE", ["What customers pay", "Pricing strategy", "Discounts & offers", "Payment terms"]),
        ("PLACE", ["Where you sell", "Distribution channels", "Market coverage", "Logistics"]),
        ("PROMOTION", ["How you communicate", "Advertising", "Sales promotion", "Public relations"])
    ]
    
    positions = [(0.5, 1.8), (5, 1.8), (0.5, 4.3), (5, 4.3)]
    
    for i, ((title, points), pos, color) in enumerate(zip(ps, positions, colors)):
        # Create 3D box
        box = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(pos[0]), Inches(pos[1]), Inches(4), Inches(2)
        )
        box.fill.solid()
        box.fill.fore_color.rgb = color
        box.line.color.rgb = RGBColor(0, 0, 0)
        box.line.width = Pt(2)
        box.shadow.inherit = False
        
        text_frame = box.text_frame
        text_frame.word_wrap = True
        text_frame.margin_left = Inches(0.2)
        text_frame.margin_right = Inches(0.2)
        text_frame.margin_top = Inches(0.15)
        
        # Title
        p = text_frame.paragraphs[0]
        p.text = title
        p.font.size = Pt(24)
        p.font.bold = True
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.alignment = PP_ALIGN.CENTER
        p.space_after = Pt(10)
        
        # Points
        for point in points:
            p = text_frame.add_paragraph()
            p.text = f"• {point}"
            p.font.size = Pt(12)
            p.font.color.rgb = RGBColor(255, 255, 255)
            p.space_after = Pt(4)

def add_types_slide(prs):
    """Types of Marketing"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Background
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(240, 248, 255)
    
    # Title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "Types of Marketing"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(0, 51, 102)
    
    # Content
    types = [
        ("Digital Marketing", "Online channels: SEO, social media, email, content marketing"),
        ("Traditional Marketing", "TV, radio, print, billboards, direct mail"),
        ("Content Marketing", "Creating valuable content to attract and engage audiences"),
        ("Social Media Marketing", "Leveraging social platforms to build brand awareness"),
        ("Influencer Marketing", "Partnering with influencers to reach target audiences"),
        ("Email Marketing", "Direct communication with customers via email campaigns"),
        ("Affiliate Marketing", "Performance-based marketing through partnerships"),
        ("Brand Marketing", "Building brand identity and customer loyalty")
    ]
    
    y_pos = 1.6
    for i, (title, desc) in enumerate(types):
        # Create box
        box = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(0.8), Inches(y_pos), Inches(8.4), Inches(0.65)
        )
        
        # Alternate colors
        if i % 2 == 0:
            box.fill.solid()
            box.fill.fore_color.rgb = RGBColor(70, 130, 180)
        else:
            box.fill.solid()
            box.fill.fore_color.rgb = RGBColor(100, 149, 237)
        
        box.line.color.rgb = RGBColor(0, 51, 102)
        box.line.width = Pt(1.5)
        
        text_frame = box.text_frame
        text_frame.word_wrap = True
        text_frame.margin_left = Inches(0.2)
        text_frame.margin_top = Inches(0.1)
        
        p = text_frame.paragraphs[0]
        p.text = f"{title}: "
        p.font.size = Pt(14)
        p.font.bold = True
        p.font.color.rgb = RGBColor(255, 255, 255)
        
        run = p.add_run()
        run.text = desc
        run.font.size = Pt(12)
        run.font.bold = False
        run.font.color.rgb = RGBColor(255, 255, 255)
        
        y_pos += 0.7

def add_strategy_slide(prs):
    """Marketing Strategy"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Background
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(245, 245, 245)
    
    # Title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "Marketing Strategy Framework"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(0, 51, 102)
    
    # Create circular flow diagram
    steps = [
        ("1. RESEARCH", "Market analysis\nCompetitor research\nCustomer insights"),
        ("2. SEGMENT", "Target audience\nMarket segmentation\nBuyer personas"),
        ("3. POSITION", "Brand positioning\nValue proposition\nDifferentiation"),
        ("4. EXECUTE", "Campaign launch\nMulti-channel approach\nContent creation"),
        ("5. MEASURE", "KPIs & metrics\nROI analysis\nPerformance tracking"),
        ("6. OPTIMIZE", "A/B testing\nContinuous improvement\nStrategy refinement")
    ]
    
    positions = [
        (1.5, 1.8), (5.5, 1.8),
        (1.5, 3.5), (5.5, 3.5),
        (1.5, 5.2), (5.5, 5.2)
    ]
    
    colors = [
        RGBColor(220, 20, 60),
        RGBColor(255, 140, 0),
        RGBColor(255, 215, 0),
        RGBColor(50, 205, 50),
        RGBColor(30, 144, 255),
        RGBColor(138, 43, 226)
    ]
    
    for (title, content), pos, color in zip(steps, positions, colors):
        box = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(pos[0]), Inches(pos[1]), Inches(3.5), Inches(1.4)
        )
        box.fill.solid()
        box.fill.fore_color.rgb = color
        box.line.color.rgb = RGBColor(0, 0, 0)
        box.line.width = Pt(2)
        box.shadow.inherit = False
        
        text_frame = box.text_frame
        text_frame.word_wrap = True
        text_frame.margin_left = Inches(0.2)
        text_frame.margin_top = Inches(0.15)
        
        p = text_frame.paragraphs[0]
        p.text = title
        p.font.size = Pt(18)
        p.font.bold = True
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.alignment = PP_ALIGN.CENTER
        p.space_after = Pt(8)
        
        p = text_frame.add_paragraph()
        p.text = content
        p.font.size = Pt(11)
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.alignment = PP_ALIGN.CENTER
        p.line_spacing = 1.2

def add_digital_marketing_slide(prs):
    """Digital Marketing Channels"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Background
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(240, 248, 255)
    
    # Title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "Digital Marketing Channels"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(0, 51, 102)
    
    channels = [
        ("SEO", "Search Engine Optimization", "Organic search visibility"),
        ("SEM", "Search Engine Marketing", "Paid search advertising"),
        ("Social Media", "Facebook, Instagram, LinkedIn", "Community engagement"),
        ("Email", "Newsletter & campaigns", "Direct communication"),
        ("Content", "Blogs, videos, podcasts", "Value-driven content"),
        ("Mobile", "Apps & mobile web", "On-the-go marketing")
    ]
    
    positions = [(0.8, 1.8), (3.8, 1.8), (6.8, 1.8),
                 (0.8, 4.2), (3.8, 4.2), (6.8, 4.2)]
    
    colors = [
        RGBColor(255, 69, 0),
        RGBColor(255, 140, 0),
        RGBColor(30, 144, 255),
        RGBColor(50, 205, 50),
        RGBColor(138, 43, 226),
        RGBColor(220, 20, 60)
    ]
    
    for (title, subtitle, desc), pos, color in zip(channels, positions, colors):
        box = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(pos[0]), Inches(pos[1]), Inches(2.7), Inches(2)
        )
        box.fill.solid()
        box.fill.fore_color.rgb = color
        box.line.color.rgb = RGBColor(0, 0, 0)
        box.line.width = Pt(2)
        
        text_frame = box.text_frame
        text_frame.word_wrap = True
        text_frame.margin_left = Inches(0.15)
        text_frame.margin_top = Inches(0.2)
        text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        
        p = text_frame.paragraphs[0]
        p.text = title
        p.font.size = Pt(22)
        p.font.bold = True
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.alignment = PP_ALIGN.CENTER
        p.space_after = Pt(10)
        
        p = text_frame.add_paragraph()
        p.text = subtitle
        p.font.size = Pt(13)
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.alignment = PP_ALIGN.CENTER
        p.space_after = Pt(8)
        
        p = text_frame.add_paragraph()
        p.text = desc
        p.font.size = Pt(11)
        p.font.italic = True
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.alignment = PP_ALIGN.CENTER

def add_benefits_slide(prs):
    """Benefits of Marketing"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Background
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(245, 245, 245)
    
    # Title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "Why Marketing Matters"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(0, 51, 102)
    
    # Content box
    content_box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(1), Inches(1.8), Inches(8), Inches(4.5)
    )
    content_box.fill.solid()
    content_box.fill.fore_color.rgb = RGBColor(255, 255, 255)
    content_box.line.color.rgb = RGBColor(0, 102, 204)
    content_box.line.width = Pt(3)
    
    text_frame = content_box.text_frame
    text_frame.word_wrap = True
    text_frame.margin_left = Inches(0.4)
    text_frame.margin_top = Inches(0.3)
    
    benefits = [
        ("Brand Awareness", "Increases visibility and recognition in the market"),
        ("Customer Acquisition", "Attracts new customers and expands market reach"),
        ("Revenue Growth", "Drives sales and increases profitability"),
        ("Customer Loyalty", "Builds long-term relationships and repeat business"),
        ("Market Insights", "Provides valuable data about customer behavior"),
        ("Competitive Advantage", "Differentiates your business from competitors"),
        ("Business Growth", "Supports expansion and scaling opportunities"),
        ("Customer Education", "Informs customers about products and solutions")
    ]
    
    for i, (title, desc) in enumerate(benefits):
        if i == 0:
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()
        
        p.text = f"✓ {title}: "
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = RGBColor(0, 102, 204)
        p.space_after = Pt(4)
        
        run = p.add_run()
        run.text = desc
        run.font.size = Pt(14)
        run.font.bold = False
        run.font.color.rgb = RGBColor(51, 51, 51)
        
        if i < len(benefits) - 1:
            p.space_after = Pt(15)

def add_trends_slide(prs):
    """Modern Marketing Trends"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Background
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(240, 248, 255)
    
    # Title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "Modern Marketing Trends 2025"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(0, 51, 102)
    
    trends = [
        ("AI & Automation", "Machine learning for personalization and efficiency"),
        ("Video Marketing", "Short-form content, live streaming, video ads"),
        ("Personalization", "Tailored experiences based on customer data"),
        ("Voice Search", "Optimizing for voice assistants and smart speakers"),
        ("Sustainability", "Eco-friendly marketing and social responsibility"),
        ("User-Generated Content", "Leveraging customer content and testimonials"),
        ("Interactive Content", "Quizzes, polls, AR/VR experiences"),
        ("Privacy-First Marketing", "Respecting data privacy and building trust")
    ]
    
    y_pos = 1.6
    colors = [RGBColor(255, 69, 0), RGBColor(30, 144, 255)]
    
    for i, (title, desc) in enumerate(trends):
        box = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(0.8), Inches(y_pos), Inches(8.4), Inches(0.65)
        )
        box.fill.solid()
        box.fill.fore_color.rgb = colors[i % 2]
        box.line.color.rgb = RGBColor(0, 51, 102)
        box.line.width = Pt(1.5)
        
        text_frame = box.text_frame
        text_frame.word_wrap = True
        text_frame.margin_left = Inches(0.2)
        text_frame.margin_top = Inches(0.1)
        
        p = text_frame.paragraphs[0]
        p.text = f"🔥 {title}: "
        p.font.size = Pt(14)
        p.font.bold = True
        p.font.color.rgb = RGBColor(255, 255, 255)
        
        run = p.add_run()
        run.text = desc
        run.font.size = Pt(12)
        run.font.bold = False
        run.font.color.rgb = RGBColor(255, 255, 255)
        
        y_pos += 0.7

def add_conclusion_slide(prs):
    """Conclusion slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Background
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(0, 51, 102)
    
    # Title
    title_box = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(1.5))
    title_frame = title_box.text_frame
    title_frame.text = "Marketing is Essential"
    title_para = title_frame.paragraphs[0]
    title_para.alignment = PP_ALIGN.CENTER
    title_para.font.size = Pt(54)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)
    
    # Key takeaway box
    box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(1.5), Inches(3.8), Inches(7), Inches(2)
    )
    box.fill.solid()
    box.fill.fore_color.rgb = RGBColor(255, 204, 0)
    box.line.color.rgb = RGBColor(255, 255, 255)
    box.line.width = Pt(3)
    
    text_frame = box.text_frame
    text_frame.word_wrap = True
    text_frame.margin_left = Inches(0.3)
    text_frame.margin_top = Inches(0.3)
    text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    
    p = text_frame.paragraphs[0]
    p.text = "Key Takeaway:"
    p.font.size = Pt(24)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0, 51, 102)
    p.alignment = PP_ALIGN.CENTER
    p.space_after = Pt(15)
    
    p = text_frame.add_paragraph()
    p.text = "Marketing connects businesses with customers,\ncreates value, and drives growth through\nstrategic communication and relationship building."
    p.font.size = Pt(18)
    p.font.color.rgb = RGBColor(0, 51, 102)
    p.alignment = PP_ALIGN.CENTER
    p.line_spacing = 1.4

def main():
    """Create the presentation"""
    print("Creating 3D Marketing Presentation...")
    
    # Create presentation
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # Add all slides
    print("Adding Title Slide...")
    add_title_slide(prs)
    
    print("Adding Definition Slide...")
    add_definition_slide(prs)
    
    print("Adding 4 Ps Slide...")
    add_4ps_slide(prs)
    
    print("Adding Types of Marketing Slide...")
    add_types_slide(prs)
    
    print("Adding Strategy Slide...")
    add_strategy_slide(prs)
    
    print("Adding Digital Marketing Slide...")
    add_digital_marketing_slide(prs)
    
    print("Adding Benefits Slide...")
    add_benefits_slide(prs)
    
    print("Adding Trends Slide...")
    add_trends_slide(prs)
    
    print("Adding Conclusion Slide...")
    add_conclusion_slide(prs)
    
    # Save presentation
    output_file = '/vercel/sandbox/Marketing_3D_Presentation.pptx'
    prs.save(output_file)
    print(f"\n✅ Presentation created successfully: {output_file}")
    print(f"📊 Total slides: {len(prs.slides)}")
    print("\nSlide Contents:")
    print("1. Title: MARKETING - The Art and Science of Creating Value")
    print("2. What is Marketing? - Definition and core concepts")
    print("3. The 4 Ps of Marketing Mix - Product, Price, Place, Promotion")
    print("4. Types of Marketing - Digital, Traditional, Content, Social Media, etc.")
    print("5. Marketing Strategy Framework - 6-step process")
    print("6. Digital Marketing Channels - SEO, SEM, Social Media, Email, etc.")
    print("7. Why Marketing Matters - Benefits and importance")
    print("8. Modern Marketing Trends 2025 - AI, Video, Personalization, etc.")
    print("9. Conclusion - Key takeaways")

if __name__ == "__main__":
    main()
