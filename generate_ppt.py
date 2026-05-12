"""
PowerPoint Generator: Justice in Human-to-Human Relationships
This script creates a 12-slide presentation on justice in human relationships.
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

# Create presentation object
prs = Presentation()
prs.slide_width = Inches(10)
prs.slide_height = Inches(7.5)

# Define color scheme
TITLE_COLOR = RGBColor(0, 51, 102)  # Dark blue
ACCENT_COLOR = RGBColor(0, 102, 204)  # Light blue
TEXT_COLOR = RGBColor(40, 40, 40)  # Dark gray
BG_COLOR = RGBColor(245, 245, 245)  # Light gray

def add_title_slide(prs, title, subtitle=""):
    """Add a title slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank layout
    
    # Add background
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = TITLE_COLOR
    
    # Add title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(2.5), Inches(9), Inches(1.5))
    title_frame = title_box.text_frame
    title_frame.word_wrap = True
    p = title_frame.paragraphs[0]
    p.text = title
    p.font.size = Pt(54)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)
    p.alignment = PP_ALIGN.CENTER
    
    # Add subtitle
    if subtitle:
        subtitle_box = slide.shapes.add_textbox(Inches(0.5), Inches(4.2), Inches(9), Inches(1))
        subtitle_frame = subtitle_box.text_frame
        p = subtitle_frame.paragraphs[0]
        p.text = subtitle
        p.font.size = Pt(28)
        p.font.color.rgb = ACCENT_COLOR
        p.alignment = PP_ALIGN.CENTER
    
    # Add footer (date & name placeholder)
    footer_box = slide.shapes.add_textbox(Inches(0.5), Inches(6.8), Inches(9), Inches(0.5))
    footer_frame = footer_box.text_frame
    p = footer_frame.paragraphs[0]
    p.text = "[Your Name] | [Date]"
    p.font.size = Pt(14)
    p.font.color.rgb = RGBColor(200, 200, 200)
    p.alignment = PP_ALIGN.CENTER
    
    return slide

def add_content_slide(prs, title, content_list, image_path=None):
    """Add a content slide with title and bullet points"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank layout
    
    # Add background
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(255, 255, 255)
    
    # Add title bar
    title_shape = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(10), Inches(1))
    title_shape.fill.solid()
    title_shape.fill.fore_color.rgb = TITLE_COLOR
    title_shape.line.color.rgb = TITLE_COLOR
    
    # Add title text
    title_frame = title_shape.text_frame
    title_frame.clear()
    p = title_frame.paragraphs[0]
    p.text = title
    p.font.size = Pt(40)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)
    p.alignment = PP_ALIGN.LEFT
    title_frame.margin_left = Inches(0.3)
    title_frame.margin_top = Inches(0.15)
    
    # Add content
    if image_path:
        # Add image on the right
        left = Inches(5)
        top = Inches(1.5)
        height = Inches(5)
        slide.shapes.add_picture(image_path, left, top, height=height)
        content_width = Inches(4.5)
    else:
        content_width = Inches(9)
    
    content_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.5), content_width, Inches(5.5))
    text_frame = content_box.text_frame
    text_frame.word_wrap = True
    
    for i, point in enumerate(content_list):
        if i == 0:
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()
        
        p.text = point
        p.level = 0
        p.font.size = Pt(18)
        p.font.color.rgb = TEXT_COLOR
        p.space_before = Pt(6)
        p.space_after = Pt(6)
    
    return slide

# Slide 1: Title Slide
add_title_slide(prs, "Justice in Human-to-Human Relationships", 
                "Building Fair, Equitable, and Respectful Interactions")

# Slide 2: Introduction
add_content_slide(prs, "Introduction: What is Justice?",
    [
        "• Justice: Fair, impartial treatment based on moral principles",
        "• In human relationships, justice means:",
        "  - Treating others with respect and dignity",
        "  - Ensuring fairness in interactions",
        "  - Recognizing equal human worth",
        "• Why it matters: Foundation for trust, peace, and harmony"
    ])

# Slide 3: Historical Perspective
add_content_slide(prs, "Historical Perspective",
    [
        "• Ancient philosophy: Aristotle, Plato on virtue and fairness",
        "• Religious traditions: Golden Rule across cultures",
        "• Enlightenment era: Rights and equality concepts",
        "• Modern era: Human rights movements",
        "• Key evolution: From hierarchical to egalitarian views of justice",
        "• Lesson: Justice is a constantly evolving concept"
    ])

# Slide 4: Core Principles of Justice
add_content_slide(prs, "Core Principles of Justice",
    [
        "• Fairness: Equal treatment for equal situations",
        "• Equality: Recognizing inherent human dignity",
        "• Respect: Valuing others' rights and boundaries",
        "• Empathy: Understanding and acknowledging others' perspectives",
        "• Accountability: Taking responsibility for our actions",
        "• Transparency: Honest and open communication"
    ])

# Slide 5: Justice in Daily Life
add_content_slide(prs, "Justice in Daily Life",
    [
        "• Workplace: Fair pay, equal opportunities, no discrimination",
        "• Family: Listening to all members, fair conflict resolution",
        "• Friendship: Loyalty, honesty, and mutual respect",
        "• Community: Supporting those in need, collective responsibility",
        "• Education: Equal access, inclusive environments",
        "• Examples: Standing up against injustice, helping the vulnerable"
    ])

# Slide 6: Challenges to Justice
add_content_slide(prs, "Challenges to Achieving Justice",
    [
        "• Bias and prejudice: Personal and systemic discrimination",
        "• Power imbalances: Unequal influence in relationships",
        "• Self-interest: Prioritizing personal gain over fairness",
        "• Lack of empathy: Inability to understand others' experiences",
        "• Miscommunication: Misunderstandings and conflict",
        "• Structural barriers: Systemic inequalities that perpetuate injustice"
    ])

# Slide 7: Strategies for Promoting Justice
add_content_slide(prs, "Strategies for Promoting Justice",
    [
        "• Active listening: Hear without judgment",
        "• Open communication: Express concerns respectfully",
        "• Conflict resolution: Find mutually beneficial solutions",
        "• Perspective-taking: Consider others' viewpoints",
        "• Accountability: Admit mistakes and make amends",
        "• Education: Learn about diverse experiences and viewpoints"
    ])

# Slide 8: Role of Society
add_content_slide(prs, "Role of Families, Communities & Organizations",
    [
        "• Families: Model justice through fair treatment of all members",
        "• Communities: Create inclusive spaces and support systems",
        "• Organizations: Establish fair policies and practices",
        "• Institutions: Uphold laws and protect rights",
        "• Collective responsibility: Everyone plays a role in promoting justice",
        "• Social change: Movements that challenge injustice and create reform"
    ])

# Slide 9: Case Studies & Examples
add_content_slide(prs, "Case Studies & Real-Life Examples",
    [
        "• Civil Rights Movement: Fighting systemic racial injustice",
        "• Women's Rights: Advocating for equal treatment and opportunities",
        "• Environmental Justice: Protecting communities from pollution",
        "• Workplace fairness: Addressing wage gaps and discrimination",
        "• Personal resolution: Individuals standing up against bullying",
        "• Restorative justice: Healing relationships after harm"
    ])

# Slide 10: Role of Law
add_content_slide(prs, "The Role of Law in Justice",
    [
        "• Legal frameworks: Establish standards for justice",
        "• Human rights laws: Protect fundamental freedoms",
        "• Anti-discrimination laws: Prevent unfair treatment",
        "• Justice systems: Provide mechanisms for redress",
        "• Accountability measures: Hold wrongdoers responsible",
        "• Note: Laws reflect but cannot replace moral commitment to justice"
    ])

# Slide 11: Conclusion
add_content_slide(prs, "Conclusion: Our Responsibility",
    [
        "• Justice is not automatic—it requires conscious effort",
        "• Each person has a role in promoting fair relationships",
        "• Small actions matter: Treating others with respect and fairness",
        "• Challenge injustice: Speak up when you witness unfair treatment",
        "• Build bridges: Listen, understand, and grow together",
        "• Vision: A world of just, equitable human relationships"
    ])

# Slide 12: Questions & Discussion
slide = prs.slides.add_slide(prs.slide_layouts[6])
background = slide.background
fill = background.fill
fill.solid()
fill.fore_color.rgb = ACCENT_COLOR

# Title
title_box = slide.shapes.add_textbox(Inches(0.5), Inches(2), Inches(9), Inches(2))
title_frame = title_box.text_frame
title_frame.word_wrap = True
p = title_frame.paragraphs[0]
p.text = "Questions & Discussion"
p.font.size = Pt(60)
p.font.bold = True
p.font.color.rgb = RGBColor(255, 255, 255)
p.alignment = PP_ALIGN.CENTER

# Subtitle
subtitle_box = slide.shapes.add_textbox(Inches(0.5), Inches(4.5), Inches(9), Inches(2))
subtitle_frame = subtitle_box.text_frame
p = subtitle_frame.paragraphs[0]
p.text = "Thank you for your attention.\nLet's discuss how we can promote justice together."
p.font.size = Pt(24)
p.font.color.rgb = RGBColor(255, 255, 255)
p.alignment = PP_ALIGN.CENTER

# Save presentation
output_filename = "Justice_in_Human_Relationships.pptx"
prs.save(output_filename)
print(f"✓ Presentation created successfully: {output_filename}")
print("• 12 slides with comprehensive content")
print("• Professional color scheme (Blue and White)")
print("• Ready for customization with images")
print("\nNext steps:")
print("1. Open the file in Microsoft PowerPoint or LibreOffice Impress")
print("2. Add relevant images to each slide")
print("3. Customize colors and fonts as needed")
print("4. Add speaker notes for presentation delivery")
