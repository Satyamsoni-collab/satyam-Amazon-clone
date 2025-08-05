from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
import os

def create_amazon_clone_presentation():
    # Create a new presentation
    prs = Presentation()
    
    # Slide 1: Title Slide
    slide1_layout = prs.slide_layouts[0]  # Title slide layout
    slide1 = prs.slides.add_slide(slide1_layout)
    
    title = slide1.shapes.title
    subtitle = slide1.placeholders[1]
    
    title.text = "Amazon Clone Project"
    subtitle.text = "A Frontend-Only Educational E-commerce Website\nBuilt by Satyam for Learning Purposes"
    
    # Style the title
    title.text_frame.paragraphs[0].font.size = Pt(44)
    title.text_frame.paragraphs[0].font.bold = True
    title.text_frame.paragraphs[0].font.color.rgb = RGBColor(255, 153, 0)  # Amazon orange
    
    # Slide 2: Project Overview
    slide2_layout = prs.slide_layouts[1]  # Title and content layout
    slide2 = prs.slides.add_slide(slide2_layout)
    
    slide2.shapes.title.text = "Project Overview"
    
    content = slide2.placeholders[1]
    content_text = """• Frontend-only Amazon clone built for educational purposes
• Responsive design with modern UI/UX
• Features include:
  - Hero slider with multiple images
  - Product category sections
  - Promotional deals and offers
  - Mobile-friendly navigation
  - Side menu functionality
  - Multiple pages (Today's Deals, Customer Service, etc.)
• Built with HTML5, CSS3, and JavaScript
• No backend functionality - purely for learning"""
    
    content.text = content_text
    
    # Slide 3: Key Features
    slide3_layout = prs.slide_layouts[1]
    slide3 = prs.slides.add_slide(slide3_layout)
    
    slide3.shapes.title.text = "Key Features"
    
    features_content = slide3.placeholders[1]
    features_text = """• Responsive Navigation Bar
  - Logo, search functionality, sign-in, cart
  - Address selection and delivery options
  
• Hero Section with Image Slider
  - Multiple promotional images
  - Auto-sliding functionality
  - Navigation buttons
  
• Product Categories
  - Health & Personal Care
  - Clothes, Furniture, Devices
  - Makeup, Pet Care, Toys
  - Fashion Trends
  
• Promotional Sections
  - Electronics deals (up to 75% off)
  - Home & Kitchen appliances
  - Flagship phone deals
  - Special offers and discounts"""
    
    features_content.text = features_text
    
    # Slide 4: Hero Section
    slide4_layout = prs.slide_layouts[1]
    slide4 = prs.slides.add_slide(slide4_layout)
    
    slide4.shapes.title.text = "Hero Section & Image Slider"
    
    hero_content = slide4.placeholders[1]
    hero_text = """• Dynamic image slider with 5 promotional images
• Automatic sliding functionality
• Manual navigation with arrow buttons
• Responsive design that adapts to screen size
• Images include:
  - Hero promotional banners
  - Starting deals (₹99, ₹249)
  - Under ₹299 offers
  - Seasonal promotions"""
    
    hero_content.text = hero_text
    
    # Add hero image if available
    if os.path.exists('hero1.webp'):
        try:
            left = Inches(6)
            top = Inches(2.5)
            width = Inches(3)
            height = Inches(2)
            slide4.shapes.add_picture('hero1.webp', left, top, width, height)
        except:
            pass
    
    # Slide 5: Product Categories
    slide5_layout = prs.slide_layouts[1]
    slide5 = prs.slides.add_slide(slide5_layout)
    
    slide5.shapes.title.text = "Product Categories"
    
    categories_content = slide5.placeholders[1]
    categories_text = """• Health & Personal Care
• Clothes & Fashion
• Furniture & Home Decor
• Electronics & Devices
• Makeup & Beauty
• Pet Care & Supplies
• Toys & Games
• Fashion Trends & New Arrivals

Each category features:
- Relevant product images
- Hover effects
- "See more" links
- Responsive grid layout"""
    
    categories_content.text = categories_text
    
    # Add category images if available
    if os.path.exists('box1_image.jpg'):
        try:
            left = Inches(6)
            top = Inches(2.5)
            width = Inches(1.5)
            height = Inches(1.5)
            slide5.shapes.add_picture('box1_image.jpg', left, top, width, height)
        except:
            pass
    
    # Slide 6: Promotional Deals
    slide6_layout = prs.slide_layouts[1]
    slide6 = prs.slides.add_slide(slide6_layout)
    
    slide6.shapes.title.text = "Promotional Deals & Offers"
    
    deals_content = slide6.placeholders[1]
    deals_text = """• Electronics & Accessories (Up to 75% off)
  - Smartphones, laptops, accessories
  
• Home & Kitchen (Up to 80% off)
  - Kitchen appliances, home decor, furniture
  
• Home Appliances (Up to 65% off)
  - Washing machines, refrigerators
  - Air conditioners, chimneys
  
• Flagship Phones (Up to 40% off)
  - iQOO 13, Samsung Galaxy S24 Ultra
  - OnePlus 13R, Xiaomi 14 CIVI
  - iPhone 15"""
    
    deals_content.text = deals_text
    
    # Add electronics image if available
    if os.path.exists('electronics.jpg'):
        try:
            left = Inches(6)
            top = Inches(2.5)
            width = Inches(2.5)
            height = Inches(1.8)
            slide6.shapes.add_picture('electronics.jpg', left, top, width, height)
        except:
            pass
    
    # Slide 7: Navigation & User Experience
    slide7_layout = prs.slide_layouts[1]
    slide7 = prs.slides.add_slide(slide7_layout)
    
    slide7.shapes.title.text = "Navigation & User Experience"
    
    nav_content = slide7.placeholders[1]
    nav_text = """• Responsive Navigation Bar
  - Logo and branding
  - Search functionality
  - User account options
  - Shopping cart
  
• Side Menu Navigation
  - Category-based menu
  - Smooth slide-in animation
  - Easy access to all sections
  
• Multiple Pages
  - Today's Deals
  - Customer Service
  - Registry
  - Gift Cards
  - Sell
  
• Mobile-Friendly Design
  - Responsive layout
  - Touch-friendly interface
  - Optimized for all devices"""
    
    nav_content.text = nav_text
    
    # Slide 8: Technical Implementation
    slide8_layout = prs.slide_layouts[1]
    slide8 = prs.slides.add_slide(slide8_layout)
    
    slide8.shapes.title.text = "Technical Implementation"
    
    tech_content = slide8.placeholders[1]
    tech_text = """• Frontend Technologies
  - HTML5 for structure
  - CSS3 for styling and animations
  - JavaScript for interactivity
  
• Key Features Implemented
  - CSS Grid and Flexbox for layout
  - CSS animations and transitions
  - JavaScript for slider functionality
  - Responsive design principles
  
• File Structure
  - index.html (main page)
  - style.css (styling)
  - slider.js (slider functionality)
  - Multiple HTML pages
  - Image assets and resources
  
• Design Principles
  - Modern UI/UX design
  - Amazon-inspired color scheme
  - Consistent typography
  - Accessibility considerations"""
    
    tech_content.text = tech_text
    
    # Slide 9: Project Screenshots
    slide9_layout = prs.slide_layouts[1]
    slide9 = prs.slides.add_slide(slide9_layout)
    
    slide9.shapes.title.text = "Project Screenshots"
    
    screenshots_content = slide9.placeholders[1]
    screenshots_text = """• Main Homepage
  - Hero slider with promotional images
  - Product categories grid
  - Promotional deals sections
  
• Navigation Features
  - Responsive navigation bar
  - Side menu functionality
  - Search and cart options
  
• Product Sections
  - Category-based product displays
  - Hover effects and interactions
  - Clean and modern design
  
• Mobile Responsiveness
  - Optimized for mobile devices
  - Touch-friendly interface
  - Adaptive layout"""
    
    screenshots_content.text = screenshots_text
    
    # Add more images if available
    if os.path.exists('hero_image.jpg'):
        try:
            left = Inches(6)
            top = Inches(2.5)
            width = Inches(2.5)
            height = Inches(1.8)
            slide9.shapes.add_picture('hero_image.jpg', left, top, width, height)
        except:
            pass
    
    # Slide 10: Conclusion
    slide10_layout = prs.slide_layouts[1]
    slide10 = prs.slides.add_slide(slide10_layout)
    
    slide10.shapes.title.text = "Conclusion"
    
    conclusion_content = slide10.placeholders[1]
    conclusion_text = """• Successfully created a comprehensive Amazon clone
• Implemented modern web development practices
• Responsive design for all devices
• Rich user experience with interactive elements
• Educational project demonstrating frontend skills

• Key Achievements
  - Professional-looking e-commerce interface
  - Smooth animations and transitions
  - Mobile-first responsive design
  - Clean and maintainable code structure
  
• Learning Outcomes
  - HTML5, CSS3, and JavaScript proficiency
  - Responsive design principles
  - Modern UI/UX design concepts
  - Project organization and structure"""
    
    conclusion_content.text = conclusion_text
    
    # Save the presentation
    prs.save('Amazon_Clone_Presentation.pptx')
    print("Presentation created successfully: Amazon_Clone_Presentation.pptx")

if __name__ == "__main__":
    create_amazon_clone_presentation() 