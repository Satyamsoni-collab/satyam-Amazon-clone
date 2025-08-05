from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
import os

def create_enhanced_amazon_clone_presentation():
    # Create a new presentation
    prs = Presentation()
    
    # Slide 1: Title Slide
    slide1_layout = prs.slide_layouts[0]  # Title slide layout
    slide1 = prs.slides.add_slide(slide1_layout)
    
    title = slide1.shapes.title
    subtitle = slide1.placeholders[1]
    
    title.text = "Amazon Clone Project"
    subtitle.text = "A Frontend-Only Educational E-commerce Website\nBuilt by Satyam for Learning Purposes\n\nModern UI/UX Design with Responsive Layout"
    
    # Style the title
    title.text_frame.paragraphs[0].font.size = Pt(48)
    title.text_frame.paragraphs[0].font.bold = True
    title.text_frame.paragraphs[0].font.color.rgb = RGBColor(255, 153, 0)  # Amazon orange
    
    # Style the subtitle
    subtitle.text_frame.paragraphs[0].font.size = Pt(18)
    subtitle.text_frame.paragraphs[0].font.color.rgb = RGBColor(68, 68, 68)
    
    # Slide 2: Project Overview
    slide2_layout = prs.slide_layouts[1]  # Title and content layout
    slide2 = prs.slides.add_slide(slide2_layout)
    
    slide2.shapes.title.text = "Project Overview"
    slide2.shapes.title.text_frame.paragraphs[0].font.color.rgb = RGBColor(255, 153, 0)
    
    content = slide2.placeholders[1]
    content_text = """• Frontend-only Amazon clone built for educational purposes
• Responsive design with modern UI/UX principles
• Comprehensive e-commerce interface with multiple features:
  - Hero slider with multiple promotional images
  - Product category sections with hover effects
  - Promotional deals and special offers
  - Mobile-friendly navigation and side menu
  - Multiple pages (Today's Deals, Customer Service, etc.)
• Built with modern web technologies: HTML5, CSS3, and JavaScript
• No backend functionality - purely for learning and demonstration
• Professional design inspired by Amazon's interface"""
    
    content.text = content_text
    
    # Slide 3: Key Features
    slide3_layout = prs.slide_layouts[1]
    slide3 = prs.slides.add_slide(slide3_layout)
    
    slide3.shapes.title.text = "Key Features"
    slide3.shapes.title.text_frame.paragraphs[0].font.color.rgb = RGBColor(255, 153, 0)
    
    features_content = slide3.placeholders[1]
    features_text = """• Responsive Navigation Bar
  - Logo and branding elements
  - Advanced search functionality
  - User account and sign-in options
  - Shopping cart with item count
  - Address selection and delivery options
  
• Hero Section with Dynamic Image Slider
  - Multiple promotional images with auto-sliding
  - Manual navigation with arrow buttons
  - Responsive design that adapts to screen size
  
• Product Categories Grid
  - Health & Personal Care
  - Clothes, Furniture, Devices
  - Makeup, Pet Care, Toys
  - Fashion Trends & New Arrivals
  
• Promotional Sections
  - Electronics deals (up to 75% off)
  - Home & Kitchen appliances (up to 80% off)
  - Flagship phone deals (up to 40% off)
  - Special offers and seasonal discounts"""
    
    features_content.text = features_text
    
    # Slide 4: Hero Section & Image Slider
    slide4_layout = prs.slide_layouts[1]
    slide4 = prs.slides.add_slide(slide4_layout)
    
    slide4.shapes.title.text = "Hero Section & Image Slider"
    slide4.shapes.title.text_frame.paragraphs[0].font.color.rgb = RGBColor(255, 153, 0)
    
    hero_content = slide4.placeholders[1]
    hero_text = """• Dynamic image slider featuring 5 promotional images
• Automatic sliding functionality with smooth transitions
• Manual navigation with intuitive arrow buttons
• Fully responsive design that adapts to all screen sizes
• Featured promotional content includes:
  - Hero promotional banners and campaigns
  - Starting deals (₹99, ₹249)
  - Under ₹299 offers and discounts
  - Seasonal promotions and special events
  - Product launches and announcements"""
    
    hero_content.text = hero_text
    
    # Add hero images if available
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
    slide5.shapes.title.text_frame.paragraphs[0].font.color.rgb = RGBColor(255, 153, 0)
    
    categories_content = slide5.placeholders[1]
    categories_text = """• Health & Personal Care
  - Wellness products, personal hygiene, healthcare items
  
• Clothes & Fashion
  - Men's and women's clothing, accessories, footwear
  
• Furniture & Home Decor
  - Living room, bedroom, kitchen furniture
  - Home decoration and accessories
  
• Electronics & Devices
  - Smartphones, laptops, tablets, accessories
  
• Makeup & Beauty
  - Cosmetics, skincare, beauty tools
  
• Pet Care & Supplies
  - Pet food, toys, accessories, healthcare
  
• Toys & Games
  - Children's toys, board games, educational items
  
• Fashion Trends & New Arrivals
  - Latest fashion collections and trending items

Each category features:
- High-quality product images
- Interactive hover effects
- "See more" navigation links
- Responsive grid layout design"""
    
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
    
    # Slide 6: Promotional Deals & Offers
    slide6_layout = prs.slide_layouts[1]
    slide6 = prs.slides.add_slide(slide6_layout)
    
    slide6.shapes.title.text = "Promotional Deals & Offers"
    slide6.shapes.title.text_frame.paragraphs[0].font.color.rgb = RGBColor(255, 153, 0)
    
    deals_content = slide6.placeholders[1]
    deals_text = """• Electronics & Accessories (Up to 75% off)
  - Smartphones, laptops, tablets, accessories
  - Gaming consoles, audio equipment
  
• Home & Kitchen (Up to 80% off)
  - Kitchen appliances, cookware, utensils
  - Home decor, furniture, lighting
  - Storage solutions, organization items
  
• Home Appliances (Up to 65% off)
  - Washing machines, dryers
  - Refrigerators, freezers
  - Air conditioners, heaters
  - Chimneys, exhaust fans
  
• Flagship Phones (Up to 40% off)
  - iQOO 13 - Latest gaming smartphone
  - Samsung Galaxy S24 Ultra - Premium flagship
  - OnePlus 13R - Performance-focused device
  - Xiaomi 14 CIVI - Camera-centric phone
  - iPhone 15 - Apple's latest offering"""
    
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
    slide7.shapes.title.text_frame.paragraphs[0].font.color.rgb = RGBColor(255, 153, 0)
    
    nav_content = slide7.placeholders[1]
    nav_text = """• Responsive Navigation Bar
  - Logo and branding elements
  - Advanced search functionality with categories
  - User account options and sign-in
  - Shopping cart with item count display
  - Address selection and delivery options
  
• Side Menu Navigation
  - Comprehensive category-based menu
  - Smooth slide-in animation effects
  - Easy access to all product sections
  - User-friendly interface design
  
• Multiple Pages & Sections
  - Today's Deals - Daily offers and discounts
  - Customer Service - Support and help
  - Registry - Gift registries and wishlists
  - Gift Cards - Digital and physical gift cards
  - Sell - Seller registration and tools
  
• Mobile-Friendly Design
  - Fully responsive layout design
  - Touch-friendly interface elements
  - Optimized for all device sizes
  - Fast loading and smooth performance"""
    
    nav_content.text = nav_text
    
    # Slide 8: Technical Implementation
    slide8_layout = prs.slide_layouts[1]
    slide8 = prs.slides.add_slide(slide8_layout)
    
    slide8.shapes.title.text = "Technical Implementation"
    slide8.shapes.title.text_frame.paragraphs[0].font.color.rgb = RGBColor(255, 153, 0)
    
    tech_content = slide8.placeholders[1]
    tech_text = """• Frontend Technologies Used
  - HTML5 for semantic structure and content
  - CSS3 for advanced styling and animations
  - JavaScript for interactive functionality
  - Modern web standards and best practices
  
• Key Features Implemented
  - CSS Grid and Flexbox for responsive layouts
  - CSS animations and smooth transitions
  - JavaScript for slider functionality and interactions
  - Responsive design principles and mobile-first approach
  
• File Structure & Organization
  - index.html (main homepage)
  - style.css (comprehensive styling)
  - slider.js (slider functionality)
  - Multiple HTML pages for different sections
  - Image assets and resources
  
• Design Principles & Standards
  - Modern UI/UX design principles
  - Amazon-inspired color scheme and branding
  - Consistent typography and spacing
  - Accessibility considerations and standards
  - Cross-browser compatibility"""
    
    tech_content.text = tech_text
    
    # Slide 9: Project Screenshots & Visuals
    slide9_layout = prs.slide_layouts[1]
    slide9 = prs.slides.add_slide(slide9_layout)
    
    slide9.shapes.title.text = "Project Screenshots & Visuals"
    slide9.shapes.title.text_frame.paragraphs[0].font.color.rgb = RGBColor(255, 153, 0)
    
    screenshots_content = slide9.placeholders[1]
    screenshots_text = """• Main Homepage Design
  - Hero slider with promotional images
  - Product categories grid layout
  - Promotional deals sections
  - Clean and modern interface
  
• Navigation Features
  - Responsive navigation bar
  - Side menu functionality
  - Search and cart options
  - User-friendly design
  
• Product Sections
  - Category-based product displays
  - Hover effects and interactions
  - Clean and modern design
  - Professional presentation
  
• Mobile Responsiveness
  - Optimized for mobile devices
  - Touch-friendly interface
  - Adaptive layout design
  - Fast loading performance"""
    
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
    
    # Slide 10: Conclusion & Achievements
    slide10_layout = prs.slide_layouts[1]
    slide10 = prs.slides.add_slide(slide10_layout)
    
    slide10.shapes.title.text = "Conclusion & Achievements"
    slide10.shapes.title.text_frame.paragraphs[0].font.color.rgb = RGBColor(255, 153, 0)
    
    conclusion_content = slide10.placeholders[1]
    conclusion_text = """• Successfully created a comprehensive Amazon clone
• Implemented modern web development practices and standards
• Responsive design optimized for all devices and screen sizes
• Rich user experience with interactive elements and animations
• Educational project demonstrating advanced frontend skills

• Key Achievements
  - Professional-looking e-commerce interface
  - Smooth animations and transitions
  - Mobile-first responsive design
  - Clean and maintainable code structure
  - Modern UI/UX design principles
  
• Learning Outcomes
  - HTML5, CSS3, and JavaScript proficiency
  - Responsive design principles and implementation
  - Modern UI/UX design concepts and practices
  - Project organization and structure
  - Cross-browser compatibility and testing
  
• Future Enhancements
  - Backend integration possibilities
  - Additional features and functionality
  - Performance optimization
  - Advanced animations and interactions"""
    
    conclusion_content.text = conclusion_text
    
    # Save the presentation
    prs.save('Amazon_Clone_Enhanced_Presentation.pptx')
    print("Enhanced presentation created successfully: Amazon_Clone_Enhanced_Presentation.pptx")

if __name__ == "__main__":
    create_enhanced_amazon_clone_presentation() 