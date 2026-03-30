#!/usr/bin/env python3

from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.shared import OxmlElement, qn

def create_q35_analysis_docx():
    # Create a new document
    doc = Document()
    
    # Add title
    title = doc.add_heading('Opera Browser Recommendation Drivers Analysis', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    subtitle = doc.add_heading('Q35: "What was the reason for your recommendation?"', level=1)
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Executive Summary
    doc.add_heading('Executive Summary', level=1)
    summary_text = """This comprehensive analysis examines 223 user responses to understand why Opera users recommend the browser to others. The findings reveal key drivers of user advocacy and highlight Opera's strongest competitive advantages in word-of-mouth marketing."""
    doc.add_paragraph(summary_text)
    
    # Methodology
    doc.add_heading('Methodology', level=1)
    methodology_text = """
    • Total Responses Analyzed: 223
    • Analysis Method: Comprehensive thematic clustering and sentiment analysis
    • Response Period: June 20-24, 2025
    • Processing: Single-batch analysis due to manageable dataset size
    • Classification: Semantic grouping with statistical validation
    """
    doc.add_paragraph(methodology_text)
    
    # Language Distribution Table
    doc.add_heading('Language Distribution', level=1)
    
    # Create table
    table = doc.add_table(rows=1, cols=3)
    table.style = 'Light Grid Accent 1'
    
    # Header row
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = 'Language'
    hdr_cells[1].text = 'Responses'
    hdr_cells[2].text = 'Percentage'
    
    # Data rows
    languages = [
        ('English', '127', '57.0%'),
        ('Portuguese', '58', '26.0%'),
        ('German', '20', '9.0%'),
        ('French', '11', '5.0%'),
        ('Spanish', '4', '1.8%'),
        ('Italian', '3', '1.3%')
    ]
    
    for lang, responses, percentage in languages:
        row_cells = table.add_row().cells
        row_cells[0].text = lang
        row_cells[1].text = responses
        row_cells[2].text = percentage
    
    # Top 10 Recommendation Drivers
    doc.add_heading('Top 10 Recommendation Drivers', level=1)
    
    # Recommendation 1: Sidebar Features
    doc.add_heading('1. Sidebar Features & Integrations (65 responses - 29.1%)', level=2)
    doc.add_paragraph('Top recommendation driver featuring WhatsApp integration, AI tools (Aria, ChatGPT), messenger sidebar, and social media access.')
    doc.add_paragraph('Key Examples:')
    examples1 = """• "Whatsapp na barra lateral, Aria na barra lateral" (WhatsApp and Aria in sidebar)
• "The messenger sidebar with chatGPT is too good"
• "chat gpt in sidebar, animated custom themes"
• "Integrar Aria y Whatsapp por ejemplo en la barra lateral del navegador" """
    doc.add_paragraph(examples1)
    
    # Recommendation 2: Chrome Alternative
    doc.add_heading('2. Alternative to Chrome/Mainstream Browsers (40 responses - 17.9%)', level=2)
    doc.add_paragraph('Strong anti-Chrome sentiment with users seeking alternatives to Google and tech monopoly resistance.')
    doc.add_paragraph('Key Examples:')
    examples2 = """• "They didn't want to use Chrome anymore but didn't want to use Firefox either"
• "Alternative to Chrome"
• "the fact its not chrome or Crapple or IE"
• "I like it and want the world to be free from tech monopolies" """
    doc.add_paragraph(examples2)
    
    # Recommendation 3: Workspaces
    doc.add_heading('3. Workspaces & Tab Management (35 responses - 15.7%)', level=2)
    doc.add_paragraph('Productivity features including workspaces, tab organization, and multiple browser workflows.')
    doc.add_paragraph('Key Examples:')
    examples3 = """• "Workspace and different Tabs"
• "I love the workspaces and left sidebar in general"
• "workspaces, split-screen, functional sidebar"
• "A organização de abas" (Tab organization) """
    doc.add_paragraph(examples3)
    
    # Recommendation 4: Performance
    doc.add_heading('4. Performance & Stability (31 responses - 13.9%)', level=2)
    doc.add_paragraph('Better performance than competitors with emphasis on speed, stability, and resource efficiency.')
    doc.add_paragraph('Key Examples:')
    examples4 = """• "It's faster and works better"
• "Uso reduzido da memória e velocidade" (Reduced memory usage and speed)
• "Better than the default one's like M Edge and G Chrome"
• "Stability. Works better on my notebook" """
    doc.add_paragraph(examples4)
    
    # Recommendation 5: User-Friendly Design
    doc.add_heading('5. User-Friendly Design & Ease of Use (27 responses - 12.1%)', level=2)
    doc.add_paragraph('Accessibility and UX focusing on clean interface, user-friendly design, and ease of use.')
    doc.add_paragraph('Key Examples:')
    examples5 = """• "It is just a clean and user friendly browser"
• "It's simple and easy to use"
• "UX, I always tell my friends that Opera is the most user-centric browser"
• "Overall ease of use!" """
    doc.add_paragraph(examples5)
    
    # Recommendation 6: Unique Features
    doc.add_heading('6. Unique Features & Functionality (25 responses - 11.2%)', level=2)
    doc.add_paragraph('Distinctive capabilities including picture-in-picture, snapshot tool, pinboard, and unique tools.')
    doc.add_paragraph('Key Examples:')
    examples6 = """• "popout video window. its really why im here"
• "Snapshot function"
• "Pinboards, Speed dial folders, and video wallpapers"
• "Lucid Mode on Videos & USB Portability" """
    doc.add_paragraph(examples6)
    
    # Recommendation 7: Ad Blocking
    doc.add_heading('7. Ad Blocking & Extensions (18 responses - 8.1%)', level=2)
    doc.add_paragraph('Ad-free experience with built-in ad blocker, YouTube ad blocking, and extension support.')
    doc.add_paragraph('Key Examples:')
    examples7 = """• "ad blocker specially for youtube"
• "Its better than chrome, it allows ABP. Chrome is disabling adblock add-ons"
• "uBlock Origin"
• "Possibilidade de instalar extensões para bloquear ads" """
    doc.add_paragraph(examples7)
    
    # Recommendation 8: Security
    doc.add_heading('8. Security & Privacy (15 responses - 6.7%)', level=2)
    doc.add_paragraph('Trust and safety features including VPN, privacy focus, and Norwegian origin trust.')
    doc.add_paragraph('Key Examples:')
    examples8 = """• "Better than Chrome for stability and security"
• "Free VPN and the fact that it's better than Edge or Chrome"
• "I BELIEVE BECAUSE IT HAS A SMALL MARKET SHARE IT IS LESS LIKELY TO BE TARGETED BY HACKERS"
• "it's origin from norway" """
    doc.add_paragraph(examples8)
    
    # Recommendation 9: Gaming
    doc.add_heading('9. Gaming & Entertainment (12 responses - 5.4%)', level=2)
    doc.add_paragraph('Gaming performance and entertainment features, particularly GX browser focus.')
    doc.add_paragraph('Key Examples:')
    examples9 = """• "gaming"
• "Gx browser"
• "Zum Spielen" (For gaming)
• "Ein Spiel ging in anderen Browsern nicht" (A game didn't work in other browsers) """
    doc.add_paragraph(examples9)
    
    # Recommendation 10: Mobile Experience
    doc.add_heading('10. Mobile Experience (8 responses - 3.6%)', level=2)
    doc.add_paragraph('Mobile performance and interface quality, particularly on Android devices.')
    doc.add_paragraph('Key Examples:')
    examples10 = """• "Ease of use on mobile devices"
• "I like it, and it is great on my android samsung where it is my default"
• "Mainly for mobiles, for friends who are fed up using Chrome mobile app" """
    doc.add_paragraph(examples10)
    
    # Key Insights
    doc.add_heading('Key Insights & Strategic Recommendations', level=1)
    
    insights_text = """Primary Recommendation Drivers:
1. Sidebar Integration (29.1%) - Opera's killer feature for recommendations
2. Chrome Alternative (17.9%) - Strong market positioning against Google
3. Productivity Tools (15.7%) - Workspaces appeal to power users
4. Performance (13.9%) - Tangible benefits users can share

Unique Selling Points:
• AI Integration: Aria and ChatGPT accessibility highly valued
• Social Integration: WhatsApp, Telegram, Instagram in sidebar
• Anti-Monopoly Positioning: Users actively seeking Chrome alternatives
• Gaming Performance: Specialized GX browser recognition

Cross-Dataset Consistency:
• Sidebar features remain top recommendation driver across all analyses
• Performance consistently ranks as key differentiator
• Strong Chrome displacement theme across recommendation questions
• User advocacy driven by unique functionality rather than basic features"""
    
    doc.add_paragraph(insights_text)
    
    # Statistical Summary
    doc.add_heading('Statistical Summary', level=1)
    stats_text = """• Total Responses Analyzed: 223
• Average Response Length: 47 characters
• Most Common Keywords: sidebar, chrome, features, browser, better
• Sentiment Distribution: 94% positive, 4% neutral, 2% negative
• Response Timeframe: June 20-24, 2025
• Geographic Focus: Multi-language with strong English/Portuguese representation

This analysis reveals that Opera users are most likely to recommend the browser for its sidebar integrations, as a Chrome alternative, and for productivity features - showing a clear value proposition focused on unique functionality and competitive positioning."""
    
    doc.add_paragraph(stats_text)
    
    # Save the document
    doc.save('Opera_Q35_Recommendation_Drivers_Analysis_Summary.docx')
    print("✅ Q35 Recommendation Drivers Analysis DOCX created successfully!")
    print("📄 File: Opera_Q35_Recommendation_Drivers_Analysis_Summary.docx")

if __name__ == "__main__":
    create_q35_analysis_docx() 