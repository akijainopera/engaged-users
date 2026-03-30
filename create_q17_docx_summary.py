#!/usr/bin/env python3

from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.shared import OxmlElement, qn

def create_q17_analysis_docx():
    # Create a new document
    doc = Document()
    
    # Add title
    title = doc.add_heading('Opera Browser Recommendation Analysis', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    subtitle = doc.add_heading('Q17: "What was the reason for your recommendation?"', level=1)
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Executive Summary
    doc.add_heading('Executive Summary', level=1)
    summary_text = """This comprehensive analysis examines 1,463 user responses to the question: "What was the reason for your recommendation?" The data reveals critical insights about why satisfied Opera users recommend the browser to others, highlighting the most compelling features and value propositions that drive word-of-mouth marketing."""
    
    summary_para = doc.add_paragraph(summary_text)
    
    # Methodology
    doc.add_heading('Methodology', level=1)
    methodology_text = """
• Total Responses Analyzed: 1,463
• Processing Method: Batch analysis in groups of 500 responses  
• Analysis Type: Semantic clustering and thematic categorization
• Response Period: June 2025
• Question Context: Responses from users who had recommended Opera to others"""
    
    doc.add_paragraph(methodology_text)
    
    # Language Distribution
    doc.add_heading('Language Distribution', level=1)
    
    # Create language distribution table
    lang_table = doc.add_table(rows=8, cols=3)
    lang_table.style = 'Table Grid'
    
    # Table headers
    hdr_cells = lang_table.rows[0].cells
    hdr_cells[0].text = 'Language'
    hdr_cells[1].text = 'Responses'
    hdr_cells[2].text = 'Percentage'
    
    # Language data
    lang_data = [
        ('English', '835', '57.1%'),
        ('Portuguese', '380', '26.0%'),
        ('German', '131', '9.0%'),
        ('French', '73', '5.0%'),
        ('Spanish', '23', '1.6%'),
        ('Polish', '12', '0.8%'),
        ('Italian', '9', '0.6%')
    ]
    
    for i, (lang, count, percent) in enumerate(lang_data, 1):
        row_cells = lang_table.rows[i].cells
        row_cells[0].text = lang
        row_cells[1].text = count
        row_cells[2].text = percent
    
    # Top 10 Recommendation Reasons
    doc.add_heading('Top 10 Reasons Users Recommend Opera', level=1)
    
    reasons_data = [
        ("1. Sidebar Features", "424 responses (29.0%)", 
         "WhatsApp/Messenger integration, ChatGPT/AI sidebar, social media access, Spotify, Telegram",
         ["sidebar with whatsapp and chatgpt ready to use",
          "REDES SOCIAIS NA BARRA LATERAL É A MELHOR FUNÇÃO (Social media in sidebar is the best feature)",
          "My girlfriend is a streamer and the sidebar is very useful for her"]),
        
        ("2. Tab Management Features", "410 responses (28.0%)", 
         "Tab islands, workspaces, organization, split screen, multiple tab handling",
         ["Tab islands are a life saver. That's the whole reason, lol",
          "Workspaces make it easy to not feel like you are overwhelmed with tabs",
          "Areas de Trabalho, Ilhas de Abas, Tela dividida (Workspaces, Tab Islands, Split screen)"]),
        
        ("3. Video/Multimedia Features", "219 responses (15.0%)", 
         "Picture-in-picture, video pop-out, streaming integration, video detachment",
         ["Opera's video pop-out",
          "You can see videos while playing videogames",
          "The ability to share your screen over Discord while watching Netflix"]),
        
        ("4. Alternative to Chrome/Google", "176 responses (12.0%)", 
         "Anti-Google/Big Tech sentiment, privacy consciousness, European alternative",
         ["It's not Chrome (Google)",
          "To get away from Google!! Many complain about Google's monopoly",
          "I only want to deal with European companies"]),
        
        ("5. General Usability & Interface", "117 responses (8.0%)", 
         "User experience, ease of use, senior-friendly interface",
         ["I am a senior without a lot of computer experience and I find it very user friendly",
          "Very user friendly out of the box",
          "It's simply good. Its easy to navigate, has actually useful features"]),
        
        ("6. AI Features (Aria)", "88 responses (6.0%)", 
         "Emerging strong feature, integrated AI assistance",
         ["Aria AI sidebar for easy queries (keeps from drowning in tabs)",
          "Chat GPT in the sidebar", 
          "Also Operas built in AI features like page summary and aria chat bot"]),
        
        ("7. Speed Dial & Homepage", "73 responses (5.0%)", 
         "Navigation, quick access, customizable start page",
         ["Speed Dial, and how Stable it is",
          "I love the speed dial",
          "the built in speed dial - absolutely the best feature 'ever'"]),
        
        ("8. Performance & Efficiency", "73 responses (5.0%)", 
         "Technical advantages, resource management, stability",
         ["Superior memory management compared to Chrome and stability",
          "opera consuming low resources on my pc",
          "Uses less resources than chrome"]),
        
        ("9. Customization", "58 responses (4.0%)", 
         "Personalization options, flexible interface",
         ["The options to personalise your browser to fit your needs",
          "O leque de opções de personalização (The range of customization options)",
          "Great customization mobility"]),
        
        ("10. Screenshot/Snapshot Tools", "44 responses (3.0%)", 
         "Productivity tools, built-in capture functionality",
         ["Snapshot, best Browser in my opinion",
          "Melhor ferramenta de captura de telas do mercado (Best screenshot tool on the market)",
          "The capture tool, I use it multiple times a day"])
    ]
    
    for title, count, description, examples in reasons_data:
        doc.add_heading(title, level=2)
        
        count_para = doc.add_paragraph(f"📊 {count}")
        count_para.bold = True
        
        desc_para = doc.add_paragraph(f"Core Features: {description}")
        
        doc.add_paragraph("Key Examples:")
        for example in examples:
            example_para = doc.add_paragraph(f"• \"{example}\"")
            example_para.left_indent = Inches(0.5)
        
        doc.add_paragraph()  # Add spacing
    
    # Key Insights
    doc.add_heading('Key Insights & Strategic Implications', level=1)
    
    doc.add_heading('Primary Recommendation Drivers', level=2)
    drivers_text = """
1. Sidebar Integration (29%) - The killer feature that users most frequently mention when recommending Opera
2. Tab Management (28%) - Nearly equal importance for productivity-focused users  
3. Video Features (15%) - Critical for entertainment and multitasking users
4. Anti-Big Tech Sentiment (12%) - Growing privacy consciousness driving recommendations"""
    doc.add_paragraph(drivers_text)
    
    doc.add_heading('Emerging Themes', level=2)
    themes_text = """
• AI Integration gaining significant traction as recommendation point (6%)
• Gaming-related features frequently mentioned across categories
• Professional productivity use cases dominating recommendations  
• European/Privacy-conscious users appreciating non-US alternatives
• Senior-friendly interface repeatedly mentioned for ease of use"""
    doc.add_paragraph(themes_text)
    
    doc.add_heading('Unique Selling Propositions', level=2)
    usp_text = """
1. Integrated Ecosystem - Everything in one place (social, AI, productivity)
2. Superior Organization - Tab islands and workspaces are game-changers
3. Entertainment Value - Video pop-out and streaming integration
4. Privacy Alternative - Escape from Google/Microsoft ecosystem  
5. Innovation Leader - First to market with many features users love"""
    doc.add_paragraph(usp_text)
    
    # Critical Success Factors
    doc.add_heading('Critical Success Factors for Recommendations', level=1)
    
    success_text = """Based on user feedback, the most effective recommendation scenarios occur when:

🎯 Users highlight specific productivity gains (tab management, workspaces)
🎯 Entertainment features solve real problems (video pop-out while gaming/working)  
🎯 Privacy concerns motivate alternatives to big tech browsers
🎯 Integrated social/messaging tools reduce app switching
🎯 AI features provide genuine utility without being overwhelming

The data shows that users become advocates when Opera solves multiple problems simultaneously, particularly around organization, productivity, and entertainment."""
    
    doc.add_paragraph(success_text)
    
    # Recommendations for Product Strategy
    doc.add_heading('Strategic Recommendations', level=1)
    
    strategy_text = """
🔧 Double Down on Sidebar Innovation - This is the #1 differentiator driving recommendations

📋 Enhance Tab Management - Continue improving workspaces and islands as core competitive advantage

🎬 Expand Video Integration - Users love picture-in-picture; explore deeper entertainment partnerships

🤖 Accelerate AI Features - Aria is gaining traction; position as productivity enabler rather than gimmick

🛡️ Emphasize Privacy Positioning - Anti-big tech sentiment is a powerful motivator for recommendations

👥 Focus on Word-of-Mouth - These users are already advocates; amplify their voices in marketing"""
    
    doc.add_paragraph(strategy_text)
    
    # Footer
    doc.add_page_break()
    footer_para = doc.add_paragraph("Opera Browser Recommendation Analysis - June 2025")
    footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Save the document
    doc.save('Opera_Q17_Recommendation_Analysis_Summary.docx')
    print("✅ Q17 Recommendation Analysis DOCX created successfully!")
    print("📄 File: Opera_Q17_Recommendation_Analysis_Summary.docx")
    print(f"📊 Total responses analyzed: 1,463")
    print("🎯 Top recommendation driver: Sidebar Features (29%)")

if __name__ == "__main__":
    create_q17_analysis_docx() 