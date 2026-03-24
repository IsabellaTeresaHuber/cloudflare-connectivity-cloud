#!/usr/bin/env python3
"""
Generate Infinigate Branded Battle Card PowerPoint
Cloudflare WAF vs Imperva
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor

# Create presentation
prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

def add_title_slide(prs, title, subtitle, partner_text):
    """Title slide with branding"""
    slide_layout = prs.slide_layouts[6]  # Blank layout
    slide = prs.slides.add_slide(slide_layout)
    
    # Background shape - dark
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor(0x1D, 0x1D, 0x1D)
    bg.line.fill.background()
    
    # Orange accent bar on left
    accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(0), Inches(0.2), prs.slide_height)
    accent.fill.solid()
    accent.fill.fore_color.rgb = RGBColor(0xF3, 0x81, 0x20)
    accent.line.fill.background()
    
    # Title
    title_box = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(11), Inches(1.5))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(44)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    p.alignment = PP_ALIGN.CENTER
    
    # Subtitle
    sub_box = slide.shapes.add_textbox(Inches(1), Inches(4.2), Inches(11), Inches(1))
    tf = sub_box.text_frame
    p = tf.paragraphs[0]
    p.text = subtitle
    p.font.size = Pt(24)
    p.font.color.rgb = RGBColor(0xF3, 0x81, 0x20)  # Orange
    p.alignment = PP_ALIGN.CENTER
    
    # Partner text
    partner_box = slide.shapes.add_textbox(Inches(1), Inches(6), Inches(11), Inches(0.8))
    tf = partner_box.text_frame
    p = tf.paragraphs[0]
    p.text = partner_text
    p.font.size = Pt(14)
    p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    p.alignment = PP_ALIGN.CENTER
    
    return slide

def add_content_slide(prs, slide_title, content_items):
    """Standard content slide with bullet points"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    
    # Orange header bar
    header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(1))
    header.fill.solid()
    header.fill.fore_color.rgb = RGBColor(0xF3, 0x81, 0x20)
    header.line.fill.background()
    
    # Title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.25), Inches(12), Inches(0.6))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = slide_title
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    
    # Content text
    content_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.3), Inches(12), Inches(6))
    tf = content_box.text_frame
    tf.word_wrap = True
    
    for i, item in enumerate(content_items):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        
        p.text = item
        p.font.size = Pt(16)
        p.font.color.rgb = RGBColor(0x1D, 0x1D, 0x1D)
        p.space_before = Pt(6)
        p.line_spacing = 1.2
    
    return slide

def add_table_slide(prs, slide_title, headers, rows):
    """Add a slide with a table"""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    
    # Orange header bar
    header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(1))
    header.fill.solid()
    header.fill.fore_color.rgb = RGBColor(0xF3, 0x81, 0x20)
    header.line.fill.background()
    
    # Title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.25), Inches(12), Inches(0.6))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = slide_title
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    
    # Add table
    num_rows = len(rows) + 1
    num_cols = len(headers)
    
    table = slide.shapes.add_table(num_rows, num_cols, Inches(0.5), Inches(1.3), Inches(12), Inches(5.8)).table
    
    # Set column widths
    for col in table.columns:
        col.width = Inches(12 / num_cols)
    
    # Fill headers
    for i, header_text in enumerate(headers):
        cell = table.cell(0, i)
        cell.text = header_text
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor(0x1D, 0x1D, 0x1D)
        for paragraph in cell.text_frame.paragraphs:
            paragraph.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            paragraph.font.bold = True
            paragraph.font.size = Pt(12)
    
    # Fill data rows
    for row_idx, row_data in enumerate(rows, 1):
        for col_idx, cell_text in enumerate(row_data):
            cell = table.cell(row_idx, col_idx)
            cell.text = str(cell_text)
            
            # Alternating row colors
            if row_idx % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(0xF5, 0xF5, 0xF5)
            
            for paragraph in cell.text_frame.paragraphs:
                paragraph.font.size = Pt(11)
                if col_idx == 0:  # First column bold
                    paragraph.font.bold = True
    
    return slide

# ========== SLIDES ==========

# Slide 1: Title
add_title_slide(prs, 
    "Cloudflare WAF vs Imperva",
    "The Modern, Cloud-Native Security Platform",
    "Infinigate + Cloudflare | Contact: Jonas Wagner (PSE) | Isabella Huber (CAM)")

# Slide 2: The Shift
add_content_slide(prs, "Why Customers Are Moving Away from Legacy WAFs", [
    "Legacy WAF Challenges (Imperva):",
    "   • Complex on-premise management",
    "   • Slow rule propagation (10-15 minutes)",
    "   • Siloed security products",
    "   • Limited threat intelligence",
    "   • Network outages from misconfigurations",
    "",
    "Modern Requirements:",
    "   • Unified cloud-native platform",
    "   • Sub-15 second global deployment",
    "   • Integrated security & performance",
    "   • 20% of internet traffic visibility",
    "   • Resilient anycast architecture",
    "",
    "Infinigate Value Add: Local DACH expertise + Cloudflare's global network"
])

# Slide 3: Network Scale
add_table_slide(prs, "Global Infrastructure Matters",
    ["Metric", "Cloudflare", "Imperva", "Advantage"],
    [
        ["Network Capacity", "209 Tbps", "10 Tbps", "21x larger"],
        ["Cities/POPs", "300+", "50", "6x more"],
        ["Peering Relationships", "12,500+", "5,000+", "2.5x more"],
        ["Traffic Visibility", "20% of internet", "0.2% of internet", "100x more"],
        ["Requests/Second", "70M peak", "25M", "2.8x more"],
        ["Threats Blocked/Day", "170B (Q3'23)", "~200M", "850x more"]
    ]
)

# Slide 4: Speed & Reliability
add_content_slide(prs, "Configuration Deployment Speed & Reliability", [
    "Cloudflare:",
    "   ✅ < 15 seconds global propagation",
    "   ✅ Unified anycast architecture - all products in all locations",
    "   ✅ No network outages from customer WAF rules",
    "   ✅ Automatic failover and redundancy",
    "",
    "Imperva:",
    "   ❌ 10-15 minute propagation time",
    "   ❌ Separate on-premise and cloud deployments with unequal capabilities",
    "   ❌ History of full network outages from poorly written customer WAF rules",
    "   ❌ Manual failover required",
    "",
    "DACH Region Specific:",
    "   • 6 German cities with POPs (Frankfurt, Düsseldorf, Munich, Berlin, Hamburg, Stuttgart)",
    "   • Direct Tier-1 transit across 5 cities",
    "   • Local language support through Infinigate"
])

# Slide 5: Technical Comparison
add_table_slide(prs, "Technical Capabilities Comparison",
    ["Capability", "Cloudflare WAF", "Imperva WAF"],
    [
        ["Request Body Inspection", "10 MB total; 128KB JSON", "Basic 'contains' operator only"],
        ["Custom Rules", "Visual builder + Expression editor", "Rule builder, limited operators"],
        ["Propagation Time (P99)", "5 seconds", "10-15 minutes"],
        ["SIEM Integration", "Full API, GraphQL, Logpush", "Splunk, ArcSight, CEF, JSON"],
        ["Expression Language", "Wireshark-inspired, powerful", "Proprietary, limited chaining"],
        ["Managed Rulesets", "OWASP CRS + Cloudflare Specials", "Backdoor, RFI, SQLi, XSS categories"]
    ]
)

# Slide 6: Platform vs Siloed
add_content_slide(prs, "Integrated Platform vs Siloed Products", [
    "Cloudflare: One Platform, One Dashboard",
    "",
    "   WAF • Bot Management • API Shield • DDoS • CDN • Zero Trust • Workers",
    "   ",
    "   → Unified Policies → Shared Threat Intel → Single Bill → One Support Channel",
    "",
    "Imperva: Multiple Products, Multiple Interfaces",
    "",
    "   WAF (Cloud)    DDoS (Cloud)    Bot (Shape)    API (SecureSphere)",
    "   ",
    "   → Separate Interfaces → Limited Integration → Multiple Contracts",
    "",
    "Customer Impact:",
    "   Cloudflare reduces tool sprawl and management overhead"
])

# Slide 7: Infinigate Value
add_table_slide(prs, "Infinigate Partner Value Proposition",
    ["Benefit", "Description"],
    [
        ["Local Expertise", "DACH-native team with German language support"],
        ["Pre-Sales Support", "Jonas Wagner (PSE) - Zero Trust & App Security accredited"],
        ["Fast Quotes", "Infinigate Global Services (IGS) for rapid quote turnaround"],
        ["Credit Protection", "Infinigate handles credit/financing for end customers"],
        ["Local Currency", "EUR billing in DACH region"],
        ["MSSP Capabilities", "Full MSSP bundle support for managed services"],
        ["Coverage", "Germany, Switzerland, Austria, Denmark, Finland"]
    ]
)

# Slide 8: Win Themes
add_content_slide(prs, "How to Position Against Imperva", [
    "1. Architecture Advantage",
    '   "Cloudflare was built cloud-native from the start. Imperva acquired multiple',
    '    companies (Distil, Shape) and their products don\'t integrate seamlessly."',
    "",
    "2. Speed & Reliability",
    '   "Cloudflare deploys WAF rules globally in under 15 seconds. Imperva takes',
    '    10-15 minutes. When you\'re under attack, every second matters."',
    "",
    "3. Threat Intelligence Scale",
    '   "Cloudflare sees 100x more traffic than Imperva. Better detection, faster',
    '    response to new attack patterns."',
    "",
    "4. Simplified Management",
    '   "One dashboard for WAF, CDN, DDoS, Zero Trust, and API security.',
    '    No more switching between multiple tools."',
    "",
    "5. TCO Advantage",
    '   "Cloudflare often comes in at 40-60% lower total cost of ownership',
    '    compared to legacy WAF vendors."'
])

# Slide 9: ICP
add_table_slide(prs, "Ideal Customer Profiles",
    ["Profile", "Indicators", "Conversation Starter"],
    [
        ["Imperva SecureSphere users", "On-premise WAF approaching EOL", "Are you planning your cloud migration?"],
        ["Multi-cloud organizations", "AWS + Azure + GCP footprint", "How do you secure apps across clouds?"],
        ["DevOps-heavy companies", "CI/CD pipelines, IaC", "How fast can you deploy security changes?"],
        ["Performance-sensitive", "Global user base, latency", "What if security improved performance?"],
        ["Zero Trust initiatives", "VPN replacement projects", "Why stop at network access?"]
    ]
)

# Slide 10: Objections
add_table_slide(prs, "Common Objections & Responses",
    ["Objection", "Response"],
    [
        ["\"Imperva has been around longer\"", "True, but that means legacy architecture. Cloudflare was built cloud-native from the start—no technical debt."],
        ["\"We're already invested in Imperva\"", "Run a side-by-side PoC. Cloudflare often blocks threats Imperva misses, with fewer false positives."],
        ["\"Our security team knows Imperva\"", "Cloudflare's expression language is Wireshark-inspired. Teams are productive within days, not weeks."],
        ["\"Imperva has better compliance\"", "Cloudflare meets all major requirements: SOC2, ISO 27001, PCI DSS, GDPR."],
        ["\"We use Imperva for API security\"", "Cloudflare API Shield includes discovery, schema validation, abuse detection—all integrated."]
    ]
)

# Slide 11: CTA
add_content_slide(prs, "Next Steps for Resellers", [
    "1. Get Enabled",
    "   • Complete Cloudflare Partner Accreditation",
    "   • Register for Infinigate TTT (Test-The-Test) sessions",
    "   • Access partner portal: partners.cloudflare.com",
    "",
    "2. Identify Opportunities",
    "   • Review your customer base for Imperva renewals",
    "   • Target multi-cloud and DevOps organizations",
    "   • Look for security tool consolidation projects",
    "",
    "3. Engage Infinigate",
    "   • Contact Isabella Huber for account planning",
    "   • Leverage Jonas Wagner for technical pre-sales",
    "   • Request custom pricing and bundles",
    "",
    "4. Register Deals",
    "   • Use 2-tier deal registration in Impartner",
    "   • Access MDF for marketing campaigns",
    "   • Get 25% commission uplift on Cloudflare One"
])

# Slide 12: Contact
add_table_slide(prs, "Contact & Resources",
    ["Resource", "Details"],
    [
        ["CAM", "Isabella Huber - Account planning, business development"],
        ["PSE", "Jonas Wagner - Technical pre-sales, PoC support"],
        ["Territory", "Germany, Switzerland, Austria, Denmark, Finland"],
        ["Partner Portal", "partners.cloudflare.com"],
        ["MSSP Price List", "Available via Infinigate Global Services"],
        ["Migration Guide", "Wiki: Imperva Migration Guide"],
        ["Support", "IGS for quotes, Infinigate for technical support"]
    ]
)

# Save presentation
output_file = "/Users/isabellahuber/CascadeProjects/2048/Infinigate-Cloudflare-WAF-Battle-Card.pptx"
prs.save(output_file)
print(f"✅ Presentation saved to: {output_file}")
print(f"📊 Total slides: {len(prs.slides)}")
