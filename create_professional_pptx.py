from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
import os

def create_professional_pptx():
    prs = Presentation()

    # Define color scheme - professional blue theme
    primary_color = RGBColor(0, 51, 102)  # Dark blue
    secondary_color = RGBColor(0, 102, 204)  # Medium blue
    accent_color = RGBColor(255, 255, 255)  # White
    text_color = RGBColor(51, 51, 51)  # Dark gray

    # Slide 1: Title Slide
    title_slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(title_slide_layout)

    # Add ITUTI logo placeholder (since we don't have the actual logo)
    logo_placeholder = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(0.5), Inches(2), Inches(1))
    logo_placeholder.fill.solid()
    logo_placeholder.fill.fore_color.rgb = primary_color
    logo_placeholder.line.color.rgb = primary_color

    logo_text = logo_placeholder.text_frame
    logo_text.text = "ITUTI"
    logo_text.paragraphs[0].font.size = Pt(24)
    logo_text.paragraphs[0].font.color.rgb = accent_color
    logo_text.paragraphs[0].font.bold = True

    title = slide.shapes.title
    title.text = "6-Month GTM Plan"
    title.text_frame.paragraphs[0].font.size = Pt(44)
    title.text_frame.paragraphs[0].font.color.rgb = primary_color
    title.text_frame.paragraphs[0].font.bold = True

    subtitle = slide.placeholders[1]
    subtitle.text = "Productionize AI safely in regulated enterprises"
    subtitle.text_frame.paragraphs[0].font.size = Pt(24)
    subtitle.text_frame.paragraphs[0].font.color.rgb = text_color

    # Add footer
    footer = slide.shapes.add_textbox(Inches(0.5), Inches(6.5), Inches(9), Inches(0.5))
    footer.text = "Board Presentation | March 2026"
    footer.text_frame.paragraphs[0].font.size = Pt(12)
    footer.text_frame.paragraphs[0].font.color.rgb = text_color

    # Slide 2: Core Story
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Core Story"
    title.text_frame.paragraphs[0].font.size = Pt(36)
    title.text_frame.paragraphs[0].font.color.rgb = primary_color

    content = slide.placeholders[1]
    content.text = "ITUTI helps clients move AI from pilot to governed production using:"
    content.text_frame.paragraphs[0].font.size = Pt(20)
    content.text_frame.paragraphs[0].font.color.rgb = text_color

    bullet_points = [
        "• Terraform-led platform automation",
        "• Secure secrets/control patterns",
        "• Repeatable deployment blueprints"
    ]

    for point in bullet_points:
        p = content.text_frame.add_paragraph()
        p.text = point
        p.font.size = Pt(18)
        p.font.color.rgb = text_color

    # Slide 3: Board-level Objective
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Board-level Objective"
    title.text_frame.paragraphs[0].font.size = Pt(36)
    title.text_frame.paragraphs[0].font.color.rgb = primary_color

    content = slide.placeholders[1]
    content.text = "Establish a narrow, credible market position in AI production readiness and regulated AI deployment."
    content.text_frame.paragraphs[0].font.size = Pt(20)
    content.text_frame.paragraphs[0].font.color.rgb = text_color

    p = content.text_frame.add_paragraph()
    p.text = "Primary commercial goal: Create a repeatable revenue motion around 2–3 fixed offers."
    p.font.size = Pt(18)
    p.font.color.rgb = text_color

    # Slide 4: Target Outcomes
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Target Outcomes by Month 6"
    title.text_frame.paragraphs[0].font.size = Pt(36)
    title.text_frame.paragraphs[0].font.color.rgb = primary_color

    content = slide.placeholders[1]
    outcomes = [
        "• 2 anchor customers",
        "• 6–8 qualified opportunities in active pipeline",
        "• 3 packaged offers with clear scope and pricing logic",
        "• 2 working demos / reference architectures",
        "• 1 trained delivery pod able to execute without founder dependency",
        "• 1 repeatable sales narrative for UK/Benelux and GCC regulated buyers"
    ]

    for outcome in outcomes:
        p = content.text_frame.add_paragraph()
        p.text = outcome
        p.font.size = Pt(18)
        p.font.color.rgb = text_color

    # Slide 5: Strategic Choices - Markets
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Strategic Choices: Markets & Verticals"
    title.text_frame.paragraphs[0].font.size = Pt(36)
    title.text_frame.paragraphs[0].font.color.rgb = primary_color

    content = slide.placeholders[1]
    content.text = "Markets to focus on:"
    content.text_frame.paragraphs[0].font.size = Pt(20)
    content.text_frame.paragraphs[0].font.color.rgb = text_color

    markets = [
        "• Primary: UK and Benelux",
        "• Secondary: UAE and Saudi Arabia",
        "• Selective only: Qatar, Nordics"
    ]

    for market in markets:
        p = content.text_frame.add_paragraph()
        p.text = market
        p.font.size = Pt(18)
        p.font.color.rgb = text_color

    p = content.text_frame.add_paragraph()
    p.text = "\nTier 1 Verticals:"
    p.font.size = Pt(20)
    p.font.color.rgb = primary_color

    verticals = [
        "• Financial services",
        "• Energy / utilities",
        "• Public sector / government-linked enterprises"
    ]

    for vertical in verticals:
        p = content.text_frame.add_paragraph()
        p.text = vertical
        p.font.size = Pt(18)
        p.font.color.rgb = text_color

    # Slide 6: Positioning
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Business Outcomes Positioning"
    title.text_frame.paragraphs[0].font.size = Pt(36)
    title.text_frame.paragraphs[0].font.color.rgb = primary_color

    content = slide.placeholders[1]
    content.text = "Lead with business outcomes:"
    content.text_frame.paragraphs[0].font.size = Pt(20)
    content.text_frame.paragraphs[0].font.color.rgb = text_color

    outcomes = [
        "• AI workloads moved into production faster",
        "• Consistent deployment across environments",
        "• Stronger governance and auditability",
        "• Reduced operational risk",
        "• Secure secrets and access handling",
        "• Hybrid and multi-cloud control"
    ]

    for outcome in outcomes:
        p = content.text_frame.add_paragraph()
        p.text = outcome
        p.font.size = Pt(18)
        p.font.color.rgb = text_color

    # Slide 7: Offer 1
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Offer 1: AI Production Readiness Assessment"
    title.text_frame.paragraphs[0].font.size = Pt(32)
    title.text_frame.paragraphs[0].font.color.rgb = primary_color

    content = slide.placeholders[1]
    details = [
        "• Duration: 2–4 weeks",
        "• Buyer: CIO, CTO, Head of AI, CISO, Risk / Architecture lead",
        "• Purpose: Diagnose why AI cannot move safely to production",
        "• Output: Maturity assessment, target architecture, delivery roadmap, control gaps"
    ]

    for detail in details:
        p = content.text_frame.add_paragraph()
        p.text = detail
        p.font.size = Pt(18)
        p.font.color.rgb = text_color

    # Slide 8: Offer 2
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Offer 2: AI Landing Zone Accelerator"
    title.text_frame.paragraphs[0].font.size = Pt(32)
    title.text_frame.paragraphs[0].font.color.rgb = primary_color

    content = slide.placeholders[1]
    details = [
        "• Duration: 8–12 weeks",
        "• Purpose: Build the core production platform pattern for AI workloads",
        "• Output: Terraform-based environment provisioning, security baselines, CI/CD pattern, secrets integration, deployment guardrails"
    ]

    for detail in details:
        p = content.text_frame.add_paragraph()
        p.text = detail
        p.font.size = Pt(18)
        p.font.color.rgb = text_color

    # Slide 9: Offer 3
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Offer 3: Regulated AI Deployment Factory"
    title.text_frame.paragraphs[0].font.size = Pt(32)
    title.text_frame.paragraphs[0].font.color.rgb = primary_color

    content = slide.placeholders[1]
    details = [
        "• Duration: 12+ weeks",
        "• Purpose: Provide a repeatable deployment model for regulated environments",
        "• Output: Policy controls, approval gates, promotion workflows, audit trail, reusable modules, governance-ready operating model"
    ]

    for detail in details:
        p = content.text_frame.add_paragraph()
        p.text = detail
        p.font.size = Pt(18)
        p.font.color.rgb = text_color

    # Slide 10: Month 1
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Month 1: Focus and Package"
    title.text_frame.paragraphs[0].font.size = Pt(36)
    title.text_frame.paragraphs[0].font.color.rgb = primary_color

    content = slide.placeholders[1]
    content.text = "Objective: Narrow the market and turn ideas into sellable propositions"
    content.text_frame.paragraphs[0].font.size = Pt(20)
    content.text_frame.paragraphs[0].font.color.rgb = text_color

    actions = [
        "• Finalize the category position: 'AI production readiness for regulated enterprises'",
        "• Lock 3 ICPs: Mid-tier banks/insurers in UK/Benelux, GCC government-linked enterprises, Utilities/energy firms",
        "• Create 3 offer sheets",
        "• Write one standard discovery deck",
        "• Build target account list of 40–50 accounts",
        "• Map partner leverage through IBM relationships"
    ]

    for action in actions:
        p = content.text_frame.add_paragraph()
        p.text = action
        p.font.size = Pt(16)
        p.font.color.rgb = text_color

    # Slide 11: Month 2
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Month 2: Build Proof and Credibility"
    title.text_frame.paragraphs[0].font.size = Pt(36)
    title.text_frame.paragraphs[0].font.color.rgb = primary_color

    content = slide.placeholders[1]
    content.text = "Objective: Create visible capability, not just messaging"
    content.text_frame.paragraphs[0].font.size = Pt(20)
    content.text_frame.paragraphs[0].font.color.rgb = text_color

    actions = [
        "• Build demo 1: AI Landing Zone for a regulated enterprise",
        "• Build demo 2: Secure AI deployment flow with secrets and promotion controls",
        "• Create 2 architecture diagrams and 2 one-page case-style narratives",
        "• Prepare a workshop agenda for a paid diagnostic",
        "• Train sales team on business problem-led messaging"
    ]

    for action in actions:
        p = content.text_frame.add_paragraph()
        p.text = action
        p.font.size = Pt(16)
        p.font.color.rgb = text_color

    # Slide 12: Month 3
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Month 3: Market Activation"
    title.text_frame.paragraphs[0].font.size = Pt(36)
    title.text_frame.paragraphs[0].font.color.rgb = primary_color

    content = slide.placeholders[1]
    content.text = "Objective: Convert positioning into real commercial motion"
    content.text_frame.paragraphs[0].font.size = Pt(20)
    content.text_frame.paragraphs[0].font.color.rgb = text_color

    actions = [
        "• Begin account-based outreach in UK and Benelux",
        "• Run executive-led discovery workshops",
        "• Publish thought leadership around 'Why AI pilots fail to reach governed production'",
        "• Use IBM partner ecosystem selectively for credibility and introductions",
        "• Qualify prospects using regulated environment, hybrid/multi-cloud complexity, AI use cases beyond PoC, operational/security bottlenecks"
    ]

    for action in actions:
        p = content.text_frame.add_paragraph()
        p.text = action
        p.font.size = Pt(16)
        p.font.color.rgb = text_color

    # Slide 13: Month 4
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Month 4: First Wins and Reference Motion"
    title.text_frame.paragraphs[0].font.size = Pt(36)
    title.text_frame.paragraphs[0].font.color.rgb = primary_color

    content = slide.placeholders[1]
    content.text = "Objective: Land the first paid work and create reusable collateral"
    content.text_frame.paragraphs[0].font.size = Pt(20)
    content.text_frame.paragraphs[0].font.color.rgb = text_color

    actions = [
        "• Close first assessment or advisory engagement",
        "• Convert one assessment into a landing-zone scope",
        "• Capture delivery artefacts as reusable templates",
        "• Create reference architecture pack and sample outputs",
        "• Refine pricing and commercial packaging"
    ]

    for action in actions:
        p = content.text_frame.add_paragraph()
        p.text = action
        p.font.size = Pt(16)
        p.font.color.rgb = text_color

    # Slide 14: Month 5
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Month 5: Expand into GCC Selectively"
    title.text_frame.paragraphs[0].font.size = Pt(36)
    title.text_frame.paragraphs[0].font.color.rgb = primary_color

    content = slide.placeholders[1]
    content.text = "Objective: Take the validated motion into the Middle East without overextending the team"
    content.text_frame.paragraphs[0].font.size = Pt(20)
    content.text_frame.paragraphs[0].font.color.rgb = text_color

    actions = [
        "• Focus on UAE and Saudi accounts with strong regulation or state-linked operating models",
        "• Localize the narrative around sovereign control, auditability, hybrid deployment, secure AI operations",
        "• Run 1–2 executive roundtables or partner-led briefings",
        "• Build one region-specific proposal template"
    ]

    for action in actions:
        p = content.text_frame.add_paragraph()
        p.text = action
        p.font.size = Pt(16)
        p.font.color.rgb = text_color

    # Slide 15: Month 6
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Month 6: Convert to Repeatable Business Motion"
    title.text_frame.paragraphs[0].font.size = Pt(36)
    title.text_frame.paragraphs[0].font.color.rgb = primary_color

    content = slide.placeholders[1]
    content.text = "Objective: Move from founder-led hustle to an operating model"
    content.text_frame.paragraphs[0].font.size = Pt(20)
    content.text_frame.paragraphs[0].font.color.rgb = text_color

    actions = [
        "• Formalize sales playbook",
        "• Formalize delivery playbook",
        "• Assign named pod structure for pre-sales and delivery",
        "• Create customer success / expansion motion",
        "• Decide whether to hire for platform architect, sales lead, security/AI governance specialist"
    ]

    for action in actions:
        p = content.text_frame.add_paragraph()
        p.text = action
        p.font.size = Pt(16)
        p.font.color.rgb = text_color

    # Slide 16: KPI Dashboard
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "KPI Dashboard for the Board"
    title.text_frame.paragraphs[0].font.size = Pt(36)
    title.text_frame.paragraphs[0].font.color.rgb = primary_color

    content = slide.placeholders[1]
    content.text = "Commercial Metrics:"
    content.text_frame.paragraphs[0].font.size = Pt(20)
    content.text_frame.paragraphs[0].font.color.rgb = secondary_color

    commercial = [
        "• Number of target accounts engaged",
        "• Number of qualified opportunities",
        "• Paid assessments closed",
        "• Conversion from assessment to implementation",
        "• Pipeline value by region and vertical"
    ]

    for metric in commercial:
        p = content.text_frame.add_paragraph()
        p.text = metric
        p.font.size = Pt(16)
        p.font.color.rgb = text_color

    p = content.text_frame.add_paragraph()
    p.text = "\nDelivery Readiness:"
    p.font.size = Pt(20)
    p.font.color.rgb = secondary_color

    delivery = [
        "• Number of packaged assets completed",
        "• Number of team members certified / trained",
        "• Demo maturity",
        "• Reusable modules completed",
        "• Delivery dependency on founders"
    ]

    for metric in delivery:
        p = content.text_frame.add_paragraph()
        p.text = metric
        p.font.size = Pt(16)
        p.font.color.rgb = text_color

    # Slide 17: Board Decisions
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Board Decisions Required"
    title.text_frame.paragraphs[0].font.size = Pt(36)
    title.text_frame.paragraphs[0].font.color.rgb = primary_color

    content = slide.placeholders[1]
    content.text = "The board should support five discipline choices:"
    content.text_frame.paragraphs[0].font.size = Pt(20)
    content.text_frame.paragraphs[0].font.color.rgb = text_color

    decisions = [
        "• Stay narrow on verticals and regions",
        "• Prioritize fixed-scope assessments first",
        "• Invest in 2 demos and reusable assets before scaling outreach",
        "• Keep GCC expansion selective and partner-led",
        "• Build one strong delivery pod before increasing demand generation"
    ]

    for decision in decisions:
        p = content.text_frame.add_paragraph()
        p.text = decision
        p.font.size = Pt(18)
        p.font.color.rgb = text_color

    # Save the presentation
    prs.save('GTM_Plan_Professional.pptx')
    print("Professional PowerPoint presentation created successfully!")

if __name__ == "__main__":
    create_professional_pptx()