import os
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls
from docx.opc.constants import RELATIONSHIP_TYPE

def create_resume():
    doc = docx.Document()

    # Document Metadata (Clean Executive Author & Properties)
    cp = doc.core_properties
    cp.author = "Ravindra Chowdary Jonnagadla"
    cp.last_modified_by = "Ravindra Chowdary Jonnagadla"
    cp.title = "Ravindra Chowdary Jonnagadla - Technical Resume"
    cp.subject = "AI Systems Engineer & Machine Learning Researcher"
    cp.keywords = "Founder, AI Systems Engineer, Machine Learning Researcher, Deep Learning, Voice AI, PyTorch, Distributed Systems"
    cp.comments = "Executive Technical Resume"
    cp.category = "Technical Resume"

    # 1. Page Margins & Setup (US Letter, 0.40in sides, 0.32in top, 0.30in bottom)
    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        section.top_margin = Inches(0.32)
        section.bottom_margin = Inches(0.30)
        section.left_margin = Inches(0.40)
        section.right_margin = Inches(0.40)

    # Printable width: 8.5 - 0.8 = 7.7 inches
    RIGHT_TAB_POS = Inches(7.7)

    # 2. Executive Color Palette (Stripe/Apple 3-tier ink system)
    COLOR_CARBON = RGBColor(17, 24, 39)    # #111827 Primary Text
    COLOR_SLATE = RGBColor(75, 85, 99)     # #4B5563 Secondary Text / Dates
    COLOR_BORDER_HEX = "D1D5DB"            # #D1D5DB Hairline rule
    HEX_CARBON = "111827"
    HEX_SLATE = "4B5563"

    # Helper: Set paragraph spacing
    def format_para(p, before=0.0, after=0.0, line_spacing=1.06, align=WD_ALIGN_PARAGRAPH.LEFT):
        p.alignment = align
        p.paragraph_format.space_before = Pt(before)
        p.paragraph_format.space_after = Pt(after)
        p.paragraph_format.line_spacing = line_spacing

    # Helper: Add hyperlink with styling
    def add_hyperlink(paragraph, url, text, color=HEX_CARBON, bold=False, italic=False, size_pt=9.4):
        part = paragraph.part
        r_id = part.relate_to(url, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
        hyperlink = parse_xml(f'<w:hyperlink {nsdecls("w")} r:id="{r_id}" {nsdecls("r")}/>')
        
        new_run = parse_xml(f'<w:r {nsdecls("w")}/>')
        rPr = parse_xml(f'<w:rPr {nsdecls("w")}/>')
        
        font_elem = parse_xml(f'<w:rFonts {nsdecls("w")} w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/>')
        rPr.append(font_elem)
        
        sz_val = str(int(size_pt * 2))
        sz_elem = parse_xml(f'<w:sz {nsdecls("w")} w:val="{sz_val}"/>')
        rPr.append(sz_elem)
        
        if color:
            c_elem = parse_xml(f'<w:color {nsdecls("w")} w:val="{color}"/>')
            rPr.append(c_elem)
        if bold:
            rPr.append(parse_xml(f'<w:b {nsdecls("w")}/>'))
        if italic:
            rPr.append(parse_xml(f'<w:i {nsdecls("w")}/>'))
            
        new_run.append(rPr)
        t_elem = OxmlElement('w:t')
        t_elem.text = text
        new_run.append(t_elem)
        hyperlink.append(new_run)
        paragraph._p.append(hyperlink)

    # Helper: Section Header with Hairline Bottom Border (0.5pt in #D1D5DB)
    def add_section_header(title):
        p = doc.add_paragraph()
        format_para(p, before=7.0, after=3.2, line_spacing=1.0)
        run = p.add_run(title)
        run.font.name = "Arial"
        run.font.size = Pt(12.0)
        run.font.bold = True
        run.font.color.rgb = COLOR_CARBON
        
        # Add 0.5pt bottom border in #D1D5DB
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="4" w:space="2" w:color="{COLOR_BORDER_HEX}"/></w:pBdr>')
        pPr.append(pBdr)

    # Helper: Native 2-Column Heading using Right Tab Stop (NO TABLES!)
    def add_tab_heading(left_runs, right_runs, before=3.2, after=1.4, size_pt=9.6):
        p = doc.add_paragraph()
        format_para(p, before=before, after=after, line_spacing=1.0)
        p.paragraph_format.tab_stops.add_tab_stop(RIGHT_TAB_POS, WD_TAB_ALIGNMENT.RIGHT)
        
        # Left side
        for item in left_runs:
            if isinstance(item, tuple) and item[0] == "link":
                _, url, text, bold, italic = item
                add_hyperlink(p, url, text, color=HEX_CARBON, bold=bold, italic=italic, size_pt=size_pt)
            else:
                text, bold, italic, color = item
                r = p.add_run(text)
                r.font.name = "Arial"
                r.font.size = Pt(size_pt)
                r.font.bold = bold
                r.font.italic = italic
                r.font.color.rgb = color
                
        # Tab separator to right margin
        r_tab = p.add_run("\t")
        r_tab.font.name = "Arial"
        r_tab.font.size = Pt(size_pt)
        
        # Right side
        for item in right_runs:
            if isinstance(item, tuple) and item[0] == "link":
                _, url, text, bold, italic = item
                add_hyperlink(p, url, text, color=HEX_CARBON, bold=bold, italic=italic, size_pt=size_pt)
            else:
                text, bold, italic, color = item
                r = p.add_run(text)
                r.font.name = "Arial"
                r.font.size = Pt(size_pt)
                r.font.bold = bold
                r.font.italic = italic
                r.font.color.rgb = color

    # Helper: Bullet point with bold highlights (exact 2-line couplets)
    def add_bullet_item(run_specs):
        p = doc.add_paragraph()
        format_para(p, before=0.0, after=3.0, line_spacing=1.06)
        p.paragraph_format.left_indent = Inches(0.14)
        p.paragraph_format.first_line_indent = Inches(-0.10)
        
        # Bullet glyph
        bullet_run = p.add_run("•  ")
        bullet_run.font.name = "Arial"
        bullet_run.font.size = Pt(8.5)
        bullet_run.font.color.rgb = COLOR_SLATE
        
        for item in run_specs:
            if isinstance(item, tuple) and item[0] == "link":
                _, url, text, bold = item
                add_hyperlink(p, url, text, color=HEX_CARBON, bold=bold, size_pt=9.4)
            else:
                text, bold = item
                r = p.add_run(text)
                r.font.name = "Arial"
                r.font.size = Pt(9.4)
                r.font.bold = bold
                r.font.color.rgb = COLOR_CARBON

    # ==================== HEADER ====================
    # Name
    p_name = doc.add_paragraph()
    format_para(p_name, before=0.0, after=2.5)
    run_name = p_name.add_run("Ravindra Chowdary Jonnagadla")
    run_name.font.name = "Arial"
    run_name.font.size = Pt(21.0)
    run_name.font.bold = True
    run_name.font.color.rgb = COLOR_CARBON

    # Subtitle
    p_sub = doc.add_paragraph()
    format_para(p_sub, before=0.0, after=3.5)
    run_sub = p_sub.add_run("AI Systems Engineer  •  Machine Learning Researcher")
    run_sub.font.name = "Arial"
    run_sub.font.size = Pt(10.5)
    run_sub.font.bold = False
    run_sub.font.color.rgb = COLOR_SLATE

    # Contact Line 1
    p_c1 = doc.add_paragraph()
    format_para(p_c1, before=0.0, after=2.0)
    r = p_c1.add_run("Chennai, India  •  +91 9398151678  •  ")
    r.font.name = "Arial"
    r.font.size = Pt(9.0)
    r.font.color.rgb = COLOR_SLATE
    add_hyperlink(p_c1, "mailto:ravindrachowdary8008@gmail.com", "ravindrachowdary8008@gmail.com", color=HEX_SLATE, size_pt=9.0)

    # Contact Line 2 (Profiles)
    p_c2 = doc.add_paragraph()
    format_para(p_c2, before=0.0, after=4.0)
    add_hyperlink(p_c2, "https://linkedin.com/in/ravindrachowdary", "linkedin.com/in/ravindrachowdary", color=HEX_SLATE, size_pt=9.0)
    r = p_c2.add_run("  •  ")
    r.font.name = "Arial"
    r.font.size = Pt(9.0)
    r.font.color.rgb = COLOR_SLATE
    add_hyperlink(p_c2, "https://github.com/RAVINDRA8008", "github.com/RAVINDRA8008", color=HEX_SLATE, size_pt=9.0)
    r = p_c2.add_run("  •  ")
    r.font.name = "Arial"
    r.font.size = Pt(9.0)
    r.font.color.rgb = COLOR_SLATE
    add_hyperlink(p_c2, "https://huggingface.co/r5avindra", "huggingface.co/r5avindra", color=HEX_SLATE, size_pt=9.0)
    r = p_c2.add_run("  •  ")
    r.font.name = "Arial"
    r.font.size = Pt(9.0)
    r.font.color.rgb = COLOR_SLATE
    add_hyperlink(p_c2, "https://replyy.in", "replyy.in", color=HEX_SLATE, size_pt=9.0)


    # ==================== PROFESSIONAL EXPERIENCE ====================
    add_section_header("Professional Experience")

    # Waani
    add_tab_heading(
        left_runs=[("Waani – Conversational Voice AI Platform", True, False, COLOR_CARBON)],
        right_runs=[("Chennai, India", False, False, COLOR_SLATE)],
        before=2.8, after=0.5
    )
    add_tab_heading(
        left_runs=[("Founder & Lead Engineer", False, True, COLOR_CARBON)],
        right_runs=[("July 2026 – Present", False, False, COLOR_SLATE)],
        before=0.0, after=1.5
    )
    add_bullet_item([
        ("Architected an ultra-low-latency duplex voice pipeline orchestrating telephony protocols, streaming STT (Sarvam AI), and LLM token inference, achieving ", False),
        ("<800ms p95 voice-to-voice turn-around time", True),
        (" across 5,000+ concurrent voice sessions.", False)
    ])
    add_bullet_item([
        ("Engineered conversational state machines and dynamic intent branching for automated lead qualification, instrumenting Prometheus metrics and Grafana dashboards to track streaming audio packet jitter and queue depth.", False)
    ])
    add_bullet_item([
        ("Built an asynchronous dual-channel audio ring buffer with edge Voice Activity Detection (VAD) over WebSockets, implementing atomic cancellation tokens to flush in-flight TTS buffers on instant user barge-in.", False)
    ])

    # LynkZen
    add_tab_heading(
        left_runs=[("link", "https://replyy.in", "LynkZen – Instagram DM Automation SaaS (replyy.in)", True, False)],
        right_runs=[("India", False, False, COLOR_SLATE)],
        before=3.2, after=0.5
    )
    add_tab_heading(
        left_runs=[("Founder & Builder", False, True, COLOR_CARBON)],
        right_runs=[("2025 – 2026", False, False, COLOR_SLATE)],
        before=0.0, after=1.5
    )
    add_bullet_item([
        ("Founded and architected an Instagram automation SaaS using Next.js, TypeScript, and BullMQ worker queues to streamline audience engagement workflows and absorb bursts of 10k+ concurrent webhook events.", False)
    ])
    add_bullet_item([
        ("Led product development, platform architecture, branding, subscription billing models, and go-to-market execution, continuing the product under new brand infrastructure at ", False),
        ("link", "https://replyy.in", "replyy.in", True),
        (".", False)
    ])
    add_bullet_item([
        ("Scaled platform acquisition to ", False),
        ("3,000+ users", True),
        (", implementing token-bucket rate limiting via atomic Redis Lua scripts to eliminate race conditions and guarantee zero 429 quota violations against Meta Graph API limits.", False)
    ])

    # ==================== TECHNICAL PROJECTS & RESEARCH ====================
    add_section_header("Technical Projects & Research")

    # AMERS
    add_tab_heading(
        left_runs=[
            ("link", "https://github.com/RAVINDRA8008/Adaptive-GAN-Augmented-EEG-Speech-Emotion-Recognition-via-Deep-Reinforcement-Learning", "AMERS: Multimodal Emotion Recognition System", True, False),
            ("  •  ", False, False, COLOR_SLATE),
            ("PyTorch, Signal Processing", False, True, COLOR_CARBON)
        ],
        right_runs=[
            ("link", "https://huggingface.co/r5avindra/amers-checkpoints", "Hugging Face", True, False),
            ("  •  ", False, False, COLOR_SLATE),
            ("IEEE ICETEA 2026 (Accepted)", True, False, COLOR_CARBON)
        ],
        before=2.8, after=1.5
    )
    add_bullet_item([
        ("Developed a multimodal emotion recognition architecture synchronizing multi-channel EEG (128Hz) and speech spectrograms via Cross-Modal Mutual Attention (CMMA) to capture inter-modal temporal-spatial dynamics.", False)
    ])
    add_bullet_item([
        ("Integrated an Emotion-Aware Gating (EAG) WGAN-GP generator with a PPO reinforcement learning controller, dynamically scheduling synthetic-to-real training batches against discriminator reward stability.", False)
    ])
    add_bullet_item([
        ("Evaluated on DEAP/SEED benchmarks via LOSO cross-validation across 4 emotion classes, achieving ", False),
        ("82.55% accuracy", True),
        (" (+7.4% over baselines), ", False),
        ("0.83 macro F1-score", True),
        (", and ", False),
        ("0.77 Cohen’s kappa", True),
        (", open-sourcing checkpoints on ", False),
        ("link", "https://huggingface.co/r5avindra/amers-checkpoints", "Hugging Face", True),
        (".", False)
    ])

    # SmartCap
    add_tab_heading(
        left_runs=[
            ("link", "https://github.com/RAVINDRA8008/SmartCap-Real-Time-Synchronized-Subtitles-for-Videos", "SmartCap: Automated Subtitle & Transcoding Pipeline", True, False),
            ("  •  ", False, False, COLOR_SLATE),
            ("Python, Whisper, FFmpeg, ONNX", False, True, COLOR_CARBON)
        ],
        right_runs=[
            ("link", "https://ieeexplore.ieee.org/document/11085491", "IEEE ICICV 2025", True, False)
        ],
        before=3.2, after=1.5
    )
    add_bullet_item([
        ("Built an automated transcription pipeline combining Whisper with timestamp alignment for frame-accurate subtitles (.srt/.vtt), quantizing to INT8 via ONNX Runtime to achieve a ", False),
        ("0.35x Real-Time Factor (RTF)", True),
        (", published as Lead Author (Doc ID: 11085491).", False)
    ])
    add_bullet_item([
        ("Architected an asynchronous worker pipeline orchestrating FFmpeg stream filters for dynamic audio normalization and hardcoded subtitle burning, isolating CPU-bound transcoding to eliminate event-loop starvation.", False)
    ])

    # Smart QR Parking
    add_tab_heading(
        left_runs=[
            ("link", "https://github.com/RAVINDRA8008/Smart-QR-Based-Parking-System-main", "Smart QR-Based University Parking System", True, False),
            ("  •  ", False, False, COLOR_SLATE),
            ("Flask, Python, PostgreSQL, Redis", False, True, COLOR_CARBON)
        ],
        right_runs=[
            ("link", "https://ieeexplore.ieee.org/document/11166870", "IEEE CONIT 2025", True, False)
        ],
        before=3.2, after=1.5
    )
    add_bullet_item([
        ("Designed a campus parking management application with HMAC-SHA256 signed dynamic QR codes, timestamped nonces cached in Redis to prevent replay attacks, and Twilio OTP verification, published as Co-Author (Doc ID: 11166870).", False)
    ])
    add_bullet_item([
        ("Engineered slot reservation concurrency using optimistic row-level locking with versioning in PostgreSQL, maintaining ", False),
        ("zero double-booking anomalies and a 99.8% transaction success rate", True),
        (" under simulated 1,000-user rush-hour contention.", False)
    ])


    # ==================== TECHNICAL SKILLS ====================
    add_section_header("Technical Skills")

    skills_data = [
        ("Languages: ", "Python, C++, SQL (PostgreSQL, MySQL), JavaScript, TypeScript, Bash, Shell Scripting"),
        ("AI/ML & Research: ", "PyTorch, TensorFlow, Scikit-learn, Hugging Face, Multimodal Learning, WGAN-GP, Reinforcement Learning, PPO, NLP, EEG Signal Processing, Vector Search, ChromaDB"),
        ("Generative AI & Speech: ", "Whisper, Faster-Whisper, ONNX Runtime, Model Quantization, Sentence Transformers, RAG, FFmpeg, Audio/Speech Processing (STT/TTS)"),
        ("Backend & Systems: ", "FastAPI, Flask, Django, Node.js, Next.js, React, RESTful APIs, WebSockets, Redis, BullMQ, Celery, Microservices"),
        ("Cloud, DevOps & Observability: ", "AWS (EC2, S3, Lambda, IAM), Cloudflare R2, Docker, Kubernetes, Terraform, GitHub Actions, Linux, Git, Prometheus, Grafana")
    ]

    for label, text in skills_data:
        p = doc.add_paragraph()
        format_para(p, before=0.0, after=2.8, line_spacing=1.05)
        r_lbl = p.add_run(label)
        r_lbl.font.name = "Arial"
        r_lbl.font.size = Pt(9.35)
        r_lbl.font.bold = True
        r_lbl.font.color.rgb = COLOR_CARBON
        
        r_txt = p.add_run(text)
        r_txt.font.name = "Arial"
        r_txt.font.size = Pt(9.35)
        r_txt.font.color.rgb = COLOR_CARBON

    # Certifications Row with Hyperlinks
    p_cert = doc.add_paragraph()
    format_para(p_cert, before=0.0, after=3.0, line_spacing=1.05)
    r_cert = p_cert.add_run("Certifications: ")
    r_cert.font.name = "Arial"
    r_cert.font.size = Pt(9.35)
    r_cert.font.bold = True
    r_cert.font.color.rgb = COLOR_CARBON
    
    add_hyperlink(p_cert, "https://catalog-education.oracle.com/pls/certview/sharebadge?id=612702728476686D7B2D24830AC8D7769D0C9345E82B11C94343869FEEB8DF92", 
                  "Oracle Certified Professional: MySQL 8.0 Database Developer (1Z0-909)", color=HEX_CARBON, size_pt=9.35)
    
    r_sep = p_cert.add_run("  •  ")
    r_sep.font.name = "Arial"
    r_sep.font.size = Pt(9.35)
    r_sep.font.color.rgb = COLOR_SLATE
    
    add_hyperlink(p_cert, "https://www.credly.com/badges/3dc45737-a240-4ebd-865c-ac932ab9d71c/public_url",
                  "AWS Certified Cloud Practitioner", color=HEX_CARBON, size_pt=9.35)


    # ==================== EDUCATION ====================
    add_section_header("Education")

    add_tab_heading(
        left_runs=[("SRM Institute of Science and Technology", True, False, COLOR_CARBON)],
        right_runs=[("Chennai, India", False, False, COLOR_SLATE)],
        before=2.8, after=0.5
    )
    add_tab_heading(
        left_runs=[
            ("B.Tech in Computer Science and Engineering – Cloud Computing ", False, True, COLOR_CARBON),
            ("(CGPA: 8.01/10)", False, False, COLOR_SLATE)
        ],
        right_runs=[("May 2026", False, False, COLOR_SLATE)],
        before=0.0, after=1.5
    )

    # 3. Save to DOCX
    out_path_resume12 = os.path.abspath("resume12.docx")
    out_path_single = os.path.abspath("Ravindra_Chowdary_Jonnagadla_Resume_SinglePage.docx")
    out_path_full = os.path.abspath("Ravindra_Chowdary_Jonnagadla_Resume.docx")
    
    doc.save(out_path_resume12)
    doc.save(out_path_single)
    try:
        doc.save(out_path_full)
    except PermissionError:
        print(f"Notice: {out_path_full} was locked by Word. Saved to {out_path_single} & {out_path_resume12}.")

    print("DOCX files generated successfully.")

if __name__ == "__main__":
    create_resume()
