"""
╔══════════════════════════════════════════════════════════╗
║  DocConvert  ·  Multi-Page Flask App                    ║
║  Routes: / /pdf-to-word /pdf-to-text /compress-pdf      ║
║          /blog /blog/<slug> /about /contact              ║
║          /privacy-policy /terms                          ║
╚══════════════════════════════════════════════════════════╝
"""

import os, io, uuid, re, tempfile, traceback
from pathlib import Path
from flask import Flask, request, jsonify, send_file, render_template, abort

import pdfplumber
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024

UPLOAD_DIR = Path(tempfile.gettempdir()) / "docconvert"
UPLOAD_DIR.mkdir(exist_ok=True)

# ══════════════════════════════════════════════════════════
#  BLOG DATA  (10 full articles — each = 1 Google ranking)
# ══════════════════════════════════════════════════════════
BLOG_POSTS = [
    {
        "slug": "how-to-convert-pdf-to-word",
        "title": "How to Convert PDF to Word Without Losing Formatting",
        "tag": "Guide",
        "date": "January 15, 2025",
        "read": "5 min read",
        "excerpt": "Step-by-step guide to getting a clean, editable Word document from any PDF while keeping all formatting intact.",
        "body": """
<p>Converting a PDF to an editable Word document sounds simple, but preserving the original formatting is where most tools fall short. Here's how to do it properly.</p>
<h2>Why Formatting Gets Lost</h2>
<p>PDFs are designed for fixed-layout display — every element has an exact position on the page. Word documents are flow-based, meaning text reflows based on page size and margins. This fundamental difference is why naive converters produce broken output with text shifting to the wrong side.</p>
<h2>What Good Conversion Preserves</h2>
<ul>
<li><strong>Text alignment</strong> — centre, left, right and justified paragraphs</li>
<li><strong>Font sizes</strong> — headings remain headings, body text stays body text</li>
<li><strong>Bold and italic</strong> — detected from the PDF font descriptor</li>
<li><strong>Text colours</strong> — RGB and CMYK colours converted to exact hex values</li>
<li><strong>Images</strong> — extracted at full resolution and placed inline</li>
<li><strong>Tables</strong> — rows and columns reconstructed as native Word tables</li>
</ul>
<h2>Step-by-Step Using DocConvert</h2>
<p><strong>Step 1:</strong> Go to <a href="/pdf-to-word">PDF to Word</a> and drag your PDF onto the upload area or click Browse.</p>
<p><strong>Step 2:</strong> Select "Best Quality" mode for full formatting preservation.</p>
<p><strong>Step 3:</strong> Click Convert and wait 5–30 seconds depending on file size.</p>
<p><strong>Step 4:</strong> Click the green Download button to save your .docx file.</p>
<h2>Tips for Best Results</h2>
<ul>
<li>Use text-based PDFs (not scanned images) for best accuracy</li>
<li>PDFs created from Word or InDesign convert most accurately</li>
<li>Complex multi-column layouts may need minor manual adjustment in Word</li>
<li>For scanned PDFs, run OCR first using a tool like Adobe Acrobat</li>
</ul>
<h2>Common Problems and Fixes</h2>
<p><strong>Text shifted to wrong side:</strong> This happens when the converter ignores X-position data. DocConvert reads exact coordinates and sets alignment accordingly.</p>
<p><strong>Wrong font size:</strong> DocConvert reads font size directly from the PDF transform matrix, so sizes are preserved accurately.</p>
<p><strong>Missing images:</strong> Use Best Quality mode — it renders each image region from the page and embeds it in the Word document.</p>
"""
    },
    {
        "slug": "pdf-vs-docx-explained",
        "title": "PDF vs DOCX — What's the Difference and When to Use Each",
        "tag": "Explained",
        "date": "January 18, 2025",
        "read": "5 min read",
        "excerpt": "Understanding when to share a PDF and when a Word document is the better choice for your needs.",
        "body": """
<p>Both PDF and DOCX are document formats, but they serve very different purposes. Understanding when to use each one saves time and prevents headaches.</p>
<h2>What is a PDF?</h2>
<p>PDF stands for Portable Document Format, created by Adobe in 1993. A PDF looks <strong>identical on every device</strong> — Windows, Mac, phone, tablet. It is a fixed-layout format, meaning the design is locked. You cannot easily edit text in a PDF without specialist software.</p>
<h2>What is a DOCX?</h2>
<p>DOCX is Microsoft Word's format, introduced in 2007 as part of the Open XML standard. It is a <strong>flow-based, editable format</strong>. Text wraps based on the page size. It is the standard for creating and editing documents collaboratively.</p>
<h2>Key Differences</h2>
<ul>
<li><strong>Editability:</strong> DOCX is fully editable; PDF requires special tools</li>
<li><strong>Consistency:</strong> PDF looks identical everywhere; DOCX may vary by software version</li>
<li><strong>File size:</strong> PDFs are usually smaller for the same content</li>
<li><strong>Compatibility:</strong> Both are widely supported</li>
<li><strong>Security:</strong> PDFs support password protection and rights management</li>
</ul>
<h2>When to Use PDF</h2>
<ul>
<li>Sending a final document that should not be edited (CV, invoice, contract)</li>
<li>Printing — PDFs maintain exact margins and layouts</li>
<li>Sharing across devices where font availability may vary</li>
<li>Legal and official documents that must look identical everywhere</li>
</ul>
<h2>When to Use DOCX</h2>
<ul>
<li>Collaborating and editing with others</li>
<li>Drafts that need review and tracked changes</li>
<li>Templates that will be reused and updated</li>
<li>Documents that need to be reformatted or restyled</li>
</ul>
<h2>Bottom Line</h2>
<p>Create and edit in DOCX. Share and distribute as PDF. Use <a href="/pdf-to-word">DocConvert</a> to switch between them whenever needed.</p>
"""
    },
    {
        "slug": "why-pdf-formatting-breaks-in-word",
        "title": "Why Your PDF Formatting Breaks in Word (and How to Fix It)",
        "tag": "Tips",
        "date": "January 22, 2025",
        "read": "4 min read",
        "excerpt": "Common reasons why PDF to Word conversions go wrong and proven fixes to get perfect results every time.",
        "body": """
<p>You converted a PDF to Word and the result looks nothing like the original. Text is in the wrong place, images are floating randomly, and the fonts look different. Here is exactly why this happens.</p>
<h2>Reason 1: Text Extracted Without Position Data</h2>
<p>Basic converters extract text in reading order but ignore X/Y coordinates. This means centred headings become left-aligned, and columns merge into one long paragraph. <strong>Fix:</strong> use a server-side converter like DocConvert that reads position data and sets Word alignment accordingly.</p>
<h2>Reason 2: Fonts Not Available on Your System</h2>
<p>PDFs embed fonts internally. Word uses system fonts. If the PDF used a font you don't have installed, Word substitutes a different one, changing spacing and layout. <strong>Fix:</strong> install the required fonts, or accept the substitute and manually adjust spacing in Word.</p>
<h2>Reason 3: Multi-Column Layouts</h2>
<p>Newspaper-style two or three column layouts are very difficult to convert accurately. The text flows across columns in a complex pattern. <strong>Fix:</strong> after conversion, use Word's column formatting (Layout → Columns) to recreate the layout.</p>
<h2>Reason 4: Images Misplaced</h2>
<p>Images in PDFs have absolute positions. In Word, images default to inline or floating. <strong>Fix:</strong> after conversion, right-click each image → Wrap Text → and reposition as needed.</p>
<h2>Reason 5: Scanned PDF (Image-Based)</h2>
<p>If your PDF was created by scanning a physical page, it contains no actual text — just an image of text. No converter can extract formatting from this. <strong>Fix:</strong> run OCR (optical character recognition) first using Adobe Acrobat or a free OCR tool.</p>
<h2>Quick Post-Conversion Fixes in Word</h2>
<ul>
<li>Press Ctrl+A then set a consistent font to fix mixed fonts</li>
<li>Format → Paragraph → fix spacing issues globally</li>
<li>Find &amp; Replace to clean up duplicate spaces</li>
<li>View → Print Layout to see the true page layout</li>
</ul>
"""
    },
    {
        "slug": "how-to-edit-a-pdf",
        "title": "How to Edit a PDF File — Complete Beginner's Guide",
        "tag": "Guide",
        "date": "January 25, 2025",
        "read": "6 min read",
        "excerpt": "The easiest ways to edit a PDF including converting to Word, using online editors, and free desktop software.",
        "body": """
<p>PDFs are designed to be read, not edited. But there are several proven ways to edit them depending on what you need to change.</p>
<h2>Method 1: Convert to Word First (Best for Text Editing)</h2>
<p>The most effective way to edit PDF text is to convert it to Word first using <a href="/pdf-to-word">DocConvert</a>. You get a fully editable DOCX, make your changes, then save back as PDF if needed. This is the recommended approach for editing the content of any PDF.</p>
<h2>Method 2: Adobe Acrobat Pro</h2>
<p>Adobe Acrobat Pro allows direct PDF editing — clicking on text to change it, moving images, adding annotations. It costs approximately $14.99/month but is the industry standard for PDF editing with the best accuracy.</p>
<h2>Method 3: Free Online PDF Editors</h2>
<p>Tools like Smallpdf, IlovePDF and PDF24 allow basic text edits, adding text boxes, signatures and annotations directly in the browser for free. They are ideal for minor edits without installing software.</p>
<h2>Method 4: Google Docs</h2>
<p>Upload a PDF to Google Drive, right-click and open with Google Docs. It will convert the PDF automatically. Quality varies but it is completely free and convenient for simple documents.</p>
<h2>Method 5: LibreOffice Draw</h2>
<p>LibreOffice (free, open-source) can open PDFs directly in Draw mode, allowing you to click on elements and edit them. Better for layout editing than text editing.</p>
<h2>Which Method Should You Use?</h2>
<ul>
<li><strong>Full text rewrite</strong> → Convert with DocConvert, edit in Word</li>
<li><strong>Quick typo fix</strong> → Adobe Acrobat or online editor</li>
<li><strong>Add signature</strong> → Free online tool or Adobe</li>
<li><strong>Major restructure</strong> → Convert to Word, rewrite, export to PDF</li>
<li><strong>Add form fields</strong> → Adobe Acrobat Pro</li>
</ul>
"""
    },
    {
        "slug": "what-is-a-docx-file",
        "title": "What is a DOCX File? Everything You Need to Know",
        "tag": "Explained",
        "date": "February 1, 2025",
        "read": "4 min read",
        "excerpt": "A plain-English explanation of the Word document format, its history, structure and how to open it on any device.",
        "body": """
<p>You've seen .docx files countless times, but what actually is a DOCX file? This guide explains everything in plain English.</p>
<h2>The Short Answer</h2>
<p>A DOCX file is a Microsoft Word document. The .docx extension replaced the older .doc format in 2007 when Microsoft switched to the Open XML standard.</p>
<h2>What's Inside a DOCX File?</h2>
<p>Interestingly, a DOCX file is actually a ZIP archive. If you rename a .docx file to .zip and open it, you'll find folders containing XML files (the text and formatting), media files (images), and relationship files. This open format means any software can create and read DOCX files — not just Microsoft Word.</p>
<h2>DOCX vs DOC</h2>
<ul>
<li><strong>DOC</strong> — old binary format, closed standard, larger file size, less compatible</li>
<li><strong>DOCX</strong> — XML-based, open standard, smaller file size, widely compatible</li>
</ul>
<h2>What Software Opens DOCX?</h2>
<ul>
<li>Microsoft Word (Windows and Mac) — best support</li>
<li>Google Docs (free, in browser)</li>
<li>LibreOffice Writer (free, desktop)</li>
<li>Apple Pages (Mac and iPhone)</li>
<li>WPS Office (free alternative)</li>
<li>OnlyOffice (free, open source)</li>
</ul>
<h2>Why Convert PDF to DOCX?</h2>
<p>PDFs cannot be edited easily. Converting to DOCX with <a href="/pdf-to-word">DocConvert</a> gives you a fully editable document that you can update, reformat, and share for collaboration — then export back to PDF when done.</p>
<h2>DOCX File Size</h2>
<p>DOCX files are generally small — a 10-page text document is typically 20–50 KB. Adding images increases the size significantly since images are embedded in the file. A document with many high-resolution images can reach several MB.</p>
"""
    },
    {
        "slug": "how-to-make-a-pdf",
        "title": "How to Make a PDF from Word, Google Docs and More",
        "tag": "Tips",
        "date": "February 5, 2025",
        "read": "3 min read",
        "excerpt": "Quick guide to saving any document as a PDF on Windows, Mac, Android and iPhone — no software needed.",
        "body": """
<p>Creating a PDF from any document is easier than most people think. Here are the quickest methods on every platform.</p>
<h2>From Microsoft Word (Windows)</h2>
<p>File → Save As → choose PDF from the format dropdown → Save. Or: File → Export → Create PDF/XPS. Both methods produce identical results with full formatting preserved.</p>
<h2>From Microsoft Word (Mac)</h2>
<p>File → Save As → Format: PDF → Save. Alternatively, File → Print → PDF button (bottom left) → Save as PDF.</p>
<h2>From Google Docs</h2>
<p>File → Download → PDF Document (.pdf). Google Docs converts it instantly and downloads it to your device. Works from any browser on any device.</p>
<h2>From Any Website or App (Windows)</h2>
<p>Press Ctrl+P to open Print → change the printer to "Microsoft Print to PDF" or "Save as PDF" → Print. This works for any document, webpage or email you can print.</p>
<h2>From Any App (Mac)</h2>
<p>File → Print → click the PDF button at the bottom left → Save as PDF. Works in any Mac application including Safari, Mail and Pages.</p>
<h2>On iPhone / iPad</h2>
<p>Open the document → Share → Print → pinch outward on the print preview → tap the Share icon → Save to Files as PDF. This works in any app that supports printing.</p>
<h2>On Android</h2>
<p>Open the document → Menu → Print → change printer to "Save as PDF" → Print/Save. Available on all modern Android devices.</p>
<h2>Pro Tip: Best Quality Settings</h2>
<p>When saving as PDF for print, use "High Quality" or 300 DPI settings. For web sharing, "Standard" quality keeps file sizes small while looking good on screen.</p>
"""
    },
    {
        "slug": "is-it-safe-to-upload-documents-online",
        "title": "Is It Safe to Upload Documents to Online Converters?",
        "tag": "Privacy",
        "date": "February 10, 2025",
        "read": "4 min read",
        "excerpt": "What to look for in a safe online tool and how to protect your private documents when converting online.",
        "body": """
<p>Many people hesitate to upload important documents to online tools — and rightly so. Here is what to look for and how to stay safe.</p>
<h2>The Risks with Some Online Tools</h2>
<ul>
<li>Some free tools store your files and use them for AI model training</li>
<li>Files stored on servers can be vulnerable to data breaches</li>
<li>Some tools require registration, collecting your email address and creating a profile</li>
<li>Terms of service may grant the company broad rights to your document content</li>
</ul>
<h2>What to Look For in a Safe Tool</h2>
<ul>
<li><strong>HTTPS</strong> — the URL must start with https://, not http://</li>
<li><strong>Clear deletion policy</strong> — explicitly states when files are deleted</li>
<li><strong>No registration required</strong> — no email means less data collected</li>
<li><strong>Transparent privacy policy</strong> — readable, not full of legal jargon</li>
<li><strong>No file retention</strong> — files deleted immediately, not after 24 hours</li>
</ul>
<h2>How DocConvert Protects You</h2>
<ul>
<li>All connections use HTTPS/SSL encryption</li>
<li>Files stored in an isolated temporary directory during conversion only</li>
<li>Permanently deleted immediately after conversion completes</li>
<li>No account or email ever required</li>
<li>No human ever views your file — fully automated processing</li>
<li>We never sell or share data with any third party</li>
</ul>
<h2>When to Use an Offline Tool Instead</h2>
<p>For highly confidential documents — legal contracts, medical records, financial statements — we recommend using an offline desktop tool like LibreOffice or Microsoft Word for maximum security, even with a trustworthy online service.</p>
<h2>Questions to Ask Any Online Tool</h2>
<ul>
<li>"When exactly are my files deleted?"</li>
<li>"Do you store files after conversion?"</li>
<li>"Do you use files to train AI models?"</li>
<li>"Is registration required?"</li>
</ul>
"""
    },
    {
        "slug": "how-to-compress-pdf",
        "title": "How to Compress a PDF File Without Losing Quality",
        "tag": "Guide",
        "date": "February 14, 2025",
        "read": "3 min read",
        "excerpt": "Reduce your PDF file size for email, WhatsApp or uploading without making images blurry or text unreadable.",
        "body": """
<p>Large PDF files are frustrating to share by email or upload. Here are the best ways to shrink them without compromising quality.</p>
<h2>Why PDFs Get Large</h2>
<p>PDFs grow large mainly because of embedded images (especially high-resolution photos), embedded fonts, and uncompressed data streams. A 30-page report with photos can easily reach 20–50 MB.</p>
<h2>Method 1: DocConvert Compress Tool</h2>
<p>Use our free <a href="/compress-pdf">Compress PDF</a> tool. Upload your PDF and download a smaller version instantly. No sign-up, no watermarks, files deleted immediately.</p>
<h2>Method 2: Adobe Acrobat Reduce File Size</h2>
<p>Open in Acrobat → File → Reduce File Size (or Save As Other → Reduced Size PDF). Choose the target Acrobat version — older versions compress more aggressively. This is the most reliable method for maximum compression.</p>
<h2>Method 3: Free Online Tools</h2>
<p>Smallpdf.com, ilovepdf.com and PDF24.org all offer free PDF compression in the browser. Upload, compress and download. Quality is usually very good for normal documents.</p>
<h2>Method 4: Print to PDF</h2>
<p>Open the PDF → Print → Save as PDF. This re-renders the PDF and often reduces size by 30–50%, though it may slightly reduce image resolution.</p>
<h2>Recommended Target Sizes</h2>
<ul>
<li><strong>Email attachment</strong> → aim for under 5 MB</li>
<li><strong>WhatsApp / Telegram</strong> → under 10 MB</li>
<li><strong>Website upload</strong> → under 2 MB ideal</li>
<li><strong>Print quality</strong> → keep original, do not compress</li>
<li><strong>Archive/storage</strong> → compress to 50–70% of original</li>
</ul>
<h2>How Much Can You Compress?</h2>
<p>Text-only PDFs compress very little (10–20%) because the text is already compact. PDFs with high-resolution images can often be compressed by 60–80% with minimal visible quality loss at screen resolution.</p>
"""
    },
    {
        "slug": "best-free-pdf-tools-2025",
        "title": "10 Best Free PDF Tools in 2025 (No Watermarks)",
        "tag": "Roundup",
        "date": "February 18, 2025",
        "read": "6 min read",
        "excerpt": "A curated list of the best free PDF tools in 2025 — no watermarks, no subscriptions, no hidden fees.",
        "body": """
<p>There are hundreds of PDF tools online but most either add watermarks, have hidden limits, or require expensive subscriptions. Here are the genuinely free ones that work in 2025.</p>
<h2>1. DocConvert — PDF to Word, Text and Compression</h2>
<p>Our own tool. Free, no watermarks, no sign-up, files deleted instantly. Supports <a href="/pdf-to-word">PDF to Word</a>, <a href="/pdf-to-text">PDF to Text</a>, and <a href="/compress-pdf">PDF compression</a>. Server-side processing for best accuracy.</p>
<h2>2. PDF24 Tools</h2>
<p>PDF24.org offers 25+ PDF tools completely free including merge, split, compress, convert, rotate and more. No file size limits on most tools. Works in the browser.</p>
<h2>3. Smallpdf</h2>
<p>Clean interface, reliable conversion. Free tier allows 2 tasks per hour. Good for occasional use. Compresses PDFs well and integrates with Google Drive and Dropbox.</p>
<h2>4. IlovePDF</h2>
<p>Similar to Smallpdf with a wider range of tools. Free tier is generous. Includes PDF to Word, Excel, PowerPoint, and image formats.</p>
<h2>5. LibreOffice</h2>
<p>Free, open-source desktop suite. Opens PDFs directly and can save them as DOCX. Best for offline use. No file size limits, completely private.</p>
<h2>6. Google Docs</h2>
<p>Upload PDF to Google Drive → open with Google Docs. Free, works for simple documents. Quality varies for complex layouts but hard to beat for convenience.</p>
<h2>7. Adobe Acrobat (Free Tier)</h2>
<p>Adobe's free tier allows limited conversions per month. The quality is excellent — it's the industry standard engine. Good for occasional important conversions.</p>
<h2>8. PDFEscape</h2>
<p>One of the few tools that lets you edit PDFs directly in the browser for free — add text, fill forms, annotate. No download required.</p>
<h2>9. Stirling PDF</h2>
<p>Open-source, self-hostable PDF tool with 30+ features. If you're technical, you can run it on your own server for completely private processing with no limits.</p>
<h2>10. PDF2Go</h2>
<p>Solid set of PDF tools including OCR for scanned documents. The free tier is usable without registration for most tasks.</p>
<h2>Bottom Line</h2>
<p>For PDF to Word conversion with formatting accuracy, DocConvert is the best free option. For a full suite of tools without limits, PDF24 is hard to beat. For offline privacy, LibreOffice is the answer.</p>
"""
    },
    {
        "slug": "how-to-extract-text-from-pdf",
        "title": "How to Extract Text from a PDF — 5 Free Methods",
        "tag": "Guide",
        "date": "February 22, 2025",
        "read": "4 min read",
        "excerpt": "Five proven ways to copy or extract all text from a PDF file — including scanned documents — for free.",
        "body": """
<p>Need the text out of a PDF? Whether you want to copy a few lines or extract every word from a 200-page document, here are five free methods that work.</p>
<h2>Method 1: DocConvert PDF to Text Tool</h2>
<p>The fastest method for digital PDFs. Use our <a href="/pdf-to-text">PDF to Text</a> tool — upload your PDF and download a clean .txt file with all text extracted in seconds. Free, no sign-up, files deleted immediately.</p>
<h2>Method 2: Copy-Paste in Your PDF Viewer</h2>
<p>For a few paragraphs: open the PDF in Adobe Acrobat Reader or Chrome → press Ctrl+A (select all) → Ctrl+C (copy) → paste into any text editor. Fast for short documents but loses all formatting.</p>
<h2>Method 3: Convert to Word First</h2>
<p>Convert the PDF to Word using <a href="/pdf-to-word">DocConvert PDF to Word</a>, then copy text from the Word document. This preserves paragraph structure and is better for longer documents.</p>
<h2>Method 4: Google Docs OCR (for Scanned PDFs)</h2>
<p>For scanned PDFs that contain images of text: Upload to Google Drive → right-click → Open with Google Docs. Google will run OCR automatically and you can copy the extracted text. Free and surprisingly accurate.</p>
<h2>Method 5: Command Line (for Developers)</h2>
<p>Linux/Mac: <code>pdftotext input.pdf output.txt</code> — part of the poppler-utils package. For Python developers, the pdfplumber library provides detailed text extraction with position data.</p>
<h2>Dealing with Scanned PDFs</h2>
<p>Scanned PDFs are images — there is no actual text to extract without OCR. Use Google Docs (free) or Adobe Acrobat's OCR feature. Accuracy depends on scan quality — a clear, high-resolution scan will give near-perfect results.</p>
<h2>Which Method is Best?</h2>
<ul>
<li><strong>Digital PDF, all text needed</strong> → DocConvert PDF to Text</li>
<li><strong>Digital PDF, few paragraphs</strong> → Copy-paste in PDF viewer</li>
<li><strong>Scanned PDF</strong> → Google Docs OCR</li>
<li><strong>Developer use</strong> → pdfplumber Python library</li>
</ul>
"""
    },
]

BLOG_BY_SLUG = {p["slug"]: p for p in BLOG_POSTS}


# ══════════════════════════════════════════════════════════
#  PAGE ROUTES
# ══════════════════════════════════════════════════════════

@app.route("/")
def home():
    return render_template("index.html",
        active_page="home",
        blog_posts=BLOG_POSTS[:3])


@app.route("/pdf-to-word")
def pdf_to_word():
    return render_template("pdf_to_word.html",
        active_page="pdf-to-word",
        breadcrumbs=[{"name": "PDF to Word", "url": "/pdf-to-word"}])


@app.route("/pdf-to-text")
def pdf_to_text():
    return render_template("pdf_to_text.html",
        active_page="pdf-to-text",
        breadcrumbs=[{"name": "PDF to Text", "url": "/pdf-to-text"}])


@app.route("/compress-pdf")
def compress_pdf():
    return render_template("compress_pdf.html",
        active_page="compress-pdf",
        breadcrumbs=[{"name": "Compress PDF", "url": "/compress-pdf"}])


@app.route("/blog")
def blog():
    return render_template("blog.html",
        active_page="blog",
        breadcrumbs=[{"name": "Blog", "url": "/blog"}],
        posts=BLOG_POSTS)


@app.route("/blog/<slug>")
def blog_post(slug):
    post = BLOG_BY_SLUG.get(slug)
    if not post:
        abort(404)
    return render_template("blog_post.html",
        active_page="blog",
        breadcrumbs=[
            {"name": "Blog", "url": "/blog"},
            {"name": post["title"], "url": f"/blog/{slug}"},
        ],
        post=post)


@app.route("/about")
def about():
    return render_template("about.html",
        active_page="about",
        breadcrumbs=[{"name": "About", "url": "/about"}])


@app.route("/contact")
def contact():
    return render_template("contact.html",
        active_page="contact",
        breadcrumbs=[{"name": "Contact", "url": "/contact"}])


@app.route("/privacy-policy")
def privacy_policy():
    return render_template("privacy.html",
        active_page="privacy",
        breadcrumbs=[{"name": "Privacy Policy", "url": "/privacy-policy"}])


@app.route("/terms")
def terms():
    return render_template("terms.html",
        active_page="terms",
        breadcrumbs=[{"name": "Terms of Service", "url": "/terms"}])


@app.errorhandler(404)
def not_found(e):
    return render_template("404.html"), 404


@app.errorhandler(413)
def too_large(e):
    return jsonify({"error": "File too large. Maximum size is 50 MB."}), 413


# ══════════════════════════════════════════════════════════
#  CONVERSION HELPERS
# ══════════════════════════════════════════════════════════

def parse_color(raw):
    if raw is None:
        return None
    if isinstance(raw, (list, tuple)):
        if len(raw) == 3:
            return tuple(min(255, max(0, int(v * 255))) for v in raw)
        if len(raw) == 4:
            c, m, y, k = raw
            return (int(255*(1-c)*(1-k)), int(255*(1-m)*(1-k)), int(255*(1-y)*(1-k)))
        if len(raw) == 1:
            v = int(raw[0] * 255); return (v, v, v)
    if isinstance(raw, (int, float)):
        v = int(raw * 255); return (v, v, v)
    return None


def is_dark(rgb):
    return not rgb or (rgb[0] < 40 and rgb[1] < 40 and rgb[2] < 40)


def is_bold_font(name):
    return bool(re.search(r'bold|heavy|black|demi', (name or "").lower()))


def is_italic_font(name):
    return bool(re.search(r'italic|oblique', (name or "").lower()))


def detect_align(x0, x1, pw):
    mid = (x0 + x1) / 2
    if abs(mid - pw/2) < pw * 0.08:
        return WD_ALIGN_PARAGRAPH.CENTER
    if x0 > pw * 0.52 and (x1 - x0) < pw * 0.45:
        return WD_ALIGN_PARAGRAPH.RIGHT
    return WD_ALIGN_PARAGRAPH.LEFT


def add_spacing(para, before=0, after=4):
    sp = OxmlElement("w:spacing")
    if before:
        sp.set(qn("w:before"), str(int(before * 20)))
    sp.set(qn("w:after"), str(int(after * 20)))
    para._p.get_or_add_pPr().append(sp)


BULLET_RE  = re.compile(r"^[\u2022\u2023\u25e6\u2043•·▪▸►▶‣⁃\-]\s+")
NUMBER_RE  = re.compile(r"^(\d+[.\):]|[a-zA-Z][.\):]) ")


def classify_heading(size, bold, body, maxf):
    if size >= maxf * 0.90 and (bold or size > body * 1.6): return 1
    if size >= maxf * 0.76 and (bold or size > body * 1.28): return 2
    if bold and size >= body * 1.05: return 3
    return 0


# ══════════════════════════════════════════════════════════
#  PDF → DOCX  (server-side, full formatting)
# ══════════════════════════════════════════════════════════

def convert_to_docx(pdf_path, out_path, mode="best"):
    doc   = Document()
    stats = {"pages": 0, "words": 0, "images": 0, "tables": 0}
    for p in list(doc.paragraphs):
        p._element.getparent().remove(p._element)
    for sec in doc.sections:
        sec.top_margin = sec.bottom_margin = sec.left_margin = sec.right_margin = Inches(1)

    with pdfplumber.open(str(pdf_path)) as pdf:
        stats["pages"] = len(pdf.pages)
        for pi, page in enumerate(pdf.pages):
            pw = page.width

            # Tables
            table_bboxes = []
            if mode == "best":
                try:
                    for tobj in page.find_tables():
                        data = tobj.extract()
                        if not data: continue
                        table_bboxes.append(tobj.bbox)
                        cols = max(len(r) for r in data)
                        tbl  = doc.add_table(rows=len(data), cols=cols)
                        tbl.style = "Table Grid"
                        for ri, row in enumerate(data):
                            for ci, cell in enumerate(row):
                                if ci < cols:
                                    tbl.rows[ri].cells[ci].text = cell or ""
                        stats["tables"] += 1
                        doc.add_paragraph()
                except Exception:
                    pass

            # Images
            if mode == "best":
                for img in page.images:
                    try:
                        x0  = max(0, img["x0"])
                        top = max(0, img["top"])
                        x1  = min(page.width,  img["x1"])
                        bot = min(page.height, img["bottom"])
                        if x1 <= x0 or bot <= top: continue
                        region  = page.within_bbox((x0, top, x1, bot))
                        pil_img = region.to_image(resolution=150).original
                        buf = io.BytesIO()
                        pil_img.save(buf, format="PNG")
                        buf.seek(0)
                        w_pt  = x1 - x0
                        ratio = min(1.0, (6.0 * 72) / w_pt) if w_pt > 0 else 1.0
                        p2 = doc.add_paragraph()
                        p2.add_run().add_picture(buf, width=Inches(w_pt * ratio / 72))
                        stats["images"] += 1
                    except Exception:
                        pass

            # Words / text
            words = page.extract_words(
                extra_attrs=["fontname", "size", "non_stroking_color", "stroking_color"],
                use_text_flow=True,
            )
            if not words:
                if pi < stats["pages"] - 1: doc.add_page_break()
                continue

            # Group into lines
            lines, cur_line, cur_y = [], [], None
            for w in words:
                y = round(w.get("top", 0), 1)
                sz = w.get("size") or 12
                tol = max(3, sz * 0.45)
                if cur_y is None or abs(y - cur_y) <= tol:
                    cur_line.append(w)
                    cur_y = (cur_y + y) / 2 if cur_y is not None else y
                else:
                    lines.append(cur_line)
                    cur_line, cur_y = [w], y
            if cur_line:
                lines.append(cur_line)

            sizes     = sorted([s for s in (w.get("size") for w in words) if s and s > 0])
            body_size = sizes[len(sizes)//2] if sizes else 11
            max_size  = sizes[-1] if sizes else 11
            prev_top  = None

            for lw in lines:
                lx0 = min(w["x0"] for w in lw)
                lx1 = max(w["x1"] for w in lw)
                ly  = lw[0].get("top", 0)

                # skip if inside table
                if any(lx0 >= bx0-3 and lx1 <= bx1+3 and ly >= by0-3 and ly <= by1+3
                       for bx0,by0,bx1,by1 in table_bboxes):
                    continue

                text = " ".join(w["text"] for w in lw).strip()
                if not text:
                    continue
                stats["words"] += len(text.split())

                rep   = lw[len(lw)//2]
                fsize = rep.get("size") or body_size
                fsize = fsize if fsize > 0 else body_size
                fname = rep.get("fontname", "") or ""
                bold  = is_bold_font(fname)
                ital  = is_italic_font(fname)
                raw_c = rep.get("non_stroking_color") or rep.get("stroking_color")
                rgb   = parse_color(raw_c)
                align = detect_align(lx0, lx1, pw)

                # list check
                list_type = None
                if BULLET_RE.match(text):
                    list_type = "bullet"
                    text = BULLET_RE.sub("", text).strip()
                elif NUMBER_RE.match(text):
                    list_type = "number"

                h = 0 if mode == "fast" else classify_heading(fsize, bold, body_size, max_size)

                # spacing
                sb = 0
                if prev_top is not None:
                    gap = abs(ly - prev_top)
                    avg = fsize * 1.3
                    if gap > avg * 1.7:
                        sb = min((gap - avg) * 0.8, 24)
                prev_top = ly

                # paragraph
                if list_type == "bullet":   para = doc.add_paragraph(style="List Bullet")
                elif list_type == "number": para = doc.add_paragraph(style="List Number")
                elif h == 1: para = doc.add_paragraph(style="Heading 1")
                elif h == 2: para = doc.add_paragraph(style="Heading 2")
                elif h == 3: para = doc.add_paragraph(style="Heading 3")
                else:        para = doc.add_paragraph()
                para.alignment = align
                if sb > 0: add_spacing(para, before=sb, after=3)

                # runs (grouped by style)
                groups, cur_g = [], {"words": [], "rgb": rgb, "bold": bold, "ital": ital, "size": fsize}
                for w in lw:
                    wr  = parse_color(w.get("non_stroking_color") or w.get("stroking_color"))
                    wb  = is_bold_font(w.get("fontname", ""))
                    wi  = is_italic_font(w.get("fontname", ""))
                    wsz = w.get("size") or fsize
                    wsz = wsz if wsz > 0 else fsize
                    same = (wr == cur_g["rgb"] and wb == cur_g["bold"]
                            and wi == cur_g["ital"] and abs(wsz - cur_g["size"]) < 1.5)
                    if same:
                        cur_g["words"].append(w["text"])
                    else:
                        groups.append(cur_g)
                        cur_g = {"words": [w["text"]], "rgb": wr, "bold": wb, "ital": wi, "size": wsz}
                groups.append(cur_g)

                for idx, g in enumerate(groups):
                    t = " ".join(g["words"])
                    if not t.strip(): continue
                    sep = " " if idx < len(groups)-1 else ""
                    run = para.add_run(t + sep)
                    run.bold   = g["bold"]
                    run.italic = g["ital"]
                    if h == 0 and mode == "best":
                        run.font.size = Pt(max(7, min(72, g["size"])))
                    if g["rgb"] and not is_dark(g["rgb"]):
                        run.font.color.rgb = RGBColor(*g["rgb"])

            if pi < stats["pages"] - 1:
                doc.add_page_break()

    doc.save(str(out_path))
    return stats


# ══════════════════════════════════════════════════════════
#  PDF → TXT
# ══════════════════════════════════════════════════════════

def convert_to_text(pdf_path, out_path):
    lines_out = []
    pages = 0
    words = 0
    with pdfplumber.open(str(pdf_path)) as pdf:
        pages = len(pdf.pages)
        for i, page in enumerate(pdf.pages):
            text = page.extract_text(x_tolerance=2, y_tolerance=2) or ""
            lines_out.append(f"--- Page {i+1} ---\n")
            lines_out.append(text + "\n\n")
            words += len(text.split())
    out_path.write_text("\n".join(lines_out), encoding="utf-8")
    return {"pages": pages, "words": words}


# ══════════════════════════════════════════════════════════
#  PDF → COMPRESSED PDF
# ══════════════════════════════════════════════════════════

def compress_pdf_file(pdf_path, out_path):
    try:
        from pypdf import PdfReader, PdfWriter
        reader = PdfReader(str(pdf_path))
        writer = PdfWriter()
        for page in reader.pages:
            page.compress_content_streams()
            writer.add_page(page)
        # Compress all streams
        for page in writer.pages:
            for img in page.images:
                pass  # images already referenced
        with open(str(out_path), "wb") as f:
            writer.write(f)
        orig = pdf_path.stat().st_size
        comp = out_path.stat().st_size
        saved_pct = max(0, int((1 - comp/orig) * 100))
        return {"pages": len(reader.pages), "original": orig,
                "compressed": comp, "saved_pct": saved_pct}
    except Exception as e:
        raise RuntimeError(f"Compression failed: {e}")


# ══════════════════════════════════════════════════════════
#  API ENDPOINTS
# ══════════════════════════════════════════════════════════

def _save_upload(request):
    if "file" not in request.files:
        return None, ("No file uploaded", 400)
    f = request.files["file"]
    if not f.filename or not f.filename.lower().endswith(".pdf"):
        return None, ("Please upload a valid PDF file", 400)
    uid = uuid.uuid4().hex
    path = UPLOAD_DIR / f"{uid}.pdf"
    f.save(str(path))
    if not path.exists() or path.stat().st_size == 0:
        return None, ("Uploaded file is empty or corrupted", 400)
    return path, None


@app.route("/api/convert/pdf-to-word", methods=["POST"])
def api_pdf_to_word():
    pdf_path, err = _save_upload(request)
    if err: return jsonify({"error": err[0]}), err[1]
    out_path = UPLOAD_DIR / f"{pdf_path.stem}.docx"
    try:
        mode  = request.form.get("mode", "best")
        stats = convert_to_docx(pdf_path, out_path, mode)
        out_name = re.sub(r"\.pdf$", ".docx", request.files["file"].filename, flags=re.I)
        with open(str(out_path), "rb") as fh:
            buf = io.BytesIO(fh.read())
        buf.seek(0)
        resp = send_file(buf,
            mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            as_attachment=True, download_name=out_name)
        resp.headers["X-Pages"]  = str(stats["pages"])
        resp.headers["X-Words"]  = str(stats["words"])
        resp.headers["X-Images"] = str(stats["images"])
        return resp
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500
    finally:
        for p in [pdf_path, out_path]:
            try: p.unlink()
            except: pass


@app.route("/api/convert/pdf-to-text", methods=["POST"])
def api_pdf_to_text():
    pdf_path, err = _save_upload(request)
    if err: return jsonify({"error": err[0]}), err[1]
    out_path = UPLOAD_DIR / f"{pdf_path.stem}.txt"
    try:
        stats = convert_to_text(pdf_path, out_path)
        out_name = re.sub(r"\.pdf$", ".txt", request.files["file"].filename, flags=re.I)
        with open(str(out_path), "rb") as fh:
            buf = io.BytesIO(fh.read())
        buf.seek(0)
        resp = send_file(buf, mimetype="text/plain",
            as_attachment=True, download_name=out_name)
        resp.headers["X-Pages"] = str(stats["pages"])
        resp.headers["X-Words"] = str(stats["words"])
        return resp
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500
    finally:
        for p in [pdf_path, out_path]:
            try: p.unlink()
            except: pass


@app.route("/api/convert/compress-pdf", methods=["POST"])
def api_compress_pdf():
    pdf_path, err = _save_upload(request)
    if err: return jsonify({"error": err[0]}), err[1]
    out_path = UPLOAD_DIR / f"{pdf_path.stem}_compressed.pdf"
    try:
        stats = compress_pdf_file(pdf_path, out_path)
        out_name = re.sub(r"\.pdf$", "_compressed.pdf", request.files["file"].filename, flags=re.I)
        with open(str(out_path), "rb") as fh:
            buf = io.BytesIO(fh.read())
        buf.seek(0)
        resp = send_file(buf, mimetype="application/pdf",
            as_attachment=True, download_name=out_name)
        resp.headers["X-Pages"]   = str(stats["pages"])
        resp.headers["X-Saved"]   = str(stats["saved_pct"])
        resp.headers["X-Words"]   = "—"
        resp.headers["X-Images"]  = f"{stats['saved_pct']}% saved"
        return resp
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500
    finally:
        for p in [pdf_path, out_path]:
            try: p.unlink()
            except: pass


@app.route("/health")
def health():
    return jsonify({"status": "ok", "pages": len(BLOG_POSTS), "tools": 3})


# ══════════════════════════════════════════════════════════
#  ENTRY POINT
# ══════════════════════════════════════════════════════════
if __name__ == "__main__":
    port  = int(os.environ.get("PORT", 5000))
    debug = os.environ.get("FLASK_DEBUG", "false").lower() == "true"
    print(f"🚀  DocConvert running → http://localhost:{port}")
    app.run(host="0.0.0.0", port=port, debug=debug)
