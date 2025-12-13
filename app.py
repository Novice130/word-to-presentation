import io
import re
import os
import uuid
import shutil
import subprocess
import tempfile
from flask import Flask, request, render_template, send_file, jsonify, send_from_directory
from werkzeug.utils import secure_filename
from docx import Document
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
import PyPDF2

app = Flask(__name__)

# Pattern to detect question numbers like "1.", "1)", "Q1", "Q.1", "(1)", etc.
QUESTION_NUM_PATTERN = re.compile(r'^\s*(?:Q\.?\s*)?(\d{1,3})\s*[.):]')
# Pattern for option labels (A., a), A), etc.)
OPTION_LABEL_PATTERN = re.compile(r'^\s*([A-Da-d])\s*[.)]\s*')
# Inline options: e.g. "A) ... B) ... C) ... D) ..."
INLINE_OPTIONS_PATTERN = re.compile(r'([A-Da-d])\s*[.)]\s*', re.IGNORECASE)


def split_into_blocks(doc):
    """Split document paragraphs into question blocks, handling both blank-line and question-number delimiters."""
    paragraphs = [p.text.rstrip() for p in doc.paragraphs]
    return _split_lines_into_blocks(paragraphs)


def _split_lines_into_blocks(lines):
    """Given a list of text lines, split into question blocks."""
    blocks = []
    buf = []
    for line in lines:
        stripped = line.strip()
        if stripped == "":
            if buf:
                blocks.append("\n".join(buf).strip())
                buf = []
            continue
        # Check if this line starts a new question (has question number at start)
        if QUESTION_NUM_PATTERN.match(stripped):
            if buf:
                blocks.append("\n".join(buf).strip())
                buf = []
        buf.append(line)
    if buf:
        blocks.append("\n".join(buf).strip())
    return blocks


def split_text_blocks(text):
    """Split raw text (e.g. from PDF) into question blocks."""
    lines = text.splitlines()
    return _split_lines_into_blocks(lines)


def _parse_inline_options(text):
    """If text contains inline options like 'A) x B) y ...', extract them."""
    # Find all option labels
    matches = list(INLINE_OPTIONS_PATTERN.finditer(text))
    if len(matches) < 2:
        return None  # not enough labels
    options = []
    for i, m in enumerate(matches):
        label = m.group(1).upper()
        start = m.end()
        end = matches[i + 1].start() if i + 1 < len(matches) else len(text)
        content = text[start:end].strip().rstrip(',;')
        if content:
            options.append(f"{label}) {content}")
    return options if len(options) >= 2 else None


def classify_block(block):
    """Classify a block as MCQ, fill-in, or short answer."""
    lines = [l.rstrip() for l in block.splitlines() if l.strip()]
    if not lines:
        return {'type': 'short', 'question': ''}

    # Check for inline options in entire block text
    full_text = ' '.join(lines)
    inline_opts = _parse_inline_options(full_text)
    if inline_opts:
        # Extract question text before first option
        first_match = INLINE_OPTIONS_PATTERN.search(full_text)
        q_text = full_text[:first_match.start()].strip() if first_match else full_text
        return {'type': 'mcq', 'question': q_text, 'options': inline_opts}

    # Match options on separate lines like: A.  a)  a.)  A )  a. )
    option_pattern = re.compile(r'^\s*([A-Da-d])\s*(?:[.)])+\s*(.*)$')
    has_options = any(option_pattern.match(l) for l in lines)
    has_blank = any('_' in l for l in lines)

    if has_options:
        q_lines = []
        options = []
        for l in lines:
            m = option_pattern.match(l)
            if m:
                label = m.group(1).upper()
                content = m.group(2).strip()
                options.append(f"{label}) {content}")
            else:
                if not options:
                    q_lines.append(l.strip())
        question = ' '.join(q_lines).strip()
        return {'type': 'mcq', 'question': question or lines[0], 'options': options}
    if has_blank:
        return {'type': 'fill', 'question': ' '.join(lines)}
    return {'type': 'short', 'question': ' '.join(lines)}


def parse_docx(stream):
    doc = Document(stream)
    blocks = split_into_blocks(doc)
    title = None
    q_blocks = []
    if not blocks:
        return None, []
    # Heuristic: first block is title if short-ish (<=30 words)
    first_words = len(blocks[0].split())
    if first_words <= 30:
        title = blocks[0]
        remaining = blocks[1:]
    else:
        title = None
        remaining = blocks

    # Merge small following blocks that look like options into preceding question block
    merged = []
    opt_label_pattern = re.compile(r'^\s*[A-Za-z]\s*(?:[.\)])')
    i = 0
    while i < len(remaining):
        cur = remaining[i]
        j = i + 1
        # append subsequent blocks that start with option labels or are short option-like lines
        while j < len(remaining) and opt_label_pattern.search(remaining[j].splitlines()[0] if remaining[j].splitlines() else ''):
            cur = cur + '\n' + remaining[j]
            j += 1
        merged.append(cur)
        i = j
    q_blocks = merged

    questions = []
    for b in q_blocks:
        cls = classify_block(b)
        questions.append(cls)

    return title, questions


def parse_pdf(stream):
    reader = PyPDF2.PdfReader(stream)
    text = []
    for page in reader.pages:
        try:
            text.append(page.extract_text() or '')
        except Exception:
            text.append('')
    full = '\n\n'.join(text)
    blocks = split_text_blocks(full)
    title = None
    q_blocks = blocks
    if blocks:
        first_words = len(blocks[0].split())
        if first_words <= 30:
            title = blocks[0]
            q_blocks = blocks[1:]

    # Merge option-like following pieces into same question block (same logic as docx)
    opt_label_pattern = re.compile(r'^\s*[A-Za-z]\s*(?:[.\)])')
    merged = []
    i = 0
    while i < len(q_blocks):
        cur = q_blocks[i]
        j = i + 1
        while j < len(q_blocks) and opt_label_pattern.search(q_blocks[j].splitlines()[0] if q_blocks[j].splitlines() else ''):
            cur = cur + '\n' + q_blocks[j]
            j += 1
        merged.append(cur)
        i = j

    questions = [classify_block(b) for b in merged]
    return title, questions


def find_soffice():
    # Try to find LibreOffice soffice executable
    candidates = [
        shutil.which('soffice'),
        shutil.which('soffice.exe'),
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    for c in candidates:
        if c and os.path.exists(c):
            return c
    return None


def convert_doc_to_docx(input_path):
    soffice = find_soffice()
    if not soffice:
        raise RuntimeError('LibreOffice soffice not found. Install LibreOffice or add soffice to PATH')
    outdir = os.path.dirname(input_path)
    # run soffice headless to convert
    cmd = [soffice, '--headless', '--convert-to', 'docx', '--outdir', outdir, input_path]
    proc = subprocess.run(cmd, capture_output=True, text=True)
    if proc.returncode != 0:
        raise RuntimeError(f"soffice conversion failed: {proc.stderr}")
    base = os.path.splitext(os.path.basename(input_path))[0]
    converted = os.path.join(outdir, base + '.docx')
    if not os.path.exists(converted):
        raise RuntimeError('Converted file not found')
    return converted


def save_upload_temp(file_storage, suffix=''):
    fd, path = tempfile.mkstemp(suffix=suffix)
    os.close(fd)
    file_storage.save(path)
    return path


def apply_font_to_paragraph(p, text, font_size_pt, font_family, spacing_mult, is_question=False):
    """Apply font consistently by clearing paragraph and adding a fresh run with explicit font settings."""
    # Clear existing content
    p.clear()
    # Add a run with explicit font settings
    run = p.add_run()
    run.text = text
    # Set font properties directly on the run (most reliable method)
    run.font.size = Pt(font_size_pt)
    run.font.name = font_family
    run.font.color.rgb = RGBColor(0, 0, 0)
    run.font.bold = False
    run.font.italic = False
    # Also set on paragraph level as fallback
    p.font.size = Pt(font_size_pt)
    p.font.name = font_family
    p.font.color.rgb = RGBColor(0, 0, 0)
    p.font.bold = False
    p.font.italic = False
    # Spacing
    if is_question:
        p.space_after = Pt(int(8 * spacing_mult))
        p.space_before = Pt(int(4 * spacing_mult))
    else:
        p.space_before = Pt(int(4 * spacing_mult))
        p.space_after = Pt(int(4 * spacing_mult))


def verify_and_fix_pptx(prs, font_family, question_font_pt, option_font_pt, answer_font_pt):
    """
    Scan all slides and fix any font inconsistencies.
    Ensures all text uses the selected font and size.
    """
    for slide_idx, slide in enumerate(prs.slides):
        for shape in slide.shapes:
            if not hasattr(shape, "text_frame"):
                continue
            for paragraph in shape.text_frame.paragraphs:
                for run in paragraph.runs:
                    # Determine which font size this run should have
                    text_lower = run.text.lower()
                    
                    # Detect what type of content this is
                    if any(x in text_lower for x in ['answer:', 'answer ', 'answer_']):
                        target_size = Pt(answer_font_pt)
                    elif any(x in text_lower for x in ['a)', 'b)', 'c)', 'd)', 'a.', 'b.', 'c.', 'd.']):
                        target_size = Pt(option_font_pt)
                    else:
                        target_size = Pt(question_font_pt)
                    
                    # Force consistent font properties
                    if run.font.size != target_size:
                        run.font.size = target_size
                    if run.font.name != font_family:
                        run.font.name = font_family
                    if run.font.color.rgb != RGBColor(0, 0, 0):
                        run.font.color.rgb = RGBColor(0, 0, 0)
                    if run.font.bold:
                        run.font.bold = False
                    if run.font.italic:
                        run.font.italic = False


def create_pptx(title, questions, font_family='Calibri', font_size=36, line_spacing=1.25):
    prs = Presentation()
    blank_layout = prs.slide_layouts[6]
    
    # Convert parameters - USE CONSISTENT SIZES ACROSS ALL SLIDES
    base_font_size = int(font_size)
    spacing_mult = float(line_spacing)
    
    # Fixed font sizes based on user selection (consistent across all slides)
    question_font_pt = base_font_size
    option_font_pt = max(16, int(base_font_size * 0.72))
    answer_font_pt = max(18, int(base_font_size * 0.6))
    
    # Title slide
    if title:
        slide = prs.slides.add_slide(blank_layout)
        left = top = Inches(1)
        width = prs.slide_width - Inches(2)
        height = prs.slide_height - Inches(2)
        tx = slide.shapes.add_textbox(left, top, width, height)
        tf = tx.text_frame
        p = tf.paragraphs[0]
        # Use add_run for guaranteed font application
        p.clear()
        run = p.add_run()
        run.text = "\n\n" + title + "\n\n"
        run.font.size = Pt(min(40, base_font_size + 4))
        run.font.name = font_family
        run.font.color.rgb = RGBColor(0, 0, 0)
        run.font.bold = False
        run.font.italic = False
        p.alignment = PP_ALIGN.CENTER

    # Layout params
    # base margins
    left = Inches(0.6)
    right = Inches(0.6)
    top_margin = Inches(0.4)
    # user requested small pixel offsets: 20px right, 80px down (moved further down)
    px_to_in = 1.0 / 96.0
    extra_right = Inches(20 * px_to_in)
    extra_down = Inches(80 * px_to_in)  # increased from 30 to 80
    bottom_margin = Inches(0.6)
    usable_width_in = (prs.slide_width - left - right) / Inches(1)
    usable_height_in = (prs.slide_height - top_margin - bottom_margin) / Inches(1)

    def estimate_height_inches(text, font_pt, width_in, avg_chars_per_inch=8, line_mult=1.2):
        if not text: 
            return 0.0
        chars = len(text)
        # average characters per inch heuristic — lower value -> more conservative wrapping
        chars_per_line = max(20, int(width_in * avg_chars_per_inch))
        lines = (chars + chars_per_line - 1) // chars_per_line
        height_in = lines * (font_pt * line_mult) / 72.0
        return height_in

    def split_text_to_fit(text, font_pt, width_in, max_height_in):
        # naive split by characters using estimate function — returns list of chunks that fit
        if not text:
            return []
        words = text.split()
        chunks = []
        cur = []
        for w in words:
            cur.append(w)
            h = estimate_height_inches(' '.join(cur), font_pt, width_in)
            if h > max_height_in:
                # pop last word and finalize chunk
                cur.pop()
                if cur:
                    chunks.append(' '.join(cur))
                cur = [w]
        if cur:
            chunks.append(' '.join(cur))
        return chunks

    # Question slides - use CONSISTENT font sizes
    for q in questions:
        slide = prs.slides.add_slide(blank_layout)

        q_text = q.get('question', '')
        opts = q.get('options', []) if q.get('type') == 'mcq' else []

        # detect and remove any explicit answer line(s) present in the question text
        existing_answer = None
        if q_text:
            q_lines = [ln for ln in q_text.splitlines() if ln.strip()]
            tail_lines = []
            while q_lines and (re.search(r'_{3,}', q_lines[-1]) or re.match(r'^\s*Answer[:\s]', q_lines[-1], re.I)):
                tail_lines.insert(0, q_lines.pop())
            if tail_lines:
                existing_answer = '\n'.join(tail_lines).strip()
            q_text = ' '.join(q_lines).strip()

        # apply pixel offsets
        place_left = left + extra_right
        place_top = top_margin + extra_down

        # Calculate if content fits, if not split across slides
        combined = q_text
        if q['type'] == 'mcq' and opts:
            combined = combined + '\n' + '\n'.join(opts)
        elif q['type'] in ('fill', 'short'):
            combined = combined + '\n' + (existing_answer or 'Answer:')

        est_h = estimate_height_inches(combined, question_font_pt, usable_width_in)
        
        # If content fits in one slide, render it; otherwise split
        if est_h <= usable_height_in:
            # place everything in one textbox with reduced font
            question_height = Inches(max(0.6, est_h))
            txq = slide.shapes.add_textbox(place_left, place_top, prs.slide_width - left - right - extra_right, question_height)
            tfq = txq.text_frame
            # ensure wrapping and small internal margins so text wraps inside box
            try:
                tfq.word_wrap = True
            except Exception:
                pass
            try:
                tfq.margin_left = Pt(6)
                tfq.margin_right = Pt(6)
                tfq.margin_top = Pt(6)
                tfq.margin_bottom = Pt(6)
            except Exception:
                pass
            tfq.clear()
            # set question paragraph with CONSISTENT font using add_run
            p_q = tfq.paragraphs[0]
            p_q.clear()
            run_q = p_q.add_run()
            run_q.text = q_text
            run_q.font.size = Pt(question_font_pt)
            run_q.font.name = font_family
            run_q.font.color.rgb = RGBColor(0, 0, 0)
            run_q.font.bold = False
            run_q.font.italic = False
            p_q.space_after = Pt(int(8 * spacing_mult))
            p_q.space_before = Pt(int(4 * spacing_mult))
            # append options or answer lines
            if q['type'] == 'mcq' and opts:
                for opt in opts:
                    p = tfq.add_paragraph()
                    run = p.add_run()
                    run.text = opt
                    run.font.size = Pt(option_font_pt)
                    run.font.name = font_family
                    run.font.color.rgb = RGBColor(0, 0, 0)
                    run.font.bold = False
                    run.font.italic = False
                    p.level = 0
                    p.space_before = Pt(int(4 * spacing_mult))
                    p.space_after = Pt(int(4 * spacing_mult))
            elif q['type'] == 'fill':
                p = tfq.add_paragraph()
                run = p.add_run()
                run.text = existing_answer if existing_answer else 'Answer: __________________________'
                run.font.size = Pt(answer_font_pt)
                run.font.name = font_family
                run.font.color.rgb = RGBColor(0, 0, 0)
                run.font.bold = False
                run.font.italic = False
            else:
                p = tfq.add_paragraph()
                run = p.add_run()
                run.text = existing_answer if existing_answer else 'Answer:'
                run.font.size = Pt(answer_font_pt)
                run.font.name = font_family
                run.font.color.rgb = RGBColor(0, 0, 0)
                run.font.bold = False
                run.font.italic = False
        else:
            # Content too long - split into chunks across multiple slides
            q_chunks = split_text_to_fit(q_text, question_font_pt, usable_width_in, usable_height_in)
            if not q_chunks:
                q_chunks = ['']

            for ci, chunk in enumerate(q_chunks):
                if ci > 0:
                    slide = prs.slides.add_slide(blank_layout)
                chunk_h_in = estimate_height_inches(chunk, question_font_pt, usable_width_in)
                question_height = Inches(max(0.6, chunk_h_in))
                txq = slide.shapes.add_textbox(place_left, place_top, prs.slide_width - left - right - extra_right, question_height)
                tfq = txq.text_frame
                # ensure wrapping and small internal margins so text wraps inside box
                try:
                    tfq.word_wrap = True
                except Exception:
                    pass
                try:
                    tfq.margin_left = Pt(6)
                    tfq.margin_right = Pt(6)
                    tfq.margin_top = Pt(6)
                    tfq.margin_bottom = Pt(6)
                except Exception:
                    pass
                tfq.clear()
                p_q = tfq.paragraphs[0]
                p_q.clear()
                run_q = p_q.add_run()
                run_q.text = chunk
                run_q.font.size = Pt(question_font_pt)
                run_q.font.name = font_family
                run_q.font.color.rgb = RGBColor(0, 0, 0)
                run_q.font.bold = False
                run_q.font.italic = False
                p_q.space_after = Pt(int(8 * spacing_mult))
                p_q.space_before = Pt(int(4 * spacing_mult))

                if ci == len(q_chunks) - 1:
                    if q['type'] == 'mcq' and opts:
                        for opt in opts:
                            p = tfq.add_paragraph()
                            run = p.add_run()
                            run.text = opt
                            run.font.size = Pt(option_font_pt)
                            run.font.name = font_family
                            run.font.color.rgb = RGBColor(0, 0, 0)
                            run.font.bold = False
                            run.font.italic = False
                            p.level = 0
                            p.space_before = Pt(int(4 * spacing_mult))
                            p.space_after = Pt(int(4 * spacing_mult))
                    elif q['type'] == 'fill':
                        p = tfq.add_paragraph()
                        run = p.add_run()
                        run.text = existing_answer if existing_answer else 'Answer: __________________________'
                        run.font.size = Pt(answer_font_pt)
                        run.font.name = font_family
                        run.font.color.rgb = RGBColor(0, 0, 0)
                        run.font.bold = False
                        run.font.italic = False
                    else:
                        p = tfq.add_paragraph()
                        run = p.add_run()
                        run.text = existing_answer if existing_answer else 'Answer:'
                        run.font.size = Pt(answer_font_pt)
                        run.font.name = font_family
                        run.font.color.rgb = RGBColor(0, 0, 0)
                        run.font.bold = False
                        run.font.italic = False

    # VERIFICATION STEP: Scan all slides and fix any font inconsistencies
    verify_and_fix_pptx(prs, font_family, question_font_pt, option_font_pt, answer_font_pt)
    
    bio = io.BytesIO()
    prs.save(bio)
    bio.seek(0)
    return bio


@app.route('/', methods=['GET'])
def index():
    return render_template('index.html')


@app.route('/convert', methods=['POST'])
def convert():
    f = request.files.get('file')
    if not f:
        return 'No file uploaded', 400
    filename = f.filename or ''
    lower = filename.lower()
    temp_paths = []
    try:
        if lower.endswith('.pdf') or f.mimetype == 'application/pdf':
            title, questions = parse_pdf(f.stream)
        elif lower.endswith('.doc') or f.mimetype in ('application/msword', 'application/vnd.ms-word'):
            # save, convert, then parse
            path = save_upload_temp(f, suffix='.doc')
            temp_paths.append(path)
            try:
                converted = convert_doc_to_docx(path)
            except Exception as e:
                return f'Error converting .doc: {e}', 500
            with open(converted, 'rb') as convf:
                title, questions = parse_docx(convf)
        else:
            # treat as docx
            title, questions = parse_docx(f)
    finally:
        for p in temp_paths:
            try:
                os.remove(p)
            except Exception:
                pass
    
    # Parse form parameters with proper type conversion
    font_family = request.form.get('fontFamily', 'Calibri')
    try:
        font_size = int(request.form.get('fontSize', '36'))
    except (ValueError, TypeError):
        font_size = 36
    try:
        line_spacing = float(request.form.get('lineSpacing', '1.25'))
    except (ValueError, TypeError):
        line_spacing = 1.25
    
    pptx_io = create_pptx(
        title, 
        questions,
        font_family=font_family,
        font_size=font_size,
        line_spacing=line_spacing
    )
    # Use uploaded file's base name for download (sanitized), preserve .pptx
    base = os.path.splitext(filename)[0] if filename else ''
    safe_base = secure_filename(base) or 'converted'
    download_name = safe_base + '.pptx'
    return send_file(pptx_io, as_attachment=True, download_name=download_name, mimetype='application/vnd.openxmlformats-officedocument.presentationml.presentation')


@app.route('/uploads/<path:filename>')
def uploaded_file(filename):
    uploads_dir = os.path.join(os.path.dirname(__file__), 'uploads')
    return send_from_directory(uploads_dir, filename)


@app.route('/preview', methods=['POST'])
def preview():
    f = request.files.get('file')
    if not f:
        return jsonify({'error': 'no file'}), 400
    filename = secure_filename(f.filename or str(uuid.uuid4()))
    lower = filename.lower()
    uploads_dir = os.path.join(os.path.dirname(__file__), 'uploads')
    os.makedirs(uploads_dir, exist_ok=True)
    # Support .doc by converting to .docx first
    if lower.endswith('.pdf') or f.mimetype == 'application/pdf':
        save_name = f"{uuid.uuid4().hex}_{filename}"
        path = os.path.join(uploads_dir, save_name)
        f.save(path)
        return jsonify({'type': 'pdf', 'url': f'/uploads/{save_name}'}), 200
    elif lower.endswith('.doc') or f.mimetype in ('application/msword', 'application/vnd.ms-word'):
        # save and convert
        try:
            tmp = save_upload_temp(f, suffix='.doc')
            converted = convert_doc_to_docx(tmp)
            with open(converted, 'rb') as convf:
                title, questions = parse_docx(convf)
        except Exception as e:
            return jsonify({'error': 'could not convert .doc', 'msg': str(e)}), 400
        finally:
            try:
                os.remove(tmp)
            except Exception:
                pass

        snippet = ''
        if title:
            snippet += title + '\n\n'
        for q in questions[:5]:
            snippet += q.get('question', '')[:800] + '\n\n'
        return jsonify({'type': 'docx', 'text': snippet}), 200
    else:
        # try docx
        try:
            title, questions = parse_docx(f)
            snippet = ''
            if title:
                snippet += title + '\n\n'
            # include first few questions as preview
            for q in questions[:5]:
                snippet += q.get('question','')[:800] + '\n\n'
            return jsonify({'type': 'docx', 'text': snippet}), 200
        except Exception as e:
            return jsonify({'error': 'could not parse file', 'msg': str(e)}), 400


if __name__ == '__main__':
    app.run(debug=True)
