import os
import uuid
import threading
from flask import Flask, request, render_template_string, send_file, jsonify
from werkzeug.utils import secure_filename
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from fpdf import FPDF
import arabic_reshaper
from bidi.algorithm import get_display

# ==========================================
# 1. App Configuration
# ==========================================
app = Flask(__name__)

app.config['MAX_CONTENT_LENGTH'] = 200 * 1024 * 1024   # 200 MB
app.config['UPLOAD_FOLDER'] = os.path.join(os.path.dirname(__file__), 'uploads')
app.config['OUTPUT_FOLDER'] = os.path.join(os.path.dirname(__file__), 'outputs')
FONTS_DIR = os.path.join(os.path.dirname(__file__), 'fonts')

os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['OUTPUT_FOLDER'], exist_ok=True)

ALLOWED_EXTENSIONS = {'wav', 'mp3', 'm4a', 'ogg', 'flac', 'mp4', 'webm'}

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

# ==========================================
# 2. Lazy Whisper Model Loading
# ==========================================
_model = None
_model_lock = threading.Lock()
_model_loading = False
_model_ready = False

def get_model():
    global _model, _model_loading, _model_ready
    with _model_lock:
        if _model is None:
            import whisper
            # 'large-v3' for best Arabic/Darija accuracy
            # Using 'base' here for fast loading; change to 'large-v3' for production
            _model = whisper.load_model("base")
            _model_ready = True
        return _model

# Pre-load model in background thread
def preload_model():
    global _model_loading, _model_ready
    _model_loading = True
    try:
        get_model()
    except Exception as e:
        print(f"[WARNING] Could not preload model: {e}")
    _model_loading = False

threading.Thread(target=preload_model, daemon=True).start()

# ==========================================
# 3. RTL Arabic Text Helper
# ==========================================
def prepare_arabic_text(text):
    """Reshape and reorder Arabic text for correct PDF rendering."""
    try:
        reshaped = arabic_reshaper.reshape(text)
        return get_display(reshaped)
    except Exception:
        return text

def is_arabic(text):
    """Detect if text contains Arabic characters."""
    return any('\u0600' <= c <= '\u06FF' for c in text)

# ==========================================
# 4. Document Generation
# ==========================================
def generate_word(text, filename, detected_lang=None):
    """Generate a professional Word document with RTL support for Arabic."""
    doc = Document()

    # Page margins
    for section in doc.sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1.2)
        section.right_margin = Inches(1.2)

    # Title
    title = doc.add_heading('', level=0)
    title_run = title.add_run('📝 نتيجة التفريغ الصوتي')
    title_run.font.size = Pt(18)
    title_run.font.color.rgb = RGBColor(0x1a, 0x56, 0xdb)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Metadata line
    lang_labels = {'ar': 'العربية / الدارجة', 'fr': 'Français', 'en': 'English', 'auto': 'تلقائي'}
    lang_display = lang_labels.get(detected_lang, detected_lang or 'غير محدد')
    meta = doc.add_paragraph()
    meta_run = meta.add_run(f'اللغة المكتشفة: {lang_display}')
    meta_run.font.size = Pt(10)
    meta_run.font.color.rgb = RGBColor(0x6b, 0x72, 0x80)
    meta.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph()  # spacer

    # Divider
    div = doc.add_paragraph('─' * 60)
    div.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph()

    # Main transcription text
    para = doc.add_paragraph()
    run = para.add_run(text)
    run.font.size = Pt(13)

    # RTL direction for Arabic text
    if is_arabic(text) or detected_lang == 'ar':
        para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        # Set RTL paragraph formatting via XML
        from docx.oxml.ns import qn
        from docx.oxml import OxmlElement
        pPr = para._p.get_or_add_pPr()
        bidi = OxmlElement('w:bidi')
        pPr.append(bidi)
    else:
        para.alignment = WD_ALIGN_PARAGRAPH.LEFT

    filepath = os.path.join(app.config['OUTPUT_FOLDER'], f"{filename}.docx")
    doc.save(filepath)
    return filepath


class ArabicPDF(FPDF):
    """FPDF subclass with Arabic font support."""

    def __init__(self):
        super().__init__()
        self.amiri_font_path = os.path.join(FONTS_DIR, 'Amiri-Regular.ttf')
        self.amiri_bold_path = os.path.join(FONTS_DIR, 'Amiri-Bold.ttf')
        has_amiri = os.path.exists(self.amiri_font_path)
        if has_amiri:
            self.add_font('Amiri', '', self.amiri_font_path)
            self.add_font('Amiri', 'B', self.amiri_bold_path)
        self.has_amiri = has_amiri

    def header(self):
        if self.has_amiri:
            self.set_font('Amiri', 'B', 14)
        else:
            self.set_font('Helvetica', 'B', 14)
        self.set_text_color(26, 86, 219)
        title = prepare_arabic_text('تفريغ صوتي - Audio Transcription')
        self.cell(0, 12, title, align='C', new_x='LMARGIN', new_y='NEXT')
        self.set_draw_color(26, 86, 219)
        self.set_line_width(0.5)
        self.line(10, self.get_y(), 200, self.get_y())
        self.ln(4)

    def footer(self):
        self.set_y(-15)
        self.set_font('Helvetica', 'I', 8)
        self.set_text_color(150, 150, 150)
        self.cell(0, 10, f'Page {self.page_no()}', align='C')


def generate_pdf(text, filename, detected_lang=None):
    """Generate a PDF with proper Arabic RTL support."""
    pdf = ArabicPDF()
    pdf.set_auto_page_break(auto=True, margin=20)
    pdf.add_page()
    pdf.set_margins(15, 20, 15)

    # Language metadata
    lang_labels = {'ar': 'العربية / الدارجة', 'fr': 'Français', 'en': 'English'}
    lang_display = lang_labels.get(detected_lang, detected_lang or '')
    if lang_display:
        if pdf.has_amiri:
            pdf.set_font('Amiri', '', 10)
        else:
            pdf.set_font('Helvetica', '', 10)
        pdf.set_text_color(107, 114, 128)
        meta = prepare_arabic_text(f'اللغة: {lang_display}')
        pdf.cell(0, 8, meta, align='C', new_x='LMARGIN', new_y='NEXT')
        pdf.ln(3)

    # Main text
    use_arabic = is_arabic(text) or detected_lang == 'ar'

    if use_arabic and pdf.has_amiri:
        pdf.set_font('Amiri', '', 14)
    elif pdf.has_amiri:
        pdf.set_font('Amiri', '', 12)
    else:
        pdf.set_font('Helvetica', '', 11)

    pdf.set_text_color(30, 30, 30)

    # Split text into paragraphs and render each
    paragraphs = text.split('\n')
    for para in paragraphs:
        if not para.strip():
            pdf.ln(4)
            continue

        if use_arabic:
            display_text = prepare_arabic_text(para.strip())
            align = 'R'
        else:
            display_text = para.strip()
            align = 'L'

        # multi_cell for word-wrap
        pdf.multi_cell(0, 8, display_text, align=align,
                        new_x='LMARGIN', new_y='NEXT')
        pdf.ln(2)

    filepath = os.path.join(app.config['OUTPUT_FOLDER'], f"{filename}.pdf")
    pdf.output(filepath)
    return filepath


# ==========================================
# 5. Frontend HTML Template
# ==========================================
HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>محول الصوت إلى نص</title>
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link href="https://fonts.googleapis.com/css2?family=Cairo:wght@300;400;600;700;800&family=Tajawal:wght@300;400;500;700&display=swap" rel="stylesheet">
    <style>
        :root {
            --primary: #1a56db;
            --primary-dark: #1e3a8a;
            --primary-light: #dbeafe;
            --accent: #06b6d4;
            --accent2: #8b5cf6;
            --success: #10b981;
            --warning: #f59e0b;
            --error: #ef4444;
            --bg: #f0f4ff;
            --surface: #ffffff;
            --surface2: #f8faff;
            --border: #e2e8f0;
            --text: #1e293b;
            --text-muted: #64748b;
            --shadow: 0 4px 24px rgba(26,86,219,0.10);
            --shadow-lg: 0 16px 48px rgba(26,86,219,0.15);
            --radius: 16px;
        }

        * { box-sizing: border-box; margin: 0; padding: 0; }

        body {
            font-family: 'Cairo', 'Tajawal', sans-serif;
            background: var(--bg);
            min-height: 100vh;
            display: flex;
            flex-direction: column;
            align-items: center;
            justify-content: center;
            padding: 20px;
            background-image:
                radial-gradient(ellipse at 20% 20%, rgba(26,86,219,0.08) 0%, transparent 50%),
                radial-gradient(ellipse at 80% 80%, rgba(6,182,212,0.08) 0%, transparent 50%);
        }

        .page-wrapper {
            width: 100%;
            max-width: 560px;
        }

        /* Header */
        .brand {
            text-align: center;
            margin-bottom: 28px;
        }
        .brand-icon {
            width: 72px;
            height: 72px;
            background: linear-gradient(135deg, var(--primary), var(--accent));
            border-radius: 20px;
            display: inline-flex;
            align-items: center;
            justify-content: center;
            font-size: 32px;
            margin-bottom: 12px;
            box-shadow: 0 8px 24px rgba(26,86,219,0.25);
        }
        .brand h1 {
            font-size: 26px;
            font-weight: 800;
            color: var(--text);
            line-height: 1.2;
        }
        .brand p {
            font-size: 14px;
            color: var(--text-muted);
            margin-top: 6px;
        }

        /* Language badges */
        .lang-badges {
            display: flex;
            justify-content: center;
            gap: 8px;
            flex-wrap: wrap;
            margin-top: 10px;
        }
        .badge {
            padding: 3px 12px;
            border-radius: 20px;
            font-size: 12px;
            font-weight: 600;
            background: var(--primary-light);
            color: var(--primary);
        }
        .badge.accent { background: rgba(6,182,212,0.1); color: var(--accent); }
        .badge.purple { background: rgba(139,92,246,0.1); color: var(--accent2); }
        .badge.green { background: rgba(16,185,129,0.1); color: var(--success); }

        /* Card */
        .card {
            background: var(--surface);
            border-radius: var(--radius);
            padding: 36px 32px;
            box-shadow: var(--shadow-lg);
            border: 1px solid rgba(26,86,219,0.06);
        }

        /* Form elements */
        .form-group {
            margin-bottom: 22px;
        }
        label {
            display: block;
            font-size: 14px;
            font-weight: 700;
            color: var(--text);
            margin-bottom: 8px;
        }
        label span.required {
            color: var(--error);
            margin-right: 2px;
        }

        /* File upload zone */
        .upload-zone {
            position: relative;
            border: 2px dashed var(--border);
            border-radius: 12px;
            padding: 28px 20px;
            text-align: center;
            background: var(--surface2);
            cursor: pointer;
            transition: all 0.2s;
        }
        .upload-zone:hover, .upload-zone.dragover {
            border-color: var(--primary);
            background: var(--primary-light);
        }
        .upload-zone input[type="file"] {
            position: absolute;
            inset: 0;
            opacity: 0;
            cursor: pointer;
            width: 100%;
            height: 100%;
        }
        .upload-icon { font-size: 36px; margin-bottom: 8px; }
        .upload-zone .upload-text {
            font-size: 14px;
            font-weight: 600;
            color: var(--primary);
        }
        .upload-zone .upload-hint {
            font-size: 12px;
            color: var(--text-muted);
            margin-top: 4px;
        }
        .file-name-display {
            margin-top: 10px;
            font-size: 13px;
            color: var(--success);
            font-weight: 600;
            display: none;
        }

        /* Select */
        .select-wrapper {
            position: relative;
        }
        .select-wrapper::after {
            content: '▾';
            position: absolute;
            left: 14px;
            top: 50%;
            transform: translateY(-50%);
            color: var(--text-muted);
            pointer-events: none;
            font-size: 14px;
        }
        select {
            width: 100%;
            padding: 12px 16px 12px 36px;
            border: 2px solid var(--border);
            border-radius: 10px;
            font-size: 14px;
            font-family: 'Cairo', sans-serif;
            font-weight: 600;
            color: var(--text);
            background: var(--surface);
            appearance: none;
            -webkit-appearance: none;
            cursor: pointer;
            transition: border-color 0.2s;
        }
        select:focus {
            outline: none;
            border-color: var(--primary);
            box-shadow: 0 0 0 3px rgba(26,86,219,0.1);
        }

        /* Format toggle */
        .format-toggle {
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 10px;
        }
        .format-option {
            position: relative;
        }
        .format-option input[type="radio"] {
            position: absolute;
            opacity: 0;
            width: 0;
        }
        .format-option label {
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 8px;
            padding: 12px;
            border: 2px solid var(--border);
            border-radius: 10px;
            cursor: pointer;
            transition: all 0.2s;
            font-size: 13px;
            font-weight: 600;
            background: var(--surface);
        }
        .format-option label:hover {
            border-color: var(--primary);
            background: var(--primary-light);
        }
        .format-option input[type="radio"]:checked + label {
            border-color: var(--primary);
            background: var(--primary-light);
            color: var(--primary);
        }
        .format-icon { font-size: 20px; }

        /* Submit button */
        .btn-submit {
            width: 100%;
            padding: 15px;
            background: linear-gradient(135deg, var(--primary), var(--primary-dark));
            color: white;
            border: none;
            border-radius: 12px;
            font-size: 16px;
            font-weight: 800;
            font-family: 'Cairo', sans-serif;
            cursor: pointer;
            transition: all 0.3s;
            box-shadow: 0 4px 16px rgba(26,86,219,0.3);
            margin-top: 8px;
        }
        .btn-submit:hover:not(:disabled) {
            transform: translateY(-2px);
            box-shadow: 0 8px 24px rgba(26,86,219,0.4);
        }
        .btn-submit:active { transform: translateY(0); }
        .btn-submit:disabled {
            opacity: 0.6;
            cursor: not-allowed;
            transform: none;
        }

        /* Progress / Loader */
        .progress-area {
            display: none;
            margin-top: 20px;
            background: var(--surface2);
            border-radius: 12px;
            padding: 20px;
            border: 1px solid var(--border);
            text-align: center;
        }
        .progress-area.active { display: block; }
        .spinner {
            width: 44px;
            height: 44px;
            border: 4px solid var(--primary-light);
            border-top-color: var(--primary);
            border-radius: 50%;
            animation: spin 0.9s linear infinite;
            margin: 0 auto 12px;
        }
        @keyframes spin { to { transform: rotate(360deg); } }
        .progress-steps {
            display: flex;
            flex-direction: column;
            gap: 6px;
            text-align: right;
            margin-top: 12px;
        }
        .progress-step {
            font-size: 13px;
            color: var(--text-muted);
            display: flex;
            align-items: center;
            gap: 8px;
        }
        .progress-step.active { color: var(--primary); font-weight: 600; }
        .progress-step.done { color: var(--success); }
        .step-icon { font-size: 16px; min-width: 20px; }
        .progress-bar-wrap {
            height: 6px;
            background: var(--border);
            border-radius: 999px;
            overflow: hidden;
            margin: 12px 0;
        }
        .progress-bar {
            height: 100%;
            background: linear-gradient(90deg, var(--primary), var(--accent));
            border-radius: 999px;
            width: 0%;
            transition: width 0.5s ease;
        }
        .progress-label {
            font-size: 13px;
            font-weight: 700;
            color: var(--primary);
        }

        /* Error */
        .error-box {
            background: #fef2f2;
            border: 1px solid #fecaca;
            border-radius: 10px;
            padding: 14px 16px;
            color: #b91c1c;
            font-size: 13px;
            font-weight: 600;
            margin-top: 16px;
            display: flex;
            align-items: flex-start;
            gap: 8px;
        }

        /* Info cards */
        .info-row {
            display: grid;
            grid-template-columns: 1fr 1fr 1fr;
            gap: 10px;
            margin-top: 20px;
        }
        .info-card {
            background: var(--surface2);
            border: 1px solid var(--border);
            border-radius: 10px;
            padding: 12px;
            text-align: center;
        }
        .info-card .info-icon { font-size: 20px; margin-bottom: 4px; }
        .info-card .info-value { font-size: 13px; font-weight: 700; color: var(--text); }
        .info-card .info-label { font-size: 11px; color: var(--text-muted); margin-top: 2px; }

        /* Footer */
        .footer {
            text-align: center;
            margin-top: 20px;
            font-size: 12px;
            color: var(--text-muted);
        }
        .footer a { color: var(--primary); text-decoration: none; }

        /* Responsive */
        @media (max-width: 480px) {
            .card { padding: 24px 18px; }
            .brand h1 { font-size: 22px; }
            .info-row { grid-template-columns: 1fr 1fr; }
        }

        /* Animations */
        .card { animation: fadeUp 0.4s ease both; }
        @keyframes fadeUp {
            from { opacity: 0; transform: translateY(20px); }
            to   { opacity: 1; transform: translateY(0); }
        }
    </style>
</head>
<body>
    <div class="page-wrapper">
        <!-- Brand -->
        <div class="brand">
            <div class="brand-icon">🎙️</div>
            <h1>محول الصوت إلى نص</h1>
            <p>تفريغ احترافي للمقاطع الصوتية بالذكاء الاصطناعي</p>
            <div class="lang-badges">
                <span class="badge">🇲🇦 دارجة مغربية</span>
                <span class="badge accent">🌍 عربية فصحى</span>
                <span class="badge purple">🇫🇷 Français</span>
                <span class="badge green">🇺🇸 English</span>
            </div>
        </div>

        <!-- Main Card -->
        <div class="card">
            <form id="uploadForm" action="/" method="POST" enctype="multipart/form-data">

                <!-- File Upload -->
                <div class="form-group">
                    <label>الملف الصوتي <span class="required">*</span></label>
                    <div class="upload-zone" id="dropZone">
                        <input type="file" name="file" id="fileInput"
                               accept=".wav,.mp3,.m4a,.ogg,.flac,.mp4,.webm" required>
                        <div class="upload-icon">📁</div>
                        <div class="upload-text">اسحب الملف هنا أو انقر للاختيار</div>
                        <div class="upload-hint">MP3 · WAV · M4A · FLAC · OGG — حد أقصى 200 ميغابايت</div>
                        <div class="file-name-display" id="fileNameDisplay">✅ <span id="fileNameText"></span></div>
                    </div>
                </div>

                <!-- Language -->
                <div class="form-group">
                    <label>لغة التسجيل</label>
                    <div class="select-wrapper">
                        <select name="language" id="languageSelect">
                            <option value="auto">🔍 كشف تلقائي (Auto-Detect)</option>
                            <option value="ar">🌍 عربية / دارجة مغربية</option>
                            <option value="fr">🇫🇷 Français</option>
                            <option value="en">🇺🇸 English</option>
                        </select>
                    </div>
                </div>

                <!-- Output Format -->
                <div class="form-group">
                    <label>صيغة الملف المُخرج</label>
                    <div class="format-toggle">
                        <div class="format-option">
                            <input type="radio" name="format" id="fmt_docx" value="docx" checked>
                            <label for="fmt_docx">
                                <span class="format-icon">📄</span>
                                Word (.docx)
                            </label>
                        </div>
                        <div class="format-option">
                            <input type="radio" name="format" id="fmt_pdf" value="pdf">
                            <label for="fmt_pdf">
                                <span class="format-icon">📑</span>
                                PDF (.pdf)
                            </label>
                        </div>
                    </div>
                </div>

                <!-- Submit -->
                <button type="submit" class="btn-submit" id="submitBtn">
                    ⚡ بدء التحويل
                </button>
            </form>

            <!-- Progress Area -->
            <div class="progress-area" id="progressArea">
                <div class="spinner"></div>
                <div class="progress-label" id="progressLabel">جارٍ المعالجة...</div>
                <div class="progress-bar-wrap">
                    <div class="progress-bar" id="progressBar"></div>
                </div>
                <div class="progress-steps">
                    <div class="progress-step" id="step1">
                        <span class="step-icon">⏳</span>
                        <span>رفع الملف الصوتي</span>
                    </div>
                    <div class="progress-step" id="step2">
                        <span class="step-icon">⏳</span>
                        <span>تحليل الصوت بالذكاء الاصطناعي</span>
                    </div>
                    <div class="progress-step" id="step3">
                        <span class="step-icon">⏳</span>
                        <span>إنشاء الوثيقة</span>
                    </div>
                    <div class="progress-step" id="step4">
                        <span class="step-icon">⏳</span>
                        <span>تجهيز التنزيل</span>
                    </div>
                </div>
            </div>

            <!-- Error -->
            {% if error %}
            <div class="error-box">
                <span>⚠️</span>
                <span>{{ error }}</span>
            </div>
            {% endif %}

            <!-- Info row -->
            <div class="info-row">
                <div class="info-card">
                    <div class="info-icon">⏱️</div>
                    <div class="info-value">حتى ساعتين</div>
                    <div class="info-label">مدة التسجيل</div>
                </div>
                <div class="info-card">
                    <div class="info-icon">💾</div>
                    <div class="info-value">200 MB</div>
                    <div class="info-label">حجم الملف</div>
                </div>
                <div class="info-card">
                    <div class="info-icon">🔒</div>
                    <div class="info-value">محلي 100%</div>
                    <div class="info-label">لا رفع للسحابة</div>
                </div>
            </div>
        </div>

        <div class="footer">
            مدعوم بـ OpenAI Whisper · يعمل محلياً على جهازك · مجاني بالكامل
        </div>
    </div>

    <script>
        // File drag & drop
        const dropZone = document.getElementById('dropZone');
        const fileInput = document.getElementById('fileInput');
        const fileNameDisplay = document.getElementById('fileNameDisplay');
        const fileNameText = document.getElementById('fileNameText');

        fileInput.addEventListener('change', () => {
            if (fileInput.files.length > 0) {
                fileNameText.textContent = fileInput.files[0].name;
                fileNameDisplay.style.display = 'block';
            }
        });

        dropZone.addEventListener('dragover', (e) => {
            e.preventDefault();
            dropZone.classList.add('dragover');
        });
        dropZone.addEventListener('dragleave', () => dropZone.classList.remove('dragover'));
        dropZone.addEventListener('drop', (e) => {
            e.preventDefault();
            dropZone.classList.remove('dragover');
            if (e.dataTransfer.files.length > 0) {
                fileInput.files = e.dataTransfer.files;
                fileNameText.textContent = e.dataTransfer.files[0].name;
                fileNameDisplay.style.display = 'block';
            }
        });

        // Progress simulation
        const form = document.getElementById('uploadForm');
        const submitBtn = document.getElementById('submitBtn');
        const progressArea = document.getElementById('progressArea');
        const progressLabel = document.getElementById('progressLabel');
        const progressBar = document.getElementById('progressBar');

        const steps = [
            { id: 'step1', label: 'جارٍ رفع الملف...', bar: 20 },
            { id: 'step2', label: 'الذكاء الاصطناعي يحلل الصوت...', bar: 60 },
            { id: 'step3', label: 'إنشاء الوثيقة...', bar: 85 },
            { id: 'step4', label: 'تجهيز التنزيل...', bar: 95 },
        ];

        let stepIndex = 0;

        function advanceStep() {
            if (stepIndex > 0) {
                const prev = document.getElementById(steps[stepIndex - 1].id);
                prev.classList.remove('active');
                prev.classList.add('done');
                prev.querySelector('.step-icon').textContent = '✅';
            }
            if (stepIndex < steps.length) {
                const cur = document.getElementById(steps[stepIndex].id);
                cur.classList.add('active');
                cur.querySelector('.step-icon').textContent = '🔄';
                progressLabel.textContent = steps[stepIndex].label;
                progressBar.style.width = steps[stepIndex].bar + '%';
                stepIndex++;
            }
        }

        form.addEventListener('submit', (e) => {
            if (!fileInput.files.length) return;

            submitBtn.disabled = true;
            submitBtn.textContent = 'جارٍ المعالجة...';
            progressArea.classList.add('active');
            stepIndex = 0;

            // Simulate step progression (actual processing happens server-side)
            advanceStep(); // step 1 immediately
            setTimeout(advanceStep, 2000);  // step 2 after 2s
            setTimeout(advanceStep, 8000);  // step 3 after 8s
            setTimeout(advanceStep, 12000); // step 4 after 12s
        });
    </script>
</body>
</html>
"""

# ==========================================
# 6. Routes
# ==========================================
@app.route('/', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        if 'file' not in request.files:
            return render_template_string(HTML_TEMPLATE, error="⚠️ لم يتم إرسال أي ملف.")

        file = request.files['file']
        if file.filename == '':
            return render_template_string(HTML_TEMPLATE, error="⚠️ يرجى اختيار ملف صوتي.")

        if not allowed_file(file.filename):
            return render_template_string(
                HTML_TEMPLATE,
                error="⚠️ صيغة الملف غير مدعومة. المدعومة: MP3, WAV, M4A, FLAC, OGG"
            )

        # Save file with unique name to avoid collisions
        original_filename = secure_filename(file.filename)
        unique_id = str(uuid.uuid4())[:8]
        base_name = os.path.splitext(original_filename)[0]
        ext = os.path.splitext(original_filename)[1]
        saved_filename = f"{unique_id}_{base_name}{ext}"
        file_path = os.path.join(app.config['UPLOAD_FOLDER'], saved_filename)
        file.save(file_path)

        language = request.form.get('language', 'auto')
        output_format = request.form.get('format', 'docx')
        output_base = f"{unique_id}_{base_name}"

        try:
            model = get_model()

            # Transcribe
            transcribe_kwargs = {"fp16": False}  # fp16=False for CPU compatibility
            if language != 'auto':
                transcribe_kwargs['language'] = language

            result = model.transcribe(file_path, **transcribe_kwargs)
            transcription_text = result.get("text", "").strip()
            detected_lang = result.get("language", language)

            if not transcription_text:
                return render_template_string(
                    HTML_TEMPLATE,
                    error="⚠️ لم يتمكن النظام من استخراج نص من هذا الملف. تأكد من جودة الصوت."
                )

            # Generate document
            if output_format == 'docx':
                output_file = generate_word(transcription_text, output_base, detected_lang)
                mimetype = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
                dl_name = f"{base_name}_transcription.docx"
            elif output_format == 'pdf':
                output_file = generate_pdf(transcription_text, output_base, detected_lang)
                mimetype = 'application/pdf'
                dl_name = f"{base_name}_transcription.pdf"
            else:
                return render_template_string(HTML_TEMPLATE, error="⚠️ صيغة مخرج غير صالحة.")

            # Cleanup uploaded audio
            try:
                os.remove(file_path)
            except Exception:
                pass

            return send_file(
                output_file,
                as_attachment=True,
                download_name=dl_name,
                mimetype=mimetype
            )

        except Exception as e:
            # Cleanup on error
            try:
                os.remove(file_path)
            except Exception:
                pass
            error_msg = str(e)
            if "No such file" in error_msg:
                error_msg = "خطأ في معالجة الملف."
            return render_template_string(
                HTML_TEMPLATE,
                error=f"⚠️ حدث خطأ أثناء المعالجة: {error_msg}"
            )

    return render_template_string(HTML_TEMPLATE, error=None)


@app.route('/health')
def health():
    return jsonify({"status": "ok", "model_ready": _model is not None})


if __name__ == '__main__':
    print("=" * 55)
    print("  🎙️  محول الصوت إلى نص - Audio Transcriber")
    print("=" * 55)
    print("  ✅ الخادم يعمل على: http://localhost:5000")
    print("  ✅ يدعم: العربية، الدارجة، الفرنسية، الإنجليزية")
    print("  ✅ حجم أقصى: 200 MB")
    print("=" * 55)
    app.run(debug=False, host='0.0.0.0', port=5000)
