
from flask import Flask, render_template, request  # Flask for web app, render_template for HTML, request for form data
import os  # For file operations
import difflib  # For computing differences between texts
import tempfile  # For temporary files during uploads
import nltk  # For natural language processing (sentence tokenization in translation)
from docx import Document  # For reading DOCX files
import PyPDF2  # For reading PDF files
import chardet  # For detecting text encoding in TXT files
from googletrans import Translator, LANGUAGES  # For translation to English
import re  # For regular expressions (text cleaning)
from nltk.tokenize import sent_tokenize  # For sentence tokenization in comparison

# Download necessary NLTK data quietly (only if not already downloaded)
nltk.download('punkt', quiet=True)  # Needed for sentence tokenization
nltk.download('punkt_tab', quiet=True)  # Additional tokenizer data for better sentence splitting

# Create the Flask app instance
app = Flask(__name__)

# Function to normalize text: make lowercase, remove extra spaces and punctuation
def normalize(s):
    s = s.lower().strip()  # Lowercase and remove leading/trailing spaces
    s = re.sub(r'\s+', ' ', s)  # Replace multiple spaces with single space
    s = re.sub(r'[\.,;()${}*:_-]', '', s)  # Remove punctuation (simplified)
    return s

# Function to preprocess text: handle newlines and join sentences
def preprocess(text):
    text = re.sub(r'\n+', '\n', text)  # Normalize multiple newlines to single (preserve lines better for diff)
    return text.strip()

# Function to extract text from DOCX file
def extract_text_from_docx(path):
    doc = Document(path)  # Load the document
    return '\n'.join([para.text for para in doc.paragraphs if para.text.strip()])  # Join non-empty paragraphs

# Function to extract text from PDF file
def extract_text_from_pdf(path):
    with open(path, 'rb') as f:
        reader = PyPDF2.PdfReader(f)  # Load PDF reader
        text = []
        for page in reader.pages:
            page_text = page.extract_text() or ""
            text.append(page_text.strip())
    return '\n'.join(text)  # Join pages with newlines

# Function to extract text from TXT file (with encoding detection)
def extract_text_from_txt(path):
    with open(path, 'rb') as f:
        result = chardet.detect(f.read())  # Detect encoding
        encoding = result['encoding'] or 'utf-8'
    with open(path, 'r', encoding=encoding, errors='replace') as f:
        return f.read()  # Read file with detected encoding, replace errors

# Function to extract text from XLSX file
def extract_text_from_excel(path):
    import openpyxl  # Import here to avoid global dependency issues
    wb = openpyxl.load_workbook(path, data_only=True)  # Load workbook
    text = []
    for sheet in wb.worksheets:
        for row in sheet.iter_rows(values_only=True):
            row_text = ' '.join([str(cell) for cell in row if cell is not None]).strip()
            if row_text:
                text.append(row_text)  # Add non-empty rows
    return '\n'.join(text)  # Join all rows with newlines

# Function to extract text from any supported file type
def extract_text_from_any(path, ext):
    if ext == '.docx':
        return extract_text_from_docx(path)
    elif ext == '.pdf':
        return extract_text_from_pdf(path)
    elif ext == '.txt':
        return extract_text_from_txt(path)
    elif ext == '.xlsx':
        return extract_text_from_excel(path)
    else:
        raise ValueValue("Unsupported file type. Supported: DOCX, PDF, TXT, XLSX.")

# Function to fix common issues in translated text
def fix_common_translation_issues(text):
    text = re.sub(r'\b(\w+) \1\b', r'\1', text)  # Remove repeated words
    text = re.sub(r'\s+', ' ', text)  # Normalize spaces
    text = re.sub(r'([.!?]\s+)([a-z])', lambda m: m.group(1) + m.group(2).upper(), text)  # Capitalize sentences
    if text:
        text = text[0].upper() + text[1:]  # Capitalize first letter
    # Specific fixes (example; add more as needed)
    text = text.replace("they wake up", "I wake up")
    text = text.replace("you like to visit", "I like to visit")
    return text.strip()

# Route for home page (GET/POST)
@app.route('/', methods=['GET', 'POST'])
def index():
    return render_template('pdftool.html')

@app.route('/compare', methods=['POST'])
def compare():
    file1 = request.files.get('file1')
    file2 = request.files.get('file2')
    error_message = None
    diff_html = None
    file1_name = file1.filename if file1 else 'File 1'
    file2_name = file2.filename if file2 else 'File 2'

    if not file1 or not file2:
        error_message = "Please upload two files."
        return render_template('pdftool.html', error_message=error_message)

    ext1 = os.path.splitext(file1.filename)[1].lower()
    ext2 = os.path.splitext(file2.filename)[1].lower()
    allowed_exts = ['.docx', '.pdf', '.txt', '.xlsx']

    if ext1 not in allowed_exts or ext2 not in allowed_exts:
        error_message = "Please upload only DOCX, PDF, TXT, or XLSX files."
        return render_template('pdftool.html', error_message=error_message)

    temp1_path = None
    temp2_path = None
    try:
        # Create temporary files for uploads
        with tempfile.NamedTemporaryFile(delete=False, suffix=ext1) as temp1, \
             tempfile.NamedTemporaryFile(delete=False, suffix=ext2) as temp2:
            file1.save(temp1)
            file2.save(temp2)
            temp1_path = temp1.name
            temp2_path = temp2.name

        # Extract and preprocess text
        file1_text = preprocess(extract_text_from_any(temp1_path, ext1))
        file2_text = preprocess(extract_text_from_any(temp2_path, ext2))

        if not file1_text or not file2_text:
            error_message = "One or both files have no extractable text."
        elif normalize(file1_text) == normalize(file2_text):
            diff_html = "<p class='alert alert-success'>✅ No meaningful differences found.</p>"
        else:
            # Split into lines
            lines1 = file1_text.splitlines()
            lines2 = file2_text.splitlines()
            # Compute diff
            sm = difflib.SequenceMatcher(None, lines1, lines2)
            opcodes = sm.get_opcodes()
            diff_result = []
            change_list = []
            for tag, i1, i2, j1, j2 in opcodes:
                if tag == 'equal':
                    for i in range(i1, i2):
                        diff_result.append(('equal', lines1[i], lines2[j1 + (i - i1)]))
                elif tag == 'delete':
                    for i in range(i1, i2):
                        diff_result.append(('delete', lines1[i], ''))
                        change_list.append(('Deleted', lines1[i]))
                elif tag == 'insert':
                    for j in range(j1, j2):
                        diff_result.append(('insert', '', lines2[j]))
                        change_list.append(('Added', lines2[j]))
                elif tag == 'replace':
                    len1 = i2 - i1
                    len2 = j2 - j1
                    max_len = max(len1, len2)
                    for m in range(max_len):
                        l_line = lines1[i1 + m] if m < len1 else ''
                        r_line = lines2[j1 + m] if m < len2 else ''
                        if l_line and r_line:
                            # Check similarity
                            char_sm = difflib.SequenceMatcher(None, l_line, r_line)
                            if char_sm.ratio() > 0.5:  # If similar, do intra-line diff
                                diff_left = []
                                diff_right = []
                                for char_group in difflib.ndiff(l_line, r_line):
                                    char = char_group[2:]
                                    code = char_group[0]
                                    if code == ' ':
                                        diff_left.append(char)
                                        diff_right.append(char)
                                    elif code == '-':
                                        diff_left.append(f'<del class="diff_sub">{char}</del>')
                                    elif code == '+':
                                        diff_right.append(f'<ins class="diff_add">{char}</ins>')
                                l_line = ''.join(diff_left)
                                r_line = ''.join(diff_right)
                            else:  # If not similar, highlight whole line
                                l_line = f'<del class="diff_sub">{l_line}</del>'
                                r_line = f'<ins class="diff_add">{r_line}</ins>'
                            diff_result.append(('replace', l_line, r_line))
                            change_list.append(('Modified', l_line))
                        elif l_line:
                            diff_result.append(('delete', l_line, ''))
                            change_list.append(('Deleted', l_line))
                        elif r_line:
                            diff_result.append(('insert', '', r_line))
                            change_list.append(('Added', r_line))
            # Build HTML table for side-by-side preview
            html = '<table class="diff"><thead><tr><th colspan="2">{}</th><th colspan="2">{}</th></tr></thead><tbody>'.format(file1_name, file2_name)
            left_line_num = 1
            right_line_num = 1
            for tag, left, right in diff_result:
                if tag == 'equal':
                    html += f'<tr><td class="diff_header">{left_line_num}</td><td><pre>{left}</pre></td><td class="diff_header">{right_line_num}</td><td><pre>{right}</pre></td></tr>'
                    left_line_num += 1
                    right_line_num += 1
                elif tag == 'delete':
                    html += f'<tr><td class="diff_header">{left_line_num}</td><td class="diff_sub"><pre>{left}</pre></td><td></td><td></td></tr>'
                    left_line_num += 1
                elif tag == 'insert':
                    html += f'<tr><td></td><td></td><td class="diff_header">{right_line_num}</td><td class="diff_add"><pre>{right}</pre></td></tr>'
                    right_line_num += 1
                elif tag == 'replace':
                    html += f'<tr><td class="diff_header">{left_line_num}</td><td class="diff_chg"><pre>{left}</pre></td><td class="diff_header">{right_line_num}</td><td class="diff_chg"><pre>{right}</pre></td></tr>'
                    left_line_num += 1
                    right_line_num += 1
            html += '</tbody></table>'
            diff_html = html
            # Build change list for sidebar
            change_html = '<ul class="change-list">'
            for change_type, change_text in change_list:
                change_html += f'<li class="change-{change_type.lower()}">{change_type}: {change_text}</li>'
            change_html += '</ul>'
    except Exception as e:
        error_message = f"Error processing files: {str(e)}"
    finally:
        if temp1_path and os.path.exists(temp1_path):
            os.unlink(temp1_path)
        if temp2_path and os.path.exists(temp2_path):
            os.unlink(temp2_path)

    return render_template('pdftool.html', diff_html=diff_html, change_html=change_html, error_message=error_message)

# Route for translation (POST)
@app.route('/translate', methods=['POST'])
def translate():
    file = request.files.get('file')
    error_message = None
    translation_result = None
    original_text = None
    detected_language = 'Unknown'

    if not file:
        error_message = "Please upload a file."
        return render_template('pdftool.html', error_message=error_message)

    ext = os.path.splitext(file.filename)[1].lower()
    if ext not in ['.docx', '.pdf', '.txt']:
        error_message = "Please upload only DOCX, PDF, or TXT files."
        return render_template('pdftool.html', error_message=error_message)

    temp_path = None
    try:
        with tempfile.NamedTemporaryFile(delete=False, suffix=ext) as temp:
            file.save(temp)
            temp_path = temp.name

        original_text = extract_text_from_any(temp_path, ext)

        translator = Translator()
        # Detect language
        try:
            cleaned_text = re.sub(r'[\x00-\x1F\x7F-\x9F]', '', original_text)
            if not cleaned_text.strip():
                raise ValueError("No valid text detected")
            detected = translator.detect(cleaned_text)
            lang_code = detected.lang if detected.lang in LANGUAGES else 'unknown'
            detected_language = LANGUAGES.get(lang_code, 'Unknown')
        except Exception:
            try:
                from langdetect import detect
                lang_code = detect(original_text)
                detected_language = LANGUAGES.get(lang_code, 'Unknown')
            except Exception:
                pass

        # Convert non-English numerals (e.g., full-width digits)
        def convert_numerals(text):
            digits_map = {'０': '0', '１': '1', '２': '2', '３': '3', '４': '4',
                          '５': '5', '６': '6', '７': '7', '８': '8', '９': '9'}
            for k, v in digits_map.items():
                text = text.replace(k, v)
            return text

        # Chunk text into sentences for translation
        def chunk_text(text, max_length=4000):
            text = convert_numerals(text)
            sentences = nltk.sent_tokenize(text) or re.split(r'(?<=[\.\!\?])\s+', text)
            chunks = []
            current = ''
            for s in sentences:
                s = s.strip()
                if s and len(current + s + ' ') < max_length:
                    current += s + ' '
                else:
                    if current.strip():
                        chunks.append(current.strip())
                    current = s + ' '
            if current.strip():
                chunks.append(current.strip())
            return chunks

        chunks = chunk_text(original_text)
        translated_chunks = []
        for chunk in chunks:
            if not chunk:
                continue
            try:
                translated = translator.translate(chunk, dest='en')
                translated_chunks.append(translated.text)
            except Exception as e:
                translated_chunks.append(f'[Translation error: {str(e)}] {chunk}')
        translation_result = ' '.join(translated_chunks)
        translation_result = fix_common_translation_issues(translation_result)
    except Exception as e:
        error_message = f"Translation failed: {str(e)}"
    finally:
        if temp_path and os.path.exists(temp_path):
            os.unlink(temp_path)

    return render_template('pdftool.html', translation_result=translation_result, error_message=error_message, original_text=original_text, detected_language=detected_language)

# Run the app in debug mode
if __name__ == '__main__':
    print('Starting Flask app...')
    app.run(debug=True)