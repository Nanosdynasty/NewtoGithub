import fitz  # PyMuPDF
from docx import Document
from docx.shared import RGBColor
from docx.enum.text import WD_COLOR_INDEX
from difflib import SequenceMatcher
import re


def tokenize(text):
    """Tokenizes into words, punctuation, and whitespace."""
    return re.findall(r'\w+|\s+|[^\w\s]', text)


def extract_pdf_paragraphs(pdf_path):
    """Extract paragraphs from PDF, handling clauses and maritime contracts."""
    doc = fitz.open(pdf_path)
    full_text = ""
    
    for page_num in range(len(doc)):
        page = doc[page_num]
        page_text = page.get_text("text")
        full_text += page_text + "\n"
    
    # Clean up the text
    full_text = re.sub(r'\n{3,}', '\n\n', full_text)
    
    # For maritime contracts, split on numbered clauses
    # Pattern matches: "1.", "2.", etc. at start of line
    clause_pattern = r'(?:^|\n)(?=\d+\.[\s\n])'
    
    paragraphs = []
    
    # Try splitting by clauses first
    split_clauses = re.split(clause_pattern, full_text)
    
    for clause in split_clauses:
        if not clause.strip():
            continue
            
        # Further split long clauses by double newlines
        sub_paragraphs = re.split(r'\n\n+', clause)
        
        for para in sub_paragraphs:
            # Clean the paragraph
            cleaned = para.strip()
            # Replace single newlines with spaces
            cleaned = re.sub(r'(?<!\n)\n(?!\n)', ' ', cleaned)
            # Remove excessive spaces
            cleaned = re.sub(r'\s+', ' ', cleaned)
            
            # Only add substantial paragraphs
            if cleaned and len(cleaned) > 20:
                paragraphs.append(cleaned)
    
    doc.close()
    return paragraphs


def extract_docx_paragraphs(docx_path):
    """Extract all paragraphs from Word document, preserving structure."""
    doc = Document(docx_path)
    paragraphs = []
    seen_texts = set()
    
    def extract_paragraph_info(para):
        """Extract paragraph with its formatting information."""
        text = para.text.strip()
        # Don't add empty paragraphs or duplicates
        if text and len(text) > 5:  # Minimum length to avoid noise
            # For maritime contracts, normalize the text for comparison
            normalized = re.sub(r'\.{3,}', '...', text)  # Normalize ellipses
            normalized = re.sub(r'\s+', ' ', normalized)  # Normalize spaces
            
            if normalized not in seen_texts:
                seen_texts.add(normalized)
                return {
                    'text': text,
                    'normalized': normalized,
                    'paragraph': para,
                    'runs': [(run.text, run.bold, run.italic, run.underline) for run in para.runs]
                }
        return None
    
    # Extract from regular paragraphs
    for para in doc.paragraphs:
        extracted = extract_paragraph_info(para)
        if extracted:
            paragraphs.append(extracted)
    
    # Extract from tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    extracted = extract_paragraph_info(para)
                    if extracted:
                        paragraphs.append(extracted)
    
    return paragraphs


def normalize_text(text):
    """Normalize text for better matching."""
    # Remove multiple spaces
    text = re.sub(r'\s+', ' ', text)
    # Remove spaces before punctuation
    text = re.sub(r'\s+([.,;:!?])', r'\1', text)
    # Normalize quotes and apostrophes
    text = text.replace('"', '"').replace('"', '"').replace(''', "'").replace(''', "'")
    # Normalize ellipses
    text = re.sub(r'\.{2,}', '...', text)
    return text.strip()


def extract_key_content(text):
    """Extract meaningful content from text, removing filler words."""
    # Remove common filler patterns in contracts
    text = re.sub(r'\.{3,}', '', text)  # Remove ellipses
    text = re.sub(r'~+.*?~+', '', text)  # Remove strikethrough content
    text = re.sub(r'\*{3,}.*?\*{3,}', '', text)  # Remove highlighted blanks
    
    # Extract key words (longer than 3 chars, not just numbers)
    words = text.split()
    key_words = [w for w in words if len(w) > 3 and not w.isdigit()]
    return ' '.join(key_words[:20])  # First 20 key words for matching


def align_paragraphs(pdf_paragraphs, docx_paragraphs, threshold=0.3):
    """Improved alignment for maritime contracts with insertions."""
    alignment = []
    used_pdf_indices = set()
    used_docx_indices = set()
    
    # For each Word paragraph, find the best matching PDF paragraph
    for docx_idx, docx_para in enumerate(docx_paragraphs):
        if docx_idx in used_docx_indices:
            continue
            
        docx_text = normalize_text(docx_para['text'])
        docx_key_content = extract_key_content(docx_text)
        
        best_score = 0
        best_pdf_text = ""
        best_pdf_idx = -1
        
        for pdf_idx, pdf_text in enumerate(pdf_paragraphs):
            if pdf_idx in used_pdf_indices:
                continue
            
            pdf_normalized = normalize_text(pdf_text)
            pdf_key_content = extract_key_content(pdf_normalized)
            
            # Multiple scoring strategies
            scores = []
            
            # 1. Basic sequence matching
            if docx_key_content and pdf_key_content:
                key_score = SequenceMatcher(None, docx_key_content.lower(), pdf_key_content.lower()).ratio()
                scores.append(key_score * 1.5)  # Weight key content matching higher
            
            # 2. Check if Word text appears in PDF (with insertions)
            # This is crucial for your use case
            docx_words = docx_text.lower().split()
            pdf_words_lower = pdf_normalized.lower()
            
            # Count how many Word document words appear in PDF in order
            word_found_count = 0
            last_pos = 0
            for word in docx_words:
                if len(word) > 2:  # Skip very short words
                    pos = pdf_words_lower.find(word, last_pos)
                    if pos != -1:
                        word_found_count += 1
                        last_pos = pos + len(word)
            
            if len(docx_words) > 5:
                order_score = word_found_count / len([w for w in docx_words if len(w) > 2])
                scores.append(order_score)
            
            # 3. Clause number matching (very important for contracts)
            docx_clause = re.match(r'^(\d+)\.?\s*', docx_text)
            pdf_clause = re.match(r'^(\d+)\.?\s*', pdf_normalized)
            if docx_clause and pdf_clause:
                if docx_clause.group(1) == pdf_clause.group(1):
                    scores.append(1.0)  # Perfect score for matching clause numbers
            
            # 4. Check for key contract phrases
            contract_phrases = ['Owners shall', 'Charterers shall', 'That the', 'Vessel', 'payment of']
            phrase_matches = 0
            for phrase in contract_phrases:
                if phrase in docx_text and phrase in pdf_normalized:
                    phrase_matches += 1
            if contract_phrases:
                scores.append(phrase_matches / len(contract_phrases))
            
            # Take the maximum score
            score = max(scores) if scores else 0
            
            if score > best_score:
                best_score = score
                best_pdf_text = pdf_text
                best_pdf_idx = pdf_idx
        
        # Accept match if above threshold
        if best_score >= threshold and best_pdf_idx != -1:
            used_pdf_indices.add(best_pdf_idx)
            used_docx_indices.add(docx_idx)
            alignment.append({
                'docx': docx_para,
                'pdf': best_pdf_text,
                'score': best_score
            })
        else:
            # Keep Word paragraph even if no match
            used_docx_indices.add(docx_idx)
            alignment.append({
                'docx': docx_para,
                'pdf': "",
                'score': 0
            })
    
    # Add unmatched PDF paragraphs
    for pdf_idx, pdf_para in enumerate(pdf_paragraphs):
        if pdf_idx not in used_pdf_indices and len(pdf_para.strip()) > 20:
            alignment.append({
                'docx': None,
                'pdf': pdf_para,
                'score': 0
            })
    
    return alignment


def smart_word_diff(base_text, modified_text):
    base_tokens = tokenize(base_text)
    modified_tokens = tokenize(modified_text)

    matcher = SequenceMatcher(None, base_tokens, modified_tokens)
    result = []

    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == 'equal':
            for token in base_tokens[i1:i2]:
                result.append(('equal', token))
        elif tag == 'insert':
            for token in modified_tokens[j1:j2]:
                result.append(('insert', token))
        elif tag == 'replace':
            for token in base_tokens[i1:i2]:
                result.append(('equal', token))  # preserve Word
            for token in modified_tokens[j1:j2]:
                result.append(('insert', token))
        elif tag == 'delete':
            for token in base_tokens[i1:i2]:
                result.append(('equal', token))  # don't strike through

    return result



def build_modified_docx(alignment, template_path, output_path):
    from docx import Document

    output_doc = Document()

    for aligned in alignment:
        docx_data = aligned.get("docx")
        pdf_text = aligned.get("pdf")

        if not docx_data:
            # No Word clause, insert PDF paragraph fully bold
            para = output_doc.add_paragraph()
            run = para.add_run(pdf_text)
            run.bold = True
            continue

        base_text = docx_data["text"]
        para = output_doc.add_paragraph()

        if not pdf_text or aligned["score"] < 0.3:
            # Keep base Word text
            para.add_run(base_text)
            continue

        # Run smart diff to insert only new text from PDF
        diffs = smart_word_diff(base_text, pdf_text)

        for tag, token in diffs:
            run = para.add_run(token)
            if tag == 'insert':
                run.bold = True

    output_doc.save(output_path)



def debug_alignment(alignment, max_chars=100):
    """Print alignment details for debugging."""
    print(f"\nAlignment Results: {len(alignment)} entries")
    print("-" * 80)
    
    for i, aligned in enumerate(alignment):
        print(f"\nEntry {i+1}:")
        if aligned['docx']:
            docx_preview = aligned['docx']['text'][:max_chars]
            if len(aligned['docx']['text']) > max_chars:
                docx_preview += "..."
            print(f"  Word: {docx_preview}")
        else:
            print(f"  Word: [NEW FROM PDF]")
            
        if aligned['pdf']:
            pdf_preview = aligned['pdf'][:max_chars]
            if len(aligned['pdf']) > max_chars:
                pdf_preview += "..."
            print(f"  PDF:  {pdf_preview}")
        else:
            print(f"  PDF:  [NOT FOUND]")
            
        print(f"  Score: {aligned['score']:.2f}")
    
    print("-" * 80)


# Additional utility functions
def merge_short_paragraphs(paragraphs, min_length=50):
    """Merge very short paragraphs that might have been incorrectly split."""
    merged = []
    buffer = ""
    
    for para in paragraphs:
        if len(para) < min_length and buffer:
            buffer += " " + para
        else:
            if buffer:
                merged.append(buffer)
            buffer = para
    
    if buffer:
        merged.append(buffer)
    
    return merged