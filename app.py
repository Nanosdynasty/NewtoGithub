# app.py
import streamlit as st
import os
from alignment_utils import (
    extract_pdf_paragraphs,
    extract_docx_paragraphs,
    align_paragraphs,
    build_modified_docx,
    merge_short_paragraphs
)


st.set_page_config(
    page_title="Maritime Contract Comparator",
    page_icon="⚓",
    layout="wide",
    initial_sidebar_state="expanded"
)
 
st.title("⚓ Maritime Contract Comparator")
st.markdown("### Compare NYPE Charter Party Contracts - PDF vs Word Template")

# Create necessary directories
os.makedirs("uploads", exist_ok=True)
os.makedirs("templates", exist_ok=True)
os.makedirs("output", exist_ok=True)

# Sidebar for settings
with st.sidebar:
    st.header("⚙️ Settings")
    
    # Alignment threshold
    threshold = st.slider(
        "Alignment Threshold",
        min_value=0.1,
        max_value=0.9,
        value=0.3,
        step=0.05,
        help="Lower values match more paragraphs but may create false matches"
    )
    
    # Show deletions
    show_deletions = st.checkbox(
        "Show Deletions",
        value=False,
        help="Show text that was removed from the Word template as strikethrough"
    )
    
    # Remove duplicates
    remove_duplicates = st.checkbox(
        "Remove Duplicate Paragraphs",
        value=True,
        help="Remove duplicate paragraphs from Word template (recommended)"
    )
    
    # Merge short paragraphs
    merge_short = st.checkbox(
        "Merge Short Paragraphs",
        value=True,
        help="Combine very short paragraphs that may have been incorrectly split"
    )
    
    min_para_length = st.number_input(
        "Minimum Paragraph Length",
        min_value=10,
        max_value=200,
        value=50,
        help="Paragraphs shorter than this will be merged"
    )

# Main content area
col1, col2 = st.columns([1, 1])

with col1:
    st.subheader("📄 Upload Modified Contract (PDF)")
    uploaded_pdf = st.file_uploader(
        "Choose PDF file",
        type=["pdf"],
        help="Upload the modified contract in PDF format"
    )
    
    if uploaded_pdf:
        st.success(f"✅ Uploaded: {uploaded_pdf.name}")
        # Show file size
        file_size = len(uploaded_pdf.getvalue()) / 1024 / 1024
        st.caption(f"File size: {file_size:.2f} MB")

with col2:
    st.subheader("📝 Select Word Template")
    
    # Check if templates directory has files
    template_files = [f for f in os.listdir("templates") if f.endswith('.docx')]
    
    if not template_files:
        st.warning("⚠️ No templates found in 'templates' folder")
        st.info("Please add NYPE Word templates (.docx) to the 'templates' folder")
        template = None
    else:
        template = st.selectbox(
            "Choose template",
            template_files,
            help="Select the base NYPE template that matches your PDF"
        )
        st.success(f"✅ Selected: {template}")

# Process button
if st.button("🔄 Compare Documents", type="primary", disabled=(not uploaded_pdf or not template)):
    with st.spinner("Processing documents..."):
        try:
            # Save uploaded PDF
            pdf_path = os.path.join("uploads", "input.pdf")
            with open(pdf_path, "wb") as f:
                f.write(uploaded_pdf.read())
            
            # Progress indicator
            progress = st.progress(0)
            status = st.empty()
            
            # Step 1: Extract PDF paragraphs
            status.text("📖 Extracting paragraphs from PDF...")
            progress.progress(20)
            pdf_paragraphs = extract_pdf_paragraphs(pdf_path)
            
            if merge_short:
                pdf_paragraphs = merge_short_paragraphs(pdf_paragraphs, min_para_length)
            
            st.info(f"Found {len(pdf_paragraphs)} paragraphs in PDF")
            
            # Step 2: Extract Word paragraphs
            status.text("📖 Extracting paragraphs from Word template...")
            progress.progress(40)
            docx_path = os.path.join("templates", template)
            docx_paragraphs = extract_docx_paragraphs(docx_path)
            st.info(f"Found {len(docx_paragraphs)} paragraphs in Word template")
            
            # Step 3: Align paragraphs
            status.text("🔗 Aligning paragraphs...")
            progress.progress(60)
            aligned_pairs = align_paragraphs(pdf_paragraphs, docx_paragraphs, threshold)
            
            # Show alignment statistics
            matched = sum(1 for a in aligned_pairs if a['pdf'] and a['docx'])
            st.info(f"Matched {matched} paragraph pairs")
            
            # Step 4: Build output document
            status.text("📝 Building output document...")
            progress.progress(80)
            output_path = os.path.join("output", "Modified_Contract.docx")
            build_modified_docx(aligned_pairs, docx_path, output_path)
            
            # Complete
            progress.progress(100)
            status.text("✅ Processing complete!")
            
            # Show success message
            st.success("🎉 Document comparison complete!")
            
            # Download button
            with open(output_path, "rb") as f:
                file_data = f.read()
                
            st.download_button(
                label="📥 Download Modified Contract",
                data=file_data,
                file_name=f"Modified_{template}",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                help="Download the Word document with highlighted changes"
            )
            
            # Optional: Show preview of changes
            with st.expander("👀 Preview Alignment Results", expanded=False):
                # Add search/filter capability
                search_term = st.text_input("Search in results", "")
                
                filtered_alignments = aligned_pairs
                if search_term:
                    filtered_alignments = [a for a in aligned_pairs 
                                         if search_term.lower() in (a.get('docx', {}).get('text', '') + a.get('pdf', '')).lower()]
                
                # Pagination for large documents
                items_per_page = 20
                total_pages = (len(filtered_alignments) + items_per_page - 1) // items_per_page
                page = st.number_input("Page", min_value=1, max_value=max(1, total_pages), value=1)
                
                start_idx = (page - 1) * items_per_page
                end_idx = min(start_idx + items_per_page, len(filtered_alignments))
                
                st.info(f"Showing {start_idx + 1}-{end_idx} of {len(filtered_alignments)} alignments")
                
                for i in range(start_idx, end_idx):
                    aligned = filtered_alignments[i]
                    col1, col2 = st.columns([1, 1])
                    
                    with col1:
                        st.markdown("**Word Template:**")
                        if aligned['docx']:
                            text = aligned['docx']['text']
                            if len(text) > 300:
                                text = text[:300] + "..."
                            st.text(text)
                        else:
                            st.text("(New paragraph from PDF)")
                    
                    with col2:
                        st.markdown("**PDF Version:**")
                        if aligned['pdf']:
                            text = aligned['pdf']
                            if len(text) > 300:
                                text = text[:300] + "..."
                            st.text(text)
                        else:
                            st.text("(Not found in PDF)")
                    
                    if aligned['score'] > 0:
                        st.caption(f"Match score: {aligned['score']:.2f}")
                    
                    st.divider()
        
        except Exception as e:
            st.error(f"❌ Error processing documents: {str(e)}")
            st.exception(e)

# Instructions
with st.expander("📚 How to Use"):
    st.markdown("""
    1. **Upload PDF**: Select your modified contract in PDF format
    2. **Select Template**: Choose the matching NYPE Word template
    3. **Adjust Settings** (optional): 
       - Alignment threshold controls how similar paragraphs need to be to match
       - Enable deletion tracking to see removed text
       - Merge short paragraphs to handle formatting issues
    4. **Compare**: Click the Compare Documents button
    5. **Download**: Get your Word document with changes highlighted in **bold**
    
    **Note**: The system will:
    - Preserve the Word template structure
    - Add new text from PDF in **bold**
    - Keep original formatting where possible
    """)

# Footer
st.divider()
st.caption("Maritime Contract Comparator v1.0 - Built for NYPE Charter Party Analysis")