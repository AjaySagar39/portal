import streamlit as st
from docx import Document
from docx.shared import Pt
import io

st.set_page_config(page_title="Markdown to Word", layout="wide")

st.title("📄 Markdown to Word Converter")

markdown_text = st.text_area("Paste your markdown content:", height=400)

if st.button("Convert to Word", use_container_width=True):
    if markdown_text:
        try:
            doc = Document()
            lines = markdown_text.split('\n')
            
            for line in lines:
                line = line.strip()
                
                # Skip empty lines and dashes
                if not line or line == '---':
                    continue
                
                # Headings
                if line.startswith('# '):
                    text = line[2:]
                    p = doc.add_paragraph(text)
                    for run in p.runs:
                        run.bold = True
                        run.font.size = Pt(16)
                        run.font.name = 'Calibri'
                
                elif line.startswith('## '):
                    text = line[3:]
                    p = doc.add_paragraph(text)
                    for run in p.runs:
                        run.bold = True
                        run.font.size = Pt(14)
                        run.font.name = 'Calibri'
                
                elif line.startswith('### '):
                    text = line[4:]
                    p = doc.add_paragraph(text)
                    for run in p.runs:
                        run.bold = True
                        run.font.size = Pt(13)
                        run.font.name = 'Calibri'
                
                elif line.startswith('#### '):
                    text = line[5:]
                    p = doc.add_paragraph(text)
                    for run in p.runs:
                        run.bold = True
                        run.font.size = Pt(12)
                        run.font.name = 'Calibri'
                
                # Note lines
                elif 'Note:' in line:
                    line = line.replace('> ', '')
                    line = line.replace('*', '')
                    
                    p = doc.add_paragraph()
                    note_pos = line.find('Note:')
                    
                    if note_pos >= 0:
                        before = line[:note_pos]
                        note_part = 'Note:'
                        after = line[note_pos+5:]
                        
                        if before:
                            run = p.add_run(before)
                            run.font.name = 'Calibri'
                            run.font.size = Pt(12)
                        
                        run = p.add_run(note_part)
                        run.bold = True
                        run.font.name = 'Calibri'
                        run.font.size = Pt(12)
                        
                        run = p.add_run(after)
                        run.italic = True
                        run.font.name = 'Calibri'
                        run.font.size = Pt(12)
                
                # Bold text
                elif '**' in line:
                    line = line.replace('> ', '')
                    p = doc.add_paragraph()
                    parts = line.split('**')
                    
                    for i, part in enumerate(parts):
                        run = p.add_run(part)
                        if i % 2 == 1:
                            run.bold = True
                        run.font.name = 'Calibri'
                        run.font.size = Pt(12)
                
                # Regular text
                else:
                    line = line.replace('> ', '')
                    line = line.replace('*', '')
                    p = doc.add_paragraph(line)
                    for run in p.runs:
                        run.font.name = 'Calibri'
                        run.font.size = Pt(12)
            
            # Save to bytes
            doc_io = io.BytesIO()
            doc.save(doc_io)
            doc_io.seek(0)
            
            st.download_button(
                label="📥 Download Word Document",
                data=doc_io.getvalue(),
                file_name="formatted.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
            st.success("✅ Conversion complete!")
        
        except Exception as e:
            st.error(f"Error: {str(e)}")
    else:
        st.warning("⚠️ Please paste markdown content first!")
