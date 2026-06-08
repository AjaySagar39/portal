import streamlit as st
from docx import Document
from docx.shared import Pt
import io

st.set_page_config(page_title="Markdown to Word", layout="wide")

st.title("📄 Markdown to Word Converter")

markdown_text = st.text_area("Paste your markdown content:", height=400)

if st.button("Convert to Word", use_container_width=True):
    if markdown_text:
        doc = Document()
        lines = markdown_text.split('\n')
        
        for line in lines:
            line = line.strip()
            
            if not line or line == '---':
                continue
            
            if line.startswith('# '):
                p = doc.add_paragraph(line[2:])
                for run in p.runs:
                    run.bold = True
                    run.font.size = Pt(16)
                    run.font.name = 'Calibri'
            elif line.startswith('## '):
                p = doc.add_paragraph(line[3:])
                for run in p.runs:
                    run.bold = True
                    run.font.size = Pt(14)
                    run.font.name = 'Calibri'
            elif line.startswith('### '):
                p = doc.add_paragraph(line[4:])
                for run in p.runs:
                    run.bold = True
                    run.font.size = Pt(13)
                    run.font.name = 'Calibri'
            elif line.startswith('#### '):
                p = doc.add_paragraph(line[5:])
                for run in p.runs:
                    run.bold = True
                    run.font.size = Pt(12)
                    run.font.name = 'Calibri'
            elif 'Note:' in line:
                line = line.replace('> ', '').replace('*', '')
                p = doc.add_paragraph()
                note_pos = line.find('Note:')
                before = line[:note_pos]
                note_part = line[note_pos:note_pos+5]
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
            else:
                line = line.replace('> ', '').replace('*', '')
                p = doc.add_paragraph(line)
                for run in p.runs:
                    run.font.name = 'Calibri'
                    run.font.size = Pt(12)
        
        doc_io = io.BytesIO()
        doc.save(doc_io)
        doc_io.seek(0)
        
        st.download_button(
            label="📥 Download Word Document",
            data=doc_io,
            file_name="formatted.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
        st.success("✅ Conversion complete!")
    else:
        st.warning("Please paste markdown content first!")
