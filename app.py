import streamlit as st
from docx import Document
import io
import re

# Constants for default values
TEMPLATE_PATH = "NOTE FILE (2).docx"

def replace_text_in_docx(doc, replacements):
    """
    Substitutes text in paragraphs and tables while attempting to preserve formatting.
    Note: Simple implementation that might lose fine-grained run-level formatting 
    if a placeholder spans multiple runs.
    """
    # Replace in paragraphs
    for p in doc.paragraphs:
        for old_text, new_text in replacements.items():
            if old_text in p.text:
                # We attempt to replace text in runs to preserve some formatting
                # However, if old_text is split across runs, this is harder.
                # For now, we do a simple replacement on the whole paragraph text
                # which is safer for layout but might reset some run-level styles if not careful.
                # A better approach for preservation:
                for run in p.runs:
                    if old_text in run.text:
                        run.text = run.text.replace(old_text, new_text)
                
                # If it's still there (split across runs), we fallback to paragraph replacement
                # but this will lose formatting of the whole paragraph.
                # To minimize damage, we only do this if strictly necessary.
                if old_text in p.text:
                    p.text = p.text.replace(old_text, new_text)

    # Replace in tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    for old_text, new_text in replacements.items():
                        if old_text in paragraph.text:
                            for run in paragraph.runs:
                                if old_text in run.text:
                                    run.text = run.text.replace(old_text, new_text)
                            if old_text in paragraph.text:
                                paragraph.text = paragraph.text.replace(old_text, new_text)

def main():
    st.set_page_config(page_title="Note File Generator", page_icon="📝", layout="wide")

    st.title("📝 Note File Generator")
    st.markdown("""
    This app helps you generate a customized Note and Memo file based on the template.
    All fields are pre-filled with the original values. Just change what's different and click **Generate**.
    """)

    # Sidebar for organization
    st.sidebar.header("Document Settings")
    
    # Define fields and their default values
    fields = {
        "File Number": "G/1026/2026",
        "District": "Ranga Reddy District",
        "Division": "Kandukur Division",
        "Mandal": "Maheshwaram Mandal",
        "Village": "Kongarakhurdhu (A)",
        "Survey Numbers": "300, 301",
        "Applicant Name": "Sri.Jallala Laxmaiah",
        "Father's Name": "S/o Ibrahim",
        "Application Date": "07.03.2026",
        "Land Village": "Maheshwaram Village",
        "Letter Date Mask": ".03.2026"
    }

    # Create UI columns
    col1, col2 = st.columns(2)

    user_values = {}
    
    with col1:
        st.subheader("General Info")
        user_values["File Number"] = st.text_input("File Number", fields["File Number"])
        user_values["District"] = st.text_input("District", fields["District"])
        user_values["Division"] = st.text_input("Division", fields["Division"])
        user_values["Mandal"] = st.text_input("Mandal", fields["Mandal"])
        user_values["Village"] = st.text_input("Village", fields["Village"])

    with col2:
        st.subheader("Applicant & Land Details")
        user_values["Applicant Name"] = st.text_input("Applicant Name", fields["Applicant Name"])
        user_values["Father's Name"] = st.text_input("Father's Name", fields["Father's Name"])
        user_values["Survey Numbers"] = st.text_input("Survey Numbers", fields["Survey Numbers"])
        user_values["Land Village"] = st.text_input("Land Village", fields["Land Village"])
        user_values["Application Date"] = st.text_input("Application Date", fields["Application Date"])
        user_values["Letter Date Mask"] = st.text_input("Letter Date Mask (e.g. .03.2026)", fields["Letter Date Mask"])

    # Mapping of original strings to new values
    # We also handle variations like no space in village name
    replacements = {
        fields["File Number"]: user_values["File Number"],
        fields["District"]: user_values["District"],
        fields["Division"]: user_values["Division"],
        fields["Mandal"]: user_values["Mandal"],
        fields["Village"]: user_values["Village"],
        "Kongarakhurdhu(A)": user_values["Village"], # Variation without space
        fields["Survey Numbers"]: user_values["Survey Numbers"],
        fields["Applicant Name"]: user_values["Applicant Name"],
        fields["Father's Name"]: user_values["Father's Name"],
        fields["Application Date"]: user_values["Application Date"],
        fields["Land Village"]: user_values["Land Village"],
        fields["Letter Date Mask"]: user_values["Letter Date Mask"]
    }

    st.divider()

    if st.button("🚀 Generate Note File", type="primary", use_container_width=True):
        try:
            # Load template
            doc = Document(TEMPLATE_PATH)
            
            # Perform replacement
            replace_text_in_docx(doc, replacements)
            
            # Save to memory
            buffer = io.BytesIO()
            doc.save(buffer)
            buffer.seek(0)
            
            st.success("✅ Document generated successfully!")
            
            # Provide download
            st.download_button(
                label="📥 Download Generated Note File",
                data=buffer,
                file_name=f"Generated_Note_{user_values['File Number'].replace('/', '_')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
        except Exception as e:
            st.error(f"An error occurred: {e}")

if __name__ == "__main__":
    main()
