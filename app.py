import streamlit as st
from docx import Document
from docx.shared import Pt
from datetime import datetime
import io
import os
import re

# Page configuration
st.set_page_config(
    page_title="HR Document Generator",
    page_icon="📄",
    layout="wide"
)

# Template files
TEMPLATES = {
    "Employment Agreement": "Employement agreement Final.docx",
    "Internship Agreement": "Internship agreement form.docx",
    "Probationary Agreement": "Probationary Agreement.docx"
}

def load_template(template_path):
    """Load a Word document template"""
    try:
        if os.path.exists(template_path):
            return Document(template_path)
        else:
            st.error(f"Template file not found: {template_path}")
            return None
    except Exception as e:
        st.error(f"Error loading template: {str(e)}")
        return None

def replace_placeholders(doc, replacements):
    """Replace placeholders in the document with actual values"""
    # Replace in paragraphs
    for paragraph in doc.paragraphs:
        for key, value in replacements.items():
            if key in paragraph.text:
                paragraph.text = paragraph.text.replace(key, str(value))
    
    # Replace in tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for key, value in replacements.items():
                    if key in cell.text:
                        cell.text = cell.text.replace(key, str(value))

def main():
    # Initialize session state
    if 'generated_document' not in st.session_state:
        st.session_state.generated_document = None
    if 'document_filename' not in st.session_state:
        st.session_state.document_filename = None
    if 'document_preview' not in st.session_state:
        st.session_state.document_preview = None
    
    st.title("📄 HR Document Generator")
    st.markdown("Select a template and fill in the details to generate a customized document.")
    
    # Sidebar for template selection
    st.sidebar.header("Template Selection")
    selected_template = st.sidebar.selectbox(
        "Choose a template:",
        list(TEMPLATES.keys())
    )
    
    # Load template preview
    template_path = TEMPLATES[selected_template]
    
    if st.sidebar.button("📋 Preview Template Structure"):
        doc = load_template(template_path)
        if doc:
            st.sidebar.success(f"Template loaded: {template_path}")
            # Extract text preview
            preview_text = "\n".join([para.text for para in doc.paragraphs[:10] if para.text.strip()])
            if preview_text:
                st.sidebar.text_area("Template Preview", preview_text[:500], height=200)
    
    # Main form
    st.header(f"Fill {selected_template} Details")
    
    # Create form
    with st.form("document_form"):
        # Common fields for all templates
        st.subheader("Personal Information")
        col1, col2 = st.columns(2)
        
        with col1:
            name = st.text_input("Name *", value="")
            cnic = st.text_input("CNIC *", value="")
            nationality = st.text_input("Nationality", value="")
            email = st.text_input("Email", value="")
        
        with col2:
            mobile = st.text_input("Mobile", value="")
            if selected_template != "Internship Agreement":
                iban = st.text_input("IBAN", value="")
                bank_name = st.text_input("Bank Name", value="")
            else:
                iban = ""
                bank_name = ""
        
        # Template-specific fields - initialize all variables
        job_title = ""
        position = ""
        department = ""
        document_date = datetime.now().date()
        years_of_service = 0
        monthly_salary = ""
        blood_group = ""
        medical_condition = ""
        internship_period = ""
        working_hours = ""
        agreement_day = datetime.now().day
        agreement_year = datetime.now().year
        basic_stipend = ""
        additional_allowance = ""
        internship_months = 3
        probation_months = 0
        probation_months_completed = 2
        first_month_salary = ""
        second_month_salary = ""
        permanent_salary = ""
        
        if selected_template == "Employment Agreement":
            st.subheader("Employment Details")
            col3, col4 = st.columns(2)
            
            with col3:
                job_title = st.text_input("Job Title *", value="")
                document_date = st.date_input("Agreement Date *", value=datetime.now().date())
                years_of_service = st.number_input("Years of Service", min_value=0, max_value=50, value=0, step=1)
            
            with col4:
                monthly_salary = st.text_input("Monthly Salary (PKR) *", value="")
                blood_group = st.text_input("Blood Group", value="")
            
            medical_condition = st.text_area("Medical Condition (Optional)", value="")
            
        elif selected_template == "Internship Agreement":
            st.subheader("Internship Details")
            col3, col4 = st.columns(2)
            
            with col3:
                position = st.text_input("Position *", value="")
                department = st.text_input("Department *", value="")
                internship_period = st.text_input("Internship Period *", value="")
                working_hours = st.text_input("Working Hours", value="")
            
            with col4:
                agreement_day = st.number_input("Agreement Day", min_value=1, max_value=31, value=datetime.now().day, step=1)
                agreement_year = st.number_input("Agreement Year", min_value=2020, max_value=2100, value=datetime.now().year, step=1)
                basic_stipend = st.text_input("Basic Stipend (PKR/month)", value="")
                additional_allowance = st.text_input("Additional Allowance (PKR/month)", value="")
            
            internship_months = st.number_input("Internship Duration (months)", min_value=1, max_value=24, value=3, step=1)
            probation_months = st.number_input("Probation Period After Internship (months)", min_value=0, max_value=12, value=0, step=1)
            
        elif selected_template == "Probationary Agreement":
            st.subheader("Probationary Details")
            col3, col4 = st.columns(2)
            
            with col3:
                position = st.text_input("Position *", value="")
                document_date = st.date_input("Agreement Date *", value=datetime.now().date())
                probation_months_completed = st.number_input("Probation Months Completed", min_value=1, max_value=12, value=2, step=1)
            
            with col4:
                first_month_salary = st.text_input("First Month Salary (PKR)", value="")
                second_month_salary = st.text_input("Second Month Salary (PKR)", value="")
                permanent_salary = st.text_input("Permanent Salary After Probation (PKR) *", value="")
            
            blood_group = st.text_input("Blood Group", value="")
            medical_condition = st.text_area("Medical Condition (Optional)", value="")
        
        # Submit button
        submitted = st.form_submit_button("Generate Document", type="primary")
        
        if submitted:
            # Validate required fields
            if selected_template == "Employment Agreement":
                if not all([name, cnic, job_title, monthly_salary]):
                    st.error("Please fill in all required fields (marked with *)")
                    st.session_state.generated_document = None
                else:
                    # Prepare replacements for Employment Agreement
                    replacements = {
                        "dated_________ ": f"dated {document_date.strftime('%B %d, %Y')} ",
                        "___________": name,
                        "_______________": cnic,
                        "( ) year(s)": f"({years_of_service}) year(s)" if years_of_service > 0 else "( ) year(s)",
                        "Name : ": f"Name : {name}",
                        "Job Title: ": f"Job Title: {job_title}",
                        "Nationality:\n": f"Nationality: {nationality}\n" if nationality else "Nationality:\n",
                        "Email: ": f"Email: {email}" if email else "Email: ",
                        "Mobile: ": f"Mobile: {mobile}" if mobile else "Mobile: ",
                        "IBAN:\n": f"IBAN: {iban}\n" if iban else "IBAN:\n",
                        "Bank Name:": f"Bank Name: {bank_name}" if bank_name else "Bank Name:",
                        "PKR___": f"PKR {monthly_salary}",
                        "______": blood_group if blood_group else "______",
                    }
                    if medical_condition:
                        replacements["Any medical condition the company must be aware of (voluntary disclosure)\n"] = f"Any medical condition the company must be aware of (voluntary disclosure): {medical_condition}\n"
                    
                    # Generate document
                    doc = load_template(template_path)
                    if doc:
                        replace_placeholders(doc, replacements)
                        
                        # Save to bytes
                        doc_io = io.BytesIO()
                        doc.save(doc_io)
                        doc_io.seek(0)
                        
                        # Store in session state
                        st.session_state.generated_document = doc_io.getvalue()
                        st.session_state.document_filename = f"{selected_template}_{name}_{datetime.now().strftime('%Y%m%d')}.docx"
                        
                        # Store preview
                        preview_text = "\n".join([para.text for para in doc.paragraphs if para.text.strip()])
                        st.session_state.document_preview = preview_text[:1000]
                    
            elif selected_template == "Internship Agreement":
                if not all([name, cnic, position, department, internship_period]):
                    st.error("Please fill in all required fields (marked with *)")
                    st.session_state.generated_document = None
                else:
                    # Prepare replacements for Internship Agreement
                    replacements = {
                        "__ day of        202_": f"{agreement_day} day of {agreement_year}",
                        "Name:                       ": f"Name: {name}",
                        "CNIC:                       ": f"CNIC: {cnic}",
                        "Position:                    ": f"Position: {position}",
                        "Nationality:               ": f"Nationality: {nationality}" if nationality else "Nationality:               ",
                        "Email:                        ": f"Email: {email}" if email else "Email:                        ",
                        "Mobile:                      ": f"Mobile: {mobile}" if mobile else "Mobile:                      ",
                        "Department:                ": f"Department: {department}",
                        "Internship Period:       ": f"Internship Period: {internship_period}",
                        "Working Hours:          ": f"Working Hours: {working_hours}" if working_hours else "Working Hours:          ",
                        "_________ PKR month (basic stipend)": f"{basic_stipend} PKR month (basic stipend)" if basic_stipend else "_________ PKR month (basic stipend)",
                        "__________ PKR month ": f"{additional_allowance} PKR month " if additional_allowance else "__________ PKR month ",
                        "_________ months": f"{internship_months} months",
                        "_______ of employment": f"{probation_months} of employment" if probation_months > 0 else "_______ of employment",
                    }
                    
                    # Generate document
                    doc = load_template(template_path)
                    if doc:
                        replace_placeholders(doc, replacements)
                        
                        # Save to bytes
                        doc_io = io.BytesIO()
                        doc.save(doc_io)
                        doc_io.seek(0)
                        
                        # Store in session state
                        st.session_state.generated_document = doc_io.getvalue()
                        st.session_state.document_filename = f"{selected_template}_{name}_{datetime.now().strftime('%Y%m%d')}.docx"
                        
                        # Store preview
                        preview_text = "\n".join([para.text for para in doc.paragraphs if para.text.strip()])
                        st.session_state.document_preview = preview_text[:1000]
                    
            elif selected_template == "Probationary Agreement":
                if not all([name, cnic, position, permanent_salary]):
                    st.error("Please fill in all required fields (marked with *)")
                    st.session_state.generated_document = None
                else:
                    # Prepare replacements for Probationary Agreement
                    replacements = {
                        "dated_________ ": f"dated {document_date.strftime('%B %d, %Y')} ",
                        "___________": name,
                        "_______________": cnic,
                        "(2) month": f"({probation_months_completed}) month",
                        "Name : ": f"Name : {name}",
                        "Position: ": f"Position: {position}",
                        "Nationality:\n": f"Nationality: {nationality}\n" if nationality else "Nationality:\n",
                        "Email: ": f"Email: {email}" if email else "Email: ",
                        "Mobile: ": f"Mobile: {mobile}" if mobile else "Mobile: ",
                        "IBAN:\n": f"IBAN: {iban}\n" if iban else "IBAN:\n",
                        "Bank Name:": f"Bank Name: {bank_name}" if bank_name else "Bank Name:",
                        "PKR_________": f"PKR {first_month_salary}" if first_month_salary else "PKR_________",
                        "PKR________": f"PKR {second_month_salary}" if second_month_salary else "PKR________",
                        "PKR___": f"PKR {permanent_salary}",
                        "______": blood_group if blood_group else "______",
                    }
                    if medical_condition:
                        replacements["Any medical condition the company must be aware of (voluntary disclosure)\n"] = f"Any medical condition the company must be aware of (voluntary disclosure): {medical_condition}\n"
                    
                    # Generate document
                    doc = load_template(template_path)
                    if doc:
                        replace_placeholders(doc, replacements)
                        
                        # Save to bytes
                        doc_io = io.BytesIO()
                        doc.save(doc_io)
                        doc_io.seek(0)
                        
                        # Store in session state
                        st.session_state.generated_document = doc_io.getvalue()
                        st.session_state.document_filename = f"{selected_template}_{name}_{datetime.now().strftime('%Y%m%d')}.docx"
                        
                        # Store preview
                        preview_text = "\n".join([para.text for para in doc.paragraphs if para.text.strip()])
                        st.session_state.document_preview = preview_text[:1000]
    
    # Display download button and preview outside the form
    if st.session_state.generated_document is not None:
        st.success("Document generated successfully!")
        st.download_button(
            label="📥 Download Document",
            data=st.session_state.generated_document,
            file_name=st.session_state.document_filename,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
        
        # Preview generated content
        with st.expander("Preview Generated Document"):
            st.text(st.session_state.document_preview)

if __name__ == "__main__":
    main()
