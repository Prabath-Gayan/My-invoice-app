
import streamlit as st
import random
import string
from datetime import datetime
import qrcode
import io
from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT

# Functions
def generate_invoice_id(client_name):
    year = datetime.now().year
    random_code = ''.join(random.choices(string.ascii_uppercase + string.digits, k=4))
    if client_name.strip():
        initials = ''.join([word[0].upper() for word in client_name.split()[:2]])
    else:
        initials = "XX"
    return f"INV-{year}-{random_code}-{initials}"

def main():
    st.title("📄 Invoice Generator - Lak Data Analytics")

    invoice_date = st.date_input("Invoice Date")
    client_name = st.text_input("Client Name")
    client_institution = st.text_input("Client Institution")
    project = st.text_input("Project Description")

    amount = st.number_input("Amount (LKR)", min_value=0.0, format="%.2f")

    payment_method = st.selectbox("Payment Method", ["Bank Transfer", "Cash", "Card"])
    payment_status = st.selectbox("Payment Status", ["Paid", "Unpaid", "Pending"])

    if st.button("Generate Invoice"):
        if not client_name or not project or amount == 0:
            st.error("Please fill all required fields!")
        else:
            invoice_id = generate_invoice_id(client_name)
            formatted_amount = f"LKR {amount:,.2f}"

            qr_content = f"{invoice_id} | {client_name} | {formatted_amount}"
            qr_img = qrcode.make(qr_content)

            qr_stream = io.BytesIO()
            qr_img.save(qr_stream)
            qr_stream.seek(0)

            doc = Document()
            title = doc.add_heading('INVOICE', 0)
            title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
            doc.add_paragraph("Lak Data Analytics")
            doc.add_paragraph(f"Invoice Number: {invoice_id}")
            doc.add_paragraph(f"Date: {invoice_date}")
            doc.add_paragraph(f"Client: {client_name}")
            doc.add_paragraph(f"Institution: {client_institution}")
            doc.add_paragraph(f"Project: {project}")
            doc.add_paragraph(f"Amount: {formatted_amount}")
            doc.add_paragraph(f"Payment Method: {payment_method}")
            doc.add_paragraph(f"Status: {payment_status}")
            doc.add_picture(qr_stream, width=Inches(1.5))

            file_stream = io.BytesIO()
            doc.save(file_stream)
            file_stream.seek(0)

            st.success("Invoice generated successfully!")
            st.download_button(
                label="📥 Download Invoice",
                data=file_stream,
                file_name=f"{invoice_id}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )

if __name__ == "__main__":
    main()
