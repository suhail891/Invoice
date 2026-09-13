import os
import tempfile
import streamlit as st

from letterhead_lib import add_letterhead, convert_to_pdf, LetterheadOptions

st.set_page_config(page_title="Letterhead + PDF Generator", page_icon="📄")

st.title("📄 Invoice Letterhead + PDF Generator")
st.write(
    "Apna Excel invoice aur letterhead image upload karo — "
    "yeh tool letterhead ko top pe laga kar, border thik karke, "
    "ek page ki PDF bana kar de dega."
)

col1, col2 = st.columns(2)
with col1:
    excel_file = st.file_uploader("Excel file (.xlsx)", type=["xlsx"])
with col2:
    image_file = st.file_uploader("Letterhead image (.jpg/.png)", type=["jpg", "jpeg", "png"])

with st.expander("Advanced settings"):
    width_fraction = st.slider("Letterhead width (% of table width)", 40, 100, 78) / 100
    extend_border = st.checkbox("Extend existing outer border around letterhead", value=True)
    paper = st.selectbox("Paper size", ["A4", "Letter"])

if st.button("Generate PDF", type="primary", disabled=not (excel_file and image_file)):
    with st.spinner("Processing..."):
        with tempfile.TemporaryDirectory() as tmp:
            xlsx_in = os.path.join(tmp, excel_file.name)
            img_in = os.path.join(tmp, image_file.name)
            with open(xlsx_in, "wb") as f:
                f.write(excel_file.getbuffer())
            with open(img_in, "wb") as f:
                f.write(image_file.getbuffer())

            out_name = os.path.splitext(excel_file.name)[0] + "_with_letterhead.xlsx"
            xlsx_out = os.path.join(tmp, out_name)

            try:
                add_letterhead(
                    xlsx_in, img_in, xlsx_out,
                    options=LetterheadOptions(
                        image_width_fraction=width_fraction,
                        extend_border=extend_border,
                        paper_size=paper,
                    ),
                )
                pdf_out = convert_to_pdf(xlsx_out, tmp)

                st.success("Done!")
                with open(pdf_out, "rb") as f:
                    st.download_button("⬇️ Download PDF", f, file_name=os.path.basename(pdf_out), mime="application/pdf")
                with open(xlsx_out, "rb") as f:
                    st.download_button("⬇️ Download Excel", f, file_name=out_name)
            except Exception as e:
                st.error(f"Kuch gadbad ho gayi: {e}")

st.caption("Note: PDF export ke liye server par LibreOffice installed hona chahiye.")
