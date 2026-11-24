import os
import tempfile
import traceback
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

if image_file:
    try:
        from PIL import Image as _PIL
        _im = _PIL.open(image_file)
        st.image(image_file, caption=f"Letterhead preview ({_im.width} x {_im.height} px)", width=320)
        image_file.seek(0)
    except Exception:
        pass

with st.expander("Advanced settings", expanded=True):
    width_fraction = st.slider("Letterhead width (% of table width)", 40, 100, 100) / 100
    keep_prop = st.checkbox("Image ki apni proportion rakho (height auto)", value=False)
    height_mm = st.slider("Letterhead height (mm)", 10, 150, 45, 1, disabled=keep_prop)
    extend_border = st.checkbox("Extend existing outer border around letterhead", value=True)
    paper = st.selectbox("Paper size", ["A4", "Letter"])

if st.button("Generate PDF", type="primary", disabled=not (excel_file and image_file)):
    for k in ("pdf_bytes", "xlsx_bytes"):
        st.session_state.pop(k, None)

    with st.spinner("Processing... (30-60 sec lag sakte hain)"):
        with tempfile.TemporaryDirectory() as tmp:
            img_ext = os.path.splitext(image_file.name)[1].lower() or ".png"
            xlsx_in = os.path.join(tmp, "input.xlsx")
            img_in = os.path.join(tmp, "letterhead" + img_ext)
            xlsx_out = os.path.join(tmp, "output.xlsx")

            with open(xlsx_in, "wb") as f:
                f.write(excel_file.getbuffer())
            with open(img_in, "wb") as f:
                f.write(image_file.getbuffer())

            nice_base = os.path.splitext(excel_file.name)[0] + "_with_letterhead"
            st.session_state["pdf_name"] = nice_base + ".pdf"
            st.session_state["xlsx_name"] = nice_base + ".xlsx"

            # Step 1: Excel with letterhead
            excel_ok = False
            try:
                add_letterhead(
                    xlsx_in, img_in, xlsx_out,
                    options=LetterheadOptions(
                        image_width_fraction=width_fraction,
                        height_mm=None if keep_prop else float(height_mm),
                        extend_border=extend_border,
                        paper_size=paper,
                    ),
                )
                with open(xlsx_out, "rb") as f:
                    st.session_state["xlsx_bytes"] = f.read()
                excel_ok = True
            except Exception:
                st.error("Step 1 (Excel mein letterhead lagana) fail hua:")
                st.code(traceback.format_exc())

            # Step 2: PDF
            if excel_ok:
                try:
                    pdf_out = convert_to_pdf(xlsx_out, tmp)
                    with open(pdf_out, "rb") as f:
                        st.session_state["pdf_bytes"] = f.read()
                except Exception:
                    st.error("Step 2 (PDF conversion) fail hua. Excel download niche mil jayegi:")
                    st.code(traceback.format_exc())

if "xlsx_bytes" in st.session_state:
    if "pdf_bytes" in st.session_state:
        st.success("Done!")
        st.download_button(
            "⬇️ Download PDF", st.session_state["pdf_bytes"],
            file_name=st.session_state["pdf_name"], mime="application/pdf",
        )
    st.download_button(
        "⬇️ Download Excel", st.session_state["xlsx_bytes"],
        file_name=st.session_state["xlsx_name"],
    )

st.caption("Note: PDF export ke liye server par LibreOffice installed hona chahiye.")
