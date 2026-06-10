import streamlit as st
import os
import shutil
from PIL import Image
import uuid
from scandesk import core as scanner_core

# Page configuration
st.set_page_config(
    page_title="ScanDesk",
    page_icon="🖨️",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom Styling for modern premium look
st.markdown("""
    <style>
        /* Modern fonts & clean margins */
        @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;600;700&display=swap');
        
        html, body, [class*="css"] {
            font-family: 'Inter', sans-serif;
        }
        
        .main-header {
            font-size: 2.5rem;
            font-weight: 700;
            background: linear-gradient(90deg, #2563eb, #3b82f6, #06b6d4);
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
            margin-bottom: 5px;
        }
        
        .sub-header {
            font-size: 1.1rem;
            color: #64748b;
            margin-bottom: 30px;
        }
        
        /* Highlight boxes */
        .info-card {
            background-color: rgba(37, 99, 235, 0.05);
            border-left: 4px solid #2563eb;
            padding: 15px;
            border-radius: 4px;
            margin-bottom: 20px;
        }
    </style>
""", unsafe_allow_html=True)

# Temporary directory for scans
TEMP_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "temp_scans")
os.makedirs(TEMP_DIR, exist_ok=True)

# Initialize Session States
if "initialized" not in st.session_state:
    st.session_state["initialized"] = True
    # Clean directory of any leftover png files from prior sessions
    if os.path.exists(TEMP_DIR):
        for f in os.listdir(TEMP_DIR):
            if f.endswith(".png"):
                try:
                    os.remove(os.path.join(TEMP_DIR, f))
                except Exception:
                    pass

if "scanned_pages" not in st.session_state:
    st.session_state["scanned_pages"] = []

if "dpi" not in st.session_state:
    st.session_state["dpi"] = 300

# Helper Functions for Page Management
def add_scanned_page(img_path):
    st.session_state["scanned_pages"].append(img_path)

def clear_session():
    # Delete temporary files
    for path in st.session_state["scanned_pages"]:
        if os.path.exists(path):
            try:
                os.remove(path)
            except Exception:
                pass
    st.session_state["scanned_pages"] = []
    # Clean directory of any stray png files
    if os.path.exists(TEMP_DIR):
        for f in os.listdir(TEMP_DIR):
            if f.endswith(".png"):
                try:
                    os.remove(os.path.join(TEMP_DIR, f))
                except Exception:
                    pass

def delete_page(idx):
    pages = st.session_state["scanned_pages"]
    if 0 <= idx < len(pages):
        path = pages.pop(idx)
        if os.path.exists(path):
            try:
                os.remove(path)
            except Exception:
                pass
        st.session_state["scanned_pages"] = pages

def rotate_page(idx, angle):
    pages = st.session_state["scanned_pages"]
    if 0 <= idx < len(pages):
        path = pages[idx]
        try:
            img = Image.open(path)
            rotated = img.rotate(angle, expand=True)
            img.close()
            rotated.save(path)
            rotated.close()
        except Exception as e:
            st.error(f"Failed to rotate page: {e}")

def move_page(idx, direction):
    pages = st.session_state["scanned_pages"]
    target_idx = idx + direction
    if 0 <= target_idx < len(pages):
        pages[idx], pages[target_idx] = pages[target_idx], pages[idx]
        st.session_state["scanned_pages"] = pages

# Title area
st.markdown("<div class='main-header'>ScanDesk</div>", unsafe_allow_html=True)
st.markdown("<div class='sub-header'>Scan pages from any WIA-compatible scanning device and combine them into a high-quality PDF.</div>", unsafe_allow_html=True)

# ----------------- SIDEBAR -----------------
st.sidebar.header("🎛️ Scanner Controls")

# Fetch and cache scanner devices
devices = scanner_core.list_devices()
device_options = ["Use Native Scan Dialog (Select Scanner in Dialog)"] + [d["name"] for d in devices]
device_map = {d["name"]: d["id"] for d in devices}

selected_device_name = st.sidebar.selectbox(
    "Choose Scanning Device",
    options=device_options,
    help="Select the hardware scanner. If your scanner is not listed, make sure it is turned on, connected, and select the 'Native Scan Dialog' fallback."
)

st.sidebar.subheader("📐 Scan Settings")

# Settings only applicable for silent scans
use_native = (selected_device_name == "Use Native Scan Dialog (Select Scanner in Dialog)")

dpi_options = [75, 100, 150, 200, 300, 400, 600, 1200]
selected_dpi = st.sidebar.selectbox("Resolution (DPI)", options=dpi_options, index=4, disabled=use_native)
st.session_state["dpi"] = selected_dpi

selected_mode = st.sidebar.selectbox(
    "Color Mode",
    options=["Color", "Grayscale", "Black & White"],
    index=0,
    disabled=use_native
).lower()

# Map mode name
mode_map = {"color": "color", "grayscale": "gray", "black & white": "bw"}
selected_mode_val = mode_map[selected_mode]

selected_source = st.sidebar.selectbox(
    "Document Source",
    options=["Flatbed", "Feeder (ADF)"],
    index=0,
    disabled=use_native
).lower()
source_val = "flatbed" if "flatbed" in selected_source else "feeder"

# Advanced Image Adjustments (Brightness and Contrast)
with st.sidebar.expander("🎨 Advanced Adjustments", expanded=False):
    brightness_val = st.slider("Brightness Offset", min_value=-100, max_value=100, value=0, disabled=use_native)
    contrast_val = st.slider("Contrast Offset", min_value=-100, max_value=100, value=0, disabled=use_native)
    # Scale to WIA range (-1000 to 1000)
    wia_brightness = brightness_val * 10
    wia_contrast = contrast_val * 10

st.sidebar.markdown("---")

# Main Trigger Buttons in Sidebar
if st.sidebar.button("➕ Scan Page", type="primary", width="stretch"):
    temp_filename = os.path.join(TEMP_DIR, f"scan_{uuid.uuid4().hex}.png")
    
    with st.spinner("Communicating with scanner... Please wait."):
        try:
            if use_native:
                scanned_path = scanner_core.scan_page(
                    output_path=temp_filename,
                    use_native_dialog=True
                )
            else:
                device_id = device_map[selected_device_name]
                scanner_core.logger.info("Triggered scan from UI...")
                scanned_path = scanner_core.scan_page(
                    output_path=temp_filename,
                    device_id=device_id,
                    dpi=selected_dpi,
                    mode=selected_mode_val,
                    brightness=wia_brightness,
                    contrast=wia_contrast,
                    document_source=source_val,
                    use_native_dialog=False
                )
                
            if scanned_path and os.path.exists(scanned_path):
                add_scanned_page(scanned_path)
                scanner_core.logger.info("Scanned page added: %s", scanned_path)
                st.sidebar.success("Page scanned successfully!")
                st.rerun()
        except Exception as e:
            scanner_core.logger.error("Scan from UI failed: %s", e, exc_info=True)
            st.sidebar.error(f"Scan failed: {e}")

if st.sidebar.button("🗑️ Clear All Pages", width="stretch"):
    clear_session()
    st.rerun()

# ----------------- MAIN PANEL -----------------
scanned_count = len(st.session_state["scanned_pages"])

if scanned_count == 0:
    # Empty State Page
    st.markdown(
        """
        <div style="text-align: center; padding: 100px 30px; border: 2px dashed #cbd5e1; border-radius: 12px; background-color: rgba(248, 250, 252, 0.5);">
            <h2 style="color: #475569; margin-bottom: 15px;">No Scanned Pages Yet</h2>
            <p style="color: #94a3b8; font-size: 1.1rem; max-width: 500px; margin: 0 auto 30px auto;">
                Make sure your printer/scanner is connected and turned on, then click the <b>Scan Page</b> button on the left sidebar to start scanning.
            </p>
            <div style="font-size: 5rem; color: #cbd5e1;">🖨️</div>
        </div>
        """,
        unsafe_allow_html=True
    )
else:
    # Two-Column Layout for Main Panel: Left=Gallery, Right=Export Controls
    col_gallery, col_export = st.columns([3, 1])
    
    with col_gallery:
        st.subheader(f"🖼️ Scanned Pages ({scanned_count})")
        
        # Display page thumbnails in a responsive grid
        # We can dynamically fit columns depending on page count
        cols_per_row = 3
        
        for row_idx in range(0, scanned_count, cols_per_row):
            grid_cols = st.columns(cols_per_row)
            for col_idx in range(cols_per_row):
                page_idx = row_idx + col_idx
                if page_idx < scanned_count:
                    with grid_cols[col_idx]:
                        page_path = st.session_state["scanned_pages"][page_idx]
                        
                        # Container box
                        with st.container(border=True):
                            st.write(f"📄 **Page {page_idx + 1}**")
                            
                            # Load and show image
                            try:
                                img = Image.open(page_path)
                                st.image(img, width="stretch")
                                img.close()
                            except Exception:
                                st.error("Error loading image file.")
                                
                            # Image Controls (Buttons)
                            btn_col1, btn_col2, btn_col3, btn_col4, btn_col5 = st.columns(5)
                            
                            # Move Left
                            with btn_col1:
                                if st.button("◀", key=f"left_{page_idx}", disabled=(page_idx == 0), help="Move Up/Left"):
                                    move_page(page_idx, -1)
                                    st.rerun()
                                    
                            # Rotate Counter-Clockwise
                            with btn_col2:
                                if st.button("↺", key=f"ccw_{page_idx}", help="Rotate Counter-Clockwise 90°"):
                                    rotate_page(page_idx, -90)
                                    st.rerun()
                                    
                            # Rotate Clockwise
                            with btn_col3:
                                if st.button("↻", key=f"cw_{page_idx}", help="Rotate Clockwise 90°"):
                                    rotate_page(page_idx, 90)
                                    st.rerun()
                                    
                            # Move Right
                            with btn_col4:
                                if st.button("▶", key=f"right_{page_idx}", disabled=(page_idx == scanned_count - 1), help="Move Down/Right"):
                                    move_page(page_idx, 1)
                                    st.rerun()
                                    
                            # Delete
                            with btn_col5:
                                if st.button("🗑️", key=f"del_{page_idx}", help="Delete Page"):
                                    delete_page(page_idx)
                                    st.rerun()

    with col_export:
        st.subheader("📥 Export to PDF")
        with st.container(border=True):
            pdf_filename = st.text_input("Document Name", value="Scanned_Document")
            if not pdf_filename.lower().endswith(".pdf"):
                pdf_output_name = pdf_filename + ".pdf"
            else:
                pdf_output_name = pdf_filename
                
            # Build PDF in memory or at a temporary location to serve as a download button
            temp_pdf_output = os.path.join(TEMP_DIR, "output_preview.pdf")
            try:
                scanner_core.compile_pdf(
                    st.session_state["scanned_pages"],
                    temp_pdf_output,
                    dpi=st.session_state["dpi"]
                )
                
                with open(temp_pdf_output, "rb") as f:
                    pdf_bytes = f.read()
                    
                st.download_button(
                    label="📥 Download PDF",
                    data=pdf_bytes,
                    file_name=pdf_output_name,
                    mime="application/pdf",
                    width="stretch",
                    type="primary"
                )
                
                # Cleanup temp preview pdf
                try:
                    os.remove(temp_pdf_output)
                except Exception:
                    pass
            except Exception as e:
                st.caption(f"Waiting for compilation: {e}")
