import streamlit as st
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import io
import re
import urllib.parse

# Page configuration
st.set_page_config(
    page_title="Anvex.ai - Vision Camera Configuration Automation",
    page_icon="📷",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom Theme CSS
st.markdown("""
    <style>
    /* Dark Theme Background */
    .stApp {
        background: radial-gradient(circle at 50% 0%, #081026 0%, #030712 100%);
        color: #FFFFFF !important;
        font-family: 'Inter', sans-serif;
    }
    
    p, label, span, div, h1, h2, h3, h4, h5, h6 {
        color: #FFFFFF !important;
    }

    /* Brand Header Box */
    .brand-container {
        display: flex;
        align-items: center;
        justify-content: space-between;
        padding: 16px 24px;
        background: rgba(11, 15, 25, 0.75);
        border: 1px solid rgba(0, 194, 255, 0.2);
        border-radius: 14px;
        margin-bottom: 20px;
        box-shadow: 0 8px 30px rgba(0, 0, 0, 0.5);
    }
    
    .brand-logo-title {
        font-size: 2.2rem;
        font-weight: 800;
        color: #FFFFFF !important;
        display: flex;
        align-items: center;
        gap: 14px;
    }
    
    .brand-logo-title span {
        color: #00C2FF !important;
    }

    .vision-badge {
        background: rgba(0, 194, 255, 0.12);
        border: 1px solid #00C2FF;
        color: #00C2FF !important;
        padding: 6px 16px;
        border-radius: 20px;
        font-size: 0.85rem;
        font-weight: 600;
        box-shadow: 0 0 12px rgba(0, 194, 255, 0.25);
    }

    /* Workflow Feature Cards */
    .feature-card {
        background: rgba(15, 23, 42, 0.65);
        border: 1px solid rgba(0, 194, 255, 0.2);
        border-radius: 12px;
        padding: 16px;
        text-align: center;
        min-height: 105px;
        display: flex;
        flex-direction: column;
        justify-content: center;
        align-items: center;
        transition: border-color 0.2s ease;
    }
    
    .feature-card:hover {
        border-color: #00C2FF;
    }
    
    .feature-val {
        font-size: 1.1rem;
        font-weight: 700;
        color: #00C2FF !important;
        margin-bottom: 4px;
    }
    
    .feature-lbl {
        font-size: 0.82rem;
        color: #CBD5E1 !important;
    }

    /* Tabs Styling */
    .stTabs [data-baseweb="tab-list"] {
        gap: 12px;
        background-color: rgba(11, 19, 38, 0.8);
        padding: 8px;
        border-radius: 12px;
        border: 1px solid rgba(0, 194, 255, 0.15);
    }

    .stTabs [data-baseweb="tab"] {
        border-radius: 8px;
        color: #94A3B8 !important;
        font-weight: 600;
        padding: 10px 24px;
    }

    .stTabs [aria-selected="true"] {
        background: linear-gradient(90deg, #0B63E5 0%, #00C2FF 100%) !important;
        color: #FFFFFF !important;
        box-shadow: 0 0 15px rgba(0, 194, 255, 0.4);
    }

    /* Input Customization */
    .stTextInput input, .stNumberInput input, .stSelectbox div[data-baseweb="select"] {
        background-color: #070C1A !important;
        color: #FFFFFF !important;
        border: 1px solid #1E293B !important;
        border-radius: 8px !important;
    }

    .stTextInput input:focus, .stNumberInput input:focus {
        border-color: #00C2FF !important;
        box-shadow: 0 0 10px rgba(0, 194, 255, 0.5) !important;
    }

    /* Buttons */
    .stButton>button {
        background: linear-gradient(90deg, #0B63E5 0%, #00C2FF 100%) !important;
        color: #FFFFFF !important;
        border-radius: 8px !important;
        font-weight: 700 !important;
        border: none !important;
        padding: 0.6rem 1.4rem !important;
        box-shadow: 0 0 15px rgba(0, 194, 255, 0.3) !important;
        width: 100%;
    }

    .stDownloadButton>button {
        background: linear-gradient(90deg, #00C2FF 0%, #0B63E5 100%) !important;
        color: #FFFFFF !important;
        border-radius: 8px !important;
        font-weight: 700 !important;
        border: none !important;
        box-shadow: 0 0 20px rgba(0, 194, 255, 0.5) !important;
        width: 100%;
    }
    
    div[data-testid="stDataFrame"] {
        border: 1px solid rgba(0, 194, 255, 0.25);
        border-radius: 12px;
        background-color: #070C1A;
    }
    </style>
""", unsafe_allow_html=True)

CAMERA_PRESETS = {
    "Hikvision": "rtsp://{username}:{password}@{ip}:554/Streaming/Channels/101",
    "CP Plus": "rtsp://{username}:{password}@{ip}:554/cam/realmonitor?channel=1&subtype=0",
    "Dahua": "rtsp://{username}:{password}@{ip}:554/cam/realmonitor?channel=1&subtype=0",
    "Uniview (UNV)": "rtsp://{username}:{password}@{ip}:554/unicast/c1/s0/live",
    "Axis": "rtsp://{username}:{password}@{ip}:554/axis-media/media.amp"
}
# --- Header Banner with Updated Rounded Logo ---
import base64

# Function to convert local image to base64 format
def get_image_base64(image_path):
    with open(image_path, "rb") as img_file:
        return base64.b64encode(img_file.read()).decode("utf-8")

# TODO: Apni image file ka path yahan daalein (e.g., "logo.png" ya "assets/logo.png")
logo_path = "logo.png"  

try:
    logo_base64 = get_image_base64(logo_path)
    logo_html = f'<img src="data:image/png;base64,{logo_base64}" style="width: 64px; height: 64px; object-fit: contain;" />'
except Exception as e:
    # Backup placeholder agar file na mile
    logo_html = '<div style="width: 44px; height: 44px; background: #00C2FF; border-radius: 8px;"></div>'

# --- Header Banner with Local Image Logo ---
st.markdown(f"""
    <div class="brand-container">
        <div class="brand-logo-title">
            {logo_html}
            <div>
                Anvex<span>.ai</span>
                <div style="font-size: 0.85rem; font-weight: 400; color: #94A3B8;">Vision Camera Automation Suite</div>
            </div>
        </div>
        <div>
            <span class="vision-badge">🤖 AI Vision Platform</span>
        </div>
    </div>
""", unsafe_allow_html=True)


# Functional Process Features Banner
f1, f2, f3, f4 = st.columns(4)
with f1:
    st.markdown('<div class="feature-card"><div class="feature-val">📄 Excel Generator</div><div class="feature-lbl">Builds standard camera config sheets automatically</div></div>', unsafe_allow_html=True)
with f2:
    st.markdown('<div class="feature-card"><div class="feature-val">⚡ streams.yml Converter</div><div class="feature-lbl">Converts uploaded Excel into deployment YAML format</div></div>', unsafe_allow_html=True)
with f3:
    st.markdown('<div class="feature-card"><div class="feature-val">🚀 Edge Relay Ready</div><div class="feature-lbl">Essential for Edge Relay server deployments</div></div>', unsafe_allow_html=True)
with f4:
    st.markdown('<div class="feature-card"><div class="feature-val">🔐 RTSP / RTMP Validated</div><div class="feature-lbl">Sanitizes URLs, ports, & credentials automatically</div></div>', unsafe_allow_html=True)

st.markdown("<br>", unsafe_allow_html=True)

# Main Navigation Tabs
tab1, tab2 = st.tabs(["📄 Module 1: Camera Setup & Excel Generator", "⚙️ Module 2: Upload Excel & Generate YAML"])

# ==========================================
# MODULE 1: SETUP & EXCEL GENERATION
# ==========================================
with tab1:
    st.markdown("### Client & Network Configuration")
    st.caption("All fields marked with (*) are compulsory.")
    
    col_c1, col_c2 = st.columns(2)
    with col_c1:
        client_id = st.text_input("Client ID *", value="", placeholder="e.g. ANVEX001")
        client_name = st.text_input("Client Name *", value="", placeholder="e.g. Anvex Office")

    with col_c2:
        st.markdown("**Camera Credentials**")
        with st.popover("ℹ️ Important Credentials Note"):
            st.info("💡 **Note:** Enter the exact username and password configured on your NVR/DVR or camera endpoints.")
        
        default_username = st.text_input("Username *", value="", placeholder="e.g. admin", key="usr_input")
        default_password = st.text_input("Password *", value="", placeholder="e.g. Admin@123", type="password", key="pwd_input")

    st.markdown("---")
    st.markdown("### 📷 Camera Count & Network Setup")
    
    col_cam1, col_cam2 = st.columns([1, 2])
    
    with col_cam1:
        num_cameras = st.number_input("Number of Cameras *", min_value=0, max_value=100, value=0, step=1, help="Enter the total count of cameras to configure.")
        starting_cam_num = st.number_input("Starting Camera ID Number *", min_value=1, value=1, step=1)
        
        with st.popover("💡 Optional Vendor Preset Helpers"):
            st.markdown("#### Select Camera Brand")
            selected_preset = st.selectbox("Brand Preset:", list(CAMERA_PRESETS.keys()))
            st.code(CAMERA_PRESETS[selected_preset], language="text")
            
            if st.button(f"Copy {selected_preset} Pattern"):
                st.session_state["rtsp_format_input"] = CAMERA_PRESETS[selected_preset]
                st.rerun()

    with col_cam2:
        default_rtsp = st.session_state.get("rtsp_format_input", "")
        rtsp_format = st.text_input(
            "RTSP URL Format Pattern *", 
            value=default_rtsp,
            placeholder="e.g. rtsp://{username}:{password}@{ip}:554/cam/realmonitor?channel=1&subtype=0",
            help="Compulsory! Enter URL template. Placeholders {ip}, {username}, {password} will be automatically mapped."
        )

    # Dynamic IP Fields according to 'num_cameras' entered
    cam_ips = []
    ip_errors = []

    if num_cameras > 0:
        st.markdown(f"### 🌐 Enter IP Addresses for {num_cameras} Camera(s)")
        st.caption("Enter a numeric IP address for each camera (only numbers and dots allowed):")

        ip_cols = st.columns(min(num_cameras, 3))

        for i in range(num_cameras):
            cam_num = starting_cam_num + i
            cam_id_str = f"cam_{cam_num}"
            col_target = ip_cols[i % 3]
            
            user_ip = col_target.text_input(f"IP for {cam_id_str} *", value="", placeholder="e.g. 192.168.1.100", key=f"ip_in_{i}").strip()
            
            if not user_ip:
                ip_errors.append(f"IP address for **{cam_id_str}** is compulsory.")
            elif not re.match(r'^[0-9.]+$', user_ip):
                ip_errors.append(f"Invalid IP for **{cam_id_str}**: `{user_ip}` contains letters/symbols. Only numbers and dots (e.g., 192.168.1.100) are allowed.")
            else:
                cam_ips.append((cam_id_str, user_ip))
    else:
        st.info("👆 Please specify the **Number of Cameras** to display the IP entry fields.")

    sanitized_client = re.sub(r'[^a-zA-Z0-9]', '', client_name).lower()
    
    st.markdown("---")
    
    if st.button("Generate & Preview Excel Configuration", key="gen_excel_btn"):
        # Mandatory field validation checks
        validation_failed = False
        
        if not client_id.strip():
            st.error("❌ **Client ID** is compulsory.")
            validation_failed = True
        if not client_name.strip():
            st.error("❌ **Client Name** is compulsory.")
            validation_failed = True
        if not default_username.strip():
            st.error("❌ **Default Username** is compulsory.")
            validation_failed = True
        if not default_password.strip():
            st.error("❌ **Default Password** is compulsory.")
            validation_failed = True
        if not rtsp_format.strip():
            st.error("❌ **RTSP URL Format Pattern** is compulsory. Please enter a valid format pattern.")
            validation_failed = True
        if num_cameras <= 0:
            st.error("❌ **Number of Cameras** must be at least 1.")
            validation_failed = True
            
        if ip_errors:
            for err in ip_errors:
                st.error(f"❌ {err}")
            validation_failed = True

        if not validation_failed:
            rows = []
            encoded_pass = urllib.parse.quote(default_password, safe='')
            
            for cam_name, cam_ip in cam_ips:
                rtmp_url = f"rtmp://vision-media-server.anvex.ai/live/{sanitized_client}/{cam_name}"
                
                constructed_rtsp = rtsp_format.format(
                    ip=cam_ip,
                    username=default_username,
                    password=encoded_pass
                ) if ("{ip}" in rtsp_format or "{username}" in rtsp_format) else rtsp_format.replace("{ip}", cam_ip)
                
                rows.append({
                    "Camera Name": cam_name,
                    "Camera IP": cam_ip,
                    "Username": default_username,
                    "Password": default_password,
                    "RTMP URL": rtmp_url,
                    "RTSP URL": constructed_rtsp
                })
                
            preview_df = pd.DataFrame(rows)
            st.session_state["generated_df"] = preview_df
            st.session_state["meta_client_id"] = client_id
            st.session_state["meta_client_name"] = client_name
            st.session_state["meta_num_cams"] = num_cameras
            st.session_state["meta_username"] = default_username
            st.session_state["meta_password"] = default_password
            st.success("Excel Configuration Generated Successfully!")

    if "generated_df" in st.session_state:
        st.markdown("### 📊 Excel Sheet Preview")
        st.markdown(f"**Client Profile:** `{st.session_state['meta_client_id']}` | **Client Name:** `{st.session_state['meta_client_name']}`")
        
        st.dataframe(st.session_state["generated_df"], use_container_width=True)

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Camera Details"
        ws.views.sheetView[0].showGridLines = True

        header_fill = PatternFill(start_color="0B63E5", end_color="0B63E5", fill_type="solid")
        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        bold_font = Font(name="Calibri", size=11, bold=True)
        regular_font = Font(name="Calibri", size=11)
        thin_border = Border(
            left=Side(style='thin', color='1E293B'), right=Side(style='thin', color='1E293B'),
            top=Side(style='thin', color='1E293B'), bottom=Side(style='thin', color='1E293B')
        )

        metadata = [
            ("Client ID", st.session_state['meta_client_id']),
            ("Client Name", st.session_state['meta_client_name']),
            ("Number of Cameras", st.session_state['meta_num_cams']),
            ("Username", st.session_state['meta_username']),
            ("Password", st.session_state['meta_password'])
        ]

        for r_idx, (label, val) in enumerate(metadata, start=1):
            ws.cell(row=r_idx, column=1, value=label).font = bold_font
            ws.cell(row=r_idx, column=2, value=val).font = regular_font

        table_start = 7
        headers = ["Camera Name", "Camera IP", "Username", "Password", "RTMP URL", "RTSP URL"]
        
        for c_idx, h in enumerate(headers, start=1):
            cell = ws.cell(row=table_start, column=c_idx, value=h)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

        for r_idx, row in enumerate(st.session_state["generated_df"].to_dict("records"), start=table_start+1):
            for c_idx, col_key in enumerate(headers, start=1):
                cell = ws.cell(row=r_idx, column=c_idx, value=row[col_key])
                cell.font = regular_font
                cell.border = thin_border

        ws.freeze_panes = f"A{table_start + 1}"
        for col in ws.columns:
            max_len = max([len(str(c.value or '')) for c in col])
            col_letter = get_column_letter(col[0].column)
            ws.column_dimensions[col_letter].width = max(max_len + 4, 12)

        buffer = io.BytesIO()
        wb.save(buffer)
        buffer.seek(0)
        
        excel_filename = f"{re.sub(r'[^a-zA-Z0-9]', '', st.session_state['meta_client_name']).capitalize()}_Camera_Details.xlsx"

        st.download_button(
            label=f"📥 Download {excel_filename}",
            data=buffer,
            file_name=excel_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )


# ==========================================
# MODULE 2: UPLOAD, VALIDATE EXCEL & GENERATE YAML
# ==========================================
with tab2:
    st.markdown("###  Upload Excel Sheet, Validate & Build `streams.yml`")
    st.caption("Upload the completed Excel configuration sheet. The system will verify all camera records before generating the YAML configuration.")
    
    uploaded_file = st.file_uploader("Upload Excel Configuration Sheet", type=["xlsx"])

    if uploaded_file is not None:
        try:
            df = pd.read_excel(uploaded_file, skiprows=6)
            df.columns = df.columns.str.strip()
            
            required_cols = ["Camera Name", "Username", "Password", "RTMP URL", "RTSP URL"]
            missing_cols = [c for c in required_cols if c not in df.columns]

            if missing_cols:
                st.error(f"❌ **Excel Validation Failed:** Uploaded sheet is missing compulsory columns: `{', '.join(missing_cols)}`")
            else:
                validation_errors = []
                
                # Check for empty data
                if df.empty:
                    validation_errors.append("Uploaded Excel file contains no camera rows.")
                else:
                    for idx, row in df.iterrows():
                        cam = str(row.get("Camera Name", "")).strip() or f"Row {idx+1}"
                        for c in required_cols:
                            val = str(row.get(c, "")).strip()
                            if pd.isna(row.get(c)) or val == "" or val.lower() == "nan":
                                validation_errors.append(f"Camera **{cam}**: Field **'{c}'** is missing or empty.")

                if validation_errors:
                    st.error("❌ **Excel File Validation Failed! Please correct the following errors:**")
                    for err in validation_errors:
                        st.write(f"- {err}")
                else:
                    st.success("✅ **Excel Verification Passed! All required fields are valid.**")
                    
                    st.markdown("### 🔍 Verified Excel Data Preview")
                    st.dataframe(df, use_container_width=True)

                    # Build YAML string
                    yaml_blocks = ["streams:"]
                    for _, row in df.iterrows():
                        c_name = str(row["Camera Name"]).strip()
                        r_url = str(row["RTSP URL"]).strip()
                        u_name = str(row["Username"]).strip()
                        p_word = str(row["Password"]).strip()
                        rtmp_u = str(row["RTMP URL"]).strip()

                        b = f"""  - id: {c_name}
    name: "{c_name}"
    enabled: true
    input:
      rtsp_url: "{r_url}"
      username: "{u_name}"
      password: "{p_word}"
      transport: tcp
      latency: 2000
    output:
      rtmp_url: "{rtmp_u}"
    encoding:
      mode: passthrough
      codec: copy
      gop_size: 0
      fps: 0
      resolution: source
    gpu:
      enabled: false
      device_id: -1
    options:
      auto_reconnect: true
      max_reconnect_attempts: 0
      reconnect_delay: 5
      health_check_interval: 15
      timeout: 30"""
                        yaml_blocks.append(b)

                    final_yaml_str = "\n".join(yaml_blocks) + "\n"
                    st.session_state["final_yaml"] = final_yaml_str

                    st.markdown("---")
                    
                    # Section for Review and Download
                    st.markdown("### 📄 Review `streams.yml` Configuration")
                    st.code(st.session_state["final_yaml"], language="yaml")
                    
                    st.download_button(
                        label="📥 Download streams.yml",
                        data=st.session_state["final_yaml"],
                        file_name="streams.yml",
                        mime="text/yaml",
                        key="download_yaml_btn"
                    )

        except Exception as e:
            st.error(f"Error reading file: {str(e)}")
