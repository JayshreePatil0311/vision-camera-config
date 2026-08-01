import streamlit as st
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import io
import re
import ipaddress
import urllib.parse

# Set page layout and title
st.set_page_config(
    page_title="Vision AI - Camera Automation Suite",
    page_icon="👁️",
    layout="wide",
    initial_sidebar_state="expanded"
)

# --- Custom AI Surveillance Themed CSS ---
st.markdown("""
    <style>
    .main-title {
        font-size: 2.3rem;
        font-weight: 800;
        background: linear-gradient(90deg, #3B82F6 0%, #8B5CF6 100%);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        margin-bottom: 0.2rem;
    }
    .sub-title {
        font-size: 1rem;
        color: #9CA3AF;
        margin-bottom: 1.5rem;
    }
    .stButton>button {
        background: linear-gradient(90deg, #2563EB 0%, #1D4ED8 100%);
        color: white;
        border-radius: 8px;
        font-weight: 600;
        border: none;
        padding: 0.5rem 1rem;
        transition: all 0.3s ease;
    }
    .stButton>button:hover {
        background: linear-gradient(90deg, #1D4ED8 0%, #1E40AF 100%);
        box-shadow: 0 4px 12px rgba(37, 99, 235, 0.3);
    }
    .stDownloadButton>button {
        background: linear-gradient(90deg, #059669 0%, #047857 100%);
        color: white;
        border-radius: 8px;
        font-weight: 600;
        border: none;
    }
    .preset-card {
        background-color: #1E293B;
        border: 1px solid #334155;
        border-radius: 8px;
        padding: 12px;
        margin-bottom: 8px;
    }
    </style>
""", unsafe_allow_html=True)

# --- Camera RTSP Presets Database ---
CAMERA_PRESETS = {
    "Hikvision": "rtsp://{username}:{password}@{ip}:554/Streaming/Channels/101",
    "CP Plus": "rtsp://{username}:{password}@{ip}:554/cam/realmonitor?channel=1&subtype=0",
    "Dahua": "rtsp://{username}:{password}@{ip}:554/cam/realmonitor?channel=1&subtype=0",
    "Uniview (UNV)": "rtsp://{username}:{password}@{ip}:554/unicast/c1/s0/live",
    "Axis": "rtsp://{username}:{password}@{ip}:554/axis-media/media.amp"
}

# --- Header Section ---
st.markdown('<div class="main-title">👁️ Vision AI - Camera Configuration Suite</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-title">Automate client camera onboarding, RTSP/RTMP synthesis, and YAML stream generation for AI Surveillance models.</div>', unsafe_allow_html=True)

# --- Tabs ---
tab1, tab2 = st.tabs(["📄 Module 1: Camera Setup & Excel Generator", "⚙️ Module 2: Upload Excel & Generate YAML"])


# ==========================================
# MODULE 1: SETUP & EXCEL GENERATION
# ==========================================
with tab1:
    st.subheader("Client & Camera Network Setup")
    
    col_client1, col_client2 = st.columns(2)
    with col_client1:
        client_id = st.text_input("Client ID", value="ANVEX001", help="Unique identifier for client onboarding.")
        client_name = st.text_input("Client Name", value="Anvex Office", help="Spaces will be automatically removed for media server endpoints.")
    with col_client2:
        default_username = st.text_input("Default Username", value="admin")
        default_password = st.text_input("Default Password", value="Admin@1234", type="password")

    st.markdown("---")
    
    # Camera Count & IP Input Strategy
    col_cam1, col_cam2 = st.columns([1, 2])
    
    with col_cam1:
        num_cameras = st.number_input("Number of Cameras", min_value=1, max_value=100, value=5, step=1)
        starting_cam_num = st.number_input("Starting Camera Number", min_value=1, value=101, step=1)
        
        # Preset Assistant Popover
        with st.popover("💡 RTSP Format Helper (Vendor Presets)"):
            st.markdown("#### Popular Camera RTSP Formats")
            st.info("Click a preset below to copy or automatically set your RTSP pattern.")
            
            selected_preset = st.selectbox("Select Camera Brand:", list(CAMERA_PRESETS.keys()))
            st.code(CAMERA_PRESETS[selected_preset], language="text")
            
            if st.button(f"Apply {selected_preset} Preset"):
                st.session_state["rtsp_format_input"] = CAMERA_PRESETS[selected_preset]
                st.rerun()

    # Dynamic RTSP Input Field
    default_rtsp = st.session_state.get("rtsp_format_input", "rtsp://{username}:{password}@{ip}:554/Streaming/Channels/101")
    rtsp_format = st.text_input(
        "RTSP URL Format Pattern", 
        value=default_rtsp,
        help="Variables allowed: {ip}, {username}, {password}. Note: Special characters in passwords are automatically URL-encoded."
    )

    st.markdown("### 🌐 Assign Camera IP Addresses")
    st.caption("Provide an IP address for each camera below. IP validation is enabled.")

    # Dynamic Camera IP Inputs grid
    cam_ips = []
    ip_cols = st.columns(min(num_cameras, 3))
    
    ip_errors = []
    for i in range(num_cameras):
        cam_num = starting_cam_num + i
        cam_id_str = f"cam_{cam_num}"
        col_target = ip_cols[i % 3]
        
        default_ip_val = f"192.168.1.{100 + i + 1}"
        user_ip = col_target.text_input(f"IP for {cam_id_str}", value=default_ip_val, key=f"ip_in_{i}")
        
        # IP Address Validation
        try:
            ipaddress.IPv4Address(user_ip.strip())
            cam_ips.append((cam_id_str, user_ip.strip()))
        except ValueError:
            ip_errors.append(f"Invalid IP address format for **{cam_id_str}**: `{user_ip}`")

    if ip_errors:
        for err in ip_errors:
            st.error(err)

    # Process and sanitize inputs
    sanitized_client = re.sub(r'[^a-zA-Z0-9]', '', client_name).lower()
    
    st.markdown("---")
    
    if st.button("Generate & Preview Excel Configuration", key="gen_excel_btn") and not ip_errors:
        # Build Data Rows
        rows = []
        encoded_pass = urllib.parse.quote(default_password, safe='')
        
        for cam_name, cam_ip in cam_ips:
            rtmp_url = f"rtmp://vision-media-server.anvex.ai/live/{sanitized_client}/{cam_name}"
            
            # Format RTSP URL dynamically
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
        st.success("Excel Preview Generated Successfully!")

    # Render Preview and Download if available
    if "generated_df" in st.session_state:
        st.markdown("### 📊 Excel Sheet Live Preview")
        
        # Display Metadata Summary Card
        st.markdown(f"""
        **Metadata Section:**
        - **Client ID:** `{st.session_state['meta_client_id']}` | **Client Name:** `{st.session_state['meta_client_name']}`
        - **Total Cameras:** `{st.session_state['meta_num_cams']}` | **Default Auth:** `{st.session_state['meta_username']}` / `****`
        """)
        
        st.dataframe(st.session_state["generated_df"], use_container_width=True)

        # Excel File Builder
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Camera Details"
        ws.views.sheetView[0].showGridLines = True

        # Styles
        header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        bold_font = Font(name="Calibri", size=11, bold=True)
        regular_font = Font(name="Calibri", size=11)
        thin_border = Border(
            left=Side(style='thin', color='D3D3D3'), right=Side(style='thin', color='D3D3D3'),
            top=Side(style='thin', color='D3D3D3'), bottom=Side(style='thin', color='D3D3D3')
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
# MODULE 2: UPLOAD & YAML GENERATOR
# ==========================================
with tab2:
    st.subheader("Excel Inspection & `streams.yml` Generator")
    
    uploaded_file = st.file_uploader("Upload Completed Excel Configuration Sheet", type=["xlsx"])

    if uploaded_file is not None:
        try:
            df = pd.read_excel(uploaded_file, skiprows=6)
            df.columns = df.columns.str.strip()
            
            required_cols = ["Camera Name", "Username", "Password", "RTMP URL", "RTSP URL"]
            missing_cols = [c for c in required_cols if c not in df.columns]

            if missing_cols:
                st.error(f"❌ Uploaded file is missing required columns: `{', '.join(missing_cols)}`")
            else:
                st.success("Excel uploaded successfully.")
                
                # PREVIEW BEFORE YAML GENERATION
                st.markdown("### 🔍 Pre-Generation Excel Data Preview")
                st.dataframe(df, use_container_width=True)

                if st.button("Validate & Generate streams.yml", key="btn_gen_yml"):
                    errors = []
                    for idx, row in df.iterrows():
                        cam = str(row.get("Camera Name", "")).strip() or f"Row {idx+1}"
                        for c in required_cols:
                            if pd.isna(row.get(c)) or str(row.get(c)).strip() == "":
                                errors.append(f"Camera **{cam}**: **{c}** is missing.")

                    if errors:
                        st.error("Validation Failed. Please resolve missing entries:")
                        for err in errors:
                            st.write(f"- {err}")
                    else:
                        st.success("Validation completed.")
                        
                        # BUILD YAML EXACT STRUCTURE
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

        except Exception as e:
            st.error(f"An error occurred while reading the file: {str(e)}")

    # Display Generated YAML Preview & Download Option
    if "final_yaml" in st.session_state:
        st.markdown("---")
        st.markdown("### 📄 Generated `streams.yml` Preview")
        st.code(st.session_state["final_yaml"], language="yaml")
        
        st.download_button(
            label="📥 Download streams.yml",
            data=st.session_state["final_yaml"],
            file_name="streams.yml",
            mime="text/yaml"
        )