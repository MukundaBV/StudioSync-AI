import os
import sys

if __name__ == "__main__" and not os.environ.get("STREAMLIT_RUNNING"):
    os.environ["STREAMLIT_RUNNING"] = "1"
    from streamlit.web import cli as stcli
    sys.argv = [
        "streamlit",
        "run",
        os.path.abspath(__file__),
        "--server.headless=false",
    ]
    sys.exit(stcli.main())

import re
import time
from datetime import datetime
import streamlit as st
import pandas as pd

import main
from main import (
    manage_dated_folders,
    get_dated_folders_status,
    run_pipeline,
    get_client_dataframe,
    send_client_email,
    update_from_dataframe,
    export_dataframe_to_excel_bytes,
    check_google_sheets_connection,
    log_activity,
    get_recent_logs,
    clear_activity_logs,
    create_sample_client_pack,
    parse_folder_name_locally,
    OUTPUT_EXCEL_PATH,
    GOOGLE_SHEET_URL,
)

# ==============================================================================
# PAGE CONFIGURATION & STATE
# ==============================================================================
st.set_page_config(
    page_title="StudioSync AI — Studio Operations Hub",
    page_icon="📸",
    layout="wide",
    initial_sidebar_state="collapsed",
)

if "folder_input_preset" not in st.session_state:
    st.session_state["folder_input_preset"] = ""

today_folder = manage_dated_folders()
cloud_status = check_google_sheets_connection()
df = get_client_dataframe()

# Minimal, crisp spacing polish
st.markdown(
    """
    <style>
        .block-container {
            padding-top: 1.5rem;
            padding-bottom: 2rem;
            max-width: 1400px;
        }
        div[data-testid="stMetric"] {
            background-color: rgba(128, 128, 128, 0.06);
            border: 1px solid rgba(128, 128, 128, 0.18);
            padding: 14px 18px;
            border-radius: 12px;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

# ==============================================================================
# COMPACT TOP HEADER BAR
# ==============================================================================
h_left, h_mid, h_right = st.columns([2.6, 1.4, 1])

with h_left:
    st.title("📸 StudioSync AI")
    st.caption(f"Active Folder: `data/{today_folder.name}`  •  4-Day Auto-Retention Enabled")

with h_mid:
    st.write("")
    if cloud_status["active"]:
        st.success(f"☁️ Cloud Sync: Connected")
    else:
        st.warning("☁️ Cloud Sync: Offline / Check .env")

with h_right:
    st.write("")
    c_btn1, c_btn2 = st.columns(2)
    with c_btn1:
        st.link_button("🌐 Sheet", url=GOOGLE_SHEET_URL, use_container_width=True)
    with c_btn2:
        if st.button("🔄 Refresh", use_container_width=True):
            st.rerun()

st.divider()

# ==============================================================================
# 4-TAB CLEAN WORKSPACE
# ==============================================================================
tab_db, tab_ingest, tab_email, tab_system = st.tabs([
    "📊 Overview & Live Database",
    "📂 Folder Ingestion & AI Sync",
    "📧 Direct Client Email",
    "🛡️ 4-Day Rotation & Logs",
])

# ------------------------------------------------------------------------------
# TAB 1: OVERVIEW & LIVE DATABASE
# ------------------------------------------------------------------------------
with tab_db:
    total_clients = len(df)

    def _parse_fee(val):
        if str(val).lower() in ("null", "none", "", "nan"):
            return 0.0
        cleaned = re.sub(r"[^\d.]", "", str(val))
        try:
            return float(cleaned)
        except ValueError:
            return 0.0

    total_revenue = int(df["PACKAGE_TAKEN"].apply(_parse_fee).sum()) if not df.empty else 0
    pending_statuses = ["", "null", "no", "pending"]
    pending_count = (
        len(df[df["UNEDITED_SENT_CONFIRMATION"].astype(str).str.strip().str.lower().isin(pending_statuses)])
        if not df.empty
        else 0
    )

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Total Clients", f"{total_clients}", "Deduplicated records")
    m2.metric("Package Revenue", f"₹{total_revenue:,}", "Total booked value")
    m3.metric("Pending Deliveries", f"{pending_count}", "Awaiting unedited photos")
    m4.metric("Retention Window", f"{len(get_dated_folders_status())}/4 Days", "Auto-cleanup active")

    st.write("")

    if not df.empty:
        f_col1, f_col2 = st.columns([2.5, 1])
        with f_col1:
            search_query = st.text_input(
                "Search Records",
                placeholder="🔍 Filter by Name, Phone, Email, MMO, or Folder Name...",
                label_visibility="collapsed",
            )
        with f_col2:
            pending_only = st.toggle("Show Pending Deliveries Only", value=False)

        filtered_df = df.copy()
        if pending_only:
            filtered_df = filtered_df[
                filtered_df["UNEDITED_SENT_CONFIRMATION"].astype(str).str.strip().str.lower().isin(pending_statuses)
            ]

        if search_query.strip():
            q = search_query.strip().lower()
            cols = ["NAME", "PHONE_NUM_1", "PHONE_NUM_2", "EMAIL_ID_1", "EMAIL_ID_2", "MMO", "FOLDER_NAME", "NEWBORN"]
            filtered_df = filtered_df[
                filtered_df[cols].apply(lambda r: any(q in str(v).lower() for v in r), axis=1)
            ]

        column_config = {
            "SLNO": st.column_config.TextColumn("SLNO", disabled=True, width="small"),
            "FOLDER_NAME": st.column_config.TextColumn("FOLDER_NAME", disabled=True, width="large"),
            "MMO": st.column_config.TextColumn("MMO", width="small"),
            "NEWBORN": st.column_config.TextColumn("NEWBORN", width="medium"),
            "DATE OF PHOTOSHOOT": st.column_config.TextColumn("SHOOT DATE", width="small"),
            "NAME": st.column_config.TextColumn("CLIENT NAME", width="medium"),
            "PHONE_NUM_1": st.column_config.TextColumn("PHONE 1", width="medium"),
            "PHONE_NUM_2": st.column_config.TextColumn("PHONE 2", width="medium"),
            "EMAIL_ID_1": st.column_config.TextColumn("EMAIL 1", width="large"),
            "EMAIL_ID_2": st.column_config.TextColumn("EMAIL 2", width="large"),
            "PACKAGE_TAKEN": st.column_config.TextColumn("PACKAGE (₹)", width="small"),
            "UNEDITED_SENT_CONFIRMATION": st.column_config.SelectboxColumn(
                "RAW SENT",
                options=["Yes", "No", "Pending", "null"],
                width="small",
            ),
        }

        edited_df = st.data_editor(
            filtered_df,
            use_container_width=True,
            hide_index=True,
            column_config=column_config,
            disabled=["SLNO", "FOLDER_NAME"],
            num_rows="dynamic",
            height=420,
        )

        act1, act2, act3 = st.columns([1.4, 1.3, 1.3])
        with act1:
            if st.button("💾 Save Edits to Excel & Google Sheet", type="primary", use_container_width=True):
                if len(filtered_df) < len(df):
                    df_to_save = df.copy()
                    df_to_save.update(edited_df)
                else:
                    df_to_save = edited_df

                ok, msg = update_from_dataframe(df_to_save)
                if ok:
                    st.toast("Saved to Excel & synced to Google Sheets!", icon="✅")
                    time.sleep(0.4)
                    st.rerun()
                else:
                    st.error(msg)

        with act2:
            st.download_button(
                label="📥 Download Excel (.xlsx)",
                data=export_dataframe_to_excel_bytes(edited_df),
                file_name=f"StudioSync_Clients_{datetime.now().strftime('%d_%m_%Y')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

        with act3:
            st.link_button("🌐 Open Live Google Sheet", url=GOOGLE_SHEET_URL, use_container_width=True)
    else:
        st.info("No records in the database yet. Switch to the **📂 Folder Ingestion & AI Sync** tab to add or load sample client folders.")

# ------------------------------------------------------------------------------
# TAB 2: FOLDER INGESTION & HYBRID AI EXTRACTION
# ------------------------------------------------------------------------------
with tab_ingest:
    col_in_left, col_in_right = st.columns([1.2, 1])

    with col_in_left:
        with st.container(border=True):
            st.subheader("1. Create Client Folder")
            st.caption("Quick-fill a sample naming format or type a custom studio folder name.")

            p1, p2, p3 = st.columns(3)
            if p1.button("MMO_Harsha", use_container_width=True):
                st.session_state["folder_input_preset"] = "MMO_Harsha_harsha123@gmail.com_1542369875"
            if p2.button("302_Ananya", use_container_width=True):
                st.session_state["folder_input_preset"] = "302_Ananya_9876543210_ananya@gmail.com_8500"
            if p3.button("305_Rahul", use_container_width=True):
                st.session_state["folder_input_preset"] = "305_Rahul_9845123456_rahul.sharma@outlook.com_12500"

            folder_input = st.text_input(
                "Folder Name",
                value=st.session_state["folder_input_preset"],
                placeholder="e.g. 302_Ananya_9876543210_ananya@gmail.com_8500",
            )

            if folder_input.strip():
                preview = parse_folder_name_locally(folder_input.strip(), today_folder.name)
                st.info(
                    f"**Detected Tokens:** ID `{preview['MMO']}` • Name `{preview['NAME']}` • "
                    f"Phone `{preview['PHONE_NUM_1']}` • Email `{preview['EMAIL_ID_1']}` • Fee `₹{preview['PACKAGE_TAKEN']}`"
                )

            uploaded_files = st.file_uploader(
                "Attach Client Files (PDF, DOCX, XLSX, CSV, TXT)",
                type=["pdf", "docx", "txt", "csv", "xlsx"],
                accept_multiple_files=True,
            )

            if st.button("📁 Save Folder to Today's Directory", type="primary", use_container_width=True):
                if not folder_input.strip():
                    st.warning("Enter a folder name first.")
                else:
                    client_path = today_folder / folder_input.strip()
                    client_path.mkdir(parents=True, exist_ok=True)
                    count_files = 0
                    for f in uploaded_files or []:
                        (client_path / f.name).write_bytes(f.getbuffer())
                        count_files += 1
                    log_activity(f"Saved folder '{folder_input.strip()}' ({count_files} files)", level="INGEST")
                    st.success(f"Saved `{folder_input.strip()}` into `data/{today_folder.name}/`!")
                    time.sleep(0.4)
                    st.rerun()

    with col_in_right:
        with st.container(border=True):
            st.subheader("2. Run Extraction & Cloud Sync")
            st.caption(
                "Scans all folders in today's directory, extracts structured client data via Regex + Gemini AI, "
                "deduplicates rows, and updates Excel + Google Sheets."
            )

            if st.button("🚀 Run Extraction Pipeline Now", type="primary", use_container_width=True):
                with st.status("Processing client folders...", expanded=True) as status:
                    extracted_count, _ = run_pipeline(today_folder)
                    status.update(
                        label=f"Done! Extracted & synced {extracted_count} record(s).",
                        state="complete",
                        expanded=False,
                    )
                st.toast("Extraction & Cloud Sync complete!", icon="🚀")
                time.sleep(0.5)
                st.rerun()

            st.divider()
            st.caption("Need demo data for presentation or testing?")
            if st.button("⚡ Load 4 Sample Client Folders", use_container_width=True):
                created = create_sample_client_pack(today_folder)
                st.success(f"Added {created} sample folders to `data/{today_folder.name}/`. Click **Run Extraction Pipeline Now** above!")

# ------------------------------------------------------------------------------
# TAB 3: DIRECT CLIENT EMAIL DISPATCH
# ------------------------------------------------------------------------------
with tab_email:
    em_left, em_right = st.columns([1.3, 1])

    with em_left:
        with st.container(border=True):
            st.subheader("Send Individual File or Folder to Client")

            available_folders = [f.name for f in today_folder.iterdir() if f.is_dir()] if today_folder.exists() else []
            attachment_options = ["Master Client Excel (output/extracted_clients.xlsx)"] + [
                f"Client Folder: {name}" for name in available_folders
            ]

            selected_item = st.selectbox("Select Attachment Source", options=attachment_options)

            auto_email = ""
            if selected_item.startswith("Client Folder: "):
                folder_only = selected_item.replace("Client Folder: ", "", 1)
                parsed = parse_folder_name_locally(folder_only, today_folder.name)
                if parsed.get("EMAIL_ID_1") not in (None, "", "null"):
                    auto_email = parsed["EMAIL_ID_1"]

            recipient_email = st.text_input(
                "Recipient Client Email",
                value=auto_email,
                placeholder="client@example.com",
            )
            subject_line = st.text_input(
                "Subject",
                value="StudioSync Photoshoot Files & Booking Summary",
            )
            message_body = st.text_area(
                "Message",
                value="Hello,\n\nPlease find your attached photoshoot files and summary from StudioSync.\n\nWarm regards,\nStudioSync Team",
                height=120,
            )

            if st.button("📧 Send Email Directly", type="primary", use_container_width=True):
                clean_to = recipient_email.strip()
                if not clean_to or "@" not in clean_to:
                    st.warning("Please enter a valid client email address.")
                else:
                    files_to_send = []
                    if selected_item.startswith("Master Client Excel"):
                        if OUTPUT_EXCEL_PATH.exists():
                            files_to_send.append(OUTPUT_EXCEL_PATH)
                    else:
                        target_dir = today_folder / selected_item.replace("Client Folder: ", "", 1)
                        if target_dir.exists():
                            files_to_send = [f for f in target_dir.iterdir() if f.is_file()]

                    with st.spinner(f"Sending to {clean_to}..."):
                        ok, msg = main.send_direct_email(
                            recipient=clean_to,
                            subject=subject_line,
                            body=message_body,
                            attachments=files_to_send,
                        )
                    if ok:
                        st.success(msg)
                    else:
                        st.error(msg)

    with em_right:
        with st.container(border=True):
            st.subheader("Batch Email Pending Clients")
            st.caption(
                "Automatically emails the Master Excel summary to every client in the database whose "
                "`RAW SENT` status is `Pending`, `No`, or `null`, then marks them as `Yes`."
            )

            if not df.empty:
                pending_df = df[
                    df["UNEDITED_SENT_CONFIRMATION"].astype(str).str.strip().str.lower().isin(["null", "no", "pending", ""])
                ]
                st.metric("Clients Ready for Batch Email", len(pending_df))

                if st.button("📨 Email All Pending Clients", use_container_width=True, disabled=pending_df.empty):
                    sent = 0
                    for idx, row in pending_df.iterrows():
                        ok, _ = send_client_email(row.to_dict(), OUTPUT_EXCEL_PATH)
                        if ok:
                            df.at[idx, "UNEDITED_SENT_CONFIRMATION"] = "Yes"
                            sent += 1
                    if sent > 0:
                        update_from_dataframe(df)
                        st.success(f"Sent {sent} email(s) and updated database!")
                        time.sleep(0.5)
                        st.rerun()
                    else:
                        st.warning("No valid client email addresses found in pending rows.")
            else:
                st.info("No client records loaded yet.")

# ------------------------------------------------------------------------------
# TAB 4: 4-DAY FOLDER ROTATION & AUDIT LOGS
# ------------------------------------------------------------------------------
with tab_system:
    sys_left, sys_right = st.columns([1, 1.4])

    with sys_left:
        with st.container(border=True):
            st.subheader("4-Day Rolling Folder Retention")
            st.caption("Keeps only the 4 most recent date folders in `data/` and auto-deletes older folders on Day 5.")

            dated_folders = get_dated_folders_status()
            for item in dated_folders:
                badge = "🟢 Active Today" if item["is_today"] else "📁 Retained"
                st.markdown(f"**`data/{item['name']}`** — {badge} (`{item['client_count']}` folders, `{item['file_count']}` files)")

            st.write("")
            if st.button("🧹 Run Retention Cleanup Check", use_container_width=True):
                manage_dated_folders()
                log_activity("Manual 4-day retention check triggered.", level="ROTATION")
                st.success("4-day retention policy verified!")
                st.rerun()

    with sys_right:
        with st.container(border=True):
            l_head, l_btn1, l_btn2 = st.columns([2, 1, 1])
            l_head.subheader("System Activity Log")
            if l_btn1.button("🔄 Refresh", key="ref_logs", use_container_width=True):
                st.rerun()
            if l_btn2.button("🗑️ Clear", key="clr_logs", use_container_width=True):
                clear_activity_logs()
                st.rerun()

            logs = get_recent_logs(limit=30)
            if logs:
                st.code("\n".join(logs), language="text")
            else:
                st.caption("No activity logs recorded yet.")