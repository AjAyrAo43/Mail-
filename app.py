import streamlit as st
import pandas as pd
import smtplib
import time
import re
import io
import os
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication

st.set_page_config(page_title="Bulk Mail Sender", page_icon="📧", layout="wide")

st.title("📧 Bulk Mail Sender")
st.caption("Send personalized emails to a list of recipients — 100% local, no subscriptions.")

# ---------------------------------------------------------
# Session state setup
# ---------------------------------------------------------
if "data" not in st.session_state:
    st.session_state.data = pd.DataFrame(columns=["Name", "Email", "Status"])
if "log" not in st.session_state:
    st.session_state.log = []

# ---------------------------------------------------------
# Sender credentials — loaded silently from Streamlit Secrets
# ---------------------------------------------------------
try:
    sender_name  = st.secrets["SENDER_NAME"]
    sender_email = st.secrets["SENDER_EMAIL"]
    app_password = st.secrets["APP_PASSWORD"]
except KeyError as _e:
    st.error(
        f"❌ Missing secret: **{_e}**. "
        "Go to App Settings → Secrets and add SENDER_NAME, SENDER_EMAIL, APP_PASSWORD."
    )
    st.stop()

st.divider()

# ---------------------------------------------------------
# Step 2: Email template  (subject + message live here, NOT in the table)
# ---------------------------------------------------------
st.header("2. Email template")
st.caption(
    "Write your subject and message once. Use **{{Name}}** anywhere — "
    "it will be replaced with the recipient's name automatically. "
    "Subject / Message are **not** stored per row — the table only tracks Name, Email, Status."
)

default_subject = st.text_input("Subject", value="IIIT Lucknow Placement & Internship Drive 2026-27")
default_message = st.text_area(
    "Message",
    height=320,
    value=(
        "Dear Sir/Ma'am,\n\n"
        "Greetings of the day.\n\n"
        "On behalf of the Training & Placement Cell, IIIT Lucknow, we extend a warm invitation to your esteemed organization to participate in our Placement Drive.\n\n"
        "It was a pleasure speaking with you today. We are delighted to formally extend this invitation and look forward to the opportunity of welcoming your organization to our campus recruitment process.\n\n"
        "We sincerely believe that your organization can greatly benefit from the exceptional talent pool available at IIIT Lucknow. We would be delighted to invite your organization to recruit students from the following programs:\n\n"
        "  • M.Sc. — Data Science / Artificial Intelligence & Machine Learning / Economics & Management\n"
        "  • B.Tech. — Computer Science / Computer Science & Artificial Intelligence / Computer Science & Business / Information Technology\n"
        "  • M.Tech. — Computer Science & Engineering\n"
        "  • MBA — Digital Business\n\n"
        "As an Institute of National Importance, IIIT Lucknow is building a strong reputation for producing industry-ready talent with deep expertise in AI/ML and Data Science. Our students have demonstrated excellence through research-driven projects, real-world AI applications, and consistent performance in prestigious competitions such as Google Summer of Code, ACM-ICPC, Meta HackerCup, and multiple national hackathons.\n\n"
        "Our students are achieving milestones across leading technical platforms:\n\n"
        "  • Kaggle: 10+ Experts across Notebooks, Datasets, and Competitions\n"
        "  • Codeforces: 3 Candidate Masters, 30+ Experts, 120+ Specialists\n"
        "  • LeetCode: 10+ Guardians, 35+ Knights\n"
        "  • CodeChef: 15+ 5-stars, 70+ 4-stars\n\n"
        "Additionally, our students have excelled in various national-level hackathons and industry-driven innovation challenges:\n\n"
        "  • Smart India Hackathon (SIH)\n"
        "  • Google Chrome Built-in AI Challenge\n"
        "  • Adobe Gensolve – 3 in Top 50\n"
        "  • ServiceNow Code To Win National Hackathon 2024 – 2 Finalists\n"
        "  • Aptos x Spheron Blockchain Hackathon, and many more.\n\n"
        "Beyond hackathons, students from M.Sc. AI/ML and Data Science are also contributing to CRO, a government organization working on AI-driven prediction of future climate-related risks and calamities.\n\n"
        "Our students are proficient in diverse domains such as Machine Learning, Data Science, Web Development, Blockchain, App Development, and Analytics, enabling them to tackle real-world challenges effectively.\n\n"
        "We are thankful for the continued support and recognition from industry leaders, and we take pride in adapting to meet the evolving expectations of recruiters through updates in our curriculum, student culture, and preparation standards.\n\n"
        "We are pleased to offer opportunities for interaction and brand-building with our vibrant student community of over 1,200 students during your visit to our campus.\n\n"
        "We are proud to have hosted leading recruiters such as Google, IBM, Uber, D. E. Shaw, Rubrik, WorldQuant, Amazon, Microsoft, Zomato, Oracle, Goldman Sachs, Morgan Stanley, Directi, Flipkart, Zeta, Intuit, Wayfair, Samsung, LinkedIn, Cred, Acko, Expedia, Trilogy Innovations, Media.net, Tekion Corp, Paytm, Meesho, Arcesium, Accolite, and ServiceNow, among others.\n\n"
        "Kindly refer to the attached brochure for more details about our institute and the placement process. Upon receiving the filled JAF, we will promptly coordinate a mutually convenient date for your recruitment process.\n\n"
        "Thank you for considering our invitation. We eagerly await your positive response and look forward to collaborating with your organization for our campus placement drive.\n\n"
        "For any further information or clarification, please feel free to contact our Point of Contact:\n"
        "Ms. Dimple Bharadwaj\n"
        "Phone: +91-8824284050\n\n"
        "Regards,\n"
        "Gaurav Singh & Dimple Bhardwaj\n"
        "Training and Placement Cell\n"
        "Indian Institute of Information Technology, Lucknow\n\n"
        "📞 +91-8957999847 | +91-8824284050\n"
        "✉️ placements.msc@iiitl.ac.in\n"
        "📍 C. G. City, IIIT Lucknow - 226002\n"
        "🌐 iiitl.ac.in\n\n"
        "Dr. Varun Sharma\n"
        "Professor In-Charge\n"
        "📞 +91-9829788081\n"
        "📧 tpo@iiitl.ac.in"
    ),
)

# ---------------------------------------------------------
# Default attachments: JAF + Brochure bundled in the project
# ---------------------------------------------------------
_DEFAULT_FILES = [
    ("JAF IIIT Lucknow (1).docx", "JAF IIIT Lucknow (1).docx"),
    ("placement brochure.pdf",    "placement brochure.pdf"),
]

class _FileObj:
    """Thin wrapper so a bytes buffer looks like an st.file_uploader object."""
    def __init__(self, data: bytes, name: str):
        self._buf = io.BytesIO(data)
        self.name = name
    def seek(self, *a):  return self._buf.seek(*a)
    def read(self, *a):  return self._buf.read(*a)

_default_attachments = []
for _fname, _display in _DEFAULT_FILES:
    _path = os.path.join(os.path.dirname(__file__), _fname)
    if os.path.exists(_path):
        with open(_path, "rb") as _f:
            _default_attachments.append(_FileObj(_f.read(), _display))

override = st.file_uploader(
    "📎 Attachments — defaults to **JAF** & **Brochure PDF** (upload to override/add more)",
    type=None,
    accept_multiple_files=True,
    key="attach",
)
attachments = list(override) if override else _default_attachments
if _default_attachments and not override:
    names = ", ".join(f"**{a.name}**" for a in _default_attachments)
    st.caption(f"✅ Using default attachments: {names}")

st.divider()

# ---------------------------------------------------------
# Helpers
# ---------------------------------------------------------
EMAIL_RE = re.compile(r'^[\w.+\-]+@[\w\-]+\.[\w.\-]+$')

def derive_name(email: str) -> str:
    """Return empty string — don't guess names from email prefixes."""
    return ""

def parse_bulk_emails(raw: str):
    """
    Accept any mixture of:
      - one email per line
      - comma / semicolon separated
      - 'Display Name <email@x.com>' format
      - 'email@x.com (Display Name)' format
    Returns (valid_rows, skipped_entries).
    """
    valid, skipped = [], []

    # Split on newlines, commas, semicolons
    tokens = re.split(r"[\n,;]+", raw)

    for token in tokens:
        token = token.strip()
        if not token:
            continue

        name, email = "", ""

        # Format: Name <email>
        m = re.match(r'^(.+?)\s*<([^>]+)>\s*$', token)
        if m:
            name  = m.group(1).strip().strip("\"'")
            email = m.group(2).strip().lower()
        else:
            # Format: email (Name)
            m2 = re.match(r'^([\w.+\-]+@[\w\-]+\.[\w.\-]+)\s*\((.+)\)\s*$', token)
            if m2:
                email = m2.group(1).strip().lower()
                name  = m2.group(2).strip()
            else:
                # Plain email
                candidate = token.lower()
                if EMAIL_RE.match(candidate):
                    email = candidate
                else:
                    skipped.append(token)
                    continue

        # Validate email
        if not EMAIL_RE.match(email):
            skipped.append(token)
            continue

        # Leave name blank if not explicitly provided
        if not name:
            name = ""

        valid.append({"Name": name, "Email": email, "Status": ""})

    return valid, skipped

# ---------------------------------------------------------
# Step 3: Add recipients
# ---------------------------------------------------------
st.header("3. Add recipients")

tab1, tab2, tab3 = st.tabs(["📋 Paste emails (bulk)", "📁 Upload Excel / CSV", "✏️ Type manually"])

# ── Tab 1: Bulk paste ──────────────────────────────────────
with tab1:
    st.markdown(
        "Paste **50–100 emails** below in any format — one per line, comma-separated, "
        "or `Name <email>` style. Duplicates are detected and skipped automatically."
    )
    bulk_text = st.text_area(
        "Paste emails here",
        height=220,
        placeholder=(
            "john.doe@company.com\n"
            "Jane Smith <jane@company.com>\n"
            "bob@example.com, alice@example.com\n"
            "hr@startup.io\n"
            "..."
        ),
        key="bulk_paste",
    )

    if st.button("➕ Parse & add to list", use_container_width=True, key="parse_btn"):
        if bulk_text.strip():
            parsed_rows, skipped_entries = parse_bulk_emails(bulk_text)

            # Deduplicate against existing list
            existing = set(st.session_state.data["Email"].str.lower())
            new_rows = [r for r in parsed_rows if r["Email"] not in existing]
            dupes    = [r for r in parsed_rows if r["Email"] in existing]

            if new_rows:
                st.session_state.data = pd.concat(
                    [st.session_state.data, pd.DataFrame(new_rows)],
                    ignore_index=True,
                )
                st.success(f"✅ Added **{len(new_rows)}** new recipient(s).")

            if dupes:
                st.info(f"ℹ️ Skipped **{len(dupes)}** duplicate(s) already in the list.")

            if skipped_entries:
                st.warning(
                    f"⚠️ Could not parse **{len(skipped_entries)}** entr(ies) "
                    f"(not valid emails): {', '.join(skipped_entries[:10])}"
                )

            if not new_rows and not dupes and not skipped_entries:
                st.info("No emails found in the pasted text.")
        else:
            st.warning("Please paste some email addresses first.")

# ── Tab 2: Upload file ─────────────────────────────────────
with tab2:
    uploaded_file = st.file_uploader(
        "Upload Excel / CSV — must have at least a column named **Email** (Name optional)",
        type=["xlsx", "csv"],
    )
    if uploaded_file is not None:
        try:
            if uploaded_file.name.endswith(".csv"):
                df_up = pd.read_csv(uploaded_file)
            else:
                df_up = pd.read_excel(uploaded_file)

            # Normalise column names (case-insensitive)
            df_up.columns = [c.strip().title() for c in df_up.columns]

            if "Email" not in df_up.columns:
                st.error("The file must contain a column named **Email**.")
            else:
                if "Name" not in df_up.columns:
                    df_up["Name"] = df_up["Email"].apply(derive_name)
                df_up["Status"] = ""
                df_up = df_up[["Name", "Email", "Status"]]
                df_up["Email"] = df_up["Email"].str.strip().str.lower()

                existing = set(st.session_state.data["Email"].str.lower())
                new_rows = df_up[~df_up["Email"].isin(existing)]
                dupes    = df_up[ df_up["Email"].isin(existing)]

                if not new_rows.empty:
                    st.session_state.data = pd.concat(
                        [st.session_state.data, new_rows], ignore_index=True
                    )
                    st.success(f"✅ Added **{len(new_rows)}** row(s) from {uploaded_file.name}.")
                if not dupes.empty:
                    st.info(f"ℹ️ Skipped **{len(dupes)}** duplicate(s).")
        except Exception as e:
            st.error(f"Could not read file: {e}")

# ── Tab 3: Manual entry note ───────────────────────────────
with tab3:
    st.info(
        "Use the **Review & edit** table below (Step 4) to add rows manually — "
        "just click the ➕ icon at the bottom of the table."
    )

st.divider()

# ---------------------------------------------------------
# Step 4: Review & edit recipient list  (Name | Email | Status only)
# ---------------------------------------------------------
st.header("4. Review & edit recipient list")

edited_df = st.data_editor(
    st.session_state.data[["Name", "Email", "Status"]],
    num_rows="dynamic",
    use_container_width=True,
    column_config={
        "Name":   st.column_config.TextColumn("Name",   width="medium"),
        "Email":  st.column_config.TextColumn("Email",  width="large"),
        "Status": st.column_config.TextColumn("Status", width="small", disabled=True),
    },
    key="editor",
)
st.session_state.data = edited_df

total_rows  = len(edited_df)
sent_rows   = (edited_df["Status"] == "Sent").sum()
pending_rows = total_rows - sent_rows
st.caption(f"Total: **{total_rows}** | ✅ Sent: **{sent_rows}** | ⏳ Pending: **{pending_rows}**")

st.divider()

# ---------------------------------------------------------
# Step 5: Send
# ---------------------------------------------------------
delay_seconds = st.number_input(
    "Delay between emails (seconds)",
    min_value=1, max_value=30, value=3,
    help="A small delay avoids Gmail's spam / rate-limit protections.",
)

st.header("5. Send emails")

def build_message(s_name, s_email, to_email, subject, body, att_files):
    msg = MIMEMultipart()
    msg["From"]    = f"{s_name} <{s_email}>"
    msg["To"]      = to_email
    msg["Subject"] = subject
    msg.attach(MIMEText(body, "plain"))

    for att_file in (att_files or []):
        att_file.seek(0)
        part = MIMEApplication(att_file.read(), Name=att_file.name)
        part["Content-Disposition"] = f'attachment; filename="{att_file.name}"'
        msg.attach(part)

    return msg

send_col, clear_col = st.columns(2)

with send_col:
    if st.button("🚀 Send to all pending recipients", type="primary", use_container_width=True):
        if not default_subject.strip():
            st.error("Subject cannot be empty.")
        elif not default_message.strip():
            st.error("Message cannot be empty.")
        else:
            df = st.session_state.data.copy()
            pending = df[df["Status"] != "Sent"]

            if pending.empty:
                st.warning("No pending recipients — all rows are already marked Sent.")
            else:
                progress    = st.progress(0, text="Connecting to Gmail…")
                status_area = st.empty()

                try:
                    server = smtplib.SMTP_SSL("smtp.gmail.com", 465)
                    server.login(sender_email, app_password)
                except Exception as e:
                    st.error(f"❌ Could not log in to Gmail: {e}")
                    st.stop()

                total       = len(pending)
                sent_count  = 0
                fail_count  = 0

                for idx, (i, row) in enumerate(pending.iterrows()):
                    name     = str(row["Name"]).strip()
                    to_email = str(row["Email"]).strip().lower()
                    subject  = default_subject.replace("{{Name}}", name)
                    body     = default_message.replace("{{Name}}", name)

                    # Validate email before attempting send
                    if not to_email or not EMAIL_RE.match(to_email):
                        df.at[i, "Status"] = "Failed: invalid email"
                        fail_count += 1
                        status_area.text(f"⚠️  {to_email} — skipped (invalid email)")
                        progress.progress((idx + 1) / total, text=f"{idx+1}/{total} processed")
                        continue

                    try:
                        msg = build_message(sender_name, sender_email, to_email, subject, body, attachments)
                        server.sendmail(sender_email, to_email, msg.as_string())
                        df.at[i, "Status"] = "Sent"
                        sent_count += 1
                        st.session_state.log.append({"Name": name, "Email": to_email, "Result": "Sent"})
                        status_area.text(f"✅  {name} <{to_email}> → Sent")
                    except Exception as e:
                        err = str(e)
                        df.at[i, "Status"] = f"Failed: {err}"
                        fail_count += 1
                        st.session_state.log.append({"Name": name, "Email": to_email, "Result": f"Failed: {err}"})
                        status_area.text(f"❌  {name} <{to_email}> → {err}")

                    progress.progress((idx + 1) / total, text=f"{idx+1}/{total} processed")
                    time.sleep(delay_seconds)

                server.quit()
                st.session_state.data = df
                st.success(f"Done! ✅ Sent: **{sent_count}** | ❌ Failed: **{fail_count}**")
                st.rerun()

with clear_col:
    if st.button("🔄 Reset Status (allow resend)", use_container_width=True):
        st.session_state.data["Status"] = ""
        st.rerun()

# ---------------------------------------------------------
# Step 6: Download results
# ---------------------------------------------------------
st.divider()
st.header("6. Download results")

col_a, col_b, col_c = st.columns(3)

with col_a:
    csv_data = st.session_state.data.to_csv(index=False).encode("utf-8")
    st.download_button(
        "⬇️ Recipient sheet (CSV)",
        csv_data, "recipients_updated.csv", "text/csv",
        use_container_width=True,
    )

with col_b:
    if st.session_state.log:
        log_df  = pd.DataFrame(st.session_state.log)
        log_csv = log_df.to_csv(index=False).encode("utf-8")
        st.download_button(
            "⬇️ Send log (CSV)",
            log_csv, "send_log.csv", "text/csv",
            use_container_width=True,
        )
    else:
        st.button("⬇️ Send log (CSV)", disabled=True, use_container_width=True)

with col_c:
    if st.button("🗑️ Clear all recipients", use_container_width=True):
        st.session_state.data = pd.DataFrame(columns=["Name", "Email", "Status"])
        st.session_state.log  = []
        st.rerun()
